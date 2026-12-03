#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
"""触发 cn-us-rates-cpi-chart 的 update-snapshot 工作流。

GitHub 原生定时（schedule）在该仓库实测从未触发，本脚本是兜底：
由腾讯云服务器的 cron 每 4 小时调用一次（北京时间 03:47 / 07:47 / 11:47 / 15:47 / 19:47 / 23:47）。

规则（按顺序判断）：
  1. update-snapshot 最近 3.5 小时内已有成功运行 → 跳过（原生定时或上一班触发
     已完成；判龄取该运行 created_at 与 updated_at 中较新者——3.6 小时前创建、
     几分钟前才成功完成的运行也计入，避免再触发一次冗余 dispatch）；
  2. 有正在排队或运行的运行 → 跳过（避免并发重复；纯状态判断，不涉时间）；
  3. 最近 30 分钟内新建了任何运行（例如刚失败）→ 跳过（再触发也是同样结果；
     「新建」即创建时刻，只看 created_at——本工作流单次 20 分钟封顶，刚结束的
     运行其创建至多比结束早 20 分钟，多数情形仍落在 30 分钟窗口内；
     改看较晚时间只会无谓扩大跳过面）；
  4. 否则调用 workflow_dispatch 触发一次。

令牌：GitHub 细粒度令牌，仅对代码仓库、仅 Actions 读写权限；
只存于同目录的 dispatch_token 文件（一行，权限 600），不写进仓库、本机或 exe。
只用标准库，兼容 Python 3.8+。

用法：
  trigger_snapshot.py                          正常运行（触发或按规则跳过），结果写入 trigger.log
  trigger_snapshot.py --check                  只判断不触发（排障用），结果打印到标准输出
  trigger_snapshot.py --check --token-stdin    令牌改从标准输入读一行（排障用，不落盘）

退出码：0 = 已触发或按规则跳过；1 = 失败（令牌缺失或失效、接口报错、网络不通）。
"""
import datetime
import json
import pathlib
import sys
import time
import urllib.error
import urllib.request

OWNER_REPO = "FARFMS/cn-us-rates-cpi-chart"
WORKFLOW = "update-snapshot.yml"
BRANCH = "main"
RECENT_SUCCESS_SECONDS = 3.5 * 3600   # 规则 1
RECENT_ANY_SECONDS = 30 * 60          # 规则 3
TIMEOUT_SECONDS = 30
RUNS_ATTEMPTS = 3                     # 查询运行记录：网络瞬断时的尝试次数
API = "https://api.github.com/repos/%s/actions/workflows/%s" % (OWNER_REPO, WORKFLOW)
RUNNING_STATES = ("queued", "in_progress", "waiting", "requested", "pending")
# 「工作流正常跑完」的结论；数据无变化时本工作流也是 success（数据没变就不提交）。
# timed_out / cancelled / failure / startup_failure / action_required / stale 不算。
DONE_CONCLUSIONS = ("success", "neutral", "skipped")
HINTS = {
    401: "令牌无效或已过期，需在 GitHub 重新生成并更新服务器上的 dispatch_token",
    403: "令牌权限不足，需要对本仓库的 Actions 读写权限",
    404: "令牌未授权访问该仓库，或工作流文件不存在",
}

HERE = pathlib.Path(__file__).resolve().parent
TOKEN_FILE = HERE / "dispatch_token"
LOG_FILE = HERE / "trigger.log"
LOG_KEEP_BYTES = 200000


def utc_now():
    return datetime.datetime.now(datetime.timezone.utc)


def parse_time(text):
    """GitHub API 的时间形如 2026-12-02T03:05:57Z；解析失败返回 None。"""
    try:
        return datetime.datetime.strptime(text, "%Y-%m-%dT%H:%M:%SZ").replace(
            tzinfo=datetime.timezone.utc
        )
    except (TypeError, ValueError):
        return None


def parse_http_date(text):
    """HTTP 响应头 Date 形如 Thu, 03 Dec 2026 01:09:54 GMT；解析失败返回 None。"""
    try:
        return datetime.datetime.strptime(text, "%a, %d %b %Y %H:%M:%S GMT").replace(
            tzinfo=datetime.timezone.utc
        )
    except (TypeError, ValueError):
        return None


def call_api(token, suffix, method="GET", body=None):
    """返回 (状态码, 解析后的 JSON 或 None, GitHub 服务端时间)。网络不通抛 OSError。"""
    data = None
    headers = {
        "Authorization": "Bearer " + token,
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "cnus-dispatch",
    }
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    request = urllib.request.Request(API + suffix, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
            status = response.getcode()
            raw = response.read()
            date_header = response.headers.get("Date")
    except urllib.error.HTTPError as error:
        status = error.code
        raw = error.read()
        date_header = error.headers.get("Date") if error.headers else None
    try:
        payload = json.loads(raw.decode("utf-8")) if raw else None
    except ValueError:
        payload = None
    return status, payload, parse_http_date(date_header)


def message_of(payload):
    if isinstance(payload, dict) and payload.get("message"):
        return str(payload["message"])[:200]
    return ""


def error_detail(status, payload):
    detail = "http=%s msg=%s" % (status, message_of(payload))
    if status in HINTS:
        detail += " hint=%s" % HINTS[status]
    return detail


def append_log(line):
    try:
        if LOG_FILE.exists() and LOG_FILE.stat().st_size > LOG_KEEP_BYTES:
            LOG_FILE.replace(LOG_FILE.with_name(LOG_FILE.name + ".1"))
        with LOG_FILE.open("a", encoding="utf-8") as handle:
            handle.write(line.rstrip("\n") + "\n")
    except OSError:
        pass  # 写不了日志不影响触发结果


def finish(check_only, code, text):
    stamp = utc_now().strftime("%Y-%m-%dT%H:%M:%SZ")
    if check_only:
        print("%s %s" % (stamp, text))
    else:
        append_log("%s %s" % (stamp, text))
    return code


def run_effective_time(run):
    """规则 1 判龄取的时间：created_at 与 updated_at 中较新者。

    GitHub 在运行结束（conclusion 落定）时刷新 updated_at：一个 3.6 小时前
    创建、几分钟前才成功完成的运行，只按 created_at 判龄会漏出 3.5 小时窗口、
    被再触发一次冗余 dispatch；取较新者即按「最近一次活动/完成时刻」计龄。
    任一字段缺失或损坏（解析失败）时回退另一字段；两者都不可用返回 None。
    """
    created = parse_time(run.get("created_at"))
    updated = parse_time(run.get("updated_at"))
    if created is None:
        return updated
    if updated is None:
        return created
    return created if created >= updated else updated


def decide(runs, now):
    """按规则给出 ('TRIGGER' 或 'SKIP', 说明)。runs 为 API 返回的 workflow_runs（按创建时间降序）。"""
    for run in runs:
        if run.get("conclusion") in DONE_CONCLUSIONS:
            finished = run_effective_time(run)
            if finished is not None:
                age = (now - finished).total_seconds()
                if age <= RECENT_SUCCESS_SECONDS:
                    return "SKIP", "reason=recent_success age=%.2fh" % (age / 3600)
            break
    for run in runs:
        if run.get("status") in RUNNING_STATES:
            return "SKIP", "reason=in_flight id=%s status=%s" % (run.get("id"), run.get("status"))
    if runs:
        # 规则 3 只看 created_at（「新建」的语义即创建时刻；见模块 docstring 的取舍说明）
        created = parse_time(runs[0].get("created_at"))
        if created is not None and (now - created).total_seconds() <= RECENT_ANY_SECONDS:
            return "SKIP", "reason=recent_run id=%s status=%s conclusion=%s" % (
                runs[0].get("id"),
                runs[0].get("status"),
                runs[0].get("conclusion"),
            )
    return "TRIGGER", "no success within %.1fh" % (RECENT_SUCCESS_SECONDS / 3600)


def main(argv):
    check_only = "--check" in argv
    if "--token-stdin" in argv:
        token = sys.stdin.readline().strip()
    else:
        try:
            token = TOKEN_FILE.read_text(encoding="utf-8").strip()
        except OSError:
            token = ""
    if not token:
        return finish(check_only, 1, "ERROR step=token reason=missing file=%s" % TOKEN_FILE.name)

    status, payload, server_now = None, None, None
    for attempt in range(1, RUNS_ATTEMPTS + 1):
        try:
            status, payload, server_now = call_api(token, "/runs?branch=%s&per_page=20" % BRANCH)
            break
        except (OSError, ValueError) as error:
            if attempt == RUNS_ATTEMPTS:
                return finish(check_only, 1, "ERROR step=runs attempts=%d error=%r" % (attempt, error))
            time.sleep(5 * attempt)
    now = server_now or utc_now()
    if (
        status != 200
        or not isinstance(payload, dict)
        or not isinstance(payload.get("workflow_runs"), list)
    ):
        return finish(check_only, 1, "ERROR step=runs %s" % error_detail(status, payload))

    action, detail = decide(payload["workflow_runs"], now)
    if action == "SKIP":
        return finish(check_only, 0, "SKIP %s" % detail)
    if check_only:
        return finish(check_only, 0, "WOULD_TRIGGER %s" % detail)

    # 触发请求不自动重试：连接若在服务端已受理后断开，重试会多跑一遍；下一班（4 小时后）会再判断。
    try:
        status, payload, _ = call_api(token, "/dispatches", method="POST", body={"ref": BRANCH})
    except (OSError, ValueError) as error:
        return finish(check_only, 1, "ERROR step=dispatch error=%r" % (error,))
    if status != 204:
        return finish(check_only, 1, "ERROR step=dispatch %s" % error_detail(status, payload))
    return finish(check_only, 0, "TRIGGER %s" % detail)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
