#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""exe_online_test.py — E2 exe 联网更新自检（REQUIREMENTS §6 B2/B3/B6/B7、S3/S4/S5 可脚本化部分）。

用法（在仓库根目录）:
    uv run --with openpyxl --with pywin32 python tests/exe_online_test.py

模拟接口：127.0.0.1 上的临时 HTTP 服务（Python 标准库 http.server），经 exe 的
--test-endpoint 钩子接入（该钩子只接受 127.0.0.1，不传时 exe 走正式地址）。

覆盖（每类失败原因的状态文字各断言一次，见 S4）:
    O1  成功更新并合并：新月份延伸、重叠月修订以快照为准、落盘字节一致、
        重启后仍用已落盘快照、用户补录仍在联网快照之上
    O2  查提交号失败（HTTP 403 限额）→ 退回按 @main 取到：状态如实写
        “已取到公共快照（提交号查询受限…可能略有延迟）”，不算失败
    O3  坏数据被拒且原数据不变：表头不对 / 月份乱序 / sha 不符 / last_month 回退
    O4  网络失败保持现状并区分原因：连不上（连接拒绝，a 类）/ 超时（服务挂起，b 类）
    O5  快照不比本地新 → “已是最新”（正常态措辞），数据不变（快照仍落盘：官方修订通道）
    O6  快照可用但 meta.fetch.us_ok=false → 数据照常使用，状态写明
        “美国数据源（FRED/BLS）当时未取到，沿用既有数据”（f 类）
    O7  真实联网冒烟（不带 --test-endpoint，I-2 双态断言，跨“快照发布边界”可复跑）：
        快照已发布 → 成功合并（updated/uptodate）且落盘自洽、重启仍在；未发布/失败
        → 优雅失败，继续显示内置数据、无落盘
    O8  build_snapshot.py：--check 通过；data.csv 与 data/merged/builtin.csv 逐字节一致；
        meta.json 键序固定；notes 覆盖已知数据缺口
    O9  --test-endpoint 钩子只接受 127.0.0.1（其他主机 → 退出码 2）；
        无头 dump 模式不联网（模拟服务收到 0 个请求）
    O10 user_data.csv 含坏行（坏月份/坏数值）：好行仍生效、坏行被报告（状态行 +
        dump-state）、文件未被改写、退出码 0；所有行都坏 → severe 标记（交互弹窗路径）
    O11 --dpi 96 / 144：布局按该 DPI 缩放，几何断言（全部在客户区内、无越界无重叠）
    O12 --zoom / --pan（与滚轮/拖动同一代码路径）：「当前窗口」文字随之变化
    O13（独审 I-1①）「恢复内置数据」名实相符：清补录 + 删快照 + 回退内置 442、
        重启仍内置、手动 --update-now 可重新取回
    O14（独审 M-5）落盘快照损坏：启动状态行说明原因（警示色）并回退内置，
        联网自愈后说明清除
    O15（独审建议 d）预设生效时「自定义起/止」灰显，仅「自定义」可用
    O16（独审 M-4）慢滴流：单次读不超时、整体预算 45s 在流读取中途掐断
    O17（独审 Minor）显式 --from/--to 恰等于默认值：也计为「已设定」（touched）；
        WinForms 值未变化不触发 ValueChanged——同 exe_selftest E1-11 的联网侧
        断言（--update-now 取到末月更靠后的快照后，恰等于新默认值的显式起止
        仍标 touched；无头路径数据在窗口创建前装配完，同会话「再前进」仅交互
        模式可遇，touched→不重置 的后半段由 exe_selftest 各用例覆盖）
    O18（§8 C1/U1/U2/U5）全新电脑首次更新：数据目录不存在（连父级也不存在）→
        --update-now 已更新、目录自动创建、落盘与快照逐字节一致、无 .tmp、
        重启仍用快照；纯 --dump-state（不联网、不更新）之后目录仍未被创建
        （U5 懒创建）。变体：快照不比本地新 + 目录不存在 → 「数据已是最新
        （截至 …）」且照常落盘（U2）
    O19（§8 C2/U4）写不进去时提示可定位：--data-dir 为已存在文件的子路径
        （目录建不出来）→ update_status「更新失败…没能写入本机的数据文件夹…
        已保留现有数据」、update_detail 与悬停提示 update_tooltip 都含数据
        目录完整路径；数据保持内置、无落盘、无 .tmp（异常类型以实测为准，
        断言不绑定类型名）
    截图（scratch/exe/v2/）：更新成功态（本地模拟，注明模拟）/ 已是最新态（模拟）/
    真实联网态（按快照仓库发布状态与实际结果命名：07_更新成功_真实已发布、
    07_已是最新_真实已发布、07_更新失败_真实未发布）；像素断言：强调按钮（独审 b）
    与失败态警示色状态行（独审 c）

所有 exe 运行都带 --data-dir 临时目录（不写真实 %LOCALAPPDATA%）。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import hashlib
import datetime
import http.server
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
EXE = os.path.join(PROJ, "dist", "观澜.exe")
SHOTS = os.path.join(PROJ, "scratch", "exe", "v2")
REPORT = os.path.join(PROJ, "scratch", "exe", "online_selftest_report.json")
BUILTIN_CSV = os.path.join(PROJ, "data", "merged", "builtin.csv")
SERIES = ["中国利率", "中国CPI同比", "美国联邦基金利率", "美国CPI同比"]
BUILTIN_POINTS = {"中国利率": 442, "中国CPI同比": 442, "美国联邦基金利率": 442, "美国CPI同比": 440}
GOOD_SHA = "1" * 40
GOOD_COMMIT = "b" * 40
GOOD_GENERATED_AT = "2026-12-01T10:17:03Z"


# ---------------------------------------------------------------- 工具
def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def mkdata() -> str:
    return tempfile.mkdtemp(prefix="cnus_online_")


def run_exe(args, data_dir, endpoint=None, timeout=120):
    """直接运行 exe（原生 Windows 路径；--data-dir 临时目录，不写真实 %LOCALAPPDATA%）。"""
    cmd = [EXE, "--data-dir", data_dir]
    if endpoint:
        cmd += ["--test-endpoint", endpoint]
    cmd += list(args)
    return subprocess.run(cmd, capture_output=True, timeout=timeout)


def dump(args, data_dir, endpoint=None, timeout=120):
    p = run_exe(list(args) + ["--dump-state"], data_dir, endpoint, timeout)
    assert p.returncode == 0, "dump-state 退出码 %d: %r" % (p.returncode, p.stderr[-300:])
    return json.loads(p.stdout.decode("utf-8"))


def dump_update(data_dir, endpoint=None, timeout=120):
    """--update-now + --dump-state：与「更新数据」按钮同一代码路径后输出状态。"""
    return dump(["--update-now"], data_dir, endpoint, timeout)


# ---------------------------------------------------------------- 模拟服务
class _QuietHTTPServer(http.server.ThreadingHTTPServer):
    cfg: dict          # (code|"HANG", body) per interface — dynamically attached
    hits: list         # request paths seen
    def handle_error(self, request, client_address):
        pass  # 客户端超时断开后的发送错误等：静音（不掩盖断言，见各步骤的 PASS）


class MockServer:
    """127.0.0.1 临时 HTTP 服务，模拟 api.github.com（查提交号）与 cdn.jsdelivr.net（快照）。
    cfg 键：sha / data / meta → (http状态码|"HANG", bytes|str)；hits 记录收到的请求数。
    cfg/hits 挂在 httpd 上（Handler 经 self.server 访问同一对象）。"""

    def __init__(self):
        self.httpd = _QuietHTTPServer(("127.0.0.1", 0), _Handler)
        self.httpd.cfg = {}
        self.httpd.hits = []
        self.port = self.httpd.server_address[1]
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    @property
    def cfg(self):
        return self.httpd.cfg

    @cfg.setter
    def cfg(self, value):
        self.httpd.cfg = value

    @property
    def hits(self):
        return self.httpd.hits

    @property
    def endpoint(self) -> str:
        return "http://127.0.0.1:%d" % self.port

    def stop(self):
        self.httpd.shutdown()
        self.httpd.server_close()


class _Handler(http.server.BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):  # 静音
        pass

    def do_GET(self):
        srv = self.server
        srv.hits.append(self.path)
        cfg = srv.cfg
        try:
            if self.path == "/repos/FARFMS/cn-us-rates-cpi-data/commits/main":
                self._serve(cfg.get("sha", (404, "Not Found")))
                return
            m = re.match(r"^/gh/FARFMS/cn-us-rates-cpi-data@([^/]+)/(data\.csv|meta\.json)$", self.path)
            if m:
                self._serve(cfg.get("meta" if m.group(2) == "meta.json" else "data", (404, "Not Found")))
                return
            self._serve((404, "Not Found"))
        except Exception:
            pass  # 客户端超时断开后的发送失败：无需处理

    def _serve(self, spec):
        code, body = spec
        if code == "HANG":
            time.sleep(90)   # 不响应：逼出 exe 的连接/读取超时
            return
        if code == "DRIP":
            # 慢滴流（独审 M-4 用例）：先发响应头与一小段正文，然后每 5 秒滴 1 字节
            # ——单次读都在 10s 读写超时内，只有整体预算能掐断
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", "999999")
            self.end_headers()
            try:
                self.wfile.write(body)
                self.wfile.flush()
                while True:
                    time.sleep(5)
                    self.wfile.write(b"x")
                    self.wfile.flush()
            except Exception:
                return
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


# ---------------------------------------------------------------- 快照构造
def _builtin_lines():
    with open(BUILTIN_CSV, "rb") as f:
        return f.read().decode("utf-8").rstrip("\n").split("\n")


def make_meta(data: bytes, rows: int, last_month: str, cn_ok=True, us_ok=True,
              bad_sha=False, generated=GOOD_GENERATED_AT, commit=GOOD_COMMIT):
    sha = sha256_bytes(data)
    if bad_sha:
        sha = ("0" if sha[0] != "0" else "1") + sha[1:]
    return json.dumps({
        "schema": 1,
        "generated_at": generated,
        "source_commit": commit,
        "rows": rows,
        "last_month": last_month,
        "data_sha256": sha,
        "fetch": {"cn_ok": cn_ok, "us_ok": us_ok},
        "notes": ["美国CPI同比缺 2025-10（官方未发布），故 2026-10 同比为空"],
    }, ensure_ascii=False, indent=2).encode("utf-8")


def snap_ok(extra_row="2026-11,3.10,0.9,3.88,2.9", revise_2026_10="3.05", us_ok=True):
    """好快照：内置数据 + 2026-10 修订（3.0→3.05）+ 新月份 2026-11。"""
    lines = _builtin_lines()
    out = [lines[0]]
    for ln in lines[1:]:
        if revise_2026_10 is not None and ln.startswith("2026-10,"):
            p = ln.split(",")
            p[1] = revise_2026_10
            ln = ",".join(p)
        out.append(ln)
    if extra_row:
        out.append(extra_row)
    data = ("\n".join(out) + "\n").encode("utf-8")
    return data, make_meta(data, len(out) - 1, out[-1].split(",")[0], us_ok=us_ok)


def snap_builtin_asis():
    """与内置完全相同（last_month 2026-10）→ “已是最新”。"""
    data = ("\n".join(_builtin_lines()) + "\n").encode("utf-8")
    lines = _builtin_lines()
    return data, make_meta(data, len(lines) - 1, lines[-1].split(",")[0])


def snap_truncated(last="2026-09"):
    """截到 2026-09 的旧快照（sha 正确）→ last_month 回退被拒。"""
    lines = _builtin_lines()
    keep = [lines[0]] + [l for l in lines[1:] if l.split(",")[0] <= last]
    data = ("\n".join(keep) + "\n").encode("utf-8")
    return data, make_meta(data, len(keep) - 1, keep[-1].split(",")[0])


def untouched(d):
    """目录里没有任何联网落盘文件。"""
    return (not os.path.exists(os.path.join(d, "online_data.csv"))
            and not os.path.exists(os.path.join(d, "online_meta.json")))


def ref_points(st):
    return {k: st["series"][k]["points"] for k in SERIES}


# ---------------------------------------------------------------- 步骤
def step_success(rep, srv):
    """O1 成功更新并合并（新月份 + 重叠月修订 + 落盘字节一致 + 重启仍用 + 补录最上层）。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx10 = st["table"]["months"].index("2026-10")
    ok = (st["months_count"] == 443 and st["last_data_month"] == "2026-11"
          and st["online"]["status_kind"] == "updated"
          and st["update_status_color"] == "normal"          # 成功态保持灰（独审 c）
          and st["custom_range_enabled"] is False            # 预设生效（独审 d）
          and st["online"]["last_month"] == "2026-11")
    ok = ok and st["online"]["generated_at"] == GOOD_GENERATED_AT
    ok = ok and st["online"]["source_commit"] == GOOD_COMMIT
    ok = ok and "已更新" in st["online"]["status"] and "来源：公共数据快照" in st["online"]["status"]
    ok = ok and abs(st["table"]["中国利率"][idx10] - 3.05) < 1e-9        # 重叠月修订以快照为准
    ok = ok and abs(st["table"]["中国利率"][-1] - 3.10) < 1e-9            # 新月份延伸
    ok = ok and st["cards"][0]["value_text"] == "3.10" and st["cards"][0]["month_text"] == "最新 2026-11"
    ok = ok and st["window_text"] == "1990-01 ~ 2026-11"
    ok = ok and st["update_button"]["enabled"] is True
    disk = open(os.path.join(d, "online_data.csv"), "rb").read()
    ok = ok and disk == data                                              # 落盘字节与快照一致
    # 重启：不再联网（无 --update-now），仍用已落盘快照
    srv.hits.clear()
    st2 = dump([], d, srv.endpoint)
    persisted = (st2["months_count"] == 443 and st2["online"]["last_month"] == "2026-11"
                 and abs(st2["table"]["中国利率"][-1] - 3.10) < 1e-9)
    no_net = len(srv.hits) == 0                                           # 无头 dump 模式不联网
    ok = ok and persisted and no_net
    # 用户补录仍在联网快照之上（合并顺序：内置 → 联网 → 补录）
    st3 = dump(["--add", "2026-12;3.2;;;"], d, srv.endpoint)
    user_top = (st3["months_count"] == 444 and abs(st3["table"]["中国利率"][-1] - 3.20) < 1e-9
                and abs(st3["table"]["中国利率"][-2] - 3.10) < 1e-9)
    ok = ok and user_top
    rep["success"] = {
        "status": st["online"]["status"], "months": st["months_count"],
        "revise_2026_10": st["table"]["中国利率"][idx10], "new_month_value": st["table"]["中国利率"][-1],
        "card0": st["cards"][0], "persisted_after_restart": persisted,
        "no_network_in_headless_dump": no_net, "user_row_above_online": user_top,
        "disk_bytes_equal_snapshot": disk == data, "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_sha_refused_fallback(rep, srv):
    """O2 查提交号 403 → 退回按 @main 取到，状态如实说明（c 类，不算失败）。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (403, "API rate limit exceeded"), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    ok = (st["months_count"] == 443 and st["online"]["status_kind"] == "updated"
          and st["update_status_color"] == "normal"          # 降级取到数据：可用，正常灰
          and "已取到公共快照" in st["online"]["status"]
          and "提交号查询受限" in st["online"]["status"]
          and "可能略有延迟" in st["online"]["status"])
    rep["sha_refused_fallback"] = {
        "sha_http": 403, "status": st["online"]["status"], "months": st["months_count"],
        "used_main_ref": any("@main/" in h for h in srv.hits), "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_bad_content(rep, srv):
    """O3 坏数据被拒且原数据不变（d 类）：表头 / 乱序 / sha 不符。"""
    data, meta = snap_ok()
    lines = data.decode("utf-8").rstrip("\n").split("\n")
    per = {}
    ok_all = True

    cases = []

    # 表头不对
    bad_h = ("\n".join(["month,cn_rate,cn_cpi,us_ff,us_cpiX"] + lines[1:]) + "\n").encode("utf-8")
    cases.append(("bad_header", bad_h, meta))
    # 月份乱序（2026-10 与 2026-09 两行交换）
    swapped = list(lines)
    i9 = next(i for i, l in enumerate(swapped) if l.startswith("2026-09,"))
    i10 = next(i for i, l in enumerate(swapped) if l.startswith("2026-10,"))
    swapped[i9], swapped[i10] = swapped[i10], swapped[i9]
    bad_order = ("\n".join(swapped) + "\n").encode("utf-8")
    m_order = make_meta(bad_order, len(swapped) - 1, swapped[-1].split(",")[0])
    cases.append(("bad_month_order", bad_order, m_order))
    # sha 不符（好数据 + 坏 sha 的 meta）
    bad_sha_meta = make_meta(data, len(lines) - 1, lines[-1].split(",")[0], bad_sha=True)
    cases.append(("sha_mismatch", data, bad_sha_meta))
    # 月份跳月（独审 M-6：删掉 2020-06 一行——结构完好但中间缺月）
    gapped = [l for l in lines if not l.startswith("2020-06,")]
    bad_gap = ("\n".join(gapped) + "\n").encode("utf-8")
    m_gap = make_meta(bad_gap, len(gapped) - 1, gapped[-1].split(",")[0])
    cases.append(("month_gap", bad_gap, m_gap))
    # 未来月（独审 M-6 + N-2：追加**连续**的未来月序列，连续性放行、
    # 真正踩到“末月晚于当前月+2 容差上限”分支——原用例 2026-11 后直接跳 2027-06，
    # 先被连续性拦下，上界分支是死路）
    today = datetime.date.today()
    last_y, last_m = map(int, lines[-1].split(",")[0].split("-"))
    y, m = last_y, last_m + 1                   # 好快照末月的下一月，保证严格递增且连续
    if m > 12:
        y, m = y + 1, 1
    # 余量取 +4（原 +3，独审 Minor）：exe 侧容差是“当前月 + 2”（SnapshotCsv.
    # FutureMonthTolerance），而本行的 today 在测试进程里取——若两次取“今天”恰好跨过
    # 月界（秒级窗口，约 1e-7 概率），exe 的容差上限会比构造时高 1 个月，+3 构造出的
    # 末月恰好不越界，快照会被误收、本用例偶发失败。+4 保证即使 exe 的“当前月”晚
    # 1 个月，末月仍严格超过容差上限，同一拒绝分支（未来月）稳定触发；断言本身
    # （分类、文案、数据不变、不落盘）不变，只是构造的未来月尾巴多 1 个月。
    limit = (today.year * 12 + today.month) + 4   # 超过“当前月 + 2”容差至少 1 个月，必越界
    fut = []
    while y * 12 + m <= limit:
        fut.append("%04d-%02d,3.0,1.0,3.0,2.0" % (y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    future = list(lines) + fut
    bad_future = ("\n".join(future) + "\n").encode("utf-8")
    m_future = make_meta(bad_future, len(future) - 1, future[-1].split(",")[0])
    cases.append(("future_month", bad_future, m_future))

    for name, bad_data, bad_meta in cases:
        srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, bad_data), "meta": (200, bad_meta)}
        d = mkdata()
        st = dump_update(d, srv.endpoint)
        ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
              and st["online"]["status_kind"] == "bad_content"
              and st["update_status_color"] == "warn"      # 独审 c：拒收态警示色
              and "校验未通过" in st["online"]["status"]
              and untouched(d))
        if name == "future_month":          # N-2：断言确实由末月上界分支拒绝（非连续性）
            ok = ok and "未来月" in st["online"]["status"] and "容差上限" in st["online"]["status"]
        per[name] = {"status": st["online"]["status"], "months": st["months_count"],
                     "online_files_written": not untouched(d), "PASS": ok}
        ok_all = ok_all and ok
        shutil.rmtree(d, ignore_errors=True)

    # last_month 回退：先成功更新到 2026-11，再喂 2026-09 的旧快照
    good_data, good_meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, good_data), "meta": (200, good_meta)}
    d = mkdata()
    st0 = dump_update(d, srv.endpoint)
    old_data, old_meta = snap_truncated("2026-09")
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, old_data), "meta": (200, old_meta)}
    st1 = dump_update(d, srv.endpoint)
    disk = open(os.path.join(d, "online_data.csv"), "rb").read()
    ok = (st0["months_count"] == 443 and st1["months_count"] == 443
          and st1["online"]["status_kind"] == "stale"
          and "比当前数据旧" in st1["online"]["status"]
          and disk == good_data
          and st1["online"]["last_month"] == "2026-11")
    per["last_month_rollback"] = {
        "status": st1["online"]["status"], "months": st1["months_count"],
        "disk_snapshot_unchanged": disk == good_data, "PASS": ok,
    }
    ok_all = ok_all and ok
    rep["bad_content"] = {"cases": per, "PASS": ok_all}
    shutil.rmtree(d, ignore_errors=True)
    return ok_all


def step_net_failures(rep, srv):
    """O4 网络失败保持现状并区分原因：连不上（a）/ 超时（b）。"""
    d = mkdata()
    # 连不上：连接被拒绝（端口 9 无服务）——不经过模拟服务
    st = dump_update(d, "http://127.0.0.1:9")
    ok_a = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
            and st["online"]["status_kind"] == "unreachable"
            and "无法连接网络" in st["online"]["status"]
            and untouched(d))
    rep["net_unreachable"] = {"status": st["online"]["status"], "months": st["months_count"],
                              "PASS": ok_a}
    shutil.rmtree(d, ignore_errors=True)

    # 超时：服务接受连接但不响应（挂起）→ sha 超时 15s + data 超时 15s
    srv.cfg = {"sha": ("HANG", b""), "data": ("HANG", b""), "meta": ("HANG", b"")}
    d = mkdata()
    t0 = time.time()
    st = dump_update(d, srv.endpoint, timeout=120)
    elapsed = time.time() - t0
    ok_b = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
            and st["online"]["status_kind"] == "timeout"
            and "超时" in st["online"]["status"]
            and untouched(d)
            and st["update_status_color"] == "warn"      # 独审 c：失败态警示色
            and elapsed < 60.0)                          # 独审 M-4：双超时+预算兜底，不得无限等
    rep["net_timeout"] = {"status": st["online"]["status"], "months": st["months_count"],
                          "elapsed_s": round(elapsed, 1), "status_color": st["update_status_color"],
                          "PASS": ok_b}
    shutil.rmtree(d, ignore_errors=True)

    # 慢滴流（独审 M-4）：响应头正常、正文每 5 秒滴 1 字节——单次读不超时（<10s）
    # 但整体预算（45s）必须在流读取中途掐断，不能无限拖
    srv.cfg = {"sha": (200, GOOD_SHA), "data": ("DRIP", b"month,cn_rate"), "meta": (404, b"")}
    d = mkdata()
    t0 = time.time()
    st = dump_update(d, srv.endpoint, timeout=120)
    drip_elapsed = time.time() - t0
    ok_c = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
            and st["online"]["status_kind"] == "timeout"
            and "总时长超限" in st["online"]["status"]      # N-1：预算文案直达用户，不再被吞
            and 30.0 <= drip_elapsed <= 75.0
            and untouched(d))
    rep["net_drip_budget"] = {"status": st["online"]["status"], "months": st["months_count"],
                              "elapsed_s": round(drip_elapsed, 1),
                              "note": "预算 45s 生效（流读取中途截止），文案为总时长超限专属（N-1/N-3）", "PASS": ok_c}
    shutil.rmtree(d, ignore_errors=True)
    return ok_a and ok_b and ok_c


def step_uptodate(rep, srv):
    """O5 快照不比本地新 → “已是最新”（e 类，正常态）；数据不变，快照仍落盘。"""
    data, meta = snap_builtin_asis()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
          and st["online"]["status_kind"] == "uptodate"
          and st["update_status_color"] == "normal"          # “已是最新”是正常态（独审 c/e）
          and "已是最新" in st["online"]["status"]
          and os.path.exists(os.path.join(d, "online_data.csv")))
    rep["uptodate"] = {"status": st["online"]["status"], "months": st["months_count"],
                       "snapshot_written_anyway": os.path.exists(os.path.join(d, "online_data.csv")),
                       "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_partial_source(rep, srv):
    """O6 meta.fetch.us_ok=false → 数据照常用 + 写明哪一家未取到（f 类）。"""
    data, meta = snap_ok(us_ok=False)
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    ok = (st["months_count"] == 443 and st["online"]["status_kind"] == "updated"
          and st["online"]["us_ok"] is False and st["online"]["cn_ok"] is True
          and "美国数据源（FRED/BLS）当时未取到" in st["online"]["status"]
          and "沿用既有数据" in st["online"]["status"])
    rep["partial_source"] = {"status": st["online"]["status"], "months": st["months_count"],
                             "us_ok": st["online"]["us_ok"], "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_user_bad_csv(rep):
    """O10 user_data.csv 坏行容错（独审修订 1）：坏行跳过、好行生效、不改写文件、rc 0。"""
    d = mkdata()
    csv_text = ("month,cn_rate,cn_cpi,us_ff,us_cpi\r\n"
                "2026-11,3.10,0.9,3.88,2.9\r\n"
                "20X6-01,1,2,3,4\r\n"
                "2020-01,abc,,,\r\n")
    csv_bytes = csv_text.encode("utf-8")
    path = os.path.join(d, "user_data.csv")
    with open(path, "wb") as f:
        f.write(csv_bytes)
    p = run_exe(["--dump-state"], d)
    ok = p.returncode == 0
    st = json.loads(p.stdout.decode("utf-8")) if ok else {}
    ok = ok and st.get("months_count") == 443            # 好行 2026-11 生效，两行坏行不生效
    ok = ok and st.get("user_rows") == 1
    ok = ok and st.get("table", {}).get("中国利率") is not None
    if ok:
        ok = abs(st["table"]["中国利率"][-1] - 3.10) < 1e-9
        ok = ok and st["table"]["months"][-1] == "2026-11"
    bad = st.get("user_data", {}).get("bad_lines", [])
    ok = ok and len(bad) == 2 and any("第 3 行" in b for b in bad) and any("第 4 行" in b for b in bad)
    ok = ok and "20X6-01" in bad[0] and "abc" in bad[1]
    ok = ok and st.get("user_data", {}).get("severe") is False
    ok = ok and "用户数据第 3、4 行格式不对" in st.get("update_status", "")   # 状态行说明
    with open(path, "rb") as f:
        after = f.read()
    ok = ok and after == csv_bytes                        # 文件未被改写
    rep["user_bad_csv"] = {
        "rc": p.returncode, "months": st.get("months_count"), "user_rows": st.get("user_rows"),
        "bad_lines": bad, "update_status": st.get("update_status"),
        "file_unchanged": after == csv_bytes, "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)

    # 所有行都坏 → severe（交互模式弹窗路径；dump 里标记）
    d2 = mkdata()
    all_bad = ("month,cn_rate,cn_cpi,us_ff,us_cpi\r\n20X6-01,1,2,3,4\r\n2021-05,x,,,\r\n").encode("utf-8")
    path2 = os.path.join(d2, "user_data.csv")
    with open(path2, "wb") as f:
        f.write(all_bad)
    p2 = run_exe(["--dump-state"], d2)
    st2 = json.loads(p2.stdout.decode("utf-8")) if p2.returncode == 0 else {}
    ok2 = (p2.returncode == 0 and st2.get("months_count") == 442
           and st2.get("user_data", {}).get("severe") is True
           and len(st2.get("user_data", {}).get("bad_lines", [])) == 2)
    with open(path2, "rb") as f:
        ok2 = ok2 and f.read() == all_bad
    rep["user_bad_csv"]["all_rows_bad"] = {
        "rc": p2.returncode, "months": st2.get("months_count"),
        "severe": st2.get("user_data", {}).get("severe"), "PASS": ok2,
    }
    shutil.rmtree(d2, ignore_errors=True)
    return ok and ok2


def _geometry_ok(st):
    """与 exe_selftest 同口径的几何断言：全部在客户区内、无越界、无重叠（卡片内
    文字 ⊂ 卡片、plot ⊂ chart 白名单）。"""
    ub = st["ui_bounds"]
    cw, ch = st["client_size"]
    for k, r in ub.items():
        x, y, w, h = r
        if x < 0 or y < 0 or x + w > cw + 2 or y + h > ch + 2:
            return False, "outside: " + k

    def parent_of(k):
        if k.startswith("card") and "_" in k:
            return k.split("_")[0]
        if k == "plot":
            return "chart"
        return None

    keys = list(ub.keys())
    for i in range(len(keys)):
        for j in range(i + 1, len(keys)):
            a, b = keys[i], keys[j]
            ra, rb = ub[a], ub[b]
            ax1, ay1, ax2, ay2 = ra[0], ra[1], ra[0] + ra[2], ra[1] + ra[3]
            bx1, by1, bx2, by2 = rb[0], rb[1], rb[0] + rb[2], rb[1] + rb[3]
            ix = max(0, min(ax2, bx2) - max(ax1, bx1))
            iy = max(0, min(ay2, by2) - max(ay1, by1))
            if ix > 2 and iy > 2:
                pa, pb = parent_of(a), parent_of(b)
                if pa == b or pb == a:
                    continue
                return False, "overlap: %s/%s" % (a, b)
    return True, ""


def step_dpi_geometry(rep):
    """O11 --dpi 强制布局（独审修订 4）：96 与 144 下布局不越界、不重叠。"""
    per = {}
    ok_all = True
    for dpi in (96, 144):
        d = mkdata()
        st = dump(["--dpi", str(dpi)], d)
        geo_ok, why = _geometry_ok(st)
        scaled = (st["dpi"] == dpi
                  and abs(st["client_size"][0] - dpi * 1180 / 96) <= 2
                  and abs(st["client_size"][1] - dpi * 780 / 96) <= 2)
        ok = geo_ok and scaled
        per["dpi_%d" % dpi] = {"client_size": st["client_size"], "scaled": scaled,
                               "geometry": why if why else "ok", "PASS": ok}
        ok_all = ok_all and ok
        shutil.rmtree(d, ignore_errors=True)
    rep["dpi_geometry"] = {"cases": per, "PASS": ok_all}
    return ok_all


def step_zoom_pan(rep):
    """O12 --zoom/--pan（独审修订 5）：视图缩放/平移反映到「当前窗口」文字。"""
    d = mkdata()
    base = dump(["--view", "1y"], d)
    zoomed = dump(["--view", "1y", "--zoom", "4"], d)
    panned = dump(["--view", "1y", "--pan", "260"], d)
    zt, pt, bt = zoomed["window_text"], panned["window_text"], base["window_text"]
    zm = zoomed["table"]["months"]
    zspan = zm.index(zt.split(" ~ ")[1]) - zm.index(zt.split(" ~ ")[0]) + 1
    # zoom 4：1 年窗口 11 个月 → 可见约 3 个月
    ok_z = (zt != bt and 2 <= zspan <= 4 and zoomed["months_count"] == 442)
    # pan 260px（绘图区约 1000px 量级）：视图左移约 2-3 个月
    pan_start = pt.split(" ~ ")[0]
    ok_p = (pt != bt and pan_start < bt.split(" ~ ")[0])
    rep["zoom_pan"] = {
        "base": bt, "after_zoom4": zt, "zoom_visible_months": zspan,
        "after_pan260": pt, "PASS": ok_z and ok_p,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok_z and ok_p


def step_reset_semantics(rep, srv):
    """O13（独审 I-1①）：「恢复内置数据」名实相符——清补录 + 删快照 + 回退内置；
    之后手动更新可重新取回。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st0 = dump_update(d, srv.endpoint)
    ok0 = st0["months_count"] == 443 and st0["online"]["last_month"] == "2026-11"
    # 补录一行再重置：两条用户痕迹与快照都应消失，回到纯内置 442
    st1 = dump(["--add", "2026-12;3.2;;;", "--reset-user-data"], d, srv.endpoint)
    files_gone_after_reset = (not os.path.exists(os.path.join(d, "online_data.csv"))
                              and not os.path.exists(os.path.join(d, "online_meta.json")))
    ok1 = (st1["months_count"] == 442 and ref_points(st1) == BUILTIN_POINTS
           and files_gone_after_reset
           and not os.path.exists(os.path.join(d, "online_meta.json"))
           and st1["online"]["last_month"] is None
           and st1["online"]["discarded"] is True
           and st1["online"]["status"] is None
           and st1["user_rows"] == 0)
    # 重启（不联网）：仍是内置 442（快照删除是持久行为）
    srv.hits.clear()
    st2 = dump([], d, srv.endpoint)
    ok2 = st2["months_count"] == 442 and len(srv.hits) == 0
    # 手动「更新数据」（--update-now 同一路径）可重新取回：快照重新采纳、discarded 复位
    st3 = dump_update(d, srv.endpoint)
    ok3 = (st3["months_count"] == 443 and st3["online"]["last_month"] == "2026-11"
           and st3["online"]["discarded"] is False)
    ok = ok0 and ok1 and ok2 and ok3
    rep["reset_semantics"] = {
        "after_update": st0["months_count"], "after_reset": st1["months_count"],
        "online_files_deleted": files_gone_after_reset,
        "discarded_flag": st1["online"]["discarded"], "restart_stays_builtin": st2["months_count"],
        "manual_refetch_works": st3["months_count"], "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_local_corrupt(rep, srv):
    """O14（独审 M-5）：已落盘快照损坏 → 启动时不再静默：状态行说明原因并回退内置，
    且能被下一次联网自愈。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st0 = dump_update(d, srv.endpoint)
    # 篡改已落盘的 data.csv 一个字节（sha 不再匹配）→ 下次启动应忽略并说明
    path = os.path.join(d, "online_data.csv")
    raw = bytearray(open(path, "rb").read())
    raw[raw.index(b"1990-01") + 8] = ord("X")
    open(path, "wb").write(bytes(raw))
    st1 = dump([], d, srv.endpoint)          # 不联网的纯启动
    ok1 = (st1["months_count"] == 442 and ref_points(st1) == BUILTIN_POINTS
           and st1["online"]["local_corrupt"] is not None
           and "本地快照已损坏" in st1["update_status"]
           and "已改用内置数据" in st1["update_status"]
           and st1["update_status_color"] == "warn"
           and os.path.exists(path))         # 坏文件留在盘上（不擅自改写/删除）
    # 联网自愈：再次更新成功 → 损坏说明清除、快照重新采纳
    st2 = dump_update(d, srv.endpoint)
    ok2 = (st2["months_count"] == 443 and st2["online"]["local_corrupt"] is None
           and st2["online"]["last_month"] == "2026-11")
    ok = st0["months_count"] == 443 and ok1 and ok2
    rep["local_corrupt"] = {
        "corrupt_reason": st1["online"]["local_corrupt"], "update_status": st1["update_status"],
        "status_color": st1["update_status_color"], "months_after_corrupt": st1["months_count"],
        "healed_after_update": st2["months_count"], "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_fresh_dir_update(rep, srv):
    """O18（§8 C1/U1/U2/U5）：全新电脑首次更新——数据目录不存在也能成功。

    - 先跑纯 --dump-state（不联网、不更新）：目录仍未被创建（U5 懒创建——
      修复不得引入「一启动就建空目录」的副作用）；
    - --update-now --dump-state：已更新、数据到快照末月、目录自动创建、
      online_data.csv / online_meta.json 与快照逐字节一致、无 .tmp 残留、
      成功时 update_detail 为空（C2）；随后不带 --update-now 重启仍用快照
      （且无头 dump 不联网）；
    - 变体（U2）：快照不比本地新 + 目录不存在 → 「数据已是最新（截至 …）」
      且照常落盘（官方修订通道不因目录缺失而断）。
    """
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    base = tempfile.mkdtemp(prefix="cnus_o18_")
    d = os.path.join(base, "fresh", "deep")   # 目录连同父级都不存在

    # U5：不联网、不更新的运行之后，不存在的数据目录仍未被创建
    srv.hits.clear()
    st_pre = dump([], d, srv.endpoint)
    lazy_kept = (not os.path.exists(d) and st_pre["months_count"] == 442
                 and len(srv.hits) == 0)

    st = dump_update(d, srv.endpoint)
    dir_created = os.path.isdir(d)
    files = sorted(os.listdir(d)) if dir_created else []
    disk_data = open(os.path.join(d, "online_data.csv"), "rb").read() \
        if "online_data.csv" in files else b""
    disk_meta = open(os.path.join(d, "online_meta.json"), "rb").read() \
        if "online_meta.json" in files else b""
    # 重启（不带 --update-now）：仍用已落盘快照；无头 dump 不联网
    srv.hits.clear()
    st2 = dump([], d, srv.endpoint)
    restart_kept = (st2["months_count"] == 443 and st2["online"]["last_month"] == "2026-11"
                    and abs(st2["table"]["中国利率"][-1] - 3.10) < 1e-9
                    and len(srv.hits) == 0)
    ok = (lazy_kept
          and st["months_count"] == 443 and st["last_data_month"] == "2026-11"
          and st["online"]["status_kind"] == "updated"
          and st["update_status_color"] == "normal"
          and dir_created
          and files == ["online_data.csv", "online_meta.json"]    # 无 .tmp、无多余文件
          and disk_data == data and disk_meta == meta
          and st.get("update_detail") == ""                        # 成功时详情为空（C2）
          and restart_kept)
    rep["fresh_dir_update"] = {
        "data_dir": d, "lazy_dir_not_created_after_headless_dump": lazy_kept,
        "status": st["online"]["status"], "months": st["months_count"],
        "dir_created": dir_created, "files": files,
        "disk_bytes_equal_snapshot": disk_data == data and disk_meta == meta,
        "update_detail_empty_on_success": st.get("update_detail") == "",
        "restart_persisted_no_network": restart_kept, "PASS": ok,
    }
    shutil.rmtree(base, ignore_errors=True)

    # 变体（U2）：快照不比本地新 + 目录不存在 → 「数据已是最新（截至 …）」且落盘
    data2, meta2 = snap_builtin_asis()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data2), "meta": (200, meta2)}
    base2 = tempfile.mkdtemp(prefix="cnus_o18v_")
    d2 = os.path.join(base2, "uptodate", "deep")
    st3 = dump_update(d2, srv.endpoint)
    written = (os.path.isdir(d2)
               and open(os.path.join(d2, "online_data.csv"), "rb").read() == data2)
    ok_v = (st3["online"]["status_kind"] == "uptodate"
            and "数据已是最新" in st3["online"]["status"]
            and "截至" in st3["online"]["status"]
            and st3["months_count"] == 442
            and written)
    rep["fresh_dir_update"]["uptodate_variant"] = {
        "data_dir": d2, "status": st3["online"]["status"], "months": st3["months_count"],
        "dir_created": os.path.isdir(d2), "snapshot_written": written, "PASS": ok_v,
    }
    shutil.rmtree(base2, ignore_errors=True)
    return ok and ok_v


def step_unwritable_dir(rep, srv):
    """O19（§8 C2/U4）：仍写不进去时提示可定位。

    --data-dir 用「已存在文件的子路径」（目录建不出来）。断言：update_status
    含「更新失败」「没能写入本机的数据文件夹」「已保留现有数据」（新文案；
    异常类型以实测为准，断言不绑定类型名）；update_detail 与状态行悬停提示
    （update_tooltip）都含数据目录完整路径；数据保持内置；无落盘、无 .tmp。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    base = tempfile.mkdtemp(prefix="cnus_o19_")
    blocker = os.path.join(base, "blocker")   # 已存在的普通文件
    with open(blocker, "wb") as f:
        f.write(b"x")
    d = blocker + "\\sub"                     # 文件的子路径 → 目录建不出来
    before = sorted(os.listdir(base))
    st = dump_update(d, srv.endpoint)
    after = sorted(os.listdir(base))
    detail = st.get("update_detail") or ""
    tip = st.get("update_tooltip") or ""
    ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
          and st["online"]["status_kind"] == "error"
          and st["update_status_color"] == "warn"
          and "更新失败" in st["update_status"]
          and "没能写入本机的数据文件夹" in st["update_status"]
          and "已保留现有数据" in st["update_status"]
          and d in detail                     # 详情含数据目录完整路径（--dump-state ②）
          and tip == detail and d in tip      # 悬停状态行同见（①），同源同文
          and not os.path.isdir(d)
          and after == before)                 # 无落盘、无 .tmp（目录树无任何新文件）
    rep["unwritable_dir"] = {
        "data_dir": d, "status": st["online"]["status"],
        "update_status": st["update_status"],
        "update_detail": detail, "update_tooltip": tip,
        "months": st["months_count"], "status_color": st["update_status_color"],
        "base_contents": after, "PASS": ok,
    }
    shutil.rmtree(base, ignore_errors=True)
    return ok


def month_add(ym, n):
    """年月字符串加减 n 个月（与 exe_selftest 同一写法）。"""
    y, m = int(ym[:4]), int(ym[5:7])
    t = y * 12 + (m - 1) + n
    return "%04d-%02d" % (t // 12, t % 12 + 1)


def step_ui_state(rep, srv):
    """O15（独审建议 d）：预设生效时「自定义起/止」灰显，仅「自定义」可用。
    O17（独审 Minor）：显式 --from/--to 恰等于（更新后的）默认值也计为「已设定」。"""
    d = mkdata()
    st10 = dump(["--view", "10y"], d)
    stc = dump(["--view", "custom", "--from", "2020-03", "--to", "2024-07"], d)
    ok = (st10["custom_range_enabled"] is False
          and stc["custom_range_enabled"] is True
          and stc["window_text"] == "2020-03 ~ 2024-07")
    rep["ui_state"] = {
        "preset_10y_custom_enabled": st10["custom_range_enabled"],
        "custom_view_enabled": stc["custom_range_enabled"],
        "custom_window": stc["window_text"], "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)

    # O17：--update-now 先把数据推进到 2026-11（窗口创建前完成），再以恰等于
    # 新默认值（2016-12 ~ 2026-11）的显式 --from/--to 启动——修复前 ValueChanged
    # 不来、touched 为 false（该侧将被同会话内后续数据前进移走），修复后为 true。
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d2 = mkdata()
    last = "2026-11"
    eq_from, eq_to = month_add(last, -119), last
    st2 = dump(["--view", "custom", "--from", eq_from, "--to", eq_to, "--update-now"],
               d2, srv.endpoint)
    ok17 = (st2["months_count"] == 443
            and st2["online"]["status_kind"] == "updated"
            and st2["window_text"] == "%s ~ %s" % (eq_from, eq_to)
            and st2["custom_from_touched"] is True
            and st2["custom_to_touched"] is True)
    rep["ui_state"]["explicit_equal_default_touched"] = {
        "from": eq_from, "to": eq_to, "window": st2["window_text"],
        "status_kind": st2["online"]["status_kind"],
        "from_touched": st2["custom_from_touched"],
        "to_touched": st2["custom_to_touched"], "PASS": ok17,
    }
    rep["ui_state"]["PASS"] = ok and ok17
    shutil.rmtree(d2, ignore_errors=True)
    return ok and ok17


def step_real_smoke(rep):
    """O7 真实联网冒烟（独审 I-2：双态断言，跨“快照发布边界”可复跑）：
    - 未发布态：优雅失败（分类状态文字）、数据保持内置、无落盘；
    - 已发布态：成功合并（updated/uptodate）、落盘字节与 meta 的 sha256 一致、
      meta.rows == 实际月数、重启后仍在。
    两态共同断言：rc=0、现有数据不被破坏（首月 1990-01、月数 ≥ 内置、四系列点数不减少）。
    先用 GitHub contents API（只读）探测仓库是否已发布 data.csv 供报告记录。"""
    published_probe = "unknown"
    try:
        req = urllib.request.Request(
            "https://api.github.com/repos/FARFMS/cn-us-rates-cpi-data/contents/data.csv",
            headers={"User-Agent": "cnus-online-test", "Accept": "application/vnd.github+json"})
        with urllib.request.urlopen(req, timeout=15) as r:
            published_probe = "published" if r.status == 200 else "no(%d)" % r.status
    except urllib.error.HTTPError as e:
        published_probe = "no(%d)" % e.code
    except Exception as e:                     # noqa: BLE001 - 探测失败不阻断断言
        published_probe = "probe-error(%s)" % type(e).__name__

    d = mkdata()
    t0 = time.time()
    p = run_exe(["--update-now", "--dump-state"], d, None, timeout=120)
    elapsed = time.time() - t0
    st = json.loads(p.stdout.decode("utf-8")) if p.returncode == 0 else None
    if st is None:
        # exe 本身失败（网络以外的问题）：如实报告，不破坏断言语义
        rep["real_smoke"] = {
            "state": "run-failed", "repo_probe": published_probe, "rc": p.returncode,
            "stderr_tail": p.stderr.decode("utf-8", "replace")[-300:], "PASS": False,
        }
        shutil.rmtree(d, ignore_errors=True)
        return False
    common_ok = (p.returncode == 0 and st is not None
                 and st["months_count"] >= 442 and st["table"]["months"][0] == "1990-01")
    # N-4：不再断言四系列点数不低于写死的 BUILTIN_POINTS——官方修订把某月数值
    # 合法改为空（点数减少）不应误判失败；发布态自洽由落盘 sha256 与 meta.rows
    # 一致性保证（下文），失败态由“数据仍为纯内置”的严格断言保证。
    kind = st["online"]["status_kind"] if st else None
    if kind in ("updated", "uptodate"):
        # —— 已发布态：成功合并，且落盘自洽、重启仍在 ——
        data_path = os.path.join(d, "online_data.csv")
        meta_path = os.path.join(d, "online_meta.json")
        disk = open(data_path, "rb").read() if os.path.exists(data_path) else b""
        meta = json.loads(open(meta_path, "rb").read().decode("utf-8")) if os.path.exists(meta_path) else {}
        sha_ok = (len(disk) > 0 and bool(meta)
                  and hashlib.sha256(disk).hexdigest() == meta.get("data_sha256"))
        rows_ok = meta.get("rows") == st["months_count"] and meta.get("last_month") == st["online"]["last_month"]
        st2 = dump([], d, None, timeout=120)   # 重启（不联网）：仍用已落盘快照
        restart_ok = (st2["months_count"] == st["months_count"]
                      and st2["online"]["last_month"] == st["online"]["last_month"])
        ok = (common_ok and sha_ok and rows_ok and restart_ok
              and st["online"]["last_month"] is not None)
        rep["real_smoke"] = {
            "state": "published", "repo_probe": published_probe,
            "rc": p.returncode, "elapsed_s": round(elapsed, 1),
            "status_kind": kind, "status": st["online"]["status"],
            "months": st["months_count"], "last_month": st["online"]["last_month"],
            "disk_sha256_matches_meta": sha_ok, "meta_rows_match": rows_ok,
            "restart_persisted": restart_ok, "PASS": ok,
        }
    else:
        # —— 未发布态：优雅失败，现有数据原封不动 ——
        ok = (common_ok
              and kind not in ("updated", "uptodate")
              and st["online"]["status"] and "已保留现有数据" in st["online"]["status"]
              and st["update_status_color"] == "warn"
              and st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
              and untouched(d))
        rep["real_smoke"] = {
            "state": "empty-repo", "repo_probe": published_probe,
            "rc": p.returncode, "elapsed_s": round(elapsed, 1),
            "status_kind": kind, "status": st["online"]["status"] if st else p.stderr.decode("utf-8", "replace")[-300:],
            "months": st["months_count"] if st else None,
            "online_files_written": not untouched(d), "PASS": ok,
            "note": "未发布/失败 → 优雅失败；快照发布后本步自动转为成功态断言（I-2 双态）",
        }
    # 真实联网截图：按实际状态命名（原固定名 07_更新失败_真实空仓库.png 只在快照仓库
    # 未发布时名实相符；快照已发布后本步实际是成功更新，沿用「更新失败」名不副实）。
    # 已发布态按结果分「更新成功 / 已是最新」，未发布/失败态保持「更新失败」语义。
    if kind == "updated":
        shot = os.path.join(SHOTS, "07_更新成功_真实已发布.png")
    elif kind == "uptodate":
        shot = os.path.join(SHOTS, "07_已是最新_真实已发布.png")
    else:
        shot = os.path.join(SHOTS, "07_更新失败_真实未发布.png")
    os.makedirs(SHOTS, exist_ok=True)
    d2 = mkdata()
    p2 = run_exe(["--update-now", "--screenshot", shot], d2, None, timeout=120)
    warn_px = None
    try:
        from exe_selftest import read_png, count_color
        if os.path.exists(shot) and st is not None:
            sr = st["ui_bounds"]["update_status"]
            warn_px = count_color(read_png(shot), (181, 83, 9),
                                   (sr[0], sr[1], sr[0] + sr[2], sr[1] + sr[3]))
    except Exception:
        warn_px = None
    rep["real_smoke"]["screenshot"] = {
        "path": shot, "rc": p2.returncode, "exists": os.path.exists(shot),
        "status_row_warn_px": warn_px,
    }
    if warn_px is not None and kind not in ("updated", "uptodate"):
        ok = ok and warn_px >= 20          # 失败态状态行确实带警示色
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    return ok


def step_build_snapshot(rep):
    """O8 build_snapshot.py：--check 通过；data.csv 与 builtin.csv 逐字节一致；meta 键序/缺口。"""
    p = subprocess.run([sys.executable, os.path.join(PROJ, "scripts", "build_snapshot.py"), "--check"],
                       capture_output=True, cwd=PROJ, timeout=300)
    check = {}
    try:
        check = json.loads(p.stdout.decode("utf-8"))
    except Exception:
        check = {"stdout_tail": p.stdout.decode("utf-8", "replace")[-300:],
                 "stderr_tail": p.stderr.decode("utf-8", "replace")[-300:]}
    ok = p.returncode == 0 and check.get("PASS") is True

    tmp = tempfile.mkdtemp(prefix="cnus_snap_")
    p2 = subprocess.run([sys.executable, os.path.join(PROJ, "scripts", "build_snapshot.py"),
                         "--out-dir", tmp, "--source-commit", GOOD_COMMIT],
                        capture_output=True, cwd=PROJ, timeout=300)
    out = {}
    try:
        out = json.loads(p2.stdout.decode("utf-8"))
    except Exception:
        out = {}
    data_path = os.path.join(tmp, "data.csv")
    meta_path = os.path.join(tmp, "meta.json")
    readme_path = os.path.join(tmp, "README.md")
    ok2 = p2.returncode == 0 and os.path.exists(data_path)
    if ok2:
        built = open(data_path, "rb").read()
        ref = open(BUILTIN_CSV, "rb").read()
        ok2 = built == ref                      # 与内置逐字节一致（同一展开口径）
        meta_text = open(meta_path, "rb").read().decode("utf-8")
        keys = [k for k, _v in json.loads(meta_text, object_pairs_hook=list)]
        ok2 = ok2 and keys == ["schema", "generated_at", "source_commit", "rows",
                               "last_month", "data_sha256", "fetch", "notes"]
        ok2 = ok2 and json.loads(meta_text)["source_commit"] == GOOD_COMMIT
        ok2 = ok2 and os.path.exists(readme_path) and os.path.getsize(readme_path) > 500
        notes_blob = " ".join(json.loads(meta_text)["notes"])
        ok2 = ok2 and "2025-10" in notes_blob and "2026-10" in notes_blob
    ok = ok and ok2
    rep["build_snapshot"] = {
        "check_rc": p.returncode, "check": check,
        "build_rc": p2.returncode, "bytes_identical_to_builtin": ok2,
        "meta_key_order": ["schema", "generated_at", "source_commit", "rows",
                           "last_month", "data_sha256", "fetch", "notes"],
        "PASS": ok,
    }
    shutil.rmtree(tmp, ignore_errors=True)
    return ok


def step_hook_restriction(rep, srv):
    """O9 --test-endpoint 只接受 127.0.0.1；无头模式不联网已并入 O1 的 no_net 断言。"""
    d = mkdata()
    p = run_exe(["--test-endpoint", "http://example.com", "--dump-state"], d)
    ok = p.returncode == 2 and b"127.0.0.1" in p.stderr
    p2 = run_exe(["--test-endpoint", "http://192.168.1.1:8080", "--dump-state"], d)
    ok = ok and p2.returncode == 2
    p3 = run_exe(["--test-endpoint", "https://127.0.0.1:8080", "--dump-state"], d)
    ok = ok and p3.returncode == 2
    p4 = run_exe(["--test-endpoint", "http://127.0.0.1:8123/prefix", "--dump-state"], d)   # 独审 M-7：路径后缀
    ok = ok and p4.returncode == 2
    rep["hook_restriction"] = {
        "external_host_rc": p.returncode, "private_ip_rc": p2.returncode, "https_rc": p3.returncode,
        "path_suffix_rc": p4.returncode, "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_screenshots(rep, srv):
    """D 节截图：成功态/已是最新态（本地模拟服务，注明模拟）+ 像素断言：
    强调按钮（独审 b）为系列蓝深底；失败态状态行为警示色（独审 c）。"""
    os.makedirs(SHOTS, exist_ok=True)
    from exe_selftest import read_png, count_color
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st_ref = dump(["--view", "1y"], d, srv.endpoint)
    btn = st_ref["ui_bounds"]["btn_update"]
    btn_rect = (btn[0], btn[1], btn[0] + btn[2], btn[1] + btn[3])
    status = st_ref["ui_bounds"]["update_status"]
    status_rect = (status[0], status[1], status[0] + status[2], status[1] + status[3])
    shot = os.path.join(SHOTS, "06_更新成功_本地模拟.png")
    p = run_exe(["--update-now", "--screenshot", shot, "--view", "1y"], d, srv.endpoint)
    ok = p.returncode == 0 and os.path.exists(shot)
    per = {}
    if ok:
        png = read_png(shot)
        # (b) 强调按钮：USFF #1D4ED8 深底应铺满按钮区
        blue_px = count_color(png, (29, 78, 216), btn_rect)
        per["06_button_blue_px"] = blue_px
        ok = ok and blue_px >= (btn[2] * btn[3]) * 0.5
        # (c) 成功态状态行：警示色像素应≈0（灰）
        warn_px = count_color(png, (181, 83, 9), status_rect)
        per["06_status_warn_px"] = warn_px
        ok = ok and warn_px <= 20

    data2, meta2 = snap_builtin_asis()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data2), "meta": (200, meta2)}
    d2 = mkdata()
    shot2 = os.path.join(SHOTS, "08_已是最新_本地模拟.png")
    p2 = run_exe(["--update-now", "--screenshot", shot2, "--view", "1y"], d2, srv.endpoint)
    ok = ok and p2.returncode == 0 and os.path.exists(shot2)
    rep["screenshots"] = {
        "06_success_simulated": {"path": shot, "exists": os.path.exists(shot), "note": "本地模拟服务生成"},
        "08_uptodate_simulated": {"path": shot2, "exists": os.path.exists(shot2), "note": "本地模拟服务生成"},
        "pixel_asserts": per,
        "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- 主入口
def main() -> int:
    rep = {"exe": EXE, "exe_sha256": sha256_bytes(open(EXE, "rb").read()), "steps": {}}
    results = []
    srv = MockServer()
    try:
        results.append(("success", step_success(rep["steps"], srv)))
        results.append(("sha_refused_fallback", step_sha_refused_fallback(rep["steps"], srv)))
        results.append(("bad_content", step_bad_content(rep["steps"], srv)))
        results.append(("net_failures", step_net_failures(rep["steps"], srv)))
        results.append(("uptodate", step_uptodate(rep["steps"], srv)))
        results.append(("partial_source", step_partial_source(rep["steps"], srv)))
        results.append(("build_snapshot", step_build_snapshot(rep["steps"])))
        results.append(("hook_restriction", step_hook_restriction(rep["steps"], srv)))
        results.append(("user_bad_csv", step_user_bad_csv(rep["steps"])))
        results.append(("dpi_geometry", step_dpi_geometry(rep["steps"])))
        results.append(("zoom_pan", step_zoom_pan(rep["steps"])))
        results.append(("ui_state", step_ui_state(rep["steps"], srv)))
        results.append(("reset_semantics", step_reset_semantics(rep["steps"], srv)))
        results.append(("local_corrupt", step_local_corrupt(rep["steps"], srv)))
        results.append(("fresh_dir_update", step_fresh_dir_update(rep["steps"], srv)))
        results.append(("unwritable_dir", step_unwritable_dir(rep["steps"], srv)))
        results.append(("screenshots", step_screenshots(rep["steps"], srv)))
        results.append(("real_smoke", step_real_smoke(rep["steps"])))
    finally:
        srv.stop()

    ok = all(v for _k, v in results)
    rep["steps_summary"] = [{"step": k, "PASS": v} for k, v in results]
    rep["PASS"] = ok
    os.makedirs(os.path.dirname(REPORT), exist_ok=True)
    with open(REPORT, "w", encoding="utf-8", newline="\n") as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
