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
import typing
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
    cfg: dict          # (code|"HANG"|"DRIP", body) per interface — dynamically attached
    hits: list         # request paths seen
    user_agents: list  # User-Agent 请求头（§11 A10 断言用）
    def handle_error(self, request, client_address):
        pass  # 客户端超时断开后的发送错误等：静音（不掩盖断言，见各步骤的 PASS）


class MockServer:
    """127.0.0.1 临时 HTTP 服务，模拟 api.github.com（查提交号）与 cdn.jsdelivr.net
    （快照）。cfg 键：sha / data / meta / sz_data / sz_meta → (http状态码|"HANG"|
    "DRIP", bytes|str)；hits 记录收到的请求数；user_agents 记录每个请求的
    User-Agent 头。cfg/hits/user_agents 挂在 httpd 上（Handler 经 self.server
    访问同一对象）。"""

    def __init__(self):
        self.httpd = _QuietHTTPServer(("127.0.0.1", 0), _Handler)
        self.httpd.cfg = {}
        self.httpd.hits = []
        self.httpd.user_agents = []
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
    def user_agents(self):
        return self.httpd.user_agents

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
        srv = typing.cast(_QuietHTTPServer, self.server)
        srv.hits.append(self.path)
        srv.user_agents.append(self.headers.get("User-Agent"))
        cfg = srv.cfg
        try:
            if self.path == "/repos/FARFMS/cn-us-rates-cpi-data/commits/main":
                self._serve(cfg.get("sha", (404, "Not Found")))
                return
            m = re.match(r"^/gh/FARFMS/cn-us-rates-cpi-data@([^/]+)/"
                         r"(data\.csv|meta\.json|sz_index_daily\.csv|sz_meta\.json)$", self.path)
            if m:
                key = {"data.csv": "data", "meta.json": "meta",
                       "sz_index_daily.csv": "sz_data", "sz_meta.json": "sz_meta"}[m.group(2)]
                self._serve(cfg.get(key, (404, "Not Found")))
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


# ---------------------------------------------------------------- 深证成指快照构造（A 段）
SZ_RAW = os.path.join(PROJ, "data", "raw", "sz_index_399001_daily.csv")
SZ_LINE = "1991-04-03"          # 内置（=data/raw 基准）的首交易日
SZ_LAST = "2026-12-04"          # 内置的末日（8733 行）
SZ_ROWS_BASE = 8733             # 内置（=data/raw 基准）的数据行数（E1-1/套件多处同值）


def _sz_base_lines():
    with open(SZ_RAW, "rb") as f:
        return f.read().decode("utf-8").rstrip("\n").split("\n")


def sz_rows_of(text):
    """按 exe 的口径数数据行（表头之后、按换行切）。"""
    lines = text.rstrip("\n").split("\n")
    return len(lines) - 1


def make_sz_meta(data: bytes, rows: int, first: str, last: str, ok=True, bad_sha=False,
                 schema=1, fetched="2026-12-07T09:00:00+08:00"):
    """sz_meta.json（契约见 docs/DATA_SOURCES_SZ.md：键序 schema/ok/source/fetched_at/
    rows/first_date/last_date/data_sha256/note；exe 按键取值）。bad_sha/非 1 schema 等
    破坏项由各场景按需传入。"""
    sha = sha256_bytes(data)
    if bad_sha:
        sha = ("0" if sha[0] != "0" else "1") + sha[1:]
    return json.dumps({
        "schema": schema,
        "ok": ok,
        "source": "国证指数 + 东方财富（脚本合并）",
        "fetched_at": fetched,
        "rows": rows,
        "first_date": first,
        "last_date": last,
        "data_sha256": sha,
        "note": "tests/exe_online_test.py 构造",
    }, ensure_ascii=False, indent=2).encode("utf-8")


def sz_ok(extra_days="2026-12-07,10600.25\n2026-12-08,10750.00"):
    """好快照：内置日线 + 尾部新交易日（末日 2026-12-08，8735 行）。"""
    lines = _sz_base_lines()
    for ln in extra_days.split("\n"):
        if ln.strip():
            lines.append(ln.strip())
    data = ("\n".join(lines) + "\n").encode("utf-8")
    return data, make_sz_meta(data, sz_rows_of(data.decode("utf-8")),
                              lines[1].split(",")[0], lines[-1].split(",")[0])


def sz_stale(drop_days=2):
    """回退快照：去掉末尾若干交易日（sha 重算，其余字段自洽——只触发 (e) 末日回退）。"""
    lines = _sz_base_lines()[:-drop_days]
    data = ("\n".join(lines) + "\n").encode("utf-8")
    return data, make_sz_meta(data, sz_rows_of(data.decode("utf-8")),
                              lines[1].split(",")[0], lines[-1].split(",")[0])


def sz_online_files(d):
    """数据目录里指数两件套的路径（A6：与月度同风格命名）。"""
    return (os.path.join(d, "online_sz_index.csv"), os.path.join(d, "online_sz_meta.json"))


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
    # 第 2 轮·深嵌套（月度路径）：meta.json 深层嵌套 → MiniJson 深度上限按坏内容
    # 拒收（此前递归爆栈、进程直接终止——独审 chk_deepnest_base 实测基底同崩）。
    # 变异去掉上限时 exe 崩溃：try/except 记红不断套件。
    cases.append(("deepnest", data, b"[" * 50000 + b"]" * 50000))

    for name, bad_data, bad_meta in cases:
        srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, bad_data), "meta": (200, bad_meta)}
        d = mkdata()
        try:
            st = dump_update(d, srv.endpoint)
        except Exception as e:      # 崩溃类变异（如去掉 MiniJson 深度上限）：记红不断套件
            per[name] = {"error": repr(e)[:200], "PASS": False}
            ok_all = False
            shutil.rmtree(d, ignore_errors=True)
            continue
        ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
              and st["online"]["status_kind"] == "bad_content"
              and st["update_status_color"] == "warn"      # 独审 c：拒收态警示色
              and "校验未通过" in st["online"]["status"]
              and untouched(d))
        if name == "future_month":          # N-2：断言确实由末月上界分支拒绝（非连续性）
            ok = ok and "未来月" in st["online"]["status"] and "容差上限" in st["online"]["status"]
        if name == "deepnest":              # 第 2 轮：由深度上限拒绝（非其他原因）
            ok = ok and "嵌套" in st["online"]["status"]
        per[name] = {"status": st["online"]["status"], "months": st["months_count"],
                     "online_files_written": not untouched(d), "PASS": ok}
        ok_all = ok_all and ok
        shutil.rmtree(d, ignore_errors=True)

    # last_month 回退：先成功更新到 2026-11，再喂 2026-09 的旧快照
    # （尾段异常也捕获成用例级红——第 2 轮 after_restore 子集两度瞬态失败时，未
    #   包裹的尾段会让子进程整体崩溃、报告缺失无法定位；包进 per 后可回查）
    good_data, good_meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, good_data), "meta": (200, good_meta)}
    d = mkdata()
    try:
        st0 = dump_update(d, srv.endpoint)
        old_data, old_meta = snap_truncated("2026-09")
        srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, old_data), "meta": (200, old_meta)}
        st1 = dump_update(d, srv.endpoint)
        disk = open(os.path.join(d, "online_data.csv"), "rb").read()
    except Exception as e:
        per["last_month_rollback"] = {"error": repr(e)[:200], "PASS": False}
        rep["bad_content"] = {"cases": per, "PASS": False}
        shutil.rmtree(d, ignore_errors=True)
        return False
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
        if k == "foot3_text":
            return "foot3"    # §11 A9：脚注文字 ⊂ 脚注矩形（实测文字宽度另有限宽断言）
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
    """O11/D4 --dpi 强制布局（独审修订 4 + §11 D4 加 120 档）：96/120/144 下布局
    不越界、不重叠。"""
    per = {}
    ok_all = True
    for dpi in (96, 120, 144):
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
        # D3（§11 深证成指第 3 段）：O7 真实联网这次会真的取到指数两件套——如实记录
        # 行数、末日、sha256 是否与 data/raw 基准一致。强断言只锚 A2(e) 的不变量
        # （已采纳的下载末日不得早于内置 2026-12-04、行数为正）与**有区分力的
        # sha 断言**（第 2 轮·独审专项裁决：csv_sha256 == 落盘 online_sz_index.csv
        # 字节的 sha——此前比 dump 的 csv_sha256 与基准恒真；「与基准一致」改为
        # 比落盘字节与 data/raw 基准，仓库前进时如实记 false 不判失败）。
        idx = st.get("index") or {}
        raw_sha = sha256_bytes(open(SZ_RAW, "rb").read())
        sz_disk_path = os.path.join(d, "online_sz_index.csv")
        disk_sz_sha = sha256_bytes(open(sz_disk_path, "rb").read()) \
            if os.path.exists(sz_disk_path) else None
        idx_state = {
            "index_status_kind": idx.get("update_status_kind"),
            "index_status": idx.get("update_status"),
            "source": idx.get("source"),
            "rows": idx.get("rows"), "last_date": idx.get("last_date"),
            "csv_sha256": idx.get("csv_sha256"),
            "builtin_csv_sha256": idx.get("builtin_csv_sha256"),
            "disk_sz_csv_sha256": disk_sz_sha,
            "disk_sha256_same_as_data_raw": disk_sz_sha == raw_sha,
            "csv_sha256_matches_disk": idx.get("csv_sha256") == disk_sz_sha,
        }
        if idx.get("source") == "已下载":
            idx_ok = (isinstance(idx.get("rows"), int) and idx["rows"] > 0
                      and idx.get("last_date") is not None
                      and idx["last_date"] >= SZ_LAST            # A2(e)：不得早于内置
                      and disk_sz_sha is not None
                      and idx.get("csv_sha256") == disk_sz_sha   # 生效序列 sha == 落盘字节
                      and (st2.get("index") or {}).get("source") == "已下载"
                      and st2["index"].get("last_date") == idx.get("last_date"))
        elif idx.get("update_status_kind") == "missing":
            idx_ok = idx.get("source") == "内置"                 # 仓库暂不含指数文件
        else:
            idx_ok = False                                       # 其余：指数部分失败——如实记录
            idx_state["note"] = "指数部分未成功，见 index_status"
        rep["real_smoke"] = {
            "state": "published", "repo_probe": published_probe,
            "rc": p.returncode, "elapsed_s": round(elapsed, 1),
            "status_kind": kind, "status": st["online"]["status"],
            "months": st["months_count"], "last_month": st["online"]["last_month"],
            "disk_sha256_matches_meta": sha_ok, "meta_rows_match": rows_ok,
            "restart_persisted": restart_ok,
            "sz_index": idx_state, "sz_index_ok": idx_ok,
            "PASS": ok and idx_ok,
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


# ---------------------------------------------------------------- 深证成指场景（§11 A 段，D1）
def step_sz_success(rep, srv):
    """D1-1 正常更新并生效（A2 全过→采纳）+ A8（重启仍在、悬停/读数卡用新序列）
    + A9（foot3「数据截至某日（来源）」后缀不溢出）+ A11（--update-now 同时更新
    两部分）+ D1-16/A10（请求头 UserAgent）。"""
    data, meta = snap_ok()
    szd, szm = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, szd), "sz_meta": (200, szm)}
    d = mkdata()
    srv.user_agents.clear()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    ok = (st["online"]["status_kind"] == "updated"                # A3：月度照常更新
          and idx["update_status_kind"] == "updated"
          and "深证成指已更新到 2026-12-08" in (idx["update_status"] or "")
          and idx["source"] == "已下载"
          and idx["last_date"] == "2026-12-08" and idx["rows"] == 8735
          and idx["card_value_text"] == "10,750.00"               # A8：读数卡立即用新序列
          and idx["card_date_text"] == "最新 2026-12-08"
          and st["update_status_color"] == "normal")
    szf, szmf = sz_online_files(d)
    disk_ok = (os.path.exists(szf) and os.path.exists(szmf)
               and open(szf, "rb").read() == szd
               and open(szmf, "rb").read() == szm)
    ok = ok and disk_ok and not os.path.exists(szf + ".tmp")      # A6：落盘字节一致、无 .tmp
    # 第 2 轮（独审专项裁决）：csv_sha256 一律描述当前生效序列（已下载生效时 =
    # 下载字节 sha）；builtin_csv_sha256 才是 X1（内置与基准同一）的证据
    ok = ok and idx["csv_sha256"] == sha256_bytes(szd)
    ok = ok and idx["builtin_csv_sha256"] == sha256_bytes(open(SZ_RAW, "rb").read())
    # A9：foot3 加「数据截至 2026-12-08（联网更新）。」后缀后仍在脚注矩形内
    ub = st["ui_bounds"]
    foot_ok = ("foot3_text" in ub and "foot3" in ub
               and ub["foot3_text"][0] >= ub["foot3"][0] - 1
               and ub["foot3_text"][0] + ub["foot3_text"][2]
               <= ub["foot3"][0] + ub["foot3"][2] + 1)
    ok = ok and foot_ok
    # A8：悬停读数用新序列（--index-date 命中新末日）
    stq = dump(["--index-date", "2026-12-08"], d, srv.endpoint)
    q = stq["index"]["queried"]
    ok = ok and q is not None and q.get("date") == "2026-12-08" \
        and q.get("close") is not None and abs(q["close"] - 10750.0) < 1e-9
    # D1-12/A8：重启（不带 --update-now）仍用已下载指数；无头 dump 不联网
    srv.hits.clear()
    st2 = dump([], d, srv.endpoint)
    idx2 = st2["index"]
    restart = (idx2["source"] == "已下载" and idx2["last_date"] == "2026-12-08"
               and idx2["rows"] == 8735 and idx2["downloaded"]["valid"] is True
               and len(srv.hits) == 0)
    ok = ok and restart
    # A10/D1-16：请求头——所有请求（查提交号 + 月度两件套 + 指数两件套）都带
    # CnUsRatesCPIChart/1.2.1，且不带其他内容
    uas = set(srv.user_agents)
    ua_ok = uas == {"CnUsRatesCPIChart/1.2.1"} and len(srv.user_agents) >= 5
    ok = ok and ua_ok
    rep["sz_success"] = {
        "index_status": idx["update_status"], "status_kind": idx["update_status_kind"],
        "source": idx["source"], "rows": idx["rows"], "last_date": idx["last_date"],
        "card": [idx["card_value_text"], idx["card_date_text"]],
        "monthly_kind": st["online"]["status_kind"],
        "disk_bytes_equal_snapshot": disk_ok, "no_tmp": not os.path.exists(szf + ".tmp"),
        "foot3_suffix_fits": foot_ok, "queried_new_last": q,
        "restart_persisted_no_network": restart,
        "user_agents": sorted(uas), "ua_request_count": len(srv.user_agents),
        "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_sz_bad_content(rep, srv):
    """D1-2..6 + M6 + 第 2 轮（V-1/深嵌套）：坏内容被逐项拒收（A2-a/b/c/d），
    月度照常（A3），现有数据保留。

    每个子用例只破坏一项（判别变异用）：
      truncated  截断的 CSV（meta 的 sha 指向完整数据 → (b) 不符）
      rows       行数与 meta 不符（(d)）
      sha        sha256 不符（(b)，数据本身能解析）
      order      日期乱序（(c) IndexSeries.Parse 拒绝；sha 已按乱序数据重算）
      meta       sz_meta.json 无法解析（(a)）
      bom        下载内容带 BOM（(c) 表头逐字拒绝——§11.7 M6 坐实）
      rows_frac  rows 为小数 8735.9（第 2 轮 V-1：SzMeta.GetInt 拒非整数）
      rows_huge  rows 超出 Int32 范围（V-1 同一检查的另一分支）
      deepnest   sz_meta.json 深层嵌套（第 2 轮建议项：MiniJson 深度上限 → 坏
                 内容拒收而非递归爆栈；变异去掉上限时 exe 崩溃，本步骤经
                 try/except 记为红而非让套件中断）"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    n = sz_rows_of(good_d.decode("utf-8"))
    lines = good_d.decode("utf-8").rstrip("\n").split("\n")
    mutated = lines[500:502]
    lines[500:502] = [mutated[1], mutated[0]]                     # 相邻两行互换 → 日期回跳
    order_d = ("\n".join(lines) + "\n").encode("utf-8")
    # V-1：rows 字段的小数/超范围写法（其余字段与数据自洽——只有整数性检查能拦）
    m_frac = json.loads(good_m.decode("utf-8"))
    m_frac["rows"] = 8735.9
    frac_m = json.dumps(m_frac, ensure_ascii=False, indent=2).encode("utf-8")
    m_huge = json.loads(good_m.decode("utf-8"))
    m_huge["rows"] = 1e12
    huge_m = json.dumps(m_huge, ensure_ascii=False, indent=2).encode("utf-8")
    cases = [
        ("truncated", good_d[: len(good_d) // 2], good_m, "sha256"),
        ("rows", good_d, make_sz_meta(good_d, n - 1, SZ_LINE, "2026-12-08"), "行数"),
        ("sha", good_d, make_sz_meta(good_d, n, SZ_LINE, "2026-12-08", bad_sha=True), "sha256"),
        ("order", order_d, make_sz_meta(order_d, n, SZ_LINE, "2026-12-08"), "未严格递增"),
        ("meta", good_d, b"\x00\xff not json \xff", "sz_meta.json"),
        ("bom", b"\xef\xbb\xbf" + good_d,
         make_sz_meta(b"\xef\xbb\xbf" + good_d, n, SZ_LINE, "2026-12-08"), "表头"),
        ("rows_frac", good_d, frac_m, "应为整数"),
        ("rows_huge", good_d, huge_m, "整数范围"),
        ("deepnest", good_d, b"[" * 50000 + b"]" * 50000, "嵌套"),
    ]
    per = {}
    ok_all = True
    for name, szd, szm, want_reason in cases:
        srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
                   "sz_data": (200, szd), "sz_meta": (200, szm)}
        d = mkdata()
        try:
            st = dump_update(d, srv.endpoint)
        except Exception as e:      # 崩溃类变异（如去掉 MiniJson 深度上限）：记红不断套件
            per[name] = {"error": repr(e)[:200], "PASS": False}
            ok_all = False
            shutil.rmtree(d, ignore_errors=True)
            continue
        idx = st["index"]
        szf, szmf = sz_online_files(d)
        cok = (idx["update_status_kind"] == "bad_content"
               and "内容校验未通过" in (idx["update_status"] or "")
               and "已保留现有数据（截至 2026-12-04）" in (idx["update_status"] or "")
               and want_reason in (idx["update_status"] or "")
               and not os.path.exists(szf) and not os.path.exists(szmf)   # A2：拒收不落盘
               and idx["source"] == "内置" and idx["last_date"] == SZ_LAST
               and idx["rows"] == 8733
               and idx["card_value_text"] == "10,701.06"           # 现有数据原样生效
               and st["online"]["status_kind"] == "updated"        # A3：月度照常
               and os.path.exists(os.path.join(d, "online_data.csv")))
        per[name] = {"kind": idx["update_status_kind"],
                     "status": idx["update_status"],
                     "monthly_kind": st["online"]["status_kind"],
                     "sz_files_absent": not os.path.exists(szf) and not os.path.exists(szmf),
                     "want_reason_in_status": want_reason in (idx["update_status"] or ""),
                     "PASS": cok}
        ok_all = ok_all and cok
        shutil.rmtree(d, ignore_errors=True)
    rep["sz_bad_content"] = {"cases": per, "PASS": ok_all}
    return ok_all


def step_sz_stale(rep, srv):
    """D1-7 末日回退保护（A2-e）：快照末日早于本机生效末日（内置与本机已下载二者
    中较新者）就拒收。两个子用例：① 内置之上直接回退；② 已下载到 2026-12-08 后，
    再来 2026-12-04（新于内置、旧于已下载）也拒收——基线取二者较新。"""
    data, meta = snap_ok()
    stal_d, stal_m = sz_stale()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, stal_d), "sz_meta": (200, stal_m)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    c1 = (idx["update_status_kind"] == "stale"
          and "比当前旧" in (idx["update_status"] or "")
          and "已保留现有数据（截至 2026-12-04）" in (idx["update_status"] or "")
          and not os.path.exists(szf)
          and idx["source"] == "内置" and idx["last_date"] == SZ_LAST
          and st["online"]["status_kind"] == "updated")
    # ② 先正常更新到 2026-12-08，再喂 2026-12-04（sz_stale）→ 仍拒收
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d2 = mkdata()
    dump_update(d2, srv.endpoint)
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, stal_d), "sz_meta": (200, stal_m)}
    st2 = dump_update(d2, srv.endpoint)
    idx2 = st2["index"]
    szf2, _szmf2 = sz_online_files(d2)
    c2 = (idx2["update_status_kind"] == "stale"
          and idx2["source"] == "已下载" and idx2["last_date"] == "2026-12-08"
          and idx2["rows"] == 8735
          and open(szf2, "rb").read() == good_d                   # 拒收不改写已下载文件
          and idx2["card_value_text"] == "10,750.00")
    rep["sz_stale"] = {
        "fresh_reject": {"kind": idx["update_status_kind"], "status": idx["update_status"],
                         "source": idx["source"], "PASS": c1},
        "after_download_reject": {"kind": idx2["update_status_kind"],
                                  "status": idx2["update_status"],
                                  "source": idx2["source"], "last": idx2["last_date"],
                                  "disk_unchanged": c2, "PASS": c2},
        "PASS": c1 and c2,
    }
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    return c1 and c2


def step_sz_equal(rep, srv):
    """第 2 轮·建议项（独审 myMut5 揭示的测试缺口）：喂给与本机当前生效序列末日
    **相等**的数据 → 「已是最新」（kind=uptodate）且**照常采纳与落盘**（与月度
    「已是最新仍落盘」同语义——官方修订通道）。

    ① 无已下载文件（基线=内置）：喂与内置逐字节相同的日线（meta 的 rows 写成
       整数值的小数 8733.0——顺带坐实 V-1 的接受面：数值上是整数即接受）；
    ② 已下载到 2026-12-08（8735 行）后：喂与之逐字节相同的日线。两个子用例都
       断言 uptodate + 采纳落盘 + 状态「已是最新（截至 …）」+ 不警示。"""
    data, meta = snap_ok()
    base_d = ("\n".join(_sz_base_lines()) + "\n").encode("utf-8")
    # ① rows 写 8733.0（整数值小数——V-1 的接受面；json.dumps 会保留 .0 写法）
    m = json.loads(make_sz_meta(base_d, SZ_ROWS_BASE, SZ_LINE, SZ_LAST).decode("utf-8"))
    m["rows"] = float(SZ_ROWS_BASE)
    base_m = json.dumps(m, ensure_ascii=False, indent=2).encode("utf-8")
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, base_d), "sz_meta": (200, base_m)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    c1 = (idx["update_status_kind"] == "uptodate"
          and "深证成指已是最新（截至 2026-12-04）" in (idx["update_status"] or "")
          and idx["source"] == "已下载" and idx["rows"] == SZ_ROWS_BASE
          and idx["last_date"] == SZ_LAST
          and os.path.exists(szf) and open(szf, "rb").read() == base_d
          and idx["csv_sha256"] == sha256_bytes(base_d)        # 第 2 轮：生效序列字节 sha
          and idx["builtin_csv_sha256"] == sha256_bytes(base_d)
          and st["update_status_color"] == "normal")
    # ② 已下载到 2026-12-08 后喂相同数据（末日 == 生效末日）→ 同样 uptodate + 落盘
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d2 = mkdata()
    dump_update(d2, srv.endpoint)                              # 先正常更新到 2026-12-08
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    st2 = dump_update(d2, srv.endpoint)
    idx2 = st2["index"]
    szf2, _szmf2 = sz_online_files(d2)
    c2 = (idx2["update_status_kind"] == "uptodate"
          and "深证成指已是最新（截至 2026-12-08）" in (idx2["update_status"] or "")
          and idx2["source"] == "已下载" and idx2["last_date"] == "2026-12-08"
          and os.path.exists(szf2) and open(szf2, "rb").read() == good_d
          and idx2["csv_sha256"] == sha256_bytes(good_d)
          and st2["update_status_color"] == "normal")
    rep["sz_equal"] = {
        "no_download": {"kind": idx["update_status_kind"], "status": idx["update_status"],
                        "source": idx["source"], "rows": idx["rows"],
                        "written": os.path.exists(szf), "csv_sha256": idx["csv_sha256"],
                        "PASS": c1},
        "after_download": {"kind": idx2["update_status_kind"], "status": idx2["update_status"],
                           "source": idx2["source"], "last": idx2["last_date"],
                           "written": os.path.exists(szf2), "PASS": c2},
        "PASS": c1 and c2,
    }
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    return c1 and c2


def step_sz_truncation(rep, srv):
    """第 2 轮·建议项（独审 leading_truncation 观察 + 控制器契约文本）：首部/行数
    护栏——联网取回的序列若首日晚于基线首日、或行数少于基线行数，视为疑似截断：
    拒收、保留现有数据、状态如实（kind=truncated、警示）。首日不晚于基线首日且
    行数不少于基线行数的照常。

    ① 首部截断（独审样本形态：首日 1991-07-30 晚于基线 1991-04-03、行数 8633、
       末日与基线相等）→ 拒收不落盘、保持内置；
    ② 行数变少（首日相同、中间缺 200 个交易日、末日更新到 2026-12-08）→ 拒收
       不落盘（末日更新过——排除 stale 干扰，只剩护栏拦）；
    ③ 首日相同、行数更多（内置 + 2 个新交易日）→ 照常采纳落盘（护栏不误伤）。"""
    data, meta = snap_ok()
    lines = _sz_base_lines()
    # ① 首部截断：去前 100 个交易日（首日 1991-07-30），末日语义上保持基线末日
    tr = [lines[0]] + lines[101:]
    tr_d = ("\n".join(tr) + "\n").encode("utf-8")
    tr_m = make_sz_meta(tr_d, sz_rows_of(tr_d.decode("utf-8")),
                        tr[1].split(",")[0], tr[-1].split(",")[0])
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, tr_d), "sz_meta": (200, tr_m)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    c1 = (idx["update_status_kind"] == "truncated"
          and "疑似截断" in (idx["update_status"] or "")
          and "首日 1991-07-30 晚于基线首日 1991-04-03" in (idx["update_status"] or "")
          and "已保留现有数据（截至 2026-12-04）" in (idx["update_status"] or "")
          and not os.path.exists(szf) and not os.path.exists(szmf)
          and idx["source"] == "内置" and idx["last_date"] == SZ_LAST
          and st["online"]["status_kind"] == "updated"         # 月度照常
          and st["update_status_color"] == "warn")             # truncated → 警示类
    # ② 行数变少：首日相同、中间缺 200 行、末日更新
    mid = [lines[0]] + [l for i, l in enumerate(lines[1:], 1) if not (4000 <= i <= 4200)] \
        + ["2026-12-07,10600.25", "2026-12-08,10750.00"]
    mid_d = ("\n".join(mid) + "\n").encode("utf-8")
    mid_m = make_sz_meta(mid_d, sz_rows_of(mid_d.decode("utf-8")),
                         mid[1].split(",")[0], mid[-1].split(",")[0])
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, mid_d), "sz_meta": (200, mid_m)}
    d2 = mkdata()
    st2 = dump_update(d2, srv.endpoint)
    idx2 = st2["index"]
    szf2, szmf2 = sz_online_files(d2)
    c2 = (idx2["update_status_kind"] == "truncated"
          and "行数 " in (idx2["update_status"] or "")
          and "少于基线行数" in (idx2["update_status"] or "")
          and not os.path.exists(szf2) and not os.path.exists(szmf2)
          and idx2["source"] == "内置" and idx2["last_date"] == SZ_LAST)
    # ③ 首日相同、行数更多 → 照常采纳（护栏不误伤——与 sz_success 的数据同构，
    #    这里专断「护栏不拦」这一面）
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d3 = mkdata()
    st3 = dump_update(d3, srv.endpoint)
    idx3 = st3["index"]
    szf3, _szmf3 = sz_online_files(d3)
    c3 = (idx3["update_status_kind"] == "updated"
          and idx3["source"] == "已下载" and idx3["last_date"] == "2026-12-08"
          and idx3["rows"] == SZ_ROWS_BASE + 2
          and os.path.exists(szf3) and open(szf3, "rb").read() == good_d)
    rep["sz_truncation"] = {
        "leading_truncated": {"kind": idx["update_status_kind"], "status": idx["update_status"],
                              "source": idx["source"], "sz_files_absent": not os.path.exists(szf),
                              "PASS": c1},
        "fewer_rows": {"kind": idx2["update_status_kind"], "status": idx2["update_status"],
                       "source": idx2["source"], "sz_files_absent": not os.path.exists(szf2),
                       "PASS": c2},
        "first_same_rows_more_ok": {"kind": idx3["update_status_kind"],
                                    "source": idx3["source"], "last": idx3["last_date"],
                                    "rows": idx3["rows"], "written": os.path.exists(szf3),
                                    "PASS": c3},
        "PASS": c1 and c2 and c3,
    }
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    shutil.rmtree(d3, ignore_errors=True)
    return c1 and c2 and c3


def step_sz_missing(rep, srv):
    """D1-8 缺指数文件（A5）：该提交号下 404 → 「快照暂不含深证成指数据」，四条
    月度曲线照常更新，指数保持内置，不算失败（警示色不亮）。"""
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    ok = (idx["update_status_kind"] == "missing"
          and "快照暂不含深证成指数据" in (idx["update_status"] or "")
          and "已保留现有数据（截至 2026-12-04）" in (idx["update_status"] or "")
          and not os.path.exists(szf) and not os.path.exists(szmf)
          and idx["source"] == "内置" and idx["last_date"] == SZ_LAST
          and st["online"]["status_kind"] == "updated"
          and st["update_status_color"] == "normal")              # 缺文件不警示（A5）
    rep["sz_missing"] = {"kind": idx["update_status_kind"],
                         "status": idx["update_status"], "source": idx["source"],
                         "monthly_kind": st["online"]["status_kind"],
                         "color": st["update_status_color"], "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_sz_ok_false(rep, srv):
    """D1-9 sz_meta.json 的 ok=false（A4）：来源方那一轮主备源都没取到、文件沿用
    上一版——数据本身有效，A2 校验全过 → 照常采纳与落盘，状态如实带一句。"""
    data, meta = snap_ok()
    good_d, _good_m = sz_ok()
    n = sz_rows_of(good_d.decode("utf-8"))
    szm = make_sz_meta(good_d, n, SZ_LINE, "2026-12-08", ok=False)
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, szm)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    ok = (idx["update_status_kind"] == "updated"
          and "深证成指已更新到 2026-12-08" in (idx["update_status"] or "")
          and "沿用上一版" in (idx["update_status"] or "")
          and idx["source"] == "已下载" and idx["last_date"] == "2026-12-08"
          and os.path.exists(szf) and open(szf, "rb").read() == good_d
          and st["update_status_color"] == "normal")              # A4：不算失败
    rep["sz_ok_false"] = {"status": idx["update_status"], "kind": idx["update_status_kind"],
                          "source": idx["source"], "written": os.path.exists(szf),
                          "color": st["update_status_color"], "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_sz_split_results(rep, srv):
    """D1-10/D1-11 两部分各自独立判定（A3）：
    ① 月度失败（meta 坏）+ 指数成功 → 指数照常采纳落盘，月度拒收且不落盘；
    ② 指数失败（sha 坏）+ 月度成功 → 月度照常采纳落盘，指数拒收且不落盘、
    整体状态色按「指数部分失败类」警示，但月度 status_kind 仍为 updated。"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    n = sz_rows_of(good_d.decode("utf-8"))
    # ① 月度坏：meta 的 sha 与数据不符（月度 (b)）——既有 O3 同款破坏
    bad_mon_meta = json.loads(meta.decode("utf-8"))
    bad_mon_meta["data_sha256"] = ("0" if bad_mon_meta["data_sha256"][0] != "0" else "1") \
        + bad_mon_meta["data_sha256"][1:]
    bad_mon_meta = json.dumps(bad_mon_meta, ensure_ascii=False, indent=2).encode("utf-8")
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, bad_mon_meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    szf, szmf = sz_online_files(d)
    c1 = (st["online"]["status_kind"] == "bad_content"
          and not os.path.exists(os.path.join(d, "online_data.csv"))   # 月度不落盘
          and idx["update_status_kind"] == "updated"                   # 指数照常
          and idx["source"] == "已下载" and idx["last_date"] == "2026-12-08"
          and os.path.exists(szf) and open(szf, "rb").read() == good_d
          and st["months_count"] == 442)                               # 月度仍内置
    # ② 指数坏：sha 不符；月度好
    bad_sz_meta = make_sz_meta(good_d, n, SZ_LINE, "2026-12-08", bad_sha=True)
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, bad_sz_meta)}
    d2 = mkdata()
    st2 = dump_update(d2, srv.endpoint)
    idx2 = st2["index"]
    szf2, szmf2 = sz_online_files(d2)
    c2 = (st2["online"]["status_kind"] == "updated"                    # 月度照常
          and os.path.exists(os.path.join(d2, "online_data.csv"))
          and idx2["update_status_kind"] == "bad_content"              # 指数拒收
          and not os.path.exists(szf2) and not os.path.exists(szmf2)
          and idx2["source"] == "内置" and idx2["last_date"] == SZ_LAST
          and st2["months_count"] == 443                               # 月度新月份已生效
          and st2["update_status_color"] == "warn")                    # 指数失败类→警示
    # ③ 第 2 轮·建议项：只更新指数时，月度文件的**字节与修改时间都不变**（月度
    #    部分本轮无采纳——先种好月度文件，再喂坏月度 + 前进指数；代码路径上
    #    RunSzPart 只写指数两文件、不触碰月度两文件。注意：月度「已是最新仍落盘」
    #    的官方修订通道（O5）会改写 mtime——那是月度部分**采纳**时的行为，与本
    #    断言的「无采纳」情形不同，见报告第 2 轮第 5 项说明）。
    d3 = mkdata()
    dump_update(d3, srv.endpoint)                                      # 种：好月度 + 指数 12-08
    mon_files = [os.path.join(d3, "online_data.csv"), os.path.join(d3, "online_meta.json")]
    mon_before = [(open(f, "rb").read(), os.stat(f).st_mtime_ns, os.stat(f).st_size) for f in mon_files]
    # 只前进指数（月度 meta 坏 → 拒收；指数推进到 12-09）
    newer_d, newer_m = sz_ok(extra_days="2026-12-09,10800.00")
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, bad_mon_meta),
               "sz_data": (200, newer_d), "sz_meta": (200, newer_m)}
    st3 = dump_update(d3, srv.endpoint)
    idx3 = st3["index"]
    szf3, _szmf3 = sz_online_files(d3)
    mon_after = [(open(f, "rb").read(), os.stat(f).st_mtime_ns, os.stat(f).st_size) for f in mon_files]
    c3 = (st3["online"]["status_kind"] == "bad_content"                # 月度本轮无采纳
          and mon_before == mon_after                                  # 字节与 mtime 均不变
          and idx3["update_status_kind"] == "updated"                  # 指数照常前进
          and idx3["source"] == "已下载" and idx3["last_date"] == "2026-12-09"
          and os.path.exists(szf3) and open(szf3, "rb").read() == newer_d
          and st3["months_count"] == 443)                              # 月度维持已下载的 2026-11
    rep["sz_split_results"] = {
        "monthly_bad_index_ok": {"monthly_kind": st["online"]["status_kind"],
                                 "index_kind": idx["update_status_kind"],
                                 "index_source": idx["source"],
                                 "index_written": os.path.exists(szf),
                                 "monthly_written": os.path.exists(os.path.join(d, "online_data.csv")),
                                 "months": st["months_count"], "PASS": c1},
        "index_bad_monthly_ok": {"monthly_kind": st2["online"]["status_kind"],
                                 "index_kind": idx2["update_status_kind"],
                                 "index_source": idx2["source"],
                                 "monthly_written": os.path.exists(os.path.join(d2, "online_data.csv")),
                                 "months": st2["months_count"],
                                 "color": st2["update_status_color"], "PASS": c2},
        "monthly_untouched_when_index_only": {
            "monthly_kind": st3["online"]["status_kind"],
            "monthly_bytes_and_mtime_unchanged": mon_before == mon_after,
            "index_kind": idx3["update_status_kind"], "index_last": idx3["last_date"],
            "months": st3["months_count"], "PASS": c3},
        "PASS": c1 and c2 and c3,
    }
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(d2, ignore_errors=True)
    shutil.rmtree(d3, ignore_errors=True)
    return c1 and c2 and c3


def step_sz_write_fail(rep, srv):
    """D1-12 写失败（A6/U4 同口径）：数据目录路径被同名文件占住 → 指数部分如实
    说明没能写入（异常类型 + 已保留现有数据），详情含完整路径；无落盘、无 .tmp。"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    base = tempfile.mkdtemp(prefix="cnus_szwf_")
    blocker = os.path.join(base, "blocker")           # 已存在的普通文件
    with open(blocker, "wb") as f:
        f.write(b"x")
    d = blocker + "\\sub"                             # 文件的子路径 → 目录建不出来
    before = sorted(os.listdir(base))
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    after = sorted(os.listdir(base))
    detail = idx.get("update_detail") or ""
    ok = (idx["update_status_kind"] == "error"
          and "深证成指本次未能更新" in (idx["update_status"] or "")
          and "没能写入本机的数据文件夹" in (idx["update_status"] or "")
          and d in detail
          and "online_sz_index.csv" in detail
          and idx["source"] == "内置" and idx["last_date"] == SZ_LAST
          and not os.path.isdir(d)
          and after == before)                        # 无落盘、无 .tmp（目录树无新文件）
    rep["sz_write_fail"] = {"kind": idx["update_status_kind"],
                            "status": idx["update_status"], "detail": detail,
                            "source": idx["source"], "base_contents": after, "PASS": ok}
    shutil.rmtree(base, ignore_errors=True)
    return ok


def step_sz_fresh_dir(rep, srv):
    """D1-13 全新数据目录首次更新：目录连同父级不存在 → 更新后目录建好、月度与
    指数两对文件齐、指数立即生效；不联网的运行不建目录（U5 同口径）。"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    base = tempfile.mkdtemp(prefix="cnus_szfd_")
    d = os.path.join(base, "fresh", "deep")
    srv.hits.clear()
    st_pre = dump([], d, srv.endpoint)
    lazy = (not os.path.exists(d) and len(srv.hits) == 0)
    st = dump_update(d, srv.endpoint)
    idx = st["index"]
    files = sorted(os.listdir(d)) if os.path.isdir(d) else []
    ok = (lazy and st["online"]["status_kind"] == "updated"
          and idx["update_status_kind"] == "updated"
          and idx["source"] == "已下载" and idx["last_date"] == "2026-12-08"
          and files == ["online_data.csv", "online_meta.json",
                        "online_sz_index.csv", "online_sz_meta.json"]
          and os.path.exists(os.path.join(d, "online_data.csv")))
    rep["sz_fresh_dir"] = {"lazy_dir_not_created": lazy, "files": files,
                           "index_source": idx["source"], "index_last": idx["last_date"],
                           "monthly_kind": st["online"]["status_kind"], "PASS": ok}
    shutil.rmtree(base, ignore_errors=True)
    return ok


def step_sz_local_corrupt(rep, srv):
    """D1-14 本地已下载文件损坏后回退内置（A7）：损坏的 online_sz_index.csv /
    online_sz_meta.json 被启动校验拒收 → 回退内置、原因进 --dump-state（downloaded
    节）、不弹模态框（无头 dump 正常退出）；再点更新能重新取回。另含 A7 的
    「已下载但末日早于内置」用例（校验过但 (e) 侧基线不过 → 忽略回退内置）。"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    base = tempfile.mkdtemp(prefix="cnus_szlc_")
    d = os.path.join(base, "d1")
    dump_update(d, srv.endpoint)                      # 先正常落盘
    # ① 损坏 CSV 字节
    szf, szmf = sz_online_files(d)
    with open(szf, "wb") as f:
        f.write(b"garbage not a csv")
    srv.hits.clear()
    st = dump([], d, srv.endpoint)
    idx = st["index"]
    c1 = (idx["source"] == "内置" and idx["last_date"] == SZ_LAST and idx["rows"] == 8733
          and idx["downloaded"]["exists"] is True and idx["downloaded"]["valid"] is False
          and idx["downloaded"]["reason"] and len(srv.hits) == 0)
    # ② 损坏 meta（CSV 完好）
    with open(szf, "wb") as f:
        f.write(good_d)
    with open(szmf, "wb") as f:
        f.write(b"\x00 broken")
    st2 = dump([], d, srv.endpoint)
    idx2 = st2["index"]
    c2 = (idx2["source"] == "内置" and idx2["downloaded"]["valid"] is False
          and bool(idx2["downloaded"]["reason"]))
    # ③ 再点「更新数据」能重新取回（A7→A8：损坏不粘死）
    st3 = dump_update(d, srv.endpoint)
    idx3 = st3["index"]
    c3 = (idx3["update_status_kind"] == "updated" and idx3["source"] == "已下载"
          and idx3["last_date"] == "2026-12-08"
          and open(szf, "rb").read() == good_d)
    # ④ A7：已下载且内容校验通过、但末日早于内置 → 忽略并回退内置，原因可查
    d4 = os.path.join(base, "d4")
    os.makedirs(d4)
    stal_d, stal_m = sz_stale()
    szf4, szmf4 = sz_online_files(d4)
    with open(szf4, "wb") as f:
        f.write(stal_d)
    with open(szmf4, "wb") as f:
        f.write(stal_m)
    st4 = dump([], d4, srv.endpoint)
    idx4 = st4["index"]
    c4 = (idx4["source"] == "内置" and idx4["last_date"] == SZ_LAST
          and idx4["downloaded"]["exists"] is True
          and idx4["downloaded"]["valid"] is False
          and bool(idx4["downloaded"]["reason"]))
    rep["sz_local_corrupt"] = {
        "csv_corrupt": {"source": idx["source"], "rows": idx["rows"],
                        "downloaded": idx["downloaded"], "PASS": c1},
        "meta_corrupt": {"source": idx2["source"], "downloaded": idx2["downloaded"], "PASS": c2},
        "recover_by_update": {"kind": idx3["update_status_kind"], "source": idx3["source"],
                              "last": idx3["last_date"], "PASS": c3},
        "older_than_builtin": {"source": idx4["source"], "last": idx4["last_date"],
                               "downloaded": idx4["downloaded"], "PASS": c4},
        "PASS": c1 and c2 and c3 and c4,
    }
    shutil.rmtree(base, ignore_errors=True)
    return c1 and c2 and c3 and c4


def step_sz_reset(rep, srv):
    """D1-15 恢复内置数据（A8）：指数与四条曲线同语义——删除已下载两件套、
    生效回内置；之后再点「更新数据」能重新取回。"""
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d = mkdata()
    st0 = dump_update(d, srv.endpoint)
    szf, szmf = sz_online_files(d)
    before = (st0["index"]["source"] == "已下载"
              and os.path.exists(szf) and os.path.exists(szmf))
    st1 = dump(["--reset-user-data"], d, srv.endpoint)
    idx1 = st1["index"]
    c1 = (idx1["source"] == "内置" and idx1["last_date"] == SZ_LAST
          and idx1["card_value_text"] == "10,701.06"
          and not os.path.exists(szf) and not os.path.exists(szmf)
          and not os.path.exists(os.path.join(d, "online_data.csv"))
          and st1["months_count"] == 442)
    st2 = dump_update(d, srv.endpoint)
    idx2 = st2["index"]
    c2 = (idx2["source"] == "已下载" and idx2["last_date"] == "2026-12-08"
          and os.path.exists(szf) and open(szf, "rb").read() == good_d)
    rep["sz_reset"] = {"after_update": before,
                       "after_reset": {"source": idx1["source"], "last": idx1["last_date"],
                                       "files_gone": not os.path.exists(szf),
                                       "months": st1["months_count"], "PASS": c1},
                       "re_fetch": {"source": idx2["source"], "last": idx2["last_date"], "PASS": c2},
                       "PASS": before and c1 and c2}
    shutil.rmtree(d, ignore_errors=True)
    return before and c1 and c2


def step_sz_screenshots(rep, srv):
    """D 截图（指数联网态，本地模拟服务，注明模拟）：更新成功后状态行含
    「深证成指已更新到 …」、脚注带「数据截至 …（联网更新）」、读数卡为指数新末日。"""
    os.makedirs(SHOTS, exist_ok=True)
    from exe_selftest import read_png
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d = mkdata()
    shot = os.path.join(SHOTS, "09_指数更新成功_本地模拟.png")
    p = run_exe(["--update-now", "--screenshot", shot, "--dump-state", "--view", "1y"], d, srv.endpoint)
    ok = p.returncode == 0 and os.path.exists(shot)
    st = json.loads(p.stdout.decode("utf-8")) if ok else {}
    idx = st.get("index", {})
    ok = ok and idx.get("source") == "已下载" and idx.get("last_date") == "2026-12-08"
    ok = ok and "深证成指已更新到 2026-12-08" in (idx.get("update_status") or "")
    if ok:
        png = read_png(shot)
        w = png[0] or 0
        h = png[1] or 0
        ok = ok and w > 0 and h > 0
    rep["sz_screenshots"] = {
        "09_index_updated_simulated": {"path": shot, "exists": os.path.exists(shot),
                                       "index_last": idx.get("last_date"),
                                       "note": "本地模拟服务生成", "PASS": ok},
        "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- D4：DPI / 最小窗口 / 截图
SHOTS_D4 = os.path.join(PROJ, "scratch", "exe", "shots")


def step_min_window_layout(rep, st_ref):
    """D4（§11 A9 验收）：最小窗口（MinimumSize 1100×640×s，客户区按 1100×s−32×s
    保守取）在 96/120/144 三档 DPI 下 LayoutAll 的算术复刻——固定位置控件全套
    公式独立于 exe 实现（与独审 wt6 的做法同口径）：显隐行右端不越客户区、按钮行
    起点为正、图表高 ≥ 60×s 且不与脚注叠压、脚注三行不叠压不出界、五卡等分不
    逾宽；脚注第三行「数据截至 …（来源）」后缀的实测文字宽度折算 96dpi 后仍
    在最小窗脚注矩形内（E1-15 同口径 1068−4）。"""
    ub = st_ref["ui_bounds"]
    win_lbl_w96 = ub["window_label"][2] * 96.0 / st_ref["dpi"]   # 「当前窗口」实测宽折 96dpi
    foot3_w96 = ub.get("foot3_text", [0, 0, 0, 0])[2] * 96.0 / st_ref["dpi"]
    per = {}
    ok_all = True
    for dpi in (96, 120, 144):
        s = dpi / 96.0
        # 客户区口径（96dpi 单位实测：SM_CXSIZEFRAME+SM_CXPADDEDBORDER=8/侧，
        # SM_CYCAPTION=23）：外框 1100×640 → 客户 1084×601，随 s 缩放（对高 DPI
        # 偏保守——物理边框不随 --dpi 同比放大）
        W = int(1084 * s)
        H = int(601 * s)
        pad = 16.0 * s
        gap = 12.0 * s
        # y 轴推进（LayoutAll 逐行：题 36+副 24+卡 78+12+预设 32+显隐 36+按钮 32+状态 21）
        y = 12.0 * s + 36.0 * s + 24.0 * s + 78.0 * s + 12.0 * s \
            + 32.0 * s + 36.0 * s + 32.0 * s + 21.0 * s
        foot_h = 63.0 * s
        chart_h = int(H - y - foot_h - 6.0 * s)
        chart_h_eff = max(chart_h, int(60.0 * s))
        card_w = (W - 2 * pad - 4 * gap) / 5.0
        cards_end = pad + 5 * (card_w + gap) - gap            # = W（等分构造）
        check_end = pad + 64.0 * s + 5 * 168.0 * s + 14.0 * s + 66.0 * s + 78.0 * s
        preset_end = pad + 46.0 * s + 96.0 * s + 14.0 * s + 66.0 * s + 86.0 * s \
            + 14.0 * s + 66.0 * s + 86.0 * s
        bx = W - pad - (92.0 + 92.0 + 112.0 + 16.0) * s       # 按钮行起点
        foot_rows = [(H - 53.0 * s, 16.0 * s), (H - 36.0 * s, 16.0 * s),
                     (H - 19.0 * s, 16.0 * s)]
        ok = (check_end <= W                                   # 显隐行右端（含缩放下拉）
              and preset_end + win_lbl_w96 * s <= W - pad + 1  # 预设行 + 当前窗口标签
              and bx >= pad + 8.0 * s                          # 按钮行不顶到左缘
              and chart_h_eff >= int(60.0 * s)
              and y + chart_h_eff <= H - foot_h - 6.0 * s + 1  # 图表不与脚注叠压
              and all(0 <= fy and fy + fh <= H + 1 for fy, fh in foot_rows)
              and all(foot_rows[i][0] + foot_rows[i][1] <= foot_rows[i + 1][0] + 1
                      for i in range(2))                       # 脚注三行互不叠压
              and card_w >= 150.0 * s                          # 五卡不挤成窄条
              and abs(cards_end - (W - pad)) <= 1.0            # 五卡恰填满左右边距之间
              and foot3_w96 * s <= (W - 2 * pad) - 4.0 * s)    # A9 后缀在最小窗脚注内
        per["dpi_%d" % dpi] = {
            "client": [W, H], "check_row_end": round(check_end, 1),
            "preset_row_end_plus_window": round(preset_end + win_lbl_w96 * s, 1),
            "button_row_x": round(bx, 1), "chart_h": chart_h_eff,
            "foot3_text_w_96dpi": round(foot3_w96, 1),
            "foot3_label_w": round(W - 2 * pad - 4.0 * s, 1), "PASS": ok}
        ok_all = ok_all and ok
    rep["min_window_layout"] = {"formula": "LayoutAll 逐行算术复刻（独立于 exe）",
                                "cases": per, "PASS": ok_all}
    return ok_all


def step_shots_d4(rep, srv):
    """D4 截图存 scratch/exe/shots/：默认窗口、近 1 年、更新后的状态（本地模拟
    服务，注明模拟）；每张都跑几何断言（不越界不重叠）。"""
    os.makedirs(SHOTS_D4, exist_ok=True)
    data, meta = snap_ok()
    good_d, good_m = sz_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta),
               "sz_data": (200, good_d), "sz_meta": (200, good_m)}
    d = mkdata()
    shots = [
        ("01_默认窗口.png", []),
        ("02_近1年.png", ["--view", "1y"]),
    ]
    per = {}
    ok_all = True
    for name, extra in shots:
        shot = os.path.join(SHOTS_D4, name)
        p = run_exe(["--screenshot", shot, "--dump-state"] + extra, d, srv.endpoint)
        st = json.loads(p.stdout.decode("utf-8")) if p.returncode == 0 else {}
        geo_ok, why = _geometry_ok(st) if st else (False, "no dump")
        ok = (p.returncode == 0 and os.path.exists(shot) and geo_ok)
        per[name] = {"rc": p.returncode, "exists": os.path.exists(shot),
                     "geometry": why if why else "ok", "PASS": ok}
        ok_all = ok_all and ok
    # 更新后的状态：先 --update-now 取到（本地模拟）再截图——状态行与脚注带指数更新结果
    shot3 = os.path.join(SHOTS_D4, "03_更新后的状态_本地模拟.png")
    p3 = run_exe(["--update-now", "--screenshot", shot3, "--dump-state"], d, srv.endpoint)
    st3 = json.loads(p3.stdout.decode("utf-8")) if p3.returncode == 0 else {}
    geo_ok3, why3 = _geometry_ok(st3) if st3 else (False, "no dump")
    idx3 = (st3.get("index") or {}) if st3 else {}
    ok3 = (p3.returncode == 0 and os.path.exists(shot3) and geo_ok3
           and idx3.get("source") == "已下载"
           and "深证成指已更新到 2026-12-08" in (idx3.get("update_status") or ""))
    per["03_更新后的状态_本地模拟.png"] = {
        "rc": p3.returncode, "exists": os.path.exists(shot3),
        "geometry": why3 if why3 else "ok", "index_last": idx3.get("last_date"),
        "note": "本地模拟服务生成", "PASS": ok3}
    ok_all = ok_all and ok3
    rep["shots_d4"] = {"dir": SHOTS_D4, "shots": per, "PASS": ok_all}
    shutil.rmtree(d, ignore_errors=True)
    return ok_all


# ---------------------------------------------------------------- 变异（D2，§11 深证成指第 3 段）
_SZ_MUTATIONS = [
    {
        # D2-1：去掉 sha256 校验 → 「sha256 不符 / 截断的 CSV」两用例会照常采纳落盘
        # （sz_bad_content 变红）；sz_split_results 的②用例（指数坏 sha + 月度好）
        # 同样不再拒收（红）。其余步骤（好数据不受影响）仍绿
        "name": "szmut1_no_sha_check",
        "desc": "去掉指数内容的 sha256 校验（A2-b）",
        "edits": [("app/OnlineUpdate.cs",
                   "            // (b) sha256 对下载/落盘的原始字节计算（字节级）\n"
                   "            if (!string.Equals(Sha256Hex(csvBytes), meta.DataSha256, StringComparison.OrdinalIgnoreCase))\n"
                   "            { reason = \"data_sha256 与 sz_index_daily.csv 实际 sha256 不一致\"; return false; }",
                   "            // 变异D2-1：去掉 sha256 校验（A2-b）")],
        "expect_red": ["sz_bad_content", "sz_split_results"],
    },
    {
        # D2-2：去掉末日回退保护 → 旧快照照常采纳（sz_stale 变红），其余仍绿
        "name": "szmut2_no_stale_guard",
        "desc": "去掉末日回退保护（A2-e）",
        "edits": [("app/OnlineUpdate.cs",
                   "            if (newLast < baselineSz)",
                   "            if (newLast < baselineSz && false)   // 变异D2-2：去掉回退保护")],
        "expect_red": ["sz_stale"],
    },
    {
        # D2-3：指数内容校验失败时把整体（月度）也判为失败 → A3 反例：sz_split_results
        # 的「指数失败 + 月度成功」用例与 sz_bad_content 的「月度照常」断言变红
        # （sz_stale 用的是 stale 类，不在折叠之列，仍绿——「其余绿」由它证明）
        "name": "szmut3_index_fail_fails_all",
        "desc": "指数内容校验失败时把整体判为失败（A3 反例）",
        "edits": [("app/OnlineUpdate.cs",
                   "            // 5) 收口：状态文字分部分如实说明（A3）；返回值与 status_kind 仍以月度",
                   "            // 变异D2-3：指数内容校验失败时把整体判为失败（A3 反例）\n"
                   "            if (SzLastStatusKind == \"bad_content\") { monOk = false; monKind = \"bad_content\"; }\n"
                   "            // 5) 收口：状态文字分部分如实说明（A3）；返回值与 status_kind 仍以月度")],
        "expect_red": ["sz_bad_content", "sz_split_results"],
    },
    {
        # D2-4：不校验行数 → 「行数与 meta 不符」用例照常采纳（sz_bad_content 变红）
        "name": "szmut4_no_rows_check",
        "desc": "不校验行数（A2-d）",
        "edits": [("app/OnlineUpdate.cs",
                   "            if (s.Count != meta.Rows)",
                   "            if (false && s.Count != meta.Rows)   // 变异D2-4：不校验行数")],
        "expect_red": ["sz_bad_content"],
    },
    {
        # 第 2 轮·独审专项裁决：已下载生效时 csv_sha256 仍报内置 sha → sz_success /
        # sz_equal 的「生效序列字节 sha」断言变红（sz_equal①喂的是内置同款数据
        # 两种口径同值，只有②能区分——两个子用例在同一步骤里）
        "name": "szmut5_csv_sha_builtin",
        "desc": "已下载生效时 csv_sha256 仍报内置 sha（口径反例）",
        "edits": [("app/MainForm.cs",
                   "            string effSha = _indexFromDownload ? _online.SzCsvSha256 : _indexBuiltin.CsvSha256;",
                   "            string effSha = _indexBuiltin.CsvSha256;   // 变异：已下载生效时仍报内置 sha")],
        "expect_red": ["sz_success", "sz_equal"],
    },
    {
        # 第 2 轮·建议项（独审 myMut5 揭示的缺口）：末日相等改成拒收 → sz_equal 的
        # 两个「相等 → uptodate+采纳落盘」子用例变红；sz_truncation①（末日语义上
        # 与基线相等）会被 stale 提前拦下、kind 不再是 truncated → 同红（如实申报）
        "name": "szmut6_equal_rejected",
        "desc": "末日相等改成拒收（相等语义反例）",
        "edits": [("app/OnlineUpdate.cs",
                   "            if (newLast < baselineSz)",
                   "            if (newLast <= baselineSz)   // 变异：末日相等也拒收")],
        "expect_red": ["sz_equal", "sz_truncation"],
    },
    {
        # 第 2 轮·建议项：去掉首部/行数护栏 → 截断样本照常采纳（sz_truncation①②
        # 变红；③正常采纳用例不受影响——「其余绿」由它与其他步骤证明）
        "name": "szmut7_no_truncation_guard",
        "desc": "去掉首部/行数护栏（疑似截断反例）",
        "edits": [("app/OnlineUpdate.cs",
                   "            bool guardOk = ComputeSzGuardBaseline(out guardFirst, out guardRows);\n"
                   "            if (guardOk\n"
                   "                && (series.Dates[0] > guardFirst || series.Count < guardRows))",
                   "            bool guardOk = ComputeSzGuardBaseline(out guardFirst, out guardRows);\n"
                   "            if (guardOk && false\n"
                   "                && (series.Dates[0] > guardFirst || series.Count < guardRows))   // 变异：去掉护栏")],
        "expect_red": ["sz_truncation"],
    },
    {
        # 第 2 轮·V-1：去掉 SzMeta.GetInt 的整数性检查 → rows 小数/超范围用例照常
        # 接受或另因行数不符拒收但文案不含整数关键词（sz_bad_content 变红）
        "name": "szmut8_no_int_check",
        "desc": "去掉 rows 整数性检查（V-1）",
        "edits": [("app/OnlineUpdate.cs",
                   "            // V-1（第 2 轮·独审重要项）：整数语义的数——小数部分非零（8735.9）或\n"
                   "            // 超出 Int32 范围（1e12）一律拒收，原因如实可定位（此前 (int) 截断把\n"
                   "            // 8735.9 当 8735 接受）。整数值的小数写法（8735.0）接受：JSON 只有一\n"
                   "            // 种数字类型，8735.0 数值上就是整数（个别 JSON 工具默认写 .0），转换\n"
                   "            // 精确。NaN/Infinity 同被拒。月度与指数两条 meta 的 GetInt 同规则。\n"
                   "            if (double.IsNaN(d) || d != Math.Floor(d))\n"
                   "                throw new FormatException(key + \" 应为整数（当前值非整数）: \" + d);\n"
                   "            if (d > int.MaxValue || d < int.MinValue)\n"
                   "                throw new FormatException(key + \" 超出 32 位整数范围: \" + d);",
                   "            // 变异：去掉 SzMeta.GetInt 的整数性检查（V-1）")],
        "expect_red": ["sz_bad_content"],
    },
    {
        # 第 2 轮·建议项：写指数文件时顺带改写月度两文件 → sz_split_results 的
        # 「月度字节与 mtime 不变」断言变红（①全新目录下月度文件本不该存在，同红）
        "name": "szmut9_touch_monthly",
        "desc": "写指数文件时顺带改写月度文件（独立性反例）",
        "edits": [("app/OnlineUpdate.cs",
                   "                AtomicWrite(SzDataFilePath, fetch.Data);\n"
                   "                AtomicWrite(SzMetaFilePath, fetch.Meta);",
                   "                AtomicWrite(SzDataFilePath, fetch.Data);\n"
                   "                AtomicWrite(SzMetaFilePath, fetch.Meta);\n"
                   "                AtomicWrite(DataFilePath, fetch.Data);   // 变异：写指数时顺带改写月度文件\n"
                   "                AtomicWrite(MetaFilePath, fetch.Meta);")],
        "expect_red": ["sz_split_results"],
    },
    {
        # 第 2 轮·建议项：去掉 MiniJson 递归深度上限（对象与数组两处）→ 深嵌套用例
        # 进程崩溃（StackOverflow 不可捕获），sz_bad_content 与月度 bad_content 的
        # try/except 记红（其余用例不受影响）
        "name": "szmut10_no_depth_limit",
        "desc": "去掉 MiniJson 递归深度上限（深嵌套崩溃反例）",
        "edits": [
            ("app/OnlineUpdate.cs",
             "        private static Dictionary<string, object> ParseObject(string s, ref int i, ref int depth)\n"
             "        {\n"
             "            if (++depth > MaxDepth)\n"
             "                throw new FormatException(\"JSON 嵌套超过 \" + MaxDepth + \" 层（疑似构造内容）\");",
             "        private static Dictionary<string, object> ParseObject(string s, ref int i, ref int depth)\n"
             "        {\n"
             "            // 变异：去掉深度上限（对象）"),
            ("app/OnlineUpdate.cs",
             "        private static List<object> ParseArray(string s, ref int i, ref int depth)\n"
             "        {\n"
             "            if (++depth > MaxDepth)\n"
             "                throw new FormatException(\"JSON 嵌套超过 \" + MaxDepth + \" 层（疑似构造内容）\");",
             "        private static List<object> ParseArray(string s, ref int i, ref int depth)\n"
             "        {\n"
             "            // 变异：去掉深度上限（数组）"),
        ],
        "expect_red": ["sz_bad_content", "bad_content"],
    },
]

_SZ_MUTATION_STEPS = ["sz_success", "sz_bad_content", "sz_stale", "sz_missing",
                      "sz_ok_false", "sz_split_results", "sz_equal", "sz_truncation",
                      "bad_content"]


def _run_subset(steps, report_path):
    """以子进程跑指定步骤子集（变异驱动用；报告写临时路径，不覆盖正式报告）。"""
    env = dict(os.environ)
    env["CNUS_ONLINE_REPORT"] = report_path
    try:
        os.remove(report_path)
    except OSError:
        pass
    p = subprocess.run([sys.executable, os.path.abspath(__file__),
                        "--only", ",".join(steps)],
                       capture_output=True, cwd=PROJ, timeout=1200, env=env)
    rep = {}
    try:
        with open(report_path, encoding="utf-8") as f:
            rep = json.load(f)
    except Exception:
        rep = {"parse_error": p.stdout.decode("utf-8", "replace")[-400:]}
    return p, rep


def _build_exe():
    p = subprocess.run([sys.executable, os.path.join(PROJ, "scripts", "build_exe.py")],
                       capture_output=True, cwd=PROJ, timeout=600)
    return p


def step_sz_mutations(rep):
    """D2 + 第 2 轮（§11 交卷口径）：10 条变异。每条：注入源码 → 重建 exe → 跑
    场景子集 → 指定步骤变红、其余绿；还原源码。全部结束后：重建一次、重跑子集
    确认全绿、源码与变异前逐字节一致。报告记录每条的命令、红/绿集合与还原校验。
    子集报告持久化到 scratch/exe/szmut_reports/（前两轮完整跑里 after_restore 子集
    两度出现环境性瞬态失败，报告留在 tempfile 目录随删无法定位——持久化后可回查）。"""
    files = ["app/OnlineUpdate.cs", "app/MainForm.cs"]
    originals = {f: open(os.path.join(PROJ, f), "rb").read() for f in files}
    exe_sha0 = sha256_bytes(open(EXE, "rb").read())
    tmpdir = os.path.join(PROJ, "scratch", "exe", "szmut_reports")
    os.makedirs(tmpdir, exist_ok=True)
    per = {}
    ok_all = True
    for mut in _SZ_MUTATIONS:
        name = mut["name"]
        # 注入（每处替换恰一次，否则该变异记为失败并跳过）
        edits_ok = True
        for path, old, new in mut["edits"]:
            fp = os.path.join(PROJ, path)
            src = open(fp, "rb").read().decode("utf-8")
            if src.count(old) != 1:
                edits_ok = False
                break
            open(fp, "w", encoding="utf-8", newline="").write(src.replace(old, new))
        if not edits_ok:
            per[name] = {"PASS": False, "error": "变异锚点不是唯一匹配"}
            ok_all = False
            continue
        bp = _build_exe()
        if bp.returncode != 0:
            per[name] = {"PASS": False,
                         "error": "变异构建失败: " + bp.stdout.decode("utf-8", "replace")[-300:]}
            # 还原再继续
            for f, b in originals.items():
                open(os.path.join(PROJ, f), "wb").write(b)
            ok_all = False
            continue
        rpt = os.path.join(tmpdir, name + ".json")
        _p, sub = _run_subset(_SZ_MUTATION_STEPS, rpt)
        summary = {e["step"]: e["PASS"] for e in sub.get("steps_summary", [])
                   if isinstance(e, dict) and "step" in e}
        red = sorted(k for k, v in summary.items() if v is False)
        expect = sorted(mut["expect_red"])
        # 意外红（红集合≠预期）→ 空载重试一次：环境性瞬态（本轮实测：构建链后
        # 偶发 exe 原生终止 0xC00001AD，stderr 空、变异代码在该用例不可达——
        # 非变异信号）。两次摘要都如实记录；真失败重试仍红。
        retry_rec = None
        if red != expect:
            first_red = list(red)
            _pr, sub = _run_subset(_SZ_MUTATION_STEPS, rpt + ".retry.json")
            summary = {e["step"]: e["PASS"] for e in sub.get("steps_summary", [])
                       if isinstance(e, dict) and "step" in e}
            red = sorted(k for k, v in summary.items() if v is False)
            retry_rec = {"first_red": first_red,
                         "note": "首次子集红集合≠预期，空载重试一次（详情见持久化报告）"}
        mut_ok = red == expect
        per[name] = {"desc": mut["desc"], "build": "python scripts/build_exe.py",
                     "subset_cmd": "python tests/exe_online_test.py --only %s"
                                   % ",".join(_SZ_MUTATION_STEPS),
                     "subset_steps": summary, "red_steps": red,
                     "expected_red": expect, "retry": retry_rec, "PASS": mut_ok}
        ok_all = ok_all and mut_ok
        # 还原（逐字节）
        for f, b in originals.items():
            open(os.path.join(PROJ, f), "wb").write(b)
    # 全部还原后：重建 + 重跑子集确认全绿；源码逐字节一致
    restore_ok = all(open(os.path.join(PROJ, f), "rb").read() == b
                     for f, b in originals.items())
    bp2 = _build_exe()
    time.sleep(2)          # 构建后短暂安定（文件系统缓存/杀软扫描新 exe），降瞬态
    rpt2 = os.path.join(tmpdir, "after_restore.json")
    p2, sub2 = _run_subset(_SZ_MUTATION_STEPS, rpt2)
    summary2 = {e["step"]: e["PASS"] for e in sub2.get("steps_summary", [])
                if isinstance(e, dict) and "step" in e}
    # 子集报告为空或出现红步骤（子进程崩溃/超时等环境性瞬态——前两轮完整跑里
    # after_restore 两度如此，空载复跑即绿）→ 重试一次；两次的摘要都如实记录，
    # 首次失败详情在持久化报告 scratch/exe/szmut_reports/after_restore.json
    retry_note = None
    first_summary = None
    if not (bool(summary2) and all(summary2.values())):
        first_summary = dict(summary2) or (str(sub2.get("parse_error"))[-300:]
                                          if "parse_error" in sub2 else "empty report")
        retry_note = "首次子集未全绿（疑似环境性瞬态），重试一次；首次摘要记入 first_attempt"
        p2, sub2 = _run_subset(_SZ_MUTATION_STEPS, rpt2 + ".retry.json")
        summary2 = {e["step"]: e["PASS"] for e in sub2.get("steps_summary", [])
                    if isinstance(e, dict) and "step" in e}
    all_green = bool(summary2) and all(summary2.values())
    exe_sha1 = sha256_bytes(open(EXE, "rb").read())
    per["after_restore"] = {"sources_byte_identical": restore_ok,
                            "build": "python scripts/build_exe.py",
                            "build_rc": bp2.returncode,
                            "subset_all_green": all_green,
                            "subset_steps": summary2,
                            "retry": retry_note,
                            "first_attempt": first_summary,
                            "exe_sha256_before": exe_sha0,
                            "exe_sha256_after": exe_sha1,
                            "note": "同一源码两次构建（csc 非 deterministic，PE 时间戳可不同）",
                            "PASS": restore_ok and all_green and bp2.returncode == 0}
    ok_all = ok_all and restore_ok and all_green
    rep["sz_mutations"] = {"mutations": per, "PASS": ok_all,
                           "subset_reports_dir": "scratch/exe/szmut_reports/"}
    # 报告持久化（不再 rmtree）：瞬态失败可回查 per 用例详情
    return ok_all


# ---------------------------------------------------------------- 主入口
def main() -> int:
    only = None
    if len(sys.argv) > 2 and sys.argv[1] == "--only":
        only = [s for s in sys.argv[2].split(",") if s]
        sys.argv = [sys.argv[0]] + sys.argv[3:]
    report_path = os.environ.get("CNUS_ONLINE_REPORT") or REPORT
    rep = {"exe": EXE, "exe_sha256": sha256_bytes(open(EXE, "rb").read()), "steps": {}}

    def want(name):
        return only is None or name in only

    results = []
    srv = MockServer()
    try:
        if want("success"):
            results.append(("success", step_success(rep["steps"], srv)))
        if want("sha_refused_fallback"):
            results.append(("sha_refused_fallback", step_sha_refused_fallback(rep["steps"], srv)))
        if want("bad_content"):
            results.append(("bad_content", step_bad_content(rep["steps"], srv)))
        if want("net_failures"):
            results.append(("net_failures", step_net_failures(rep["steps"], srv)))
        if want("uptodate"):
            results.append(("uptodate", step_uptodate(rep["steps"], srv)))
        if want("partial_source"):
            results.append(("partial_source", step_partial_source(rep["steps"], srv)))
        if want("build_snapshot"):
            results.append(("build_snapshot", step_build_snapshot(rep["steps"])))
        if want("hook_restriction"):
            results.append(("hook_restriction", step_hook_restriction(rep["steps"], srv)))
        if want("user_bad_csv"):
            results.append(("user_bad_csv", step_user_bad_csv(rep["steps"])))
        if want("dpi_geometry"):
            results.append(("dpi_geometry", step_dpi_geometry(rep["steps"])))
        # D4：96/120/144 几何 + 最小窗口 LayoutAll 算术复刻（用 96dpi 的 dump 做参照）
        if want("min_window_layout"):
            d96 = mkdata()
            st_ref = dump(["--dpi", "96"], d96)
            results.append(("min_window_layout", step_min_window_layout(rep["steps"], st_ref)))
            shutil.rmtree(d96, ignore_errors=True)
        if want("zoom_pan"):
            results.append(("zoom_pan", step_zoom_pan(rep["steps"])))
        if want("ui_state"):
            results.append(("ui_state", step_ui_state(rep["steps"], srv)))
        if want("reset_semantics"):
            results.append(("reset_semantics", step_reset_semantics(rep["steps"], srv)))
        if want("local_corrupt"):
            results.append(("local_corrupt", step_local_corrupt(rep["steps"], srv)))
        if want("fresh_dir_update"):
            results.append(("fresh_dir_update", step_fresh_dir_update(rep["steps"], srv)))
        if want("unwritable_dir"):
            results.append(("unwritable_dir", step_unwritable_dir(rep["steps"], srv)))
        # ---- 深证成指联网场景（§11 A 段，D1）----
        if want("sz_success"):
            results.append(("sz_success", step_sz_success(rep["steps"], srv)))
        if want("sz_bad_content"):
            results.append(("sz_bad_content", step_sz_bad_content(rep["steps"], srv)))
        if want("sz_stale"):
            results.append(("sz_stale", step_sz_stale(rep["steps"], srv)))
        if want("sz_missing"):
            results.append(("sz_missing", step_sz_missing(rep["steps"], srv)))
        if want("sz_ok_false"):
            results.append(("sz_ok_false", step_sz_ok_false(rep["steps"], srv)))
        if want("sz_split_results"):
            results.append(("sz_split_results", step_sz_split_results(rep["steps"], srv)))
        # ---- 第 2 轮·独审后修复的新场景 ----
        if want("sz_equal"):
            results.append(("sz_equal", step_sz_equal(rep["steps"], srv)))
        if want("sz_truncation"):
            results.append(("sz_truncation", step_sz_truncation(rep["steps"], srv)))
        if want("sz_write_fail"):
            results.append(("sz_write_fail", step_sz_write_fail(rep["steps"], srv)))
        if want("sz_fresh_dir"):
            results.append(("sz_fresh_dir", step_sz_fresh_dir(rep["steps"], srv)))
        if want("sz_local_corrupt"):
            results.append(("sz_local_corrupt", step_sz_local_corrupt(rep["steps"], srv)))
        if want("sz_reset"):
            results.append(("sz_reset", step_sz_reset(rep["steps"], srv)))
        # ---- 截图（既有 06/08 + 指数 09 + D4 shots/）----
        if want("screenshots"):
            results.append(("screenshots", step_screenshots(rep["steps"], srv)))
        if want("sz_screenshots"):
            results.append(("sz_screenshots", step_sz_screenshots(rep["steps"], srv)))
        if want("shots_d4"):
            results.append(("shots_d4", step_shots_d4(rep["steps"], srv)))
        if want("real_smoke"):
            results.append(("real_smoke", step_real_smoke(rep["steps"])))
        # ---- 变异（D2）放最后：期间会多次重建 dist/观澜.exe，最终以还原后的源码
        # 重建（与前文步骤所用源码逐字节一致）----
        if want("sz_mutations"):
            results.append(("sz_mutations", step_sz_mutations(rep["steps"])))
    finally:
        srv.stop()

    ok = all(v for _k, v in results)
    rep["steps_summary"] = [{"step": k, "PASS": v} for k, v in results]
    rep["PASS"] = ok
    os.makedirs(os.path.dirname(report_path), exist_ok=True)
    with open(report_path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
