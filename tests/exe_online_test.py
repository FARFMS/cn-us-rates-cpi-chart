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
    O7  真实联网冒烟（不带 --test-endpoint）：快照仓库当前为空 → 优雅失败，
        继续显示内置数据（快照由控制器首次发布后，还需再跑一次真实成功路径）
    O8  build_snapshot.py：--check 通过；data.csv 与 data/merged/builtin.csv 逐字节一致；
        meta.json 键序固定；notes 覆盖已知数据缺口
    O9  --test-endpoint 钩子只接受 127.0.0.1（其他主机 → 退出码 2）；
        无头 dump 模式不联网（模拟服务收到 0 个请求）
    O10 user_data.csv 含坏行（坏月份/坏数值）：好行仍生效、坏行被报告（状态行 +
        dump-state）、文件未被改写、退出码 0；所有行都坏 → severe 标记（交互弹窗路径）
    O11 --dpi 96 / 144：布局按该 DPI 缩放，几何断言（全部在客户区内、无越界无重叠）
    O12 --zoom / --pan（与滚轮/拖动同一代码路径）：「当前窗口」文字随之变化
    截图（scratch/exe/v2/）：更新成功态（本地模拟，注明模拟）/ 已是最新态（模拟）/
    更新失败态（真实联网：快照仓库为空）

所有 exe 运行都带 --data-dir 临时目录（不写真实 %LOCALAPPDATA%）。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import hashlib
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

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
EXE = os.path.join(PROJ, "dist", "中美利率与CPI四曲线.exe")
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
    ok = st["months_count"] == 443 and st["last_data_month"] == "2026-11"
    ok = ok and st["online"]["status_kind"] == "updated"
    ok = ok and st["online"]["last_month"] == "2026-11"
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

    for name, bad_data, bad_meta in cases:
        srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, bad_data), "meta": (200, bad_meta)}
        d = mkdata()
        st = dump_update(d, srv.endpoint)
        ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
              and st["online"]["status_kind"] == "bad_content"
              and "校验未通过" in st["online"]["status"]
              and untouched(d))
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
            and untouched(d))
    rep["net_timeout"] = {"status": st["online"]["status"], "months": st["months_count"],
                          "elapsed_s": round(elapsed, 1), "PASS": ok_b}
    shutil.rmtree(d, ignore_errors=True)
    return ok_a and ok_b


def step_uptodate(rep, srv):
    """O5 快照不比本地新 → “已是最新”（e 类，正常态）；数据不变，快照仍落盘。"""
    data, meta = snap_builtin_asis()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    st = dump_update(d, srv.endpoint)
    ok = (st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
          and st["online"]["status_kind"] == "uptodate"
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


def step_real_smoke(rep):
    """O7 真实联网冒烟：快照仓库当前为空 → 优雅失败并继续显示内置数据。"""
    d = mkdata()
    t0 = time.time()
    p = run_exe(["--update-now", "--dump-state"], d, None, timeout=120)
    elapsed = time.time() - t0
    st = json.loads(p.stdout.decode("utf-8")) if p.returncode == 0 else None
    ok = (p.returncode == 0 and st is not None
          and st["months_count"] == 442 and ref_points(st) == BUILTIN_POINTS
          and st["online"]["status_kind"] not in ("updated", "uptodate")
          and st["online"]["status"] and "已保留现有数据" in st["online"]["status"]
          and untouched(d))
    rep["real_smoke_empty_repo"] = {
        "rc": p.returncode, "elapsed_s": round(elapsed, 1),
        "status_kind": st["online"]["status_kind"] if st else None,
        "status": st["online"]["status"] if st else p.stderr.decode("utf-8", "replace")[-300:],
        "months": st["months_count"] if st else None,
        "online_files_written": not untouched(d), "PASS": ok,
        "note": "快照仓库当前为空 → 应优雅失败；控制器首次发布快照后需再跑一次真实成功路径",
    }
    # 失败态截图（真实联网）
    shot = os.path.join(SHOTS, "07_更新失败_真实空仓库.png")
    os.makedirs(SHOTS, exist_ok=True)
    d2 = mkdata()
    p2 = run_exe(["--update-now", "--screenshot", shot], d2, None, timeout=120)
    rep["real_smoke_empty_repo"]["screenshot"] = {
        "path": shot, "rc": p2.returncode, "exists": os.path.exists(shot),
    }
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
    rep["hook_restriction"] = {
        "external_host_rc": p.returncode, "private_ip_rc": p2.returncode, "https_rc": p3.returncode,
        "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_screenshots(rep, srv):
    """D 节截图：成功态/已是最新态（本地模拟服务，注明模拟）。"""
    os.makedirs(SHOTS, exist_ok=True)
    data, meta = snap_ok()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data), "meta": (200, meta)}
    d = mkdata()
    shot = os.path.join(SHOTS, "06_更新成功_本地模拟.png")
    p = run_exe(["--update-now", "--screenshot", shot, "--view", "1y"], d, srv.endpoint)
    ok = p.returncode == 0 and os.path.exists(shot)

    data2, meta2 = snap_builtin_asis()
    srv.cfg = {"sha": (200, GOOD_SHA), "data": (200, data2), "meta": (200, meta2)}
    d2 = mkdata()
    shot2 = os.path.join(SHOTS, "08_已是最新_本地模拟.png")
    p2 = run_exe(["--update-now", "--screenshot", shot2, "--view", "1y"], d2, srv.endpoint)
    ok = ok and p2.returncode == 0 and os.path.exists(shot2)
    rep["screenshots"] = {
        "06_success_simulated": {"path": shot, "exists": os.path.exists(shot), "note": "本地模拟服务生成"},
        "08_uptodate_simulated": {"path": shot2, "exists": os.path.exists(shot2), "note": "本地模拟服务生成"},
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
        results.append(("screenshots", step_screenshots(rep["steps"], srv)))
        results.append(("real_smoke_empty_repo", step_real_smoke(rep["steps"])))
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
