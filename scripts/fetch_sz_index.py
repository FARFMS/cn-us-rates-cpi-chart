#!/usr/bin/env python
# 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
# -*- coding: utf-8 -*-
"""
fetch_sz_index.py — 深证成指（399001）日线收盘价取数脚本（可重跑，纯标准库）
=========================================================================

产出（UTF-8 无 BOM、LF、表头 ``date,close``、日期升序、收盘保留官方 4 位小数字面量）：
    data/raw/sz_index_399001_daily.csv —— 一个交易日一行，1991-04-03 起至来源最新交易日。

数据来源（docs/DATA_SOURCES_SZ.md，REQUIREMENTS §11）：
    主源（默认）：国证指数网（深圳证券信息有限公司，399001 的编制机构）
        https://hq.cnindex.com.cn/market/market/getIndexDailyDataWithDataFormat
        一次请求返回全历史；JSON 的 data.data 为行数组（日期**倒序**），行内
        下标 0=日期、5=收盘（4 位小数）。无密钥，对 UA/Referer 无硬性要求。
    备源（--source em）：东方财富 push2his（secid=0.399001, klt=101, fqt=0），
        klines 每项「日期,开盘,收盘,…」，收盘 2 位小数。已知问题：缺 2 个交易日
        （1995-11-17、1996-04-01）、1995 年整体错位一天、2007–09 有系统性偏移——
        备源只允许在 build_snapshot.py 的回退逻辑中「追加尾部新交易日」，不得用它
        重写历史段；本脚本 --source em 也不默认写基准文件，必须显式 --out。

校验（任一不过即视为本次失败，不写任何文件，退出码 2，原因打印到 stderr）：
    表头与列数；日期格式与日历合法性；严格递增（含重复行）；收盘可解析且 > 0；
    首日必须为 1991-04-03；行数不少于 8000；末日不早于已有基准文件的末日（防回退）；
    行数不少于已有基准文件的行数（防中段截断——末日与首日都对但中段缺行同样拒绝，
    没有 data/raw 基准文件时不检查；仅主源 cnindex 与 --file 模式做此比较：备源
    --source em 结构性行数偏少（缺 2 个交易日）且从不写基准文件，其发布安全性由
    build_snapshot 的 30 个重叠交易日比对把关）；文件为 UTF-8 无 BOM、LF 换行；
    收盘恰为 4 位小数字面量（纯字符串补零，不经浮点重排——官方 988.05 落盘为
    988.0500，10701.0591 原样保留）。

用法（在仓库根目录）：
    python scripts/fetch_sz_index.py                        # 主源取数 + 校验 + 写基准文件
    python scripts/fetch_sz_index.py --check                # 只取数校验，不写任何文件
                                                             # （--archive 组合亦不留档）
    python scripts/fetch_sz_index.py --check --file <CSV>   # 只校验本地文件，不联网
    python scripts/fetch_sz_index.py --source em --out <路径>   # 备源取数（对照/回退用）
    python scripts/fetch_sz_index.py --archive              # 另将本次原始响应按日期 gzip
                                                             # 留档到 data/raw/_download/

测试钩子（环境变量，默认不设即真实地址）：SZ_CNI_API / SZ_EM_API 可覆写两个接口地址，
供离线/失败路径模拟；SZ_PREV_CSV_URL / SZ_PREV_META_URL 见 build_snapshot.py。

退出码：0 成功；1 取数/网络失败；2 数据校验失败（未写文件）。
成功时 stdout 打印 JSON 摘要（行数、首末日期、来源、sha256、相对已有文件新增的
交易日列表）。本脚本不做 git 操作。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import argparse
import datetime
import gzip
import hashlib
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_CSV = BASE_DIR / "data" / "raw" / "sz_index_399001_daily.csv"
DL_DIR = BASE_DIR / "data" / "raw" / "_download"

INDEX_CODE = "399001"
FIRST_DATE = "1991-04-03"          # 官方序列最早日（深交所 1990-12-01 才开业，无更早数据）
MIN_ROWS = 8000
HEADER = "date,close"

CNI_API = os.environ.get(
    "SZ_CNI_API",
    "https://hq.cnindex.com.cn/market/market/"
    "getIndexDailyDataWithDataFormat")
EM_API = os.environ.get(
    "SZ_EM_API",
    "https://push2his.eastmoney.com/api/qt/stock/kline/get")

UA = ("Mozilla/5.0 (compatible; guanlan-sz-fetch/1.0; "
      "repo-local scripts/fetch_sz_index.py)")
TIMEOUT_S = 30                     # 主源全量响应实测 1–3 秒，30 秒为宽松上限
RETRIES = 3                        # 总尝试 3 次，间隔递增 10s / 30s
BACKOFF_S = (10, 30)

_CLOSE_LITERAL_RE = re.compile(r"\d+(?:\.\d+)?")
_DATE_RE = re.compile(r"\d{4}-\d{2}-\d{2}")


# ----------------------------------------------------------------------------
# HTTP（超时 + 3 次重试，间隔递增）
# ----------------------------------------------------------------------------
def http_get(url: str, timeout: int = TIMEOUT_S, retries: int = RETRIES) -> bytes:
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(
                url, headers={"User-Agent": UA,
                              "Accept": "application/json, text/plain, */*"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            last = e
            if i < retries - 1:
                wait = BACKOFF_S[min(i, len(BACKOFF_S) - 1)]
                print("[fetch_sz_index] 第 %d 次请求失败：%s；%d 秒后重试"
                      % (i + 1, e, wait), file=sys.stderr)
                time.sleep(wait)
    raise RuntimeError("GET 失败（共尝试 %d 次）%s：%r" % (retries, url, last))


# ----------------------------------------------------------------------------
# 取数：主源 / 备源 → [(date, close_literal)] 升序
# ----------------------------------------------------------------------------
def fetch_cnindex_rows():
    """主源：国证指数官方接口。返回 (升序行列表, 原始响应字节)。

    行内下标 0=日期、5=收盘；json 以 parse_float=str / parse_int=str 解析，
    收盘保留源字面量（988.05 / 1000.0 / 10701.0591），不经浮点。
    """
    end = (datetime.date.today() + datetime.timedelta(days=1)).isoformat()
    # endDate 取「明天」：Actions runner 为 UTC 时区，日期可能落后于北京时间一天；
    # 接口对超过最新交易日的 endDate 只是不返回更多行，无副作用。
    q = urllib.parse.urlencode({
        "indexCode": INDEX_CODE, "startDate": "1990-01-01",
        "endDate": end, "frequency": "day"})
    raw = http_get("%s?%s" % (CNI_API, q))
    try:
        doc = json.loads(raw.decode("utf-8"), parse_float=str, parse_int=str)
    except Exception as e:  # noqa: BLE001
        raise RuntimeError("主源响应不是合法 JSON：%r" % e)
    rows = (doc.get("data") or {}).get("data") if isinstance(doc.get("data"), dict) else None
    if doc.get("code") not in (200, "200") or not isinstance(rows, list) or not rows:
        raise RuntimeError("主源响应结构异常：code=%r data.data=%r"
                           % (doc.get("code"),
                              "list[%d]" % len(rows) if isinstance(rows, list) else type(rows).__name__))
    out = []
    for i, r in enumerate(rows):
        if not isinstance(r, list) or len(r) < 6 or r[0] is None or r[5] is None:
            raise RuntimeError("主源第 %d 行结构异常（列数不足或空值）：%r" % (i, r))
        out.append((str(r[0]), str(r[5])))
    out.sort(key=lambda x: x[0])   # 接口按日期倒序返回，转为升序（重复日期由校验拒绝）
    return out, raw


def fetch_eastmoney_rows():
    """备源：东方财富 push2his。返回 (升序行列表, 原始响应字节)。收盘 2 位小数字面量。"""
    q = urllib.parse.urlencode({
        "secid": "0.%s" % INDEX_CODE, "klt": "101", "fqt": "0",
        "beg": "19900101", "end": "20500101",
        "fields1": "f1,f2,f3,f4,f5,f6",
        "fields2": "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61"})
    raw = http_get("%s?%s" % (EM_API, q))
    try:
        doc = json.loads(raw.decode("utf-8"))
    except Exception as e:  # noqa: BLE001
        raise RuntimeError("备源响应不是合法 JSON：%r" % e)
    klines = (doc.get("data") or {}).get("klines")
    if not isinstance(klines, list) or not klines:
        raise RuntimeError("备源响应结构异常：klines=%r"
                           % ("list[%d]" % len(klines) if isinstance(klines, list) else type(klines).__name__))
    out = []
    for i, k in enumerate(klines):
        p = k.split(",")
        if len(p) < 3 or not p[0] or not p[2]:
            raise RuntimeError("备源第 %d 个 kline 结构异常：%r" % (i, k))
        out.append((p[0], p[2]))   # 「日期,开盘,收盘,…」→ 下标 2 为收盘
    out.sort(key=lambda x: x[0])
    return out, raw


# ----------------------------------------------------------------------------
# 格式化与校验
# ----------------------------------------------------------------------------
def fmt_close4(literal, where: str) -> str:
    """收盘字面量 → 恰为 4 位小数（纯字符串补零，不经浮点）。

    官方字面量最多 4 位小数（988.05→988.0500，1000.0→1000.0000，
    10701.0591 原样）；超过 4 位视为非官方口径，拒绝而不是四舍五入。
    """
    s = str(literal).strip()
    if not _CLOSE_LITERAL_RE.fullmatch(s):
        raise ValueError("%s：收盘 %r 不是纯数字字面量" % (where, literal))
    if "." in s:
        ip, dec = s.split(".")
        if len(dec) > 4:
            raise ValueError("%s：收盘 %r 小数位超过 4（非官方字面量）" % (where, s))
        dec = dec.ljust(4, "0")
    else:
        ip, dec = s, "0000"
    return "%s.%s" % (ip, dec)


def build_csv_bytes(rows) -> bytes:
    """[(date, close_literal)] 升序 → 与基准同格式的 CSV 字节。"""
    lines = [HEADER]
    for d, c in rows:
        lines.append("%s,%s" % (d, fmt_close4(c, d)))
    return ("\n".join(lines) + "\n").encode("utf-8")


def last_date_of(csv_bytes: bytes):
    """已通过校验的日线 CSV 的末行日期；空文件返回 None。"""
    lines = csv_bytes.decode("utf-8").rstrip("\n").split("\n")
    return lines[-1].split(",")[0] if len(lines) > 1 else None


def validate_csv_bytes(csv_bytes: bytes, prev_last=None, prev_rows=None) -> list:
    """逐项校验（与基准文件格式一致）。返回中文问题清单（空 = 通过）。

    prev_last：已有文件的末日（防回退基准，通常为 data/raw 当前文件的末日）。
    prev_rows：已有文件的行数（防中段截断——首末日都正确但中段缺行同样拒绝；
    None 表示不检查，如没有已有文件时）。
    """
    problems = []
    try:
        text = csv_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return ["文件不是合法 UTF-8"]
    if text.startswith("\ufeff"):
        problems.append("文件带 BOM（应为 UTF-8 无 BOM）")
    if "\r" in text:
        problems.append("文件含 CR（应为 LF 换行）")
    if not text.endswith("\n"):
        problems.append("文件末行缺少换行符")
    lines = text.split("\n")
    if lines and lines[-1] == "":
        lines = lines[:-1]
    if not lines:
        return problems + ["文件为空"]
    if lines[0] != HEADER:
        problems.append("表头应为 %r，实际 %r" % (HEADER, lines[0]))
    prev = None
    for i, ln in enumerate(lines[1:]):
        n = i + 2
        p = ln.split(",")
        if len(p) != 2:
            problems.append("第 %d 行应为 2 列，实际 %d 列：%r" % (n, len(p), ln))
            continue
        d, c = p
        if not _DATE_RE.fullmatch(d):
            problems.append("第 %d 行日期格式非 YYYY-MM-DD：%r" % (n, d))
            continue
        try:
            datetime.date.fromisoformat(d)
        except ValueError:
            problems.append("第 %d 行日期不存在：%r" % (n, d))
            continue
        if prev is not None and d <= prev:
            problems.append("第 %d 行日期非严格递增（含重复/乱序）：%r 之后 %r" % (n, prev, d))
        prev = d
        if not re.fullmatch(r"\d+\.\d{4}", c):
            problems.append("第 %d 行收盘非 4 位小数字面量：%r" % (n, c))
            continue
        try:
            v = float(c)
        except ValueError:
            problems.append("第 %d 行收盘不可解析：%r" % (n, c))
            continue
        if not (v > 0 and math.isfinite(v)):
            problems.append("第 %d 行收盘非正数/非有限数：%r" % (n, c))
    rows = len(lines) - 1
    if rows < MIN_ROWS:
        problems.append("行数 %d 少于 %d" % (rows, MIN_ROWS))
    if rows >= 1 and lines[1].split(",")[0] != FIRST_DATE:
        problems.append("首日应为 %s，实际 %r" % (FIRST_DATE, lines[1].split(",")[0]))
    if rows >= 1 and prev_last:
        last = lines[-1].split(",")[0]
        if last < prev_last:
            problems.append("末日 %s 早于已有文件末日 %s（数据回退）" % (last, prev_last))
    if prev_rows and rows < prev_rows:
        problems.append("行数 %d 少于已有文件行数 %d（疑似中段截断）" % (rows, prev_rows))
    return problems


# ----------------------------------------------------------------------------
# 落盘与留档
# ----------------------------------------------------------------------------
def write_bytes_atomic(path: Path, payload: bytes):
    """临时文件 + os.replace 原子落盘，避免下游读到半截文件。"""
    tmp = path.with_suffix(path.suffix + ".tmp")
    with open(tmp, "wb") as f:
        f.write(payload)
    os.replace(tmp, path)


def archive_raw(source: str, raw: bytes, today: datetime.date) -> str:
    """原始响应 gzip 留档（文件名带日期；全量 JSON 约 0.9 MB，按 _download/ 惯例
    已属偏大，压缩后保存，取舍见 docs/DATA_SOURCES_SZ.md §9）。"""
    DL_DIR.mkdir(parents=True, exist_ok=True)
    name = "%s_399001_full_%s.json.gz" % (source, today.isoformat())
    path = DL_DIR / name
    with gzip.open(path, "wb", compresslevel=9) as f:
        f.write(raw)
    return str(path)


def sha256_of(payload: bytes) -> str:
    return hashlib.sha256(payload).hexdigest()


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def main() -> int:
    ap = argparse.ArgumentParser(
        description="深证成指（399001）日线收盘价取数（主源国证指数，备源东方财富）")
    ap.add_argument("--source", choices=["cnindex", "em"], default="cnindex",
                    help="数据源：cnindex=国证指数官方（默认）；em=东方财富备源")
    ap.add_argument("--out", help="输出 CSV 路径（默认 data/raw/sz_index_399001_daily.csv，"
                                  "仅主源模式可省略）")
    ap.add_argument("--check", action="store_true",
                    help="只取数校验，不写任何文件（--archive 组合亦不留档）")
    ap.add_argument("--file", help="只校验本地 CSV 文件（不联网、不写入）")
    ap.add_argument("--archive", action="store_true",
                    help="将本次原始响应按日期 gzip 留档到 data/raw/_download/")
    args = ap.parse_args()

    today = datetime.date.today()

    # —— 模式一：只校验本地文件 ——
    if args.file:
        path = Path(args.file)
        if not path.exists():
            print("[fetch_sz_index] 文件不存在：%s" % path, file=sys.stderr)
            return 1
        payload = path.read_bytes()
        prev_last, prev_rows = None, None
        if RAW_CSV.exists() and RAW_CSV.resolve() != path.resolve():
            prev_bytes = RAW_CSV.read_bytes()
            prev_last = last_date_of(prev_bytes)
            prev_rows = prev_bytes.decode("utf-8").count("\n") - 1
        problems = validate_csv_bytes(payload, prev_last=prev_last, prev_rows=prev_rows)
        report = {
            "source": "file", "mode": "file-check", "file": str(path),
            "rows": payload.decode("utf-8").count("\n") - 1,
            "first_date": None, "last_date": None,
            "prev_last": prev_last, "problems": problems,
            "PASS": not problems,
        }
        lines = payload.decode("utf-8", errors="replace").rstrip("\n").split("\n")
        if len(lines) > 1 and "," in lines[1]:
            report["first_date"], report["first_close"] = lines[1].split(",", 1)
            report["last_date"], report["last_close"] = lines[-1].split(",", 1)
        print(json.dumps(report, ensure_ascii=False, indent=1))
        if problems:
            for p in problems:
                print("[fetch_sz_index] 校验未通过：%s" % p, file=sys.stderr)
            return 2
        return 0

    # —— 备源不允许默认写基准文件（S2：备源只允许尾部追加，不得重写历史段）——
    if args.source == "em" and not args.out and not args.check:
        ap.error("--source em 不允许写默认基准文件 data/raw/sz_index_399001_daily.csv"
                 "（备源只允许在 build_snapshot 回退逻辑中做尾部追加）；"
                 "请用 --out 显式指定对照输出路径，或改用 --check")

    # —— 取数（超时 + 3 次递增间隔重试）——
    t0 = time.time()
    try:
        if args.source == "cnindex":
            rows, raw = fetch_cnindex_rows()
        else:
            rows, raw = fetch_eastmoney_rows()
    except Exception as e:  # noqa: BLE001
        print("[fetch_sz_index] %s取数失败：%s"
              % ("主源" if args.source == "cnindex" else "备源", e), file=sys.stderr)
        return 1
    fetch_seconds = time.time() - t0

    # —— 组装与校验（任一不过：不写文件，退出码 2）——
    try:
        csv_bytes = build_csv_bytes(rows)
    except ValueError as e:
        print("[fetch_sz_index] 组装失败：%s" % e, file=sys.stderr)
        return 2
    prev_last, prev_rows, prev_bytes = None, None, None
    if RAW_CSV.exists():
        prev_bytes = RAW_CSV.read_bytes()
        prev_last = last_date_of(prev_bytes)
        prev_rows = prev_bytes.decode("utf-8").count("\n") - 1
    problems = validate_csv_bytes(
        csv_bytes, prev_last=prev_last,
        # 防中段截断护栏只在主源路径比对已有基准行数（--file 模式在上方已各自比对）：
        # 备源 em 结构性行数偏少（缺 1995-11-17、1996-04-01 两个交易日）且从不写
        # 基准文件，其发布安全性由 build_snapshot 的 30 个重叠交易日比对把关
        # （独审建议 2 针对的是「主源中段缺行的响应被全量覆盖发布」）。
        prev_rows=(prev_rows if args.source == "cnindex" else None))
    if problems:
        for p in problems:
            print("[fetch_sz_index] 校验未通过：%s" % p, file=sys.stderr)
        return 2

    first, last = rows[0], rows[-1]
    new_dates = [d for d, _c in rows if prev_last and d > prev_last]

    # —— 留档与写文件（--check 一律不写任何文件，含 --archive 留档也不写）——
    archive_path = None
    out_path = None
    wrote = False
    if not args.check:
        if args.archive:
            archive_path = archive_raw(args.source, raw, today)
        out_path = Path(args.out) if args.out else RAW_CSV
        out_path.parent.mkdir(parents=True, exist_ok=True)
        write_bytes_atomic(out_path, csv_bytes)
        wrote = True

    report = {
        "source": args.source,
        "mode": "check" if args.check else "fetch",
        "rows": len(rows),
        "first_date": first[0], "first_close": fmt_close4(first[1], first[0]),
        "last_date": last[0], "last_close": fmt_close4(last[1], last[0]),
        "sha256": sha256_of(csv_bytes),
        "fetch_seconds": round(fetch_seconds, 2),
        "out": str(out_path) if out_path else None,
        "wrote": wrote,
        "prev": ({"rows": prev_rows, "last_date": prev_last,
                  "sha256": sha256_of(prev_bytes)} if prev_bytes is not None else None),
        "new_dates": new_dates,
        "archive": archive_path,
        "problems": [],
        "PASS": True,
    }
    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
