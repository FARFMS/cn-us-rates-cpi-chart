#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
verify_workflow.py —— update-snapshot.yml 推送步骤 GitHub 主机公钥三行的防再犯测试。

背景（2026-12-07 独立审查 FAIL 阻塞项）：上一轮重写 workflow 时**手抄**长 base64 串
抄错，known_hosts 的三行 GitHub 主机公钥被改坏（ed25519 少 1 字符、ecdsa 换 2 字符、
rsa 长度不对），StrictHostKeyChecking=yes 下 git push 必失败、自动更新整体停摆。
本测试把三行锁定为基准文件 tests/github_host_keys.txt（由官方来源程序化生成：
ed25519/ecdsa 取基底 f2fe2cd 原行、rsa 取 api.github.com/meta，勿手改）。

检查项（任一不过 → stderr 打印中文原因、exit 1）：
  1) workflow 里能找到写 known_hosts 的 heredoc（cat > … <<'EOF' … EOF）；
  2) heredoc 内 github.com 开头的行（去缩进）恰好 3 行，类型依次为
     ssh-ed25519 / ecdsa-sha2-nistp256 / ssh-rsa；
  3) 每行 blob 为合法 base64，且解码出的内嵌算法名与行内声明一致
     （ssh wire 格式第一个字段）；
  4) 三行与 tests/github_host_keys.txt 逐字节相同（基准文件本身也做同样的
     结构自检，基准被改坏同样判失败）。

通过时输出一行含 "PASS": true 的 JSON，exit 0。纯标准库、不联网、只读不写。

用法：python tests/verify_workflow.py [工作簿路径]
（tests/run_all.py 会把工作簿路径作为参数传给每个阶段；本测试与工作簿无关，
该位置参数仅用于占位并被忽略。）
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
WF_PATH = os.path.join(PROJ, ".github", "workflows", "update-snapshot.yml")
BASELINE_PATH = os.path.join(HERE, "github_host_keys.txt")

EXPECTED_TYPES = ["ssh-ed25519", "ecdsa-sha2-nistp256", "ssh-rsa"]


def check_key_line(line: str, where: str) -> list:
    """单行「github.com <类型> <base64公钥>」的结构检查。返回中文问题清单。"""
    parts = line.split()
    if len(parts) != 3:
        return ["%s：应为「主机 类型 base64公钥」三段，实际 %d 段：%r"
                % (where, len(parts), line)]
    host, ktype, blob = parts
    problems = []
    if host != "github.com":
        problems.append("%s：主机应为 github.com，实际 %r" % (where, host))
    try:
        dec = base64.b64decode(blob, validate=True)
    except Exception:  # noqa: BLE001  base64.binascii 错误统一转问题清单
        return problems + ["%s：公钥 blob 不是合法 base64（前 24 字符 %r）"
                           % (where, blob[:24])]
    if len(dec) < 4:
        return problems + ["%s：解码后仅 %d 字节，不足 4，读不出算法名长度"
                           % (where, len(dec))]
    (n,) = struct.unpack(">I", dec[:4])
    if 4 + n > len(dec):
        return problems + ["%s：内嵌算法名长度 %d 越界（解码后共 %d 字节）"
                           % (where, n, len(dec))]
    algo = dec[4:4 + n].decode("utf-8", errors="replace")
    if algo != ktype:
        problems.append("%s：内嵌算法名 %r 与行内声明 %r 不一致（公钥材料被改坏）"
                        % (where, algo, ktype))
    return problems


def extract_heredoc_github_lines(text: str):
    """从 workflow 文本里找到写 known_hosts 的 heredoc，取 github.com 开头的行。

    返回 (行列表（去行首缩进）, 问题清单)；行列表为 None 表示 heredoc 未找到。
    """
    lines = text.split("\n")
    start = None
    for i, ln in enumerate(lines):
        if "known_hosts" in ln and "<<'EOF'" in ln:
            start = i + 1
            break
    if start is None:
        return None, ["workflow 中未找到写 known_hosts 的 heredoc（cat > … <<'EOF'）"]
    body = []
    closed = False
    for ln in lines[start:]:
        if ln.strip() == "EOF":
            closed = True
            break
        body.append(ln)
    if not closed:
        return None, ["known_hosts 的 heredoc 没有结束符 EOF"]
    got = [ln.lstrip() for ln in body if ln.lstrip().startswith("github.com")]
    return got, []


def check_three_lines(lines, where) -> list:
    """恰好三行 + 类型顺序 + 每行结构。返回问题清单。"""
    problems = []
    if len(lines) != 3:
        problems.append("%s：github.com 主机公钥行应恰好 3 行，实际 %d 行"
                        % (where, len(lines)))
    for ln in lines:
        problems += check_key_line(ln, where)
    types = [ln.split()[1] if len(ln.split()) == 3 else "<格式错误>" for ln in lines]
    if types[:3] != EXPECTED_TYPES:
        problems.append("%s：三行类型应依次为 %s，实际 %s" % (where, EXPECTED_TYPES, types))
    return problems


def main() -> int:
    ap = argparse.ArgumentParser(
        description="校验 update-snapshot.yml 的 GitHub 主机公钥三行"
                    "（防手抄改坏；与 tests/github_host_keys.txt 逐字节比对）")
    ap.add_argument("workbook", nargs="?",
                    help="（忽略）run_all.py 会把工作簿路径传给每个阶段，本测试用不到")
    ap.parse_args()   # args.workbook 故意不用

    problems = []
    info = {"workflow": os.path.relpath(WF_PATH, PROJ).replace("\\", "/"),
            "baseline": "tests/github_host_keys.txt"}

    # 1) 读 workflow 并提取 heredoc 内的 github.com 行
    try:
        with open(WF_PATH, "rb") as f:
            text = f.read().decode("utf-8")
    except Exception as e:  # noqa: BLE001
        text = None
        problems.append("无法读取 %s：%s" % (WF_PATH, e))
    heredoc_lines = None
    if text is not None:
        heredoc_lines, p = extract_heredoc_github_lines(text)
        problems += p
        info["heredoc_github_lines"] = len(heredoc_lines) if heredoc_lines is not None else None

    # 2) workflow 三行：行数、类型、结构
    if heredoc_lines is not None:
        problems += check_three_lines(heredoc_lines, "workflow known_hosts")

    # 3) 基准文件本身同样自检（基准被改坏也算失败）
    baseline_lines = None
    try:
        with open(BASELINE_PATH, "rb") as f:
            baseline_lines = f.read().decode("utf-8").split("\n")
        if baseline_lines and baseline_lines[-1] == "":
            baseline_lines = baseline_lines[:-1]
    except Exception as e:  # noqa: BLE001
        baseline_lines = None
        problems.append("无法读取基准文件 %s：%s" % (BASELINE_PATH, e))
    if baseline_lines is not None:
        problems += check_three_lines(baseline_lines, "基准文件")

    # 4) workflow 三行与基准逐字节相同
    if heredoc_lines is not None and baseline_lines is not None:
        if len(heredoc_lines) == 3 and len(baseline_lines) == 3:
            for i, (a, b) in enumerate(zip(heredoc_lines, baseline_lines)):
                if a != b:
                    problems.append("第 %d 行与基准文件不一致：workflow=%r，基准=%r"
                                    % (i + 1, a, b))

    report: dict = dict(info)
    report["PASS"] = not problems
    report["problems"] = problems
    print(json.dumps(report, ensure_ascii=False))
    if problems:
        for p in problems:
            print("[verify_workflow] 未通过：%s" % p, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
