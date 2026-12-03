# -*- coding: utf-8 -*-
# 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
"""trigger_snapshot.py 的离线自测：不联网，网络调用全部换成脚本化的假实现。

运行：python ops/test_trigger_snapshot.py      （纯标准库）
临时文件只写系统临时目录，不写工作树；结束时删除。
"""
import datetime
import importlib.util
import io
import pathlib
import shutil
import sys
import tempfile

sys.stdin = io.StringIO("")  # 保护：任何意外的标准输入读取都立即得到空串

HERE = pathlib.Path(__file__).resolve().parent
WORK = pathlib.Path(tempfile.mkdtemp(prefix="cnus-trigger-test-"))  # 结束时删除

spec = importlib.util.spec_from_file_location("trigger_snapshot", HERE / "trigger_snapshot.py")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

m.time.sleep = lambda s: None  # 重试等待不真睡
m.TOKEN_FILE = WORK / "dummy_tok_for_test"
m.LOG_FILE = WORK / "dummy_log_for_test"

NOW = datetime.datetime(2026, 12, 3, 1, 20, 0, tzinfo=datetime.timezone.utc)
OK = (200, {"workflow_runs": []}, NOW)  # 查询成功且没有任何运行 → 会走到触发


def run(id_, hours_ago, status="completed", conclusion="failure", updated_hours_ago=None):
    """构造一条运行记录：hours_ago 小时前创建；updated_hours_ago 给出时附
    updated_at（N 小时前刷新——GitHub 在运行结束/状态变化时刷新该字段）。"""
    created = NOW - datetime.timedelta(hours=hours_ago)
    rec = {
        "id": id_,
        "created_at": created.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "status": status,
        "conclusion": conclusion,
    }
    if updated_hours_ago is not None:
        rec["updated_at"] = (NOW - datetime.timedelta(hours=updated_hours_ago)) \
            .strftime("%Y-%m-%dT%H:%M:%SZ")
    return rec


def test_decide():
    cases = [
        ("成功 1 小时前", [run(1, 1, "completed", "success")], "SKIP", "recent_success"),
        ("成功 3.5 小时前（边界）", [run(1, 3.5, "completed", "success")], "SKIP", "recent_success"),
        ("成功 10 小时前", [run(1, 10, "completed", "success")], "TRIGGER", None),
        ("成功 3.6 小时前创建、5 分钟前完成（updated_at 判龄）",
         [run(1, 3.6, "completed", "success", updated_hours_ago=5 / 60)], "SKIP", "recent_success"),
        ("成功 10 小时前创建、3.5 小时前完成（updated_at 边界）",
         [run(1, 10, "completed", "success", updated_hours_ago=3.5)], "SKIP", "recent_success"),
        ("成功 4 小时前创建并完成", [run(1, 4, "completed", "success", updated_hours_ago=4)],
         "TRIGGER", None),
        ("成功 3.6 小时前创建、无 updated_at → 回退 created 判龄",
         [run(1, 3.6, "completed", "success")], "TRIGGER", None),
        ("updated_at 损坏 → 回退 created_at（2 小时前成功）",
         [{"id": 1,
           "created_at": (NOW - datetime.timedelta(hours=2)).strftime("%Y-%m-%dT%H:%M:%SZ"),
           "updated_at": "garbage", "status": "completed", "conclusion": "success"}],
         "SKIP", "recent_success"),
        ("updated_at 早于 created_at → 取较新者（created）",
         [run(1, 1, "completed", "success", updated_hours_ago=10)], "SKIP", "recent_success"),
        ("失败 3.6 小时前创建、5 分钟前完成：规则 3 只看新建 → 仍触发",
         [run(1, 3.6, "completed", "failure", updated_hours_ago=5 / 60)], "TRIGGER", None),
        ("最新一条进行中", [run(2, 0.1, "in_progress", None), run(1, 10, "completed", "success")], "SKIP", "in_flight"),
        ("最新一条排队中", [run(2, 0.2, "queued", None), run(1, 10, "completed", "success")], "SKIP", "in_flight"),
        ("5 分钟前失败", [run(2, 5 / 60, "completed", "failure"), run(1, 10, "completed", "success")], "SKIP", "recent_run"),
        ("2 小时前失败", [run(3, 2, "completed", "failure"), run(2, 6, "completed", "failure"), run(1, 10, "completed", "success")], "TRIGGER", None),
        ("没有任何运行", [], "TRIGGER", None),
        ("skipped 算正常完成", [run(1, 2, "completed", "skipped")], "SKIP", "recent_success"),
        ("neutral 算正常完成", [run(1, 2, "completed", "neutral")], "SKIP", "recent_success"),
        ("timed_out 不算完成", [run(1, 2, "completed", "timed_out")], "TRIGGER", None),
        ("stale 2 小时前不算完成", [run(1, 2, "completed", "stale")], "TRIGGER", None),
        ("stale 5 分钟前不重复触发", [run(1, 5 / 60, "completed", "stale")], "SKIP", "recent_run"),
        ("全是失败", [run(2, 2, "completed", "failure"), run(1, 9, "completed", "failure")], "TRIGGER", None),
        ("5 分钟前取消", [run(1, 5 / 60, "completed", "cancelled")], "SKIP", "recent_run"),
        ("成功记录时间字段损坏", [{"id": 1, "created_at": "garbage", "status": "completed", "conclusion": "success"}, run(2, 10, "completed", "failure")], "TRIGGER", None),
    ]
    failures = 0
    for name, runs, expected_action, expected_key in cases:
        action, detail = m.decide(runs, NOW)
        ok = action == expected_action and (expected_key is None or expected_key in detail)
        failures += not ok
        print(("PASS" if ok else "FAIL"), name, "->", action, "|", detail)
    return len(cases), failures


def test_time_parsing():
    checks = [
        ("HTTP Date 头", m.parse_http_date("Thu, 03 Dec 2026 01:09:54 GMT") == datetime.datetime(2026, 12, 3, 1, 9, 54, tzinfo=datetime.timezone.utc)),
        ("API 时间 None", m.parse_time(None) is None),
        ("API 时间 损坏", m.parse_time("bad") is None),
        ("API 时间 正常", m.parse_time("2026-12-02T03:05:57Z") == datetime.datetime(2026, 12, 2, 3, 5, 57, tzinfo=datetime.timezone.utc)),
    ]
    failures = 0
    for name, ok in checks:
        failures += not ok
        print(("PASS" if ok else "FAIL"), name)
    return len(checks), failures


def scripted(sequence):
    """返回假的网络调用（按 sequence 依次返回或抛出）和调用记录。"""
    calls = []

    def fake(token, suffix, method="GET", body=None):
        calls.append(method)
        item = sequence.pop(0)
        if isinstance(item, Exception):
            raise item
        return item

    return fake, calls


def run_main(sequence, argv, token="dummy-token"):
    m.call_api, calls = scripted(sequence)
    if "--token-stdin" in argv:
        m.TOKEN_FILE.unlink(missing_ok=True)
        sys.stdin = io.StringIO(token + "\n")
    else:
        m.TOKEN_FILE.write_text(token + "\n", encoding="utf-8")  # 正常模式：令牌读自文件
        sys.stdin = io.StringIO("")
    captured = io.StringIO()
    real_stdout = sys.stdout
    sys.stdout = captured  # 只判断模式的结果打印到标准输出；正常模式写日志。两者都收。
    try:
        rc = m.main(argv)
    finally:
        sys.stdout = real_stdout
    sys.stdin = io.StringIO("")
    log = m.LOG_FILE.read_text(encoding="utf-8").strip() if m.LOG_FILE.exists() else ""
    return rc, calls, (captured.getvalue() + "\n" + log).strip()


def test_main():
    cases = [
        ("查询一次成功（只判断）", [OK], ["--check", "--token-stdin"], 0, ["GET"], "WOULD_TRIGGER", ""),
        ("查询失败两次后成功", [OSError("a"), OSError("b"), OK], ["--check", "--token-stdin"], 0, ["GET", "GET", "GET"], "WOULD_TRIGGER", ""),
        ("查询失败三次", [OSError("a"), OSError("b"), OSError("c")], ["--check", "--token-stdin"], 1, ["GET", "GET", "GET"], "ERROR step=runs attempts=3", ""),
        ("令牌无效 401", [(401, {"message": "Bad credentials"}, None)], ["--check", "--token-stdin"], 1, ["GET"], "ERROR step=runs http=401", "令牌无效"),
        ("权限不足 403", [(403, {"message": "Resource not accessible by integration"}, None)], ["--check", "--token-stdin"], 1, ["GET"], "ERROR step=runs http=403", "权限不足"),
        ("404", [(404, {"message": "Not Found"}, None)], ["--check", "--token-stdin"], 1, ["GET"], "ERROR step=runs http=404", "未授权访问该仓库"),
        ("触发成功 204", [OK, (204, None, None)], [], 0, ["GET", "POST"], "TRIGGER", ""),
        ("触发返回 422", [OK, (422, {"message": "Workflow does not have 'workflow_dispatch' trigger"}, None)], [], 1, ["GET", "POST"], "ERROR step=dispatch http=422", ""),
        ("触发时网络断开：不重试", [OK, OSError("connection reset")], [], 1, ["GET", "POST"], "ERROR step=dispatch", ""),
        ("只判断模式不发触发", [OK], ["--check", "--token-stdin"], 0, ["GET"], "WOULD_TRIGGER", ""),
        ("已有成功运行：不发触发", [(200, {"workflow_runs": [run(1, 1, "completed", "success")]}, NOW)], [], 0, ["GET"], "SKIP reason=recent_success", ""),
        ("空令牌文件", [OK], [], 1, [], "ERROR step=token", ""),
    ]
    failures = 0
    for name, sequence, argv, expected_rc, expected_calls, expected_text, expected_hint in cases:
        m.LOG_FILE.unlink(missing_ok=True)
        token = "" if name == "空令牌文件" else "dummy-token"
        rc, calls, log = run_main(list(sequence), argv, token)
        ok = rc == expected_rc and calls == expected_calls and expected_text in log and expected_hint in log
        failures += not ok
        print(("PASS" if ok else "FAIL"), name, "| rc", rc, "| calls", calls, "|", log)
    m.call_api, calls = scripted([])
    m.TOKEN_FILE.unlink(missing_ok=True)  # 缺令牌文件
    rc = m.main(["--check"])
    ok = rc == 1 and not calls
    failures += not ok
    print(("PASS" if ok else "FAIL"), "缺令牌文件", "| rc", rc)
    return len(cases) + 1, failures


def main():
    total = failed = 0
    for test in (test_decide, test_time_parsing, test_main):
        n, f = test()
        total += n
        failed += f
        print("%s：%d 例，失败 %d" % (test.__name__, n, f))
    shutil.rmtree(WORK, ignore_errors=True)
    print("TOTAL_FAILURES", failed, "/", total, "| 临时目录已删除:", not WORK.exists())
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
