#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CampusNotice 测试套件（零依赖，直接 python3 tests/test_pipeline.py 运行）

覆盖：
  A. JSON 提取与修复
  B. 字段规范化
  C. DeepSeek 调用链路（用本地桩服务模拟，不消耗真实额度）
  D. 真实 HTTP 接口（启动真实 server.py 子进程 + 桩模型）

说明：桩服务仅用于自动化测试，验证“请求-解析-出错-重试”逻辑；
      产品本身不含任何模拟 AI 结果的代码路径。
"""

import json
import os
import sys
import threading
import time
import urllib.error
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import server as app  # noqa: E402

PASS, FAIL = [], []
STUB_PORT = 9911


def check(name, cond, info=""):
    if cond:
        PASS.append(name)
        print("  [PASS] %s" % name)
    else:
        FAIL.append((name, info))
        print("  [FAIL] %s  %s" % (name, info))


# --------------------------------------------------------------------------
# 桩模型服务
# --------------------------------------------------------------------------
VALID_JSON = {
    "title": "关于开展 2026 年“星火计划”项目申报的通知",
    "summary": "学校开展星火计划创新实践项目申报，团队 3—5 人，需指导教师。",
    "target": "全日制在校本科生（含专升本）",
    "requirements": ["团队 3—5 人", "须有 1 名指导教师", "负责人综测排名专业前 50%"],
    "deadlines": [
        {"event": "申报材料提交截止", "date": "11 月 24 日 17:00"},
        {"event": "学院初审", "date": "11 月 25 日—11 月 28 日"},
        {"event": "校级答辩", "date": "12 月 5 日"},
    ],
    "materials": ["项目申报书一式两份", "学生证复印件", "指导承诺书", "项目预算表"],
    "steps": ["登录学生事务大厅在线填报", "导出申报书并请指导教师签字", "交至学院教科办"],
    "tasks": [
        {"content": "确认团队人数与指导教师", "completed": False},
        {"content": "11 月 24 日 17:00 前提交申报材料", "completed": False},
    ],
    "warnings": ["原文未明确校级答辩地点，需关注后续通知"],
}


class StubHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def do_POST(self):
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b"{}"
        try:
            body = json.loads(raw)
        except ValueError:
            body = {}
        StubHandler.calls.append(body)
        mode = StubHandler.mode

        if mode == "http401":
            return self._reply(401, {"error": {"message": "Authentication Fails"}})
        if mode == "http402":
            return self._reply(402, {"error": {"message": "Insufficient Balance"}})
        if mode == "http429":
            return self._reply(429, {"error": {"message": "Rate limit"}})
        if mode == "http500":
            return self._reply(500, {"error": {"message": "server error"}})
        if mode == "slow":
            time.sleep(3)

        messages = body.get("messages") or []
        is_repair_call = any(
            "不符合要求" in (m.get("content") or "") for m in messages if m.get("role") == "user"
        )

        if mode == "plain":
            content = json.dumps(VALID_JSON, ensure_ascii=False)
        elif mode == "fenced":
            content = "```json\n" + json.dumps(VALID_JSON, ensure_ascii=False) + "\n```"
        elif mode == "preamble":
            content = "好的，以下是分析结果：\n" + json.dumps(VALID_JSON, ensure_ascii=False) + "\n希望对你有帮助。"
        elif mode == "repair":
            content = ("抱歉，我无法按要求输出。" if not is_repair_call
                       else json.dumps(VALID_JSON, ensure_ascii=False))
        elif mode == "garbage":
            content = "我是一个语言模型，无法完成这个任务。"
        elif mode == "badshape":
            content = json.dumps({
                "title": "只有标题的通知",
                "summary": "摘要",
                "target": None,
                "requirements": "团队 3 人；需要指导教师",
                "deadlines": {"报名截止": "11 月 24 日"},
                "materials": [],
                "steps": "第一步：报名；第二步：提交材料",
                "warnings": "只有一个注意事项",
            }, ensure_ascii=False)
        else:
            content = json.dumps(VALID_JSON, ensure_ascii=False)

        return self._reply(200, {
            "id": "stub-1",
            "object": "chat.completion",
            "choices": [{"index": 0, "message": {"role": "assistant", "content": content},
                         "finish_reason": "stop"}],
            "usage": {"prompt_tokens": 120, "completion_tokens": 260, "total_tokens": 380},
        })

    def _reply(self, status, payload):
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def start_stub():
    StubHandler.calls = []
    StubHandler.mode = "plain"
    httpd = ThreadingHTTPServer(("127.0.0.1", STUB_PORT), StubHandler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def cfg(**kw):
    base = {
        "api_key": "sk-test-1234567890",
        "base_url": "http://127.0.0.1:%d" % STUB_PORT,
        "model": "deepseek-chat",
        "host": "127.0.0.1",
        "port": 8788,
        "configured": True,
    }
    base.update(kw)
    return base


# --------------------------------------------------------------------------
# A. JSON 提取
# --------------------------------------------------------------------------
def test_json_parsing():
    print("\nA. JSON 提取与修复")
    check("直接 JSON", app.parse_json_loose('{"a":1}') == {"a": 1})
    check("代码块包裹", app.parse_json_loose('```json\n{"a":1}\n```') == {"a": 1})
    check("前后有解释文字", app.parse_json_loose('这是结果：{"a":1} 完毕') == {"a": 1})
    check("字符串内含大括号", app.parse_json_loose('{"a":"{x}"}') == {"a": "{x}"})
    check("非法输入返回 None", app.parse_json_loose("完全不是 JSON") is None)
    check("空输入返回 None", app.parse_json_loose("") is None)
    check("数组输入不做处理", app.parse_json_loose("[1,2]") is None)


# --------------------------------------------------------------------------
# B. 规范化
# --------------------------------------------------------------------------
def test_normalize():
    print("\nB. 字段规范化")
    full = app.normalize_result(VALID_JSON)
    check("标题保留", full["title"].startswith("关于开展"))
    check("条件为列表", isinstance(full["requirements"], list) and len(full["requirements"]) == 3)
    check("时间节点为对象列表",
          isinstance(full["deadlines"], list) and full["deadlines"][0]["event"] == "申报材料提交截止")
    check("待办为对象列表", full["tasks"][0]["content"] and full["tasks"][0]["completed"] is False)

    empty = app.normalize_result({})
    check("空对象标题兜底", empty["title"] == "未命名通知")
    check("空对象文本兜底为未明确", empty["summary"] == "未明确" and empty["target"] == "未明确")
    check("空对象列表为空数组", empty["requirements"] == [] and empty["warnings"] == [])

    messy = app.normalize_result({
        "title": "只有标题的通知", "summary": "摘要", "target": None,
        "requirements": "团队 3 人；需要指导教师",
        "deadlines": {"报名截止": "11 月 24 日"},
        "materials": [], "steps": "第一步：报名；第二步：提交材料",
        "warnings": "只有一个注意事项",
    })
    check("字符串条件被切成列表", messy["requirements"] == ["团队 3 人", "需要指导教师"], messy["requirements"])
    check("字典时间被转成对象列表", messy["deadlines"] == [{"event": "报名截止", "date": "11 月 24 日"}])
    check("字符串流程被切分", len(messy["steps"]) == 2, messy["steps"])
    check("缺 tasks 时用流程兜底", len(messy["tasks"]) == 2, messy["tasks"])
    check("None 目标标记未明确", messy["target"] == "未明确")

    extra = app.normalize_result({**VALID_JSON, "todos": VALID_JSON["tasks"]})
    check("别名 todos 可用", len(extra["tasks"]) == 2)


# --------------------------------------------------------------------------
# C. 调用链路
# --------------------------------------------------------------------------
def test_pipeline():
    print("\nC. DeepSeek 调用链路（桩服务）")

    StubHandler.mode = "plain"
    data, meta = app.analyze_notice(cfg(), "一份足够长的模拟通知正文……" * 3)
    check("正常返回解析成功", data["title"].startswith("关于开展"))
    check("meta 记录模型与耗时", meta["model"] == "deepseek-chat" and meta["elapsed_ms"] >= 0)
    check("meta 记录用量", meta["usage"].get("total_tokens") == 380)
    check("首次即成功 attempts=1", meta["attempts"] == 1)

    req = StubHandler.calls[-1]
    check("请求携带 response_format", req.get("response_format") == {"type": "json_object"})
    check("system 提示词已发送", req["messages"][0]["role"] == "system"
          and "不得编造" in req["messages"][0]["content"])

    StubHandler.mode = "fenced"
    data2, _ = app.analyze_notice(cfg(), "通知正文" * 10)
    check("代码块包裹也能解析", data2["title"].startswith("关于开展"))

    StubHandler.mode = "preamble"
    data3, _ = app.analyze_notice(cfg(), "通知正文" * 10)
    check("前后有解释文字也能解析", data3["title"].startswith("关于开展"))

    StubHandler.mode = "repair"
    data4, meta4 = app.analyze_notice(cfg(), "通知正文" * 10)
    check("非法输出触发自我修复", meta4["attempts"] == 2 and data4["title"].startswith("关于开展"))
    check("保留了被丢弃的模型输出片段", bool(meta4["discarded_model_output"]))

    StubHandler.mode = "garbage"
    try:
        app.analyze_notice(cfg(), "通知正文" * 10)
        check("两次都非法时抛出 BAD_JSON", False)
    except app.UpstreamError as exc:
        check("两次都非法时抛出 BAD_JSON", exc.code == "BAD_JSON")

    StubHandler.mode = "http401"
    try:
        app.analyze_notice(cfg(), "通知正文" * 10)
        check("401 映射为 UPSTREAM_AUTH", False)
    except app.UpstreamError as exc:
        check("401 映射为 UPSTREAM_AUTH", exc.code == "UPSTREAM_AUTH")

    StubHandler.mode = "http402"
    try:
        app.analyze_notice(cfg(), "通知正文" * 10)
        check("402 映射为 UPSTREAM_BALANCE", False)
    except app.UpstreamError as exc:
        check("402 映射为 UPSTREAM_BALANCE", exc.code == "UPSTREAM_BALANCE")

    StubHandler.mode = "http429"
    try:
        app.analyze_notice(cfg(), "通知正文" * 10)
        check("429 映射为 UPSTREAM_RATE_LIMIT", False)
    except app.UpstreamError as exc:
        check("429 映射为 UPSTREAM_RATE_LIMIT", exc.code == "UPSTREAM_RATE_LIMIT")

    StubHandler.mode = "http500"
    try:
        app.analyze_notice(cfg(), "通知正文" * 10)
        check("500 映射为 UPSTREAM_ERROR", False)
    except app.UpstreamError as exc:
        check("500 映射为 UPSTREAM_ERROR", exc.code == "UPSTREAM_ERROR")

    try:
        app.analyze_notice(cfg(base_url="http://127.0.0.1:9"), "通知正文" * 10)
        check("连接失败映射为 NETWORK", False)
    except app.UpstreamError as exc:
        check("连接失败映射为 NETWORK", exc.code == "NETWORK")

    # 超时（桩服务 sleep 3 秒，客户端 1 秒超时）
    StubHandler.mode = "slow"
    try:
        app.post_chat(cfg(), [{"role": "user", "content": "hi"}], timeout=1)
        check("超时映射为 UPSTREAM_TIMEOUT", False)
    except app.UpstreamError as exc:
        check("超时映射为 UPSTREAM_TIMEOUT", exc.code == "UPSTREAM_TIMEOUT")

    # 无 Key
    try:
        app.analyze_notice(cfg(api_key="", configured=False), "通知正文" * 10)
        check("无 Key 时抛 NO_KEY", False)
    except app.UpstreamError as exc:
        check("无 Key 时抛 NO_KEY", exc.code == "NO_KEY")


# --------------------------------------------------------------------------
# D. 真实 HTTP 接口
# --------------------------------------------------------------------------
def http(method, path, payload=None, timeout=20):
    url = "http://127.0.0.1:8788" + path
    data = None
    headers = {}
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, method=method, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        return exc.code, json.loads(exc.read().decode("utf-8"))


def test_http_api():
    print("\nD. 真实 HTTP 接口（子进程 + 桩模型）")
    env = dict(os.environ)
    env.update({
        "DEEPSEEK_API_KEY": "sk-test-1234567890",
        "DEEPSEEK_BASE_URL": "http://127.0.0.1:%d" % STUB_PORT,
        "PORT": "8788",
    })
    import subprocess
    proc = subprocess.Popen([sys.executable, os.path.join(ROOT, "server.py")],
                            cwd=ROOT, env=env,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    try:
        for _ in range(60):
            try:
                status, health = http("GET", "/api/health")
                if status == 200:
                    break
            except Exception:
                pass
            time.sleep(0.15)
        check("健康检查可用", status == 200 and health["configured"] is True, str(health))

        StubHandler.mode = "plain"
        status, body = http("POST", "/api/analyze", {"text": "一份足够长的校园通知正文。" * 5})
        check("分析接口返回 200", status == 200, body)
        check("返回结构含 data/tasks", body["ok"] and body["data"]["tasks"], "")
        check("返回 meta 标识来源", body["meta"]["source"] == "deepseek")

        status, body = http("POST", "/api/analyze", {"text": ""})
        check("空输入 400 EMPTY_INPUT", status == 400 and body["error"]["code"] == "EMPTY_INPUT")

        status, body = http("POST", "/api/analyze", {"text": "太短"})
        check("过短 400 TOO_SHORT", status == 400 and body["error"]["code"] == "TOO_SHORT")

        status, body = http("POST", "/api/analyze", {"text": "字" * 20001})
        check("过长 400 TOO_LONG", status == 400 and body["error"]["code"] == "TOO_LONG")

        StubHandler.mode = "garbage"
        status, body = http("POST", "/api/analyze", {"text": "一份足够长的校园通知正文。" * 5})
        check("模型乱输出时 502 BAD_JSON", status == 502 and body["error"]["code"] == "BAD_JSON", body)

        req = urllib.request.Request("http://127.0.0.1:8788/")
        with urllib.request.urlopen(req, timeout=10) as resp:
            html = resp.read().decode("utf-8")
        check("首页可访问且含标题", "CampusNotice" in html)
        check("前端代码不含 API Key", "sk-test" not in html)
        with urllib.request.urlopen("http://127.0.0.1:8788/app.js", timeout=10) as resp:
            js = resp.read().decode("utf-8")
        check("前端 JS 不含密钥", "sk-test" not in js and "Bearer" not in js)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()


def main():
    print("=" * 60)
    print("CampusNotice 测试套件")
    print("=" * 60)
    stub = start_stub()
    try:
        test_json_parsing()
        test_normalize()
        test_pipeline()
        test_http_api()
    finally:
        stub.shutdown()

    total = len(PASS) + len(FAIL)
    print("\n" + "=" * 60)
    print("结果：%d / %d 通过" % (len(PASS), total))
    if FAIL:
        print("失败项：")
        for name, info in FAIL:
            print("  - %s  %s" % (name, info))
        sys.exit(1)
    print("全部通过。")
    sys.exit(0)


if __name__ == "__main__":
    main()
