#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CampusNotice 校园通知智能解读助手 —— 本地服务

零第三方依赖，仅使用 Python 3 标准库（3.9+）。
职责：
  1. 提供静态网页
  2. 代理调用 DeepSeek API（API Key 只在服务端，绝不进入浏览器）
  3. 解析 / 修复模型返回的 JSON，并向浏览器返回结构化结果

启动：  python3 server.py
自检：  python3 server.py --check
"""

import json
import os
import re
import sys
import time
import socket
import threading
import urllib.error
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote, urlparse

APP_DIR = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(APP_DIR, "web")

DEFAULT_BASE_URL = "https://api.deepseek.com"
DEFAULT_MODEL = "deepseek-chat"
DEFAULT_PORT = 8787
DEFAULT_HOST = "127.0.0.1"

MIN_INPUT_CHARS = 20
SOFT_LIMIT_CHARS = 12000
MAX_INPUT_CHARS = 20000
API_TIMEOUT = 120

SYSTEM_PROMPT = """你是一名专业的大学校园通知信息分析助手。

你的任务是分析用户提供的校园通知，准确提取信息，并将复杂通知转化为大学生容易理解和执行的行动计划。

请完成以下工作：
1. 提取通知标题。
2. 总结通知的核心内容。
3. 判断适用对象。
4. 提取报名条件和参与要求。
5. 提取所有重要时间节点。
6. 提取需要提交的材料。
7. 整理具体操作流程。
8. 生成待办事项清单。
9. 提醒容易遗漏的事项。

必须遵守：
- 只能依据用户提供的原文。
- 不得编造日期、条件、材料和规定。
- 原文没有明确的信息必须标记为"未明确"。
- 不确定的内容必须提醒用户核实。
- 不得擅自推测年份。
- 不得将建议描述为学校正式规定。
- 对通知中存在的矛盾或歧义进行提醒。
- 保留原文中的关键数字和时间。

输出要求：
- 只输出一个 JSON 对象，不要输出 Markdown 代码块、解释文字或前后缀。
- 所有字段必须存在；没有内容的数组返回 []，没有内容或原文未明确说明的文字字段返回 "未明确"。
- 不要省略字段，不要改字段名。

JSON 结构：
{
  "title": "通知标题",
  "summary": "通知摘要",
  "target": "适用对象",
  "requirements": ["要求1", "要求2"],
  "deadlines": [{"event": "报名截止", "date": "原文中的时间"}],
  "materials": ["材料1", "材料2"],
  "steps": ["步骤1", "步骤2"],
  "tasks": [{"content": "待办内容", "completed": false}],
  "warnings": ["注意事项"]
}"""

REPAIR_PROMPT = """你上一条回复不符合要求。请重新输出：只输出一个合法的 JSON 对象，
不要包含 Markdown 代码块标记、不要包含任何解释文字。字段必须与要求完全一致。"""


# --------------------------------------------------------------------------
# 配置
# --------------------------------------------------------------------------
def load_dotenv(path):
    """极简 .env 解析：KEY=VALUE，# 开头为注释，值两侧引号会被去掉。"""
    if not os.path.isfile(path):
        return
    try:
        with open(path, "r", encoding="utf-8") as fh:
            for raw in fh:
                line = raw.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, value = line.partition("=")
                key = key.strip()
                value = value.strip().strip('"').strip("'")
                if key and key not in os.environ:
                    os.environ[key] = value
    except OSError:
        pass


def load_config():
    load_dotenv(os.path.join(APP_DIR, ".env"))
    key = (os.environ.get("DEEPSEEK_API_KEY") or "").strip()
    base = (os.environ.get("DEEPSEEK_BASE_URL") or DEFAULT_BASE_URL).strip().rstrip("/")
    model = (os.environ.get("DEEPSEEK_MODEL") or DEFAULT_MODEL).strip()
    host = (os.environ.get("HOST") or DEFAULT_HOST).strip()
    try:
        port = int(os.environ.get("PORT") or DEFAULT_PORT)
    except ValueError:
        port = DEFAULT_PORT
    return {
        "api_key": key,
        "base_url": base,
        "model": model,
        "host": host,
        "port": port,
        "configured": bool(key),
    }


def mask_key(key):
    if not key:
        return "(未配置)"
    if len(key) <= 8:
        return key[:2] + "***"
    return key[:6] + "***" + key[-4:]


# --------------------------------------------------------------------------
# JSON 提取与修复
# --------------------------------------------------------------------------
FENCE_RE = re.compile(r"^\s*```(?:json)?\s*(.*?)\s*```\s*$", re.S)


def strip_fences(text):
    m = FENCE_RE.match(text or "")
    return m.group(1) if m else (text or "")


def slice_outer_object(text):
    """从可能含有前后缀的文本中截取最外层 {...}，正确处理字符串内的花括号。"""
    start = text.find("{")
    if start < 0:
        return None
    depth = 0
    in_str = False
    escape = False
    for i in range(start, len(text)):
        ch = text[i]
        if in_str:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_str = False
            continue
        if ch == '"':
            in_str = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return text[start:i + 1]
    return None


def parse_json_loose(raw):
    """尽最大努力把模型输出解析成 dict，失败返回 None。"""
    if not raw:
        return None
    candidates = [raw.strip(), strip_fences(raw).strip()]
    sliced = slice_outer_object(strip_fences(raw))
    if sliced:
        candidates.append(sliced)
    for cand in candidates:
        if not cand:
            continue
        try:
            obj = json.loads(cand)
            if isinstance(obj, dict):
                return obj
        except json.JSONDecodeError:
            continue
    return None


# --------------------------------------------------------------------------
# 结果规范化
# --------------------------------------------------------------------------
UNDEFINED = "未明确"
ALIASES = {
    "target": ("target", "audience", "applicable_to", "适用对象"),
    "summary": ("summary", "abstract", "overview", "摘要"),
    "requirements": ("requirements", "conditions", "qualifications", "报名条件"),
    "deadlines": ("deadlines", "timeline", "key_dates", "重要时间"),
    "materials": ("materials", "documents", "所需材料"),
    "steps": ("steps", "process", "workflow", "操作流程"),
    "tasks": ("tasks", "todos", "todo", "待办事项"),
    "warnings": ("warnings", "notes", "cautions", "注意事项"),
    "title": ("title", "name", "标题"),
}


def _pick(obj, field):
    for alias in ALIASES.get(field, (field,)):
        if alias in obj and obj[alias] not in (None, ""):
            return obj[alias]
    return None


def _as_text(value, fallback=UNDEFINED):
    if value is None:
        return fallback
    if isinstance(value, str):
        v = " ".join(value.split())
        return v or fallback
    if isinstance(value, (int, float)):
        return str(value)
    if isinstance(value, dict):
        parts = []
        for k, v in value.items():
            if isinstance(v, (dict, list)):
                continue
            parts.append("%s：%s" % (k, v))
        return "；".join(parts) or fallback
    if isinstance(value, list):
        parts = [_as_text(v, "") for v in value]
        parts = [p for p in parts if p and p != UNDEFINED]
        return "；".join(parts) or fallback
    return fallback


def _as_list(value, joiner="；"):
    if value is None:
        return []
    if isinstance(value, str):
        text = value.strip()
        if not text or text == UNDEFINED:
            return []
        parts = [p.strip() for p in re.split(r"[\n；;]+", text) if p.strip()]
        return parts or [text]
    if isinstance(value, (int, float)):
        return [str(value)]
    if isinstance(value, dict):
        text = _as_text(value, "")
        return [text] if text else []
    if isinstance(value, list):
        out = []
        for item in value:
            text = _as_text(item, "")
            if text:
                out.append(text)
        return out
    return []


def _as_deadlines(value):
    out = []
    if isinstance(value, dict):
        for k, v in value.items():
            out.append({"event": _as_text(k, "时间节点"), "date": _as_text(v)})
        return out
    if isinstance(value, str):
        text = value.strip()
        return [{"event": "时间节点", "date": text}] if text else []
    if isinstance(value, list):
        for item in value:
            if isinstance(item, dict):
                event = _as_text(item.get("event") or item.get("name") or item.get("事项"), "时间节点")
                date = _as_text(item.get("date") or item.get("time") or item.get("时间"), UNDEFINED)
                out.append({"event": event, "date": date})
            elif isinstance(item, str) and item.strip():
                out.append({"event": "时间节点", "date": item.strip()})
    return out


def _as_tasks(value):
    out = []
    if isinstance(value, str):
        value = _as_list(value)
    if isinstance(value, list):
        for item in value:
            if isinstance(item, dict):
                content = _as_text(item.get("content") or item.get("task") or item.get("text"), "")
                if content:
                    out.append({"content": content, "completed": bool(item.get("completed", False))})
            else:
                content = _as_text(item, "")
                if content:
                    out.append({"content": content, "completed": False})
    return out


def normalize_result(obj):
    """把模型输出规范成前端可直接渲染的结构，缺失字段补默认值。"""
    obj = obj if isinstance(obj, dict) else {}
    deadlines = _as_deadlines(_pick(obj, "deadlines"))
    tasks = _as_tasks(_pick(obj, "tasks"))
    steps = _as_list(_pick(obj, "steps"))
    if not tasks:
        # 模型偶尔漏掉 tasks，用流程/材料兜底，保证待办区不为空
        tasks = [{"content": s, "completed": False} for s in (steps or _as_list(_pick(obj, "materials")))]
    return {
        "title": _as_text(_pick(obj, "title"), "未命名通知"),
        "summary": _as_text(_pick(obj, "summary")),
        "target": _as_text(_pick(obj, "target")),
        "requirements": _as_list(_pick(obj, "requirements")),
        "deadlines": deadlines,
        "materials": _as_list(_pick(obj, "materials")),
        "steps": steps,
        "tasks": tasks,
        "warnings": _as_list(_pick(obj, "warnings")),
    }


# --------------------------------------------------------------------------
# DeepSeek 调用
# --------------------------------------------------------------------------
class UpstreamError(Exception):
    def __init__(self, code, message, detail=""):
        super().__init__(message)
        self.code = code
        self.message = message
        self.detail = detail


def post_chat(cfg, messages, timeout=API_TIMEOUT):
    payload = {
        "model": cfg["model"],
        "messages": messages,
        "temperature": 0.2,
        "max_tokens": 3000,
        "stream": False,
        "response_format": {"type": "json_object"},
    }
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        cfg["base_url"] + "/chat/completions",
        data=body,
        method="POST",
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json",
            "Authorization": "Bearer " + cfg["api_key"],
            "User-Agent": "CampusNotice/1.0 (+local prototype)",
        },
    )
    started = time.time()
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", "replace")
            status = resp.status
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:600]
        except Exception:
            pass
        if exc.code in (401, 403):
            raise UpstreamError("UPSTREAM_AUTH", "DeepSeek 拒绝了这次请求：API Key 无效或已失效。", detail)
        if exc.code == 402:
            raise UpstreamError("UPSTREAM_BALANCE", "DeepSeek 账户余额不足，无法完成本次分析。", detail)
        if exc.code == 429:
            raise UpstreamError("UPSTREAM_RATE_LIMIT", "请求过于频繁，已触发 DeepSeek 限流，请稍后重试。", detail)
        if exc.code == 400 and "response_format" in detail:
            raise UpstreamError("UPSTREAM_FORMAT", "模型不支持 JSON 输出模式，请检查模型名称。", detail)
        raise UpstreamError("UPSTREAM_ERROR", "DeepSeek 返回错误（HTTP %s）。" % exc.code, detail)
    except socket.timeout:
        raise UpstreamError("UPSTREAM_TIMEOUT", "请求 DeepSeek 超时（%d 秒），请检查网络后重试。" % timeout)
    except urllib.error.URLError as exc:
        raise UpstreamError("NETWORK", "无法连接 DeepSeek 服务，请检查本机网络或代理设置。", str(exc.reason))
    except Exception as exc:  # noqa: BLE001
        raise UpstreamError("NETWORK", "调用 DeepSeek 时发生未知错误。", str(exc))

    elapsed = int((time.time() - started) * 1000)
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        raise UpstreamError("UPSTREAM_ERROR", "DeepSeek 返回的内容不是合法 JSON。", raw[:300])

    if status != 200:
        raise UpstreamError("UPSTREAM_ERROR", "DeepSeek 返回异常状态码 %s。" % status, raw[:300])

    choices = data.get("choices") or []
    if not choices:
        raise UpstreamError("UPSTREAM_ERROR", "DeepSeek 未返回任何结果。", raw[:300])
    content = (choices[0].get("message") or {}).get("content") or ""
    usage = data.get("usage") or {}
    return content, usage, elapsed


def analyze_notice(cfg, text):
    if not cfg["configured"]:
        raise UpstreamError(
            "NO_KEY",
            "服务端没有读取到 DEEPSEEK_API_KEY，无法进行真实 AI 分析。",
            "请在项目目录下创建 .env 文件并写入 DEEPSEEK_API_KEY=你的密钥，然后重启服务。",
        )

    user_prompt = "以下是需要分析的通知原文，请按要求只输出 JSON：\n\n" + text
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": user_prompt},
    ]

    content, usage, elapsed = post_chat(cfg, messages)
    obj = parse_json_loose(content)
    attempts = 1
    discarded = None

    if obj is None:
        # 第一次没拿到 JSON：带着上一条回复要求模型自我修复，最多再试一次
        discarded = content[:400]
        messages_retry = messages + [
            {"role": "assistant", "content": content[:4000]},
            {"role": "user", "content": REPAIR_PROMPT},
        ]
        content2, usage2, elapsed2 = post_chat(cfg, messages_retry)
        attempts = 2
        elapsed += elapsed2
        for k, v in (usage2 or {}).items():
            if isinstance(v, int):
                usage[k] = usage.get(k, 0) + v
        obj = parse_json_loose(content2)
        if obj is None:
            raise UpstreamError(
                "BAD_JSON",
                "AI 返回的内容无法解析为结构化结果。",
                "模型原始输出片段：" + (content2[:300] if content2 else "(空)"),
            )

    data = normalize_result(obj)
    return data, {
        "model": cfg["model"],
        "elapsed_ms": elapsed,
        "usage": usage,
        "attempts": attempts,
        "discarded_model_output": discarded,
        "source": "deepseek",
    }


# --------------------------------------------------------------------------
# HTTP 服务
# --------------------------------------------------------------------------
MIME = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".ico": "image/x-icon",
    ".md": "text/markdown; charset=utf-8",
}


class Handler(BaseHTTPRequestHandler):
    server_version = "CampusNotice/1.0"
    protocol_version = "HTTP/1.1"
    config = None

    # ---------- 工具 ----------
    def log_message(self, fmt, *args):
        sys.stdout.write("[%s] %s\n" % (time.strftime("%H:%M:%S"), fmt % args))
        sys.stdout.flush()

    def _send(self, status, body, content_type="application/json; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _json(self, status, payload):
        self._send(status, json.dumps(payload, ensure_ascii=False), "application/json; charset=utf-8")

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0:
            return {}
        if length > 2_000_000:
            raise ValueError("请求体过大")
        raw = self.rfile.read(length)
        try:
            return json.loads(raw.decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            raise ValueError("请求体不是合法 JSON")

    # ---------- 路由 ----------
    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/api/health":
            cfg = self.config
            return self._json(200, {
                "ok": True,
                "configured": cfg["configured"],
                "model": cfg["model"],
                "base_url": cfg["base_url"],
                "key_preview": mask_key(cfg["api_key"]),
            })
        return self._serve_static(path)

    def do_POST(self):
        path = urlparse(self.path).path
        if path != "/api/analyze":
            return self._json(404, {"ok": False, "error": {"code": "NOT_FOUND", "message": "接口不存在"}})

        try:
            payload = self._read_json()
        except ValueError as exc:
            return self._json(400, {"ok": False, "error": {"code": "BAD_REQUEST", "message": str(exc)}})

        text = (payload.get("text") or "").strip()
        if not text:
            return self._json(400, {"ok": False, "error": {
                "code": "EMPTY_INPUT", "message": "请先粘贴一份校园通知，再点击开始分析。"}})
        if len(text) < MIN_INPUT_CHARS:
            return self._json(400, {"ok": False, "error": {
                "code": "TOO_SHORT",
                "message": "内容太短（%d 字），至少需要 %d 字才能分析。请粘贴完整的通知原文。" % (len(text), MIN_INPUT_CHARS)}})
        if len(text) > MAX_INPUT_CHARS:
            return self._json(400, {"ok": False, "error": {
                "code": "TOO_LONG",
                "message": "内容过长（%d 字），单次最多 %d 字。请分段粘贴。" % (len(text), MAX_INPUT_CHARS)}})

        try:
            data, meta = analyze_notice(self.config, text)
        except UpstreamError as exc:
            status = 503 if exc.code == "NO_KEY" else 502
            if exc.code in ("TOO_LONG", "TOO_SHORT"):
                status = 400
            self.log_message("analyze failed code=%s", exc.code)
            return self._json(status, {"ok": False, "error": {
                "code": exc.code, "message": exc.message, "detail": exc.detail}})

        self.log_message("analyze ok model=%s elapsed=%sms", meta["model"], meta["elapsed_ms"])
        return self._json(200, {"ok": True, "data": data, "meta": meta})

    def _serve_static(self, path):
        if path in ("/", ""):
            path = "/index.html"
        rel = unquote(path).lstrip("/")
        target = os.path.normpath(os.path.join(WEB_DIR, rel))
        if not target.startswith(WEB_DIR) or not os.path.isfile(target):
            target = os.path.join(WEB_DIR, "index.html")
            if not os.path.isfile(target):
                return self._send(404, "404 Not Found", "text/plain; charset=utf-8")
            rel = "index.html"
        ext = os.path.splitext(target)[1].lower()
        ctype = MIME.get(ext, "application/octet-stream")
        try:
            with open(target, "rb") as fh:
                body = fh.read()
        except OSError:
            return self._send(500, "500 Internal Server Error", "text/plain; charset=utf-8")
        self._send(200, body, ctype)


def run_check(cfg):
    print("=" * 56)
    print("CampusNotice 环境自检")
    print("=" * 56)
    print("Python      : %s" % sys.version.split()[0])
    print("模型        : %s" % cfg["model"])
    print("接口地址    : %s" % cfg["base_url"])
    print("API Key     : %s" % mask_key(cfg["api_key"]))
    if not cfg["configured"]:
        print("\n[×] 未读取到 DEEPSEEK_API_KEY")
        print("    请在本目录创建 .env，写入：DEEPSEEK_API_KEY=你的密钥")
        return 1
    print("\n[..] 正在向 DeepSeek 发送最小请求……")
    try:
        content, usage, elapsed = post_chat(cfg, [
            {"role": "system", "content": "你是一个测试助手，只输出 JSON。"},
            {"role": "user", "content": '请只输出 JSON：{"ok": true, "msg": "pong"}'},
        ], timeout=40)
        print("[√] 调用成功（%d ms），用量：%s" % (elapsed, usage or "未返回"))
        print("    模型回复片段：%s" % content.replace("\n", " ")[:120])
        return 0
    except UpstreamError as exc:
        print("[×] 调用失败：%s" % exc.message)
        if exc.detail:
            print("    详情：%s" % exc.detail[:300])
        return 2


def main():
    cfg = load_config()
    if "--check" in sys.argv:
        sys.exit(run_check(cfg))

    if not os.path.isdir(WEB_DIR):
        sys.exit("找不到 web 目录：%s" % WEB_DIR)

    Handler.config = cfg
    try:
        httpd = ThreadingHTTPServer((cfg["host"], cfg["port"]), Handler)
    except OSError as exc:
        sys.exit("端口 %s 无法监听（%s）。可以设置环境变量 PORT=其他端口 再试。" % (cfg["port"], exc))

    url = "http://%s:%d" % (cfg["host"], cfg["port"])
    print("=" * 56)
    print("CampusNotice 校园通知智能解读助手")
    print("=" * 56)
    print("访问地址 : %s" % url)
    print("模型     : %s" % cfg["model"])
    print("API Key  : %s" % mask_key(cfg["api_key"]))
    if not cfg["configured"]:
        print("\n[!] 尚未配置 API Key，网页可以打开，但无法进行真实 AI 分析。")
        print("    在 %s 写入一行：DEEPSEEK_API_KEY=你的密钥，然后重启。" % os.path.join(APP_DIR, ".env"))
    print("\n按 Ctrl+C 停止服务。")
    print("=" * 56)
    sys.stdout.flush()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
