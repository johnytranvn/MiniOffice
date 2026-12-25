"""Minimal OpenAI-compatible chat client (urllib only, no extra dependency).

Privacy rules enforced here:
  * nothing is sent unless AI is enabled in Settings;
  * callers send only text the user explicitly chose;
  * the API key is never logged (it is registered for log redaction).
"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request
from dataclasses import dataclass
from urllib.parse import urlparse

from minioffice.core.config import load_api_key, load_config
from minioffice.core.logger import get_logger, register_secret

from minioffice.i18n import tr

log = get_logger("ai.client")


class AIError(Exception):
    pass


@dataclass
class ChatMessage:
    role: str
    content: str


def validate_endpoint(url: str) -> str:
    u = urlparse(url.strip())
    if u.scheme not in ("https", "http") or not u.netloc:
        raise AIError(tr('Endpoint không hợp lệ (cần dạng https://host/v1)'))
    if u.scheme == "http" and u.hostname not in ("localhost", "127.0.0.1", "::1"):
        raise AIError(tr('Chỉ cho phép http:// với máy chủ cục bộ (localhost). Hãy dùng https://'))
    return url.strip().rstrip("/")


def chat(messages: list[ChatMessage], *, endpoint: str | None = None, model: str | None = None,
         api_key: str | None = None, timeout: int | None = None, max_tokens: int = 1500,
         require_enabled: bool = True) -> str:
    cfg = load_config().ai
    if require_enabled and not cfg.enabled:
        raise AIError(tr('Trợ lý AI đang tắt. Bật trong Cài đặt > AI.'))
    base = validate_endpoint(endpoint or cfg.endpoint)
    key = api_key if api_key is not None else load_api_key()
    register_secret(key)
    url = base + "/chat/completions"
    body = json.dumps({
        "model": model or cfg.model,
        "messages": [{"role": m.role, "content": m.content} for m in messages],
        "max_tokens": max_tokens,
        "temperature": 0.3,
    }).encode("utf-8")
    req = urllib.request.Request(url, data=body, method="POST")
    req.add_header("Content-Type", "application/json")
    req.add_header("User-Agent", "MiniOffice/1.0")
    if key:
        req.add_header("Authorization", f"Bearer {key}")
    log.info("AI request to %s (model=%s, %d chars)", urlparse(url).netloc, model or cfg.model,
             sum(len(m.content) for m in messages))
    try:
        with urllib.request.urlopen(req, timeout=timeout or cfg.timeout_s, context=ssl.create_default_context()) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            detail = json.loads(exc.read().decode("utf-8", "replace")).get("error", {}).get("message", "")
        except Exception:  # noqa: BLE001
            pass
        raise AIError(tr('Máy chủ AI trả lỗi {code}. {detail}', code=exc.code, detail=detail).strip()) from None
    except urllib.error.URLError as exc:
        raise AIError(tr('Không kết nối được máy chủ AI: {reason}', reason=exc.reason)) from None
    except (TimeoutError, ValueError) as exc:
        raise AIError(tr('Lỗi khi gọi AI: {exc}', exc=exc)) from None
    try:
        return data["choices"][0]["message"]["content"].strip()
    except (KeyError, IndexError, TypeError, AttributeError):
        raise AIError(tr('Phản hồi AI không đúng định dạng OpenAI')) from None
