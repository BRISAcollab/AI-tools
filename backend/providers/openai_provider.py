"""
openai_provider.py — OpenAI (ChatGPT / GPT) provider.

Supports:
  - Responses API      (gpt-5* / gpt-6* families):   POST /v1/responses
  - Chat Completions   (all other GPT):   POST /v1/chat/completions
  - Inline PDF input on both endpoints when `pdf_bytes` is supplied
"""
import base64
import random
import time
from collections import deque
from typing import Any, Dict, Optional

import requests

from .base import RateLimitError, SYSTEM_INSTRUCTION, LLMResponseError, FatalAPIError, make_usage, parse_with_usage

# Reasoning families served by the Responses API (reasoning.effort / text.verbosity)
_REASONING_PREFIXES = ("gpt-5", "gpt-6")


def _openai_usage(data: Dict[str, Any]) -> Dict[str, Any]:
    """Token usage from a Responses (input_/output_tokens) or Chat Completions
    (prompt_/completion_tokens) payload. Reasoning tokens are part of output."""
    u = (data.get("response") or data).get("usage") or data.get("usage") or {}
    in_det = u.get("input_tokens_details") or u.get("prompt_tokens_details") or {}
    out_det = u.get("output_tokens_details") or u.get("completion_tokens_details") or {}
    return make_usage(
        input_tokens=u.get("input_tokens", u.get("prompt_tokens")),
        cached_input_tokens=in_det.get("cached_tokens"),
        output_tokens=u.get("output_tokens", u.get("completion_tokens")),
        reasoning_tokens=out_det.get("reasoning_tokens"),
        model_version=(data.get("response") or data).get("model") or "",
    )


def _error_code(r) -> str:
    try:
        err = (r.json() or {}).get("error") or {}
        return str(err.get("code") or err.get("type") or "")
    except Exception:
        return ""


def call_openai(
    model: str,
    prompt: str,
    api_key: str,
    params: Optional[Dict[str, Any]] = None,
    max_retries: int = 5,
    base_backoff: float = 1.0,
    pdf_bytes: Optional[bytes] = None,
) -> Dict[str, Any]:
    """Call the OpenAI API and return a normalised screening result.

    When `pdf_bytes` is provided, the PDF is attached inline as a base64
    `input_file` (Responses API) or `file` content (Chat Completions).
    """
    is_reasoning = model.startswith(_REASONING_PREFIXES)
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}

    pdf_b64 = None
    if pdf_bytes:
        pdf_b64 = base64.standard_b64encode(pdf_bytes).decode("ascii")

    if is_reasoning:
        url = "https://api.openai.com/v1/responses"
        if pdf_b64:
            body: Dict[str, Any] = {
                "model": model,
                "input": [{
                    "role": "user",
                    "content": [
                        {"type": "input_file",
                          "filename": "document.pdf",
                          "file_data": f"data:application/pdf;base64,{pdf_b64}"},
                        {"type": "input_text", "text": prompt},
                    ],
                }],
            }
        else:
            body = {"model": model, "input": prompt}
        if params:
            if params.get("reasoning_effort"):
                body["reasoning"] = {"effort": params["reasoning_effort"]}
            if params.get("verbosity"):
                body["text"] = {"verbosity": params["verbosity"]}
    else:
        url = "https://api.openai.com/v1/chat/completions"
        if pdf_b64:
            user_content: Any = [
                {"type": "file",
                  "file": {"filename": "document.pdf",
                           "file_data": f"data:application/pdf;base64,{pdf_b64}"}},
                {"type": "text", "text": prompt},
            ]
        else:
            user_content = prompt
        body = {
            "model": model,
            "messages": [
                {"role": "system", "content": SYSTEM_INSTRUCTION},
                {"role": "user", "content": user_content},
            ],
        }
        if params and "temperature" in params:
            body["temperature"] = float(params["temperature"])

    r = None
    request_timeout = 300 if pdf_bytes else 60
    for attempt in range(1, max_retries + 1):
        r = requests.post(url, headers=headers, json=body, timeout=request_timeout)
        if r.status_code == 200:
            break
        # Errors that would hit every record: stop the run instead of retrying each one.
        if r.status_code == 429 and _error_code(r) == "insufficient_quota":
            raise FatalAPIError(f"OpenAI quota exhausted (insufficient_quota): {r.text[:200]}")
        if r.status_code in (401, 403, 404):
            raise FatalAPIError(f"OpenAI HTTP {r.status_code}: {r.text[:200]}")
        if r.status_code == 429:
            ra = r.headers.get("Retry-After", "")
            try:
                retry_after = float(ra)
            except (TypeError, ValueError):
                retry_after = 0.0
            raise RateLimitError(
                f"OpenAI HTTP 429 (Retry-After={retry_after:.1f}s)",
                retry_after=retry_after,
            )
        # 503 server_is_overloaded may carry Retry-After: treat it like a rate
        # limit so the AIMD controller backs off and the hint is honoured.
        if r.status_code == 503 and r.headers.get("Retry-After"):
            try:
                retry_after = float(r.headers.get("Retry-After", ""))
            except (TypeError, ValueError):
                retry_after = 0.0
            raise RateLimitError(
                f"OpenAI HTTP 503 overloaded (Retry-After={retry_after:.1f}s)",
                retry_after=retry_after,
            )
        if r.status_code in (500, 502, 503, 504):
            jitter = random.uniform(0, 0.25)
            time.sleep(min(base_backoff * (2 ** (attempt - 1)) + jitter, 20.0))
            continue
        break

    if r is None or r.status_code != 200:
        raise RuntimeError(
            f"OpenAI error {r.status_code if r else 'no_response'}: "
            f"{r.text[:200] if r else ''}"
        )

    data = r.json()
    usage = _openai_usage(data)
    content: Optional[str] = None

    if is_reasoning:
        resp_obj = data.get("response") or data
        ot = resp_obj.get("output_text") or data.get("output_text")
        if isinstance(ot, str) and ot.strip():
            content = ot.strip()
        if not content:
            try:
                for item in (resp_obj.get("output") or data.get("output") or []):
                    for part in (item.get("content") or []):
                        if isinstance(part, dict):
                            txt = None
                            if isinstance(part.get("text"), dict):
                                txt = part.get("text", {}).get("value")
                            elif isinstance(part.get("text"), str):
                                txt = part.get("text")
                            if isinstance(txt, str) and txt.strip():
                                content = txt.strip()
                                break
                    if content:
                        break
            except Exception:
                pass
    else:
        try:
            content = data["choices"][0]["message"]["content"].strip()
        except Exception:
            try:
                content = data["choices"][0].get("text", "").strip()
            except Exception:
                pass

    if not content:
        q: deque = deque([data])
        while q and not content:
            node = q.popleft()
            if isinstance(node, dict):
                ot = node.get("output_text")
                if isinstance(ot, str) and ot.strip():
                    content = ot.strip()
                    break
                txt = node.get("text")
                if isinstance(txt, str) and txt.strip():
                    content = txt.strip()
                    break
                for v in node.values():
                    q.append(v)
            elif isinstance(node, list):
                q.extend(node)

    if not content:
        status = (data.get("response") or data).get("status")
        raise LLMResponseError(
            f"Invalid OpenAI response structure (status={status}, keys={list(data.keys())[:10]})", usage)

    return parse_with_usage(content, usage)
