"""
anthropic_provider.py — Anthropic Claude provider (official `anthropic` SDK).

Per-model request rules (Claude API docs, checked 2026-10-09):
  * Claude 5.x / Opus 4.7-4.8 reject sampling parameters (temperature/top_p/top_k)
    and manual thinking budgets with a 400. Depth is set with
    `output_config.effort`; adaptive thinking is on by default (Opus 4.6-4.8 and
    Sonnet 4.6 need `thinking: {type: "adaptive"}` explicitly). Claude Haiku 4.5 has
    no effort parameter and still accepts `temperature`.
  * Thinking counts toward `max_tokens`, so the cap leaves room for it.
  * The JSON answer is enforced with structured outputs (`output_config.format`).
  * Safety classifiers can decline a request (HTTP 200, stop_reason "refusal").
    On Fable 5.1 / Opus 5.5 / Opus 5 / Sonnet 5.5 the server-side fallback
    (`fallbacks: "default"`) re-runs a declined request on Anthropic's recommended
    model; Haiku 5.5 has no server-side fallback. A final refusal sends the record
    to manual review instead of being retried.

Errors:
  429 rate limit / 529 overloaded  -> RateLimitError (AIMD backs off, honours retry-after)
  429 monthly spend cap, 401/403/404, 400 on a text-only request -> FatalAPIError (job stops)
  5xx / network / timeout          -> retried here with exponential backoff
"""
import base64
import random
import threading
import time
from typing import Any, Dict, Optional

import anthropic

from .base import (RateLimitError, SYSTEM_INSTRUCTION, LLMResponseError, LLMRefusalError, FatalAPIError,
                   make_usage, parse_with_usage)

# model id -> request capabilities
_EFFORT_5 = ("low", "medium", "high", "xhigh", "max")
_EFFORT_46 = ("low", "medium", "high", "max")
MODEL_SPECS: Dict[str, Dict[str, Any]] = {
    "claude-fable-5-1":  {"effort": _EFFORT_5, "fallback": True},
    "claude-opus-5-5":   {"effort": _EFFORT_5, "fallback": True},
    "claude-opus-5":     {"effort": _EFFORT_5, "fallback": True},
    "claude-sonnet-5-5": {"effort": _EFFORT_5, "fallback": True},
    "claude-sonnet-5":   {"effort": _EFFORT_5},
    "claude-haiku-5-5":  {"effort": _EFFORT_5},                    # no server-side fallback
    "claude-opus-4-8":   {"effort": _EFFORT_5, "adaptive": True},  # omitting thinking = no thinking
    "claude-opus-4-7":   {"effort": _EFFORT_5, "adaptive": True},
    "claude-opus-4-6":   {"effort": _EFFORT_46, "adaptive": True},
    "claude-sonnet-4-6": {"effort": _EFFORT_46, "adaptive": True},
    "claude-haiku-4-5":  {"temperature": True},                    # no effort, no adaptive thinking
}
_FALLBACK_BETA = "server-side-fallback-2026-07-01"   # pairs with fallbacks="default"
_MAX_TOKENS = 16000          # room for adaptive thinking + the JSON answer (non-streaming)

SCREENING_SCHEMA = {
    "type": "object",
    "properties": {
        "decision": {"type": "string", "enum": ["include", "exclude", "maybe"]},
        "rationale": {"type": "string"},
        "inclusion_evaluation": {"type": "array", "items": {
            "type": "object",
            "properties": {"criterion": {"type": "string"},
                           "status": {"type": "string", "enum": ["met", "unclear", "unmet"]}},
            "required": ["criterion", "status"], "additionalProperties": False}},
        "exclusion_evaluation": {"type": "array", "items": {
            "type": "object",
            "properties": {"criterion": {"type": "string"},
                           "status": {"type": "string", "enum": ["met", "unclear", "unmet"]}},
            "required": ["criterion", "status"], "additionalProperties": False}},
    },
    "required": ["decision", "rationale", "inclusion_evaluation", "exclusion_evaluation"],
    "additionalProperties": False,
}

# One client per API key: keeps HTTP connections alive across the thousands of
# calls of a run. SDK retries are off - the screening worker's AIMD controller
# must see every 429/529, and 5xx retries happen in call_anthropic.
_clients: Dict[tuple, anthropic.Anthropic] = {}
_clients_lock = threading.Lock()


def _make_client(api_key: str, timeout: float) -> anthropic.Anthropic:
    return anthropic.Anthropic(api_key=api_key, max_retries=0, timeout=timeout)


def _client(api_key: str, timeout: float) -> anthropic.Anthropic:
    key = (api_key, timeout)
    with _clients_lock:
        c = _clients.get(key)
        if c is None:
            c = _clients[key] = _make_client(api_key, timeout)
        return c


def build_request(model: str, prompt: str, params: Optional[Dict[str, Any]],
                  pdf_bytes: Optional[bytes]) -> Dict[str, Any]:
    """Keyword arguments for client.beta.messages.create, valid for `model`."""
    spec = MODEL_SPECS.get(model, {"effort": _EFFORT_5})
    params = params or {}
    if pdf_bytes:
        content: Any = [
            {"type": "document",
             "source": {"type": "base64", "media_type": "application/pdf",
                        "data": base64.standard_b64encode(pdf_bytes).decode("ascii")}},
            {"type": "text", "text": prompt},
        ]
    else:
        content = prompt
    output_config: Dict[str, Any] = {"format": {"type": "json_schema", "schema": SCREENING_SCHEMA}}
    req: Dict[str, Any] = {
        "model": model,
        "max_tokens": _MAX_TOKENS,
        "system": SYSTEM_INSTRUCTION,
        "messages": [{"role": "user", "content": content}],
        "output_config": output_config,
    }
    if spec.get("effort"):
        effort = str(params.get("reasoning_effort") or "medium").lower()
        if effort not in spec["effort"]:
            effort = "medium"
        output_config["effort"] = effort
    if spec.get("adaptive"):
        req["thinking"] = {"type": "adaptive"}
    if spec.get("temperature") and params.get("temperature") is not None:
        try:
            req["extra_body"] = {"temperature": max(0.0, min(1.0, float(params["temperature"])))}
        except (TypeError, ValueError):
            pass
    if spec.get("fallback"):
        req["betas"] = [_FALLBACK_BETA]
        req["fallbacks"] = "default"
    return req


def _usage_of(msg: Any) -> Dict[str, Any]:
    """Tokens of every attempt: with a refusal fallback, usage.iterations lists each
    model that ran; top-level usage covers only the attempt that answered."""
    u = msg.usage
    parts = [it for it in (getattr(u, "iterations", None) or [])
             if getattr(it, "type", "") in ("message", "fallback_message")] or [u]
    tin = cached = tout = 0
    for p in parts:
        cr = p.cache_read_input_tokens or 0
        tin += (p.input_tokens or 0) + cr + (p.cache_creation_input_tokens or 0)
        cached += cr
        tout += p.output_tokens or 0
    details = getattr(u, "output_tokens_details", None)
    thinking = getattr(details, "thinking_tokens", 0) or 0
    fell_back = any(getattr(it, "type", "") == "fallback_message" for it in (getattr(u, "iterations", None) or []))
    return make_usage(input_tokens=tin, cached_input_tokens=cached, output_tokens=tout,
                      reasoning_tokens=thinking,
                      model_version=f"{msg.model} (fallback)" if fell_back else (msg.model or ""))


def _retry_after(err: anthropic.APIStatusError) -> float:
    try:
        return float(err.response.headers.get("retry-after", "") or 0)
    except (TypeError, ValueError):
        return 0.0


def _error_code(err: anthropic.APIStatusError) -> str:
    body = err.body if isinstance(err.body, dict) else {}
    e = body.get("error") if isinstance(body.get("error"), dict) else body
    det = e.get("details") if isinstance(e, dict) and isinstance(e.get("details"), dict) else {}
    return str(det.get("error_code") or "")


def call_anthropic(
    model: str,
    prompt: str,
    api_key: str,
    params: Optional[Dict[str, Any]] = None,
    max_retries: int = 5,
    base_backoff: float = 2.0,
    pdf_bytes: Optional[bytes] = None,
) -> Dict[str, Any]:
    """Call Claude and return the normalised screening result (with `_usage`)."""
    req = build_request(model, prompt, params, pdf_bytes)
    client = _client(api_key, 600.0 if pdf_bytes else 300.0)

    msg = None
    for attempt in range(1, max_retries + 1):
        try:
            msg = client.beta.messages.create(**req)
            break
        except anthropic.RateLimitError as e:
            if _error_code(e) == "enforced_spend_limit_reached":
                raise FatalAPIError(f"Anthropic monthly spend cap reached: {e.message}") from e
            raise RateLimitError(f"Anthropic HTTP 429 ({e.message[:120]})", retry_after=_retry_after(e)) from e
        except anthropic.OverloadedError as e:
            raise RateLimitError("Anthropic HTTP 529 overloaded", retry_after=_retry_after(e)) from e
        except (anthropic.AuthenticationError, anthropic.PermissionDeniedError, anthropic.NotFoundError) as e:
            raise FatalAPIError(f"Anthropic HTTP {e.status_code}: {e.message}") from e
        except anthropic.BadRequestError as e:
            # Same request shape for every record: a 400 on text-only screening is a
            # configuration problem (or the user's own spend limit) - stop the job.
            # With a PDF the document itself may be the cause, so only that record fails.
            if pdf_bytes:
                raise RuntimeError(f"Anthropic HTTP 400: {e.message[:300]}") from e
            raise FatalAPIError(f"Anthropic HTTP 400: {e.message}") from e
        except (anthropic.InternalServerError, anthropic.APIConnectionError) as e:
            if attempt >= max_retries:
                raise RuntimeError(f"Anthropic error after {attempt} attempts: {e}") from e
            time.sleep(min(base_backoff * (2 ** (attempt - 1)) + random.uniform(0, 0.3), 30.0))

    usage = _usage_of(msg)
    if msg.stop_reason == "refusal":
        cat = getattr(msg.stop_details, "category", None) if msg.stop_details else None
        raise LLMRefusalError(f"model declined (refusal{': ' + cat if cat else ''})", usage, category=cat)
    text = next((b.text for b in msg.content if getattr(b, "type", "") == "text" and b.text.strip()), None)
    if not text:
        raise LLMResponseError(f"no text in Claude response (stop_reason={msg.stop_reason})", usage)
    return parse_with_usage(text.strip(), usage)
