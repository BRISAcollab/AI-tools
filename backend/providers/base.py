"""
base.py — Shared types and response-parsing utilities for all LLM providers.
"""
import json
from typing import Any, Dict, List


SYSTEM_INSTRUCTION = (
    "You are a systematic review screening assistant. "
    "Return ONLY strict JSON and nothing else — no markdown fences, no prose."
)


class RateLimitError(RuntimeError):
    """Raised by any provider when the API signals rate-limiting (HTTP 429 / 529)."""
    def __init__(self, message: str, retry_after: float = 0.0):
        super().__init__(message)
        self.retry_after = retry_after


class LLMResponseError(RuntimeError):
    """The API answered (so the call was billed) but the answer was unusable.

    Carries the token usage of that response so retries are still counted.
    """
    def __init__(self, message: str, usage: Dict[str, Any] | None = None):
        super().__init__(message)
        self.usage = usage


class LLMRefusalError(LLMResponseError):
    """The model declined this record (stop_reason "refusal"). Retrying the same
    request is pointless, so the record goes straight to manual review."""
    def __init__(self, message: str, usage: Dict[str, Any] | None = None, category: str | None = None):
        super().__init__(message, usage)
        self.category = category


class FatalAPIError(RuntimeError):
    """An error that will hit every record (spend cap reached, invalid key, unknown
    model, rejected parameters): the job stops instead of retrying each record."""


# Normalised token usage, identical across providers:
#   input_tokens        all prompt tokens, cached ones included
#   cached_input_tokens prompt tokens served from cache (billed at a lower rate)
#   output_tokens       all generated tokens, reasoning/thinking included
#   reasoning_tokens    the reasoning/thinking part of output_tokens
#   api_calls           number of successful HTTP responses
USAGE_KEYS = ("input_tokens", "cached_input_tokens", "output_tokens", "reasoning_tokens", "api_calls")


def empty_usage() -> Dict[str, Any]:
    return {k: 0 for k in USAGE_KEYS}


def add_usage(acc: Dict[str, Any], usage: Dict[str, Any] | None) -> None:
    if not usage:
        return
    for k in USAGE_KEYS:
        try:
            acc[k] = acc.get(k, 0) + int(usage.get(k) or 0)
        except (TypeError, ValueError):
            pass
    if usage.get("model_version"):
        acc["model_version"] = usage["model_version"]


def make_usage(input_tokens=0, cached_input_tokens=0, output_tokens=0,
               reasoning_tokens=0, model_version: str = "") -> Dict[str, Any]:
    def _i(v):
        try:
            return int(v or 0)
        except (TypeError, ValueError):
            return 0
    return {
        "input_tokens": _i(input_tokens),
        "cached_input_tokens": _i(cached_input_tokens),
        "output_tokens": _i(output_tokens),
        "reasoning_tokens": _i(reasoning_tokens),
        "api_calls": 1,
        "model_version": str(model_version or ""),
    }


def parse_with_usage(content: str, usage: Dict[str, Any]) -> Dict[str, Any]:
    """parse_llm_json + attach `_usage`; a parse failure keeps the usage."""
    try:
        out = parse_llm_json(content)
    except Exception as e:
        raise LLMResponseError(str(e), usage) from e
    out["_usage"] = usage
    return out


def _coerce_eval(arr: Any) -> List[Dict[str, str]]:
    out: List[Dict[str, str]] = []
    if isinstance(arr, str):
        try:
            arr = json.loads(arr)
        except Exception:
            arr = []
    if isinstance(arr, list):
        for it in arr:
            if isinstance(it, dict):
                crit = str(it.get("criterion", "")).strip()
                status = str(it.get("status", "")).strip().lower()
                if status not in {"met", "unclear", "unmet"}:
                    status = "unclear"
                if crit:
                    out.append({"criterion": crit, "status": status})
            elif isinstance(it, (list, tuple)) and len(it) >= 2:
                crit = str(it[0]).strip()
                status = str(it[1]).strip().lower()
                if status not in {"met", "unclear", "unmet"}:
                    status = "unclear"
                if crit:
                    out.append({"criterion": crit, "status": status})
    return out


def parse_llm_json(raw: str) -> Dict[str, Any]:
    """Strip code fences (if any) and parse JSON from LLM output into a normalised dict."""
    content = raw.strip()
    if content.startswith("```"):
        content = content.strip("`")
        if "\n" in content:
            content = content.split("\n", 1)[1].strip()

    try:
        parsed = json.loads(content)
    except Exception:
        raise RuntimeError(f"JSON parse error – raw content snippet: {content[:120]!r}")

    decision = str(parsed.get("decision", "")).strip().lower()
    rationale = str(parsed.get("rationale", "")).strip()

    inc_eval = _coerce_eval(
        parsed.get("inclusion_evaluation")
        or parsed.get("inclusionEvaluations")
        or parsed.get("inclusion")
        or []
    )
    exc_eval = _coerce_eval(
        parsed.get("exclusion_evaluation")
        or parsed.get("exclusionEvaluations")
        or parsed.get("exclusion")
        or []
    )

    if decision not in {"include", "exclude", "maybe"}:
        decision = "maybe"
    if len(rationale.split()) > 12:
        rationale = " ".join(rationale.split()[:12])
    if not rationale:
        rationale = "insufficient information"

    return {
        "decision": decision,
        "rationale": rationale,
        "inclusion_evaluation": inc_eval,
        "exclusion_evaluation": exc_eval,
    }
