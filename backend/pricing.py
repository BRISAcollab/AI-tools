"""
pricing.py — Standard (non-batch) API prices in USD per 1M tokens, used to
estimate the cost of each screening run from the exact token counts the APIs
return.

Prices change: update this table (and PRICES_AS_OF) when providers do.
Sources (checked 2026-10-08; Anthropic 2026-10-09):
  OpenAI     https://developers.openai.com/api/docs/models/<model-id>
  Anthropic  https://platform.claude.com/docs/en/about-claude/pricing
  Google     https://ai.google.dev/gemini-api/docs/pricing
Long-context surcharges (>200K/272K-token prompts) are not modelled — TIAB
prompts are a few thousand tokens.
"""
from typing import Any, Dict, Optional

PRICES_AS_OF = "2026-10-08"

# model id → (input, cached input, output) USD per 1M tokens; cached=None → billed as input
PRICES: Dict[str, tuple] = {
    # OpenAI — GPT-6
    "gpt-6-astra":   (10.0, 1.0, 50.0),
    "gpt-6.1-sol":   (2.0, 0.1, 10.0),
    "gpt-6-sol":     (2.0, 0.2, 10.0),
    "gpt-6-luna":    (0.1, 0.01, 0.5),
    # OpenAI — GPT-5.x
    "gpt-5.6-sol":   (4.0, 0.4, 20.0),
    "gpt-5.6-terra": (2.0, 0.2, 12.0),
    "gpt-5.6-luna":  (0.2, 0.02, 1.2),
    "gpt-5.5":       (5.0, 0.5, 30.0),
    "gpt-5.5-pro":   (30.0, None, 180.0),
    "gpt-5.4":       (2.5, 0.25, 15.0),
    "gpt-5.4-pro":   (30.0, None, 180.0),
    "gpt-5.4-mini":  (0.75, 0.075, 4.5),
    "gpt-5.4-nano":  (0.2, 0.02, 1.25),
    "gpt-5.2":       (1.75, 0.175, 14.0),
    "gpt-5.2-pro":   (21.0, None, 168.0),
    "gpt-5.1":       (1.25, 0.125, 10.0),
    "gpt-5":         (1.25, 0.125, 10.0),
    "gpt-5-pro":     (15.0, None, 120.0),
    "gpt-5-mini":    (0.25, 0.025, 2.0),
    "gpt-5-nano":    (0.05, 0.005, 0.4),
    # OpenAI — earlier
    "gpt-4.1":       (2.0, 0.5, 8.0),
    "gpt-4.1-mini":  (0.4, 0.1, 1.6),
    "gpt-4.1-nano":  (0.1, 0.025, 0.4),
    "gpt-4o":        (2.5, 1.25, 10.0),
    "gpt-4o-mini":   (0.15, 0.075, 0.6),
    "gpt-3.5-turbo": (0.5, None, 1.5),
    # Anthropic (cached = cache-read price). Haiku 5.5: prompts <= 100K tokens
    # ($0.50 / $2.50 above that - TIAB and typical full-text prompts are far below).
    "claude-fable-5-1":  (10.0, 0.25, 50.0),
    "claude-opus-5-5":   (4.0, 0.2, 20.0),
    "claude-opus-5":     (5.0, 0.5, 25.0),
    "claude-sonnet-5-5": (2.0, 0.1, 10.0),   # cache reads 5% of input (prompt-caching page)
    "claude-sonnet-5":   (2.0, 0.2, 10.0),
    "claude-haiku-5-5":  (0.1, 0.01, 0.5),
    "claude-opus-4-8":   (5.0, 0.5, 25.0),
    "claude-opus-4-7":   (5.0, 0.5, 25.0),
    "claude-opus-4-6":   (5.0, 0.5, 25.0),
    "claude-sonnet-4-6": (3.0, 0.3, 15.0),
    "claude-haiku-4-5":  (1.0, 0.1, 5.0),
    # Google (output price includes thinking tokens)
    "gemini-3.1-pro-preview":        (2.0, 0.2, 12.0),
    "gemini-3-flash-preview":        (0.5, 0.05, 3.0),
    "gemini-3.1-flash-lite-preview": (0.25, 0.025, 1.5),
}


def price_for(model: str) -> Optional[tuple]:
    return PRICES.get((model or "").strip().lower())


def estimate_cost(model: str, usage: Dict[str, Any]) -> Dict[str, Any]:
    """Return {cost_input, cost_output, cost_total} in USD, or Nones if the model is unpriced."""
    p = price_for(model)
    if not p or not usage:
        return {"cost_input": None, "cost_output": None, "cost_total": None}
    in_price, cached_price, out_price = p
    cached_price = in_price if cached_price is None else cached_price
    total_in = int(usage.get("input_tokens") or 0)
    cached = min(int(usage.get("cached_input_tokens") or 0), total_in)
    out = int(usage.get("output_tokens") or 0)
    cost_in = ((total_in - cached) * in_price + cached * cached_price) / 1_000_000
    cost_out = out * out_price / 1_000_000
    return {"cost_input": round(cost_in, 6), "cost_output": round(cost_out, 6),
            "cost_total": round(cost_in + cost_out, 6)}
