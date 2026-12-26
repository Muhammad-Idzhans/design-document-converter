"""
pricing.py — Pricing calculation and Cosmos DB settings loader.

Reads the active pricing and exchange rate configuration from Cosmos DB,
and calculates a locked cost snapshot at generation/failure time.
"""

import datetime
import json
import math
import re
from pathlib import Path
from typing import Optional, Dict, Any, List

from config import (AGENT_ASSISTANT_ID, cosmos_settings_container, ORCHESTRATOR_DEPLOYMENT, WRITER_DEPLOYMENT,
                    AZURE_OPENAI_DEPLOYMENT_NAME, SETTINGS_DOCUMENT_ID)
from chat_request import LONG_CONTEXT_PROMPT_TOKENS, REPORTED_MODELS, VISION_USAGE_PREFIX

DEFAULT_PRICING_SETTINGS = {
    "exchangeRate": 4.45,
    "visionInput": 2.50,
    "visionOutput": 10.00,
    "llmInput": 2.00,
    "llmCompletion": 8.00,
    "contentUnderstanding": 5.00
}


def load_pricing_settings() -> Optional[Dict[str, Any]]:
    """Fetch the active app settings document from Cosmos DB: this environment's own, or the shared one until it exists."""
    if cosmos_settings_container is None:
        return None

    for document_id in dict.fromkeys((SETTINGS_DOCUMENT_ID, "app-settings")):
        try:
            return cosmos_settings_container.read_item(item=document_id, partition_key=document_id)
        except Exception as e:
            print(f"[pricing] Warning: Could not read {document_id} from Cosmos DB: {type(e).__name__}")
            # Only a missing document falls back. After any other error the shared rates could be the wrong ones.
            if getattr(e, "status_code", None) != 404:
                return None
    return None


# -----------------------------
# Model-specific prices (model_pricing.json)
# -----------------------------
MODEL_PRICING_FILE = Path(__file__).with_name("model_pricing.json")
DEFAULT_GLOBAL_RATE_DEPLOYMENTS = ("gpt-4.1", "gpt-4o")
RATE_FIELDS = ("input", "cached_input", "cache_write", "output")
_model_pricing_cache: Dict[str, Any] = {}


def _utc(value: Any) -> Optional[datetime.datetime]:
    if value is None:
        return None
    try:
        parsed = datetime.datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None
    return parsed if parsed.tzinfo else parsed.replace(tzinfo=datetime.timezone.utc)


def _valid_rates(rates: Any) -> bool:
    return (isinstance(rates, dict) and all(
        type(rates.get(field)) in (int, float) and math.isfinite(rates[field]) and rates[field] >= 0 for field in RATE_FIELDS)
        and rates["input"] > 0 and rates["output"] > 0)


def load_model_pricing() -> Dict[str, Any]:
    """Validated model_pricing.json: {"global": set of deployments, "models": {deployment: [windows]}}. A missing or
    invalid file prices no model (only the global-rate deployments), and an invalid window is ignored, never guessed."""
    if "value" in _model_pricing_cache:
        return _model_pricing_cache["value"]
    result: Dict[str, Any] = {"global": {name.lower() for name in DEFAULT_GLOBAL_RATE_DEPLOYMENTS}, "models": {},
                              "deployments": {}, "content_understanding": {}, "verified": None}
    try:
        raw = json.loads(MODEL_PRICING_FILE.read_text(encoding="utf-8"))
        names = raw.get("global_rate_deployments")
        if isinstance(names, list) and all(isinstance(name, str) for name in names):
            result["global"] = {name.strip().lower() for name in names if name.strip()}
        for deployment, windows in (raw.get("models") or {}).items():
            checked: List[Dict[str, Any]] = []
            for window in windows if isinstance(windows, list) else []:
                start, end = _utc(window.get("valid_from")), _utc(window.get("valid_until"))
                if start is None or (window.get("valid_until") is not None and end is None) or not _valid_rates(window.get("short")):
                    print(f"[pricing] Ignoring an invalid price window for '{deployment}' in model_pricing.json")
                    continue
                longer = window.get("long") if _valid_rates(window.get("long")) else None
                checked.append({"from": start, "until": end, "basis": str(window.get("basis", ""))[:200],
                                "tiers": {"short": window["short"], **({"long": longer} if longer else {})}})
            result["models"][str(deployment).strip().lower()] = checked
        result["deployments"] = {str(name).strip().lower(): entry for name, entry in (raw.get("deployments") or {}).items()}
        result["content_understanding"] = raw.get("content_understanding") or {}
        result["verified"] = raw.get("verified")
    except Exception as e:
        print(f"[pricing] Warning: model_pricing.json could not be read ({type(e).__name__}); no model-specific price is available")
    _model_pricing_cache["value"] = result
    return result


def _now(now: Optional[datetime.datetime]) -> datetime.datetime:
    return now or datetime.datetime.now(datetime.timezone.utc)


def _global_deployments(settings: Optional[Dict[str, Any]]) -> set:
    names = set(load_model_pricing()["global"])
    if isinstance(settings, dict) and settings.get("llmBillingMode") == "standard-token":
        attested = settings.get("llmDeployment")
        if isinstance(attested, str) and attested.strip():
            names.add(attested.strip().lower())
    return names


def _usage_key(key: Any):
    """(purpose, deployment, tier) of a llm_usage key: "dep", "dep|long", "vision:dep" or "vision:dep|long"."""
    text = str(key)
    tier = "long" if text.endswith("|long") else "short"
    if tier == "long":
        text = text[:-5]
    purpose = "llm"
    if text.startswith(VISION_USAGE_PREFIX):
        purpose, text = "vision", text[len(VISION_USAGE_PREFIX):]
    return purpose, text, tier


def split_llm_usage(metrics: Dict[str, Any], settings: Optional[Dict[str, Any]] = None,
                    now: Optional[datetime.datetime] = None) -> Dict[str, Any]:
    """Separate the LLM usage into the part priced by the app-settings rates (the existing calculation) and the parts
    priced by model_pricing.json, with the reason for any deployment that cannot be priced.

    llm_tokens_prompt / llm_tokens_completion are the totals and include every request (the Foundry agent's too);
    vision_tokens_prompt / vision_tokens_completion are the image-analysis totals. Per-deployment records ("vision:" for
    image analysis) subtract from their own totals only when model_pricing.json prices them, so a record without
    llm_usage, or one that used a deployment priced by the app settings, is calculated exactly as before."""
    when = _now(now)
    pricing = load_model_pricing()
    global_names = _global_deployments(settings)
    priced: List[Dict[str, Any]] = []
    unpriced: List[str] = []
    used = {"llm": [0, 0], "vision": [0, 0]}  # priced prompt and completion tokens, by purpose
    usage = metrics.get("llm_usage")
    for key, bucket in (usage.items() if isinstance(usage, dict) else ()):
        purpose, deployment, tier = _usage_key(key)
        name = deployment.strip().lower()
        label = f"vision '{deployment}'" if purpose == "vision" else f"'{deployment}'"
        if name in global_names or not isinstance(bucket, dict):
            continue
        window = next((w for w in pricing["models"].get(name, ())
                       if w["from"] <= when and (w["until"] is None or when < w["until"])), None)
        if name not in pricing["models"]:
            unpriced.append(f"{label}: no confirmed price in model_pricing.json")
            continue
        if window is None:
            unpriced.append(f"{label}: no price window covers {when:%Y-%m-%d}")
            continue
        rates = window["tiers"].get(tier)
        if rates is None:
            unpriced.append(f"{label}: no {tier}-context price")
            continue
        prompt, cached = int(bucket.get("prompt_tokens", 0)), int(bucket.get("cached_tokens", 0))
        written, completion = int(bucket.get("cache_write_tokens", 0)), int(bucket.get("completion_tokens", 0))
        fresh = max(prompt - cached - written, 0)
        cost = (fresh * rates["input"] + cached * rates["cached_input"] + written * rates["cache_write"]
                + completion * rates["output"]) / 1_000_000
        used[purpose][0] += prompt
        used[purpose][1] += completion
        priced.append({"deployment": deployment, **({"purpose": "vision"} if purpose == "vision" else {}),
                       "tier": tier, "requests": int(bucket.get("requests", 0)),
                       "prompt_tokens": prompt, "fresh_input_tokens": fresh, "cached_tokens": cached,
                       "cache_write_tokens": written, "completion_tokens": completion,
                       "reasoning_tokens": int(bucket.get("reasoning_tokens", 0)),
                       "rates": {field: rates[field] for field in RATE_FIELDS},
                       "valid_from": window["from"].strftime("%Y-%m-%dT%H:%M:%SZ"),
                       "valid_until": window["until"].strftime("%Y-%m-%dT%H:%M:%SZ") if window["until"] else None,
                       "basis": window["basis"], "cost_usd": round(cost, 8)})
    total_prompt = float(metrics.get("llm_tokens_prompt") or 0)
    total_completion = float(metrics.get("llm_tokens_completion") or 0)
    vision_prompt = float(metrics.get("vision_tokens_prompt") or 0)
    vision_completion = float(metrics.get("vision_tokens_completion") or 0)
    return {"priced": priced, "unpriced": unpriced,
            "global_prompt": max(total_prompt - used["llm"][0], 0.0),
            "global_completion": max(total_completion - used["llm"][1], 0.0),
            "global_vision_prompt": max(vision_prompt - used["vision"][0], 0.0),
            "global_vision_completion": max(vision_completion - used["vision"][1], 0.0)}


def unpriced_reason(metrics: Optional[Dict[str, Any]], settings: Optional[Dict[str, Any]] = None,
                    now: Optional[datetime.datetime] = None) -> Optional[str]:
    """Why a cost cannot be locked for these metrics (deployment names and windows only), or None."""
    if not metrics:
        return None
    unpriced = split_llm_usage(metrics, settings, now)["unpriced"]
    return "; ".join(unpriced) if unpriced else None


def uses_model_pricing(metrics: Optional[Dict[str, Any]]) -> bool:
    """True when any deployment in the usage by deployment has an entry in model_pricing.json (names only)."""
    usage = (metrics or {}).get("llm_usage")
    models = load_model_pricing()["models"]
    return any(_usage_key(key)[1].strip().lower() in models for key in (usage if isinstance(usage, dict) else ()))


def uses_app_settings_rates(metrics: Optional[Dict[str, Any]], settings: Optional[Dict[str, Any]] = None,
                            now: Optional[datetime.datetime] = None) -> bool:
    """True when any LLM tokens are priced by the app-settings llmInput / llmCompletion rates."""
    if not metrics:
        return False
    split = split_llm_usage(metrics, settings, now)
    return bool(split["global_prompt"] or split["global_completion"])


_CU_TOKEN_KEY = re.compile(r"(?P<model>.+?)[-_ ](?P<kind>cached[-_ ]?input|input|output)", re.IGNORECASE)


def _units(value: Any) -> float:
    return float(value) if type(value) in (int, float) and math.isfinite(value) and value > 0 else 0.0


def content_understanding_cost(metrics: Dict[str, Any], page_rate: float) -> Dict[str, Any]:
    """USD cost of Content Understanding, and the reported units that have no confirmed price.

    The service reports what it bills: pages by meter, contextualization tokens, and the tokens of the model its analyzer
    calls. page_rate (Settings, per 1,000 pages) is the Standard page meter. A record without that report is priced by
    pages only, as before."""
    usage = metrics.get("content_understanding_usage")
    if not isinstance(usage, dict):
        pages = float(metrics.get("content_understanding_pages") or 0)
        return {"usd": pages * page_rate / 1_000, "unpriced": [], "reported": False}
    prices = load_model_pricing()["content_understanding"]
    cost, unpriced = _units(usage.get("documentPagesStandard")) * page_rate / 1_000, []
    page_prices = prices.get("pages_per_1000") or {}
    for meter in ("documentPagesMinimal", "documentPagesBasic"):
        count = _units(usage.get(meter))
        if count and meter not in page_prices:
            unpriced.append(f"{meter}: {count:g}")
        cost += count * float(page_prices.get(meter, 0)) / 1_000
    context, context_rate = _units(usage.get("contextualizationTokens")), prices.get("contextualization_per_1m_tokens")
    if context and context_rate is None:
        unpriced.append(f"contextualization tokens: {context:g}")
    cost += context * float(context_rate or 0) / 1_000_000
    models = {str(name).lower(): rates for name, rates in (prices.get("models") or {}).items()}
    tokens = usage.get("tokens")
    for key, value in (tokens.items() if isinstance(tokens, dict) else ()):
        count = _units(value)
        if not count:
            continue
        match = _CU_TOKEN_KEY.fullmatch(str(key).strip())
        kind = "cached_input" if match and match["kind"].lower().startswith("cached") else match and match["kind"].lower()
        rate = models.get(match["model"].lower(), {}).get(kind) if match else None
        if rate is None:
            unpriced.append(f"Content Understanding {str(key)[:60]} tokens: {count:g}")
        else:
            cost += count * rate / 1_000_000
    return {"usd": cost, "unpriced": unpriced, "reported": True}


def compute_cost_summary(
    metrics: Optional[Dict[str, Any]],
    settings: Optional[Dict[str, Any]] = None,
    now: Optional[datetime.datetime] = None
) -> Optional[Dict[str, Any]]:
    """
    Compute a locked cost summary from token/page metrics and pricing settings.
    Returns None if neither settings nor metrics are available, or if a deployment used by the task has no confirmed
    price (its cost is never estimated with another model's rates).

    Records without per-deployment usage (llm_usage), and deployments priced by the app settings, are calculated exactly
    as before. Deployments in model_pricing.json are priced from their own rates: fresh input, cached input, cache-write
    and completion tokens, where reasoning tokens are already inside completion and are not added again.
    """
    if not metrics:
        return None

    if settings is None:
        settings = load_pricing_settings()

    # If settings could not be fetched from DB, fall back to default pricing
    default_settings = not settings
    if default_settings:
        settings = DEFAULT_PRICING_SETTINGS

    try:
        # Settings rates are defined per 1M tokens and per 1K pages
        vision_input_rate = float(settings.get("visionInput", DEFAULT_PRICING_SETTINGS["visionInput"])) / 1_000_000
        vision_output_rate = float(settings.get("visionOutput", DEFAULT_PRICING_SETTINGS["visionOutput"])) / 1_000_000
        llm_input_rate = float(settings.get("llmInput", DEFAULT_PRICING_SETTINGS["llmInput"])) / 1_000_000
        llm_completion_rate = float(settings.get("llmCompletion", DEFAULT_PRICING_SETTINGS["llmCompletion"])) / 1_000_000
        cu_page_rate = float(settings.get("contentUnderstanding", DEFAULT_PRICING_SETTINGS["contentUnderstanding"]))
        exchange_rate = float(settings.get("exchangeRate", DEFAULT_PRICING_SETTINGS["exchangeRate"]))

        split = split_llm_usage(metrics, settings, now)
        if split["unpriced"]:
            print(f"[pricing] Cost not locked: {'; '.join(split['unpriced'])}")
            return None
        v_in = split["global_vision_prompt"] * vision_input_rate
        v_out = split["global_vision_completion"] * vision_output_rate
        l_in = split["global_prompt"] * llm_input_rate
        l_out = split["global_completion"] * llm_completion_rate
        vision_model_usd = sum(line["cost_usd"] for line in split["priced"] if line.get("purpose") == "vision")
        model_usd = sum(line["cost_usd"] for line in split["priced"] if line.get("purpose") != "vision")
        cu_cost = content_understanding_cost(metrics, cu_page_rate)
        cu = cu_cost["usd"]

        cost_usd = v_in + v_out + vision_model_usd + l_in + l_out + model_usd + cu
        cost_myr = cost_usd * exchange_rate

        summary = {
            "total_usd": round(cost_usd, 6),
            "total_myr": round(cost_myr, 2),
            "exchange_rate": exchange_rate,
            "breakdown_usd": {
                "vision": round(v_in + v_out + vision_model_usd, 6),
                "llm": round(l_in + l_out + model_usd, 6),
                "content_understanding": round(cu, 6)
            },
            "rates_used": {
                "visionInput": float(settings.get("visionInput", DEFAULT_PRICING_SETTINGS["visionInput"])),
                "visionOutput": float(settings.get("visionOutput", DEFAULT_PRICING_SETTINGS["visionOutput"])),
                "llmInput": float(settings.get("llmInput", DEFAULT_PRICING_SETTINGS["llmInput"])),
                "llmCompletion": float(settings.get("llmCompletion", DEFAULT_PRICING_SETTINGS["llmCompletion"])),
                "contentUnderstanding": float(settings.get("contentUnderstanding", DEFAULT_PRICING_SETTINGS["contentUnderstanding"]))
            },
            "calculated_at": datetime.datetime.utcnow().isoformat() + "Z"
        }
        # What this cost leaves out or assumes is locked with it, so that a partial cost never looks complete.
        not_included = list(cu_cost["unpriced"])
        searches = int(_units(metrics.get("web_search_calls")))
        if searches:
            not_included.append(f"{searches} web search {'call' if searches == 1 else 'calls'} by the writer agent")
        if not_included:
            summary["not_included"] = not_included
        if cu_cost["reported"]:
            summary["content_understanding_basis"] = "reported usage"  # otherwise: the number of slides
        if default_settings:
            summary["settings_source"] = "built-in defaults"
        if split["priced"]:
            # The rates applied are locked with the cost, so a later price or configuration change cannot alter it.
            summary["llm_models"] = split["priced"]
            llm_lines = [line for line in split["priced"] if line.get("purpose") != "vision"]
            vision_lines = [line for line in split["priced"] if line.get("purpose") == "vision"]
            if len(llm_lines) == 1 and not split["global_prompt"] and not split["global_completion"]:
                only = llm_lines[0]["rates"]
                summary["rates_used"]["llmInput"], summary["rates_used"]["llmCompletion"] = only["input"], only["output"]
            if len(vision_lines) == 1 and not split["global_vision_prompt"] and not split["global_vision_completion"]:
                only = vision_lines[0]["rates"]
                summary["rates_used"]["visionInput"], summary["rates_used"]["visionOutput"] = only["input"], only["output"]
        return summary
    except Exception as e:
        print(f"[pricing] Error computing cost summary: {e}")
        return None


def check_model_price(role: str, deployment: Optional[str], now: Optional[datetime.datetime] = None) -> Optional[str]:
    """Why a deployment cannot be priced today, or None when it has a price (or uses the app-settings rates)."""
    pricing, when = load_model_pricing(), _now(now)
    name = (deployment or "").strip().lower()
    if not name or name in pricing["global"]:
        return None
    windows = pricing["models"].get(name)
    if not windows:
        return f"{role}='{deployment}' has no price in model_pricing.json"
    if not any(w["from"] <= when and (w["until"] is None or when < w["until"]) for w in windows):
        return f"{role}='{deployment}' has no price window covering {when:%Y-%m-%d} in model_pricing.json"
    return None


def model_configuration(now: Optional[datetime.datetime] = None) -> Dict[str, Any]:
    """What the Settings page shows: the configured deployment of every document step, the model behind it and the price
    that applies today. Names and prices only, never an endpoint or a key."""
    pricing, when = load_model_pricing(), _now(now)
    settings = load_pricing_settings()
    global_names = _global_deployments(settings)
    agent = REPORTED_MODELS.get("foundry-agent")
    uses = [("Design Document outline", ORCHESTRATOR_DEPLOYMENT, "llm"),
            ("Design Document image analysis", AZURE_OPENAI_DEPLOYMENT_NAME, "vision"),
            *([("Design Document writer (Foundry agent)", agent, "llm")] if AGENT_ASSISTANT_ID else []),
            ("Design Document appendix and backup writer" if AGENT_ASSISTANT_ID else "Design Document writer and appendix",
             WRITER_DEPLOYMENT, "llm"),
            ("Azure Resources overviews", WRITER_DEPLOYMENT, "llm"),
            ("Microsoft 365 overviews", WRITER_DEPLOYMENT, "llm")]
    settings_rates = {"llm": False, "vision": False}
    models: Dict[str, Dict[str, Any]] = {}
    for purpose, deployment, kind in uses:
        name = (deployment or "").strip()
        entry = models.get(name.lower())
        if entry is None:
            known = pricing["deployments"].get(name.lower(), {})
            window = next((w for w in pricing["models"].get(name.lower(), ())
                           if w["from"] <= when and (w["until"] is None or when < w["until"])), None)
            entry = models[name.lower()] = {
                "deployment": name or None, "model": known.get("model"), "version": known.get("version"),
                "deployment_type": known.get("deployment_type"), "region": known.get("region"),
                "reported_model": REPORTED_MODELS.get(name), "used_for": [],
                "price_source": "settings" if name.lower() in global_names else "model" if window else "none",
                "rates": window["tiers"] if window else None,
                "valid_until": window["until"].strftime("%Y-%m-%d") if window and window["until"] else None}
        entry["used_for"].append(purpose)
        if entry["price_source"] == "settings":
            settings_rates[kind] = True
    service = pricing["content_understanding"]
    return {"models": list(models.values()), "settings_found": settings is not None, "settings_rates": settings_rates, "prices_verified": pricing["verified"],
            "long_context_prompt_tokens": LONG_CONTEXT_PROMPT_TOKENS,
            "content_understanding": {"contextualization_per_1m_tokens": service.get("contextualization_per_1m_tokens"),
                                      "models": service.get("models") or {}},
            "not_priced": ["Web searches by the Design Document writer agent"] if AGENT_ASSISTANT_ID else []}


def warn_about_unpriced_deployments(now: Optional[datetime.datetime] = None) -> List[str]:
    """Print one line per configured LLM deployment that cannot be priced, when the backend starts, so that a model
    switched in .env never loses its cost silently. Returns the warnings (for tests)."""
    warnings: List[str] = []
    try:
        for role, deployment in (("ORCHESTRATOR_DEPLOYMENT", ORCHESTRATOR_DEPLOYMENT), ("WRITER_DEPLOYMENT", WRITER_DEPLOYMENT),
                                 ("AZURE_OPENAI_DEPLOYMENT_NAME", AZURE_OPENAI_DEPLOYMENT_NAME)):
            warning = check_model_price(role, deployment, now)
            if warning:
                warnings.append(warning)
    except Exception as e:
        warnings.append(f"model prices could not be checked ({type(e).__name__})")
    for warning in warnings:
        print(f"[pricing] WARNING: {warning}; the cost of a task using it will not be locked (Microsoft 365 shows Unavailable).")
    return warnings


warn_about_unpriced_deployments()
