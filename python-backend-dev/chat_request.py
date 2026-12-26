"""
chat_request.py - the request body and response handling shared by the direct Chat Completions calls.

Two request formats are supported and the setting decides between them, never the deployment name:

* No reasoning effort configured (the default): the request the application has always sent, unchanged
  (temperature and max_tokens). This is the format GPT-4.1 and GPT-4o use.
* A reasoning effort configured: the format GPT-5.6 requires. max_tokens and temperature are rejected by those models
  (HTTP 400), so max_completion_tokens and reasoning_effort are sent instead and temperature is left out.

Optional settings, both unset by default (the existing deployment variables still choose the model):

    ORCHESTRATOR_REASONING_EFFORT  Design Document outline (ORCHESTRATOR_DEPLOYMENT)
    WRITER_REASONING_EFFORT        Microsoft 365 and Azure overviews, Design Document writer fallback and appendix
                                   (WRITER_DEPLOYMENT)
    VISION_REASONING_EFFORT        Design Document image analysis (AZURE_OPENAI_DEPLOYMENT_NAME). It has its own setting
                                   so that a GPT-4o vision deployment keeps the existing request while the other stages
                                   use GPT-5.6.

Allowed values: none, low, medium, high, xhigh. Only "none" is the intended GPT-5.6 value for these short document
tasks; "low" has been confirmed to be accepted. The Foundry writer agent is not a Chat Completions request: its model and
reasoning effort are part of the agent version in Foundry, and only its usage is read here (responses_result).
"""
import json
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

ORCHESTRATOR_EFFORT_SETTING = "ORCHESTRATOR_REASONING_EFFORT"
WRITER_EFFORT_SETTING = "WRITER_REASONING_EFFORT"
VISION_EFFORT_SETTING = "VISION_REASONING_EFFORT"

# Reasoning tokens are counted inside max_completion_tokens together with the visible text, so each effort adds headroom
# to the visible-text limit the application already uses. "none" adds nothing: no reasoning tokens are produced.
REASONING_HEADROOM = {"none": 0, "low": 2000, "medium": 4000, "high": 8000, "xhigh": 16000}


class ReasoningSettingError(ValueError):
    """A reasoning effort setting holds a value that is not allowed. Nothing is sent."""


def reasoning_effort(setting: str) -> Optional[str]:
    """The configured effort, or None for the existing request format. An invalid value is an error, never ignored:
    ignoring it would send the existing parameters to a model that rejects them and hide the actual cause."""
    raw = (os.getenv(setting) or "").strip().lower()
    if not raw:
        return None
    if raw not in REASONING_HEADROOM:
        raise ReasoningSettingError(f"{setting} must be empty or one of {', '.join(REASONING_HEADROOM)}; "
                                    f"it is set to an unsupported value")
    return raw


def chat_body(model: str, messages: List[Dict[str, Any]], *, max_tokens: int, temperature: float,
              effort: Optional[str] = None, response_format: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """The Chat Completions request body. max_tokens and temperature are the application's existing values."""
    body: Dict[str, Any] = {"model": model, "messages": messages}
    if response_format is not None:
        body["response_format"] = response_format
    if effort is None:
        body["temperature"] = temperature
        body["max_tokens"] = max_tokens
    else:
        body["max_completion_tokens"] = max_tokens + REASONING_HEADROOM[effort]
        body["reasoning_effort"] = effort
    return body


@dataclass(frozen=True)
class ChatResult:
    """What one response contains. text is None when there is nothing the application may use."""
    text: Optional[str]
    finish_reason: Optional[str]
    truncated: bool
    prompt_tokens: int
    completion_tokens: int
    cached_tokens: int
    cache_write_tokens: int
    reasoning_tokens: int
    model: Optional[str] = None  # the model the provider says answered, for example gpt-5.6-terra-2026-07-09


def _count(source: Any, key: str) -> int:
    value = source.get(key) if isinstance(source, dict) else None
    return value if type(value) is int and value >= 0 else 0


def chat_result(payload: Any, effort: Optional[str] = None) -> ChatResult:
    """Read one response body. prompt_tokens and completion_tokens are the provider's own counts: cached and cache-write
    tokens are inside prompt_tokens and reasoning tokens are inside completion_tokens, so the existing accumulation of
    those two counts stays complete.

    A response cut off by the token limit is never usable when a reasoning effort is configured (such a response is
    normally empty, and a partial one must not become document text). With the existing request format the text is kept
    exactly as before."""
    payload = payload if isinstance(payload, dict) else {}
    usage = payload.get("usage") if isinstance(payload.get("usage"), dict) else {}
    prompt_details = usage.get("prompt_tokens_details")
    completion_details = usage.get("completion_tokens_details")
    text, finish = None, None
    try:
        choice = payload["choices"][0]
        finish = choice.get("finish_reason")
        content = choice["message"]["content"]
        text = content if isinstance(content, str) else None
    except (KeyError, IndexError, TypeError, AttributeError):
        pass
    finish = finish if isinstance(finish, str) and len(finish) <= 32 else None
    truncated = finish == "length"
    if truncated and effort is not None:
        text = None
    return ChatResult(text=text, finish_reason=finish, truncated=truncated,
                      prompt_tokens=_count(usage, "prompt_tokens"), completion_tokens=_count(usage, "completion_tokens"),
                      cached_tokens=_count(prompt_details, "cached_tokens"),
                      cache_write_tokens=_count(prompt_details, "cache_write_tokens"),
                      reasoning_tokens=_count(completion_details, "reasoning_tokens"), model=response_model(payload))


def _field(source: Any, name: str) -> Any:
    return source.get(name) if isinstance(source, dict) else getattr(source, name, None)


def responses_result(response: Any) -> ChatResult:
    """Read one Foundry agent (Responses API) response. Its usage has the same meaning as the Chat Completions usage:
    input_tokens includes the cached and cache-write tokens, output_tokens includes the reasoning tokens. Only the counts
    are read; the text is not interpreted here (the caller keeps using response.output_text exactly as before)."""
    usage = _field(response, "usage")
    inputs, outputs = _field(usage, "input_tokens_details"), _field(usage, "output_tokens_details")

    def count(source: Any, name: str) -> int:
        value = _field(source, name)
        return value if type(value) is int and value >= 0 else 0

    status = _field(response, "status")
    status = status if isinstance(status, str) and len(status) <= 32 else None
    return ChatResult(text=None, finish_reason=status, truncated=status == "incomplete",
                      prompt_tokens=count(usage, "input_tokens"), completion_tokens=count(usage, "output_tokens"),
                      cached_tokens=count(inputs, "cached_tokens"), cache_write_tokens=count(inputs, "cache_write_tokens"),
                      reasoning_tokens=count(outputs, "reasoning_tokens"))


_SAFE_MODEL = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}")


def response_model(response: Any) -> Optional[str]:
    """The model that produced a Responses API reply, as the provider reports it (a deployment name such as
    gpt-5.6-terra), or None when it is missing or not a plain model name."""
    model = _field(response, "model")
    return model.strip() if isinstance(model, str) and _SAFE_MODEL.fullmatch(model.strip()) else None


def web_search_calls(response: Any) -> int:
    """How many web searches a Foundry agent reply reports. Counted only: no confirmed price per call is available."""
    output = _field(response, "output")
    return sum(1 for item in output if _field(item, "type") == "web_search_call") if isinstance(output, list) else 0


def response_effort(response: Any) -> Optional[str]:
    """The reasoning effort a Responses API reply reports, for the log only."""
    effort = _field(_field(response, "reasoning"), "effort")
    return effort if isinstance(effort, str) and effort in REASONING_HEADROOM else None


def exception_summary(error: BaseException) -> str:
    """The exception type, HTTP status and a recognised error code of an SDK failure, for the log. The exception text is
    never used: a provider's message can echo the request."""
    status = getattr(error, "status_code", None)
    code = getattr(error, "code", None)
    code = str(code).strip().lower() if isinstance(code, (str, int)) else None
    detail = ", ".join(part for part in (
        f"HTTP {status}" if type(status) is int and 100 <= status <= 599 else "",
        f"code={code if code in KNOWN_ERROR_CODES else 'unrecognised'}" if code else "") if part)
    return type(error).__name__ + (f" ({detail})" if detail else "")


def log_result(stage: str, model: str, effort: Optional[str], result: ChatResult) -> None:
    """One log line per response: counts and reasons only, never prompts, text or credentials."""
    note = " TRUNCATED (token limit reached)" if result.truncated else ""
    if isinstance(result.model, str):
        REPORTED_MODELS[model.strip()] = result.model
    print(f"[llm] {stage}: model={model} effort={effort or 'n/a'} prompt={result.prompt_tokens} "
          f"completion={result.completion_tokens} cached={result.cached_tokens} cache_write={result.cache_write_tokens} "
          f"reasoning={result.reasoning_tokens} finish={result.finish_reason}{note}")


# Recognised provider error codes. Anything else is reported as "unrecognised": the provider's message text is never logged.
KNOWN_ERROR_CODES = frozenset({
    "unsupported_parameter", "unsupported_value", "invalid_value", "invalid_request_error", "missing_required_parameter",
    "string_above_max_length", "context_length_exceeded", "max_tokens_exceeded", "content_filter", "responsibleaipolicyviolation",
    "rate_limit_exceeded", "429", "ratelimitexceeded", "tokens_per_minute_exceeded", "deploymentnotfound", "model_not_found",
    "resource_not_found", "invalid_api_key", "accessdenied", "unauthorized", "authenticationerror", "permissiondenied",
    "invalid_model", "internal_server_error", "service_unavailable", "timeout", "server_error", "bad_request",
})
_SAFE_PARAM = re.compile(r"[A-Za-z0-9_]+(?:\[[0-9]+\])?(?:\.[A-Za-z0-9_]+(?:\[[0-9]+\])?){0,4}")


def error_summary(response: Any) -> str:
    """HTTP status, a recognised error code and the parameter name, for the log. The provider's message, which could echo
    request content, is never read into the log, and neither are headers or the request."""
    status = getattr(response, "status_code", "?")
    status = status if type(status) is int and 100 <= status <= 599 else "?"
    code = param = None
    try:
        error = response.json().get("error")
        if isinstance(error, dict):
            raw_code, raw_param = error.get("code"), error.get("param")
            if isinstance(raw_code, (str, int)):
                code = str(raw_code).strip().lower()
                code = code if code in KNOWN_ERROR_CODES else "unrecognised"
            if isinstance(raw_param, str) and len(raw_param) <= 64 and _SAFE_PARAM.fullmatch(raw_param):
                param = raw_param
    except Exception:
        pass
    detail = ", ".join(part for part in (f"code={code}" if code else "", f"param={param}" if param else "") if part)
    return f"HTTP {status}" + (f" ({detail})" if detail else "")


# --- Usage by deployment, for model-specific cost locking (pricing.py reads these) --------------------------------------
# A request whose prompt exceeds this many tokens is billed in the long-context tier for the whole request.
LONG_CONTEXT_PROMPT_TOKENS = 272_000
_BUCKET_FIELDS = ("requests", "prompt_tokens", "cached_tokens", "cache_write_tokens", "completion_tokens", "reasoning_tokens")
# Image analysis is priced with the vision rates, so its usage is recorded under its own key: "vision:<deployment>".
VISION_USAGE_PREFIX = "vision:"


def vision_usage_key(deployment: str) -> str:
    return f"{VISION_USAGE_PREFIX}{deployment.strip()}"


# The model each deployment reported in its latest response, for the Settings page. Empty after a restart.
REPORTED_MODELS: Dict[str, str] = {}
_expected_models: Dict[str, str] = {}


def _expected_model(deployment: str) -> Optional[str]:
    """The model model_pricing.json lists for a deployment, or None when it is not listed there."""
    if not _expected_models:
        try:
            raw = json.loads(Path(__file__).with_name("model_pricing.json").read_text(encoding="utf-8"))
            _expected_models.update({name.lower(): str(entry["model"]) for name, entry in raw["deployments"].items()})
        except Exception:
            _expected_models[""] = ""
    return _expected_models.get(deployment.strip().removeprefix(VISION_USAGE_PREFIX).lower())


def usage_name(deployment: str, result: ChatResult) -> str:
    """The name usage is recorded under. A deployment name does not prove which model runs behind it: when the response
    reports another model than the one its prices were confirmed for, the usage gets a name that has no price."""
    name, expected = deployment.strip(), _expected_model(deployment)
    reported = getattr(result, "model", None)
    if not expected or not isinstance(reported, str) or reported.lower() == name.lower():
        return name
    return name if re.fullmatch(re.escape(expected) + r"(-\d.*)?", reported, re.IGNORECASE) else f"{name} answering as {reported}"


def usage_buckets(deployment: str, result: ChatResult) -> Dict[str, Dict[str, int]]:
    """One response as a usage record keyed by deployment (and the long tier). Empty when the provider reported no usage.
    prompt_tokens includes cached and cache-write tokens; completion_tokens includes reasoning tokens: nothing is counted
    twice, and pricing separates them."""
    if not (result.prompt_tokens or result.completion_tokens):
        return {}
    name = usage_name(deployment, result)
    key = f"{name}|long" if result.prompt_tokens > LONG_CONTEXT_PROMPT_TOKENS else name
    return {key: {"requests": 1, "prompt_tokens": result.prompt_tokens, "cached_tokens": result.cached_tokens,
                  "cache_write_tokens": result.cache_write_tokens, "completion_tokens": result.completion_tokens,
                  "reasoning_tokens": result.reasoning_tokens}}


def merge_usage_buckets(*parts: Optional[Dict[str, Dict[str, int]]]) -> Dict[str, Dict[str, int]]:
    merged: Dict[str, Dict[str, int]] = {}
    for part in parts:
        for key, bucket in (part or {}).items():
            target = merged.setdefault(key, {name: 0 for name in _BUCKET_FIELDS})
            for name in _BUCKET_FIELDS:
                target[name] += bucket.get(name, 0)
    return merged


def add_llm_usage(metrics: Dict[str, Any], deployment: str, result: ChatResult) -> None:
    """Add one response to metrics["llm_usage"]. The existing llm_tokens_prompt / llm_tokens_completion totals are kept
    by the callers as before."""
    metrics["llm_usage"] = merge_usage_buckets(metrics.get("llm_usage"), usage_buckets(deployment, result))
