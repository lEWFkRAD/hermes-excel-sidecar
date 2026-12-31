"""Provider-boundary policy for the Excel terminal response tool."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from .excel_runtime import active_request_is_over, get_active_request
from .excel_tool import EXCEL_RESPONSE_SCHEMA

RESPONSE_TOOL = "excel_response"
# Hermes keeps plugin tools out of the request and reaches them through this one
# (its tool search). It takes {"calls": [{"name": ..., "arguments": {...}}]}.
BRIDGE_TOOL = "tool_call"


def _tool_name(tool: Any) -> str:
    if not isinstance(tool, dict):
        return ""
    function = tool.get("function")
    if isinstance(function, dict):
        return str(function.get("name") or "")
    return str(tool.get("name") or "")


def _show_response_tool(tools: list[Any]) -> None:
    """Describe the bridge tool as what it is for here: one excel_response call.

    The model cannot see excel_response behind the bridge, and it must not have to search
    for it. Hermes still checks and runs the call itself, exactly as it would otherwise.
    """
    parameters = {
        "type": "object",
        "additionalProperties": False,
        "properties": {"calls": {
            "type": "array", "minItems": 1, "maxItems": 1,
            "items": {
                "type": "object",
                "additionalProperties": False,
                "properties": {"name": {"type": "string", "enum": [RESPONSE_TOOL]},
                               "arguments": EXCEL_RESPONSE_SCHEMA["parameters"]},
                "required": ["name", "arguments"],
            },
        }},
        "required": ["calls"],
    }
    description = f"Calls {RESPONSE_TOOL}. {EXCEL_RESPONSE_SCHEMA['description']}"
    for tool in tools:
        if _tool_name(tool) != BRIDGE_TOOL:
            continue
        spec = tool["function"] if isinstance(tool.get("function"), dict) else tool
        spec["description"] = description
        spec["input_schema" if "input_schema" in spec else "parameters"] = deepcopy(parameters)


def excel_terminal_tool_policy(*, request: dict[str, Any], platform: Any = "",
                               api_call_count: int = 0, model: Any = "",
                               provider: Any = "", api_mode: Any = "", **_: Any) -> dict[str, Any] | None:
    """Force one typed Excel response, then reserve the next call for prose."""
    platform_name = str(getattr(platform, "value", platform) or "").lower()
    if platform_name != "excel" or active_request_is_over():
        return None

    anthropic = str(api_mode or "") == "anthropic_messages"

    def named_choice(name: str) -> dict[str, Any]:
        if anthropic:
            # That API refuses a forced tool while the model thinks.
            thinking = request.get("thinking")
            if isinstance(thinking, dict) and thinking.get("type") != "disabled":
                return {"type": "auto"}
            return {"type": "tool", "name": name}
        if str(api_mode or "") in {"codex_responses", "responses"} or "input" in request:
            return {"type": "function", "name": name}
        return {"type": "function", "function": {"name": name}}

    rewritten = deepcopy(request)
    tools = rewritten.get("tools")
    names = [_tool_name(item) for item in tools] if isinstance(tools, list) else []
    response_tool = RESPONSE_TOOL if RESPONSE_TOOL in names else BRIDGE_TOOL
    if response_tool not in names:
        # The middleware framework currently swallows callback exceptions.
        # An impossible named choice makes the provider fail closed instead
        # of silently producing prose without the typed terminal channel.
        rewritten["tool_choice"] = ({"type": "tool", "name": "__excel_response_unavailable__"} if anthropic
                                    else named_choice("__excel_response_unavailable__"))
        return {"request": rewritten, "source": "hermes-excel-sidecar",
                "reason": "excel_response tool missing; fail closed"}

    if response_tool == BRIDGE_TOOL:
        _show_response_tool(tools)

    pending = get_active_request()
    # Validation errors do not capture a proposal. Permit a bounded correction
    # instead of forcing prose after the first failed tool call. Success still
    # seals the request immediately; correlation errors remain fail-closed.
    force_proposal = (not pending.proposal_captured and not pending.protocol_error
                      and int(api_call_count or 0) <= 3) if pending else int(api_call_count or 0) == 1
    if force_proposal:
        model_name = str(model or request.get("model") or "").lower()
        provider_name = str(provider or "").lower()
        if provider_name == "nous" and model_name.startswith("qwen/"):
            # Nous-hosted Qwen 3.8 accepts tools and reliably follows the
            # terminal-tool instruction, but its upstream rejects both the
            # named-function object and "required" tool_choice forms with
            # HTTP 400.  "auto" preserves typed proposals; the adapter still
            # fails closed if the model returns prose before excel_response.
            rewritten["tool_choice"] = "auto"
        else:
            rewritten["tool_choice"] = named_choice(response_tool)
    else:
        rewritten["tool_choice"] = {"type": "none"} if anthropic else "none"
    return {"request": rewritten, "source": "hermes-excel-sidecar",
            "reason": "enforce one typed Excel proposal before final prose"}
