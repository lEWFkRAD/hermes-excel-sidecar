"""Hermes Excel sidecar user plugin."""

from __future__ import annotations

import inspect
from functools import partial

from .cli import excel_sidecar_command, register_cli


def register(ctx) -> None:
    """Register the operator-facing Excel sidecar CLI."""
    profile_name = ctx.profile_name
    ctx.register_cli_command(
        name="excel-sidecar",
        help="Install and operate the Hermes Excel sidecar",
        setup_fn=partial(register_cli, profile_name=profile_name),
        handler_fn=excel_sidecar_command,
        description=(
            "Install, validate, inspect, or roll back the local Office.js "
            "task pane and authenticated Hermes bridge."
        ),
    )
    from .adapter import build_excel_adapter, check_excel_requirements
    from .excel_tool import EXCEL_RESPONSE_SCHEMA, excel_response_available, handle_excel_response
    from .excel_policy import excel_terminal_tool_policy

    ctx.register_middleware("llm_request", excel_terminal_tool_policy)

    tool_kwargs = {
        "name": "excel_response",
        "toolset": "hermes-excel-sidecar",
        "schema": EXCEL_RESPONSE_SCHEMA,
        "handler": handle_excel_response,
        "check_fn": excel_response_available,
        "description": "Capture typed Excel actions for direct workbook application.",
        "emoji": "📊",
    }
    try:
        params = inspect.signature(ctx.register_tool).parameters
    except (TypeError, ValueError):
        params = {}
    accepts_var_kw = any(p.kind is inspect.Parameter.VAR_KEYWORD for p in params.values())
    if "always_visible" in params or accepts_var_kw:
        tool_kwargs["always_visible"] = True
    if "default_platforms" in params:
        tool_kwargs["default_platforms"] = ("excel",)
    ctx.register_tool(**tool_kwargs)

    ctx.register_platform(
        name="excel",
        label="Microsoft Excel",
        adapter_factory=partial(build_excel_adapter, profile_name=profile_name),
        check_fn=partial(check_excel_requirements, profile_name=profile_name),
        allowed_users_env="HERMES_EXCEL_ALLOWED_USERS",
        allow_all_env="HERMES_EXCEL_ALLOW_ALL_USERS",
        max_message_length=8000,
        pii_safe=False,
        emoji="📊",
    )
