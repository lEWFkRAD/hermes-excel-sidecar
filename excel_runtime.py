"""Request correlation for the Excel platform and capture-only response tool."""

from __future__ import annotations

import asyncio
from contextvars import ContextVar
import threading
from dataclasses import dataclass
from typing import Any


@dataclass
class PendingExcelRequest:
    request_id: str
    workbook_id: str
    conversation_id: str
    round: int
    loop: asyncio.AbstractEventLoop
    proposal: asyncio.Future
    final_message: asyncio.Future
    proposal_captured: bool = False
    final_captured: bool = False
    protocol_error: str = ""
    sheet_names: tuple[str, ...] = ()


_pending: dict[str, PendingExcelRequest] = {}
_active_workbooks: dict[str, str] = {}
# Live streaming-draft text per request, for the task pane's activity poller.
# Written by the adapter's send_draft, read by its /activity endpoint, dropped
# on close_request. Presentation-only: never persisted, never part of history.
_activity: dict[str, dict[str, Any]] = {}
_lock = threading.RLock()

# Gateway executor workers propagate ContextVars, preserving per-request ownership.
active_request_id: ContextVar[str] = ContextVar("excel_active_request_id", default="")

def get_active_request() -> PendingExcelRequest | None:
    return get_request(active_request_id.get())


def active_proposal_captured() -> bool:
    item = get_active_request()
    return item is not None and item.proposal_captured


def active_request_is_over() -> bool:
    """True in work that outlives its Excel request, such as Hermes's background review."""
    request_id = active_request_id.get()
    return bool(request_id) and get_request(request_id) is None


def _set_future(item: PendingExcelRequest, future: asyncio.Future, value: Any) -> None:
    try:
        same_loop = asyncio.get_running_loop() is item.loop
    except RuntimeError:
        same_loop = False
    if same_loop:
        future.set_result(value)
    else:
        item.loop.call_soon_threadsafe(future.set_result, value)


def open_request(*, request_id: str, workbook_id: str, conversation_id: str, round: int,
                 sheet_names: tuple[str, ...] = ()) -> PendingExcelRequest:
    loop = asyncio.get_running_loop()
    with _lock:
        if request_id in _pending:
            raise ValueError("duplicate request_id")
        if workbook_id in _active_workbooks:
            raise RuntimeError("workbook already has an active request")
        item = PendingExcelRequest(
            request_id=request_id,
            workbook_id=workbook_id,
            conversation_id=conversation_id,
            round=round,
            loop=loop,
            proposal=loop.create_future(),
            final_message=loop.create_future(),
            sheet_names=sheet_names,
        )
        _pending[request_id] = item
        _active_workbooks[workbook_id] = request_id
        return item


def get_request(request_id: str) -> PendingExcelRequest | None:
    with _lock:
        return _pending.get(request_id)


def capture_proposal(args: dict[str, Any]) -> bool:
    """Keep the first valid proposal of a request. False for a repeat, which changes nothing.

    Some models call the tool again although the next request forbids it. The first proposal
    is complete and checked, so a repeat neither replaces it nor makes the request fail.
    """
    request_id = str(args.get("request_id") or "")
    with _lock:
        item = _pending.get(request_id)
        if item is None:
            raise ValueError("unknown or expired request_id")
        if item.proposal_captured:
            return False
        if str(args.get("workbook_id") or "") != item.workbook_id:
            item.protocol_error = "workbook_id mismatch"
            raise ValueError("workbook_id mismatch")
        if str(args.get("conversation_id") or "") != item.conversation_id:
            item.protocol_error = "conversation_id mismatch"
            raise ValueError("conversation_id mismatch")
        if int(args.get("round", -1)) != item.round:
            item.protocol_error = "round mismatch"
            raise ValueError("round mismatch")
        if item.final_captured:
            item.protocol_error = "proposal arrived after final delivery"
            raise ValueError("proposal arrived after final delivery")
        item.proposal_captured = True
    _set_future(item, item.proposal, args)
    return True


def capture_final(request_id: str, message: str) -> bool:
    with _lock:
        item = _pending.get(request_id)
        if item is None or item.final_captured or not item.proposal_captured:
            return False
        item.final_captured = True
    _set_future(item, item.final_message, str(message))
    return True


def capture_final_for_conversation(conversation_id: str, message: str) -> bool:
    with _lock:
        matches = [item.request_id for item in _pending.values()
                   if item.conversation_id == conversation_id]
    return len(matches) == 1 and capture_final(matches[0], message)


def record_activity_for_conversation(conversation_id: str, text: str) -> bool:
    """Store the latest streaming-draft text for the conversation's active request."""
    with _lock:
        matches = [item.request_id for item in _pending.values()
                   if item.conversation_id == conversation_id]
        if len(matches) != 1:
            return False
        entry = _activity.setdefault(matches[0], {"seq": 0})
        entry["text"] = str(text)[-4000:]
        entry["seq"] = int(entry["seq"]) + 1
    return True


def get_activity(request_id: str) -> dict[str, Any] | None:
    with _lock:
        entry = _activity.get(request_id)
        return dict(entry) if entry else None


def close_request(request_id: str) -> None:
    with _lock:
        item = _pending.pop(request_id, None)
        _activity.pop(request_id, None)
        if item and _active_workbooks.get(item.workbook_id) == request_id:
            _active_workbooks.pop(item.workbook_id, None)
    if item:
        for future in (item.proposal, item.final_message):
            if not future.done():
                item.loop.call_soon_threadsafe(future.cancel)
