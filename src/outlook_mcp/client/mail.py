"""Mail COM operations."""

from __future__ import annotations

import logging
import ntpath
import os
import re
import secrets
import sys
import threading
import time
from collections import OrderedDict
from dataclasses import dataclass
from typing import Any

from outlook_mcp.client.folders import _safe_get, get_item_by_id, resolve_folder
from outlook_mcp.constants import (
    DEFAULT_FOLDER_MAP,
    IMPORTANCE_MAP,
    OL_CLASS_MAIL,
    OL_CLASS_MEETING_REQUEST,
    OL_FORMAT_HTML,
    OL_FORMAT_PLAIN,
    OL_IMPORTANCE_NORMAL,
    OL_MAIL_ITEM,
)
from outlook_mcp.errors import OutlookError
from outlook_mcp.utils.formatting import from_iso, to_iso, truncate
from outlook_mcp.utils.paths import validate_attachment_path, validate_output_dir
from outlook_mcp.utils.safety import safe_dasl

WINDOWS_RESERVED_DEVICE_NAMES = {"CON", "PRN", "AUX", "NUL", "CLOCK$"} | {
    f"COM{i}" for i in range(1, 10)
} | {f"LPT{i}" for i in range(1, 10)}

# PR_SENDER_SMTP_ADDRESS — unlike urn:schemas:httpmail:fromemail, this
# holds the real SMTP address even for Exchange senders (whose fromemail
# is an EX:/O=... distinguished name).
SMTP_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"
logger = logging.getLogger("outlook_mcp.client.mail")

_SEARCH_SCOPES = frozenset({"subject_body", "subject", "from", "dasl"})
_MAX_KEYWORD_QUERY_CHARS = 512
_MAX_KEYWORD_TERMS = 16
_MAX_DISTINCT_KEYWORD_TERMS = 8
_MAX_DASL_QUERY_CHARS = 4096


def _normalize_search_request(query: str, scope: str) -> tuple[str, str]:
    """Validate a search before any Outlook COM work is started."""
    normalized_scope = str(scope).strip().lower()
    if normalized_scope not in _SEARCH_SCOPES:
        raise OutlookError(
            "Unsupported mail-search scope. Use subject_body, subject, from, or dasl."
        )
    normalized_query = str(query).strip()
    if not normalized_query:
        raise OutlookError("Mail-search query must not be empty.")
    max_chars = (
        _MAX_DASL_QUERY_CHARS
        if normalized_scope == "dasl"
        else _MAX_KEYWORD_QUERY_CHARS
    )
    if len(normalized_query) > max_chars:
        raise OutlookError(
            f"Mail-search query is too long for {normalized_scope} scope "
            f"(maximum {max_chars} characters)."
        )
    if normalized_scope != "dasl":
        words = normalized_query.split()
        if len(words) > _MAX_KEYWORD_TERMS:
            raise OutlookError(
                f"Keyword mail search accepts at most {_MAX_KEYWORD_TERMS} terms."
            )
        if len({word.lower() for word in words}) > _MAX_DISTINCT_KEYWORD_TERMS:
            raise OutlookError(
                "Keyword mail search accepts at most 8 distinct terms."
            )
    return normalized_query, normalized_scope


def _normalize_folder_spec(folder: str | None) -> str:
    """Validate one folder path before resolving it through Outlook COM."""
    cleaned = str(folder or "inbox").strip()
    if not cleaned:
        raise OutlookError("Mail-search folder must not be empty.")
    if len(cleaned) > 512:
        raise OutlookError("Mail-search folder path has a maximum 512 characters.")
    return cleaned


def _normalize_folder_specs(folders: list[str]) -> tuple[list[str], list[str]]:
    """Normalize folder aliases and reject duplicate/empty COM work."""
    cleaned = [_normalize_folder_spec(folder) for folder in folders]
    if not cleaned:
        raise OutlookError("At least one non-empty folder is required.")
    normalized = []
    for folder in cleaned:
        canonical = folder.replace("\\", "/").strip().strip("/").lower()
        # Well-known aliases such as deleted/trash and junk/spam resolve to
        # the same COM folder. Canonicalize them by Outlook folder enum so a
        # multi-search cannot enqueue duplicate work through different names.
        if "/" not in canonical and canonical in DEFAULT_FOLDER_MAP:
            canonical = f"default:{DEFAULT_FOLDER_MAP[canonical]}"
        normalized.append(canonical)
    if len(normalized) > 4:
        raise OutlookError("Multi-folder search accepts at most 4 normalized folders.")
    if len(set(normalized)) != len(normalized):
        raise OutlookError("Duplicate folder inputs are not allowed after normalization.")
    return normalized, cleaned


@dataclass(frozen=True)
class SearchAnchor:
    word: str
    count: int | None


def _search_restrict_expression(word: str, scope: str, *, indexed: bool = True) -> str:
    esc = safe_dasl(word)
    operator = f"ci_phrasematch '{esc}'" if indexed else f"LIKE '%{esc}%'"
    if scope == "subject":
        return f'@SQL="urn:schemas:httpmail:subject" {operator}'
    if scope == "from":
        # Sender properties are not consistently content-indexed, especially
        # Exchange distinguished names, so retain the reliable LIKE filter.
        return (
            f'@SQL=("urn:schemas:httpmail:fromemail" LIKE \'%{esc}%\' OR '
            f'"urn:schemas:httpmail:fromname" LIKE \'%{esc}%\' OR '
            f'"{SMTP_PROPTAG}" LIKE \'%{esc}%\')'
        )
    return (
        f'@SQL=("urn:schemas:httpmail:subject" {operator} OR '
        f'"urn:schemas:httpmail:textdescription" {operator})'
    )


def _normalize_filter_values(
    values: list[str] | None,
    *,
    field_name: str,
    max_items: int = 8,
    max_chars: int = 256,
) -> tuple[str, ...]:
    """Validate one structured-filter value list before any COM work."""
    if values is None:
        return ()
    cleaned = [str(value).strip() for value in values]
    if not cleaned:
        raise OutlookError(
            f"Structured filter '{field_name}' must contain at least one value."
        )
    for value in cleaned:
        if not value:
            raise OutlookError(
                f"Structured filter '{field_name}' must not contain blank values."
            )
        if len(value) > max_chars:
            raise OutlookError(
                f"Structured filter '{field_name}' value exceeds {max_chars} characters."
            )
    if len(cleaned) > max_items:
        raise OutlookError(
            f"Structured filter '{field_name}' accepts at most {max_items} values."
        )
    return tuple(cleaned)


def _structured_filter_groups(
    *,
    sender: str | None,
    content_terms: list[str] | None,
    subject_terms: list[str] | None,
    body_terms: list[str] | None,
) -> dict[str, tuple[str, ...]]:
    """Normalize all structured filter lists; at least one group is required."""
    def _clean(values: list[str] | None) -> list[str] | None:
        return values if values else None

    groups = {
        "sender": ((sender.strip(),) if sender and sender.strip() else ()),
        "content": _normalize_filter_values(_clean(content_terms), field_name="content_terms"),
        "subject": _normalize_filter_values(_clean(subject_terms), field_name="subject_terms"),
        "body": _normalize_filter_values(_clean(body_terms), field_name="body_terms"),
    }
    if not any(groups.values()):
        raise OutlookError(
            "At least one of sender, content_terms, subject_terms, or "
            "body_terms must be provided."
        )
    return groups


def _sender_dasl_clause(value: str) -> str:
    esc = safe_dasl(value)
    # Sender properties are not consistently content-indexed (Exchange
    # distinguished names), so always use LIKE like the legacy 'from' scope.
    return (
        f'("urn:schemas:httpmail:fromemail" LIKE \'%{esc}%\' OR '
        f'"urn:schemas:httpmail:fromname" LIKE \'%{esc}%\' OR '
        f'"{SMTP_PROPTAG}" LIKE \'%{esc}%\')'
    )


def _term_dasl_clause(urn: str, value: str, *, indexed: bool) -> str:
    operator = (
        f"ci_phrasematch '{safe_dasl(value)}'"
        if indexed
        else f"LIKE '%{safe_dasl(value)}%'"
    )
    return f'"{urn}" {operator}'


def _build_structured_mail_dasl(
    *,
    sender: str | None,
    content_terms: tuple[str, ...],
    subject_terms: tuple[str, ...],
    body_terms: tuple[str, ...],
    indexed: bool,
) -> str:
    """Compile normalized structured filters into one safe DASL restriction.

    Groups combine with AND; values within a group are each required. The
    content group matches a term in subject OR plain-text body.
    """
    clauses: list[str] = []
    if sender:
        clauses.append(_sender_dasl_clause(sender))
    if content_terms:
        per_term = [
            "("
            + " OR ".join(
                [
                    _term_dasl_clause("urn:schemas:httpmail:subject", term, indexed=indexed),
                    _term_dasl_clause(
                        "urn:schemas:httpmail:textdescription", term, indexed=indexed
                    ),
                ]
            )
            + ")"
            for term in content_terms
        ]
        clauses.append("(" + " AND ".join(per_term) + ")")
    if subject_terms:
        per_term = [
            _term_dasl_clause("urn:schemas:httpmail:subject", term, indexed=indexed)
            for term in subject_terms
        ]
        clauses.append("(" + " AND ".join(per_term) + ")")
    if body_terms:
        per_term = [
            _term_dasl_clause("urn:schemas:httpmail:textdescription", term, indexed=indexed)
            for term in body_terms
        ]
        clauses.append("(" + " AND ".join(per_term) + ")")
    if not clauses:
        raise OutlookError(
            "At least one of sender, content_terms, subject_terms, or "
            "body_terms must be provided."
        )
    if len(clauses) == 1:
        return "@SQL=" + clauses[0]
    return "@SQL=(" + " AND ".join(clauses) + ")"


def _structured_search_fingerprint(
    *,
    folders: list[str],
    sender: str | None,
    content_terms: list[str] | None,
    subject_terms: list[str] | None,
    body_terms: list[str] | None,
    since: str | None,
    until: str | None,
    limit: int,
    candidate_page_size: int,
) -> dict[str, Any]:
    """Deterministic request identity for structured search continuations."""
    groups = _structured_filter_groups(
        sender=sender,
        content_terms=content_terms,
        subject_terms=subject_terms,
        body_terms=body_terms,
    )
    normalized_folders, _ = _normalize_folder_specs(folders)
    return {
        "kind": "structured",
        "folders": sorted(normalized_folders),
        "sender": sorted(word.lower() for word in groups["sender"]),
        "content": sorted(word.lower() for word in groups["content"]),
        "subject": sorted(word.lower() for word in groups["subject"]),
        "body": sorted(word.lower() for word in groups["body"]),
        "since": to_iso(from_iso(since)),
        "until": to_iso(from_iso(until)),
        "limit": limit,
        "candidate_page_size": candidate_page_size,
    }


def choose_rarest_anchor(items: Any, words: list[str], scope: str) -> SearchAnchor:
    """Choose a selective anchor without issuing extra Outlook Count queries.

    Outlook ``RestrictedItems.Count`` can itself scan a large folder and freeze
    the UI.  Prefer document-like tokens (punctuated identifiers), then short
    mixed alpha/numeric location codes such as ``DC4``, and otherwise retain
    the longest-word fallback. Candidate paging bounds any imperfect choice.
    """
    del items, scope  # Kept in the signature for compatibility and testing.
    distinct = list(dict.fromkeys(words))
    punctuated = [
        word for word in distinct if any(not char.isalnum() for char in word)
    ]
    if punctuated:
        word = max(
            punctuated,
            key=lambda value: (
                sum(not char.isalnum() for char in value),
                len(value),
            ),
        )
        return SearchAnchor(word, None)
    mixed_codes = [
        word
        for word in distinct
        if len(word) >= 3
        and any(char.isalpha() for char in word)
        and any(char.isdigit() for char in word)
    ]
    if mixed_codes:
        return SearchAnchor(min(mixed_codes, key=len), None)
    numeric = [word for word in distinct if len(word) >= 3 and word.isdigit()]
    if numeric:
        return SearchAnchor(max(numeric, key=len), None)
    return SearchAnchor(max(distinct, key=len), None)


def split_search_words(query: str) -> tuple[str, list[str]]:
    """Split a search query into (anchor, remaining_words), lowercased.

    The anchor is the longest word — the most selective term to push
    down into the DASL Restrict. The remaining words are verified in
    Python per item, because DASL can't reliably AND two LIKEs on the
    same property (verified live: it returns zero rows).
    """
    words = [w.lower() for w in query.split() if w]
    if not words:
        return query.lower(), []
    anchor = max(words, key=len)
    remaining = list(words)
    remaining.remove(anchor)
    return anchor, remaining


def _search_haystack(item: Any, scope: str) -> str:
    if scope == "subject":
        fields = ("Subject",)
    elif scope == "from":
        fields = ("SenderName", "SenderEmailAddress")
    else:  # subject_body
        fields = ("Subject", "Body")
    return " ".join(str(_safe_get(item, f, "") or "") for f in fields).lower()


def _continuation_fingerprint(
    folder: str | None,
    query: str,
    scope: str,
    since: str | None,
    until: str | None,
    limit: int,
    candidate_page_size: int,
) -> dict[str, Any]:
    normalized_scope = scope.lower()
    return {
        "folder": (folder or "inbox").replace("\\", "/").strip("/").lower(),
        "query": query if normalized_scope == "dasl" else " ".join(query.lower().split()),
        "scope": normalized_scope,
        "since": to_iso(from_iso(since)),
        "until": to_iso(from_iso(until)),
        "limit": limit,
        "candidate_page_size": candidate_page_size,
    }


class _CursorStore:
    """Process-local bounded cursor storage; public tokens are random opaque IDs."""

    def __init__(
        self,
        *,
        max_entries: int = 128,
        ttl_seconds: float = 900,
        max_state_bytes: int = 2 * 1024 * 1024,
    ):
        self.max_entries = max_entries
        self.ttl_seconds = ttl_seconds
        self.max_state_bytes = max_state_bytes
        self._entries: OrderedDict[str, tuple[float, dict[str, Any]]] = OrderedDict()
        self._lock = threading.Lock()

    def put(self, state: dict[str, Any]) -> str:
        state_bytes = _deep_size(state)
        if state_bytes > self.max_state_bytes:
            raise OutlookError(
                f"Mail-search continuation state exceeds the {self.max_state_bytes}-byte limit."
            )
        token = secrets.token_urlsafe(32)
        with self._lock:
            now = time.monotonic()
            self._purge(now)
            while token in self._entries:
                token = secrets.token_urlsafe(32)
            self._entries[token] = (now + self.ttl_seconds, state)
            while len(self._entries) > self.max_entries:
                self._entries.popitem(last=False)
        return token

    def get(self, token: str) -> dict[str, Any] | None:
        if not isinstance(token, str) or not re.fullmatch(r"[A-Za-z0-9_-]{43}", token):
            return None
        with self._lock:
            now = time.monotonic()
            self._purge(now)
            entry = self._entries.get(token)
            if entry is None:
                return None
            _expires, state = entry
            self._entries.move_to_end(token)
            self._entries[token] = (now + self.ttl_seconds, state)
            return state

    def _purge(self, now: float) -> None:
        expired = [token for token, (expires, _) in self._entries.items() if expires <= now]
        for token in expired:
            self._entries.pop(token, None)


def _deep_size(value: Any, seen: set[int] | None = None) -> int:
    """Return recursive in-process size while counting shared objects once."""
    if seen is None:
        seen = set()
    value_id = id(value)
    if value_id in seen:
        return 0
    seen.add(value_id)
    size = sys.getsizeof(value)
    if isinstance(value, dict):
        size += sum(
            _deep_size(key, seen) + _deep_size(item, seen)
            for key, item in value.items()
        )
    elif isinstance(value, (list, tuple, set, frozenset)):
        size += sum(_deep_size(item, seen) for item in value)
    return size


_CURSORS = _CursorStore()


def _issue_continuation(state: dict[str, Any]) -> str:
    return _CURSORS.put(state)


def _is_valid_single_cursor_state(state: dict[str, Any]) -> bool:
    required = {"kind", "request", "anchor", "examined", "last", "snapshot"}
    return (
        set(state) == required
        and state["kind"] == "single"
        and isinstance(state["request"], dict)
        and isinstance(state["examined"], set)
        and (state["anchor"] is None or isinstance(state["anchor"], str))
        and (state["last"] is None or isinstance(state["last"], dict))
        and (state["snapshot"] is None or isinstance(state["snapshot"], str))
    )


def _load_continuation(
    token: str, *, kind: str, request: dict[str, Any]
) -> dict[str, Any]:
    state = _CURSORS.get(token)
    if state is None:
        raise OutlookError("Invalid or expired mail-search continuation token.")
    if state.get("kind") != kind or state.get("request") != request:
        raise OutlookError("Continuation token does not match the current search request.")
    if kind == "single":
        if not _is_valid_single_cursor_state(state):
            raise OutlookError("Invalid mail-search continuation cursor state.")
    elif kind == "structured":
        required = {"kind", "request", "strategy", "child_token"}
        valid = (
            set(state) == required
            and state["strategy"] in ("indexed", "like")
            and (state["child_token"] is None or isinstance(state["child_token"], str))
        )
        if not valid:
            raise OutlookError("Invalid mail-search continuation cursor state.")
        child_token = state["child_token"]
        if child_token is not None:
            if _CURSORS.get(child_token) is None:
                raise OutlookError(
                    "Structured search continuation referenced child cursor is invalid or expired."
                )
    elif kind == "multi":
        required = {"kind", "request", "folders", "seen", "folder_counts"}
        valid = (
            set(state) == required
            and isinstance(state["folders"], dict)
            and isinstance(state["seen"], set)
            and isinstance(state["folder_counts"], dict)
            and all(
                isinstance(folder_state, dict)
                and set(folder_state) == {"folder", "token", "complete", "buffer"}
                and isinstance(folder_state["folder"], str)
                and (folder_state["token"] is None or isinstance(folder_state["token"], str))
                and isinstance(folder_state["complete"], bool)
                and isinstance(folder_state["buffer"], list)
                for folder_state in state["folders"].values()
            )
        )
        if not valid:
            raise OutlookError("Invalid mail-search continuation cursor state.")
        for folder_state in state["folders"].values():
            child_token = folder_state["token"]
            if child_token is None:
                continue
            child_state = _CURSORS.get(child_token)
            if child_state is None:
                raise OutlookError(
                    "Multi-folder continuation referenced child cursor is invalid or expired."
                )
            if not _is_valid_single_cursor_state(child_state):
                raise OutlookError(
                    "Multi-folder continuation referenced an invalid child cursor state."
                )
    return state


def _mail_summary(item: Any) -> dict[str, Any]:
    attachments = _safe_get(item, "Attachments")
    return {
        "entry_id": _safe_get(item, "EntryID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "has_attachments": attachments.Count > 0 if attachments else False,
        "importance": _safe_get(item, "Importance"),
        "preview": truncate(_safe_get(item, "Body", ""), 200),
    }


def _mail_full(
    item: Any,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    attachments = []
    if _safe_get(item, "Attachments"):
        for i, att in enumerate(item.Attachments, start=1):
            attachments.append(
                {
                    "index": i,
                    "filename": att.FileName,
                    "size_bytes": _safe_get(att, "Size"),
                }
            )
    result = {
        "entry_id": _safe_get(item, "EntryID"),
        "conversation_id": _safe_get(item, "ConversationID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "cc": _safe_get(item, "CC", ""),
        "bcc": _safe_get(item, "BCC", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "sent": to_iso(_safe_get(item, "SentOn")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "importance": _safe_get(item, "Importance"),
        "categories": _safe_get(item, "Categories", ""),
        "attachments": attachments,
    }
    if include_body:
        body = _safe_get(item, "Body", "") or ""
        if max_body_chars and len(body) > max_body_chars:
            result["body"] = body[:max_body_chars].rstrip()
            result["body_truncated"] = True
            result["body_total_chars"] = len(body)
        else:
            result["body"] = body
    if include_html:
        # Full HTML of a styled corporate mail easily runs to tens of
        # kilobytes — only fetch when explicitly asked for.
        result["html_body"] = _safe_get(item, "HTMLBody", "")
    return result


def list_mails(
    outlook: Any,
    namespace: Any,
    *,
    folder: str | None = "inbox",
    limit: int = 25,
    offset: int = 0,
    unread_only: bool = False,
    since: str | None = None,
    until: str | None = None,
    from_address: str | None = None,
) -> dict[str, Any]:
    f = resolve_folder(namespace, folder)
    items = f.Items
    items.Sort("[ReceivedTime]", True)

    clauses: list[str] = []
    if unread_only:
        clauses.append("[UnRead] = True")
    since_dt = from_iso(since)
    until_dt = from_iso(until)
    # Jet filter dates must be 12-hour + AM/PM; %H with %p would emit
    # e.g. "14:30 PM", which Outlook misparses for afternoon times.
    if since_dt:
        clauses.append(f"[ReceivedTime] >= '{since_dt.strftime('%m/%d/%Y %I:%M %p')}'")
    if until_dt:
        clauses.append(f"[ReceivedTime] <= '{until_dt.strftime('%m/%d/%Y %I:%M %p')}'")

    if clauses:
        items = items.Restrict(" AND ".join(clauses))

    from_lower = from_address.lower() if from_address else None
    results: list[dict[str, Any]] = []
    skipped = 0
    for item in items:
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if from_lower:
            sender = (_safe_get(item, "SenderEmailAddress") or "").lower()
            if from_lower not in sender:
                continue
        if skipped < offset:
            skipped += 1
            continue
        results.append(_mail_summary(item))
        if len(results) >= limit:
            break

    return {
        "folder": f.Name,
        "count": len(results),
        "offset": offset,
        "limit": limit,
        "items": results,
        "has_more": len(results) == limit,
        "next_offset": offset + len(results) if len(results) == limit else None,
    }


def search_mails(
    outlook: Any,
    namespace: Any,
    *,
    query: str,
    folder: str | None = "inbox",
    limit: int = 25,
    scope: str = "subject_body",
    since: str | None = None,
    until: str | None = None,
    continuation: str | None = None,
    candidate_page_size: int = 200,
) -> dict[str, Any]:
    query, scope = _normalize_search_request(query, scope)
    folder = _normalize_folder_spec(folder)
    started_at = time.monotonic()
    if candidate_page_size < 1:
        raise OutlookError("candidate_page_size must be at least 1.")
    f = resolve_folder(namespace, folder)
    items = f.Items

    clauses: list[str] = []
    since_dt = from_iso(since)
    until_dt = from_iso(until)
    if since_dt:
        clauses.append(f"[ReceivedTime] >= '{since_dt.strftime('%m/%d/%Y %I:%M %p')}'")
    if until_dt:
        clauses.append(f"[ReceivedTime] <= '{until_dt.strftime('%m/%d/%Y %I:%M %p')}'")
    if clauses:
        items = items.Restrict(" AND ".join(clauses))

    fingerprint = _continuation_fingerprint(
        folder, query, scope, since, until, limit, candidate_page_size
    )
    state = (
        _load_continuation(continuation, kind="single", request=fingerprint)
        if continuation
        else None
    )
    if state:
        state = {**state, "examined": set(state["examined"])}

    remaining: list[str] = []
    anchor_word: str | None = None
    if scope == "dasl":
        filtered = items.Restrict(query)
    else:
        words = [word.lower() for word in query.split() if word] or [query.lower()]
        anchor_word = (
            state.get("anchor")
            if state
            else choose_rarest_anchor(items, words, scope).word
        )
        remaining = list(words)
        remaining.remove(anchor_word)
        try:
            filtered = items.Restrict(
                _search_restrict_expression(anchor_word, scope, indexed=True)
            )
        except Exception as exc:  # noqa: BLE001 - COM/content index availability varies
            logger.info(
                "Indexed Outlook search unavailable; falling back to LIKE: %s", exc
            )
            filtered = items.Restrict(
                _search_restrict_expression(anchor_word, scope, indexed=False)
            )

    filtered.Sort("[ReceivedTime]", True)
    examined_ids = state["examined"] if state else set()
    boundary = state["last"] if state else None
    snapshot = state["snapshot"] if state else None
    start_position = 0
    if snapshot is None:
        for first_item in filtered:
            snapshot = to_iso(_safe_get(first_item, "ReceivedTime"))
            break
    if boundary:
        boundary_received = boundary.get("received")
        for position, item in enumerate(filtered):
            if to_iso(_safe_get(item, "ReceivedTime")) == boundary_received:
                # Outlook only sorts on ReceivedTime, so equal-time items may
                # reorder between calls. Restart at the beginning of the tie
                # group and rely on examined IDs to preserve every candidate.
                start_position = position
                break

    results: list[dict[str, Any]] = []
    examined = 0
    last_boundary = boundary
    exhausted = True
    for position, item in enumerate(filtered):
        if position < start_position:
            continue
        entry_id = str(_safe_get(item, "EntryID") or "")
        item_key = (to_iso(_safe_get(item, "ReceivedTime")), entry_id)
        # Snapshot semantics: a search sees no candidate newer than the newest
        # candidate present on its first call.  If a boundary disappears, scan
        # again from the head but skip every candidate already examined.
        if snapshot is not None and item_key[0] > snapshot:
            continue
        if entry_id in examined_ids:
            continue
        if examined >= candidate_page_size or len(results) >= limit:
            exhausted = False
            break
        examined += 1
        examined_ids.add(entry_id)
        last_boundary = {"received": item_key[0], "entry_id": entry_id}
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if remaining:
            haystack = _search_haystack(item, scope)
            if not all(word in haystack for word in remaining):
                continue
        results.append(_mail_summary(item))

    # Avoid ``RestrictedItems.Count`` on broad folders: Outlook may scan the
    # complete collection and monopolize the STA worker. Exact candidate count
    # is known only after the bounded cursor reaches the end.
    candidate_count = len(examined_ids) if exhausted else None
    complete = exhausted
    next_token = None
    if not complete:
        next_token = _issue_continuation(
            {
                "kind": "single",
                "request": fingerprint,
                "anchor": anchor_word,
                "examined": examined_ids,
                "last": last_boundary,
                "snapshot": snapshot,
            }
        )

    return {
        "query": query,
        "scope": scope,
        "folder": f.Name,
        "count": len(results),
        "items": results,
        "complete": complete,
        "has_more": not complete,
        "continuation": next_token,
        "candidates_examined": examined,
        "candidate_count": candidate_count,
        "elapsed_ms": round((time.monotonic() - started_at) * 1000, 3),
    }


def search_mails_multi(
    outlook: Any,
    namespace: Any,
    *,
    query: str,
    folders: list[str],
    limit: int = 25,
    scope: str = "subject_body",
    since: str | None = None,
    until: str | None = None,
    continuation: str | None = None,
    candidate_page_size: int = 200,
) -> dict[str, Any]:
    """Globally merge bounded per-folder search cursors, newest first.

    Cursor state is process-local.  A result is emitted only while every
    unfinished folder has a buffered head, which makes each choice a valid
    k-way merge choice rather than a best effort sort of independently paged
    batches.
    """
    query, scope = _normalize_search_request(query, scope)
    normalized, folders = _normalize_folder_specs(folders)
    if candidate_page_size < 1:
        raise OutlookError("candidate_page_size must be at least 1.")
    started_at = time.monotonic()
    per_folder_candidate_page_size = max(1, candidate_page_size // len(normalized))
    normalized_scope = scope.lower()
    request = {
        "query": query if normalized_scope == "dasl" else " ".join(query.lower().split()),
        "folders": normalized,
        "scope": normalized_scope,
        "since": to_iso(from_iso(since)),
        "until": to_iso(from_iso(until)),
        "limit": limit,
        "candidate_page_size": candidate_page_size,
    }
    if continuation:
        loaded = _load_continuation(continuation, kind="multi", request=request)
        folder_states = {
            key: {**value, "buffer": list(value["buffer"])}
            for key, value in loaded["folders"].items()
        }
        seen = set(loaded["seen"])
        folder_counts = dict(loaded["folder_counts"])
    else:
        folder_states = {
            key: {"folder": folder, "token": None, "complete": False, "buffer": []}
            for key, folder in zip(normalized, folders)
        }
        seen = set()
        folder_counts = {}

    coverage: dict[str, dict[str, Any]] = {}
    candidates_examined = 0
    candidate_budget_remaining = candidate_page_size
    fetched: set[str] = set()

    def fill_head(key: str) -> bool:
        nonlocal candidate_budget_remaining, candidates_examined
        folder_state = folder_states[key]
        while folder_state["buffer"] and folder_state["buffer"][0].get("entry_id") in seen:
            folder_state["buffer"].pop(0)
        if folder_state["buffer"] or folder_state["complete"]:
            return True
        if key in fetched:
            return False
        if candidate_budget_remaining < 1:
            return False
        fetched.add(key)
        page = search_mails(
            outlook,
            namespace,
            query=query,
            folder=folder_state["folder"],
            limit=max(1, limit),
            scope=scope,
            since=since,
            until=until,
            continuation=folder_state["token"],
            candidate_page_size=min(
                per_folder_candidate_page_size, candidate_budget_remaining
            ),
        )
        folder_counts[folder_state["folder"]] = page["candidate_count"]
        candidates_examined += page["candidates_examined"]
        candidate_budget_remaining -= page["candidates_examined"]
        coverage[folder_state["folder"]] = {
            "complete": page["complete"],
            "candidate_count": page["candidate_count"],
            "candidates_examined": page["candidates_examined"],
        }
        buffered_ids = {
            item.get("entry_id")
            for other in folder_states.values()
            for item in other["buffer"]
        }
        additions = [
            item for item in page["items"]
            if item.get("entry_id") and item.get("entry_id") not in seen
            and item.get("entry_id") not in buffered_ids
        ]
        additions.sort(
            key=lambda item: (item.get("received") or "", item.get("entry_id") or ""),
            reverse=True,
        )
        folder_state["buffer"].extend(additions)
        folder_state["complete"] = bool(page["complete"])
        folder_state["token"] = None if page["complete"] else page["continuation"]
        return bool(folder_state["buffer"]) or folder_state["complete"]

    # Establish one trustworthy head for every unfinished input before emit.
    ready = all(fill_head(key) for key in normalized)
    output: list[dict[str, Any]] = []
    while ready and len(output) < limit:
        ready = all(fill_head(key) for key in normalized)
        if not ready:
            break
        heads = [
            (state["buffer"][0], key)
            for key, state in folder_states.items()
            if state["buffer"]
        ]
        if not heads:
            break
        item, key = max(
            heads,
            key=lambda pair: (
                pair[0].get("received") or "",
                pair[0].get("entry_id") or "",
            ),
        )
        folder_states[key]["buffer"].pop(0)
        entry_id = item.get("entry_id")
        if entry_id in seen:
            continue
        seen.add(entry_id)
        output.append(item)

    complete = all(
        state["complete"] and not state["buffer"] for state in folder_states.values()
    )
    next_token = None
    if not complete:
        next_token = _issue_continuation(
            {
                "kind": "multi",
                "request": request,
                "folders": folder_states,
                "seen": seen,
                "folder_counts": folder_counts,
            }
        )
    for state in folder_states.values():
        coverage.setdefault(
            state["folder"],
            {"complete": state["complete"], "buffered": len(state["buffer"])},
        )
    return {
        "query": query,
        "scope": scope,
        "folders_searched": list(folders),
        "folder_counts": folder_counts,
        "folder_coverage": coverage,
        "count": len(output),
        "items": output,
        "complete": complete,
        "has_more": not complete,
        "continuation": next_token,
        "candidates_examined": candidates_examined,
        "elapsed_ms": round((time.monotonic() - started_at) * 1000, 3),
    }


def find_mails(
    outlook: Any,
    namespace: Any,
    *,
    folders: list[str],
    sender: str | None = None,
    content_terms: list[str] | None = None,
    subject_terms: list[str] | None = None,
    body_terms: list[str] | None = None,
    since: str | None = None,
    until: str | None = None,
    limit: int = 25,
    continuation: str | None = None,
    candidate_page_size: int = 200,
) -> dict[str, Any]:
    """Field-aware multi-folder search with lossless indexed/LIKE strategy.

    Compiles validated structured filters into one safe DASL restriction and
    delegates to :func:`search_mails_multi` (serial COM, opaque continuations).
    If the Outlook content index is unavailable, retries once with an
    equivalent LIKE restriction; the chosen strategy is pinned inside the
    continuation so pages stay consistent.
    """
    started_at = time.monotonic()
    groups = _structured_filter_groups(
        sender=sender,
        content_terms=content_terms,
        subject_terms=subject_terms,
        body_terms=body_terms,
    )
    normalized_folders, _ = _normalize_folder_specs(folders)
    request = _structured_search_fingerprint(
        folders=folders,
        sender=sender,
        content_terms=content_terms,
        subject_terms=subject_terms,
        body_terms=body_terms,
        since=since,
        until=until,
        limit=limit,
        candidate_page_size=candidate_page_size,
    )

    state = (
        _load_continuation(continuation, kind="structured", request=request)
        if continuation
        else None
    )

    def run_child(dasl_query: str, child_token: str | None) -> dict[str, Any]:
        return search_mails_multi(
            outlook,
            namespace,
            query=dasl_query,
            folders=normalized_folders,
            scope="dasl",
            since=since,
            until=until,
            limit=limit,
            continuation=child_token,
            candidate_page_size=candidate_page_size,
        )

    if state:
        # Resume exactly where the previous call stopped, reusing the pinned
        # strategy so the child cursor fingerprint stays valid.
        strategy = state["strategy"]
        child_token = state["child_token"]
        dasl_query = _build_structured_mail_dasl(
            sender=groups["sender"][0] if groups["sender"] else None,
            content_terms=groups["content"],
            subject_terms=groups["subject"],
            body_terms=groups["body"],
            indexed=(strategy == "indexed"),
        )
        result = run_child(dasl_query, child_token)
        result_strategy = strategy
    else:
        try:
            dasl_query = _build_structured_mail_dasl(
                sender=groups["sender"][0] if groups["sender"] else None,
                content_terms=groups["content"],
                subject_terms=groups["subject"],
                body_terms=groups["body"],
                indexed=True,
            )
            result = run_child(dasl_query, None)
            result_strategy = "indexed"
        except Exception as exc:  # noqa: BLE001 - COM/content-index availability varies
            if not isinstance(exc, OutlookError):
                raise
            logger.info(
                "Indexed structured mail search unavailable; falling back to LIKE: %s",
                exc,
            )
            fallback_query = _build_structured_mail_dasl(
                sender=groups["sender"][0] if groups["sender"] else None,
                content_terms=groups["content"],
                subject_terms=groups["subject"],
                body_terms=groups["body"],
                indexed=False,
            )
            result = run_child(fallback_query, None)
            result_strategy = "like"

    elapsed_ms = round((time.monotonic() - started_at) * 1000, 3)
    next_token = None
    if not result["complete"]:
        next_token = _issue_continuation(
            {
                "kind": "structured",
                "request": request,
                "strategy": result_strategy,
                "child_token": result.get("continuation"),
            }
        )

    filters: dict[str, Any] = {}
    if groups["sender"]:
        filters["sender"] = groups["sender"][0]
    for key in ("content", "subject", "body"):
        if groups[key]:
            filters[key] = list(groups[key])

    return {
        "filters": filters,
        "search_strategy": result_strategy,
        "folders_searched": result.get("folders_searched", []),
        "folder_counts": result.get("folder_counts", {}),
        "folder_coverage": result.get("folder_coverage", {}),
        "count": result["count"],
        "items": result["items"],
        "complete": result["complete"],
        "has_more": result["has_more"],
        "continuation": next_token,
        "candidates_examined": result["candidates_examined"],
        "elapsed_ms": elapsed_ms,
    }


def get_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    return _mail_full(
        get_item_by_id(namespace, entry_id),
        include_body=include_body,
        include_html=include_html,
        max_body_chars=max_body_chars,
    )


def get_mails(
    outlook: Any,
    namespace: Any,
    *,
    entry_ids: list[str],
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    """Fetch several full mail items serially in one bridge call.

    COM stays on the single STA worker; batching saves MCP/model round
    trips, not COM calls. Per-item failures are reported transparently in
    ``errors`` and never silently dropped.
    """
    started_at = time.monotonic()
    ids = list(entry_ids or [])
    if not ids:
        raise OutlookError("get_mails requires at least one entry_id.")
    if len(ids) > 8:
        raise OutlookError("get_mails accepts at most 8 entry_ids per call.")
    if len(set(ids)) != len(ids):
        raise OutlookError("get_mails requires unique entry_ids.")

    items: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    for index, entry_id in enumerate(ids):
        try:
            item = _mail_full(
                get_item_by_id(namespace, entry_id),
                include_body=include_body,
                include_html=include_html,
                max_body_chars=max_body_chars,
            )
            items.append(item)
        except Exception as exc:  # noqa: BLE001 - report per-item, keep the rest
            logger.info("Batched mail read failed for index %s: %s", index, exc)
            errors.append(
                {
                    "index": index,
                    "entry_id": str(entry_id),
                    "error": f"{type(exc).__name__}: {exc}",
                }
            )
    return {
        "requested_count": len(ids),
        "count": len(items),
        "items": items,
        "errors": errors,
        "complete": not errors,
        "elapsed_ms": round((time.monotonic() - started_at) * 1000, 3),
    }


def send_mail(
    outlook: Any,
    namespace: Any,
    *,
    to: list[str],
    subject: str,
    body: str,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    html: bool = False,
    attachments: list[str] | None = None,
    importance: str = "normal",
    save_only: bool = False,
) -> dict[str, Any]:
    mail = outlook.CreateItem(OL_MAIL_ITEM)
    mail.To = "; ".join(to)
    if cc:
        mail.CC = "; ".join(cc)
    if bcc:
        mail.BCC = "; ".join(bcc)
    mail.Subject = subject
    if html:
        mail.BodyFormat = OL_FORMAT_HTML
        mail.HTMLBody = body
    else:
        mail.BodyFormat = OL_FORMAT_PLAIN
        mail.Body = body
    mail.Importance = IMPORTANCE_MAP.get(importance.lower(), OL_IMPORTANCE_NORMAL)

    for raw_path in attachments or []:
        mail.Attachments.Add(validate_attachment_path(raw_path))

    if save_only:
        mail.Save()
        return {
            "status": "saved_to_drafts",
            "entry_id": mail.EntryID,
            "subject": mail.Subject,
        }

    mail.Send()
    return {
        "status": "sent",
        "to": to,
        "cc": cc or [],
        "bcc": bcc or [],
        "subject": subject,
    }


def reply_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    body: str,
    reply_all: bool = False,
    html: bool = False,
    attachments: list[str] | None = None,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    reply = original.ReplyAll() if reply_all else original.Reply()
    if html:
        reply.BodyFormat = OL_FORMAT_HTML
        reply.HTMLBody = body + (reply.HTMLBody or "")
    else:
        reply.Body = body + "\n\n" + (reply.Body or "")
    for raw_path in attachments or []:
        reply.Attachments.Add(validate_attachment_path(raw_path))
    # Cache properties BEFORE Send(): once the reply is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    reply_subject = reply.Subject
    reply.Send()
    return {
        "status": "sent",
        "reply_all": reply_all,
        "in_reply_to": entry_id,
        "subject": reply_subject,
    }


def forward_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    to: list[str],
    body: str = "",
    cc: list[str] | None = None,
    html: bool = False,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    fwd = original.Forward()
    fwd.To = "; ".join(to)
    if cc:
        fwd.CC = "; ".join(cc)
    if body:
        if html:
            fwd.BodyFormat = OL_FORMAT_HTML
            fwd.HTMLBody = body + (fwd.HTMLBody or "")
        else:
            fwd.Body = body + "\n\n" + (fwd.Body or "")
    # Cache properties BEFORE Send(): once the forward is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    fwd_subject = fwd.Subject
    fwd.Send()
    return {"status": "sent", "forwarded": entry_id, "to": to, "subject": fwd_subject}


def move_mail(outlook: Any, namespace: Any, *, entry_id: str, target_folder: str) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    target = resolve_folder(namespace, target_folder)
    moved = item.Move(target)
    return {"status": "moved", "new_entry_id": moved.EntryID, "folder": target.Name}


def delete_mail(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    subject = _safe_get(item, "Subject", "")
    item.Delete()
    return {"status": "deleted", "subject": subject, "entry_id": entry_id}


def mark_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    read: bool | None = None,
    flagged: bool | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    if read is not None:
        item.UnRead = not read
    if flagged is not None:
        item.FlagStatus = 2 if flagged else 0
    item.Save()
    return {
        "status": "updated",
        "entry_id": entry_id,
        "unread": bool(item.UnRead),
        "flagged": item.FlagStatus == 2,
    }


def save_attachments(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    output_dir: str,
    attachment_index: int | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    out_dir = validate_output_dir(output_dir)
    saved: list[str] = []
    attachments = list(item.Attachments)
    if attachment_index is not None:
        if attachment_index < 1 or attachment_index > len(attachments):
            raise OutlookError(
                f"attachment_index {attachment_index} out of range "
                f"(message has {len(attachments)} attachments, 1-indexed)."
            )
        attachments = [attachments[attachment_index - 1]]

    for att in attachments:
        # Sender-controlled filename. Reject anything containing path
        # separators, drive-letter prefixes, dot-only names, or reserved
        # Windows device names. These are signals of a path-traversal
        # attempt by the sender, not legitimate attachments.
        raw = att.FileName or ""
        if not raw or raw in (".", ".."):
            raise OutlookError(f"Attachment has invalid filename: {raw!r}")
        if "\\" in raw or "/" in raw:
            raise OutlookError(
                f"Attachment filename contains path separators "
                f"(rejected for safety): {raw!r}"
            )
        if ":" in raw:
            raise OutlookError(
                f"Attachment filename contains colon "
                f"(rejected for safety): {raw!r}"
            )
        # Defense in depth: basename should be a no-op after the checks
        # above, but use it anyway in case ntpath sees something we missed.
        safe_name = ntpath.basename(raw)
        if safe_name != raw:
            raise OutlookError(
                f"Attachment filename did not normalize cleanly: {raw!r}"
            )
        stem = safe_name.lstrip(".").split(".", 1)[0].upper()
        if stem in WINDOWS_RESERVED_DEVICE_NAMES:
            raise OutlookError(
                f"Attachment has reserved Windows device name: {safe_name!r}"
            )

        # Mails often carry several attachments with the same name (e.g.
        # multiple inline "image.png") — uniquify instead of overwriting.
        target = os.path.join(out_dir, safe_name)
        base, ext = os.path.splitext(safe_name)
        counter = 1
        while os.path.exists(target):
            target = os.path.join(out_dir, f"{base} ({counter}){ext}")
            counter += 1
        att.SaveAsFile(target)
        saved.append(target)
    return {
        "status": "saved",
        "count": len(saved),
        "files": saved,
        "output_dir": out_dir,
    }
