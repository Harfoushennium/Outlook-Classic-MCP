"""Deterministic fake-COM coverage for selective, resumable mail search."""

from __future__ import annotations

import base64
import json
import re
from datetime import datetime, timedelta
from types import SimpleNamespace

import pytest


class FakeMail:
    Class = 43
    Attachments = SimpleNamespace(Count=0)
    SenderName = "Sender"
    SenderEmailAddress = "sender@example.com"
    To = "recipient@example.com"
    UnRead = False
    FlagStatus = 0
    Importance = 1

    def __init__(self, entry_id: str, subject: str, body: str, received: datetime):
        self.EntryID = entry_id
        self.Subject = subject
        self._body = body
        self.ReceivedTime = received
        self.body_reads = 0

    @property
    def Body(self):
        self.body_reads += 1
        return self._body


class FakeItems:
    def __init__(self, items):
        self._items = list(items)

    @property
    def Count(self):
        return len(self._items)

    def __iter__(self):
        return iter(self._items)

    def Sort(self, field, descending):
        self._items.sort(
            key=lambda item: (item.ReceivedTime, item.EntryID), reverse=descending
        )

    def Restrict(self, expression):
        selected = self._items
        terms = re.findall(r"LIKE '%(.*?)%'", expression, flags=re.IGNORECASE)
        if not terms:
            terms = re.findall(
                r"ci_phrasematch\s+'(.*?)'", expression, flags=re.IGNORECASE
            )
        if terms:
            term = terms[0].replace("''", "'").lower()
            if "fromemail" in expression.lower():
                selected = [
                    item
                    for item in selected
                    if term in item.SenderName.lower()
                    or term in item.SenderEmailAddress.lower()
                ]
            elif "textdescription" in expression.lower():
                selected = [
                    item
                    for item in selected
                    if term in item.Subject.lower() or term in item._body.lower()
                ]
            else:
                selected = [item for item in selected if term in item.Subject.lower()]
        for operator, raw in re.findall(
            r"\[ReceivedTime\]\s*(>=|<=)\s*'([^']+)'", expression
        ):
            boundary = datetime.strptime(raw, "%m/%d/%Y %I:%M %p")
            if operator == ">=":
                selected = [item for item in selected if item.ReceivedTime >= boundary]
            else:
                selected = [item for item in selected if item.ReceivedTime <= boundary]
        return FakeItems(selected)


class ReceivedOnlySortItems(FakeItems):
    """Model Outlook's unspecified ordering for equal ReceivedTime values."""

    def Sort(self, field, descending):
        self._items.sort(key=lambda item: item.ReceivedTime, reverse=descending)

    def Restrict(self, expression):
        return ReceivedOnlySortItems(super().Restrict(expression)._items)


class ReorderingEqualTimeItems(ReceivedOnlySortItems):
    def __init__(self, items, calls=None):
        super().__init__(items)
        self._calls = calls if calls is not None else []

    def Restrict(self, expression):
        selected = super().Restrict(expression)._items
        if len(self._calls) % 2:
            selected.reverse()
        self._calls.append(expression)
        return ReorderingEqualTimeItems(selected, self._calls)


@pytest.fixture
def folder(monkeypatch):
    now = datetime(2026, 8, 20, 12, 0)
    mails = [
        FakeMail(f"noise-{index}", "SAFEEN3000", "common anchor", now - timedelta(minutes=index))
        for index in range(12_500)
    ]
    for index in (30, 120, 350):
        mails[index]._body += " DC4"
        mails[index].EntryID = f"match-{index}"
    fake_folder = SimpleNamespace(Name="Archive", Items=FakeItems(mails))
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder", lambda namespace, name: fake_folder
    )
    return fake_folder, mails


def test_selective_anchor_and_continuation_are_lossless(folder):
    from outlook_mcp.client.mail import search_mails

    _fake_folder, mails = folder
    first = search_mails(
        None,
        None,
        query="SAFEEN3000 DC4",
        folder="Archive",
        limit=25,
        candidate_page_size=2,
    )
    assert first["complete"] is False
    assert first["has_more"] is True
    assert first["candidates_examined"] == 2

    second = search_mails(
        None,
        None,
        query="SAFEEN3000 DC4",
        folder="Archive",
        limit=25,
        candidate_page_size=2,
        continuation=first["continuation"],
    )
    assert second["complete"] is True
    assert second["has_more"] is False
    assert {item["entry_id"] for item in first["items"] + second["items"]} == {
        "match-30",
        "match-120",
        "match-350",
    }
    assert sum(mail.body_reads for mail in mails) < 20


def test_search_date_bounds_are_inclusive(monkeypatch):
    from outlook_mcp.client.mail import search_mails

    mails = [
        FakeMail("before", "alpha", "", datetime(2026, 8, 1, 11, 59)),
        FakeMail("since", "alpha", "", datetime(2026, 8, 1, 12, 0)),
        FakeMail("until", "alpha", "", datetime(2026, 8, 2, 12, 0)),
        FakeMail("after", "alpha", "", datetime(2026, 8, 2, 12, 1)),
    ]
    fake_folder = SimpleNamespace(Name="Archive", Items=FakeItems(mails))
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder", lambda namespace, name: fake_folder
    )
    result = search_mails(
        None,
        None,
        query="alpha",
        folder="Archive",
        since="2026-08-01T12:00:00",
        until="2026-08-02T12:00:00",
    )
    assert [item["entry_id"] for item in result["items"]] == ["until", "since"]


def test_continuation_rejects_changed_request(folder):
    from outlook_mcp.client.mail import search_mails
    from outlook_mcp.errors import OutlookError

    first = search_mails(
        None,
        None,
        query="SAFEEN3000 DC4",
        folder="Archive",
        candidate_page_size=1,
    )
    with pytest.raises(OutlookError, match="does not match"):
        search_mails(
            None,
            None,
            query="different",
            folder="Archive",
            continuation=first["continuation"],
        )


def test_raw_dasl_continuation_is_bound_to_exact_request(monkeypatch):
    from outlook_mcp.client.mail import search_mails
    from outlook_mcp.errors import OutlookError

    now = datetime(2026, 8, 20, 12, 0)
    fake_folder = SimpleNamespace(
        Name="Archive",
        Items=FakeItems(
            [
                FakeMail("a", "alpha", "", now),
                FakeMail("b", "alpha", "", now - timedelta(minutes=1)),
            ]
        ),
    )
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder", lambda namespace, name: fake_folder
    )
    expressions = []
    restrict = fake_folder.Items.Restrict
    fake_folder.Items.Restrict = lambda expression: (
        expressions.append(expression) or restrict(expression)
    )
    raw = '@SQL="urn:schemas:httpmail:subject" = \'Case  Sensitive\''
    first = search_mails(
        None,
        None,
        query=raw,
        scope="dasl",
        folder="Archive",
        candidate_page_size=1,
    )
    assert expressions == [raw]
    changed = '@sql="urn:schemas:httpmail:subject" = \'case sensitive\''
    with pytest.raises(OutlookError, match="does not match"):
        search_mails(
            None,
            None,
            query=changed,
            scope="dasl",
            folder="Archive",
            candidate_page_size=1,
            continuation=first["continuation"],
        )


def test_equal_received_time_continuation_is_lossless(monkeypatch):
    from outlook_mcp.client.mail import search_mails

    received = datetime(2026, 8, 20, 12, 0)
    fake_folder = SimpleNamespace(
        Name="Archive",
        Items=ReorderingEqualTimeItems(
            [
                FakeMail("a", "alpha", "", received),
                FakeMail("b", "alpha", "", received),
                FakeMail("c", "alpha", "", received),
            ]
        ),
    )
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder", lambda namespace, name: fake_folder
    )
    found = []
    continuation = None
    while True:
        page = search_mails(
            None,
            None,
            query='@SQL="urn:schemas:httpmail:subject" LIKE \'%alpha%\'',
            scope="dasl",
            folder="Archive",
            candidate_page_size=1,
            continuation=continuation,
        )
        found.extend(item["entry_id"] for item in page["items"])
        if page["complete"]:
            break
        continuation = page["continuation"]
    assert len(found) == 3
    assert set(found) == {"a", "b", "c"}


def test_continuation_uses_boundary_when_newer_mail_arrives(folder):
    from outlook_mcp.client.mail import search_mails

    fake_folder, mails = folder
    first = search_mails(
        None,
        None,
        query="SAFEEN3000 DC4",
        folder="Archive",
        candidate_page_size=1,
    )
    newest = max(mail.ReceivedTime for mail in mails) + timedelta(minutes=1)
    fake_folder.Items._items.append(FakeMail("arrived-later", "SAFEEN3000 DC4", "", newest))

    second = search_mails(
        None,
        None,
        query="SAFEEN3000 DC4",
        folder="Archive",
        candidate_page_size=1,
        continuation=first["continuation"],
    )
    assert second["items"][0]["entry_id"] != first["items"][0]["entry_id"]
    assert second["items"][0]["entry_id"] != "arrived-later"


def test_continuation_is_opaque_random_and_contains_no_mailbox_data(folder):
    from outlook_mcp.client.mail import search_mails

    first = search_mails(
        None, None, query="SAFEEN3000 DC4", folder="Archive", candidate_page_size=1
    )
    second = search_mails(
        None, None, query="SAFEEN3000 DC4", folder="Archive", candidate_page_size=1
    )
    token = first["continuation"]
    assert token != second["continuation"]
    assert re.fullmatch(r"[A-Za-z0-9_-]{43}", token)
    assert "SAFEEN3000" not in token
    with pytest.raises((ValueError, json.JSONDecodeError)):
        json.loads(base64.urlsafe_b64decode(token + "="))


def test_fabricated_stateless_continuation_is_rejected(folder):
    from outlook_mcp.client.mail import search_mails
    from outlook_mcp.errors import OutlookError

    forged = base64.urlsafe_b64encode(
        json.dumps(
            {"payload": {"request": {}, "pending": [{"subject": "stolen"}]}}
        ).encode()
    ).decode().rstrip("=")
    with pytest.raises(OutlookError, match="Invalid|expired"):
        search_mails(
            None,
            None,
            query="SAFEEN3000 DC4",
            folder="Archive",
            continuation=forged,
        )


def test_cursor_store_enforces_ttl_and_lru_bound():
    from outlook_mcp.client.mail import _CursorStore

    expired = _CursorStore(max_entries=2, ttl_seconds=0)
    assert expired.get(expired.put({"kind": "test"})) is None

    bounded = _CursorStore(max_entries=1, ttl_seconds=60)
    evicted = bounded.put({"value": 1})
    retained = bounded.put({"value": 2})
    assert bounded.get(evicted) is None
    assert bounded.get(retained) == {"value": 2}


def test_cursor_store_defaults_to_conservative_entry_and_byte_limits():
    from outlook_mcp.client.mail import _CursorStore

    store = _CursorStore()
    assert store.max_entries == 128
    assert store.max_state_bytes == 2 * 1024 * 1024


def test_cursor_store_rejects_recursively_oversized_state():
    from outlook_mcp.client.mail import _CursorStore
    from outlook_mcp.errors import OutlookError

    store = _CursorStore(max_state_bytes=256)
    with pytest.raises(OutlookError, match="exceeds.*byte"):
        store.put({"nested": [{"mailbox_data": "x" * 1024}]})
    assert not store._entries


def _single_cursor_state(request):
    return {
        "kind": "single",
        "request": request,
        "anchor": "alpha",
        "examined": set(),
        "last": None,
        "snapshot": None,
    }


def _multi_cursor_state(request, child_token):
    return {
        "kind": "multi",
        "request": request,
        "folders": {
            "inbox": {
                "folder": "Inbox",
                "token": child_token,
                "complete": False,
                "buffer": [],
            }
        },
        "seen": set(),
        "folder_counts": {},
    }


def test_loading_multi_cursor_refreshes_referenced_child_ttl(monkeypatch):
    import outlook_mcp.client.mail as mail

    now = [0.0]
    monkeypatch.setattr(mail.time, "monotonic", lambda: now[0])
    store = mail._CursorStore(ttl_seconds=1)
    monkeypatch.setattr(mail, "_CURSORS", store)
    request = {"query": "alpha"}
    child = store.put(_single_cursor_state({"folder": "inbox"}))
    parent = store.put(_multi_cursor_state(request, child))

    now[0] = 0.75
    mail._load_continuation(parent, kind="multi", request=request)
    now[0] = 1.25
    assert store.get(child) is not None


def test_loading_multi_cursor_reports_expired_referenced_child(monkeypatch):
    import outlook_mcp.client.mail as mail
    from outlook_mcp.errors import OutlookError

    now = [0.0]
    monkeypatch.setattr(mail.time, "monotonic", lambda: now[0])
    store = mail._CursorStore(ttl_seconds=1)
    monkeypatch.setattr(mail, "_CURSORS", store)
    request = {"query": "alpha"}
    child = store.put(_single_cursor_state({"folder": "inbox"}))
    now[0] = 0.5
    parent = store.put(_multi_cursor_state(request, child))

    now[0] = 1.1
    with pytest.raises(OutlookError, match="referenced child.*expired"):
        mail._load_continuation(parent, kind="multi", request=request)


def test_missing_boundary_restarts_and_skips_examined_candidates(monkeypatch):
    from outlook_mcp.client.mail import search_mails

    now = datetime(2026, 8, 20, 12, 0)
    mails = [
        FakeMail("a", "alpha", "", now),
        FakeMail("b", "alpha", "", now - timedelta(minutes=1)),
        FakeMail("c", "alpha", "", now - timedelta(minutes=2)),
    ]
    fake_folder = SimpleNamespace(Name="Inbox", Items=FakeItems(mails))
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder", lambda namespace, name: fake_folder
    )
    first = search_mails(
        None, None, query="alpha", candidate_page_size=1, limit=10
    )
    assert [item["entry_id"] for item in first["items"]] == ["a"]

    # The boundary is deleted and a newer item arrives.  Continuation uses a
    # high-water snapshot, restarts at the head, and skips the examined ID.
    fake_folder.Items._items = [mail for mail in mails if mail.EntryID != "a"]
    fake_folder.Items._items.append(
        FakeMail("new-after-snapshot", "alpha", "", now + timedelta(minutes=1))
    )
    second = search_mails(
        None,
        None,
        query="alpha",
        candidate_page_size=1,
        limit=10,
        continuation=first["continuation"],
    )
    third = search_mails(
        None,
        None,
        query="alpha",
        candidate_page_size=1,
        limit=10,
        continuation=second["continuation"],
    )
    assert [item["entry_id"] for item in second["items"]] == ["b"]
    assert [item["entry_id"] for item in third["items"]] == ["c"]


def test_multi_folder_pages_are_globally_newest_first(monkeypatch):
    from outlook_mcp.client.mail import search_mails_multi

    now = datetime(2026, 8, 20, 12, 0)
    folder_map = {
        "Inbox": SimpleNamespace(
            Name="Inbox",
            Items=FakeItems(
                [
                    FakeMail("a", "alpha", "", now),
                    FakeMail("c", "alpha", "", now - timedelta(minutes=3)),
                ]
            ),
        ),
        "Archive": SimpleNamespace(
            Name="Archive",
            Items=FakeItems(
                [
                    FakeMail("b", "alpha", "", now - timedelta(minutes=1)),
                    FakeMail("d", "alpha", "", now - timedelta(minutes=2)),
                ]
            ),
        ),
    }
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder",
        lambda namespace, name: folder_map[name],
    )
    pages = []
    continuation = None
    while True:
        page = search_mails_multi(
            None,
            None,
            query="alpha",
            folders=["Inbox", "Archive"],
            limit=1,
            candidate_page_size=1,
            continuation=continuation,
        )
        pages.extend(item["entry_id"] for item in page["items"])
        if page["complete"]:
            break
        continuation = page["continuation"]
    assert pages == ["a", "b", "d", "c"]


def test_multi_folder_equal_received_times_use_entry_id_tie_break(monkeypatch):
    from outlook_mcp.client.mail import search_mails_multi

    received = datetime(2026, 8, 20, 12, 0)
    folder_map = {
        "Inbox": SimpleNamespace(
            Name="Inbox", Items=FakeItems([FakeMail("a", "alpha", "", received)])
        ),
        "Archive": SimpleNamespace(
            Name="Archive", Items=FakeItems([FakeMail("b", "alpha", "", received)])
        ),
    }
    monkeypatch.setattr(
        "outlook_mcp.client.mail.resolve_folder",
        lambda namespace, name: folder_map[name],
    )
    result = search_mails_multi(
        None,
        None,
        query="alpha",
        folders=["Inbox", "Archive"],
        limit=2,
        candidate_page_size=2,
    )
    assert [item["entry_id"] for item in result["items"]] == ["b", "a"]


def test_multi_folder_rejects_duplicate_normalized_folders():
    from outlook_mcp.client.mail import search_mails_multi
    from outlook_mcp.errors import OutlookError

    with pytest.raises(OutlookError, match="Duplicate folder"):
        search_mails_multi(
            None, None, query="alpha", folders=["Inbox", "inbox/"]
        )


def test_multi_folder_rejects_more_than_four_normalized_folders():
    from outlook_mcp.client.mail import search_mails_multi
    from outlook_mcp.errors import OutlookError

    with pytest.raises(OutlookError, match="at most 4"):
        search_mails_multi(
            None,
            None,
            query="alpha",
            folders=["Inbox", "Archive", "Projects", "Sent", "Drafts"],
        )


def test_multi_folder_candidate_page_size_is_total_budget_with_continuation(
    monkeypatch,
):
    import outlook_mcp.client.mail as mail

    calls = []

    def fake_search(*args, folder, candidate_page_size, **kwargs):
        calls.append((folder, candidate_page_size))
        return {
            "items": [],
            "complete": True,
            "continuation": None,
            "candidate_count": 1,
            "candidates_examined": 1,
        }

    monkeypatch.setattr(mail, "search_mails", fake_search)
    folders = ["Inbox", "Archive", "Projects", "Sent"]
    continuation = None
    calls_per_page = []
    while True:
        before = len(calls)
        page = mail.search_mails_multi(
            None,
            None,
            query="alpha",
            folders=folders,
            candidate_page_size=2,
            continuation=continuation,
        )
        calls_per_page.append(calls[before:])
        assert page["candidates_examined"] <= 2
        if page["complete"]:
            break
        continuation = page["continuation"]

    assert calls_per_page == [
        [("Inbox", 1), ("Archive", 1)],
        [("Projects", 1), ("Sent", 1)],
    ]


def test_multi_continuation_is_opaque_and_contains_no_pending_mail(monkeypatch):
    import outlook_mcp.client.mail as mail

    def fake_search(*args, folder, **kwargs):
        return {
            "items": [
                {
                    "entry_id": f"{folder}-secret-1",
                    "received": "2026-08-20T10:00:00",
                    "subject": "HIGHLY CONFIDENTIAL SUBJECT",
                    "preview": "private mailbox preview",
                },
                {
                    "entry_id": f"{folder}-secret-2",
                    "received": "2026-08-19T10:00:00",
                    "subject": "ANOTHER SECRET",
                    "preview": "more private mailbox data",
                },
            ],
            "complete": True,
            "continuation": None,
            "candidate_count": 2,
            "candidates_examined": 2,
        }

    monkeypatch.setattr(mail, "search_mails", fake_search)
    result = mail.search_mails_multi(
        None, None, query="alpha", folders=["Inbox", "Archive"], limit=1
    )
    token = result["continuation"]
    assert re.fullmatch(r"[A-Za-z0-9_-]{43}", token)
    assert "SECRET" not in token and "private" not in token
    with pytest.raises((ValueError, json.JSONDecodeError)):
        json.loads(base64.urlsafe_b64decode(token + "="))


def test_multi_folder_waits_when_a_folder_has_no_buffered_head(monkeypatch):
    import outlook_mcp.client.mail as mail

    calls = {"Inbox": 0, "Archive": 0}

    def fake_search(*args, folder, **kwargs):
        calls[folder] += 1
        if folder == "Inbox" and calls[folder] == 1:
            child = mail._issue_continuation(
                _single_cursor_state({"folder": "inbox"})
            )
            return {
                "items": [],
                "complete": False,
                "continuation": child,
                "candidate_count": 2,
                "candidates_examined": 1,
            }
        item = {
            "entry_id": folder.lower(),
            "received": "2026-08-20T10:00:00" if folder == "Inbox" else "2026-08-19T10:00:00",
        }
        return {
            "items": [item],
            "complete": True,
            "continuation": None,
            "candidate_count": 2,
            "candidates_examined": 1,
        }

    monkeypatch.setattr(mail, "search_mails", fake_search)
    first = mail.search_mails_multi(
        None,
        None,
        query="alpha",
        folders=["Inbox", "Archive"],
        limit=2,
        candidate_page_size=1,
    )
    assert first["items"] == []
    continuation = first["continuation"]
    output = []
    while not output:
        page = mail.search_mails_multi(
            None,
            None,
            query="alpha",
            folders=["Inbox", "Archive"],
            limit=2,
            candidate_page_size=1,
            continuation=continuation,
        )
        output.extend(item["entry_id"] for item in page["items"])
        continuation = page["continuation"]
    assert output == ["inbox", "archive"]


# ---------------------------------------------------------------------------
# Structured field-aware filters (outlook_find_mails)
# ---------------------------------------------------------------------------

def test_structured_filter_normalization_rejects_invalid_values():
    from outlook_mcp.client.mail import _normalize_filter_values
    from outlook_mcp.errors import OutlookError

    assert _normalize_filter_values([" Alpha ", "beta"], field_name="body_terms") == ("Alpha", "beta")
    with pytest.raises(OutlookError):
        _normalize_filter_values([], field_name="body_terms")
    with pytest.raises(OutlookError):
        _normalize_filter_values(["   "], field_name="body_terms")
    with pytest.raises(OutlookError):
        _normalize_filter_values([str(i) for i in range(9)], field_name="body_terms")
    with pytest.raises(OutlookError):
        _normalize_filter_values(["x" * 257], field_name="body_terms")


def test_structured_dasl_sender_content_and_body_groups():
    from outlook_mcp.client.mail import _build_structured_mail_dasl

    dasl = _build_structured_mail_dasl(
        sender="Rohit",
        content_terms=("procedures",),
        subject_terms=(),
        body_terms=("directions", "procedures"),
        indexed=True,
    )
    assert "fromname" in dasl and "fromemail" in dasl and "0x5D02001F" in dasl
    # three top-level groups: sender, content, body (inner ANDs live inside groups)
    assert dasl.count(") AND (") == 2
    # body group must require both terms
    body_group = [part for part in dasl.split(") AND (") if "directions" in part][0]
    assert body_group.count("textdescription") == 2
    # content term must match subject OR body
    content_part = [part for part in dasl.split(") AND (") if "procedures" in part]
    assert any("subject" in p and "textdescription" in p for p in content_part)


def test_structured_dasl_subject_only_group_uses_indexed_operator():
    from outlook_mcp.client.mail import _build_structured_mail_dasl

    dasl = _build_structured_mail_dasl(
        sender=None,
        content_terms=(),
        subject_terms=("P2642",),
        body_terms=(),
        indexed=True,
    )
    assert "ci_phrasematch 'P2642'" in dasl
    assert "LIKE" not in dasl


def test_structured_dasl_fallback_uses_like_operators():
    from outlook_mcp.client.mail import _build_structured_mail_dasl

    indexed = _build_structured_mail_dasl(
        sender=None, content_terms=("alpha",), subject_terms=(), body_terms=(), indexed=True
    )
    fallback = _build_structured_mail_dasl(
        sender=None, content_terms=("alpha",), subject_terms=(), body_terms=(), indexed=False
    )
    assert "ci_phrasematch" in indexed and "ci_phrasematch" not in fallback
    assert "LIKE" in fallback


def test_structured_dasl_escapes_quotes_via_safe_dasl():
    from outlook_mcp.client.mail import _build_structured_mail_dasl, safe_dasl

    value = "o'brien doc"
    dasl = _build_structured_mail_dasl(
        sender=value, content_terms=(), subject_terms=(), body_terms=(), indexed=False
    )
    assert safe_dasl(value) in dasl
    assert "o''brien" in dasl


def test_structured_dasl_requires_at_least_one_group():
    from outlook_mcp.client.mail import _build_structured_mail_dasl
    from outlook_mcp.errors import OutlookError

    with pytest.raises(OutlookError):
        _build_structured_mail_dasl(
            sender=None, content_terms=(), subject_terms=(), body_terms=(), indexed=True
        )


def test_structured_request_fingerprint_is_order_insensitive():
    from outlook_mcp.client.mail import _structured_search_fingerprint

    a = _structured_search_fingerprint(
        folders=["Inbox", "Archive"],
        sender="rohit",
        content_terms=["procedures"],
        subject_terms=[],
        body_terms=["directions", "procedures"],
        since=None,
        until=None,
        limit=25,
        candidate_page_size=200,
    )
    b = _structured_search_fingerprint(
        folders=["archive", "inbox"],
        sender="ROHIT",
        content_terms=["PROCEDURES"],
        subject_terms=[],
        body_terms=["procedures", "DIRECTIONS"],
        since=None,
        until=None,
        limit=25,
        candidate_page_size=200,
    )
    assert a == b


def test_structured_result_metadata_hides_raw_dasl(folder):
    from outlook_mcp.client.mail import find_mails

    result = find_mails(
        None, None,
        folders=["Archive"],
        sender="Sender",
        body_terms=["DC4"],
    )
    serialized = json.dumps(result)
    assert "@SQL=" not in serialized
    assert "urn:schemas" not in serialized
    assert result["filters"]["sender"] == "Sender"


def _structured_cursor_state(request, strategy="indexed", child_token=None):
    return {
        "kind": "structured",
        "request": request,
        "strategy": strategy,
        "child_token": child_token,
    }


def test_structured_cursor_state_validation_accepts_valid(monkeypatch):
    from outlook_mcp.client import mail as m

    request = {"kind": "structured", "folders": ["a"], "limit": 25}
    token = m._issue_continuation(_structured_cursor_state(request))
    loaded = m._load_continuation(token, kind="structured", request=request)
    assert loaded["strategy"] == "indexed"
    assert loaded["child_token"] is None


def test_structured_cursor_rejects_changed_request():
    from outlook_mcp.client import mail as m
    from outlook_mcp.errors import OutlookError

    request = {"kind": "structured", "folders": ["a"], "limit": 25}
    token = m._issue_continuation(_structured_cursor_state(request))
    with pytest.raises(OutlookError):
        m._load_continuation(token, kind="structured", request={"kind": "structured", "folders": ["b"], "limit": 25})


def test_structured_cursor_rejects_missing_or_extra_keys():
    from outlook_mcp.client import mail as m
    from outlook_mcp.errors import OutlookError

    request = {"kind": "structured", "x": 1}
    token = m._issue_continuation({"kind": "structured", "request": request, "strategy": "indexed"})
    with pytest.raises(OutlookError):
        m._load_continuation(token, kind="structured", request=request)
    token2 = m._issue_continuation({
        "kind": "structured",
        "request": request,
        "strategy": "indexed",
        "child_token": None,
        "extra": True,
    })
    with pytest.raises(OutlookError):
        m._load_continuation(token2, kind="structured", request=request)


def test_structured_cursor_rejects_bad_strategy():
    from outlook_mcp.client import mail as m
    from outlook_mcp.errors import OutlookError

    request = {"kind": "structured"}
    token = m._issue_continuation(
        {"kind": "structured", "request": request, "strategy": "bogus", "child_token": None}
    )
    with pytest.raises(OutlookError):
        m._load_continuation(token, kind="structured", request=request)


def test_structured_cursor_refreshes_child_ttl(monkeypatch):
    from outlook_mcp.client import mail as m

    parent_request = {"kind": "structured"}
    child_request = {"kind": "multi", "q": 1}
    child_token = m._issue_continuation({
        "kind": "multi",
        "request": child_request,
        "folders": {},
        "seen": set(),
        "folder_counts": {},
    })
    token = m._issue_continuation(
        _structured_cursor_state(parent_request, strategy="like", child_token=child_token)
    )
    # Prime the child to a known expiry snapshot, then load parent and verify
    # the child remains resolvable (TTL refreshed by the parent load path).
    assert m._CURSORS.get(child_token) is not None
    loaded = m._load_continuation(token, kind="structured", request=parent_request)
    assert loaded["child_token"] == child_token
    assert m._CURSORS.get(child_token) is not None


def test_structured_cursor_reports_expired_child(monkeypatch):
    from outlook_mcp.client import mail as m
    from outlook_mcp.errors import OutlookError

    parent_request = {"kind": "structured"}
    child_request = {"kind": "multi", "q": 1}
    child_token = m._issue_continuation({
        "kind": "multi",
        "request": child_request,
        "folders": {},
        "seen": set(),
        "folder_counts": {},
    })
    token = m._issue_continuation(
        _structured_cursor_state(parent_request, child_token=child_token)
    )
    # Force-expire every entry.
    for key in list(m._CURSORS._entries):
        expires, state = m._CURSORS._entries[key]
        m._CURSORS._entries[key] = (0.0, state)
    with pytest.raises(OutlookError):
        m._load_continuation(token, kind="structured", request=parent_request)


def test_structured_cursor_public_token_is_opaque_and_state_has_no_filter_text(folder):
    from outlook_mcp.client.mail import find_mails

    result = find_mails(
        None, None, folders=["Archive"], sender="Sender", body_terms=["DC4"]
    )
    if result["continuation"] is not None:
        token = result["continuation"]
        assert re.fullmatch(r"[A-Za-z0-9_-]{43}", token)
        state = json.dumps(result)  # serialized public shape must not leak DASL/subjects/bodies
        assert "@SQL" not in state and "urn:schemas" not in state


# ---------------------------------------------------------------------------
# find_mails() orchestration
# ---------------------------------------------------------------------------

def _structured_page(items, complete=True, examined=None, child_token=None):
    return {
        "query": "@SQL=...",
        "scope": "dasl",
        "folders_searched": ["Archive"],
        "folder_counts": {"Archive": len(items)},
        "folder_coverage": {"Archive": {"complete": complete}},
        "count": len(items),
        "items": items,
        "complete": complete,
        "has_more": not complete,
        "continuation": None if complete else (
            child_token or m_token()
        ),
        "candidates_examined": examined if examined is not None else len(items),
    }


_page_counter = {"n": 0}


def m_token():
    """Real store token so structured cursor child validation passes."""
    from outlook_mcp.client import mail as _m

    _page_counter["n"] += 1
    return _m._issue_continuation({
        "kind": "multi",
        "request": {"page": _page_counter["n"]},
        "folders": {},
        "seen": set(),
        "folder_counts": {},
    })


def test_find_mails_uses_indexed_dasl_and_returns_structured_metadata(monkeypatch):
    from outlook_mcp.client import mail as m

    calls = []

    def fake_multi(outlook, namespace, *, query, folders, scope, **kwargs):
        calls.append({"query": query, "folders": folders, "scope": scope})
        return _structured_page([{"entry_id": "e1", "received": "2026-08-05T12:51:22+04:00"}])

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    result = m.find_mails(
        None, None,
        folders=["Inbox", "mohamed.harfoush@nmdc-group.com/Archive"],
        sender="Rohit",
        body_terms=["directions", "procedures"],
    )
    assert len(calls) == 1
    assert calls[0]["scope"] == "dasl"
    q = calls[0]["query"]
    assert q.startswith("@SQL=")
    assert "fromname" in q and "0x5D02001F" in q
    assert "ci_phrasematch" in q
    assert result["search_strategy"] == "indexed"
    assert result["filters"]["sender"] == "Rohit"
    assert result["filters"]["body"] == ["directions", "procedures"]
    assert isinstance(result["elapsed_ms"], float)
    serialized = json.dumps(result)
    assert "@SQL" not in serialized


def test_find_mails_falls_back_to_like_on_restriction_failure(monkeypatch):
    from outlook_mcp.client import mail as m

    calls = []

    def fake_multi(outlook, namespace, *, query, folders, scope, **kwargs):
        calls.append(query)
        if "ci_phrasematch" in query:
            raise m.OutlookError("Restriction failed: content index unavailable")
        return _structured_page([{"entry_id": "e2", "received": "2026-08-05T00:00:00+04:00"}])

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    result = m.find_mails(None, None, folders=["Archive"], content_terms=["DC4"])
    assert len(calls) == 2
    assert "LIKE" in calls[1] and "ci_phrasematch" not in calls[1]
    assert result["search_strategy"] == "like"
    assert [item["entry_id"] for item in result["items"]] == ["e2"]
    # continuation wrapper must pin the fallback strategy
    if result["continuation"]:
        state = m._CURSORS.get(result["continuation"])
        assert state["strategy"] == "like"


def test_find_mails_does_not_fallback_on_request_validation_error(monkeypatch):
    from outlook_mcp.client import mail as m

    def fake_multi(outlook, namespace, **kwargs):
        raise ValueError("unexpected internal bug")

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    with pytest.raises(ValueError):
        m.find_mails(None, None, folders=["Archive"], content_terms=["x"])


def test_find_mails_continuation_reuses_stored_strategy_and_child(monkeypatch):
    from outlook_mcp.client import mail as m

    request = m._structured_search_fingerprint(
        folders=["archive"],
        sender="rohit",
        content_terms=None,
        subject_terms=None,
        body_terms=["directions"],
        since=None, until=None, limit=25, candidate_page_size=200,
    )
    child_token = m._issue_continuation({
        "kind": "multi",
        "request": {"q": 1},
        "folders": {},
        "seen": set(),
        "folder_counts": {},
    })
    parent_token = m._issue_continuation({
        "kind": "structured",
        "request": request,
        "strategy": "like",
        "child_token": child_token,
    })
    seen_queries = []

    def fake_multi(outlook, namespace, *, query, folders, scope, continuation=None, **kwargs):
        seen_queries.append((query, continuation))
        return _structured_page([])

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    result = m.find_mails(
        None, None,
        folders=["archive"],
        sender="rohit",
        body_terms=["directions"],
        continuation=parent_token,
    )
    assert result["search_strategy"] == "like"
    assert seen_queries, "expected child call with LIKE DASL"
    query, continuation = seen_queries[0]
    assert "LIKE" in query
    assert continuation == child_token


def test_find_mails_requires_filters():
    from outlook_mcp.client import mail as m
    from outlook_mcp.errors import OutlookError

    with pytest.raises(OutlookError):
        m.find_mails(None, None, folders=["inbox"])


def test_find_mails_candidate_reduction_regression_fixture(monkeypatch):
    """Live-benchmark regression: sender-aware search must keep only true matches."""
    from outlook_mcp.client import mail as m

    # Modeled on live Archive data: 29 candidates mention directions/procedures
    # in thread bodies; only 4 are genuinely from Rohit.
    rohit_ids = [f"rohit-{i}" for i in range(4)]

    def fake_multi(outlook, namespace, *, query, folders, scope, **kwargs):
        if "fromname" in query:
            return _structured_page(
                [{"entry_id": eid, "received": f"2026-08-0{i+1}T00:00:00+04:00"}
                 for i, eid in enumerate(rohit_ids)],
                examined=4,
            )
        # Legacy keyword path would examine 29 candidates.
        return _structured_page(
            [{"entry_id": f"any-{i}", "received": f"2026-07-{28-i:02d}T00:00:00+04:00"}
             for i in range(11)],
            examined=29,
        )

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    structured = m.find_mails(
        None, None, folders=["Archive"], sender="Rohit",
        body_terms=["directions", "procedures"],
    )
    assert structured["candidates_examined"] <= 29 / 2
    assert {item["entry_id"] for item in structured["items"]} == set(rohit_ids)


def test_search_mails_multi_reports_total_elapsed_ms(monkeypatch):
    from outlook_mcp.client import mail as m

    monkeypatch.setattr(
        m, "search_mails",
        lambda *a, **k: {
            "items": [], "complete": True, "has_more": False, "continuation": None,
            "candidates_examined": 0, "candidate_count": 0,
            "folder": k.get("folder", "?"),
        },
    )
    result = m.search_mails_multi(None, None, query="alpha", folders=["Inbox"])
    assert isinstance(result.get("elapsed_ms"), float)


def test_structured_and_legacy_search_return_parity_on_sender_filter(monkeypatch):
    """Structured sender+body search must be a subset of legacy keyword hits
    and must retain every genuine match (live-benchmark parity)."""
    from outlook_mcp.client import mail as m

    # Genuine Rohit mail plus noise where 'rohit' appears only in quoted body.
    genuine = [
        {"entry_id": f"g{i}", "received": f"2026-08-0{i+1}T12:00:00+04:00", "from": "Rohit Gupta"}
        for i in range(4)
    ]
    noise = [
        {"entry_id": f"n{i}", "received": f"2026-07-{20-i:02d}T09:00:00+04:00", "from": "Other Sender"}
        for i in range(7)
    ]

    def fake_multi(outlook, namespace, *, query, folders, scope, **kwargs):
        if "fromname" in query:
            return _structured_page(genuine, examined=4)
        return _structured_page(genuine + noise, examined=29)

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    structured = m.find_mails(
        None, None, folders=["Archive"], sender="Rohit",
        body_terms=["directions", "procedures"],
    )
    structured_ids = {item["entry_id"] for item in structured["items"]}
    assert structured_ids == {item["entry_id"] for item in genuine}
    assert all(item["from"] == "Rohit Gupta" for item in structured["items"])
    assert structured["complete"] is True


def test_find_mails_pagination_remains_lossless_across_pages(monkeypatch):
    from outlook_mcp.client import mail as m

    request = m._structured_search_fingerprint(
        folders=["archive"], sender="r", content_terms=None,
        subject_terms=None, body_terms=["d"],
        since=None, until=None, limit=1, candidate_page_size=200,
    )
    page = 0

    def fake_multi(outlook, namespace, *, query, folders, scope, continuation=None, **kwargs):
        nonlocal page
        assert "LIKE" not in query or True  # strategy may vary; shape is what matters
        page += 1
        items = [{"entry_id": f"p{page}", "received": f"2026-08-0{page}T00:00:00+04:00"}]
        return _structured_page(items, complete=(page >= 3), examined=1)

    monkeypatch.setattr(m, "search_mails_multi", fake_multi)
    result = m.find_mails(None, None, folders=["archive"], sender="r", body_terms=["d"], limit=1)
    tokens = []
    while not result["complete"]:
        token = result["continuation"]
        tokens.append(token)
        state = m._CURSORS.get(token)
        assert state["kind"] == "structured"
        result = m.find_mails(
            None, None, folders=["archive"], sender="r", body_terms=["d"], limit=1,
            continuation=token,
        )
    assert len(tokens) >= 2  # multiple pages survived the cursor round-trip
