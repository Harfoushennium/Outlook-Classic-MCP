"""Batched full-mail retrieval (outlook_get_mails)."""

from __future__ import annotations

from datetime import datetime, timedelta
from types import SimpleNamespace

import pytest


class BatchMail:
    Class = 43
    ConversationID = "conv"
    SenderName = "Sender"
    SenderEmailAddress = "sender@example.com"
    To = "to@example.com"
    CC = ""
    BCC = ""
    UnRead = False
    FlagStatus = 0
    Importance = 1
    Categories = ""

    def __init__(self, entry_id: str, subject: str, body: str, received: datetime):
        self.EntryID = entry_id
        self.Subject = subject
        self._body = body
        self.ReceivedTime = received
        self.SentOn = received

    @property
    def Body(self):
        return self._body


@pytest.fixture
def store(monkeypatch):
    now = datetime(2026, 8, 20, 12, 0)
    mails = {
        f"id-{i}": BatchMail(f"id-{i}", f"Subject {i}", f"Body {i}", now - timedelta(days=i))
        for i in range(10)
    }

    def fake_resolve(namespace, entry_id):
        if entry_id not in mails:
            raise KeyError(f"item not found: {entry_id}")
        return mails[entry_id]

    monkeypatch.setattr(
        "outlook_mcp.client.mail.get_item_by_id", fake_resolve
    )
    return mails


def _run(**kwargs):
    from outlook_mcp.client.mail import get_mails

    ids = kwargs.pop("entry_ids")
    return get_mails(None, None, entry_ids=ids, **kwargs)


def test_batch_returns_requested_order_with_full_payloads(store):
    result = _run(entry_ids=["id-3", "id-1"])
    assert result["requested_count"] == 2
    assert result["count"] == 2
    assert [item["entry_id"] for item in result["items"]] == ["id-3", "id-1"]
    assert result["items"][0]["subject"] == "Subject 3"
    assert result["items"][0]["body"] == "Body 3"
    assert result["complete"] is True
    assert result["errors"] == []
    assert isinstance(result["elapsed_ms"], float)


def test_batch_rejects_empty_duplicates_and_over_limit(store):
    from outlook_mcp.errors import OutlookError

    with pytest.raises(OutlookError):
        _run(entry_ids=[])
    with pytest.raises(OutlookError):
        _run(entry_ids=["id-1", "id-1"])
    with pytest.raises(OutlookError):
        _run(entry_ids=[f"id-{i}" for i in range(9)])


def test_batch_reports_per_item_errors_without_hiding_successes(store):
    result = _run(entry_ids=["id-2", "missing-id", "id-4"])
    assert [item["entry_id"] for item in result["items"]] == ["id-2", "id-4"]
    assert result["requested_count"] == 3
    assert result["count"] == 2
    assert len(result["errors"]) == 1
    error = result["errors"][0]
    assert error["index"] == 1
    assert "missing-id" in error["entry_id"]
    assert error["error"]
    assert result["complete"] is False


def test_batch_respects_include_body_and_html_flags(store, monkeypatch):
    mails = store
    for mail in mails.values():
        mail.HTMLBody = "<html>x</html>"

    result = _run(entry_ids=["id-1"], include_body=False)
    assert "body" not in result["items"][0]
    assert not result["items"][0].get("body_truncated")

    result = _run(entry_ids=["id-1"], include_html=True)
    assert result["items"][0]["html_body"] == "<html>x</html>"


def test_batch_reports_truncation_metadata(store):
    result = _run(entry_ids=["id-5"], max_body_chars=3)
    item = result["items"][0]
    assert item["body_truncated"] is True
    assert item["body_total_chars"] >= 6
