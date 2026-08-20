"""Tests for the pure-Python parts of mail search."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


def test_split_single_word():
    from outlook_mcp.client.mail import split_search_words

    anchor, remaining = split_search_words("Budget")
    assert anchor == "budget"
    assert remaining == []


def test_split_multi_word_picks_longest_anchor():
    from outlook_mcp.client.mail import split_search_words

    anchor, remaining = split_search_words("teams not working")
    assert anchor == "working"
    assert sorted(remaining) == ["not", "teams"]


def test_split_handles_duplicate_longest():
    from outlook_mcp.client.mail import split_search_words

    anchor, remaining = split_search_words("alpha alpha beta")
    assert anchor == "alpha"
    # only one instance of the anchor is removed
    assert sorted(remaining) == ["alpha", "beta"]


def test_split_whitespace_only_falls_back_to_raw():
    from outlook_mcp.client.mail import split_search_words

    anchor, remaining = split_search_words("  ")
    assert anchor == "  "
    assert remaining == []


def test_choose_rarest_anchor_uses_selective_heuristic_without_count_queries():
    from outlook_mcp.client.mail import choose_rarest_anchor

    class NoCountItems:
        def Restrict(self, expression):
            raise AssertionError(f"unexpected Count probe: {expression}")

    anchor = choose_rarest_anchor(
        NoCountItems(), ["safeen3000", "ukc", "dc4"], "subject_body"
    )
    assert anchor.word == "dc4"
    assert anchor.count is None

    document = choose_rarest_anchor(
        NoCountItems(), ["p2642", "1-gh0400-31-dwg-2605-00", "draft"], "subject_body"
    )
    assert document.word == "1-gh0400-31-dwg-2605-00"


def test_search_mails_multi_is_serial_deduplicated_and_globally_sorted(monkeypatch):
    import outlook_mcp.client.mail as mail

    calls = []
    responses = {
        "Inbox": {
            "items": [
                {"entry_id": "old", "received": "2026-08-01T10:00:00"},
                {"entry_id": "shared", "received": "2026-08-03T10:00:00"},
            ],
            "complete": True,
            "has_more": False,
            "continuation": None,
            "candidate_count": 2,
            "candidates_examined": 2,
        },
        "Archive": {
            "items": [
                {"entry_id": "new", "received": "2026-08-04T10:00:00"},
                {"entry_id": "shared", "received": "2026-08-03T10:00:00"},
            ],
            "complete": True,
            "has_more": False,
            "continuation": None,
            "candidate_count": 2,
            "candidates_examined": 2,
        },
    }

    def fake_search(*args, folder, **kwargs):
        calls.append(folder)
        return responses[folder]

    monkeypatch.setattr(mail, "search_mails", fake_search)
    result = mail.search_mails_multi(
        None, None, query="GOP NRP", folders=["Inbox", "Archive"], limit=25
    )
    assert calls == ["Inbox", "Archive"]
    assert [item["entry_id"] for item in result["items"]] == [
        "new",
        "shared",
        "old",
    ]
    assert result["folders_searched"] == ["Inbox", "Archive"]
    assert result["folder_counts"] == {"Inbox": 2, "Archive": 2}
    assert result["complete"] is True


def test_normalize_search_request_bounds_terms_and_normalizes_scope():
    from outlook_mcp.client.mail import _normalize_search_request
    from outlook_mcp.errors import OutlookError

    query, scope = _normalize_search_request("  SAFEEN3000 draft  ", " SUBJECT_BODY ")
    assert query == "SAFEEN3000 draft"
    assert scope == "subject_body"

    with pytest.raises(OutlookError, match="at most 8 distinct terms"):
        _normalize_search_request("one two three four five six seven eight nine", "subject_body")

    with pytest.raises(OutlookError, match="at most 16 terms"):
        _normalize_search_request("word " * 17, "subject")

    with pytest.raises(OutlookError, match="Unsupported mail-search scope"):
        _normalize_search_request("alpha", "everything")


def test_normalize_folder_specs_rejects_whitespace_alias_duplicates():
    from outlook_mcp.client.mail import _normalize_folder_spec, _normalize_folder_specs
    from outlook_mcp.errors import OutlookError

    assert _normalize_folder_spec(" Inbox/Projects ") == "Inbox/Projects"
    with pytest.raises(OutlookError, match="maximum 512 characters"):
        _normalize_folder_spec("x" * 513)

    with pytest.raises(OutlookError, match="Duplicate folder inputs"):
        _normalize_folder_specs(["Inbox", " INBOX "])
    with pytest.raises(OutlookError, match="Duplicate folder inputs"):
        _normalize_folder_specs(["deleted", "trash"])
    with pytest.raises(OutlookError, match="Duplicate folder inputs"):
        _normalize_folder_specs(["junk", "spam"])

    assert _normalize_folder_specs([" Inbox/Projects ", "Archive"])[0] == [
        "inbox/projects",
        "archive",
    ]
