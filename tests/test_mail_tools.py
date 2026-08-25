"""Mail MCP registration coverage."""

import asyncio


class FakeMcp:
    def __init__(self):
        self.tools = {}

    def tool(self, *, name, **kwargs):
        def decorate(func):
            self.tools[name] = func
            return func

        return decorate


class FakeBridge:
    def __init__(self):
        self.calls = []

    async def call(self, func, **kwargs):
        self.calls.append((func, kwargs))
        return {
            "items": [],
            "complete": True,
            "has_more": False,
            "continuation": None,
        }


def test_registers_multi_folder_search_and_forwards_paging_fields():
    from outlook_mcp.client import mail as client
    from outlook_mcp.tools.mail import register

    mcp = FakeMcp()
    bridge = FakeBridge()
    register(mcp, bridge)
    assert "outlook_search_mails_multi" in mcp.tools

    asyncio.run(
        mcp.tools["outlook_search_mails_multi"](
            query="alpha beta",
            folders=["Inbox", "Archive"],
            since="2026-08-01T00:00:00",
            until="2026-08-20T23:59:59",
            continuation="token",
            response_format="json",
        )
    )
    func, kwargs = bridge.calls[-1]
    assert func is client.search_mails_multi
    assert kwargs["folders"] == ["Inbox", "Archive"]
    assert kwargs["continuation"] == "token"


# ---------------------------------------------------------------------------
# outlook_find_mails tool registration
# ---------------------------------------------------------------------------

def test_registers_find_mails_and_forwards_structured_filters():
    from outlook_mcp.client import mail as client
    from outlook_mcp.tools.mail import register

    mcp = FakeMcp()
    bridge = FakeBridge()
    register(mcp, bridge)
    assert "outlook_find_mails" in mcp.tools

    asyncio.run(
        mcp.tools["outlook_find_mails"](
            folders=["Inbox", "mohamed.harfoush@nmdc-group.com/Archive"],
            sender="Rohit",
            content_terms=None,
            subject_terms=None,
            body_terms=["directions", "procedures"],
            since=None,
            until=None,
            limit=25,
            continuation=None,
            response_format="json",
        )
    )
    func, kwargs = bridge.calls[-1]
    assert func is client.find_mails
    assert kwargs["sender"] == "Rohit"
    assert kwargs["body_terms"] == ["directions", "procedures"]
    assert len(kwargs["folders"]) == 2


def test_registers_get_mails_batch_reader():
    from outlook_mcp.client import mail as client
    from outlook_mcp.tools.mail import register

    mcp = FakeMcp()
    bridge = FakeBridge()
    register(mcp, bridge)
    assert "outlook_get_mails" in mcp.tools

    asyncio.run(
        mcp.tools["outlook_get_mails"](
            entry_ids=["id-1", "id-2"],
            include_body=True,
            include_html=False,
            max_body_chars=10000,
            response_format="json",
        )
    )
    func, kwargs = bridge.calls[-1]
    assert func is client.get_mails
    assert kwargs["entry_ids"] == ["id-1", "id-2"]
    assert kwargs["include_html"] is False


def test_new_tools_are_read_only():
    from outlook_mcp.tools.mail import register

    captured = {}

    class RecordingMcp(FakeMcp):
        def tool(self, *, name, **kwargs):
            captured[name] = kwargs

            def decorate(func):
                return func

            return decorate

    register(RecordingMcp(), FakeBridge())
    for name in ("outlook_find_mails", "outlook_get_mails"):
        annotations = captured[name].get("annotations") or {}
        assert annotations.get("readOnlyHint") is True, name
