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
