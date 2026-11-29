"""MCP 2026-07-28 over HTTP: tools that need the chat's SAP session are refused.

That protocol has no sessions, and an HTTP request names no client. The
server keeps one SAP session, and one set of confirmation points, per client;
over stdio one process serves one client, over HTTP nothing tells two clients
apart. So the call is refused with the reason and the way out, instead of
letting one client work in the SAP session of another. A client on the older
protocol has a session ID and is served.

Through the real HTTP app with the settings main() passes to mcp.run(), in
process and without a port. The protocol is named in each test, so both run
whatever MCP_TEST_ERA says.
"""

from fastmcp.utilities.tests import asgi_server

from mcp_sap_gui import server


async def _session_info(mode: str):
    async with asgi_server(server.mcp, **server.http_guard_kwargs()) as running:
        async with running.client(mode=mode) as client:
            result = await client.call_tool(
                "sap_get_session_info", {}, raise_on_error=False)
    return result, " ".join(getattr(block, "text", "") for block in result.content)


async def test_the_new_protocol_over_http_is_refused_with_the_reason():
    result, text = await _session_info("2026-07-28")

    assert result.is_error
    assert "MCP 2026-07-28 over HTTP" in text
    assert "carries no client identity" in text
    assert "Connect over stdio, or with a client that uses the older protocol" in text


async def test_the_older_protocol_over_http_is_served():
    result, text = await _session_info("legacy")

    # It reaches the tool, which has no SAP session to report on.
    assert "client identity" not in text
    assert result.is_error and "Not connected" in text
