import asyncio
import json
import os
import sys

import pytest


@pytest.mark.parametrize("encoding", ["cp950", "utf-8"])
def test_stdio_startup_uses_utf8_diagnostics(tmp_path, encoding):
    async def initialize():
        process = await asyncio.create_subprocess_exec(
            sys.executable,
            "-m",
            "word_document_server.main",
            cwd=tmp_path,
            env={
                **os.environ,
                "MCP_TRANSPORT": "stdio",
                "PYTHONIOENCODING": encoding,
                "PYTHONUTF8": "0",
                "FASTMCP_SHOW_SERVER_BANNER": "true",
            },
            stdin=asyncio.subprocess.PIPE,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
        )
        assert process.stdin is not None
        assert process.stdout is not None
        assert process.stderr is not None
        diagnostics = asyncio.create_task(process.stderr.read())
        request = {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "startup-test", "version": "0"},
            },
        }
        try:
            process.stdin.write(json.dumps(request).encode("utf-8") + b"\n")
            await process.stdin.drain()
            response = await asyncio.wait_for(process.stdout.readline(), timeout=15)
        finally:
            process.stdin.close()
            try:
                await asyncio.wait_for(process.wait(), timeout=5)
            except TimeoutError:
                process.kill()
                await process.wait()

        return response, await diagnostics

    response, diagnostics = asyncio.run(initialize())
    reply = json.loads(response.decode("utf-8"))
    assert reply["id"] == 1
    assert reply["result"]["serverInfo"]["name"] == "Word Document Server"
    assert "Server running on stdio transport" in diagnostics.decode("utf-8")
