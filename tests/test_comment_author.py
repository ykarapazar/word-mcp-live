import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# The defaults are read from the environment when the server is imported, so each case runs it in a new process.
SERVER_CALLS = """
import asyncio, json, sys
from fastmcp import Client
from word_document_server import main

async def run(path):
    async with Client(main.mcp) as client:
        await client.call_tool("add_comment", {"filename": path, "target_text": "deadline", "comment_text": "Which one?"})
        await client.call_tool("track_replace", {"filename": path, "old_text": "ten", "new_text": "twenty"})
        tools = {tool.name: tool for tool in await client.list_tools()}
    live = ("word_live_add_comment", "word_live_reply_to_comment")
    print(json.dumps([tools[name].inputSchema["properties"]["author"]["default"] for name in live]))

main.register_tools()
asyncio.run(run(sys.argv[1]))
"""


@pytest.mark.parametrize(
    ("comment_env", "comment_author", "comment_initials"),
    [
        ({}, "Editor", "ED"),
        ({"MCP_COMMENT_AUTHOR": "Reviewer", "MCP_COMMENT_INITIALS": "RV"}, "Reviewer", "RV"),
        ({"MCP_COMMENT_AUTHOR": "Reviewer"}, "Reviewer", "ED"),
    ],
    ids=["fallback", "author and initials", "author only"],
)
def test_comment_author(tmp_path: Path, comment_env: dict, comment_author: str, comment_initials: str):
    path = tmp_path / "doc.docx"
    doc = Document()
    doc.add_paragraph("The deadline is ten days.")
    doc.save(path)

    env = {k: v for k, v in os.environ.items() if not k.startswith("MCP_")}
    env |= {"MCP_AUTHOR": "Editor", "MCP_AUTHOR_INITIALS": "ED", "PYTHON_DOTENV_DISABLED": "1"} | comment_env
    run = subprocess.run(
        [sys.executable, "-c", SERVER_CALLS, str(path)],
        env=env, cwd=Path(__file__).parents[1], capture_output=True, text=True, timeout=120,
    )
    assert run.returncode == 0, run.stderr

    with zipfile.ZipFile(path) as z:
        comment = etree.fromstring(z.read("word/comments.xml")).find(f"{W}comment")
        body = etree.fromstring(z.read("word/document.xml"))
    assert (comment.get(f"{W}author"), comment.get(f"{W}initials")) == (comment_author, comment_initials)
    # tracked changes keep MCP_AUTHOR
    assert {e.get(f"{W}author") for e in body.iter(f"{W}ins", f"{W}del")} == {"Editor"}
    # the live tools need a running Word: check the default author they are registered with
    assert json.loads(run.stdout.splitlines()[-1]) == [comment_author, comment_author]
