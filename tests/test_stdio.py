"""Real MCP client/server exchange, restricted to generated DOCX fixtures."""
import importlib.util
import os
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document


@unittest.skipUnless(importlib.util.find_spec("mcp"), "install wordcli[mcp]")
class StdioIntegration(unittest.IsolatedAsyncioTestCase):
    async def test_client(self):
        from mcp import ClientSession, StdioServerParameters
        from mcp.client.stdio import stdio_client

        with TemporaryDirectory() as folder:
            origin = Path(folder) / "原稿.docx"
            revised = Path(folder) / "修订.docx"
            for path, value in [(origin, "修改前"), (revised, "修改后")]:
                doc = Document()
                doc.add_heading("方法", 1)
                doc.add_paragraph(value)
                doc.save(path)
            initial = origin.read_bytes()
            env = {"PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src"),
                   "PYTHONUTF8": "1", "PYTHONDONTWRITEBYTECODE": "1"}
            for key in ("TEMP", "TMP", "TMPDIR"):
                if key in os.environ:
                    env[key] = os.environ[key]
            server = StdioServerParameters(
                command=sys.executable,
                args=["-B", "-m", "wordcli", "mcp", "--root", folder],
                env=env,
            )
            async with stdio_client(server) as (reader, writer):
                async with ClientSession(reader, writer) as client:
                    await client.initialize()
                    names = {t.name for t in (await client.list_tools()).tools}
                    self.assertEqual(names, {"outline", "read", "search", "diff"})
                    args = {"path": origin.name}
                    for name, params, expected in [
                        ("outline", args, "方法"),
                        ("read", dict(args, anchor="P2"), "修改前"),
                        ("search", dict(args, query="修改"), "修改前"),
                        ("diff", {"before": origin.name, "after": revised.name}, "修改后"),
                    ]:
                        result = await client.call_tool(name, params)
                        self.assertFalse(result.isError, result.content)
                        self.assertIn(expected, str(result.structuredContent or result.content))
                    outside = await client.call_tool("read", {"path": "../outside.docx"})
                    self.assertTrue(outside.isError)
            self.assertEqual(initial, origin.read_bytes())
