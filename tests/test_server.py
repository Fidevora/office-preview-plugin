#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Unit & MCP protocol tests for office_preview_server."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SERVER = ROOT / "server" / "office_preview_server.py"
HTML = ROOT / "ui" / "app.html"

sys.path.insert(0, str(ROOT / "server"))
import office_preview_server as srv  # noqa: E402


def make_sample_pptx(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr(
            "ppt/slides/slide1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Hello Slide One</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>'
            '</p:sld>',
        )
        zf.writestr(
            "ppt/notesSlides/notesSlide1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Speaker note here</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>'
            '</p:notes>',
        )


def make_sample_docx(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Demo Title</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Body paragraph text.</w:t></w:r></w:p>'
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>ColA</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>ColB</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            '</w:body></w:document>',
        )


def make_sample_xlsx(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Summary" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/sharedStrings.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<si><t>Product</t></si><si><t>Price</t></si><si><t>Widget</t></si></sst>',
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData>'
            '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
            '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>49.9</v></c></row>'
            '</sheetData></worksheet>',
        )


class OfficePreviewTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.data_dir = self.dir / "data"
        self.data_dir.mkdir()

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_validate_rejects_bad_paths(self) -> None:
        self.assertIsNotNone(srv.validate_office_path("https://example.com/a.pptx")[1])
        self.assertIsNotNone(srv.validate_office_path("relative/a.pptx")[1])
        self.assertIsNotNone(srv.validate_office_path("/etc/passwd")[1])
        self.assertIsNotNone(srv.validate_office_path(str(self.dir / "evil.sh"))[1])
        self.assertIsNotNone(srv.validate_office_path(str(self.dir / "a.pptx\x00.txt"))[1])
        # Symlink pointing to disallowed extension must be rejected
        secret = self.dir / "secret.txt"
        secret.write_text("nope", encoding="utf-8")
        sym = self.dir / "fake.pptx"
        sym.symlink_to(secret)
        self.assertIsNotNone(srv.validate_office_path(str(sym))[1])

    def test_structured_parsers(self) -> None:
        pptx = self.dir / "demo.pptx"
        make_sample_pptx(pptx)
        p = srv.parse_pptx_structured(str(pptx))
        self.assertEqual(p["count"], 1)
        self.assertIn("Hello Slide One", p["slides"][0]["blocks"][0]["lines"])
        self.assertIn("Speaker note here", p["slides"][0]["notes"])

        docx = self.dir / "demo.docx"
        make_sample_docx(docx)
        d = srv.parse_docx_structured(str(docx))
        self.assertEqual(d["blocks"][0]["type"], "heading")
        self.assertEqual(d["blocks"][0]["text"], "Demo Title")
        self.assertEqual(d["blocks"][2]["type"], "table")

        xlsx = self.dir / "demo.xlsx"
        make_sample_xlsx(xlsx)
        x = srv.parse_xlsx_stdlib(str(xlsx))
        self.assertEqual(x["sheets"][0]["name"], "Summary")
        self.assertEqual(x["sheets"][0]["rows"][1], ["Widget", "49.9"])

        csv_p = self.dir / "demo.csv"
        csv_p.write_text("Item,Qty\nBolt,12\n", encoding="utf-8")
        c = srv.parse_csv_structured(str(csv_p))
        self.assertEqual(c["sheets"][0]["rows"][1], ["Bolt", "12"])

    def test_doc_id_rejects_traversal(self) -> None:
        store = srv.PreviewStore(self.data_dir)
        self.assertIsNone(store.get_entry("../etc/passwd"))
        self.assertIsNone(store.get_entry("00000000000000000000"))

    def test_mcp_stdio_protocol(self) -> None:
        csv_p = self.dir / "sample.csv"
        csv_p.write_text("A,B\n1,2\n", encoding="utf-8")
        reqs = [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18"}},
            {"jsonrpc": "2.0", "method": "notifications/initialized"},
            {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
            {"jsonrpc": "2.0", "id": 3, "method": "resources/list"},
            {"jsonrpc": "2.0", "id": 4, "method": "resources/read", "params": {"uri": srv.APP_URI}},
            {"jsonrpc": "2.0", "id": 5, "method": "tools/call", "params": {"name": "office_preview_env_status", "arguments": {}}},
            {"jsonrpc": "2.0", "id": 6, "method": "tools/call", "params": {"name": "preview_office_file", "arguments": {"path": str(csv_p)}}},
        ]
        inp = "\n".join(json.dumps(r) for r in reqs) + "\n"
        proc = subprocess.run(
            [sys.executable, str(SERVER), "--data-dir", str(self.data_dir), "--html-path", str(HTML)],
            input=inp,
            text=True,
            capture_output=True,
            timeout=20,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr)
        resps = {obj["id"]: obj for obj in (json.loads(line) for line in proc.stdout.strip().splitlines())}
        self.assertEqual(resps[1]["result"]["protocolVersion"], "2025-06-18")
        tool_names = [t["name"] for t in resps[2]["result"]["tools"]]
        self.assertIn("preview_office_file", tool_names)
        self.assertIn("app_get_page", tool_names)
        prev_tool = next(t for t in resps[2]["result"]["tools"] if t["name"] == "preview_office_file")
        self.assertEqual(prev_tool["_meta"]["ui"]["resourceUri"], srv.APP_URI)
        file_tool = next(t for t in resps[2]["result"]["tools"] if t["name"] == "view_office_file")
        eps = file_tool["_meta"]["com.google.antigravity/ui"]["entrypoints"]
        self.assertEqual(eps[0]["type"], "file")
        self.assertIn(".pptx", eps[0]["extensions"])
        html_tool = next(t for t in resps[2]["result"]["tools"] if t["name"] == "view_html_file")
        heps = html_tool["_meta"]["com.google.antigravity/ui"]["entrypoints"]
        self.assertEqual(heps[0]["type"], "file")
        self.assertIn(".html", heps[0]["extensions"])
        self.assertEqual(resps[3]["result"]["resources"][0]["mimeType"], "text/html;profile=mcp-app")
        self.assertTrue(len(resps[4]["result"]["contents"][0]["text"]) > 1000)
        self.assertIn("platform", resps[5]["result"]["structuredContent"])
        self.assertTrue(resps[6]["result"]["structuredContent"]["ok"])

    def test_open_blob_validation(self) -> None:
        import base64
        store = srv.PreviewStore(self.data_dir)
        csv_b64 = base64.b64encode(b"Name,Score\nAlice,95\n").decode("ascii")
        res = store.open_blob("../../weird/test.csv", csv_b64)
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["doc"]["name"], "test.csv")
        bad = store.open_blob("evil.sh", csv_b64)
        self.assertFalse(bad["ok"])


if __name__ == "__main__":
    unittest.main()
