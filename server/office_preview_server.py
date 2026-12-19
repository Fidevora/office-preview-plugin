#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Lightweight local Office preview MCP App server for Antigravity.

Zero external Python dependencies required (Python 3.9+ stdlib only).
Uses LibreOffice + native PDF renderer (Swift PDFKit / pdftoppm / PyMuPDF / pypdfium2)
for high-fidelity slide/page rendering when available, and pure-Python structured
fallback (PPTX slides, DOCX paragraphs/tables, XLSX/CSV interactive sheets) always.
"""

from __future__ import annotations

import argparse
import base64
import csv
import hashlib
import io
import json
import os
import platform
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
SERVER_NAME = "office-preview-viewer"
SERVER_VERSION = "0.3.0"
APP_URI = "ui://office-preview/app.html"
SUPPORTED_PROTOCOL_VERSIONS = (
    "2025-11-25",
    "2025-06-18",
    "2025-03-26",
    "2024-11-05",
)

PRESENTATION_EXTS = {".pptx", ".ppt", ".ppsx", ".odp"}
DOCUMENT_EXTS = {".docx", ".doc", ".odt"}
SPREADSHEET_EXTS = {".xlsx", ".xlsm", ".xls", ".ods", ".csv", ".tsv"}
HTML_EXTS = {".html", ".htm"}
OFFICE_EXTS = PRESENTATION_EXTS | DOCUMENT_EXTS | SPREADSHEET_EXTS
ALLOWED_EXTS = OFFICE_EXTS | HTML_EXTS
OOXML_STRUCTURED_EXTS = {".pptx", ".ppsx", ".docx", ".xlsx", ".xlsm", ".csv", ".tsv"}

MAX_FILE_BYTES = 150 * 1024 * 1024  # 150 MiB
MAX_BLOB_BYTES = 20 * 1024 * 1024   # 20 MiB decoded cap for antigravity-file:// blobs
MAX_ZIP_ENTRY_BYTES = 32 * 1024 * 1024   # 32 MiB per XML entry (zip-bomb guard)
MAX_ZIP_TOTAL_BYTES = 96 * 1024 * 1024   # 96 MiB cumulative uncompressed per parse
MAX_RECENT = 20
MAX_CACHE_DOCS = 20
MAX_CACHE_BYTES = 250 * 1024 * 1024  # 250 MiB
MAX_SHEET_ROWS = 500
MAX_SHEET_COLS = 80
CONVERT_TIMEOUT_SEC = 90
RENDER_TIMEOUT_SEC = 60

SWIFT_RENDER_SOURCE = r"""
import Foundation
import PDFKit
import AppKit

let args = CommandLine.arguments
guard args.count >= 5 else {
    fputs("Usage: render_pdf <pdf> <outDir> <maxPx> <jpegQuality>\n", stderr)
    exit(2)
}
let pdfURL = URL(fileURLWithPath: args[1])
let outDir = URL(fileURLWithPath: args[2])
let maxPx = CGFloat(Double(args[3]) ?? 1440.0)
let quality = Double(args[4]) ?? 0.85

try? FileManager.default.createDirectory(at: outDir, withIntermediateDirectories: true)
guard let doc = PDFDocument(url: pdfURL) else {
    fputs("Cannot open PDF\n", stderr)
    exit(1)
}
let count = doc.pageCount
for i in 0..<count {
    guard let page = doc.page(at: i) else { continue }
    let box = page.bounds(for: .mediaBox)
    let longest = max(box.width, box.height, 1.0)
    let scale = maxPx / longest
    let size = NSSize(width: max(1, box.width * scale), height: max(1, box.height * scale))
    let img = page.thumbnail(of: size, for: .mediaBox)
    guard let tiff = img.tiffRepresentation,
          let rep = NSBitmapImageRep(data: tiff) else {
        continue
    }
    // Composite onto white background so transparent PDFs render cleanly as JPEG
    let width = Int(size.width)
    let height = Int(size.height)
    let rgb = NSBitmapImageRep(
        bitmapDataPlanes: nil,
        pixelsWide: width,
        pixelsHigh: height,
        bitsPerSample: 8,
        samplesPerPixel: 4,
        hasAlpha: true,
        isPlanar: false,
        colorSpaceName: .deviceRGB,
        bytesPerRow: 0,
        bitsPerPixel: 0
    )
    if let rgb = rgb, let ctx = NSGraphicsContext(bitmapImageRep: rgb) {
        NSGraphicsContext.saveGraphicsState()
        NSGraphicsContext.current = ctx
        NSColor.white.setFill()
        NSRect(x: 0, y: 0, width: width, height: height).fill()
        let cgRect = NSRect(x: 0, y: 0, width: width, height: height)
        if let cg = rep.cgImage {
            let nsImg = NSImage(cgImage: cg, size: size)
            nsImg.draw(in: cgRect, from: .zero, operation: .sourceOver, fraction: 1.0)
        }
        NSGraphicsContext.restoreGraphicsState()
        if let data = rgb.representation(using: .jpeg, properties: [.compressionFactor: quality]) {
            let outURL = outDir.appendingPathComponent(String(format: "page_%04d.jpg", i + 1))
            try data.write(to: outURL)
        }
    }
}
print(count)
"""


def log(msg: str) -> None:
    sys.stderr.write(f"[{SERVER_NAME}] {msg}\n")
    sys.stderr.flush()


# ---------------------------------------------------------------------------
# Security & Path Validation
# ---------------------------------------------------------------------------
def validate_office_path(raw_path: str) -> Tuple[Optional[str], Optional[str]]:
    """Validate and normalize a local Office file path."""
    if not isinstance(raw_path, str):
        return None, "文件路径必须是字符串。"
    p = raw_path.strip()
    if not p:
        return None, "请提供本地文件路径。"
    if "\x00" in p:
        return None, "文件路径包含非法字符。"
    lower = p.lower()
    if lower.startswith("file://"):
        parsed = urllib.parse.urlparse(p)
        p = urllib.request.url2pathname(parsed.path)
    elif "://" in lower[:16]:
        return None, "仅支持本地文件路径，不支持网络 URL。"

    expanded = os.path.expanduser(p)
    if not os.path.isabs(expanded):
        return None, "请提供绝对路径（例如 /Users/.../report.pptx）。"

    raw_ext = Path(expanded).suffix.lower()
    if raw_ext not in ALLOWED_EXTS:
        return None, f"不支持的文件格式「{raw_ext or '(无后缀)'}」。支持：{', '.join(sorted(ALLOWED_EXTS))}"

    real = os.path.realpath(expanded)
    real_ext = Path(real).suffix.lower()
    if real_ext not in ALLOWED_EXTS:
        return None, f"解析后的目标文件格式「{real_ext or '(无后缀)'}」不在允许范围内。"

    if not os.path.isfile(real):
        return None, f"找不到文件：{real}"

    try:
        size = os.path.getsize(real)
    except OSError as exc:
        return None, f"无法读取文件信息：{exc}"

    if size > MAX_FILE_BYTES:
        return None, f"文件过大（{size / (1024*1024):.1f} MB），超过 {MAX_FILE_BYTES // (1024*1024)} MB 预览上限。"

    return real, None


def file_kind(ext: str) -> str:
    ext = ext.lower()
    if ext in PRESENTATION_EXTS:
        return "presentation"
    if ext in DOCUMENT_EXTS:
        return "document"
    if ext in SPREADSHEET_EXTS:
        return "spreadsheet"
    if ext in HTML_EXTS:
        return "html"
    return "unknown"


def human_size(num: int) -> str:
    if num < 1024:
        return f"{num} B"
    if num < 1024 * 1024:
        return f"{num / 1024:.1f} KB"
    return f"{num / (1024 * 1024):.2f} MB"


# ---------------------------------------------------------------------------
# Environment Detection
# ---------------------------------------------------------------------------
def find_soffice() -> Optional[str]:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if c and os.path.isfile(c) and os.access(c, os.X_OK):
            return c
    return None


def _has_python_mod(name: str) -> bool:
    try:
        __import__(name)
        return True
    except Exception:
        return False


def detect_pdf_backend(data_dir: Path) -> Dict[str, Any]:
    """Detect best available PDF-to-image backend."""
    if platform.system() == "Darwin":
        helper = data_dir / "bin" / "render_pdf"
        if helper.is_file() and os.access(helper, os.X_OK):
            return {"name": "swift-pdfkit", "binary": str(helper), "compiled": True}
        if shutil.which("swiftc"):
            return {"name": "swift-pdfkit", "binary": shutil.which("swiftc"), "compiled": False}
        if shutil.which("swift"):
            return {"name": "swift-script", "binary": shutil.which("swift"), "compiled": False}

    pdftoppm = shutil.which("pdftoppm") or (
        "/opt/homebrew/bin/pdftoppm" if os.path.isfile("/opt/homebrew/bin/pdftoppm") else None
    )
    if pdftoppm and os.path.isfile(pdftoppm):
        return {"name": "pdftoppm", "binary": pdftoppm, "compiled": True}

    if _has_python_mod("fitz"):
        return {"name": "pymupdf", "binary": None, "compiled": True}

    if _has_python_mod("pypdfium2"):
        return {"name": "pypdfium2", "binary": None, "compiled": True}

    return {"name": "none", "binary": None, "compiled": False}


def ensure_swift_helper(data_dir: Path) -> Optional[str]:
    helper = data_dir / "bin" / "render_pdf"
    if helper.is_file() and os.access(helper, os.X_OK):
        return str(helper)
    swiftc = shutil.which("swiftc")
    if not swiftc:
        return None
    helper.parent.mkdir(parents=True, exist_ok=True)
    src_file = data_dir / "bin" / "render_pdf.swift"
    src_file.write_text(SWIFT_RENDER_SOURCE, encoding="utf-8")
    try:
        res = subprocess.run(
            [swiftc, "-O", str(src_file), "-o", str(helper)],
            shell=False,
            capture_output=True,
            text=True,
            timeout=60,
        )
        if res.returncode == 0 and helper.is_file():
            return str(helper)
        log(f"swiftc compile failed: {res.stderr[:400]}")
    except Exception as exc:
        log(f"swiftc error: {exc}")
    return None


def get_env_status(data_dir: Path) -> Dict[str, Any]:
    soffice = find_soffice()
    pdf_backend = detect_pdf_backend(data_dir)
    high_fidelity = bool(soffice) and pdf_backend["name"] != "none"
    hints: List[str] = []
    if not soffice:
        sysname = platform.system()
        if sysname == "Darwin":
            hints.append("未检测到 LibreOffice：运行 `brew install --cask libreoffice` 可开启高保真幻灯片/文档排版预览。")
        elif sysname == "Linux":
            hints.append("未检测到 LibreOffice：运行 `sudo apt install libreoffice poppler-utils` 可开启高保真预览。")
        else:
            hints.append("未检测到 LibreOffice：安装 LibreOffice 并加入 PATH 可开启高保真预览。")
    if pdf_backend["name"] == "none":
        hints.append("未检测到 PDF 转图后端：macOS 自带 Swift/PDFKit，Linux 可安装 `poppler-utils`（提供 `pdftoppm`）。")

    cache_dir = data_dir / "cache"
    cache_bytes = 0
    cache_docs = 0
    if cache_dir.is_dir():
        for child in cache_dir.iterdir():
            if child.is_dir():
                cache_docs += 1
                for f in child.rglob("*"):
                    if f.is_file():
                        try:
                            cache_bytes += f.stat().st_size
                        except OSError:
                            pass

    return {
        "platform": platform.system(),
        "python": platform.python_version(),
        "soffice": soffice,
        "pdfBackend": pdf_backend["name"],
        "highFidelityAvailable": high_fidelity,
        "optionalLibs": {
            "openpyxl": _has_python_mod("openpyxl"),
            "pythonPptx": _has_python_mod("pptx"),
            "pythonDocx": _has_python_mod("docx"),
        },
        "cacheDocs": cache_docs,
        "cacheSize": human_size(cache_bytes),
        "hints": hints,
    }


# ---------------------------------------------------------------------------
# Pure-Python Structured Parsers (Zero Mandatory External Packages)
# ---------------------------------------------------------------------------
def _xml_text(elem: ET.Element) -> str:
    return "".join(elem.itertext()).strip()


def _natural_slide_key(name: str) -> int:
    m = re.search(r"(\d+)(?=\.xml$)", name)
    return int(m.group(1)) if m else 0


def _safe_zip_read(zf: zipfile.ZipFile, member: str, budget: List[int]) -> bytes:
    """Read a zip member with strict uncompressed size limits (zip-bomb defense)."""
    info = zf.getinfo(member)
    if info.file_size > MAX_ZIP_ENTRY_BYTES:
        raise ValueError(f"压缩条目过大（{human_size(info.file_size)}）：{member}")
    if budget[0] + info.file_size > MAX_ZIP_TOTAL_BYTES:
        raise ValueError("文档解压总体积超过安全上限，已中止解析。")
    data = zf.read(member)
    budget[0] += len(data)
    return data


def parse_pptx_structured(path: str) -> Dict[str, Any]:
    slides: List[Dict[str, Any]] = []
    budget = [0]
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=_natural_slide_key,
        )
        for idx, sf in enumerate(slide_files, start=1):
            raw = _safe_zip_read(zf, sf, budget)
            root = ET.fromstring(raw)
            blocks: List[Dict[str, Any]] = []
            # Walk shape tree to group paragraphs cleanly
            for sp in root.iter():
                tag = sp.tag.rsplit("}", 1)[-1]
                if tag == "txBody":
                    paras: List[str] = []
                    for p in sp:
                        if p.tag.rsplit("}", 1)[-1] == "p":
                            line = "".join(
                                t.text or ""
                                for t in p.iter()
                                if t.tag.rsplit("}", 1)[-1] == "t"
                            ).strip()
                            if line:
                                paras.append(line)
                    if paras:
                        blocks.append({"type": "text", "lines": paras})
                elif tag == "tbl":
                    tbl_rows: List[List[str]] = []
                    for tr in sp:
                        if tr.tag.rsplit("}", 1)[-1] == "tr":
                            row: List[str] = []
                            for tc in tr:
                                if tc.tag.rsplit("}", 1)[-1] == "tc":
                                    cell_txt = " ".join(
                                        t.text or ""
                                        for t in tc.iter()
                                        if t.tag.rsplit("}", 1)[-1] == "t"
                                    ).strip()
                                    row.append(cell_txt)
                            if any(row):
                                tbl_rows.append(row)
                    if tbl_rows:
                        blocks.append({"type": "table", "rows": tbl_rows})

            # Speaker notes if present
            notes_path = f"ppt/notesSlides/notesSlide{idx}.xml"
            notes_text = ""
            if notes_path in names:
                nroot = ET.fromstring(_safe_zip_read(zf, notes_path, budget))
                nlines = [
                    (t.text or "").strip()
                    for t in nroot.iter()
                    if t.tag.rsplit("}", 1)[-1] == "t"
                ]
                notes_text = "\n".join([x for x in nlines if x and not x.isdigit()])

            slides.append({"index": idx, "blocks": blocks, "notes": notes_text})

    return {"kind": "presentation", "count": len(slides), "slides": slides}


def parse_docx_structured(path: str) -> Dict[str, Any]:
    blocks: List[Dict[str, Any]] = []
    budget = [0]
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return {"kind": "document", "blocks": [{"type": "paragraph", "text": "（无法读取正文 XML）"}]}
        root = ET.fromstring(_safe_zip_read(zf, "word/document.xml", budget))
        body = None
        for child in root:
            if child.tag.rsplit("}", 1)[-1] == "body":
                body = child
                break
        if body is None:
            return {"kind": "document", "blocks": []}

        for child in body:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                style = ""
                for ps in child.iter():
                    if ps.tag.rsplit("}", 1)[-1] == "pStyle":
                        for k, v in ps.attrib.items():
                            if k.endswith("val"):
                                style = v
                                break
                text = "".join(
                    t.text or ""
                    for t in child.iter()
                    if t.tag.rsplit("}", 1)[-1] == "t"
                ).strip()
                if text:
                    level = 0
                    m = re.match(r"Heading(\d+)", style, re.IGNORECASE)
                    if m:
                        level = min(6, int(m.group(1)))
                    elif style.lower() == "title":
                        level = 1
                    blocks.append({"type": "heading" if level else "paragraph", "level": level, "text": text})
            elif tag == "tbl":
                rows: List[List[str]] = []
                for tr in child:
                    if tr.tag.rsplit("}", 1)[-1] == "tr":
                        row: List[str] = []
                        for tc in tr:
                            if tc.tag.rsplit("}", 1)[-1] == "tc":
                                txt = " ".join(
                                    "".join(
                                        t.text or ""
                                        for t in p.iter()
                                        if t.tag.rsplit("}", 1)[-1] == "t"
                                    ).strip()
                                    for p in tc
                                    if p.tag.rsplit("}", 1)[-1] == "p"
                                ).strip()
                                row.append(txt)
                        if any(c != "" for c in row):
                            rows.append(row)
                if rows:
                    blocks.append({"type": "table", "rows": rows[:MAX_SHEET_ROWS]})
    return {"kind": "document", "blocks": blocks}


def _col_to_index(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def parse_xlsx_stdlib(path: str, max_rows: int = MAX_SHEET_ROWS) -> Dict[str, Any]:
    """Zero-dependency XLSX parser using zipfile + xml.etree."""
    sheets: List[Dict[str, Any]] = []
    budget = [0]
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared: List[str] = []
        if "xl/sharedStrings.xml" in names:
            sroot = ET.fromstring(_safe_zip_read(zf, "xl/sharedStrings.xml", budget))
            for si in sroot:
                if si.tag.rsplit("}", 1)[-1] == "si":
                    shared.append("".join(t.text or "" for t in si.iter() if t.tag.rsplit("}", 1)[-1] == "t"))

        rels_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rroot = ET.fromstring(_safe_zip_read(zf, "xl/_rels/workbook.xml.rels", budget))
            for rel in rroot:
                rid = rel.attrib.get("Id", "")
                raw_tgt = rel.attrib.get("Target", "").strip()
                if raw_tgt.startswith("/"):
                    tgt = posixpath.normpath(raw_tgt.lstrip("/"))
                else:
                    tgt = posixpath.normpath(posixpath.join("xl", raw_tgt))
                if not tgt.startswith(".."):
                    rels_map[rid] = tgt

        sheet_meta: List[Tuple[str, str]] = []
        if "xl/workbook.xml" in names:
            wroot = ET.fromstring(_safe_zip_read(zf, "xl/workbook.xml", budget))
            for sh in wroot.iter():
                if sh.tag.rsplit("}", 1)[-1] == "sheet":
                    sname = sh.attrib.get("name", "Sheet")
                    rid = ""
                    for k, v in sh.attrib.items():
                        if k.endswith("id"):
                            rid = v
                            break
                    target = rels_map.get(rid, "")
                    if target in names:
                        sheet_meta.append((sname, target))

        for sname, spath in sheet_meta:
            root = ET.fromstring(_safe_zip_read(zf, spath, budget))
            rows: List[List[str]] = []
            max_cols = 0
            truncated = False
            for row_el in root.iter():
                if row_el.tag.rsplit("}", 1)[-1] != "row":
                    continue
                if len(rows) >= max_rows:
                    truncated = True
                    break
                cur: Dict[int, str] = {}
                for c in row_el:
                    if c.tag.rsplit("}", 1)[-1] != "c":
                        continue
                    ref = c.attrib.get("r", "")
                    ci = _col_to_index(ref) if ref else len(cur)
                    if ci >= MAX_SHEET_COLS:
                        continue
                    ctype = c.attrib.get("t", "")
                    val = ""
                    if ctype == "s":
                        v_el = next((x for x in c if x.tag.rsplit("}", 1)[-1] == "v"), None)
                        if v_el is not None and v_el.text and v_el.text.isdigit():
                            si_idx = int(v_el.text)
                            if 0 <= si_idx < len(shared):
                                val = shared[si_idx]
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter() if t.tag.rsplit("}", 1)[-1] == "t")
                    elif ctype == "b":
                        v_el = next((x for x in c if x.tag.rsplit("}", 1)[-1] == "v"), None)
                        val = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                    else:
                        v_el = next((x for x in c if x.tag.rsplit("}", 1)[-1] == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                    cur[ci] = val
                    if ci + 1 > max_cols:
                        max_cols = ci + 1
                if cur:
                    row_list = [cur.get(i, "") for i in range(max_cols)]
                    rows.append(row_list)
            # Normalize width
            for r in rows:
                if len(r) < max_cols:
                    r.extend([""] * (max_cols - len(r)))
            sheets.append({"name": sname, "rows": rows, "truncated": truncated, "rowCount": len(rows), "colCount": max_cols})

    return {"kind": "spreadsheet", "sheets": sheets}


def parse_xlsx_structured(path: str, max_rows: int = MAX_SHEET_ROWS) -> Dict[str, Any]:
    if _has_python_mod("openpyxl"):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheets: List[Dict[str, Any]] = []
            try:
                for ws in wb.worksheets:
                    rows: List[List[str]] = []
                    truncated = False
                    max_cols = 0
                    for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                        if r_idx >= max_rows:
                            truncated = True
                            break
                        vals = [("" if v is None else str(v)) for v in row[:MAX_SHEET_COLS]]
                        # Trim trailing empties per row lightly
                        rows.append(vals)
                        if len(vals) > max_cols:
                            max_cols = len(vals)
                    # Remove trailing completely empty rows
                    while rows and not any(c != "" for c in rows[-1]):
                        rows.pop()
                    sheets.append({
                        "name": ws.title,
                        "rows": rows,
                        "truncated": truncated,
                        "rowCount": len(rows),
                        "colCount": max_cols,
                    })
            finally:
                wb.close()
            return {"kind": "spreadsheet", "sheets": sheets}
        except Exception as exc:
            log(f"openpyxl fallback to stdlib: {exc}")
    return parse_xlsx_stdlib(path, max_rows=max_rows)


def parse_csv_structured(path: str, delimiter: str = ",", max_rows: int = MAX_SHEET_ROWS) -> Dict[str, Any]:
    rows: List[List[str]] = []
    truncated = False
    max_cols = 0
    for enc in ("utf-8-sig", "utf-8", "gb18030", "latin-1"):
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                reader = csv.reader(fh, delimiter=delimiter)
                for idx, row in enumerate(reader):
                    if idx >= max_rows:
                        truncated = True
                        break
                    r = row[:MAX_SHEET_COLS]
                    rows.append(r)
                    max_cols = max(max_cols, len(r))
            break
        except UnicodeDecodeError:
            rows = []
            max_cols = 0
            truncated = False
    name = Path(path).name
    return {
        "kind": "spreadsheet",
        "sheets": [{"name": name, "rows": rows, "truncated": truncated, "rowCount": len(rows), "colCount": max_cols}],
    }


def parse_structured(path: str) -> Dict[str, Any]:
    ext = Path(path).suffix.lower()
    if ext in (".pptx", ".ppsx"):
        return parse_pptx_structured(path)
    if ext == ".docx":
        return parse_docx_structured(path)
    if ext in (".xlsx", ".xlsm"):
        return parse_xlsx_structured(path)
    if ext == ".csv":
        return parse_csv_structured(path, delimiter=",")
    if ext == ".tsv":
        return parse_csv_structured(path, delimiter="\t")
    return {"kind": file_kind(ext), "message": f"「{ext}」格式建议安装 LibreOffice 后使用高保真渲染视图预览。"}


# ---------------------------------------------------------------------------
# Cache, Recent Files & Rendering Engine
# ---------------------------------------------------------------------------
class PreviewStore:
    def __init__(self, data_dir: Path) -> None:
        self.data_dir = data_dir
        self.cache_dir = data_dir / "cache"
        self.index_file = self.cache_dir / "index.json"
        self.recent_file = data_dir / "recent.json"
        self.lock = threading.Lock()
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self._index: Dict[str, Dict[str, Any]] = self._load_json(self.index_file, {})
        self._recent: List[Dict[str, Any]] = self._load_json(self.recent_file, [])

    @staticmethod
    def _load_json(path: Path, default: Any) -> Any:
        if not path.is_file():
            return default
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return default

    @staticmethod
    def _save_json(path: Path, data: Any) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(path.suffix + ".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, path)

    def make_doc_id(self, real_path: str) -> Tuple[str, os.stat_result]:
        st = os.stat(real_path)
        key = f"{real_path}|{st.st_size}|{st.st_mtime_ns}".encode("utf-8")
        return hashlib.sha256(key).hexdigest()[:20], st

    def record_open(self, doc_id: str, real_path: str, st: os.stat_result) -> None:
        with self.lock:
            now = int(time.time())
            ext = Path(real_path).suffix.lower()
            entry = {
                "docId": doc_id,
                "path": real_path,
                "name": Path(real_path).name,
                "ext": ext,
                "kind": file_kind(ext),
                "size": st.st_size,
                "sizeLabel": human_size(st.st_size),
                "mtimeNs": st.st_mtime_ns,
                "lastOpened": now,
            }
            self._index[doc_id] = entry
            self._recent = [r for r in self._recent if r.get("path") != real_path]
            self._recent.insert(0, entry)
            self._recent = self._recent[:MAX_RECENT]
            self._save_json(self.index_file, self._index)
            self._save_json(self.recent_file, self._recent)

    def get_entry(self, doc_id: str) -> Optional[Dict[str, Any]]:
        if not isinstance(doc_id, str) or not re.match(r"^[0-9a-f]{20}$", doc_id):
            return None
        with self.lock:
            entry = self._index.get(doc_id)
            if not entry:
                return None
            raw = entry.get("path", "")
            real, err = validate_office_path(raw)
            if err or not real:
                return None
            out = dict(entry)
            out["path"] = real
            return out

    def list_recent(self) -> List[Dict[str, Any]]:
        with self.lock:
            alive = [r for r in self._recent if os.path.isfile(r.get("path", ""))]
            return alive[:12]

    def evict_cache(self) -> None:
        with self.lock:
            if not self.cache_dir.is_dir():
                return
            dirs = [d for d in self.cache_dir.iterdir() if d.is_dir()]
            info = []
            total = 0
            for d in dirs:
                sz = 0
                mt = d.stat().st_mtime
                for f in d.rglob("*"):
                    if f.is_file():
                        try:
                            sz += f.stat().st_size
                        except OSError:
                            pass
                total += sz
                info.append((mt, sz, d))
            info.sort(key=lambda x: x[0])  # oldest first
            while (len(info) > MAX_CACHE_DOCS or total > MAX_CACHE_BYTES) and len(info) > 1:
                _, sz, d = info.pop(0)
                shutil.rmtree(d, ignore_errors=True)
                total -= sz

    def clear_cache(self) -> Dict[str, Any]:
        with self.lock:
            removed = 0
            if self.cache_dir.is_dir():
                for child in self.cache_dir.iterdir():
                    if child.is_dir():
                        shutil.rmtree(child, ignore_errors=True)
                        removed += 1
            return {"clearedDocs": removed}

    def render_pdf_to_images(self, pdf_path: Path, out_dir: Path, max_px: int, quality: int,
                             force: bool = False) -> List[Path]:
        if force and out_dir.exists():
            shutil.rmtree(out_dir, ignore_errors=True)
        out_dir.mkdir(parents=True, exist_ok=True)
        if not force:
            existing = sorted(out_dir.glob("page_*.*"))
            if existing:
                return existing

        # Render into a staging folder so interrupted runs never poison the cache
        staging = out_dir.parent / f".staging_{out_dir.name}"
        if staging.exists():
            shutil.rmtree(staging, ignore_errors=True)
        staging.mkdir(parents=True, exist_ok=True)

        candidates: List[str] = []
        if platform.system() == "Darwin":
            candidates.extend(["swift-pdfkit", "swift-script"])
        candidates.extend(["pdftoppm", "pymupdf", "pypdfium2"])

        last_err = ""
        for bname in candidates:
            try:
                produced: List[Path] = []
                if bname == "swift-pdfkit" and platform.system() == "Darwin":
                    helper = ensure_swift_helper(self.data_dir)
                    if not helper:
                        continue
                    res = subprocess.run(
                        [helper, str(pdf_path), str(staging), str(max_px), f"{quality / 100.0:.2f}"],
                        shell=False, capture_output=True, text=True, timeout=RENDER_TIMEOUT_SEC,
                    )
                    if res.returncode == 0:
                        produced = sorted(staging.glob("page_*.jpg"))
                    else:
                        last_err = res.stderr[:300]
                elif bname == "swift-script" and platform.system() == "Darwin":
                    swift_bin = shutil.which("swift")
                    if not swift_bin:
                        continue
                    swift_src = self.data_dir / "bin" / "render_pdf.swift"
                    swift_src.parent.mkdir(parents=True, exist_ok=True)
                    swift_src.write_text(SWIFT_RENDER_SOURCE, encoding="utf-8")
                    res = subprocess.run(
                        [swift_bin, str(swift_src), str(pdf_path), str(staging), str(max_px), f"{quality / 100.0:.2f}"],
                        shell=False, capture_output=True, text=True, timeout=RENDER_TIMEOUT_SEC,
                    )
                    if res.returncode == 0:
                        produced = sorted(staging.glob("page_*.jpg"))
                    else:
                        last_err = res.stderr[:300]
                elif bname == "pdftoppm":
                    pdftoppm = shutil.which("pdftoppm") or (
                        "/opt/homebrew/bin/pdftoppm" if os.path.isfile("/opt/homebrew/bin/pdftoppm") else None
                    )
                    if not pdftoppm:
                        continue
                    dpi = 140 if max_px >= 1000 else 48
                    res = subprocess.run(
                        [pdftoppm, "-jpeg", "-jpegopt", f"quality={quality}", "-r", str(dpi), str(pdf_path), str(staging / "page")],
                        shell=False, capture_output=True, text=True, timeout=RENDER_TIMEOUT_SEC,
                    )
                    if res.returncode == 0:
                        files = sorted(staging.glob("page-*.jpg"))
                        for idx, f in enumerate(files, start=1):
                            dst = staging / f"page_{idx:04d}.jpg"
                            f.rename(dst)
                            produced.append(dst)
                    else:
                        last_err = res.stderr[:300]
                elif bname == "pymupdf" and _has_python_mod("fitz"):
                    import fitz
                    doc = fitz.open(str(pdf_path))
                    try:
                        for i, page in enumerate(doc, start=1):
                            rect = page.rect
                            zoom = max_px / max(rect.width, rect.height, 1.0)
                            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                            dst = staging / f"page_{i:04d}.jpg"
                            pix.save(str(dst), output="jpeg", jpg_quality=quality)
                            produced.append(dst)
                    finally:
                        doc.close()
                elif bname == "pypdfium2" and _has_python_mod("pypdfium2"):
                    import pypdfium2 as pdfium
                    pdf = pdfium.PdfDocument(str(pdf_path))
                    for i in range(len(pdf)):
                        page = pdf[i]
                        w, h = page.get_size()
                        scale = max_px / max(w, h, 1.0)
                        bitmap = page.render(scale=scale)
                        pil = bitmap.to_pil().convert("RGB")
                        dst = staging / f"page_{i+1:04d}.jpg"
                        pil.save(str(dst), format="JPEG", quality=quality)
                        produced.append(dst)

                if produced:
                    shutil.rmtree(out_dir, ignore_errors=True)
                    staging.rename(out_dir)
                    return sorted(out_dir.glob("page_*.jpg"))
            except Exception as exc:
                last_err = str(exc)
                log(f"PDF backend {bname} failed, trying next: {last_err[:240]}")
            finally:
                if staging.exists():
                    for f in staging.iterdir():
                        try:
                            f.unlink()
                        except OSError:
                            pass

        shutil.rmtree(staging, ignore_errors=True)
        raise RuntimeError(f"没有可用的 PDF 转图后端（最后错误：{last_err or '未找到'}）。")

    def ensure_rendered(self, doc_id: str, real_path: str) -> Tuple[Optional[int], Optional[str]]:
        """Convert Office file to PDF (via LibreOffice) and render page images.
        Returns (page_count, error_message)."""
        soffice = find_soffice()
        if not soffice:
            return None, "本机未安装 LibreOffice，已自动使用文本/表格模式。"

        doc_dir = self.cache_dir / doc_id
        pages_dir = doc_dir / "pages"
        thumbs_dir = doc_dir / "thumbs"
        meta_file = doc_dir / "meta.json"

        if meta_file.is_file() and pages_dir.is_dir():
            try:
                meta = json.loads(meta_file.read_text(encoding="utf-8"))
                cnt = int(meta.get("pageCount", 0))
                if cnt > 0 and len(list(pages_dir.glob("page_*.*"))) == cnt:
                    return cnt, None
            except Exception:
                pass

        doc_dir.mkdir(parents=True, exist_ok=True)
        # Isolated LibreOffice user profile avoids lock collisions with running GUI instance
        lo_profile = doc_dir / "lo_profile"
        lo_profile.mkdir(parents=True, exist_ok=True)
        profile_uri = Path(lo_profile).resolve().as_uri()
        pdf_path = doc_dir / "converted.pdf"

        if not pdf_path.is_file():
            with tempfile.TemporaryDirectory(prefix="office_prev_") as tmpdir:
                cmd = [
                    soffice,
                    "--headless",
                    "--norestore",
                    "--nolockcheck",
                    f"-env:UserInstallation={profile_uri}",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    tmpdir,
                    real_path,
                ]
                try:
                    res = subprocess.run(
                        cmd,
                        shell=False,
                        capture_output=True,
                        text=True,
                        timeout=CONVERT_TIMEOUT_SEC,
                    )
                except subprocess.TimeoutExpired:
                    return None, "LibreOffice 转换超时（>90s）。"
                if res.returncode != 0:
                    return None, f"LibreOffice 转换失败：{res.stderr.strip()[:240] or '未知错误'}"
                pdfs = list(Path(tmpdir).glob("*.pdf"))
                if not pdfs:
                    return None, "LibreOffice 未输出 PDF 文件。"
                shutil.move(str(pdfs[0]), str(pdf_path))
            shutil.rmtree(lo_profile, ignore_errors=True)

        try:
            pages = self.render_pdf_to_images(pdf_path, pages_dir, max_px=1520, quality=86, force=True)
            if not pages:
                return None, "未能从转换后的 PDF 渲染出页面图像。"
            # Pre-generate lightweight thumbnails
            try:
                self.render_pdf_to_images(pdf_path, thumbs_dir, max_px=300, quality=72, force=True)
            except Exception as exc:
                log(f"thumb gen skipped: {exc}")
            meta_file.write_text(json.dumps({"pageCount": len(pages)}, indent=2), encoding="utf-8")
            self.evict_cache()
            return len(pages), None
        except Exception as exc:
            return None, f"PDF 渲染图片失败：{exc}"

    def get_page_data_url(self, doc_id: str, page: int, thumb: bool = False) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        entry = self.get_entry(doc_id)
        if not entry:
            return None, "文档缓存已失效或不存在，请重新打开文件。"
        sub = "thumbs" if thumb else "pages"
        target_dir = self.cache_dir / doc_id / sub
        if not target_dir.is_dir() and thumb:
            target_dir = self.cache_dir / doc_id / "pages"
        img_path = target_dir / f"page_{page:04d}.jpg"
        if not img_path.is_file():
            # Fallback attempt to ensure rendered once
            cnt, err = self.ensure_rendered(doc_id, entry["path"])
            if err:
                return None, err
            img_path = target_dir / f"page_{page:04d}.jpg"
            if not img_path.is_file():
                return None, f"页码 {page} 超出范围（共 {cnt} 页）。"

        raw = img_path.read_bytes()
        b64 = base64.b64encode(raw).decode("ascii")
        return {
            "docId": doc_id,
            "page": page,
            "thumb": thumb,
            "dataUrl": f"data:image/jpeg;base64,{b64}",
            "bytes": len(raw),
        }, None

    def open_blob(self, raw_name: str, blob_b64: str, mode: str = "auto") -> Dict[str, Any]:
        """Materialize a host-provided base64 blob (from antigravity-file://) into cache and open it."""
        env = get_env_status(self.data_dir)
        if not isinstance(raw_name, str) or not raw_name.strip():
            return {"ok": False, "error": "缺少文件名。", "recent": self.list_recent(), "env": env}
        safe_name = os.path.basename(raw_name.strip().replace("\\", "/"))
        safe_name = re.sub(r"[^\w.\-\u4e00-\u9fff() ]+", "_", safe_name).strip() or "document.bin"
        ext = Path(safe_name).suffix.lower()
        if ext not in ALLOWED_EXTS:
            return {"ok": False, "error": f"不支持的文件格式「{ext or '(无后缀)'}」。", "recent": self.list_recent(), "env": env}
        if not isinstance(blob_b64, str) or not blob_b64:
            return {"ok": False, "error": "未收到文件内容。", "recent": self.list_recent(), "env": env}
        try:
            raw_bytes = base64.b64decode(blob_b64, validate=False)
        except Exception as exc:
            return {"ok": False, "error": f"文件编码无效：{exc}", "recent": self.list_recent(), "env": env}
        if len(raw_bytes) > MAX_BLOB_BYTES:
            return {
                "ok": False,
                "error": f"文件体积 {human_size(len(raw_bytes))} 超过直读上限，请用访达选择或让助手直接打开。",
                "recent": self.list_recent(),
                "env": env,
            }
        blob_hash = hashlib.sha256(raw_bytes).hexdigest()[:20]
        blob_dir = self.cache_dir / "blobs" / blob_hash
        blob_dir.mkdir(parents=True, exist_ok=True)
        target = blob_dir / safe_name
        if not target.is_file() or target.stat().st_size != len(raw_bytes):
            target.write_bytes(raw_bytes)
        payload = self.open_document(str(target), mode=mode, initial_page=1)
        if payload.get("ok") and payload.get("doc"):
            payload["doc"]["fromFileViewer"] = True
            payload["doc"]["displayName"] = os.path.basename(raw_name.strip().replace("\\", "/"))
        return payload

    def find_recent_by_name(self, raw_name: str) -> Optional[Dict[str, Any]]:
        if not isinstance(raw_name, str) or not raw_name.strip():
            return None
        target = os.path.basename(raw_name.strip().replace("\\", "/")).lower()
        with self.lock:
            for r in self._recent:
                if r.get("name", "").lower() == target and os.path.isfile(r.get("path", "")):
                    return dict(r)
        return None

    def open_document(self, raw_path: str, mode: str = "auto", initial_page: int = 1) -> Dict[str, Any]:
        real_path, err = validate_office_path(raw_path)
        if err or not real_path:
            return {"ok": False, "error": err or "无效路径。", "recent": self.list_recent(), "env": get_env_status(self.data_dir)}

        doc_id, st = self.make_doc_id(real_path)
        self.record_open(doc_id, real_path, st)
        ext = Path(real_path).suffix.lower()
        kind = file_kind(ext)
        env = get_env_status(self.data_dir)

        available_modes: List[str] = []
        render_error: Optional[str] = None
        page_count: Optional[int] = None

        if kind == "html":
            available_modes = ["html", "source"]
            active_mode = "source" if mode == "structured" else "html"
            return {
                "ok": True,
                "doc": {
                    "docId": doc_id,
                    "name": Path(real_path).name,
                    "path": real_path,
                    "ext": ext,
                    "kind": kind,
                    "size": st.st_size,
                    "sizeLabel": human_size(st.st_size),
                    "pageCount": None,
                    "initialPage": 1,
                    "activeMode": active_mode,
                    "availableModes": available_modes,
                    "renderError": None,
                },
                "recent": self.list_recent(),
                "env": env,
            }

        if ext in OOXML_STRUCTURED_EXTS:
            available_modes.append("structured")

        want_rendered = mode in ("auto", "rendered")
        if want_rendered and env["highFidelityAvailable"]:
            # For spreadsheets in "auto" mode, prefer structured grid if user didn't force rendered
            if kind == "spreadsheet" and mode == "auto":
                available_modes.insert(0, "rendered")
                active_mode = "structured"
            else:
                page_count, render_error = self.ensure_rendered(doc_id, real_path)
                if page_count and page_count > 0:
                    available_modes.insert(0, "rendered")
                    active_mode = "rendered"
                else:
                    active_mode = "structured" if "structured" in available_modes else "none"
        else:
            if env["highFidelityAvailable"]:
                available_modes.insert(0, "rendered")
            active_mode = "structured" if "structured" in available_modes else ("rendered" if env["highFidelityAvailable"] else "none")
            if mode == "rendered" and not env["highFidelityAvailable"]:
                render_error = "当前环境缺少 LibreOffice 或 PDF 转图后端，已切换至文本/表格模式。"

        # Ensure page count known if rendered is active
        if active_mode == "rendered" and not page_count:
            page_count, render_error = self.ensure_rendered(doc_id, real_path)
            if not page_count and "structured" in available_modes:
                active_mode = "structured"

        safe_page = max(1, min(int(initial_page or 1), page_count or 1))
        return {
            "ok": True,
            "doc": {
                "docId": doc_id,
                "name": Path(real_path).name,
                "path": real_path,
                "ext": ext,
                "kind": kind,
                "size": st.st_size,
                "sizeLabel": human_size(st.st_size),
                "pageCount": page_count,
                "initialPage": safe_page,
                "activeMode": active_mode,
                "availableModes": available_modes,
                "renderError": render_error,
            },
            "recent": self.list_recent(),
            "env": env,
        }


# ---------------------------------------------------------------------------
# MCP Protocol Server
# ---------------------------------------------------------------------------
class OfficePreviewMCPServer:
    def __init__(self, data_dir: Path, html_path: Path) -> None:
        self.data_dir = data_dir
        self.html_path = html_path
        self.store = PreviewStore(data_dir)
        self._write_lock = threading.Lock()

    def _tool_defs(self) -> List[Dict[str, Any]]:
        return [
            {
                "name": "preview_office_file",
                "title": "预览本地 Office 文件",
                "description": (
                    "在 Antigravity 右侧辅助栏中直接可视化预览本地 PPT/PPTX、Word/DOCX、Excel/XLSX、CSV、ODF 文件。"
                    "不传 path 时打开启动面板（显示最近文件与路径输入框）。"
                ),
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "path": {
                            "type": "string",
                            "description": "要预览的本地文件绝对路径（支持 .pptx/.ppt/.odp/.docx/.doc/.odt/.xlsx/.xlsm/.xls/.ods/.csv/.tsv）。留空则打开启动页。",
                        },
                        "mode": {
                            "type": "string",
                            "enum": ["auto", "rendered", "structured"],
                            "description": "预览模式：auto（默认智能选择）、rendered（LibreOffice 高保真分页图）、structured（纯 Python 文本/表格交互视图）。",
                        },
                        "page": {
                            "type": "integer",
                            "minimum": 1,
                            "description": "初始打开的页码/幻灯片序号（从 1 开始）。",
                        },
                    },
                    "additionalProperties": False,
                },
                "_meta": {
                    "ui": {"resourceUri": APP_URI},
                    "com.google.antigravity/ui": {
                        "entrypoints": [
                            {"type": "aux_pane", "title": "Office 预览", "hideFloatingComposer": True},
                            {"type": "global", "title": "Office 预览"},
                        ]
                    },
                },
            },
            {
                "name": "view_office_file",
                "title": "Office 预览",
                "description": (
                    "Custom file viewer entrypoint invoked directly by Antigravity when clicking "
                    "a local Office document link (.pptx/.docx/.xlsx/.csv/.odf)."
                ),
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "file": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "resourceUri": {"type": "string"},
                            },
                            "required": ["name", "resourceUri"],
                        }
                    },
                    "additionalProperties": True,
                },
                "_meta": {
                    "ui": {"resourceUri": APP_URI},
                    "com.google.antigravity/ui": {
                        "entrypoints": [
                            {
                                "type": "file",
                                "title": "Office 预览",
                                "extensions": sorted(OFFICE_EXTS),
                            }
                        ]
                    },
                },
            },
            {
                "name": "view_html_file",
                "title": "HTML 预览",
                "description": (
                    "Custom file viewer entrypoint invoked directly by Antigravity when clicking "
                    "a local .html or .htm file link."
                ),
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "file": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "resourceUri": {"type": "string"},
                            },
                            "required": ["name", "resourceUri"],
                        }
                    },
                    "additionalProperties": True,
                },
                "_meta": {
                    "ui": {"resourceUri": APP_URI},
                    "com.google.antigravity/ui": {
                        "entrypoints": [
                            {
                                "type": "file",
                                "title": "HTML 预览",
                                "extensions": sorted(HTML_EXTS),
                            }
                        ]
                    },
                },
            },
            {
                "name": "office_preview_env_status",
                "title": "检查 Office 预览环境",
                "description": "检查本机是否已安装 LibreOffice、PDF 转图后端以及可选的 Python Office 解析库与缓存占用。",
                "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
            },
            # App-only tools (hidden from the model, callable strictly by our iframe UI)
            {
                "name": "app_get_page",
                "title": "Get Rendered Page",
                "description": "App-only: fetch a single rendered slide/page image as a JPEG data URL.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "docId": {"type": "string"},
                        "page": {"type": "integer", "minimum": 1},
                        "thumb": {"type": "boolean"},
                    },
                    "required": ["docId", "page"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_get_structured",
                "title": "Get Structured Content",
                "description": "App-only: parse and return structured slides, paragraphs, or spreadsheet sheets.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "docId": {"type": "string"},
                    },
                    "required": ["docId"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_open_path",
                "title": "Open Local Office Path",
                "description": "App-only: validate and open a local Office file inside the preview pane.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "path": {"type": "string"},
                        "mode": {"type": "string", "enum": ["auto", "rendered", "structured"]},
                    },
                    "required": ["path"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_get_html",
                "title": "Get Local HTML Content",
                "description": "App-only: read a validated local HTML file as UTF-8 text for sandboxed rendering.",
                "inputSchema": {
                    "type": "object",
                    "properties": {"docId": {"type": "string"}},
                    "required": ["docId"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_open_blob",
                "title": "Open Host File Blob",
                "description": "App-only: cache and preview a base64 file blob read via antigravity-file://.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "blobBase64": {"type": "string"},
                        "mode": {"type": "string", "enum": ["auto", "rendered", "structured"]},
                    },
                    "required": ["name", "blobBase64"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_find_recent_by_name",
                "title": "Find Recent File By Name",
                "description": "App-only: check if a matching filename exists in recently opened files.",
                "inputSchema": {
                    "type": "object",
                    "properties": {"name": {"type": "string"}},
                    "required": ["name"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_list_recent",
                "title": "List Recent Files",
                "description": "App-only: list recently previewed local Office files and environment status.",
                "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_open_external",
                "title": "Open With Default App",
                "description": "App-only: open a validated Office file in the operating system default application.",
                "inputSchema": {
                    "type": "object",
                    "properties": {"docId": {"type": "string"}},
                    "required": ["docId"],
                    "additionalProperties": False,
                },
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_open_native_dialog",
                "title": "Open Native File Picker",
                "description": "App-only: open a native OS file picker dialog (macOS) for choosing a local Office file.",
                "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
                "_meta": {"ui": {"visibility": ["app"]}},
            },
            {
                "name": "app_clear_cache",
                "title": "Clear Render Cache",
                "description": "App-only: clear cached rendered PDFs and page images.",
                "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
                "_meta": {"ui": {"visibility": ["app"]}},
            },
        ]

    @staticmethod
    def _ok_result(text: str, structured: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "content": [{"type": "text", "text": text}],
            "structuredContent": structured,
            "isError": False,
        }

    @staticmethod
    def _err_result(text: str, structured: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        res: Dict[str, Any] = {
            "content": [{"type": "text", "text": text}],
            "isError": True,
        }
        if structured is not None:
            res["structuredContent"] = structured
        return res

    def _call_tool(self, name: str, args: Dict[str, Any]) -> Dict[str, Any]:
        if name == "preview_office_file":
            raw_path = (args.get("path") or "").strip()
            mode = args.get("mode") or "auto"
            page = args.get("page") or 1
            if not raw_path:
                env = get_env_status(self.data_dir)
                recent = self.store.list_recent()
                payload = {"ok": True, "doc": None, "recent": recent, "env": env}
                return self._ok_result(
                    f"已打开 Office 本地预览面板（高保真渲染：{'可用' if env['highFidelityAvailable'] else '不可用，将使用文本/表格模式'}；最近记录 {len(recent)} 条）。",
                    payload,
                )
            payload = self.store.open_document(raw_path, mode=mode, initial_page=page)
            if not payload["ok"]:
                return self._ok_result(f"无法预览：{payload['error']}", payload)
            doc = payload["doc"]
            msg = (
                f"已在右侧栏打开「{doc['name']}」（{doc['sizeLabel']}，"
                f"模式：{doc['activeMode']}"
                + (f"，共 {doc['pageCount']} 页" if doc.get("pageCount") else "")
                + "）。"
            )
            return self._ok_result(msg, payload)

        if name in ("view_office_file", "view_html_file"):
            file_obj = args.get("file") or {}
            fname = str(file_obj.get("name", ""))
            furi = str(file_obj.get("resourceUri", ""))
            payload = {
                "ok": True,
                "file": {"name": fname, "resourceUri": furi},
                "recent": self.store.list_recent(),
                "env": get_env_status(self.data_dir),
            }
            return self._ok_result(f"正在打开「{fname or '文件'}」预览…", payload)

        if name == "office_preview_env_status":
            env = get_env_status(self.data_dir)
            lines = [
                f"平台：{env['platform']} | Python {env['python']}",
                f"LibreOffice：{env['soffice'] or '未检测到'}",
                f"PDF 转图后端：{env['pdfBackend']}",
                f"高保真预览：{'就绪' if env['highFidelityAvailable'] else '未就绪（可回退纯 Python 文本/表格预览）'}",
                f"缓存占用：{env['cacheDocs']} 份 / {env['cacheSize']}",
            ]
            if env["hints"]:
                lines.extend([f"提示：{h}" for h in env["hints"]])
            return self._ok_result("\n".join(lines), env)

        if name == "app_get_page":
            doc_id = str(args.get("docId", ""))
            page = max(1, int(args.get("page", 1)))
            thumb = bool(args.get("thumb", False))
            data, err = self.store.get_page_data_url(doc_id, page, thumb=thumb)
            if err or not data:
                return self._err_result(err or "无法读取页面。", {"ok": False, "error": err})
            return self._ok_result(f"page {page}", {"ok": True, **data})

        if name == "app_get_structured":
            doc_id = str(args.get("docId", ""))
            entry = self.store.get_entry(doc_id)
            if not entry:
                return self._err_result("文档不存在或已移动。", {"ok": False, "error": "文档不存在或已移动。"})
            try:
                parsed = parse_structured(entry["path"])
                return self._ok_result(f"parsed {entry['name']}", {"ok": True, "docId": doc_id, **parsed})
            except Exception as exc:
                return self._err_result(f"解析失败：{exc}", {"ok": False, "error": str(exc)})

        if name == "app_open_path":
            raw_path = str(args.get("path", "")).strip()
            mode = str(args.get("mode", "auto"))
            payload = self.store.open_document(raw_path, mode=mode, initial_page=1)
            return self._ok_result("ok" if payload["ok"] else payload.get("error", "error"), payload)

        if name == "app_get_html":
            doc_id = str(args.get("docId", ""))
            entry = self.store.get_entry(doc_id)
            if not entry:
                return self._err_result("文件不存在或已移动。", {"ok": False, "error": "文件不存在或已移动。"})
            ext = Path(entry["path"]).suffix.lower()
            if ext not in HTML_EXTS:
                return self._err_result("不是 HTML 文件。", {"ok": False, "error": "不是 HTML 文件。"})
            try:
                raw = Path(entry["path"]).read_bytes()
                if len(raw) > 10 * 1024 * 1024:
                    return self._err_result("HTML 文件超过 10 MB 预览上限，请用系统浏览器打开。", {"ok": False, "error": "HTML 文件超过 10 MB 预览上限。"})
                text = None
                for enc in ("utf-8-sig", "utf-8", "gb18030", "latin-1"):
                    try:
                        text = raw.decode(enc)
                        break
                    except UnicodeDecodeError:
                        continue
                if text is None:
                    text = raw.decode("utf-8", errors="replace")
                return self._ok_result(f"html {entry['name']}", {"ok": True, "docId": doc_id, "html": text, "bytes": len(raw)})
            except Exception as exc:
                return self._err_result(f"读取失败：{exc}", {"ok": False, "error": str(exc)})

        if name == "app_open_blob":
            fname = str(args.get("name", ""))
            blob_b64 = str(args.get("blobBase64", ""))
            mode = str(args.get("mode", "auto"))
            payload = self.store.open_blob(fname, blob_b64, mode=mode)
            return self._ok_result("ok" if payload["ok"] else payload.get("error", "error"), payload)

        if name == "app_find_recent_by_name":
            fname = str(args.get("name", ""))
            match = self.store.find_recent_by_name(fname)
            return self._ok_result("ok", {"ok": True, "match": match, "env": get_env_status(self.data_dir)})

        if name == "app_list_recent":
            return self._ok_result(
                "recent list",
                {"ok": True, "recent": self.store.list_recent(), "env": get_env_status(self.data_dir)},
            )

        if name == "app_open_external":
            doc_id = str(args.get("docId", ""))
            entry = self.store.get_entry(doc_id)
            if not entry:
                return self._err_result("文档记录已失效。", {"ok": False, "error": "文档记录已失效。"})
            real_path, err = validate_office_path(entry["path"])
            if err or not real_path:
                return self._err_result(err or "路径校验失败。", {"ok": False, "error": err})
            try:
                sysname = platform.system()
                if sysname == "Darwin":
                    subprocess.Popen(["open", real_path], shell=False)
                elif sysname == "Windows":
                    os.startfile(real_path)  # type: ignore[attr-defined]
                else:
                    subprocess.Popen(["xdg-open", real_path], shell=False)
                return self._ok_result("已用系统默认应用打开。", {"ok": True})
            except Exception as exc:
                return self._err_result(f"打开失败：{exc}", {"ok": False, "error": str(exc)})

        if name == "app_open_native_dialog":
            if platform.system() != "Darwin":
                return self._ok_result(
                    "picker unsupported",
                    {"ok": False, "error": "当前系统暂不支持弹窗选文件，请直接粘贴本地绝对路径。"},
                )
            script = (
                'POSIX path of (choose file with prompt "选择要预览的本地 Office 或 HTML 文件" '
                'of type {"pptx","ppt","ppsx","odp","docx","doc","odt","xlsx","xlsm","xls","ods","csv","tsv","html","htm"})'
            )
            try:
                res = subprocess.run(
                    ["osascript", "-e", script],
                    shell=False,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
                if res.returncode != 0:
                    # User cancelled dialog is normal
                    return self._ok_result("cancelled", {"ok": False, "cancelled": True})
                chosen = res.stdout.strip()
                if not chosen:
                    return self._ok_result("cancelled", {"ok": False, "cancelled": True})
                return self._ok_result("selected", {"ok": True, "path": chosen})
            except Exception as exc:
                return self._ok_result("picker error", {"ok": False, "error": f"无法打开文件选择器：{exc}"})

        if name == "app_clear_cache":
            out = self.store.clear_cache()
            return self._ok_result(
                f"已清理 {out['clearedDocs']} 份缓存。",
                {"ok": True, **out, "env": get_env_status(self.data_dir)},
            )

        return self._err_result(f"未知工具：{name}")

    def handle_request(self, msg: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        method = msg.get("method", "")
        msg_id = msg.get("id")
        params = msg.get("params") or {}

        # Notifications have no id
        if msg_id is None:
            return None

        try:
            if method == "initialize":
                req_ver = params.get("protocolVersion")
                proto = req_ver if req_ver in SUPPORTED_PROTOCOL_VERSIONS else "2025-06-18"
                return {
                    "jsonrpc": "2.0",
                    "id": msg_id,
                    "result": {
                        "protocolVersion": proto,
                        "capabilities": {
                            "tools": {"listChanged": False},
                            "resources": {"subscribe": False, "listChanged": False},
                        },
                        "serverInfo": {
                            "name": SERVER_NAME,
                            "version": SERVER_VERSION,
                        },
                    },
                }

            if method == "ping":
                return {"jsonrpc": "2.0", "id": msg_id, "result": {}}

            if method == "tools/list":
                return {"jsonrpc": "2.0", "id": msg_id, "result": {"tools": self._tool_defs()}}

            if method == "tools/call":
                tname = params.get("name", "")
                targs = params.get("arguments") or {}
                result = self._call_tool(tname, targs)
                return {"jsonrpc": "2.0", "id": msg_id, "result": result}

            if method == "resources/list":
                return {
                    "jsonrpc": "2.0",
                    "id": msg_id,
                    "result": {
                        "resources": [
                            {
                                "uri": APP_URI,
                                "name": "Office 本地预览器",
                                "description": "Interactive viewer UI for local PPTX, DOCX, XLSX, CSV, and ODF files.",
                                "mimeType": "text/html;profile=mcp-app",
                                "_meta": {
                                    "ui": {
                                        "prefersBorder": False,
                                        "csp": {
                                            "connectDomains": [],
                                            "resourceDomains": [],
                                            "frameDomains": [],
                                            "baseUriDomains": [],
                                        },
                                    }
                                },
                            }
                        ]
                    },
                }

            if method == "resources/read":
                uri = params.get("uri", "")
                if uri != APP_URI:
                    return {
                        "jsonrpc": "2.0",
                        "id": msg_id,
                        "error": {"code": -32002, "message": f"Resource not found: {uri}"},
                    }
                html = self.html_path.read_text(encoding="utf-8")
                return {
                    "jsonrpc": "2.0",
                    "id": msg_id,
                    "result": {
                        "contents": [
                            {
                                "uri": APP_URI,
                                "mimeType": "text/html;profile=mcp-app",
                                "text": html,
                                "_meta": {
                                    "ui": {
                                        "prefersBorder": False,
                                        "csp": {
                                            "connectDomains": [],
                                            "resourceDomains": [],
                                            "frameDomains": [],
                                            "baseUriDomains": [],
                                        },
                                    }
                                },
                            }
                        ]
                    },
                }

            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "error": {"code": -32601, "message": f"Method not found: {method}"},
            }
        except Exception as exc:
            log(f"Unhandled error in {method}: {exc}")
            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "error": {"code": -32603, "message": str(exc)},
            }

    def send(self, payload: Dict[str, Any]) -> None:
        line = json.dumps(payload, ensure_ascii=False)
        with self._write_lock:
            sys.stdout.write(line + "\n")
            sys.stdout.flush()

    def serve_forever(self) -> None:
        for raw_line in sys.stdin:
            line = raw_line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError as exc:
                log(f"Invalid JSON: {exc}")
                continue
            if not isinstance(msg, dict):
                continue
            resp = self.handle_request(msg)
            if resp is not None:
                self.send(resp)


def main() -> None:
    parser = argparse.ArgumentParser(description="Local Office Preview MCP App server")
    parser.add_argument(
        "--data-dir",
        default=str(Path.home() / ".cache" / "office-preview-plugin"),
        help="Persistent cache and recent-files directory",
    )
    parser.add_argument(
        "--html-path",
        default=str(Path(__file__).resolve().parent.parent / "ui" / "app.html"),
        help="Path to the bundled single-file MCP App HTML",
    )
    args = parser.parse_args()
    data_dir = Path(os.path.expanduser(args.data_dir))
    html_path = Path(os.path.expanduser(args.html_path))
    data_dir.mkdir(parents=True, exist_ok=True)
    server = OfficePreviewMCPServer(data_dir=data_dir, html_path=html_path)
    server.serve_forever()


if __name__ == "__main__":
    main()
