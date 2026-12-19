# Office & HTML Local Preview

[![License: MIT](https://img.shields.io/badge/License-MIT-D96B27.svg)](LICENSE)
[![Release](https://img.shields.io/badge/Release-v0.3.1-2E6B30.svg)](https://github.com/Fidevora/office-preview-plugin/releases/tag/v0.3.1)
[![MCP App](https://img.shields.io/badge/Protocol-MCP%20Apps-634E40.svg)](https://antigravity.google/docs/mcp-apps)
[![Zero Python Deps](https://img.shields.io/badge/Python%20Deps-0%20(stdlib%20only)-2B5B84.svg)](#quick-install)

A lightweight, **local-first, privacy-first** plugin for **Google Antigravity** (built on the official MCP Apps protocol) that lets you click and preview local **Office documents** and **single-file HTML reports** directly inside the side pane.

**100% local · Zero uploads · Zero telemetry · Empty CSP network lock · Zero third-party Python dependencies.**

[简体中文文档 (README.zh-CN.md)](README.zh-CN.md) · [Watch Full MP4 Demo (35s)](https://github.com/Fidevora/office-preview-plugin/releases/download/v0.3.1/office-preview-demo.mp4)

---

## Live Demo

> Recorded using the real bundled `ui/app.html` frontend and real `office_preview_server.py` output on clean sample files in a simulated workspace shell.

![Office & HTML Local Preview Demo](assets/demo.gif)

---

## Why This Plugin?

By default, clicking `.pptx`, `.docx`, or `.xlsx` links opens an unsupported binary notice, and clicking `.html` files shows raw source code. **Office & HTML Local Preview** registers native Antigravity `file` viewer entrypoints so everyday deliverables open cleanly rendered right inside the auxiliary side pane.

- **Direct in-chat click preview** (`antigravity-file://` viewer):
  - **Office**: `.pptx` · `.ppt` · `.ppsx` · `.odp` · `.docx` · `.doc` · `.odt` · `.xlsx` · `.xlsm` · `.xls` · `.ods` · `.csv` · `.tsv`
  - **Web**: `.html` · `.htm`
  - Direct-click reads are capped at **10 MiB** by the host `antigravity-file://` resource protocol. For larger files (**up to 150 MiB**), ask the agent to call `preview_office_file` or pick the file directly inside the side pane (`Choose from Finder…` on macOS).
- **Dual-engine Office preview**:
  - **High-fidelity rendered mode** (auto-enabled when LibreOffice is installed): converts PPT/Word/Excel to PDF and renders sharp page images via macOS native Swift PDFKit, Linux `pdftoppm`, PyMuPDF, or pypdfium2 — with slide thumbnails, keyboard navigation (`←`/`→`/`Space`/`Home`/`End`), zoom, and fit-to-width.
  - **Instant zero-dependency fallback** (pure Python stdlib): extracts PPTX slide text & speaker notes, DOCX headings/paragraphs/tables, and an interactive multi-sheet XLSX/CSV table viewer with live search and filtering.
- **Opaque-origin sandboxed HTML preview**:
  - Renders single-file `.html`/`.htm` inside `<iframe sandbox="allow-scripts" referrerpolicy="no-referrer" srcdoc="...">` (no `allow-same-origin`, isolating the page from the MCP bridge).
  - One-click toolbar switches between **Rendered view / Source view** and **JS enabled / Static (JS-off) mode**, plus **Open in default browser**.
- **Privacy & security by default**:
  - Empty CSP (`connectDomains: []`, `resourceDomains: []`) blocks all external network requests.
  - Extension allowlist, symlink `realpath` checks, `shell=False` subprocess arrays only, and ZIP bomb limits (`32 MiB` per entry / `96 MiB` total).
  - Frontend DOM built with `textContent` only; lazy per-page image loading with automatic cache pruning (`≤ 20 files` / `≤ 250 MB`).
  - Automatic light/dark host theme matching.

> **Note on UI Language**: The bundled side-pane toolbar labels are currently in Simplified Chinese while the manifest and docs are in English/Chinese. English UI localization is planned for a future release.

---

## Screenshots

| Slide Deck (`.pptx`) | Spreadsheet Filter (`.xlsx`) | Sandboxed HTML (`.html`) |
| :---: | :---: | :---: |
| ![PPTX preview](assets/screenshot-pptx.png) | ![XLSX preview](assets/screenshot-xlsx.png) | ![HTML preview](assets/screenshot-html.png) |

---

## Quick Install

No `npm install` or `pip install` is required for end users — the single-file frontend (`ui/app.html`) is pre-bundled and the backend uses Python 3.9+ stdlib only.

### macOS & Linux

```bash
git clone https://github.com/Fidevora/office-preview-plugin.git
cd office-preview-plugin
chmod +x install.sh
./install.sh
```

Then check **Plugins → Installed** in the Antigravity desktop app to confirm **Office & HTML Local Preview** is enabled. If direct file clicks still open the raw editor, restart the Antigravity desktop app once to refresh the file-handler cache.

### Windows (Manual Copy)

1. Install **Python 3.9+** and ensure it is on `PATH`.
2. Copy `plugin.json`, `mcp_config.json`, `server/`, `ui/`, `skills/`, and `assets/` into `%USERPROFILE%\.gemini\config\plugins\office-preview\`.
3. If your shell provides `python` instead of `python3`, edit `"command": "python3"` in `mcp_config.json` to `"command": "python"`.
4. Restart Antigravity.

### Optional: High-Fidelity Office Rendering

- **macOS**: `brew install --cask libreoffice` (uses built-in Swift PDFKit — nothing else needed)
- **Ubuntu / Debian**: `sudo apt install libreoffice poppler-utils`
- **Windows**: Install LibreOffice and add its `program` folder to `PATH`.

---

## Development & Tests

Only needed if you modify `web/src/` or `server/office_preview_server.py`:

```bash
# Rebuild single-file UI bundle (ui/app.html)
cd web && npm install && npm run build && cd ..

# Run unit & MCP protocol tests
python3 -m unittest discover -s tests -v

# Strict Antigravity plugin validation
agy plugin validate --strict .
```

## Repository Layout

```text
office-preview-plugin/
├── plugin.json                      # Antigravity plugin manifest
├── mcp_config.json                  # MCP server config (${PLUGIN_ROOT} / ${PLUGIN_DATA})
├── server/office_preview_server.py  # Pure-Python stdlib stdio MCP server
├── ui/app.html                      # Pre-bundled single-file MCP App frontend
├── web/                             # Frontend source & esbuild build script
├── skills/office-preview/SKILL.md   # Skill guidance for agent invocations
├── assets/                          # Logo SVG, demo GIF, screenshots & social preview
├── tests/test_server.py             # Unit, parser, sandbox & protocol tests
├── install.sh                       # Local installer (~/.gemini/config/plugins/office-preview/)
├── README.zh-CN.md                  # Full Simplified Chinese documentation
└── LICENSE                          # MIT License
```

## Security & Open-Source Notice

This repository contains no personal paths, tokens, credentials, or private data. It is distributed under the [MIT License](LICENSE).
