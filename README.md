# office-preview-plugin

一个专为 **Google Antigravity** 设计的轻量级本地 Office 文档预览插件（基于官方 MCP Apps 协议）。

解决 Antigravity 桌面端右侧栏无法直接打开 `.pptx` / `.docx` / `.xlsx` 等二进制办公文件的问题。**全程本机运行、零联网、零数据上传、服务端零第三方 Python 依赖。**

[English Summary](#english-summary)

---

## 核心特性

- **支持格式**：`.pptx` / `.ppt` / `.ppsx` / `.odp` / `.docx` / `.doc` / `.odt` / `.xlsx` / `.xlsm` / `.xls` / `.ods` / `.csv` / `.tsv` / `.html` / `.htm`
- **HTML 沙箱直点渲染**：点击聊天中的 `.html` / `.htm` 本地链接即可在右侧栏直接渲染网页（不再显示源码或需要另起本地 HTTP 服务），默认使用无同源权限的隔离 `srcdoc` 沙箱，支持一键切换「渲染网页 / 源码视图」及「JS 已开启 / 纯静态模式」，并可一键用系统浏览器打开。
- **双引擎智能切换**
  - **高保真页面模式**（检测到 LibreOffice 时自动启用）：将 PPT/Word/Excel 转为 PDF 并通过本机后端（macOS 原生 Swift PDFKit / Linux `pdftoppm` / PyMuPDF / pypdfium2）渲染分页图，支持缩略图导航、键盘翻页（`←`/`→`/`Space`/`Home`/`End`）、缩放与适应宽度。
  - **快速文本/表格模式**（纯 Python 标准库，无任何额外依赖也能用）：即时提取 PPT 每页文字与备注、Word 标题/段落/表格，以及交互式 Excel/CSV 多工作表搜索筛选视图。
- **对话框直接点击预览（`file` viewer 入口）**：自动接管 Antigravity 中点击的 `.pptx` / `.docx` / `.xlsx` / `.csv` / `.odf` 本地文件链接，直接在右侧栏打开为可视化预览页（受宿主 `antigravity-file://` 协议限制，直读单文件上限为 **10 MiB**；超过 10 MiB 的大文件仍可通过助手调用 `preview_office_file` 或在面板内「从访达选择…」无限制打开，最高支持 150 MiB）。
- **右侧栏与独立入口**：同时注册 `aux_pane`（侧边栏 `+` 菜单打开）与 `global` 入口，自动跟随宿主浅色/深色主题。
- **安全与隐私**：
  - 仅接受本地绝对路径且严格校验允许的 Office 文件后缀；拒绝网络 URL 与非法字符。
  - 全部外部命令均以参数数组形式调用（`shell=False`），无命令注入风险。
  - 前端 UI 全部使用 `textContent` 安全渲染，CSP 禁用一切外部网络访问（`connectDomains: []` / `resourceDomains: []`）。
  - 图片按页懒加载，避免大文件触发对话步骤 1 MiB 结果上限；缓存自动淘汰（默认 ≤20 份 / ≤250 MB）。
- **访达原生选文件 & 一键外部打开**：macOS 支持直接从访达选择本地文件；工具栏可一键调用 Keynote / PowerPoint / Word / Excel / WPS 打开原文件进行编辑。

## 一键安装

```bash
git clone https://github.com/Fidevora/office-preview-plugin.git
cd office-preview-plugin
chmod +x install.sh
./install.sh
```

安装完成后即可在 Antigravity 桌面端的 **插件 (Plugins) → 已安装 (Installed)** 中看到 **Office 本地预览**（若界面未及时刷新，重启一次桌面端即可）。

> **说明**：仓库已附带打包好的单文件前端 `ui/app.html`，**普通用户无需运行 `npm install` 或 `pip install`**。

### 可选：开启高保真排版渲染

- **macOS**：`brew install --cask libreoffice`（PDF 转图使用系统自带 Swift PDFKit，无需额外安装）
- **Ubuntu / Debian**：`sudo apt install libreoffice poppler-utils`
- **Windows**：安装 LibreOffice 并将其 `program` 目录加入 `PATH`；若命令行只有 `python` 而没有 `python3`，可将 `mcp_config.json` 中的 `"command"` 改为 `"python"` 并手动复制到 `%USERPROFILE%\.gemini\config\plugins\office-preview\`。

## 开发与重新打包 UI

如果你修改了 `web/src/` 中的界面源码：

```bash
cd web
npm install
npm run build   # 使用 esbuild 打包生成单文件 ../ui/app.html
```

运行测试：

```bash
python3 -m unittest discover -s tests -v
```

## 目录结构

```text
office-preview-plugin/
├── plugin.json                    # Antigravity 插件清单
├── mcp_config.json                # MCP 服务配置（使用 ${PLUGIN_ROOT} 与 ${PLUGIN_DATA}）
├── server/office_preview_server.py# 纯 Python 标准库 stdio MCP 服务
├── ui/app.html                    # 预打包单文件 MCP App 前端（@modelcontextprotocol/ext-apps）
├── web/                           # 前端源码与 esbuild 构建脚本
├── skills/office-preview/SKILL.md # 引导 Agent 自动调用预览工具的技能说明
├── assets/logo.svg                # 插件图标
├── tests/test_server.py           # 协议、解析与安全边界单测
├── install.sh                     # 安装到 ~/.gemini/config/plugins/office-preview/
└── LICENSE                        # MIT License
```

## 开源与安全说明

本仓库不包含任何个人路径、密钥、Token、私有数据或业务资料；可安全公开至 GitHub 并以 MIT 协议分发。

---

## English Summary

**office-preview-plugin** is a lightweight, privacy-first **Google Antigravity** MCP App plugin for previewing local Office documents (`.pptx`, `.ppt`, `.odp`, `.docx`, `.doc`, `.odt`, `.xlsx`, `.xlsm`, `.ods`, `.csv`, `.tsv`) directly inside the Antigravity side pane.

- **Zero external Python dependencies** (Python 3.9+ stdlib only) and **pre-bundled single-file UI** (`ui/app.html`) built with `@modelcontextprotocol/ext-apps`.
- **Dual-mode preview**: High-fidelity rendered slide/page images via LibreOffice + native PDF backend (macOS Swift PDFKit / `pdftoppm` / PyMuPDF / pypdfium2), plus instant pure-Python text/spreadsheet fallback.
- **Strict local sandbox**: No network access (empty CSP), `shell=False`, extension/realpath allowlist, XSS-safe DOM rendering, and per-page lazy loading.
- **Install**: Run `./install.sh` to copy the runtime bundle into `~/.gemini/config/plugins/office-preview/`.
- **License**: MIT.
