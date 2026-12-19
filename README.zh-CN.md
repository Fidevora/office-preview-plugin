# Office & HTML Local Preview（Office 本地预览）

[![License: MIT](https://img.shields.io/badge/License-MIT-D96B27.svg)](LICENSE)
[![Release](https://img.shields.io/badge/Release-v0.3.1-2E6B30.svg)](https://github.com/Fidevora/office-preview-plugin/releases/tag/v0.3.1)
[![MCP App](https://img.shields.io/badge/Protocol-MCP%20Apps-634E40.svg)](https://antigravity.google/docs/mcp-apps)
[![Zero Python Deps](https://img.shields.io/badge/Python%20Deps-0%20(纯标准库)-2B5B84.svg)](#一键安装)

一个专为 **Google Antigravity** 设计的轻量级本地 Office 与单文件 HTML 预览插件（基于官方 MCP Apps 协议）。

解决 Antigravity 桌面端右侧栏无法直接打开 `.pptx` / `.docx` / `.xlsx` 等二进制办公文件，以及点击 `.html` 只显示源码的问题。**全程本机运行、零联网、零数据上传、服务端零第三方 Python 依赖。**

[English Documentation (README.md)](README.md) · [观看 35 秒高清 MP4 演示](https://github.com/Fidevora/office-preview-plugin/releases/download/v0.3.1/office-preview-demo.mp4)

---

## 实机界面演示

> 使用插件真实的 `ui/app.html` 前端与真实的 `office_preview_server.py` 后端输出，基于公开示例文件在模拟工作区壳中录制，不包含任何个人隐私数据。

![Office & HTML Local Preview 演示](assets/demo.gif)

---

## 核心特性

- **对话链接直接点击预览（`file` viewer 入口）**：
  - 支持 **Office**：`.pptx` / `.ppt` / `.ppsx` / `.odp` / `.docx` / `.doc` / `.odt` / `.xlsx` / `.xlsm` / `.xls` / `.ods` / `.csv` / `.tsv`
  - 支持 **网页**：`.html` / `.htm`
  - 受宿主 `antigravity-file://` 资源协议限制，聊天直点单文件上限为 **10 MiB**；超过 10 MiB 的大文件（最高 **150 MiB**）仍可让助手调用 `preview_office_file`，或在面板内点「从访达选择…」直接打开。
- **HTML 沙箱直点渲染**：
  - 默认使用无同源权限的隔离 `<iframe sandbox="allow-scripts" referrerpolicy="no-referrer" srcdoc="...">`，无需另起本地 HTTP 服务。
  - 工具栏一键切换 **渲染网页 / 源码视图**、**JS 已开启 / 纯静态模式**，并支持一键用系统默认浏览器打开。
- **双引擎智能切换**：
  - **高保真页面模式**（检测到 LibreOffice 时自动启用）：将 PPT/Word/Excel 转为 PDF 并通过本机后端（macOS 原生 Swift PDFKit / Linux `pdftoppm` / PyMuPDF / pypdfium2）渲染分页图，支持缩略图导航、键盘翻页（`←`/`→`/`Space`/`Home`/`End`）、缩放与适应宽度。
  - **快速文本/表格模式**（纯 Python 标准库，无任何额外依赖也能用）：即时提取 PPT 每页文字与备注、Word 标题/段落/表格，以及交互式 Excel/CSV 多工作表搜索筛选视图。
- **安全与隐私**：
  - CSP 禁用一切外部网络访问（`connectDomains: []` / `resourceDomains: []`）。
  - 仅接受本地允许后缀；防软链逃逸；全部外部命令均以参数数组调用（`shell=False`）；内置 ZIP 炸弹体积护栏（单条目 ≤ 32 MiB / 解压总量 ≤ 96 MiB）。
  - 前端 UI 全部使用 `textContent` 安全渲染；图片按页懒加载，缓存自动淘汰（默认 ≤ 20 份 / ≤ 250 MB）。
  - 自动跟随宿主浅色/深色主题。

---

## 界面截图

| 幻灯片预览 (`.pptx`) | 表格多工作表筛选 (`.xlsx`) | 沙箱 HTML 预览 (`.html`) |
| :---: | :---: | :---: |
| ![PPTX 预览](assets/screenshot-pptx.png) | ![XLSX 预览](assets/screenshot-xlsx.png) | ![HTML 预览](assets/screenshot-html.png) |

---

## 一键安装

普通用户**无需运行 `npm install` 或 `pip install`**，仓库已内置打包好的单文件前端 `ui/app.html`，后端仅依赖 Python 3.9+ 标准库。

### macOS / Linux

```bash
git clone https://github.com/Fidevora/office-preview-plugin.git
cd office-preview-plugin
chmod +x install.sh
./install.sh
```

安装完成后，在 Antigravity 桌面端的 **插件 (Plugins) → 已安装 (Installed)** 中即可看到 **Office & HTML Local Preview**（若点击文件仍打开源码/编辑器，重启一次桌面端刷新后缀接管缓存即可）。

### Windows（手动复制）

1. 安装 **Python 3.9+** 并加入 `PATH`。
2. 将 `plugin.json`、`mcp_config.json`、`server/`、`ui/`、`skills/`、`assets/` 复制到 `%USERPROFILE%\.gemini\config\plugins\office-preview\`。
3. 若命令行只有 `python` 而没有 `python3`，请将 `mcp_config.json` 中的 `"command": "python3"` 改为 `"command": "python"`。
4. 重启 Antigravity 桌面端。

### 可选：开启高保真排版渲染

- **macOS**：`brew install --cask libreoffice`（PDF 转图使用系统自带 Swift PDFKit，无需额外安装）
- **Ubuntu / Debian**：`sudo apt install libreoffice poppler-utils`
- **Windows**：安装 LibreOffice 并将其 `program` 目录加入 `PATH`。

---

## 开发与测试

```bash
# 修改 web/src/ 后重新打包单文件 UI
cd web && npm install && npm run build && cd ..

# 运行单元测试与 MCP 协议测试
python3 -m unittest discover -s tests -v

# 运行 Antigravity 官方严格校验
agy plugin validate --strict .
```

## 开源与安全说明

本仓库不包含任何个人路径、密钥、Token、私有数据或业务资料，以 [MIT License](LICENSE) 开源分发。
