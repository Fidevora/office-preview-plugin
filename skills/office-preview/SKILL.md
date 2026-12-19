---
name: office-preview
description: 在 Antigravity 右侧辅助栏直接预览本地 Microsoft Office / OpenDocument / CSV / 单文件 HTML 文档（.pptx/.ppt/.odp/.docx/.doc/.odt/.xlsx/.xlsm/.ods/.csv/.tsv/.html/.htm），解决右侧栏无法打开二进制办公文档或把 HTML 显示成源码的问题。当用户要求预览、查看、翻页本地 PPT、Word、Excel、HTML，或诊断本地预览环境时触发。
---

# Office 本地预览

Antigravity 右侧栏默认不支持直接渲染 `.pptx` / `.docx` / `.xlsx` 等压缩格式文档。本插件通过本地 MCP App 提供可视化预览器（无需联网、零数据外传）。

## 何时调用

- 用户生成或指向了一个本地 `.pptx` / `.ppt` / `.ppsx` / `.odp` / `.docx` / `.doc` / `.odt` / `.xlsx` / `.xlsm` / `.ods` / `.csv` / `.tsv` 文件，并希望直接预览、打开、查看效果或翻页。
- 用户刚收到你生成的演示文稿/表格/Word 报告，需要立刻在右侧栏浏览。
- 用户询问本机是否具备高保真 Office 预览能力（LibreOffice + PDF 渲染器）。

## 推荐调用

1. **在右侧栏打开文件**：调用 `office-preview_viewer` 的 `preview_office_file` 工具，传入 `{"path": "<绝对路径>"}`（可选 `mode`: `"auto"` / `"rendered"` / `"structured"`）。
2. **仅打开预览器（浏览最近文件或手动填路径）**：调用 `preview_office_file` 不传 `path`（`{}`）。
3. **诊断本机渲染环境**：调用 `office_preview_env_status` 检查 LibreOffice (`soffice`)、PDF 渲染后端与可用解析库。

## 交互提示

- 本插件已注册 Antigravity `file` 查看器入口：用户在对话框或文件树直接点击 **≤ 10 MB** 的 `.pptx` / `.docx` / `.xlsx` / `.csv` / `.odf` 链接时会自动接管并在右侧栏渲染预览。
- 超过 **10 MB** 的大文件受宿主直读上限约束，在生成成品交付给用户时，可主动调用一次 `preview_office_file`（传绝对路径 `path`，支持最大 150 MB）直接把成品展现在右侧栏，同时保留原始 `file://` 路径供系统默认软件编辑。
- 若本机未安装 LibreOffice，插件仍会自动回退为纯 Python 文本/表格预览模式，并在界面顶部明确提示如何安装 LibreOffice 以启用高保真幻灯片排版渲染。
