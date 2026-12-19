#!/usr/bin/env bash
set -euo pipefail

SRC_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_DIR="${HOME}/.gemini/config/plugins/office-preview"

echo "Installing office-preview plugin to: ${TARGET_DIR}"
mkdir -p "${TARGET_DIR}/server" "${TARGET_DIR}/ui" "${TARGET_DIR}/assets" "${TARGET_DIR}/skills/office-preview"

cp "${SRC_DIR}/plugin.json" "${TARGET_DIR}/plugin.json"
cp "${SRC_DIR}/mcp_config.json" "${TARGET_DIR}/mcp_config.json"
cp "${SRC_DIR}/README.md" "${TARGET_DIR}/README.md"
cp "${SRC_DIR}/LICENSE" "${TARGET_DIR}/LICENSE"
cp "${SRC_DIR}/assets/logo.svg" "${TARGET_DIR}/assets/logo.svg"
cp "${SRC_DIR}/server/office_preview_server.py" "${TARGET_DIR}/server/office_preview_server.py"
cp "${SRC_DIR}/ui/app.html" "${TARGET_DIR}/ui/app.html"
cp "${SRC_DIR}/skills/office-preview/SKILL.md" "${TARGET_DIR}/skills/office-preview/SKILL.md"
chmod +x "${TARGET_DIR}/server/office_preview_server.py"

echo "Done!"
echo "Open Antigravity -> Plugins (Installed) to manage 'Office 本地预览'."
echo "Note: if the desktop UI does not immediately show the new directory, refresh or restart the app."
