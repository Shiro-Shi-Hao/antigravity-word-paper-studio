#!/usr/bin/env bash
# Word Paper Studio - macOS / Linux 一键安装脚本
# 支持本地克隆后运行（bash install.sh），也支持远程直接运行：
#   curl -fsSL https://raw.githubusercontent.com/Shiro-Shi-Hao/antigravity-word-paper-studio/main/install.sh | bash

set -euo pipefail

REPO_TAR="https://github.com/Shiro-Shi-Hao/antigravity-word-paper-studio/archive/refs/heads/main.tar.gz"
PLUGIN_DIR="${HOME}/.gemini/config/plugins/word-paper-studio"

echo "=== Installing Word Paper Studio for Antigravity ==="

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd || true)"
TMP_DIR=""
cleanup() {
  if [[ -n "${TMP_DIR}" && -d "${TMP_DIR}" ]]; then
    rm -rf "${TMP_DIR}"
  fi
}
trap cleanup EXIT

if [[ -n "${SCRIPT_DIR}" && -f "${SCRIPT_DIR}/server/main.py" ]]; then
  SRC_DIR="${SCRIPT_DIR}"
  echo "[1/4] Using local repository: ${SRC_DIR}"
else
  echo "[1/4] Downloading latest release from GitHub..."
  TMP_DIR="$(mktemp -d)"
  curl -fsSL "${REPO_TAR}" -o "${TMP_DIR}/repo.tar.gz"
  tar -xzf "${TMP_DIR}/repo.tar.gz" -C "${TMP_DIR}"
  SRC_DIR="$(find "${TMP_DIR}" -mindepth 1 -maxdepth 1 -type d | head -n 1)"
fi

echo "[2/4] Copying plugin files to ${PLUGIN_DIR} ..."
mkdir -p "${PLUGIN_DIR}/assets" "${PLUGIN_DIR}/rules" "${PLUGIN_DIR}/server" "${PLUGIN_DIR}/skills/word-paper-studio" "${PLUGIN_DIR}/ui"
cp "${SRC_DIR}/plugin.json" "${SRC_DIR}/README.md" "${SRC_DIR}/requirements.txt" "${PLUGIN_DIR}/"
cp "${SRC_DIR}/assets/logo.svg" "${PLUGIN_DIR}/assets/"
cp "${SRC_DIR}/rules/AGENTS.md" "${PLUGIN_DIR}/rules/"
cp "${SRC_DIR}/server/docx_engine.py" "${SRC_DIR}/server/main.py" "${PLUGIN_DIR}/server/"
cp "${SRC_DIR}/skills/word-paper-studio/SKILL.md" "${PLUGIN_DIR}/skills/word-paper-studio/"
cp "${SRC_DIR}/ui/app.html" "${SRC_DIR}/ui/card.html" "${SRC_DIR}/ui/app-with-deps.js" "${PLUGIN_DIR}/ui/"

echo "[3/4] Setting up Python virtual environment & dependencies..."
VENV_DIR="${PLUGIN_DIR}/.venv"
VENV_PY="${VENV_DIR}/bin/python"

if command -v uv >/dev/null 2>&1; then
  uv venv "${VENV_DIR}" --clear
  uv pip install --python "${VENV_PY}" -r "${PLUGIN_DIR}/requirements.txt"
elif command -v python3 >/dev/null 2>&1; then
  python3 -m venv "${VENV_DIR}"
  "${VENV_PY}" -m pip install --upgrade pip -q
  "${VENV_PY}" -m pip install -r "${PLUGIN_DIR}/requirements.txt"
else
  echo "Error: Python 3.10+ or uv is required." >&2
  exit 1
fi

echo "[4/4] Generating mcp_config.json..."
cat > "${PLUGIN_DIR}/mcp_config.json" <<EOF
{
  "mcpServers": {
    "word_studio": {
      "command": "${VENV_PY}",
      "args": [
        "\${PLUGIN_ROOT}/server/main.py",
        "--data-dir",
        "\${PLUGIN_DATA}"
      ],
      "env": {
        "PYTHONUTF8": "1",
        "PYTHONIOENCODING": "utf-8"
      }
    }
  }
}
EOF

echo ""
echo "Installation complete! Plugin path: ${PLUGIN_DIR}"
echo "Open Antigravity -> click '+' in the right side pane -> select 'Word 论文'."
