#!/usr/bin/env bash
set -euo pipefail

PLUGINS_ROOT="${ANTIGRAVITY_PLUGINS_DIR:-$HOME/.gemini/config/plugins}"
TARGET_DIR="${PLUGINS_ROOT}/office-preview"

if [ -e "${TARGET_DIR}" ]; then
  rm -rf "${TARGET_DIR}"
  echo "✔ Removed ${TARGET_DIR}"
else
  echo "ℹ Plugin directory ${TARGET_DIR} is not installed."
fi
