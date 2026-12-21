#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PLUGINS_ROOT="${ANTIGRAVITY_PLUGINS_DIR:-$HOME/.gemini/config/plugins}"
PLUGIN_NAME="office-preview"
TARGET_DIR="${PLUGINS_ROOT}/${PLUGIN_NAME}"
INSTALL_LIBREOFFICE=0

for arg in "$@"; do
  case "$arg" in
    --with-libreoffice)
      INSTALL_LIBREOFFICE=1
      ;;
    -h|--help)
      echo "Usage: bash ./install.sh [--with-libreoffice]"
      echo "  --with-libreoffice   Automatically install headless LibreOffice via Homebrew (macOS) if missing"
      exit 0
      ;;
  esac
done

echo "==> [1/4] Checking Node.js & dependencies in ${REPO_DIR}..."
cd "${REPO_DIR}"
if [ ! -d "node_modules" ]; then
  if [ -f "package-lock.json" ]; then
    npm ci --no-audit --no-fund
  else
    npm install --no-audit --no-fund
  fi
fi

if [ -f "node_modules/esbuild/install.js" ] && [ ! -f "node_modules/esbuild/bin/esbuild" ]; then
  node node_modules/esbuild/install.js || true
fi

echo "==> [2/4] Building Sidecar & MCP App bundles..."
npm run build

if [ "${INSTALL_LIBREOFFICE}" -eq 1 ]; then
  if [ ! -x "/Applications/LibreOffice.app/Contents/MacOS/soffice" ] && ! command -v soffice >/dev/null 2>&1; then
    if command -v brew >/dev/null 2>&1; then
      echo "==> Installing LibreOffice via Homebrew for 100%-fidelity PPT/DOC rendering..."
      HOMEBREW_NO_AUTO_UPDATE=1 brew install --cask libreoffice
    else
      echo "WARN: Homebrew not found; please install LibreOffice manually for high-fidelity .ppt/.doc PDF conversion."
    fi
  fi
fi

echo "==> [3/4] Assembling zero-node_modules runtime package..."
mkdir -p "${PLUGINS_ROOT}"
STAGE_DIR="${PLUGINS_ROOT}/.${PLUGIN_NAME}.stage-$$"
rm -rf "${STAGE_DIR}"
mkdir -p \
  "${STAGE_DIR}/assets" \
  "${STAGE_DIR}/lib" \
  "${STAGE_DIR}/mcp/dist" \
  "${STAGE_DIR}/sidecars/viewer/public" \
  "${STAGE_DIR}/skills/office-preview" \
  "${STAGE_DIR}/vendor/pdfjs/build"

cp "${REPO_DIR}/plugin.json" "${REPO_DIR}/mcp_config.json" "${REPO_DIR}/README.md" "${REPO_DIR}/LICENSE" "${STAGE_DIR}/"
cp -R "${REPO_DIR}/assets/." "${STAGE_DIR}/assets/"
cp -R "${REPO_DIR}/lib/." "${STAGE_DIR}/lib/"
cp -R "${REPO_DIR}/mcp/dist/." "${STAGE_DIR}/mcp/dist/"
cp "${REPO_DIR}/sidecars/viewer/sidecar.json" "${REPO_DIR}/sidecars/viewer/main.mjs" "${STAGE_DIR}/sidecars/viewer/"
cp -R "${REPO_DIR}/sidecars/viewer/public/." "${STAGE_DIR}/sidecars/viewer/public/"
cp -R "${REPO_DIR}/skills/office-preview/." "${STAGE_DIR}/skills/office-preview/"

# Copy only PDF.js runtime CJK cmaps, standard fonts, and worker (no node_modules needed!)
cp "${REPO_DIR}/node_modules/pdfjs-dist/build/pdf.worker.mjs" "${STAGE_DIR}/vendor/pdfjs/build/"
cp -R "${REPO_DIR}/node_modules/pdfjs-dist/cmaps" "${STAGE_DIR}/vendor/pdfjs/"
cp -R "${REPO_DIR}/node_modules/pdfjs-dist/standard_fonts" "${STAGE_DIR}/vendor/pdfjs/"

echo "==> [4/4] Syncing in-place to ${TARGET_DIR} (preserving active sidecar directory inodes)..."
mkdir -p "${TARGET_DIR}"
rsync -a --delete "${STAGE_DIR}/" "${TARGET_DIR}/"
rm -rf "${STAGE_DIR}"

# Gracefully recycle any old sidecar worker running this plugin's main.mjs so language_server
# (`restart_policy: "always"`) immediately respawns it with the newly installed code.
if command -v lsof >/dev/null 2>&1; then
  STALE_PIDS="$(lsof -F pn -d cwd 2>/dev/null | awk '
    /^p/ { pid = substr($0, 2) }
    /^n/ {
      dir = substr($0, 2)
      if (index(dir, "office-preview") > 0 && index(dir, "/sidecars/viewer") > 0) print pid
    }
  ' | sort -u)"
  for spid in ${STALE_PIDS}; do
    if ps -p "${spid}" -o command= 2>/dev/null | grep -q "main\.mjs"; then
      kill -TERM "${spid}" 2>/dev/null || true
      echo "↻ Recycled sidecar worker PID ${spid} (auto-respawning with latest bundle)."
    fi
  done
fi

if [ -x "/Applications/LibreOffice.app/Contents/MacOS/soffice" ] || command -v soffice >/dev/null 2>&1; then
  echo "✔ LibreOffice headless engine detected (high-fidelity PPT/PPTX/DOC/DOCX -> PDF enabled)."
else
  echo "ℹ Tip: Run 'brew install --cask libreoffice' (or 'bash ./install.sh --with-libreoffice') to enable 100%-fidelity .ppt/.pptx/.doc PDF rendering."
fi

echo "✔ Installed '${PLUGIN_NAME}' to ${TARGET_DIR} (works in both Antigravity.app & 哈基米.app)!"
