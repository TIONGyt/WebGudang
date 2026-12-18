#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TOOLS_DIR="$ROOT_DIR/tools"
NODE_DIR="$TOOLS_DIR/node"
DATA_DIR="$ROOT_DIR/data"
GIT_CFG="$DATA_DIR/config/git-sync.json"

mkdir -p "$NODE_DIR" "$TOOLS_DIR/git" \
  "$DATA_DIR/users" "$DATA_DIR/master" "$DATA_DIR/gudang" \
  "$DATA_DIR/backups" "$DATA_DIR/config" "$DATA_DIR/logs" "$DATA_DIR/exports"

find_node() {
  if command -v node >/dev/null 2>&1; then command -v node; return 0; fi
  local p
  p=$(find "$NODE_DIR" -maxdepth 3 -type f -name "node" 2>/dev/null | head -n 1 || true)
  if [ -n "$p" ]; then echo "$p"; return 0; fi
  return 1
}

download_portable_node() {
  local ver="v22.14.0"
  local arch="x64"
  [ "$(uname -m)" = "aarch64" ] || [ "$(uname -m)" = "arm64" ] && arch="arm64"
  local os_tag="linux"
  [ "$(uname -s)" = "Darwin" ] && os_tag="darwin"
  local ext="tar.xz"
  [ "$os_tag" = "darwin" ] && ext="tar.gz"
  local url="https://nodejs.org/dist/${ver}/node-${ver}-${os_tag}-${arch}.${ext}"
  local archive="$NODE_DIR/node-portable.${ext}"
  echo "[INFO] Mengunduh Node.js Portable ($ver) ke tools/node/..."
  curl -fL "$url" -o "$archive"
  if [ "$ext" = "tar.xz" ]; then tar -xJf "$archive" -C "$NODE_DIR"; else tar -xzf "$archive" -C "$NODE_DIR"; fi
  rm -f "$archive"
}

if ! NODE_BIN=$(find_node); then
  download_portable_node
  NODE_BIN=$(find_node)
fi
export PATH="$(dirname "$NODE_BIN"):$PATH"

if [ ! -d "$ROOT_DIR/node_modules/express" ]; then
  echo "[INFO] Memasang paket aplikasi (npm install)..."
  (cd "$ROOT_DIR" && npm install)
fi

case "${1:-start}" in
  git-upload)
    (cd "$ROOT_DIR" && git add -A && git commit -m "${2:-Update WebGudang}" || true)
    (cd "$ROOT_DIR" && git push)
    ;;
  git-download)
    (cd "$ROOT_DIR" && git pull --ff-only)
    ;;
  start|*)
    echo "[INFO] Menjalankan WebGudang pada http://localhost:3000"
    cd "$ROOT_DIR"
    exec npm run dev
    ;;
esac
