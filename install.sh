#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_SRC="${SCRIPT_DIR}/editorial-sci-slides"
TARGET="antigravity-global"
WORKSPACE_DIR=""

usage() {
  cat <<EOF
Usage: bash install.sh [--target antigravity-global|workspace|claude-global] [--dir <workspace_path>]

Targets:
  antigravity-global  Install into ~/.gemini/config/skills/editorial-sci-slides (default)
  workspace           Install into <workspace_path>/.agents/skills/editorial-sci-slides
  claude-global       Install into ~/.claude/skills/editorial-sci-slides
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --target)
      TARGET="$2"
      shift 2
      ;;
    --dir)
      WORKSPACE_DIR="$2"
      shift 2
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "Unknown option: $1" >&2
      usage
      exit 1
      ;;
  esac
done

case "$TARGET" in
  antigravity-global)
    DEST="${HOME}/.gemini/config/skills/editorial-sci-slides"
    ;;
  claude-global)
    DEST="${HOME}/.claude/skills/editorial-sci-slides"
    ;;
  workspace)
    if [[ -z "$WORKSPACE_DIR" ]]; then
      echo "[ERROR] --dir <workspace_path> is required when --target workspace" >&2
      exit 1
    fi
    DEST="${WORKSPACE_DIR%/}/.agents/skills/editorial-sci-slides"
    ;;
  *)
    echo "[ERROR] Invalid target: $TARGET" >&2
    exit 1
    ;;
esac

mkdir -p "$(dirname "$DEST")"
rm -rf "$DEST"
cp -R "$SKILL_SRC" "$DEST"
chmod +x "$DEST"/scripts/*.py

echo "[OK] Installed skill 'editorial-sci-slides' -> $DEST"
echo "     Start a new conversation (or reload skills) for the agent to discover it."
