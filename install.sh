#!/usr/bin/env bash
# Safe, atomic installer & upgrader for editorial-sci-slides (PPT Masterpiece v1.1.0).
# Protects existing files by default; requires --upgrade to back up & replace, with rollback on failure.
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_NAME="editorial-sci-slides"
SKILL_SRC="${SCRIPT_DIR}/${SKILL_NAME}"
TARGET="antigravity-global"
WORKSPACE_DIR=""
UPGRADE=0

REQUIRED_FILES=(
  "SKILL.md"
  "requirements.txt"
  "scripts/validate_brief.py"
  "scripts/validate_blueprint.py"
  "scripts/inspect_template.py"
  "scripts/generate_backgrounds.py"
  "scripts/build_deck.py"
  "scripts/qa_audit.py"
  "scripts/render_slides.py"
)

usage() {
  cat <<'EOF'
Usage:
  bash install.sh [--target antigravity-global|workspace|claude-global] [--dir <workspace_path>] [--upgrade]

Options:
  --target   antigravity-global  Install into ~/.gemini/config/skills/editorial-sci-slides (default)
             workspace           Install into <workspace_path>/.agents/skills/editorial-sci-slides
             claude-global       Install into ~/.claude/skills/editorial-sci-slides
  --dir      Workspace root path (required when --target workspace)
  --upgrade  Safely back up existing installation and upgrade atomically (with rollback on error)
  -h, --help Show this help message

Manual Copy Note:
  If you prefer installing manually, copy the 'editorial-sci-slides/' folder into your
  agent's skills/ directory and back up any existing folder with the same name first.
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --target)
      if [[ $# -lt 2 ]]; then echo "[ERROR] --target requires a value." >&2; exit 1; fi
      TARGET="$2"
      shift 2
      ;;
    --dir)
      if [[ $# -lt 2 ]]; then echo "[ERROR] --dir requires a path." >&2; exit 1; fi
      WORKSPACE_DIR="$2"
      shift 2
      ;;
    --upgrade)
      UPGRADE=1
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "[ERROR] Unknown option: $1" >&2
      usage
      exit 1
      ;;
  esac
done

# 1. Validate source directory contains SKILL.md and required scripts
if [[ ! -d "$SKILL_SRC" ]]; then
  echo "[ERROR] Source skill directory not found: $SKILL_SRC" >&2
  exit 1
fi
for rel in "${REQUIRED_FILES[@]}"; do
  if [[ ! -f "${SKILL_SRC}/${rel}" ]]; then
    echo "[ERROR] Source skill missing required file: ${SKILL_SRC}/${rel}" >&2
    exit 1
  fi
done

# 2. Resolve destination path
case "$TARGET" in
  antigravity-global)
    DEST="${HOME}/.gemini/config/skills/${SKILL_NAME}"
    ;;
  claude-global)
    DEST="${HOME}/.claude/skills/${SKILL_NAME}"
    ;;
  workspace)
    if [[ -z "${WORKSPACE_DIR}" ]]; then
      echo "[ERROR] --dir <workspace_path> is required when --target workspace." >&2
      exit 1
    fi
    if [[ "${WORKSPACE_DIR}" == "/" ]]; then
      echo "[ERROR] Refusing to install into root directory '/'." >&2
      exit 1
    fi
    CLEAN_WS="${WORKSPACE_DIR%/}"
    if [[ -z "${CLEAN_WS}" ]]; then
      echo "[ERROR] Invalid workspace directory: '${WORKSPACE_DIR}'." >&2
      exit 1
    fi
    DEST="${CLEAN_WS}/.agents/skills/${SKILL_NAME}"
    ;;
  *)
    echo "[ERROR] Invalid target: ${TARGET}" >&2
    exit 1
    ;;
esac

# 3. Safety guards: empty path, root path, symlink target, source/dest overlap
if [[ -z "$DEST" || "$DEST" == "/" ]]; then
  echo "[ERROR] Refusing empty or root destination path: '${DEST}'" >&2
  exit 1
fi

if [[ -L "$DEST" ]]; then
  LINK_TARGET="$(readlink "$DEST" || true)"
  echo "[ERROR] Destination is a symlink pointing to '${LINK_TARGET}'. Refusing to modify symlink target." >&2
  echo "        Remove or update the symlink manually before installing." >&2
  exit 1
fi

PARENT_DIR="$(dirname "$DEST")"
mkdir -p "$PARENT_DIR"

ABS_SRC="$(cd "$SKILL_SRC" && pwd -P)"
ABS_PARENT="$(cd "$PARENT_DIR" && pwd -P)"
ABS_DEST="${ABS_PARENT}/$(basename "$DEST")"

if [[ "$ABS_SRC" == "$ABS_DEST" || "$ABS_DEST" == "$ABS_SRC/"* || "$ABS_SRC" == "$ABS_DEST/"* ]]; then
  echo "[ERROR] Source and destination paths overlap:" >&2
  echo "        Source: ${ABS_SRC}" >&2
  echo "        Dest:   ${ABS_DEST}" >&2
  exit 1
fi

# 4. Handle existing destination
EXISTING=0
if [[ -e "$ABS_DEST" ]]; then
  EXISTING=1
  if [[ "$UPGRADE" -ne 1 ]]; then
    echo "[STOP] Target directory already exists: ${ABS_DEST}" >&2
    echo "       Existing files were NOT modified." >&2
    echo "       Re-run with --upgrade to create a timestamped backup and upgrade safely." >&2
    exit 2
  fi
fi

# 5. Stage new copy into sibling temp directory & verify BEFORE touching existing installation
STAGE_DIR="${ABS_PARENT}/.${SKILL_NAME}.stage.$$.$(date +%s)"
cleanup_stage() {
  if [[ -d "$STAGE_DIR" ]]; then
    rm -rf "$STAGE_DIR"
  fi
}
trap cleanup_stage EXIT

mkdir -p "$STAGE_DIR"
if [[ "${PPT_INSTALL_SIMULATE_COPY_FAIL:-0}" == "1" ]]; then
  echo "[ERROR] Simulated copy failure during staging. Existing files remain untouched." >&2
  exit 3
fi

if ! cp -R "${ABS_SRC}/." "${STAGE_DIR}/"; then
  echo "[ERROR] Failed to copy files into staging directory. Existing files remain untouched." >&2
  exit 3
fi

chmod +x "${STAGE_DIR}"/scripts/*.py

# Verify staged copy integrity
for rel in "${REQUIRED_FILES[@]}"; do
  if [[ ! -f "${STAGE_DIR}/${rel}" ]]; then
    echo "[ERROR] Staged verification failed: missing ${rel}. Aborting without modifying target." >&2
    exit 3
  fi
done

# 6. First install vs Atomic Upgrade with Backup & Rollback
if [[ "$EXISTING" -eq 0 ]]; then
  mv "$STAGE_DIR" "$ABS_DEST"
  echo "[OK] Installed '${SKILL_NAME}' -> ${ABS_DEST}"
  echo "     Next: install Python dependencies with:"
  echo "       python3 -m pip install -r \"${ABS_DEST}/requirements.txt\""
  echo "     Then start a new agent conversation (or reload skills) to activate."
  exit 0
fi

# Compute unique non-colliding backup path
TS="$(date +%Y%m%d-%H%M%S)"
BACKUP_DIR="${ABS_DEST}.backup.${TS}"
SEQ=1
while [[ -e "$BACKUP_DIR" ]]; do
  BACKUP_DIR="${ABS_DEST}.backup.${TS}.${SEQ}"
  SEQ=$((SEQ + 1))
done

if ! mv "$ABS_DEST" "$BACKUP_DIR"; then
  echo "[ERROR] Failed to back up existing directory to ${BACKUP_DIR}. Aborting." >&2
  exit 4
fi

if [[ "${PPT_INSTALL_SIMULATE_ACTIVATE_FAIL:-0}" == "1" ]] || ! mv "$STAGE_DIR" "$ABS_DEST"; then
  echo "[ERROR] Failed to activate upgraded directory. Attempting rollback..." >&2
  if mv "$BACKUP_DIR" "$ABS_DEST"; then
    echo "[ROLLBACK OK] Restored previous installation at: ${ABS_DEST}" >&2
  else
    echo "[ROLLBACK FAILED] Could not restore automatically. Your backup is preserved at:" >&2
    echo "                  ${BACKUP_DIR}" >&2
  fi
  exit 5
fi

echo "[OK] Upgraded '${SKILL_NAME}' -> ${ABS_DEST}"
echo "     Previous version backed up at: ${BACKUP_DIR}"
echo "     Next: verify dependencies with:"
echo "       python3 -m pip install -r \"${ABS_DEST}/requirements.txt\""
echo "     Then start a new agent conversation (or reload skills) to reload."
