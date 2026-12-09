#!/usr/bin/env bash
# One-click cross-platform setup for elem-edu-pptx (macOS / Linux / Git Bash)
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$REPO_ROOT"

echo "=== [1/4] Installing Node.js vector & PPTX packages ==="
npm install --no-audit --no-fund

echo "=== [2/4] Installing Python OOXML & audit dependencies ==="
python3 -m pip install -r requirements.txt --quiet || pip install -r requirements.txt --quiet

echo "=== [3/4] Generating 1080p textures & elementary education vector vault ==="
node "$REPO_ROOT/02_engine_and_tools/build_asset_vault.js"

echo "=== [4/4] Mounting skills into local AI Agent skill directories ==="
TARGETS=("$HOME/.gemini/config/skills" "$HOME/.agents/skills")
if [ -d "$HOME/.claude" ]; then
  TARGETS+=("$HOME/.claude/skills")
fi

for ROOT in "${TARGETS[@]}"; do
  for SKILL in "elem-edu-pptx" "video-deep-learner"; do
    DST="$ROOT/$SKILL"
    mkdir -p "$DST"
    cp -R "$REPO_ROOT/skills/$SKILL/"* "$DST/"
    printf "%s" "$REPO_ROOT" > "$DST/.workspace_path"
    echo "  -> Installed $SKILL to $DST"
  done
done

echo ""
echo "All set! elem-edu-pptx v3.0 is ready to build studio-grade presentations anywhere."
