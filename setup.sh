#!/usr/bin/env bash
# One-click cross-platform setup for `elem-edu-pptx` Antigravity Plugin & Creative Engine (v6.0)
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$REPO_ROOT"

echo "=== [1/4] Installing Node.js vector & PPTX packages ==="
npm install --no-audit --no-fund

echo "=== [2/4] Installing Python OOXML & audit dependencies ==="
python3 -m pip install -r requirements.txt --quiet || pip install -r requirements.txt --quiet

echo "=== [3/4] Generating 1080p textures & elementary education vector vault ==="
node "$REPO_ROOT/02_engine_and_tools/build_asset_vault.js"

echo "=== [4/4] Installing elem-edu-pptx Antigravity Plugin (with Smart Prompt Injection) ==="
PLUGIN_DST="$HOME/.gemini/config/plugins/elem-edu-pptx"
rm -rf "$PLUGIN_DST"
mkdir -p "$PLUGIN_DST"

for ITEM in plugin.json README.md hooks.json assets hooks rules agents skills; do
  if [ -e "$REPO_ROOT/$ITEM" ]; then
    cp -R "$REPO_ROOT/$ITEM" "$PLUGIN_DST/$ITEM"
  fi
done

printf "%s" "$REPO_ROOT" > "$PLUGIN_DST/.workspace_path"
for SKILL in "elem-edu-pptx" "video-deep-learner"; do
  if [ -d "$PLUGIN_DST/skills/$SKILL" ]; then
    printf "%s" "$REPO_ROOT" > "$PLUGIN_DST/skills/$SKILL/.workspace_path"
  fi
  if [ -d "$HOME/.gemini/config/skills/$SKILL" ]; then
    rm -rf "$HOME/.gemini/config/skills/$SKILL"
  fi
done
echo "  -> Installed full Antigravity Plugin to $PLUGIN_DST"

TARGETS=("$HOME/.agents/skills")
if [ -d "$HOME/.claude" ]; then
  TARGETS+=("$HOME/.claude/skills")
fi
for ROOT in "${TARGETS[@]}"; do
  for SKILL in "elem-edu-pptx" "video-deep-learner"; do
    DST="$ROOT/$SKILL"
    mkdir -p "$DST"
    cp -R "$REPO_ROOT/skills/$SKILL/"* "$DST/"
    printf "%s" "$REPO_ROOT" > "$DST/.workspace_path"
  done
done

echo ""
echo "All set! Plugin elem-edu-pptx v6.0 (Prompt Injection + 108-Source Vault + Next-Gen Visuals) is active."
