#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILLS_DIR="$HOME/.claude/skills"
AGENTS_SKILLS_DIR="$HOME/.agents/skills"

mkdir -p "$SKILLS_DIR" "$AGENTS_SKILLS_DIR"

for skill in "$REPO_DIR"/*/; do
  [ -f "$skill/SKILL.md" ] || continue
  name="$(basename "$skill")"
  ln -sfn "$skill" "$SKILLS_DIR/$name"
  ln -sfn "$skill" "$AGENTS_SKILLS_DIR/$name"
  chmod +x "$skill/run.sh" 2>/dev/null || true
  echo "[INSTALLED] $name -> $SKILLS_DIR/$name"
done

echo "完成。重启 Claude Code 后即可在全局使用。"
