#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILLS_DIR="$HOME/.claude/skills"
AGENTS_SKILLS_DIR="$HOME/.agents/skills"
CODEX_SKILLS_DIR="${CODEX_HOME:-$HOME/.codex}/skills"

mkdir -p "$SKILLS_DIR" "$AGENTS_SKILLS_DIR" "$CODEX_SKILLS_DIR"

install_link() {
  local target="$1" src="$2"
  if [ -d "$target" ] && [ ! -L "$target" ]; then
    local backup="${target}.bak-$(date +%Y%m%d%H%M%S)"
    mv "$target" "$backup"
    echo "[BACKUP] $target -> $backup"
  fi
  ln -sfn "$src" "$target"
}

for skill in "$REPO_DIR"/*/; do
  [ -f "$skill/SKILL.md" ] || continue
  name="$(basename "$skill")"
  install_link "$SKILLS_DIR/$name" "$skill"
  install_link "$AGENTS_SKILLS_DIR/$name" "$skill"
  install_link "$CODEX_SKILLS_DIR/$name" "$skill"
  chmod +x "$skill/run.sh" 2>/dev/null || true
  echo "[INSTALLED] $name -> $SKILLS_DIR/$name, $AGENTS_SKILLS_DIR/$name, $CODEX_SKILLS_DIR/$name"
done

echo "完成。重启 Claude Code / Codex 后即可在全局使用。"
