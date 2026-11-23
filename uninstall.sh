#!/bin/bash
# word-live – odinstalace na macOS: odebere registraci z ~/.claude.json a smaže ~/.claude/tools/word-live
# (včetně venv). Pokyn v ~/.claude/CLAUDE.md ponechá – případně ho smažte ručně.
set -euo pipefail
TH="${1:-$HOME}"
DEST="$TH/.claude/tools/word-live"
PYX="$DEST/venv/bin/python"
[ -x "$PYX" ] || PYX="$(command -v python3 || true)"
if [ -n "$PYX" ] && [ -f "$DEST/register.py" ] && [ -f "$TH/.claude.json" ]; then
  "$PYX" "$DEST/register.py" remove "$TH/.claude.json"
else
  echo "Registraci odeberte ručně: v $TH/.claude.json smažte položku mcpServers.word-live"
fi
pkill -f "word_live_tray.py" 2>/dev/null || true
rm -f "$TH/Library/LaunchAgents/cz.zcu.word-live.plist"
rm -rf "$DEST"
echo "Smazáno $DEST. Změna se projeví v nové session Claude Code."
