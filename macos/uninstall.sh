#!/bin/bash
# Office-Live – odinstalace na macOS: odebere registraci z ~/.claude.json a smaže ~/.claude/tools/office-live
# (včetně venv). Pokyn v ~/.claude/CLAUDE.md ponechá – případně ho smažte ručně.
set -euo pipefail
TH="${1:-$HOME}"
DEST="$TH/.claude/tools/office-live"
PYX="$DEST/venv/bin/python"
[ -x "$PYX" ] || PYX="$(command -v python3 || true)"
CC="$(command -v claude || true)"
if [ -n "$CC" ] && [ "$TH" = "$HOME" ]; then
  "$CC" mcp remove --scope user word-live >/dev/null 2>&1 || true
fi
if [ -n "$PYX" ] && [ -f "$DEST/register.py" ] && [ -f "$TH/.claude.json" ]; then
  "$PYX" "$DEST/register.py" remove "$TH/.claude.json"
else
  echo "Registraci odeberte ručně: v $TH/.claude.json smažte položku mcpServers.word-live"
fi
if [ -n "$PYX" ] && [ -f "$DEST/register.py" ] && [ -f "$TH/.codex/config.toml" ]; then
  "$PYX" "$DEST/register.py" codex-remove "$TH/.codex/config.toml" word-live
fi
pkill -f "(word|office)_live_tray.py" 2>/dev/null || true
rm -f "$TH/Library/LaunchAgents/cz.zcu.word-live.plist" "$TH/Library/LaunchAgents/cz.zcu.office-live.plist"
rm -rf "$DEST"
echo "Smazáno $DEST. Změna se projeví v nové session Claude Code."
