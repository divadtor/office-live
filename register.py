# -*- coding: utf-8 -*-
"""Přidá / odebere server word-live v ~/.claude.json (uživatelská úroveň Claude Code).
   register.py add <cesta .claude.json> <python.exe> <server.py>
   register.py remove <cesta .claude.json>
   register.py md <cesta CLAUDE.md> <claude-md-snippet.md>   (doplní / aktualizuje pokyn)"""
import json, os, shutil, sys, time

NAME = "word-live"


def load(path):
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        txt = f.read().strip()
    return json.loads(txt) if txt else {}


def save(path, data):
    if os.path.exists(path):
        bak = f"{path}.bak-wordlive-{time.strftime('%Y%m%d-%H%M%S')}"
        shutil.copy2(path, bak)
        print(f"   OK  záloha {bak}")
    tmp = path + ".tmp-wordlive"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def update_md(md, snippet_path):
    """Vloží sekci z claude-md-snippet.md do CLAUDE.md; existující sekci word-live nahradí novou verzí."""
    with open(snippet_path, encoding="utf-8") as f:
        snip = f.read().strip("\n") + "\n"
    marker = snip.splitlines()[0]
    old = ""
    if os.path.exists(md):
        with open(md, encoding="utf-8-sig") as f:
            old = f.read()
    lines = old.splitlines(keepends=True)
    start = next((i for i, l in enumerate(lines) if l.strip() == marker.strip()), None)
    if start is None:
        new = old + ("\n" if old and not old.endswith("\n") else "") + ("\n" if old else "") + snip
        msg = f"doplněno do {md}"
    else:
        end = next((j for j in range(start + 1, len(lines)) if lines[j].startswith("## ")), len(lines))
        tail = lines[end:]
        new = "".join(lines[:start]) + snip + ("\n" if tail else "") + "".join(tail)
        msg = f"pokyn v {md} aktualizován"
    if new == old:
        print("   OK  pokyn v CLAUDE.md je aktuální")
        return
    os.makedirs(os.path.dirname(md) or ".", exist_ok=True)
    if old:
        bak = f"{md}.bak-wordlive-{time.strftime('%Y%m%d-%H%M%S')}"
        shutil.copy2(md, bak)
        print(f"   OK  záloha {bak}")
    with open(md, "w", encoding="utf-8") as f:
        f.write(new)
    print(f"   OK  {msg}")


def main():
    action, path = sys.argv[1], sys.argv[2]
    if action == "md":
        return update_md(path, sys.argv[3])
    data = load(path)
    servers = data.setdefault("mcpServers", {})
    if action == "add":
        py, server = sys.argv[3], sys.argv[4]
        entry = {"type": "stdio", "command": py, "args": [server], "env": {"PYTHONIOENCODING": "utf-8"}}
        if servers.get(NAME) == entry:
            print("   OK  registrace je aktuální")
            return
        servers[NAME] = entry
        save(path, data)
        print(f"   OK  zaregistrováno v {path}")
    elif action == "remove":
        if NAME in servers:
            del servers[NAME]
            save(path, data)
            print(f"   OK  registrace odebrána z {path}")
        else:
            print("   OK  server nebyl zaregistrován")
    else:
        sys.exit(f"neznámá akce {action}")


if __name__ == "__main__":
    main()
