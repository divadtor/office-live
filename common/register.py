# -*- coding: utf-8 -*-
"""Přidá / odebere server word-live v ~/.claude.json (uživatelská úroveň Claude Code).
   register.py add <cesta .claude.json> <python.exe> <server.py> [jméno, výchozí word-live]
   register.py remove <cesta .claude.json> [jméno]
   register.py md <cesta CLAUDE.md> <claude-md-snippet.md>   (doplní / aktualizuje pokyn)"""
import hashlib, json, os, shutil, sys, time

NAME = "word-live"
NL = "\n"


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


# sekce word-live z dřívějších verzí instalátoru (beze změn uživatele) – smí se nahradit novou verzí
KNOWN_SNIPPETS = {"a793278fef86b9196c9986ebeb680fd8c7b0c5f7b9d8e8abe69ff9db6beba667"}  # 1.6.1


def _sha(text):
    return hashlib.sha256(text.replace("\r\n", NL).strip().encode("utf-8")).hexdigest()


def update_md(md, snippet_path):
    """Vloží sekci z claude-md-snippet.md do CLAUDE.md. Existující sekci word-live nahradí novou verzí jen
    tehdy, když ji zapsal instalátor a uživatel ji od té doby neupravil – ruční úpravy (osobní pravidla)
    se nepřepisují, jen se vypíše upozornění."""
    with open(snippet_path, encoding="utf-8") as f:
        snip = f.read().strip(NL) + NL
    marker = snip.splitlines()[0]
    stamp = os.path.join(os.path.dirname(md) or ".", ".word-live-md.sha256")  # otisk naposledy zapsané sekce
    old = ""
    if os.path.exists(md):
        with open(md, encoding="utf-8-sig") as f:
            old = f.read()
    lines = old.splitlines(keepends=True)
    start = next((i for i, l in enumerate(lines) if l.strip() == marker.strip()), None)
    if start is None:
        new = old + (NL if old and not old.endswith(NL) else "") + (NL if old else "") + snip
        msg = f"doplněno do {md}"
    else:
        end = next((j for j in range(start + 1, len(lines)) if lines[j].startswith("## ")), len(lines))
        current = "".join(lines[start:end])
        written = ""
        if os.path.exists(stamp):
            with open(stamp, encoding="utf-8") as f:
                written = f.read().strip()
        if _sha(current) == _sha(snip):
            print("   OK  pokyn v CLAUDE.md je aktuální")
            return
        if _sha(current) not in KNOWN_SNIPPETS | ({written} if written else set()):
            print(f"   !   sekce word-live v {md} je upravená ručně – ponechána beze změny "
                  f"(nové znění: {snippet_path})")
            return
        tail = lines[end:]
        new = "".join(lines[:start]) + snip + (NL if tail else "") + "".join(tail)
        msg = f"pokyn v {md} aktualizován"
    os.makedirs(os.path.dirname(md) or ".", exist_ok=True)
    if old:
        bak = f"{md}.bak-wordlive-{time.strftime('%Y%m%d-%H%M%S')}"
        shutil.copy2(md, bak)
        print(f"   OK  záloha {bak}")
    with open(md, "w", encoding="utf-8") as f:
        f.write(new)
    with open(stamp, "w", encoding="utf-8") as f:
        f.write(_sha(snip))
    print(f"   OK  {msg}")


def main():
    action, path = sys.argv[1], sys.argv[2]
    if action == "md":
        return update_md(path, sys.argv[3])
    name = (sys.argv[5] if action == "add" else sys.argv[3]) if len(sys.argv) > (5 if action == "add" else 3) else NAME
    data = load(path)
    servers = data.setdefault("mcpServers", {})
    if action == "add":
        py, server = sys.argv[3], sys.argv[4]
        entry = {"type": "stdio", "command": py, "args": [server], "env": {"PYTHONIOENCODING": "utf-8"}}
        if servers.get(name) == entry:
            print(f"   OK  registrace {name} je aktuální")
            return
        servers[name] = entry
        save(path, data)
        print(f"   OK  {name} zaregistrován v {path}")
    elif action == "remove":
        if name in servers:
            del servers[name]
            save(path, data)
            print(f"   OK  registrace {name} odebrána z {path}")
        else:
            print("   OK  server nebyl zaregistrován")
    else:
        sys.exit(f"neznámá akce {action}")


if __name__ == "__main__":
    main()
