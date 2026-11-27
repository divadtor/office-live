# word-live – AI agent Claude živě ve Wordu (a v Excelu)

Claude Code čte a upravuje dokumenty **otevřené v Microsoft Wordu** – jako sledované změny podepsané
`Claude<iniciály>` (např. ClaudeMS). Úkoly mu zadáte i **komentářem ve Wordu** (`@Claude zkrať tento odstavec`):
ikona Word-Live ho převezme, agent ho provede a odpoví do vlákna komentáře.

**Novinka 1.8.0 – excel-live:** na Windows totéž pro sešity otevřené v Excelu (čtení, zápis hodnot a vzorců, komentáře); Excel nemá sledované změny, proto každou úpravu agenta zapíše do listu `ClaudeLog` a umí ji vrátit.

## ⬇️ Stáhnout (nejnovější verze)

| | Balíček | Instalace | Stav |
|---|---|---|---|
| **Windows 10/11** | [**word-live-windows.zip**](https://github.com/martinsirovy/word-live/releases/latest/download/word-live-windows.zip) | rozbalit → dvakrát kliknout na `install.cmd` | ověřeno |
| **macOS** | [**word-live-macos.zip**](https://github.com/martinsirovy/word-live/releases/latest/download/word-live-macos.zip) | rozbalit → v Terminálu `bash install.sh` | beta, ověřeno na Macu |

Potřebujete desktopový Word, [Claude Code](https://claude.com/claude-code) a Python 3.10+ (na Windows ho
instalátor v případě potřeby nabídne sám). Aktualizace = stáhnout a nainstalovat znovu, nastavení zůstane.
Všechny verze a seznam změn: [Releases](https://github.com/martinsirovy/word-live/releases).

## 🎬 Návodné video (2 min)
[Česky](https://github.com/martinsirovy/word-live/releases/latest/download/word-live-navod.mp4) ·
[English](https://github.com/martinsirovy/word-live/releases/latest/download/word-live-guide-en.mp4)

## 📖 Návod
Podrobný návod (instalace, použití, úkoly v komentářích, ikona Word-Live, Claude Code přes SSH, bezpečnost,
řešení potíží): **[docs/navod.md](docs/navod.md)** – stejný text je v každém balíčku jako `README.md`.

## 🗂️ Co je kde v repozitáři

| Složka | Obsah |
|---|---|
| [`windows/`](windows) | verze pro Windows: server `server.py` (Word přes COM), `excel_server.py` (Excel přes COM), instalátor `install.cmd` / `install.ps1`, `uninstall.ps1` |
| [`macos/`](macos) | verze pro Mac: server `server_mac.py` (Word přes AppleScript), `install.sh`, `uninstall.sh`, test `selftest_mac.py` |
| [`common/`](common) | společné pro obě: ikona Word-Live a hlídač komentářů `word_live_tray.py`, `register.py`, `selftest.py`, pokyn pro CLAUDE.md |
| [`docs/`](docs) | návod |
| `build.py` | sestaví balíčky `dist/word-live-windows.zip` a `dist/word-live-macos.zip` (= soubory platformy + common + návod) |

## English
word-live lets Claude Code edit documents that are open in Microsoft Word, live, as tracked changes signed
`Claude<initials>`. Assign tasks via Word comments (`@Claude …`) – the Word-Live tray icon picks them up, runs
Claude Code in the background and replies in the comment thread. Windows (COM) and macOS (AppleScript); Claude Code
may also run on a remote server over SSH. Download the zip for your system above and watch the
[English video guide](https://github.com/martinsirovy/word-live/releases/latest/download/word-live-guide-en.mp4).
Detailed documentation is in Czech ([docs/navod.md](docs/navod.md)).

---
Autor: Martin Sirový (FEL ZČU) · opravy a ověření verze pro Mac: David Rot · vytvořeno s pomocí Claude Code
