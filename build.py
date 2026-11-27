# -*- coding: utf-8 -*-
"""Sestaví instalační balíčky do dist/:
     word-live-windows.zip  (složka word-live-windows/: windows/* + common/* + README.md = docs/navod.md)
     word-live-macos.zip    (složka word-live-macos/:   macos/*   + common/* + README.md = docs/navod.md)
   Názvy jsou bez čísla verze – odkaz https://github.com/martinsirovy/word-live/releases/latest/download/<zip>
   tak vždy vede na nejnovější verzi. Použití:  python build.py"""
import os
import re
import time
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(ROOT, "dist")
PLATFORMS = {"windows": "windows", "macos": "macos"}


def version():
    with open(os.path.join(ROOT, "windows", "server.py"), encoding="utf-8") as f:
        return re.search(r'__version__ = "([^"]+)"', f.read()).group(1)


def files(platform):
    out = {}
    for folder in (platform, "common"):
        d = os.path.join(ROOT, folder)
        for name in sorted(os.listdir(d)):
            p = os.path.join(d, name)
            if os.path.isfile(p) and not name.endswith(".pyc"):
                out[name] = p
    out["README.md"] = os.path.join(ROOT, "docs", "navod.md")
    return out


def main():
    v = version()
    for name in ("windows/server.py", "macos/server_mac.py", "common/word_live_tray.py"):
        with open(os.path.join(ROOT, name), encoding="utf-8") as f:
            found = re.search(r'__version__ = "([^"]+)"', f.read()).group(1)
        assert found == v, f"{name}: verze {found} ≠ {v}"
    os.makedirs(DIST, exist_ok=True)
    for platform in PLATFORMS:
        zpath = os.path.join(DIST, f"word-live-{platform}.zip")
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for name, path in files(platform).items():
                zi = zipfile.ZipInfo(f"word-live-{platform}/{name}", date_time=time.localtime()[:6])
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.create_system = 3  # Unix – jinak macOS příznak spustitelnosti ignoruje
                zi.external_attr = (0o100755 if name.endswith(".sh") else 0o100644) << 16  # .sh spustitelné
                with open(path, "rb") as f:
                    z.writestr(zi, f.read())
        print(f"{zpath}  ({os.path.getsize(zpath) // 1024} kB, verze {v})")


if __name__ == "__main__":
    main()
