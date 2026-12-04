# -*- coding: utf-8 -*-
"""
Úplný test word-live na macOS. Vytvoří ve Wordu nový zkušební dokument, vyzkouší všechny nástroje
přes MCP a dokument zase zavře BEZ uložení. Vaše otevřené dokumenty nemění.

Spuštění:  ~/.claude/tools/office-live/venv/bin/python ~/.claude/tools/office-live/selftest_mac.py
Výstup (tabulku PASS/FAIL) pošlete autorovi nástroje.
"""
import asyncio, json, os, platform, subprocess, sys, time

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

HERE = os.path.dirname(os.path.abspath(__file__))
SERVER = os.path.join(HERE, "server_mac.py")
DOCNAME = None

MAKE_DOC = r'''
tell application "Microsoft Word"
  activate
  set d to make new document
  try
    set content of text object of d to "Testovací nadpis" & return & "První odstavec s textem smluvní výzkum." & return & "Druhý odstavec." & return & "Třetí odstavec ke smazání." & return & "" & return & "Konec."
    try
      set style of paragraph 1 of d to style heading1
    end try
    -- tabulka do sbaleného rozsahu na začátku předposledního odstavce: vložení do posledního odstavce
    -- (značka konce dokumentu) Word pro Mac zasekne (AppleEvent timeout) a pak spadne
    set wl_s to start of content of text object of paragraph 5 of d
    try
      make new table at d with properties {text object:(create range d start wl_s end wl_s), number of rows:2, number of columns:2}
    end try
  on error m number n
    -- příprava selhala: zkušební dokument nenechat otevřený (DOCNAME se v Pythonu nenastaví)
    try
      close d saving no
    end try
    error m number n
  end try
  return name of d
end tell
'''
CLOSE_DOC = r'''
on run argv
  tell application "Microsoft Word" to close document (item 1 of argv) saving no
end run
'''


IDENT = r'''
on run argv
  tell application "Microsoft Word"
    set un to ""
    try
      set un to user name
    end try
    return un & "|" & ((track revisions of document (item 1 of argv)) as string)
  end tell
end run
'''


def osa(script, *args):
    p = subprocess.run(["osascript", "-", *args], input=script, capture_output=True, text=True, encoding="utf-8")
    if p.returncode:
        raise RuntimeError(p.stderr.strip())
    return p.stdout.strip()


async def main():
    global DOCNAME
    print(f"macOS {platform.mac_ver()[0]}, Python {sys.version.split()[0]}")
    DOCNAME = osa(MAKE_DOC)
    print(f"Zkušební dokument: {DOCNAME}\n")
    results = []
    before = osa(IDENT, DOCNAME)
    params = StdioServerParameters(command=sys.executable, args=[SERVER], env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()

            async def call(name, **kw):
                t0 = time.time()
                res = await s.call_tool(name, kw)
                txt = " ".join(getattr(c, "text", "") for c in res.content)
                err = getattr(res, "is_error", getattr(res, "isError", False))
                results.append((name, "FAIL" if err else "PASS", f"{time.time() - t0:.1f}s", txt[:160].replace("\n", " ")))
                return None if err else txt

            await call("word_list_documents")
            await call("word_outline", doc=DOCNAME)
            await call("word_read", doc=DOCNAME, start=1, count=50)
            await call("word_find", text="smluvní výzkum", doc=DOCNAME)
            await call("word_get_selection", doc=DOCNAME)
            await call("word_replace_paragraph", paragraph=3, text="Druhý **upravený** odstavec.", doc=DOCNAME)
            await call("word_replace_text", find="smluvní výzkum", replace="SMLUVNÍ VÝZKUM", doc=DOCNAME, all_occurrences=True)
            await call("word_insert_paragraphs", after=3, paragraphs=["Vložený odstavec A.", "Vložený **B**."], doc=DOCNAME)
            await call("word_delete_paragraphs", first=6, doc=DOCNAME)
            await call("word_set_style", first=4, style="Normal", doc=DOCNAME)
            await call("word_read_table", table=1, doc=DOCNAME)
            await call("word_set_table_cell", table=1, row=1, column=1, text="**A1**", doc=DOCNAME)
            await call("word_add_table_row", table=1, cells=["X", "Y"], doc=DOCNAME)
            await call("word_add_comment", text="Testovací komentář", paragraph=2, doc=DOCNAME)
            await call("word_list_comments", doc=DOCNAME)
            await call("word_reply_comment", comment=1, text="Odpověď", doc=DOCNAME)
            await call("word_list_revisions", doc=DOCNAME)
            await call("word_read", doc=DOCNAME, start=1, count=50)
            # úprava, která skončí chybou: jméno uživatele ve Wordu se musí i tak vrátit
            await call("word_add_comment", text="nemá se vložit", anchor_text="TENTO TEXT V DOKUMENTU NENÍ",
                       paragraph=2, doc=DOCNAME)
            st, detail = results[-1][1], results[-1][3]
            results[-1] = ("word_add_comment (chyba)", "PASS" if st == "FAIL" and "nenalezen" in detail else "FAIL",
                           results[-1][2], detail)
            await call("word_replace_paragraph", paragraph=9999, text="x", doc=DOCNAME)
            st, detail = results[-1][1], results[-1][3]
            results[-1] = ("replace_paragraph (chyba)", "PASS" if st == "FAIL" else "FAIL", results[-1][2], detail)

    after = osa(IDENT, DOCNAME)
    results.append(("jméno+sledování vráceno", "PASS" if after == before else "FAIL", "",
                    f"před: {before}  po: {after}"))

    print(f"{'nástroj':28} {'výsledek':8} {'čas':6} detail")
    for n, st, t, d in results:
        print(f"{n:28} {st:8} {t:6} {d}")
    fails = sum(1 for _, st, _, _ in results if st == "FAIL")
    print(f"\nCelkem: {len(results) - fails} PASS, {fails} FAIL")


try:
    asyncio.run(main())
finally:
    if DOCNAME:
        try:
            osa(CLOSE_DOC, DOCNAME)
            print(f"Zkušební dokument {DOCNAME} zavřen bez uložení.")
        except Exception as e:  # noqa: BLE001
            print(f"Zkušební dokument zavřete ručně bez uložení ({e}).")
