"""Office-Live most (autor David Rot, od 2.2.0 součást instalace – install.ps1 -ServerKey): server.py (Word) a excel_server.py (Excel) v přihlášené relaci uživatele, dosažitelné ze SSH.

Proč: Word ve Windows vidí přes COM (GetActiveObject) jen proces ve STEJNÉ relaci. SSH relace je jiná
(síťové přihlášení), takže server.py spuštěný přímo z SSH Word nenajde.

Most běží v relaci uživatele (naplánovaná úloha při přihlášení, LogonType Interactive), poslouchá jen na
127.0.0.1 a pro každé spojení spustí vlastní server.py, jehož stdin/stdout přeposílá. Spojení se prokazuje
klíčem ze souboru bridge.key (čte jen uživatel). Klientem je wl_connect.py (vynucený příkaz SSH klíče serveru
v authorized_keys: command="…wl_connect.py",restrict). Úlohu „Office-Live most“ zakládá install.ps1.
Hlavička spojení: „<klíč> <role> [word|excel|ppt]“ (bez třetího pole = word, kvůli starším klientům).
"""
import hmac
import os
import socket
import subprocess
import sys
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
PORT = 47614
KEY_FILE = os.path.join(HERE, "bridge.key")
LOG = os.path.join(HERE, "state", "bridge.log")
ROLES = {"", "watcher", "agent"}
SERVERS = {"word": "server.py", "excel": "excel_server.py", "ppt": "ppt_server.py"}


def log(msg):
    try:
        os.makedirs(os.path.dirname(LOG), exist_ok=True)
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {msg}\n")
    except Exception:
        pass


def python_exe():
    py = sys.executable
    if py.lower().endswith("pythonw.exe"):
        py = py[:-5] + ".exe"
    return py


def read_header(conn):
    buf = b""
    while not buf.endswith(b"\n"):
        ch = conn.recv(1)
        if not ch or len(buf) > 200:
            return None
        buf += ch
    return buf.strip().split(b" ")


def pump(src_read, dst_write, on_end):
    try:
        while True:
            data = src_read()
            if not data:
                break
            dst_write(data)
    except Exception:
        pass
    finally:
        on_end()


def handle(conn, addr, key):
    conn.settimeout(10)
    hdr = read_header(conn)
    if not hdr or not hmac.compare_digest(hdr[0], key):
        log(f"odmítnuto spojení {addr}")
        conn.close()
        return
    role = hdr[1].decode("ascii", "replace") if len(hdr) > 1 else ""
    if role not in ROLES:
        role = ""
    which = hdr[2].decode("ascii", "replace") if len(hdr) > 2 else "word"
    if which not in SERVERS or not os.path.exists(os.path.join(HERE, SERVERS[which])):
        log(f"odmítnuto: neznámý server {which!r}")
        conn.close()
        return
    conn.settimeout(None)
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    if role:
        env["WORD_LIVE_ROLE"] = role
    err = open(os.path.join(HERE, "state", "server-stderr.log"), "ab")
    p = subprocess.Popen([python_exe(), os.path.join(HERE, SERVERS[which])], cwd=HERE, env=env,
                         stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=err,
                         creationflags=0x08000000)  # CREATE_NO_WINDOW
    log(f"spojení pid={p.pid} {which} role={role or '-'}")

    def end_in():
        try:
            p.stdin.close()
        except Exception:
            pass

    def end_out():
        try:
            conn.shutdown(socket.SHUT_RDWR)
        except Exception:
            pass

    def write_in(data):
        p.stdin.write(data)
        p.stdin.flush()

    t1 = threading.Thread(target=pump, args=(lambda: conn.recv(65536), write_in, end_in), daemon=True)
    t2 = threading.Thread(target=pump, args=(lambda: p.stdout.read1(65536), conn.sendall, end_out), daemon=True)
    t1.start()
    t2.start()
    t1.join()
    try:
        p.wait(timeout=10)
    except subprocess.TimeoutExpired:
        p.kill()
    t2.join(timeout=5)
    conn.close()
    err.close()
    log(f"konec pid={p.pid} rc={p.returncode}")


def main():
    with open(KEY_FILE, "rb") as f:
        key = f.read().strip()
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        srv.bind(("127.0.0.1", PORT))
    except OSError:
        return  # most už běží
    srv.listen(8)
    log(f"most naslouchá na 127.0.0.1:{PORT} (pid {os.getpid()}, relace {os.environ.get('SESSIONNAME', '?')})")
    while True:
        conn, addr = srv.accept()
        threading.Thread(target=handle, args=(conn, addr, key), daemon=True).start()


if __name__ == "__main__":
    main()
