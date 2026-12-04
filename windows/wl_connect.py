"""Klient mostu Office-Live (autor David Rot): vynucený příkaz SSH klíče serveru (command=… v authorized_keys,
resp. administrators_authorized_keys u správců); zakládá ho install.ps1 -ServerKey.

stdin/stdout SSH relace přepojí na server.py, který spustil most (wl_bridge.py) v relaci uživatele.
Roli (watcher/agent) a server (word/excel/ppt, výchozí word) předá hub jako „příkaz“ ssh, např. „excel agent“ –
sem dorazí v SSH_ORIGINAL_COMMAND.
"""
import msvcrt
import os
import socket
import sys
import threading

HERE = os.path.dirname(os.path.abspath(__file__))
PORT = 47614


def main():
    for fd in (0, 1):
        msvcrt.setmode(fd, os.O_BINARY)
    words = os.environ.get("SSH_ORIGINAL_COMMAND", "").split()
    role = next((w for w in words if w in ("watcher", "agent")), "")
    which = "excel" if "excel" in words else "ppt" if "ppt" in words else "word"
    with open(os.path.join(HERE, "bridge.key"), "rb") as f:
        key = f.read().strip()
    try:
        s = socket.create_connection(("127.0.0.1", PORT), timeout=5)
    except OSError:
        sys.stderr.write("Office-Live: most v relaci uživatele neběží (je uživatel přihlášený? "
                         "naplánovaná úloha „Office-Live most“)\n")
        sys.exit(1)
    s.settimeout(None)
    s.sendall(key + b" " + role.encode() + b" " + which.encode() + b"\n")

    def up():
        try:
            while True:
                data = os.read(0, 65536)
                if not data:
                    break
                s.sendall(data)
        except Exception:
            pass
        try:
            s.shutdown(socket.SHUT_WR)
        except Exception:
            pass

    threading.Thread(target=up, daemon=True).start()
    try:
        while True:
            data = s.recv(65536)
            if not data:
                break
            while data:
                data = data[os.write(1, data):]
    except Exception:
        pass


if __name__ == "__main__":
    main()
