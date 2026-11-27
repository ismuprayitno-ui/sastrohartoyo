"""
Server lokal untuk halaman Rekap Wuling.

Kenapa perlu ini?
-----------------
Kalau RekapWuling-V3.html dibuka dengan double-click (alamat file:///...),
browser MEMBLOKIR pengambilan data ke server (aturan CORS), sehingga muncul
"Failed to fetch".

Script ini menjalankan web server kecil di komputer ini dan meneruskan
permintaan /bbn/... ke server asli. Hasilnya halaman bisa dipakai tanpa
upload ke server.

Cara pakai:
    python jalankan-lokal.py
atau klik dua kali: Jalankan-Rekap.bat

Opsi:
    python jalankan-lokal.py --port 8080
    python jalankan-lokal.py --no-browser
    set REKAP_UPSTREAM=http://wuling.ikin.co.id
"""

import os
import socket
import sys
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPSTREAM = os.environ.get("REKAP_UPSTREAM", "http://13.67.47.76").rstrip("/")

PAGE = os.environ.get("REKAP_PAGE", "")

# Dicoba berurutan kalau --page tidak diberikan.
KANDIDAT_HALAMAN = [
    "RekapWuling.html",
    "RekapWuling-BARU.html",
    "RekapWuling-LAMA.html",
    "RekapWuling-V3.html",
]


def pilih_halaman(diminta=None):
    if diminta:
        return diminta
    if PAGE:
        return PAGE
    for nama in KANDIDAT_HALAMAN:
        if os.path.isfile(os.path.join(BASE_DIR, nama)):
            return nama
    return KANDIDAT_HALAMAN[0]


def ambil_arg(nama, default=None):
    if nama in sys.argv:
        i = sys.argv.index(nama)
        if i + 1 < len(sys.argv):
            return sys.argv[i + 1]
    return default


class RekapHandler(SimpleHTTPRequestHandler):
    server_version = "RekapLokal/1.0"

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def log_message(self, fmt, *args):
        sys.stdout.write("  %s\n" % (fmt % args))

    def _is_proxy(self):
        return self.path.startswith("/bbn/")

    def _nama_lokal(self):
        """Pakai file lokal untuk /bbn/tagihan/... : halaman HTML dan folder js/."""
        if not self.path.startswith("/bbn/tagihan/"):
            return None

        sisa = self.path.split("?")[0][len("/bbn/tagihan/"):].strip("/")
        if not sisa or sisa.startswith(".") or ".." in sisa:
            return None

        kandidat = os.path.normpath(os.path.join(BASE_DIR, sisa.replace("/", os.sep)))
        if not kandidat.startswith(BASE_DIR + os.sep):
            return None
        if os.path.isfile(kandidat):
            return sisa
        return None

    def do_GET(self):
        if self._is_proxy():
            nama = self._nama_lokal()
            if nama:
                sys.stdout.write("  [lokal] /bbn/tagihan/%s\n" % nama)
                self.path = "/" + nama
                super().do_GET()
            else:
                self._proxy()
        else:
            super().do_GET()

    def do_HEAD(self):
        if self._is_proxy():
            nama = self._nama_lokal()
            if nama:
                self.path = "/" + nama
                super().do_HEAD()
            else:
                self._proxy(head_only=True)
        else:
            super().do_HEAD()

    def do_POST(self):
        if self._is_proxy():
            self._proxy()
        else:
            self.send_error(405, "Method Not Allowed")

    def _proxy(self, head_only=False):
        url = UPSTREAM + self.path
        data = None

        if self.command in ("POST", "PUT", "PATCH"):
            panjang = int(self.headers.get("Content-Length") or 0)
            data = self.rfile.read(panjang) if panjang else b""

        req = urllib.request.Request(url, data=data, method=self.command)
        ctype = self.headers.get("Content-Type")
        if ctype:
            req.add_header("Content-Type", ctype)
        req.add_header("Accept", self.headers.get("Accept") or "*/*")

        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                body = b"" if head_only else resp.read()
                self.send_response(resp.status)
                ct = resp.headers.get("Content-Type")
                if ct:
                    self.send_header("Content-Type", ct)
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                if not head_only:
                    self.wfile.write(body)

        except urllib.error.HTTPError as e:
            body = b"" if head_only else (e.read() or b"")
            self.send_response(e.code)
            ct = e.headers.get("Content-Type") if e.headers else None
            if ct:
                self.send_header("Content-Type", ct)
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            if not head_only:
                self.wfile.write(body)

        except Exception as e:
            pesan = ("Tidak bisa menghubungi %s\n\n%s" % (UPSTREAM, e)).encode("utf-8")
            self.send_response(502)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", str(len(pesan)))
            self.end_headers()
            if not head_only:
                self.wfile.write(pesan)


def cari_port(mulai=8080, maks=8099):
    for p in range(mulai, maks + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return 0


def main():
    port_arg = ambil_arg("--port")
    port = int(port_arg) if port_arg else cari_port()

    if not port:
        print("Tidak ada port kosong (8080-8099). Tutup aplikasi lain lalu coba lagi.")
        return 1

    halaman = pilih_halaman(ambil_arg("--page"))

    if not os.path.isfile(os.path.join(BASE_DIR, halaman)):
        print('File "%s" tidak ditemukan di folder ini:' % halaman)
        print("  " + BASE_DIR)
        return 1

    server = ThreadingHTTPServer(("127.0.0.1", port), RekapHandler)
    alamat = "http://127.0.0.1:%d/%s" % (port, halaman)

    print("=" * 70)
    print("  REKAP WULING - server lokal")
    print("=" * 70)
    print("  Buka di browser : %s" % alamat)
    print("  Sumber data     : %s" % UPSTREAM)
    print("")
    print("  Jangan tutup jendela ini selama memakai rekap.")
    print("  Tekan Ctrl+C untuk berhenti.")
    print("=" * 70)
    print("")

    if "--no-browser" not in sys.argv:
        def buka():
            time.sleep(0.8)
            webbrowser.open(alamat)
        threading.Thread(target=buka, daemon=True).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nBerhenti. Jendela boleh ditutup.")
    finally:
        server.server_close()

    return 0


if __name__ == "__main__":
    sys.exit(main())
