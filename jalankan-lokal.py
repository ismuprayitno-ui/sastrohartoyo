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
    python jalankan-lokal.py --page proses/view-tagihan-sj.html \
        --open "/bbn/tagihan/proses/view-tagihan-sj.html?inv=INV-..."
    set REKAP_UPSTREAM=http://wuling.ikin.co.id
"""

import base64
import json
import os
import re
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


# ====================== OCR untuk "PDF ke Excel" ======================
# Halaman PdfKeExcel.html mengirim gambar tabel (PNG base64) ke /ocr,
# lalu menerima daftar kata beserta posisinya. Mesin OCR dimuat sekali.

_ocr = {"reader": None, "lock": threading.Lock(), "galat": None}


def _muat_ocr():
    """Muat model easyocr sekali saja (butuh ±15-20 detik pertama kali)."""
    if _ocr["reader"] is not None:
        return _ocr["reader"]
    try:
        import easyocr
    except Exception as e:  # noqa: BLE001
        _ocr["galat"] = "easyocr belum terpasang (%s). Jalankan: pip install easyocr" % e
        return None
    try:
        _ocr["reader"] = easyocr.Reader(["en"], gpu=False, verbose=False)
        _ocr["galat"] = None
    except Exception as e:  # noqa: BLE001
        _ocr["galat"] = "Gagal memuat model easyocr: %s" % e
        return None
    return _ocr["reader"]


def _buat_gambar(data_url):
    m = re.match(r"^data:image/[a-zA-Z+]+;base64,(.*)$", data_url or "", re.S)
    if not m:
        raise ValueError("Gambar tidak dikenali (harus data:image/...;base64,...)")
    return base64.b64decode(m.group(1))


def _jalankan_ocr(png, allowlist=None):
    import io

    import numpy as np
    from PIL import Image

    reader = _muat_ocr()
    if reader is None:
        raise RuntimeError(_ocr["galat"] or "Mesin OCR tidak tersedia")

    gambar = Image.open(io.BytesIO(png)).convert("RGB")
    opsi = {"detail": 1, "paragraph": False}
    if allowlist:
        opsi["allowlist"] = allowlist
    with _ocr["lock"]:
        hasil = reader.readtext(np.array(gambar), **opsi)

    kata = []
    for bbox, teks, yakin in hasil:
        xs = [p[0] for p in bbox]
        ys = [p[1] for p in bbox]
        kata.append({
            "t": teks,
            "c": round(float(yakin), 4),
            "x0": round(float(min(xs)), 1),
            "y0": round(float(min(ys)), 1),
            "x1": round(float(max(xs)), 1),
            "y1": round(float(max(ys)), 1),
        })
    return kata


class RekapHandler(SimpleHTTPRequestHandler):
    server_version = "RekapLokal/1.0"

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def log_message(self, fmt, *args):
        sys.stdout.write("  %s\n" % (fmt % args))

    def _kirim_json(self, kode, isi):
        body = json.dumps(isi, ensure_ascii=False).encode("utf-8")
        self.send_response(kode)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _layani_ocr(self):
        t0 = time.time()
        try:
            panjang = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            panjang = 0
        if panjang <= 0:
            return self._kirim_json(400, {"ok": False, "error": "Isi permintaan kosong"})
        if panjang > 40 * 1024 * 1024:
            return self._kirim_json(413, {"ok": False, "error": "Gambar terlalu besar (maks 40 MB)"})

        try:
            muatan = json.loads(self.rfile.read(panjang).decode("utf-8"))
            png = _buat_gambar(muatan.get("image"))
            allowlist = muatan.get("allowlist")
            if allowlist and not re.match(r"^[0-9A-Za-z.,\- ]{1,40}$", str(allowlist)):
                allowlist = None
            kata = _jalankan_ocr(png, allowlist)
        except Exception as e:  # noqa: BLE001
            import traceback
            traceback.print_exc()
            return self._kirim_json(503, {"ok": False, "error": str(e)})

        lama = int((time.time() - t0) * 1000)
        sys.stdout.write("  [ocr] %d kata, %d ms\n" % (len(kata), lama))
        return self._kirim_json(200, {"ok": True, "words": kata, "ms": lama})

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
        jalur = self.path.split("?")[0]
        if jalur == "/ocr/cek":
            try:
                import importlib.util
                ada = importlib.util.find_spec("easyocr") is not None
            except Exception:  # noqa: BLE001
                ada = False
            return self._kirim_json(200, {
                "ok": True,
                "easyocr": ada,
                "siap": _ocr["reader"] is not None,
                "catatan": _ocr["galat"],
            })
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
        jalur = self.path.split("?")[0]
        if jalur == "/ocr":
            return self._layani_ocr()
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

    # --open memungkinkan membuka URL lain di server lokal yang sama,
    # misalnya halaman tagihan dengan parameter ?inv=...
    tujuan = ambil_arg("--open") or alamat
    if tujuan.startswith("/"):
        tujuan = "http://127.0.0.1:%d%s" % (port, tujuan)
    elif "://" not in tujuan:
        tujuan = "http://127.0.0.1:%d/%s" % (port, tujuan)

    print("=" * 70)
    print("  REKAP WULING - server lokal")
    print("=" * 70)
    print("  Buka di browser : %s" % tujuan)
    print("  Sumber data     : %s" % UPSTREAM)
    print("")
    print("  Jangan tutup jendela ini selama memakai rekap.")
    print("  Tekan Ctrl+C untuk berhenti.")
    print("=" * 70)
    print("")

    if "--no-browser" not in sys.argv:
        def buka():
            time.sleep(0.8)
            webbrowser.open(tujuan)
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
