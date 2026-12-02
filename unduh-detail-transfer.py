#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unduh semua detail transfer dari halaman:
    http://13.67.47.76/bbn/order/view-transfer.html

Alur:
1. Ambil daftar batch dari  /bbn/wfs.jsp?r=view.trans&q=ALL
2. Untuk setiap no_trx (no_batch_ID), ambil detail dari
   /bbn/wfs.jsp?r=d.trans&q=<no_trx>
3. Kelompokkan berdasarkan kolom "produk"
4. Simpan ke folder hasil-transfer/:
   - DETAIL-TRANSFER-<PRODUK>.xlsx  (satu file per produk)
   - DETAIL-TRANSFER-SEMUA.xlsx     (satu sheet per produk + ringkasan)

Jalankan:
    python unduh-detail-transfer.py
"""

import os
import re
import sys
import json
import time
import urllib.parse
import urllib.request
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl belum terpasang. Jalankan: pip install openpyxl")
    sys.exit(1)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.environ.get("TRANSFER_OUT") or os.path.join(BASE_DIR, "hasil-transfer")
CACHE_DIR = os.path.join(OUT_DIR, ".cache")
UPSTREAM = os.environ.get("TRANSFER_UPSTREAM", "http://13.67.47.76").rstrip("/")
LIST_URL = UPSTREAM + "/bbn/wfs.jsp?r=view.trans&q=ALL"
DETAIL_URL = UPSTREAM + "/bbn/wfs.jsp?r=d.trans&q="

# Server tampak membatasi permintaan beruntun. Kirim satu per satu dengan jeda.
JEDA = float(os.environ.get("TRANSFER_JEDA", "1.0"))
MAKS = int(os.environ.get("TRANSFER_MAKS", "0"))  # 0 = semua
TIMEOUT = 20
COBA = 1

# Kolom Excel: (key, label, jenis)
KOLOM = [
    ("no", "No", "int"),
    ("no_trx", "No Batch", "text"),
    ("tgl_trans", "Tgl Trans", "text"),
    ("no_order", "No Order", "text"),
    ("tgl_order", "Tgl Order", "text"),
    ("cabang", "Cabang", "text"),
    ("biro", "Biro", "text"),
    ("no_spk", "No SPK", "text"),
    ("nama", "Nama", "text"),
    ("noka", "Noka", "text"),
    ("no_rangka", "No Rangka", "text"),
    ("tipe", "Tipe", "text"),
    ("nama_samsat", "Samsat", "text"),
    ("kode_samsat", "Kode Samsat", "text"),
    ("stnk", "STNK", "money"),
    ("bpkb", "BPKB", "money"),
    ("stck", "STCK", "money"),
    ("adm_pnbp", "Adm PNBP", "money"),
    ("jumlah", "Jumlah", "money"),
    ("adm_lain", "Adm Lain", "money"),
    ("notice", "Notice", "money"),
    ("ref_notice", "Ref Notice", "text"),
    ("ref_lainnya", "Ref Lainnya", "text"),
    ("pelanggan", "Pelanggan", "text"),
    ("bank", "Bank", "text"),
    ("rek", "Rekening", "text"),
    ("an", "AN", "text"),
    ("no_surat_tugas", "Surat Tugas", "text"),
    ("trg_bank", "Bank Tujuan", "text"),
    ("trg_rek", "Rek Tujuan", "text"),
    ("trg_an", "AN Tujuan", "text"),
    ("kode_cabang", "Kode Cabang", "text"),
    ("kode_biro", "Kode Biro", "text"),
    ("guid_trans", "GUID Trans", "text"),
    ("notice_id", "Notice ID", "text"),
    ("adm_id", "Adm ID", "text"),
    ("rek_lain", "Rek Lain", "text"),
    ("an_lain", "AN Lain", "text"),
    ("bank_lain", "Bank Lain", "text"),
    ("tipe_produk", "Produk", "text"),
]

KOLOM_ANGKA = [k for k, _, j in KOLOM if j == "money"]

GARIS = Side(style="thin", color="FFD0D7E2")
BORDER = Border(left=GARIS, right=GARIS, top=GARIS, bottom=GARIS)
FILL_KEPALA = PatternFill("solid", fgColor="FF174A7C")
FILL_TOTAL = PatternFill("solid", fgColor="FFE8EEF7")
FONT_KEPALA = Font(name="Arial", size=10, bold=True, color="FFFFFFFF")
FONT_ISI = Font(name="Arial", size=10)
FONT_TOTAL = Font(name="Arial", size=10, bold=True)


def bersih_teks(s):
    """Buang karakter kontrol mentah yang membuat JSON tidak valid."""
    return re.sub(r"[\x00-\x1f]+", " ", str(s))


def ambil_json(url, coba=COBA):
    galat = None
    for n in range(coba):
        try:
            req = urllib.request.Request(url, headers={
                "Accept": "application/json, text/plain, */*",
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
            })
            with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
                teks = r.read().decode("utf-8", "replace")
            teks = bersih_teks(teks).strip()
            data = json.loads(teks)
            if isinstance(data, dict):
                data = [data]
            if not isinstance(data, list):
                raise ValueError("respons bukan array")
            return data
        except Exception as e:  # noqa: BLE001
            galat = e
            if n + 1 < coba:
                time.sleep(1.5 * (n + 1))
    raise RuntimeError(str(galat))


def ke_angka(v):
    try:
        if v is None or str(v).strip() == "":
            return 0
        return int(round(float(str(v).replace(",", "."))))
    except (TypeError, ValueError):
        return 0


def siapkan_baris(item, produk, nomor):
    row = {k: item.get(k, "") for k, _, _ in KOLOM}
    row["no"] = nomor
    row["produk"] = produk
    row["jumlah"] = (ke_angka(item.get("stnk")) + ke_angka(item.get("bpkb")) +
                     ke_angka(item.get("stck")) + ke_angka(item.get("adm_pnbp")))
    for k in KOLOM_ANGKA:
        if k != "jumlah":
            row[k] = ke_angka(item.get(k))
    return row


def tulis_sheet(ws, judul, produk, baris, sumber, diambil):
    lebar = len(KOLOM)
    kolom_akhir = get_column_letter(lebar)

    ws.merge_cells("A1:%s1" % kolom_akhir)
    ws["A1"] = judul
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:%s2" % kolom_akhir)
    ws["A2"] = "Produk: %s  |  %d batch  |  %d unit  |  Diambil: %s" % (
        produk, len({b["no_trx"] for b in baris}), len(baris), diambil)
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="FF5F6B7A")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A3:%s3" % kolom_akhir)
    ws["A3"] = "Sumber: " + sumber
    ws["A3"].font = Font(name="Arial", size=9, italic=True, color="FF5F6B7A")
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center")

    for c, (_, label, _) in enumerate(KOLOM, start=1):
        sel = ws.cell(row=4, column=c, value=label)
        sel.font = FONT_KEPALA
        sel.fill = FILL_KEPALA
        sel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sel.border = BORDER

    r = 5
    for row in baris:
        for c, (key, _, jenis) in enumerate(KOLOM, start=1):
            nilai = row.get(key, "")
            if jenis in ("money", "int"):
                nilai = ke_angka(nilai)
            sel = ws.cell(row=r, column=c, value=nilai)
            sel.font = FONT_ISI
            sel.border = BORDER
            sel.alignment = Alignment(
                horizontal="right" if jenis in ("money", "int") else "left",
                vertical="center")
            if jenis == "money":
                sel.number_format = "#,##0"
        r += 1

    # Baris total
    if baris:
        total = ws.cell(row=r, column=1, value="JUMLAH TOTAL")
        total.font = FONT_TOTAL
        total.alignment = Alignment(horizontal="left", vertical="center")
        for c in range(1, lebar + 1):
            sel = ws.cell(row=r, column=c)
            sel.fill = FILL_TOTAL
            sel.border = BORDER
            if c > 1:
                sel.font = FONT_TOTAL
                sel.alignment = Alignment(horizontal="right", vertical="center")
        for c, (key, _, jenis) in enumerate(KOLOM, start=1):
            if jenis == "money":
                sel = ws.cell(row=r, column=c, value=sum(ke_angka(b.get(key)) for b in baris))
                sel.number_format = "#,##0"
                sel.font = FONT_TOTAL
                sel.alignment = Alignment(horizontal="right", vertical="center")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
        r += 1

    # Lebar kolom
    for c, (key, label, _) in enumerate(KOLOM, start=1):
        maks = len(label)
        for b in baris[:200]:
            s = str(b.get(key, ""))
            if len(s) > maks:
                maks = len(s)
        ws.column_dimensions[get_column_letter(c)].width = max(9, min(40, maks + 2))

    ws.freeze_panes = "C5"
    if baris:
        ws.auto_filter.ref = "A4:%s%d" % (kolom_akhir, 4 + len(baris))
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[4].height = 32


def tulis_ringkasan(ws, per_produk, diambil):
    ws["A1"] = "RINGKASAN DETAIL TRANSFER"
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws.merge_cells("A1:F1")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A2"] = "Diambil: " + diambil
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="FF5F6B7A")
    ws.merge_cells("A2:F2")

    kepala = ["Produk", "Jumlah Batch", "Jumlah Unit", "STNK", "BPKB", "STCK",
              "Adm PNBP", "Jumlah", "Adm Lain", "Notice"]
    for c, label in enumerate(kepala, start=1):
        sel = ws.cell(row=4, column=c, value=label)
        sel.font = FONT_KEPALA
        sel.fill = FILL_KEPALA
        sel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sel.border = BORDER

    r = 5
    for produk in sorted(per_produk):
        baris = per_produk[produk]
        nilai = [produk, len({b["no_trx"] for b in baris}), len(baris)]
        for k in ["stnk", "bpkb", "stck", "adm_pnbp", "jumlah", "adm_lain", "notice"]:
            nilai.append(sum(ke_angka(b.get(k)) for b in baris))
        for c, v in enumerate(nilai, start=1):
            sel = ws.cell(row=r, column=c, value=v)
            sel.font = FONT_ISI
            sel.border = BORDER
            sel.alignment = Alignment(horizontal="left" if c == 1 else "right", vertical="center")
            if c >= 4:
                sel.number_format = "#,##0"
        r += 1

    total = ["TOTAL", 0, 0] + [0] * 7
    for produk in per_produk:
        baris = per_produk[produk]
        total[1] += len({b["no_trx"] for b in baris})
        total[2] += len(baris)
        for i, k in enumerate(["stnk", "bpkb", "stck", "adm_pnbp", "jumlah", "adm_lain", "notice"], start=3):
            total[i] += sum(ke_angka(b.get(k)) for b in baris)
    for c, v in enumerate(total, start=1):
        sel = ws.cell(row=r, column=c, value=v)
        sel.font = FONT_TOTAL
        sel.fill = FILL_TOTAL
        sel.border = BORDER
        sel.alignment = Alignment(horizontal="left" if c == 1 else "right", vertical="center")
        if c >= 4:
            sel.number_format = "#,##0"

    for c, w in enumerate([14, 14, 14, 16, 16, 16, 16, 16, 16, 16], start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A5"


def simpan_workbook(path, per_produk, diambil, sumber):
    wb = Workbook()
    wb.remove(wb.active)
    terpakai = set()
    for produk in sorted(per_produk):
        judul_sheet = re.sub(r"[\\/?*\[\]:]+", "-", produk).strip() or "LAINNYA"
        judul_sheet = judul_sheet[:31]
        dasar, n = judul_sheet, 2
        while judul_sheet.lower() in terpakai:
            akhiran = "-%d" % n
            judul_sheet = dasar[:31 - len(akhiran)] + akhiran
            n += 1
        terpakai.add(judul_sheet.lower())
        ws = wb.create_sheet(title=judul_sheet)
        tulis_sheet(ws, "DETAIL TRANSFER - " + produk, produk, per_produk[produk], sumber, diambil)
    if len(per_produk) > 1:
        tulis_ringkasan(wb.create_sheet(title="RINGKASAN", index=0), per_produk, diambil)
    wb.save(path)


def baca_cache(no):
    nama = re.sub(r"[^A-Za-z0-9_.-]+", "_", no) + ".json"
    path = os.path.join(CACHE_DIR, nama)
    if not os.path.isfile(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else None
    except (OSError, ValueError):
        return None


def tulis_cache(no, data):
    nama = re.sub(r"[^A-Za-z0-9_.-]+", "_", no) + ".json"
    path = os.path.join(CACHE_DIR, nama)
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, path)
    except OSError:
        pass


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(CACHE_DIR, exist_ok=True)
    print("Mengambil daftar batch dari", LIST_URL, flush=True)
    daftar = ambil_json(LIST_URL)
    print("  %d batch ditemukan." % len(daftar), flush=True)

    per_produk = {}
    galat = []
    mulai = time.time()
    gagal_beruntun = 0
    percobaan = 0
    berhenti = ""

    for nomor, item in enumerate(daftar, start=1):
        no = str(item.get("no_trx") or "").strip()
        produk = str(item.get("produk") or "LAINNYA").strip() or "LAINNYA"

        if not no:
            galat.append(("(kosong)", "no_trx kosong"))
            gagal_beruntun += 1
            continue

        data = baca_cache(no)
        if data is None:
            if MAKS and percobaan >= MAKS:
                berhenti = "batas %d permintaan per jalan tercapai" % MAKS
                break
            percobaan += 1
            try:
                data = ambil_json(DETAIL_URL + urllib.parse.quote(no, safe=""))
                tulis_cache(no, data)
                gagal_beruntun = 0
            except Exception as e:  # noqa: BLE001
                galat.append((no, str(e)))
                gagal_beruntun += 1
                if gagal_beruntun >= 3:
                    berhenti = "server tidak merespons 3 permintaan berturut-turut"
                    break
                if nomor < len(daftar):
                    time.sleep(JEDA)
                continue
            time.sleep(JEDA)
        else:
            gagal_beruntun = 0

        for i, d in enumerate(data, start=1):
            per_produk.setdefault(produk, []).append(siapkan_baris(d, produk, i))

        if nomor % 10 == 0 or nomor == len(daftar):
            print("  %d/%d batch diperiksa, %d permintaan baru (%.0f detik)" % (
                nomor, len(daftar), percobaan, time.time() - mulai), flush=True)

    for produk in per_produk:
        per_produk[produk].sort(key=lambda b: (str(b.get("tgl_trans", "")), str(b.get("no_trx", ""))))
        for i, b in enumerate(per_produk[produk], start=1):
            b["no"] = i

    batch_ok = len({b["no_trx"] for baris in per_produk.values() for b in baris})
    diambil = datetime.now().strftime("%d-%m-%Y %H:%M")
    sumber = "%s/bbn/order/view-transfer.html  |  %d dari %d batch" % (
        UPSTREAM, batch_ok, len(daftar))

    print("\nMenyimpan Excel...")
    for produk in sorted(per_produk):
        path = os.path.join(OUT_DIR, "DETAIL-TRANSFER-%s.xlsx" % re.sub(r"[^A-Za-z0-9_-]+", "-", produk).upper())
        simpan_workbook(path, {produk: per_produk[produk]}, diambil, sumber)
        print("  %s (%d unit)" % (os.path.basename(path), len(per_produk[produk])))

    if len(per_produk) > 1:
        path = os.path.join(OUT_DIR, "DETAIL-TRANSFER-SEMUA.xlsx")
        simpan_workbook(path, per_produk, diambil, sumber)
        print("  %s (%d produk)" % (os.path.basename(path), len(per_produk)))

    print("\nBatch berhasil: %d dari %d  |  unit: %d" % (
        batch_ok, len(daftar), sum(len(b) for b in per_produk.values())))
    if berhenti:
        print("Dihentikan lebih awal: %s." % berhenti)
        print("Jalankan lagi nanti; batch yang sudah ada dipakai dari cache.")
    print("Folder: %s" % OUT_DIR)

    if galat:
        print("\nPERINGATAN: %d batch gagal diambil:" % len(galat))
        for no, pesan in galat[:20]:
            print("  - %s: %s" % (no, pesan))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
