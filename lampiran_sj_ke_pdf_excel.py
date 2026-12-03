#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Buat PDF + Excel dari halaman Lampiran Surat Jalan:

    http://wuling.ikin.co.id/bbn/tagihan/LampiranSJ-V1.html?tagihan_id=<ID>

Hasil:
    hasil-lampiran/LAMP-<ID>.pdf
    hasil-lampiran/LAMP-<ID>.xlsx

Contoh:
    python lampiran_sj_ke_pdf_excel.py "INV-BYD_BSH-110926-862"
    python lampiran_sj_ke_pdf_excel.py "http://wuling.ikin.co.id/bbn/tagihan/LampiranSJ-V1.html?tagihan_id=INV-BYD_BSH-110926-862"
    python lampiran_sj_ke_pdf_excel.py daftar-tagihan.txt

Tanpa argumen, script akan meminta ID/URL.
"""

import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime
from xml.sax.saxutils import escape

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl belum terpasang. Jalankan: pip install openpyxl")
    sys.exit(1)

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import (Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)
except ImportError:
    print("reportlab belum terpasang. Jalankan: pip install reportlab")
    sys.exit(1)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.environ.get("LAMPIRAN_OUT") or os.path.join(BASE_DIR, "hasil-lampiran")

UPSTREAM = [
    os.environ.get("LAMPIRAN_UPSTREAM", "").rstrip("/"),
    "http://wuling.ikin.co.id",
    "http://13.67.47.76",
]
UPSTREAM = [u for i, u in enumerate(UPSTREAM) if u and u not in UPSTREAM[:i]]
API_PATH = "/bbn/wfs.jsp?r=lampiranSRJ&q="

TIMEOUT = float(os.environ.get("LAMPIRAN_TIMEOUT", "20"))
COBA = int(os.environ.get("LAMPIRAN_COBA", "2"))

# Kolom Excel
KOLOM = [
    ("no", "No", "int"),
    ("no_inv", "No. Tagihan", "text"),
    ("tertagih", "Pelanggan", "text"),
    ("tgl_order", "Tgl. Order", "text"),
    ("no_spk", "No. PO", "text"),
    ("nama", "Nama", "text"),
    ("nopol", "Nopol", "text"),
    ("no_rangka", "No. Rangka", "text"),
    ("tipe", "Tipe", "text"),
    ("keterangan", "Request", "text"),
    ("req_val", "Adm SPUT", "money"),
    ("biaya", "Adm Surat Jalan", "money"),
    ("jasa_biro", "Jasa Biro", "money"),
    ("pph_srj", "PPH", "money"),
    ("tagih", "Tagih", "money"),
    ("kode_cabang", "Kode Cabang", "text"),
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
    return re.sub(r"[\x00-\x1f\x7f-\x9f]+", " ", str(s))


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
            data = json.loads(bersih_teks(teks).strip())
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


def rupiah(v):
    return "{:,}".format(ke_angka(v)).replace(",", ".")


def P(teks, gaya):
    return Paragraph(escape(str(teks if teks is not None else "")), gaya)


def ambil_id(teks):
    """Ambil tagihan_id dari URL, atau kembalikan teks apa adanya."""
    s = str(teks or "").strip().strip('"\'')
    if not s:
        return ""
    if "tagihan_id=" in s:
        try:
            q = urllib.parse.urlparse(s).query
            nilai = urllib.parse.parse_qs(q).get("tagihan_id", [""])[0]
            if nilai:
                return nilai.strip()
        except ValueError:
            pass
        m = re.search(r"tagihan_id=([^&\s]+)", s)
        if m:
            return urllib.parse.unquote(m.group(1)).strip()
    if "/" in s or s.lower().endswith(".html"):
        return ""
    return s


def baca_daftar(argumen):
    hasil = []
    for a in argumen:
        if os.path.isfile(a):
            with open(a, encoding="utf-8-sig", errors="replace") as f:
                for baris in f:
                    for bagian in re.split(r"[\s,;]+", baris.strip()):
                        if bagian:
                            hasil.append(bagian)
        else:
            for bagian in re.split(r"[\s,;]+", a.strip()):
                if bagian:
                    hasil.append(bagian)

    daftar = []
    for b in hasil:
        no = ambil_id(b)
        if no and no not in daftar:
            daftar.append(no)
    return daftar


def ambil_detail(no):
    galat = []
    for base in UPSTREAM:
        url = base + API_PATH + urllib.parse.quote(no, safe="")
        try:
            data = ambil_json(url)
            if data:
                return data
            galat.append("%s: data kosong" % base)
        except Exception as e:  # noqa: BLE001
            galat.append("%s: %s" % (base, e))
    raise RuntimeError("; ".join(galat) or "gagal mengambil data")


def siapkan_baris(data, nomor):
    row = {k: data.get(k, "") for k, _, _ in KOLOM}
    row["no"] = nomor
    for k in KOLOM_ANGKA:
        row[k] = ke_angka(data.get(k))
    row["tagih"] = row["req_val"] + row["biaya"] + row["jasa_biro"] - row["pph_srj"]
    return row


# ============================================================
# PDF
# ============================================================
def buat_pdf(path, no, baris):
    styles = getSampleStyleSheet()
    judul = ParagraphStyle("judul", parent=styles["Normal"], fontName="Helvetica-Bold",
                           fontSize=14, leading=17, spaceAfter=2)
    info_l = ParagraphStyle("info_l", parent=styles["Normal"], fontName="Helvetica",
                            fontSize=9, leading=11)
    info_v = ParagraphStyle("info_v", parent=styles["Normal"], fontName="Helvetica-Bold",
                            fontSize=9, leading=11)
    sel = ParagraphStyle("sel", parent=styles["Normal"], fontName="Helvetica",
                         fontSize=6.8, leading=8)
    sel_kecil = ParagraphStyle("sel_kecil", parent=sel, fontSize=6.2, leading=7.4)
    kepala = ParagraphStyle("kepala", parent=sel, fontName="Helvetica-Bold",
                            fontSize=6.5, leading=7.5, alignment=TA_CENTER)
    kanan = ParagraphStyle("kanan", parent=sel, alignment=TA_RIGHT)
    tengah = ParagraphStyle("tengah", parent=sel, alignment=TA_CENTER)
    tebal_kanan = ParagraphStyle("tebal_kanan", parent=kanan, fontName="Helvetica-Bold")

    doc = SimpleDocTemplate(path, pagesize=A4,
                            leftMargin=10 * mm, rightMargin=10 * mm,
                            topMargin=9 * mm, bottomMargin=9 * mm,
                            title="LAMP-" + no, author="BBN Online")
    flow = []
    flow.append(P("Lampiran Tagihan Surat Jalan", judul))
    flow.append(Spacer(1, 3 * mm))

    first = baris[0] if baris else {}
    info = [
        [P("Pelanggan", info_l), P(": " + str(first.get("tertagih") or ""), info_v)],
        [P("No. Tagihan", info_l), P(": " + str(first.get("no_inv") or no), info_v)],
    ]
    t_info = Table(info, colWidths=[30 * mm, 160 * mm])
    t_info.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
    ]))
    flow.append(t_info)
    flow.append(Spacer(1, 4 * mm))

    kepala_kolom = ["No", "Tgl. Order", "Nama", "Nopol", "No. Rangka",
                    "Adm SPUT", "Adm Surat Jalan", "Jasa Biro", "PPH", "Tagih"]
    data_tabel = [[P(h, kepala) for h in kepala_kolom]]
    span = []
    gaya = [
        ("GRID", (0, 0), (-1, -1), 0.4, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F2F2F2")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("ALIGN", (5, 1), (-1, -1), "RIGHT"),
    ]

    total_req = total_biaya = total_jasa = total_pph = 0
    r = 1
    for b in baris:
        req = ke_angka(b.get("req_val"))
        biaya = ke_angka(b.get("biaya"))
        jasa = ke_angka(b.get("jasa_biro"))
        pph = ke_angka(b.get("pph_srj"))
        tagih = req + biaya + jasa - pph
        total_req += req
        total_biaya += biaya
        total_jasa += jasa
        total_pph += pph

        data_tabel.append([
            P(b.get("no", ""), tengah),
            P(b.get("tgl_order", ""), tengah),
            P("No. PO : " + str(b.get("no_spk") or ""), sel),
            P(b.get("nopol", ""), tengah),
            P(b.get("no_rangka", ""), sel_kecil),
            P(rupiah(req), kanan),
            P(rupiah(biaya), kanan),
            P(rupiah(jasa), kanan),
            P(rupiah(pph), kanan),
            P(rupiah(tagih), kanan),
        ])
        data_tabel.append([
            "",
            "",
            P("Request : " + str(b.get("keterangan") or "")[:60], sel_kecil),
            "",
            P("Tipe : " + str(b.get("tipe") or ""), sel_kecil),
            "",
            "",
            "",
            "",
            "",
        ])
        for c in [0, 1, 3, 5, 6, 7, 8, 9]:
            span.append(("SPAN", (c, r), (c, r + 1)))
        r += 2

    kurang = total_req + total_biaya + total_jasa - total_pph
    data_tabel.append([
        P("Jumlah Biaya", tebal_kanan), "", "", "", "",
        P(rupiah(total_req), tebal_kanan),
        P(rupiah(total_biaya), tebal_kanan),
        P(rupiah(total_jasa), tebal_kanan),
        P(rupiah(total_pph), tebal_kanan),
        P(rupiah(kurang), tebal_kanan),
    ])
    span.append(("SPAN", (0, r), (4, r)))
    gaya += span
    gaya.append(("BACKGROUND", (0, r), (-1, r), colors.HexColor("#F2F2F2")))

    lebar = [7 * mm, 14 * mm, 50 * mm, 17 * mm, 26 * mm,
             16 * mm, 18 * mm, 16 * mm, 12 * mm, 14 * mm]
    tabel = Table(data_tabel, colWidths=lebar, repeatRows=1)
    tabel.setStyle(TableStyle(gaya))
    flow.append(tabel)

    doc.build(flow)


# ============================================================
# EXCEL
# ============================================================
def buat_excel(path, no, baris, diambil):
    wb = Workbook()
    ws = wb.active
    ws.title = re.sub(r"[\\/?*\[\]:]+", "-", "LAMP-" + no)[:31]
    lebar = len(KOLOM)
    kolom_akhir = get_column_letter(lebar)

    ws.merge_cells("A1:%s1" % kolom_akhir)
    ws["A1"] = "LAMPIRAN TAGIHAN SURAT JALAN"
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    first = baris[0] if baris else {}
    ws.merge_cells("A2:%s2" % kolom_akhir)
    ws["A2"] = "Pelanggan: %s   |   No. Tagihan: %s" % (
        first.get("tertagih", ""), first.get("no_inv", no))
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="FF5F6B7A")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A3:%s3" % kolom_akhir)
    ws["A3"] = "Sumber: %s/bbn/tagihan/LampiranSJ-V1.html?tagihan_id=%s   |   Diambil: %s" % (
        UPSTREAM[0], no, diambil)
    ws["A3"].font = Font(name="Arial", size=9, italic=True, color="FF5F6B7A")
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center")

    for c, (_, label, _) in enumerate(KOLOM, start=1):
        sel = ws.cell(row=4, column=c, value=label)
        sel.font = FONT_KEPALA
        sel.fill = FILL_KEPALA
        sel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sel.border = BORDER

    r = 5
    for b in baris:
        for c, (key, _, jenis) in enumerate(KOLOM, start=1):
            nilai = b.get(key, "")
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

    total = ["JUMLAH TOTAL"] + [""] * (lebar - 1)
    for c, (key, _, jenis) in enumerate(KOLOM, start=1):
        if jenis == "money":
            total[c - 1] = sum(ke_angka(b.get(key)) for b in baris)
    for c, v in enumerate(total, start=1):
        sel = ws.cell(row=r, column=c, value=v)
        sel.font = FONT_TOTAL
        sel.fill = FILL_TOTAL
        sel.border = BORDER
        sel.alignment = Alignment(horizontal="left" if c == 1 else "right", vertical="center")
        if c > 1 and isinstance(v, int):
            sel.number_format = "#,##0"

    for c, (key, label, _) in enumerate(KOLOM, start=1):
        maks = len(label)
        for b in baris[:200]:
            s = str(b.get(key, ""))
            if len(s) > maks:
                maks = len(s)
        ws.column_dimensions[get_column_letter(c)].width = max(9, min(40, maks + 2))

    ws.freeze_panes = "C5"
    ws.auto_filter.ref = "A4:%s%d" % (kolom_akhir, 4 + len(baris))
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[4].height = 30
    wb.save(path)


def proses_satu(no, diambil):
    """Buat PDF + Excel untuk satu tagihan. Kembalikan daftar pesan galat."""
    print("\n[%s] Mengambil data..." % no, flush=True)
    try:
        data = ambil_detail(no)
    except Exception as e:  # noqa: BLE001
        pesan = str(e)
        if "timed out" in pesan.lower() or "timeout" in pesan.lower():
            pesan = "server BBN tidak merespons (endpoint menggantung) - coba lagi nanti"
        print("  GAGAL: %s" % pesan)
        return [pesan]

    baris = [siapkan_baris(d, i) for i, d in enumerate(data, start=1)]
    nama = "LAMP-" + re.sub(r"[\\/?*\[\]:]+", "-", no)
    pdf_path = os.path.join(OUT_DIR, nama + ".pdf")
    xls_path = os.path.join(OUT_DIR, nama + ".xlsx")
    galat = []

    try:
        buat_pdf(pdf_path, no, baris)
        print("  PDF   : %s (%d baris)" % (pdf_path, len(baris)))
    except Exception as e:  # noqa: BLE001
        print("  PDF GAGAL: %s" % e)
        galat.append("PDF: %s" % e)

    try:
        buat_excel(xls_path, no, baris, diambil)
        print("  Excel : %s (%d baris)" % (xls_path, len(baris)))
    except Exception as e:  # noqa: BLE001
        print("  Excel GAGAL: %s" % e)
        galat.append("Excel: %s" % e)

    return galat


def main():
    argumen = sys.argv[1:]
    ulang = False
    if "--ulang" in argumen or "-u" in argumen:
        ulang = True
        argumen = [a for a in argumen if a not in ("--ulang", "-u")]

    daftar = baca_daftar(argumen) if argumen else []
    if not daftar:
        try:
            teks = input("Masukkan URL/tagihan_id (pisahkan dengan spasi/koma): ").strip()
        except (EOFError, KeyboardInterrupt):
            teks = ""
        daftar = baca_daftar([teks]) if teks else []

    if not daftar:
        print("Tidak ada tagihan_id yang diproses.")
        return 1

    os.makedirs(OUT_DIR, exist_ok=True)
    diambil = datetime.now().strftime("%d-%m-%Y %H:%M")
    putaran = max(1, int(os.environ.get("LAMPIRAN_ULANG_PUTARAN", "10")))
    jeda = max(1.0, float(os.environ.get("LAMPIRAN_ULANG_JEDA", "60")))

    sisa = list(daftar)
    gagal_total = {}
    n = 0

    while sisa:
        n += 1
        if ulang:
            print("\n=== Putaran %d/%d - %d tagihan ===" % (n, putaran, len(sisa)))

        berikut = []
        for no in sisa:
            galat = proses_satu(no, diambil)
            if galat:
                gagal_total[no] = "; ".join(galat)
                berikut.append(no)
            else:
                gagal_total.pop(no, None)

        sisa = berikut
        if not sisa or not ulang or n >= putaran:
            break

        print("\nMasih gagal %d. Coba lagi dalam %d detik (Ctrl+C untuk berhenti)..."
              % (len(sisa), int(jeda)))
        try:
            time.sleep(jeda)
        except KeyboardInterrupt:
            print("\nDihentikan.")
            break

    print("\nSelesai. Folder: %s" % OUT_DIR)
    if gagal_total:
        print("Gagal %d:" % len(gagal_total))
        for no, pesan in gagal_total.items():
            print("  - %s: %s" % (no, pesan))
        return 1

    print("Semua tagihan berhasil dibuat.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
