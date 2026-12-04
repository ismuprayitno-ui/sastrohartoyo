# Rekap & Lampiran Tagihan Wuling

Halaman rekap tagihan dan halaman detail (lampiran) untuk data Wuling, lengkap dengan
cetak PDF dan unduh Excel.

## Isi folder

| File | Keterangan |
|---|---|
| `RekapWuling-BARU.html` | Halaman rekap (tampilan baru), tombol detail → `Lampiran-V3.html` |
| `RekapWuling-LAMA.html` | Halaman rekap (tampilan lama), tombol detail → `Lampiran-V2.html` |
| `Lampiran-V3.html` | Halaman detail untuk pasangan BARU (16 kolom, + Ekspor Tabel Excel) |
| `Lampiran-V2.html` | Halaman detail untuk pasangan LAMA (menimpa file di server) |
| `RekapSRJ-V1.html` | Salinan halaman **Rekap SJ** + tombol **Ekspor Excel** (tabel datar, tanpa merge) |
| `RekapRekom-V1.html`, `RekapBYD-V2.html`, `RekapHyundai-V2.html`, `RekapWuling-V2.html` | Salinan halaman Rekap Rekom/BYD/Hyundai/Wuling + tombol **Ekspor Excel** |
| `Jalankan-Rekap-SJ.bat` | Klik dua kali → buka `RekapSRJ-V1.html` di server lokal |
| `Jalankan-Rekap-Rekom.bat`, `Jalankan-Rekap-BYD.bat`, `Jalankan-Rekap-Hyundai.bat`, `Jalankan-Rekap-Wuling-V2.bat` | Peluncur server lokal untuk masing-masing halaman Rekap |
| `Buka-BBN.url`, `Buka-BBN.bat` | Pintasan membuka **BBN Online** lewat alamat HTTP yang benar |
| `LinkKeExcel.html` | Halaman **Tabel dari Link → Excel**: tempel satu/beberapa tautan data, pratinjau tabel, unduh Excel |
| `PdfKeExcel.html` | Halaman **PDF → Excel**: unggah PDF rekap/lampiran (termasuk hasil scan/gambar), periksa tabel, unduh Excel |
| `js/pdf.min.js`, `js/pdf.worker.min.js` | Library PDF.js offline untuk membaca PDF di `PdfKeExcel.html` |
| `js/ocr/` | Aset OCR browser (tesseract.js) sebagai cadangan bila server lokal tidak tersedia |
| `js/html2pdf.bundle.min.js` | Library PDF offline |
| `js/xlsx.bundle.js` | Library Excel (xlsx-js-style 1.2.0) — wajib untuk tombol Unduh Excel |
| `js/rekap-export.js` | Pembuat Excel bersama untuk semua halaman Rekap (tabel datar, tanpa merge) |
| `jalankan-lokal.py` | Server lokal + proxy data ke `13.67.47.76` + endpoint OCR (`/ocr`) |
| `Jalankan-Rekap-WULG-BARU.bat` | Klik dua kali → buka versi BARU di server lokal |
| `Jalankan-Rekap-WULG-LAMA.bat` | Klik dua kali → buka versi LAMA di server lokal |
| `Jalankan-LinkKeExcel.bat` | Klik dua kali → buka halaman Tabel dari Link → Excel di server lokal |
| `lampiran_sj_ke_pdf_excel.py` | Buat **PDF + Excel** dari `LampiranSJ-V1.html?tagihan_id=...` |
| `Buat-LampiranSJ.bat` | Klik dua kali → masukkan URL/tagihan_id → PDF + Excel dibuat |
| `LampiranSJ-V1.html` | Salinan lokal **Lampiran Surat Jalan** + tombol **Ekspor Tabel Excel** (tabel datar, tanpa merge) |
| `proses/view-tagihan-sj.html` | Salinan lokal **View Tagihan SJ**; tombol Lampiran membuka `LampiranSJ-V1.html` lokal |
| `Jalankan-Tagihan-SJ.bat` | Klik dua kali → masukkan No. Tagihan → buka View Tagihan SJ + Lampiran di server lokal |
| `LampBYD-V2.html`, `LampFarizon.html`, `LampiranRC-V1.html` | Salinan lampiran **BYD / Farizon / Rekom** + tombol **Ekspor Tabel Excel** |
| `proses/v-tagihan-{wuling,hyundai,byd,farizon}-V1.html`, `proses/v-tagihan-rekom.html` | Salinan View Tagihan tiap brand; tombol Lampiran membuka salinan lokal |
| `Jalankan-Tagihan-BBN.bat` | Satu pintu: pilih brand (1–6) + No. Tagihan → buka View Tagihan di server lokal |
| `unduh-detail-transfer.py` | Unduh semua detail transfer (`view-transfer.html`) lalu buat Excel per produk |
| `Unduh-Detail-Transfer.bat` | Klik dua kali → jalankan unduhan detail transfer ke Excel |
| `Jalankan-PdfKeExcel.bat` | Klik dua kali → buka halaman PDF → Excel di server lokal |
| `CARA-PASANG-RekapWuling-V3.txt` | Panduan pasang di server / jalankan lokal |
| `backup/Lampiran-V2_ASLI.html` | Salinan file detail asli sebelum diperbaiki |
| `input_transfer_wuling/` | Aplikasi input & view transfer Wuling (proyek terpisah di dalam folder) |

## Rekap → Ekspor Excel (SJ, Rekom, BYD, Hyundai, Wuling)

Kelima halaman Rekap di server BBN dibuatkan salinan lokal **ditambah tombol
"Ekspor Excel"**. Data tetap diambil dari server BBN; yang ditambahkan hanya
tombol ekspornya.

| Halaman lokal | Halaman asli | Endpoint data | Jalankan |
|---|---|---|---|
| `RekapSRJ-V1.html` | `/bbn/tagihan/RekapSRJ-V1.html` | `r=rekap.srj` | `Jalankan-Rekap-SJ.bat` |
| `RekapRekom-V1.html` | `/bbn/tagihan/RekapRekom-V1.html` | `r=notaRCV1` | `Jalankan-Rekap-Rekom.bat` |
| `RekapBYD-V2.html` | `/bbn/tagihan/RekapBYD-V2.html` | `r=notaBYDV1` | `Jalankan-Rekap-BYD.bat` |
| `RekapHyundai-V2.html` | `/bbn/tagihan/RekapHyundai-V2.html` | `r=notaV1&q=HYUNDAI,...` | `Jalankan-Rekap-Hyundai.bat` |
| `RekapWuling-V2.html` | `/bbn/tagihan/RekapWuling-V2.html` | `r=notaV1&q=WULING,...` | `Jalankan-Rekap-Wuling-V2.bat` |

Semua memakai pembuat Excel yang sama: `js/rekap-export.js`.

### Menjalankan

Klik dua kali file `.bat` sesuai produk, lalu:

```
Pilih tanggal → View Rekap → Ekspor Excel
```

Jangan buka HTML-nya lewat klik dua kali (`file://`), karena browser memblokir
pengambilan data ke server. Harus lewat file `.bat` (server lokal + proxy `/bbn/`).

Halaman juga bisa dibuka langsung dengan tanggal tertentu:

```
http://127.0.0.1:8080/RekapBYD-V2.html?tgl=2026-12-04
```

### Bentuk Excel

Isi Excel selalu **satu tabel datar, tanpa penggabungan sel (merge)**:

```
Baris 1 : judul rekap (hanya di kolom A)
Baris 2 : Periode | : dd/mm/yyyy
Baris 3 : (kosong)
Baris 4 : header kolom
Baris 5..: data
Terakhir: Jumlah Total  (angka di kolomnya masing-masing)
```

- Tidak ada `merge cell` sama sekali, termasuk pada baris **Jumlah Total**.
- Angka disimpan sebagai angka (bukan teks) dengan format `#,##0`.
- Filter otomatis hanya mencakup baris header sampai data terakhir.
- Nama file: `REKAP-SJ-…`, `REKAP-REKOM-…`, `REKAP-BYD-…`, `REKAP-HYUNDAI-…`,
  `REKAP-WULING-<tanggal>.xlsx`.

Perhitungan mengikuti halaman aslinya:

| Halaman | Kolom uang | Rumus |
|---|---|---|
| SJ | Adm SPUT, Adm SJ, Jasa Biro, PPH, Sub Total | SPUT + Adm SJ + Jasa − PPH |
| Rekom | Adm SPUT, Adm Rekom, Jasa Biro, PPH, Sub Total | SPUT + Adm Rekom + Jasa − PPH |
| BYD / Hyundai / Wuling | Penggantian Notice, Jasa Biro, PPH, Kurang Bayar | Notice + Jasa − PPH |

Khusus BYD/Hyundai/Wuling, **Penggantian Notice** = `anotis + notis + bpkb + stck + jasa`
(sama seperti tampilan layar), ditampilkan sebagai satu kolom di Excel agar tidak
perlu merge header.

## BBN Online (`bbn.ikin.co.id`)

Alamat yang benar:

```
http://bbn.ikin.co.id/home
```

Gunakan **http://**, bukan **https://**. Server BBN saat ini hanya membuka port 80
(HTTP); port 443 (HTTPS) tertutup, sehingga alamat `https://bbn.ikin.co.id/home`
gagal dengan pesan seperti *ERR_CONNECTION_REFUSED* / "site can't provide a secure
connection".

Klik dua kali `Buka-BBN.bat` atau `Buka-BBN.url` untuk membuka alamat yang benar.

Halaman akan masuk ke `/jsp/folder.jsp` (Autonomy Process Automation Web Desktop).
Klik **Sign In** untuk membuka formulir login.

Bila HTTPS memang diperlukan, admin server harus:

1. membuka inbound TCP **443** di firewall Windows/Azure,
2. memasang sertifikat TLS untuk `bbn.ikin.co.id`,
3. mengaktifkan HTTPS pada web server/aplikasi.

## Tabel dari Link → Excel

`LinkKeExcel.html` mengambil data langsung dari satu atau beberapa tautan (URL),
menampilkannya sebagai tabel yang bisa dicari, lalu mengunduhnya sebagai Excel asli.
Satu tautan menjadi satu sheet.

```bat
Jalankan-LinkKeExcel.bat
```

atau manual:

```bash
python jalankan-lokal.py --page LinkKeExcel.html --port 8080
```

Lalu buka `http://127.0.0.1:8080/LinkKeExcel.html`.

1. Tempel tautan di kotak teks, satu tautan per baris. Contoh:

   ```
   http://13.67.47.76/bbn/wfs.jsp?r=vOrderX&q=2025-10-01,2026-12-01,HYUNDAI
   ```

   Boleh juga menulis bentuk pendek `r=vOrderX&q=...` atau `wfs.jsp?r=...`.
2. Klik **Ambil Data** (atau Ctrl+Enter). Daftar tautan juga bisa dimuat dari file `.txt`.
3. Periksa tabel; kolom angka otomatis rata kanan dan diberi baris **Jumlah Total**.
4. Klik **Unduh Excel (semua link)**.

### Kolom hitung (Jasa Biro, Admin PNBP, PPH, Kurang Bayar)

Bila data memiliki kolom `jasa`, `notis`, `anotis`, `stck`, dan `bpkb` (mis. `r=vOrderX`),
halaman otomatis menambahkan empat kolom hitung:

| Kolom | Rumus |
|---|---|
| Jasa Biro | nilai default **150.000**, bisa diubah di kotak **Jasa biro** |
| Admin PNBP | `Jasa − Jasa Biro` |
| PPH | `2% × Jasa Biro` (positif, mengurangi tagihan) |
| Kurang Bayar | `Notis + Anotis + STCK + BPKB + Rekom Polda + Admin PNBP + Jasa Biro − PPH` |

Centang/hapus **Kolom hitung** untuk menyalakan atau mematikan kolom tambahan ini.
Kolom tidak ditambahkan pada data yang sudah punya kolom `jasa_biro`/`kurang_bayar`
(mis. `r=notaV1`), sehingga tidak ada kolom ganda.

Halaman membaca JSON (termasuk JSON yang berisi karakter kontrol), tabel HTML, serta
CSV/TSV. Tautan yang menunjuk ke `/bbn/...` otomatis diteruskan lewat proxy server
lokal, sehingga tidak terkena blokir CORS. Tanpa server lokal, tautan ke host lain
bisa gagal diambil.

Hasil Excel berisi judul, sumber tautan, header berwarna, border, lebar kolom,
baris Jumlah Total, dan filter otomatis. Nominal disimpan sebagai angka sungguhan
dengan format `#,##0` / `#,##0.00`.

## Lampiran SJ → PDF + Excel

Membuat dua file sekaligus dari halaman Lampiran Surat Jalan:

```
http://wuling.ikin.co.id/bbn/tagihan/LampiranSJ-V1.html?tagihan_id=<ID>
```

Hasil di folder `hasil-lampiran/`:

```
LAMP-<ID>.pdf
LAMP-<ID>.xlsx
```

Contoh untuk `INV-BYD_BSH-110926-862`:

```
hasil-lampiran/LAMP-INV-BYD_BSH-110926-862.pdf
hasil-lampiran/LAMP-INV-BYD_BSH-110926-862.xlsx
```

### Menjalankan

```bat
Buat-LampiranSJ.bat
```

Masukkan URL lengkap atau cukup `tagihan_id`-nya. Bisa juga:

```bat
Buat-LampiranSJ.bat "INV-BYD_BSH-110926-862"
```

Atau beberapa tagihan sekaligus:

```bat
Buat-LampiranSJ.bat "INV-A INV-B INV-C"
```

File `.txt` berisi satu ID per baris juga bisa ditarik ke `Buat-LampiranSJ.bat`,
atau dijalankan manual:

```bash
pip install openpyxl reportlab
python lampiran_sj_ke_pdf_excel.py daftar-tagihan.txt
```

### Kalau server lambat / menggantung

Endpoint BBN kadang tidak menjawab (request menggantung sampai timeout). Script
sudah mencoba ulang otomatis ke host cadangan. Untuk mencoba terus sampai
berhasil, tambahkan `--ulang`:

```bat
Buat-LampiranSJ.bat --ulang "INV-BYD_BSH-110926-862"
```

Script akan mengulang setiap 60 detik sampai file berhasil dibuat
(Ctrl+C untuk berhenti). Pengaturan lewat variabel lingkungan:

| Variabel | Arti | Default |
| --- | --- | --- |
| `LAMPIRAN_TIMEOUT` | detik menunggu satu permintaan | `20` |
| `LAMPIRAN_COBA` | jumlah percobaan per host | `2` |
| `LAMPIRAN_ULANG_PUTARAN` | jumlah putaran mode `--ulang` | `10` |
| `LAMPIRAN_ULANG_JEDA` | detik jeda antar putaran | `60` |
| `LAMPIRAN_OUT` | folder hasil | `hasil-lampiran` |
| `LAMPIRAN_UPSTREAM` | host utama (mis. proxy lokal) | `wuling.ikin.co.id` |

Contoh: coba ulang cepat saat menguji:

```bat
set LAMPIRAN_TIMEOUT=5
set LAMPIRAN_ULANG_JEDA=5
Buat-LampiranSJ.bat --ulang "INV-BYD_BSH-110926-862"
```

Data diambil dari endpoint:

```
/bbn/wfs.jsp?r=lampiranSRJ&q=<tagihan_id>
```

PDF mengikuti format Lampiran SJ (Pelanggan, No. Tagihan, tabel No/Tgl/Nama/Nopol/
No. Rangka/Adm SPUT/Adm Surat Jalan/Jasa Biro/PPH/Tagih, dan Jumlah Biaya).
Excel berisi kolom yang sama secara datar, ditambah Nama, Tipe, Request, Kode Cabang,
baris **JUMLAH TOTAL**, filter, dan format angka `#,##0`.

## Tagihan SJ → Lampiran + Ekspor Tabel Excel

Untuk tagihan dari menu proses BBN:

```
http://13.67.47.76/bbn/tagihan/proses/view-tagihan-sj.html?inv=<No. Tagihan>
```

Dibuat salinan lokal agar tombol **Lampiran** membuka halaman lampiran yang punya
tombol **Ekspor Tabel Excel**:

| File | Keterangan |
|---|---|
| `proses/view-tagihan-sj.html` | Salinan halaman View Tagihan SJ; tombol Lampiran → `/bbn/tagihan/LampiranSJ-V1.html` |
| `LampiranSJ-V1.html` | Salinan halaman Lampiran SJ + tombol **Ekspor Tabel Excel** |
| `Jalankan-Tagihan-SJ.bat` | Peluncur server lokal; memasukkan No. Tagihan langsung membuka halamannya |

Cara pakai:

```bat
Jalankan-Tagihan-SJ.bat "INV-BYD_BSH-041226-970"
```

Atau klik dua kali, lalu masukkan nomor tagihan saat diminta. Setelah halaman
View Tagihan SJ terbuka, klik **Lampiran**, lalu **Ekspor Tabel Excel**.

Excel lampiran berisi **satu tabel datar tanpa merge cell**:

```
Baris 1 : judul lampiran (hanya di kolom A)
Baris 2 : Pelanggan | : ...
Baris 3 : No. Tagihan | : ...
Baris 4 : (kosong)
Baris 5 : header kolom
Baris 6..: data (satu baris per kendaraan)
Terakhir: Jumlah Total
```

Kolom: No, No. Tagihan, Pelanggan, Tgl. Order, No. PO, Nama, Nopol, No. Rangka,
Tipe, Request, Adm SPUT, Adm Surat Jalan, Jasa Biro, PPH, Tagih, Kode Cabang.
Angka disimpan sebagai angka dengan format `#,##0`; filter otomatis hanya mencakup
header sampai data terakhir. Nama file: `TABEL-LAMP-<No. Tagihan>.xlsx`.

Halaman ini butuh server lokal (bukan `file://`) karena data diambil lewat proxy
`/bbn/`. Untuk membuka URL lain di server yang sama, `jalankan-lokal.py` menerima
opsi `--open`, misalnya:

```bat
python jalankan-lokal.py --page proses/view-tagihan-sj.html --open "/bbn/tagihan/proses/view-tagihan-sj.html?inv=INV-BYD_BSH-041226-970"
```

## Semua akses tagihan (Wuling, Hyundai, BYD, Farizon, SJ, Rekom)

Menu proses BBN punya enam pintu tagihan. Semuanya dibuatkan salinan lokal
supaya tombol **Lampiran** membuka salinan lampiran yang punya tombol
**Ekspor Tabel Excel** (tabel datar, tanpa merge cell):

| Brand | View Tagihan lokal | Lampiran lokal | Endpoint data |
|---|---|---|---|
| Wuling | `proses/v-tagihan-wuling-V1.html?inv=...` | `Lampiran-V2.html` | `r=lampiran&q=` |
| Hyundai | `proses/v-tagihan-hyundai-V1.html?inv=...` | `Lampiran-V2.html` | `r=lampiran&q=` |
| BYD | `proses/v-tagihan-byd-V1.html?inv=...` | `LampBYD-V2.html` | `r=lampiranBYD&q=` |
| Farizon | `proses/v-tagihan-farizon-V1.html?inv=...` | `LampFarizon.html` | `r=farizon.bill&q=` |
| Surat Jalan | `proses/view-tagihan-sj.html?inv=...` | `LampiranSJ-V1.html` | `r=lampiranSRJ&q=` |
| Rekom | `proses/v-tagihan-rekom.html?batch=...` | `LampiranRC-V1.html` | `r=lampiranRC&q=` |

Wuling dan Hyundai memakai halaman `Lampiran-V2.html` yang sama karena field
dan endpoint datanya identik.

Cara pakai (satu pintu):

```bat
Jalankan-Tagihan-BBN.bat
```

Pilih nomor brand, lalu masukkan No. Tagihan. Bisa juga langsung:

```bat
Jalankan-Tagihan-BBN.bat 1 TGHBJ-BSC-110926-7090
Jalankan-Tagihan-BBN.bat 3 TGHBJ-BYD_BSC-110926-292
Jalankan-Tagihan-BBN.bat 6 INV-F_PST-110926-4
```

Setelah View Tagihan terbuka, klik **Lampiran**, lalu **Ekspor Tabel Excel**.
Semua halaman harus dibuka lewat server lokal (`jalankan-lokal.py`), bukan
`file://`, karena data diambil lewat proxy `/bbn/`.

Excel yang dihasilkan selalu satu tabel datar:

```
Baris 1 : judul lampiran (hanya di kolom A)
Baris 2 : Pelanggan | : ...
Baris 3 : No. Tagihan | : ...
Baris 4 : (kosong)
Baris 5 : header kolom
Baris 6..: data (satu baris per kendaraan)
Terakhir: Jumlah Total
```

Kolom Wuling/Hyundai/Farizon: No, No. Surat Tugas, SPK, Nama, No. Rangka, STNK,
PROG, BPKB+STCK+TCKB, LAIN-LAIN, Adm PNBP, Jasa Biro, PPH, Jumlah Tagih,
Provinsi, Request, Tipe. BYD sama, hanya kolom **PROG** diganti **REKOM**.
Rekom memakai 14 kolom: No, No. Tagihan, Pelanggan, Tgl. Order, No. PO, Nama,
No. Rangka, Request, Adm SPUT, Adm Rekom, Jasa Biro, PPH, Tagih, Kode Cabang.

Angka disimpan sebagai angka dengan format `#,##0`; filter otomatis hanya
mencakup header sampai data terakhir. Nama file: `TABEL-LAMP-<No. Tagihan>.xlsx`.

## Detail Transfer → Excel (per produk)

`unduh-detail-transfer.py` mengambil seluruh batch dari halaman
`http://13.67.47.76/bbn/order/view-transfer.html`, membuka detail setiap batch
(`detail-transfer.html?no_batch=<no_trx>`), lalu menyimpan Excel dikelompokkan
menurut kolom **produk**.

```bat
Unduh-Detail-Transfer.bat
```

atau manual:

```bash
pip install openpyxl
python unduh-detail-transfer.py
```

Hasil disimpan di folder `hasil-transfer/`:

| File | Isi |
|---|---|
| `DETAIL-TRANSFER-<PRODUK>.xlsx` | Satu file per produk (WULING, HYUNDAI, BYD, …) |
| `DETAIL-TRANSFER-SEMUA.xlsx` | Semua produk, satu sheet per produk + sheet `RINGKASAN` |

Setiap sheet berisi kolom detail lengkap (no batch, tanggal, order, cabang, biro,
nama, noka, tipe, STNK, BPKB, STCK, Adm PNBP, Jumlah, Adm Lain, Notice, data
pengirim/tujuan, dan lainnya), baris **JUMLAH TOTAL**, filter otomatis, serta
format angka `#,##0`.

Endpoint yang dipakai:

```
/bbn/wfs.jsp?r=view.trans&q=ALL          # daftar batch + kolom produk
/bbn/wfs.jsp?r=d.trans&q=<no_trx>        # detail per batch
```

Alamat server bisa diganti lewat variabel lingkungan `TRANSFER_UPSTREAM`.
Jumlah worker bisa diatur lewat `TRANSFER_WORKERS` (default 6).

## PDF → Excel

`PdfKeExcel.html` mengubah PDF rekap/lampiran Wuling (termasuk PDF yang isinya hanya
gambar hasil scan) menjadi tabel yang bisa diunduh sebagai Excel asli. Satu unggahan
bisa berisi banyak file sekaligus; hasil Excel berisi satu sheet per file.

### Menyiapkan OCR (sekali saja)

```bat
pip install easyocr
```

Model OCR diunduh otomatis saat pertama kali dipakai (butuh internet sekali).
Setelah itu semuanya berjalan offline di komputer sendiri.

### Menjalankan

```bat
Jalankan-PdfKeExcel.bat
```

atau manual:

```bash
python jalankan-lokal.py --page PdfKeExcel.html --port 8080
```

Lalu buka `http://127.0.0.1:8080/PdfKeExcel.html`.

1. Tarik satu atau beberapa PDF rekap/lampiran ke area unggah.
2. Tunggu sampai muncul tabel. Sel **kuning** = OCR kurang yakin, sel **merah** =
   hasil hitung tidak cocok. Klik sel untuk memperbaiki.
3. Klik **Unduh Excel (semua file)**.

Tanpa server lokal, halaman tetap bisa dibuka (mis. lewat `file://`) dan memakai OCR
browser (`js/ocr/`), tetapi akurasinya lebih rendah. Untuk hasil terbaik, pakai
`Jalankan-PdfKeExcel.bat`.

## Cara menjalankan

Halaman **tidak bisa** dibuka dengan klik dua kali (`file://`) karena server data
tidak mengirim header CORS. Jalankan lewat server lokal:

```bat
Jalankan-Rekap-WULG-BARU.bat
```

atau manual:

```bash
python jalankan-lokal.py --page RekapWuling-BARU.html --port 8080
```

Lalu buka `http://127.0.0.1:8080/RekapWuling-BARU.html`.
Butuh Python dan akses jaringan ke `13.67.47.76`.

## Fitur

- **Format angka `#.###,##`** di halaman rekap dan detail (contoh `22.318.400,00`).
- **Tautan No. Tagihan** → membuka halaman detail di tab baru.
- **Unduh Excel** (rekap & detail) berbentuk tabel: judul, header 2 baris, border,
  lebar kolom, dan baris Jumlah Total. Nominal berupa angka sungguhan dengan format
  `#,##0.00` sehingga bisa langsung di-SUM. Bila `js/xlsx.bundle.js` tidak ada,
  tombol otomatis menghasilkan CSV.
- **PDF** A4 landscape lewat `html2pdf` (fallback ke dialog cetak browser).
- **Tabel dari Link → Excel** (`LinkKeExcel.html`): banyak tautan sekaligus, satu
  sheet per tautan, pratinjau yang bisa dicari, dan baris Jumlah Total.
- **PDF → Excel** (`PdfKeExcel.html`): banyak PDF sekaligus, OCR server lokal
  (easyocr) atau browser (cadangan), pratinjau tabel yang bisa diperbaiki, lalu
  unduh satu workbook dengan satu sheet per file.

## Endpoint OCR

```
POST /ocr        {"image": "data:image/png;base64,..."}  → {"ok": true, "words": [...]}
GET  /ocr/cek    → status mesin OCR
```

## Endpoint data

```
/bbn/wfs.jsp?r=notaV1&q=WULING,<yyyy-mm-dd>   # rekap
/bbn/wfs.jsp?r=lampiran&q=<no_tagihan>         # detail
/bbn/wfs.jsp?r=vOrderX&q=<awal>,<akhir>,<jenis> # order kendaraan, mis. HYUNDAI
```

Alamat data bisa diganti lewat parameter URL: `?api=http://host-lain/bbn/wfs.jsp`,
dan tanggal langsung lewat `?tgl=2026-08-14`.
