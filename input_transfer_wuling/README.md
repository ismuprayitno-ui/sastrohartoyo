# input_transfer_wuling

Project input & view transfer Wuling.

## Struktur Folder

```
input_transfer_wuling/
├── README.md
├── src/
│   └── index.html      -> APLIKASI UTAMA (buka di browser)
├── data/               -> file data (excel, csv, json)
└── docs/
    └── ANALISIS-FILE-EXCEL.md   -> analisa struktur file excel sumber
```

## Cara Pakai Aplikasi (`src/index.html`)

Buka `src/index.html` di browser (Chrome/Edge).

1. **Upload Excel** - klik tombol "Upload Excel (bisa banyak file)" lalu pilih
   satu atau **beberapa file sekaligus** (Ctrl+klik / Shift+klik di dialog).
   - Semua file yang dipilih dibaca, dan **semua sheet** di dalamnya yang
     berisi header "No Surat Tugas" ikut digabung.
   - Kalau tabel sudah berisi data, muncul pilihan:
     **OK = tambah (gabung)** ke tabel yang ada, **Cancel = ganti semua**.
   - File/sheet tanpa header "No Surat Tugas" otomatis dilewati.
   - Status di toolbar menampilkan jumlah file/tabel/baris yang dimuat.
2. **Tabel 23 kolom** - 19 kolom asli + 4 kolom baru setelah Samsat:
   - Bank Tujuan (dropdown: **Transfer Bank 1 / Transfer Bank 2 /
     Transfer Bank 3**, atau kosong = otomatis)
   - No Referensi
   - Tgl Transfer
   - No Pol
3. **Semua sel bisa diedit** - klik langsung di sel. Kolom baru ditandai warna kuning.
4. **Samsat otomatis** - diisi sendiri dari suffix No Surat Tugas
   (SCIK=Cikarang, SBEK=Bekasi, dll - lihat docs/ANALISIS-FILE-EXCEL.md).
5. **3 Kotak Transfer Bank** di bawah tabel - tiap kotak punya total otomatis
   + input Bank Tujuan / No Referensi / Tgl Transfer sendiri.
   Total tiap kotak mengikuti kolom **Bank Tujuan** tiap baris (lihat bagian
   Kelompok Transfer Bank).
   Kalau file Excel asli hanya punya 1 footer pembayaran, nilainya dipakai
   untuk mengisi ketiga kotak sekaligus (bisa ditimpa manual).
6. **Tambah Baris** - untuk input manual.
7. **Hapus Semua Baris** - tombol merah untuk mengosongkan seluruh baris
   tabel sekaligus (dengan konfirmasi). Info Tgl Order / Status dan
   3 kotak bank TIDAK ikut dihapus, jadi bisa langsung paste data baru.
8. **Undo / Redo** - tombol &#8630; Undo dan &#8631; Redo (juga **Ctrl+Z** /
   **Ctrl+Y**, atau Ctrl+Shift+Z) untuk membatalkan / mengulangi perubahan
   terakhir: edit sel, tambah/hapus baris, hapus semua baris, paste,
   upload, isi Tgl Order/Status/kotak bank, dan buka/duplikat riwayat.
   Maksimal 60 langkah. Tombol otomatis nonaktif kalau tidak ada yang
   bisa di-undo/redo.
9. **Paste dari Excel (banyak baris sekaligus)** - copy data di Excel lalu Ctrl+V:
   - **Dengan header** (disarankan): blok data + baris nama kolomnya (mis.
     No Surat Tugas, SPK, dst) lalu copy, klik mana saja di halaman, Ctrl+V.
     Semua baris yang di-copy ditambahkan sekaligus, kolom dipetakan otomatis
     dari nama header (urutan kolom bebas). Baris JUMLAH / TRANSFER BANK /
     info Tgl. Order otomatis dilewati.
   - **Tanpa header**: klik sel tujuan lalu Ctrl+V - data mengisi ke kanan &
     bawah mulai dari sel itu (baris baru dibuat otomatis kalau kurang).
   - Bisa diulang berkali-kali: tiap paste menambah baris (tidak menimpa
     data lama), jadi beberapa tabel bisa ditempel berurutan.
   - Tidak ada batas jumlah baris. Paste lebih dari 2.000 baris akan minta
     konfirmasi dulu karena proses render bisa beberapa detik.
   - Paste 1 sel saja tetap berfungsi normal.
   - Angka dengan pemisah ribuan (47.182.900) otomatis dikonversi.
   - Samsat tetap terisi otomatis dari No Surat Tugas yang di-paste.
10. **Copy Semua Baris** - menyalin seluruh tabel (termasuk baris header)
    ke clipboard dalam format tab-separated, siap Ctrl+V ke Excel.
11. **Download Excel** - hasil edit bisa diunduh kembali ke format .xlsx
    (23 kolom, total transfer, footer pembayaran, 3 baris transfer bank).
    **Download Rekap Excel** - file terpisah `rekap_transfer_wuling.xlsx`
    berisi tabel rekap (12 kolom + JUMLAH + detail 3 bank: Bank Tujuan /
    No Referensi / Tgl Transfer per bank).
12. **Unduh PDF (Landscape)** - view PDF landscape A4.
13. **Print** - cetak landscape A4.
14. **Simpan ke Riwayat** - menyimpan transaksi yang sedang dikerjakan
    (judul, info, 3 kotak bank, dan semua baris) ke database browser
    (localStorage). Muncul dialog judul transaksi - judul default diambil
    dari Tgl Order + Status.
15. **Riwayat (n)** - membuka daftar transaksi tersimpan: lihat tanggal
    simpan, judul, jumlah baris, dan total semua bank. Ada pencarian
    (judul / nama / no surat tugas / no pol / tanggal) dan tombol aksi:
    - **Buka** - memuat transaksi ke tabel (menggantikan data saat ini).
      Setelah itu klik Simpan ke Riwayat untuk meng-update transaksi yang
      sama (atau Cancel lalu simpan sebagai transaksi baru).
    - **Duplikat** - memuat transaksi ke tabel tanpa terikat record asal,
      cocok untuk data berulang. Klik Simpan ke Riwayat untuk menyimpannya
      sebagai transaksi baru.
    - **Hapus** - menghapus transaksi dari riwayat (dengan konfirmasi).
    Riwayat tetap ada walau halaman ditutup / browser di-restart.
    Data riwayat hanya tersimpan di browser yang dipakai (tidak ikut
    pindah ke komputer lain).

## Filter Baris (tabel input & rekap)

Di atas tabel input ada bar **Filter**:

- Pilih kolom: **No Surat Tugas**, Nama, No Rangka, SPK, Cabang, Samsat,
  Tipe, Bank Tujuan, No Pol, atau **Semua kolom**.
- Ketik kata kunci (tidak peka huruf besar/kecil, cukup sebagian).
- Tabel input dan tabel rekap hanya menampilkan baris yang cocok.
- **Kosongkan kata kunci** atau klik **Hapus Filter** &rarr; filter hilang dan
  semua baris tampil lagi (tidak ada data yang dihapus).
- Saat filter aktif:
  - Baris **JUMLAH**, 3 kotak bank, grand bar, dan tabel rekap hanya
    menghitung baris yang tampil.
  - **Download Excel / Download Rekap Excel / PDF / Print / Copy Semua Baris**
    juga hanya memakai baris yang tampil. Export akan minta konfirmasi dulu
    kalau jumlah barisnya lebih sedikit dari total.
  - **Simpan ke Riwayat** tetap menyimpan SEMUA baris (tidak ikut filter).
- Filter otomatis dihapus saat upload, paste, tambah baris, buka/duplikat
  riwayat, atau hapus semua baris supaya data baru langsung terlihat.
- Filter hanya untuk tampilan; data asli di state tidak berubah dan tetap
  bisa di-undo/redo seperti biasa.

## Wrap Teks & Geser Lebar Kolom

- **Wrap Teks: ON/OFF** (tombol di toolbar) — saat ON, teks panjang turun ke
  baris berikutnya di dalam sel; saat OFF, teks dipotong satu baris dengan
  elipsis. Pilihan terakhir disimpan di browser (localStorage) dan dipakai
  lagi saat file dibuka.
- **Geser garis kolom** — arahkan mouse ke garis pemisah di kanan header
  kolom sampai kursor berubah menjadi panah kiri-kanan, lalu tarik. Berlaku
  untuk tabel input maupun tabel rekap; lebar tersimpan otomatis dan tetap
  sama setelah halaman di-reload.
- **Klik 2x handle kolom** — reset lebar kolom itu saja ke default.
- **Reset Lebar Kolom** (tombol di toolbar) — kembalikan semua kolom (tabel
  input + rekap) ke lebar default (%).
- Lebar kolom selalu dinormalisasi ke **total 100%** dengan lebar minimum
  per kolom, jadi tabel selalu pas dengan lebar halaman dan **tidak ada
  garis geser kanan-kiri** (scrollbar horizontal). Lebar tersimpan sebagai
  persentase, sehingga tetap proporsional saat jendela diperbesar/diperkecil.
  Arah geser manual tetap minimal 36px; handle geser tidak ikut
  tercetak/di-export PDF.

## Rumus

- **Bank Tujuan per baris** (kolom Bank Tujuan) menentukan bank mana yang
  menerima komponennya:
  - **Transfer Bank 1** → TRANSFER BANK 1 = nilai kolom **Notis**.
  - **Transfer Bank 2** → TRANSFER BANK 2 = **BPKB-BRI + BPKB + K Gesek +
    STCK + Sput POLDA**.
  - **Transfer Bank 3** → TRANSFER BANK 3 = **Proses + Sput Samsat + kasir**.
  - Kolom bank lain di baris itu tetap 0 (tidak ikut dipindah).
  - **Kosong / tidak dikenali** → pembagian otomatis: Notis ke Bank 1,
    BPKB dkk ke Bank 2, Proses dkk ke Bank 3 (kurang transfer = 0).
- **Total per baris** = Notis + BPKB-BRI + BPKB + K Gesek + Proses +
  Sput Samsat + STCK + kasir + Sput POLDA (semua 9 kolom nominal).
- **Kurang Transfer** = Total yang hrs ditransfer − TRANSFER BANK 1 −
  TRANSFER BANK 2 − TRANSFER BANK 3. Jadi kalau Bank Tujuan hanya
  Transfer Bank 1, komponen Bank 2 & Bank 3 yang tidak ikut ditransfer
  akan muncul sebagai Kurang Transfer.
- **Samsat** = otomatis dari suffix No Surat Tugas

## Kelompok Transfer Bank

Kolom nominal dikelompokkan per bank tujuan transfer (lihat warna kolom):

| Kelompok | Kolom (dipakai kalau Bank Tujuan kosong) | Warna |
|----------|------------------------------------------|-------|
| **Bank 1** | Notis | hijau |
| **Bank 2** | BPKB-BRI, BPKB, K Gesek, STCK, Sput POLDA | biru |
| **Bank 3** | Proses, Sput Samsat, kasir | oranye |

**Kolom Bank Tujuan** di tabel input adalah kuncinya:
- Pilih **Transfer Bank 1/2/3** lewat dropdown di sel.
- Baris yang memilih Transfer Bank 1 hanya mengisi kolom rekap
  TRANSFER BANK 1 dengan nilai Notis (komponen Bank 2 & 3 menjadi
  Kurang Transfer). Begitu juga Bank 2 dan Bank 3.
- Nilai lain yang sudah ada di file lama (mis. "BCA Mariam") tetap
  ditampilkan dan tidak diubah, tapi dianggap tidak dikenali sehingga
  memakai pembagian otomatis (semua komponen masuk ke bank-nya).
- Nilai dari paste/upload juga dinormalisasi: "transfer 1", "tf 2",
  "bank 3", "b2", "1" otomatis jadi "Transfer Bank 1/2/3".

Di bawah tabel ada **3 kotak transfer bank** (Bank 1/2/3), masing-masing berisi:
- Total otomatis (mengikuti kolom Bank Tujuan tiap baris)
- Bank Tujuan, No Referensi, Tgl Transfer (bisa diisi manual)

Baris **JUMLAH** di bawah tabel juga diwarnai sesuai kelompok bank.

## Tabel Rekap (di bawah kotak bank)

Di bawah 3 kotak bank ada tabel rekap kedua, per baris unit:

| No | No Surat Tugas | SPK | Tgl Faktur | Cabang | Nama | No Rangka | Tipe | Total yang hrs ditransfer | TRANSFER BANK 1 | TRANSFER BANK 2 | TRANSFER BANK 3 | Kurang Transfer | Bank Tujuan | No Referensi |

- **Total yang hrs ditransfer** = Notis + BPKB-BRI + BPKB + K Gesek + Proses
  + Sput Samsat + STCK + kasir + Sput POLDA (semua 9 kolom nominal)
- **TRANSFER BANK 1 / 2 / 3** = terisi sesuai kolom **Bank Tujuan** baris itu:
  - Bank Tujuan **Transfer Bank 1** → TRANSFER BANK 1 = **Notis**,
    kolom Bank 2 & 3 kosong (0).
  - Bank Tujuan **Transfer Bank 2** → TRANSFER BANK 2 = **BPKB-BRI + BPKB +
    K Gesek + STCK + Sput POLDA**.
  - Bank Tujuan **Transfer Bank 3** → TRANSFER BANK 3 = **Proses +
    Sput Samsat + kasir**.
  - Bank Tujuan **kosong / tidak dikenali** → pembagian otomatis
    (Notis/Bank 1, BPKB dkk/Bank 2, Proses dkk/Bank 3).
- **Kurang Transfer** = Total yang hrs ditransfer − TRANSFER BANK 1 −
  TRANSFER BANK 2 − TRANSFER BANK 3 (ditampilkan juga di grand bar dan
  baris JUMLAH).
- **Bank Tujuan** dan **No Referensi** ikut ditampilkan di rekap per baris
  (diambil langsung dari kolom input masing-masing). Kalau di input kosong,
  sel rekap juga kosong; kalau diisi/diubah, rekap langsung ikut berubah.
  Kedua kolom ini tidak dijumlahkan di baris JUMLAH.
- **Kata kunci No Rangka** - isi kotak pencarian di atas tabel rekap untuk
  menyorot baris yang No Rangka-nya mengandung kata kunci tersebut
  (contoh: ketik `MHKW` atau potongan nomor). Baris yang cocok diberi warna
  kuning dan jumlah yang cocok ditampilkan di sebelah kotak. Pencarian tidak
  mengubah/menyembunyikan data, hanya menyorot.
- Ada baris **JUMLAH** di bawahnya
- Tabel ini read-only (view) dan ikut terupdate otomatis saat sel tabel utama
  diedit. Ikut muncul juga di PDF/Print.

## Riwayat Transaksi

Transaksi disimpan di localStorage browser (key `input_transfer_wuling_history_v1`)
dengan isi per record:

- `id`, `title`, `savedAt` (+ `updatedAt` kalau pernah di-update)
- `info` (Tgl Order, Status), `pay` (footer pembayaran)
- `banks` (Bank Tujuan / No Referensi / Tgl Transfer untuk 3 bank)
- `rows` (semua baris tabel), `rowCount`, `total`

Catatan:

- Riwayat bersifat lokal per browser - tidak tersinkron ke komputer lain.
  Untuk pindah komputer, gunakan Download Excel lalu upload ulang.
- Menghapus data browser / "Clear site data" akan menghapus riwayat.
- Jumlah transaksi tersimpan tampil di tombol **Riwayat (n)**.

## Rekap per No Referensi & Print Rekap Detail

Dua tombol tambahan di toolbar:

**Rekap per Referensi (Tab Baru)**
- Membuka tab baru berisi rekap **gabungan per No Referensi**: semua baris
  dengan No Referensi yang sama (tidak peka huruf besar/kecil) dijumlah
  menjadi **satu baris** rekap.
- Tiap baris menampilkan: No Referensi, Bank Tujuan, Jumlah baris,
  daftar No Surat Tugas, daftar No Rangka, daftar Nama, Total yang hrs
  ditransfer, TRANSFER BANK 1/2/3,
  dan Kurang Transfer.
- Baris tanpa No Referensi dikumpulkan menjadi satu grup
  `(tanpa No Referensi)`.
- Di bawah tabel ada baris **JUMLAH** (total semua grup) dan ringkasan
  3 kotak bank (Bank Tujuan / No Referensi / Tgl Transfer).
- Di tab baru tersedia tombol **Print Rekap**; hasil print otomatis
  landscape A4. Tab ini juga mengikuti filter yang sedang aktif.

**Print Rekap Detail**
- Membuka tab baru berisi rekap detail **per baris** (15 kolom: No s/d
  No Referensi) berikut info Tgl Order/Status, ringkasan 3 bank, dan
  baris JUMLAH.
- Langsung memunculkan dialog print (landscape A4); setelah dialog
  ditutup tab tetap terbuka dan bisa di-print ulang lewat tombol Print.
- Kalau filter aktif, minta konfirmasi dulu karena hanya baris yang
  tampil yang dicetak.

Kedua fitur memakai data yang sedang tampil (`filteredRows()`), jadi
kotak bank, total, dan isi rekap selalu konsisten dengan tabel input.
Kalau browser memblokir tab baru, izinkan pop-up untuk halaman ini.

## Format Excel Hasil Export

File hasil export punya **2 sheet**:

**Sheet1** — tabel utama 23 kolom + footer lama + 3 baris transfer bank:

```
TRANSFER BANK 1    ... total di kolom Notis
TRANSFER BANK 2    ... total di kolom BPKB-BRI
TRANSFER BANK 3    ... total di kolom Proses
```

Total tiap baris transfer bank mengikuti kolom **Bank Tujuan** tiap baris
(routing), sama dengan kotak bank & tabel rekap.

**Rekap Transfer** — tabel rekap (No, No Surat Tugas, SPK, Tgl Faktur, Cabang,
Nama, No Rangka, Tipe, Total yang hrs ditransfer, TRANSFER BANK 1/2/3,
Kurang Transfer, Bank Tujuan, No Referensi) + baris JUMLAH. Kolom
TRANSFER BANK 1/2/3 terisi mengikuti kolom Bank Tujuan tiap baris (contoh:
Bank Tujuan Transfer Bank 2 hanya mengisi TRANSFER BANK 2 dengan nilai BPKB
dkk; komponen lain masuk Kurang Transfer). Kolom Bank Tujuan dan No
Referensi berisi nilai dari kolom input baris tersebut.

Tiap baris transfer bank berisi Bank Tujuan / No Referensi / Tgl Transfer dari
kotak bank yang sesuai.
File hasil export bisa di-upload balik ke aplikasi (round-trip) — semua data
termasuk 3 bank terbaca lagi. File Excel asli (19 kolom, footer tunggal) juga
tetap didukung: info footer dipakai untuk mengisi 3 kotak bank.

## Catatan

- Aplikasi murni HTML + JavaScript (SheetJS & html2pdf via CDN), tanpa server.
- Kalau upload file 23-kolom hasil export sendiri, data juga terbaca balik (round-trip).
