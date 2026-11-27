# Analisa File: input_transfer_wuling.xlsx

## Gambaran Umum

File ini adalah form input transfer Wuling. Terdiri dari 3 bagian:
1. **Header info** (baris 1)
2. **Tabel detail unit** (mulai baris 2)
3. **Footer info pembayaran/transfer** (baris 5)

## 1. Header (Baris 1)

| Sel | Isi | Keterangan |
|-----|-----|-----------|
| A1:C1 (merge) | Tgl. Order | Label |
| E1 | 5 Januari 2026 | Tanggal order (format teks tanggal Indonesia) |
| G1 | Proses Normal | Status proses (misal: Proses Normal / dll) |

## 2. Tabel Detail Unit (Baris 2 = header kolom)

| # | Kolom | Sel | Tipe | Contoh | Catatan |
|---|-------|-----|------|--------|---------|
| 1 | No | A | number | 1 | Nomor urut |
| 2 | No Surat Tugas | B | text | FRD-512026-8704-SCIK | Kode unik, suffix menentukan Samsat |
| 3 | SPK | C | text | F20250700593 | |
| 4 | Tgl Faktur | D | date | 27-Dec-25 | |
| 5 | Cabang | E | text | KALIMALANG | |
| 6 | Nama | F | text | RANDY ARNAS | Nama customer |
| 7 | No Rangka | G | text | MK3BAAH90RJ001395 | |
| 8 | Tipe | H | text | New Almaz 2.0L T Lux+ SC CVT 2A HYBRID - R24 | |
| 9 | Notis | I | number | 47.182.900 | Harga notis unit |
| 10 | BPKB-BRI | J | number | 375.000 | |
| 11 | BPKB | K | number | 1.055.000 | Ada rumus breakdown: 735000+150000+20000+150000 |
| 12 | K Gesek | L | number | 38.000 | Rumus: 18000+20000 |
| 13 | Proses | M | number | 855.000 | Rumus: 330000+150000+225000+150000 |
| 14 | Sput Samsat | N | number | 50.000 | |
| 15 | STCK | O | number | 76.000 | |
| 16 | kasir | P | number | 3.000 | |
| 17 | Sput POLDA | Q | number | (kosong) | |
| 18 | Keterangan | R | text | BEBAS | |
| 19 | Samsat | S | text | Cikarang | OTOMATIS dari suffix No Surat Tugas |

### Logika Kolom Samsat (OTOMATIS)

Kolom Samsat diisi otomatis berdasarkan **suffix (huruf akhir) No Surat Tugas**:

| Suffix | Samsat |
|--------|--------|
| SBEK | Bekasi |
| SCIK | Cikarang |
| SSUK | Sukmajaya |
| SCIN | Cinere |
| SCLG | Cilegon |
| SBLR | Balaraja |
| SSRKT | Serang Kota |
| SSRKB | Serang Kab |
| SLBK | Lebak |
| SPDGL | Pandeglang |
| SJTI | Timur |
| SJUP | Utara |
| SJPU | Pusat |
| SJBA | Barat |
| SJSE | Selatan |

## 3. Footer Pembayaran (Baris 5)

| Sel | Isi | Keterangan |
|-----|-----|-----------|
| O5 | 1.544.000 | **TOTAL TRANSFER** = rumus `J+K+L+O+Q` per baris (BPKB-BRI + BPKB + K Gesek + STCK + Sput POLDA) |
| P5 | 1544000 | Mirror dari total (kolom kasir) |
| Q5 | BCA Mariam | Nama bank / akun tujuan transfer |
| R5 | 26010600636957 | Nomor rekening tujuan |
| S5 | 6-Jan | Tanggal transfer |

### Rumus Total Transfer

```
Total = BPKB-BRI + BPKB + K Gesek + STCK + Sput POLDA
```

Kolom yang TIDAK dihitung di total: Notis, Proses, Sput Samsat, kasir.

Contoh cek: 375.000 + 1.055.000 + 38.000 + 76.000 + 0 = **1.544.000** ✔

## 4. Kesimpulan untuk Form Input & View

### Form Input harus punya:
- Field header: Tgl. Order (date), Status proses
- Tabel input dinamis (bisa tambah baris) dengan 19 kolom di atas
- Auto-isi Samsat dari suffix No Surat Tugas
- Kalkulasi total transfer otomatis per baris & keseluruhan
- Footer pembayaran: bank tujuan, no. rekening, tanggal transfer

### View harus menampilkan:
- Header info (tgl order, status)
- Tabel semua unit (19 kolom)
- Baris total
- Info transfer (bank, rekening, tanggal)
- Export Excel sesuai format asli
