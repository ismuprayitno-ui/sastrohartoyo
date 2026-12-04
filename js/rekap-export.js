/*
 * rekap-export.js
 * Pembantu tombol "Ekspor Excel" untuk halaman Rekap.
 *
 * Excel yang dihasilkan SELALU berupa satu tabel datar:
 *
 *   baris 1 : judul (hanya di kolom A, tanpa merge)
 *   baris 2 : Periode | : dd/mm/yyyy
 *   baris 3 : kosong
 *   baris 4 : header kolom
 *   baris 5..: data
 *   terakhir : Jumlah Total
 *
 * Tidak ada penggabungan sel (merge) sama sekali.
 *
 * Pemakaian (dari halaman):
 *
 *   RekapExcel.unduh({
 *     judul   : 'REKAP TAGIHAN BYD',
 *     periode : '04/12/2026',
 *     // Opsional: ganti baris "Periode" dengan beberapa baris info.
 *     // info    : [['Pelanggan', ': PT ...'], ['No. Tagihan', ': INV-...']],
 *     kepala  : ['No', 'Nama Cabang', ...],
 *     baris   : [[1, 'PT ...', ...], ...],
 *     total   : RekapExcel.totalBaris(baris, [4,5,6,7,8,9], 10),
 *     uang    : [6, 7, 8, 9],   // kolom uang (0-based) -> format #,##0
 *     tengah  : [0, 5],
 *     kiri    : [1, 2, 3, 4],
 *     lebar   : [6, 32, 24, ...],
 *     nama    : 'REKAP-BYD-2026-12-04.xlsx',
 *     sheet   : 'Rekap',   // opsional, default 'Rekap'
 *     statusEl: document.getElementById('status')
 *   });
 */
(function (global) {
	'use strict';

	var WARNA_KEPALA = 'FF1F4E79';
	var WARNA_TOTAL  = 'FFF2F2F2';
	var GARIS = {
		top:    { style: 'thin', color: { rgb: 'FF000000' } },
		bottom: { style: 'thin', color: { rgb: 'FF000000' } },
		left:   { style: 'thin', color: { rgb: 'FF000000' } },
		right:  { style: 'thin', color: { rgb: 'FF000000' } }
	};

	// ====================== Angka & teks ======================
	function text(v) {
		return v === null || v === undefined ? '' : String(v).trim();
	}

	// Tampilkan teks apa adanya (jangan dianggap tag HTML)
	function esc(v) {
		return text(v)
			.replace(/&/g, '&amp;')
			.replace(/</g, '&lt;')
			.replace(/>/g, '&gt;')
			.replace(/"/g, '&quot;');
	}

	// Angka dari API bisa berupa "150000", "150.000", atau "1.500,50".
	function toInt(v) {
		if (typeof v === 'number') return isFinite(v) ? Math.round(v) : 0;
		var s = text(v);
		if (!s) return 0;
		s = s.replace(/[^0-9,.\-]/g, '');
		if (s.indexOf(',') >= 0) {
			s = s.replace(/\./g, '').replace(',', '.');
		} else {
			s = s.replace(/\./g, '');
		}
		var n = parseFloat(s);
		return isFinite(n) ? Math.round(n) : 0;
	}

	function fmt(n) {
		return toInt(n).toLocaleString('id-ID');
	}

	function todayISO() {
		var d = new Date();
		var b = d.getMonth() + 1;
		var t = d.getDate();
		return d.getFullYear() + '-' + (b < 10 ? '0' + b : b) + '-' + (t < 10 ? '0' + t : t);
	}

	// yyyy-mm-dd -> dd/mm/yyyy
	function formatIndonesia(tanggal) {
		if (!tanggal) return '-';
		var parts = String(tanggal).split('-');
		if (parts.length !== 3) return tanggal;
		return parts[2] + '/' + parts[1] + '/' + parts[0];
	}

	function showStatus(el, pesan, jenis) {
		if (!el) return;
		el.textContent = pesan || '';
		el.className = jenis || '';
	}

	// Jumlahkan kolom angka untuk baris "Jumlah Total".
	function totalBaris(baris, kolomAngka, jumlahKolom, label) {
		var out = [];
		for (var c = 0; c < jumlahKolom; c++) out.push('');
		out[0] = label || 'Jumlah Total';
		(kolomAngka || []).forEach(function (c) {
			var s = 0;
			baris.forEach(function (r) { s += Number(r[c]) || 0; });
			out[c] = s;
		});
		return out;
	}

	// ====================== Bantu Excel ======================
	function adaExcel() {
		return typeof global.XLSX !== 'undefined' && !!global.XLSX && !!global.XLSX.utils;
	}

	function unduhBlob(blob, nama) {
		var url = URL.createObjectURL(blob);
		var a = document.createElement('a');
		a.href = url;
		a.download = nama;
		document.body.appendChild(a);
		a.click();
		document.body.removeChild(a);
		setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
	}

	function beriGaya(ws, r1, c1, r2, c2, style) {
		for (var r = r1; r <= r2; r++) {
			for (var c = c1; c <= c2; c++) {
				var addr = global.XLSX.utils.encode_cell({ r: r, c: c });
				if (!ws[addr]) ws[addr] = { t: 's', v: '' };
				ws[addr].s = style;
			}
		}
	}

	function gayaKepala() {
		return {
			font: { bold: true, sz: 10, name: 'Arial', color: { rgb: 'FFFFFFFF' } },
			fill: { patternType: 'solid', fgColor: { rgb: WARNA_KEPALA } },
			alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
			border: GARIS
		};
	}

	function gayaIsi(align) {
		return {
			font: { sz: 10, name: 'Arial' },
			alignment: { horizontal: align || 'left', vertical: 'center' },
			border: GARIS
		};
	}

	function gayaTotal(align) {
		return {
			font: { bold: true, sz: 10, name: 'Arial' },
			fill: { patternType: 'solid', fgColor: { rgb: WARNA_TOTAL } },
			alignment: { horizontal: align || 'left', vertical: 'center' },
			border: GARIS
		};
	}

	function barisInfo(o) {
		if (o.info && o.info.length) return o.info;
		return [['Periode', ': ' + o.periode]];
	}

	function buatAoa(o) {
		var aoa = [[o.judul]];
		barisInfo(o).forEach(function (r) { aoa.push([r[0], r[1]]); });
		aoa.push([]);
		aoa.push(o.kepala.slice());
		for (var i = 0; i < o.baris.length; i++) aoa.push(o.baris[i].slice());
		aoa.push(o.total.slice());
		return aoa;
	}

	// Cadangan bila library Excel tidak ada: unduh CSV.
	function exportCsv(o, nama) {
		var sep = ';';
		var kutip = function (v) { return '"' + text(v).replace(/"/g, '""') + '"'; };
		var aoa = buatAoa(o);
		var out = aoa.map(function (row) {
			return row.map(kutip).join(sep);
		});
		unduhBlob(new Blob(['\uFEFF' + out.join('\r\n')], { type: 'text/csv;charset=utf-8;' }), nama);
	}

	function unduh(o) {
		var statusEl = o.statusEl || null;

		if (!o.baris || !o.baris.length) {
			showStatus(statusEl, 'Tampilkan rekap terlebih dahulu sebelum mengekspor Excel.', 'warn');
			return;
		}

		if (!adaExcel()) {
			showStatus(statusEl, 'Library Excel tidak ditemukan - mengunduh CSV (tetap bisa dibuka di Excel).', 'warn');
			exportCsv(o, o.nama.replace(/\.xlsx$/, '.csv'));
			return;
		}

		try {
			var XLSX = global.XLSX;
			var aoa = buatAoa(o);
			var ws = XLSX.utils.aoa_to_sheet(aoa);

			var n         = o.baris.length;
			var info      = barisInfo(o);
			var nInfo     = info.length;
			var rKepala   = nInfo + 2;    // 0-based baris header (judul + info + kosong)
			var rPertama  = rKepala + 1;  // 0-based baris data pertama
			var rTotal    = rPertama + n; // 0-based baris total
			var nKol      = o.kepala.length;
			var kolomAkhir = XLSX.utils.encode_col(nKol - 1);

			// Tanpa merger: hanya lebar kolom, tidak ada ws['!merges'].
			ws['!cols'] = (o.lebar || []).map(function (w) { return { wch: w }; });
			ws['!rows'] = [{ hpt: 22 }];
			for (var ri = 0; ri < nInfo; ri++) ws['!rows'].push(null);
			ws['!rows'].push(null);
			ws['!rows'].push({ hpt: 26 });

			// Judul & baris info (Periode / Pelanggan / No. Tagihan)
			beriGaya(ws, 0, 0, 0, 0, { font: { bold: true, sz: 14, name: 'Arial' } });
			for (var rInfo = 0; rInfo < nInfo; rInfo++) {
				beriGaya(ws, 1 + rInfo, 0, 1 + rInfo, 0, { font: { bold: true, sz: 10, name: 'Arial' } });
				beriGaya(ws, 1 + rInfo, 1, 1 + rInfo, 1, { font: { sz: 10, name: 'Arial' } });
			}

			// Header tabel
			beriGaya(ws, rKepala, 0, rKepala, nKol - 1, gayaKepala());

			// Isi
			var tengah = gayaIsi('center');
			var kiri   = gayaIsi('left');
			var kanan  = gayaIsi('right');

			for (var r = rPertama; r < rTotal; r++) {
				(o.tengah || []).forEach(function (c) { beriGaya(ws, r, c, r, c, tengah); });
				(o.kiri || []).forEach(function (c) { beriGaya(ws, r, c, r, c, kiri); });
				(o.uang || []).forEach(function (c) {
					beriGaya(ws, r, c, r, c, kanan);
					var addr = XLSX.utils.encode_cell({ r: r, c: c });
					if (ws[addr]) { ws[addr].z = '#,##0'; ws[addr].t = 'n'; }
				});
			}

			// Baris total (tetap datar, angka di kolomnya masing-masing)
			beriGaya(ws, rTotal, 0, rTotal, 0, gayaTotal('right'));
			for (var c2 = 1; c2 < nKol; c2++) {
				beriGaya(ws, rTotal, c2, rTotal, c2, gayaTotal('left'));
			}
			(o.uang || []).forEach(function (c) {
				beriGaya(ws, rTotal, c, rTotal, c, gayaTotal('right'));
				var addr2 = XLSX.utils.encode_cell({ r: rTotal, c: c });
				if (ws[addr2]) { ws[addr2].z = '#,##0'; ws[addr2].t = 'n'; }
			});

			// Filter hanya mencakup header s.d. data terakhir (total tidak ikut)
			ws['!autofilter'] = {
				ref: 'A' + (rKepala + 1) + ':' + kolomAkhir + (rPertama + n)
			};

			var wb = XLSX.utils.book_new();
			XLSX.utils.book_append_sheet(wb, ws, o.sheet || 'Rekap');

			var buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellStyles: true });
			unduhBlob(new Blob([buf], {
				type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
			}), o.nama);

			showStatus(statusEl, 'Excel disimpan sebagai ' + o.nama + '.', 'ok');
		} catch (e) {
			showStatus(statusEl, 'Gagal membuat Excel: ' + (e && e.message ? e.message : String(e)), 'error');
			console.error(e);
		}
	}

	global.RekapExcel = {
		text: text,
		esc: esc,
		toInt: toInt,
		fmt: fmt,
		todayISO: todayISO,
		formatIndonesia: formatIndonesia,
		showStatus: showStatus,
		totalBaris: totalBaris,
		unduh: unduh
	};
})(window);
