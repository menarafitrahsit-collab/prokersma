/**
 * =====================================================================
 *  Code.gs – FONDASI APLIKASI PROGRAM KERJA SEKOLAH
 *  Berisi: nama sheet (SH), fungsi bantu, pembuat struktur sheet,
 *  dan menu spreadsheet. Dipakai oleh WebApp.gs.
 *  Pakai bersama: WebApp.gs + Index.html
 * =====================================================================
 */

const SH = {
  CFG: 'Config', REF: 'Referensi', DASH: 'Dashboard', PROG: 'Program_Tahunan',
  RABH: 'RAB_Header', RABD: 'RAB_Detail', LAP: 'Laporan_Kegiatan',
  KEU: 'Keuangan', EVAL: 'Evaluasi', LOG: 'Log'
};
const KATEGORI_PROGRAM = ['UNGGULAN', 'UNGGULAN PRIORITAS', 'UMUM PRIORITAS', 'UMUM', 'DITANGGUHKAN'];
const MAX_PROG = 500;      // batas jumlah kegiatan
const BARIS_RUMUS = 1000;  // jumlah baris yang disiapkan rumusnya (RAB_Header, Evaluasi)

/* ---------------------------- MENU ---------------------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Web App')
    .addItem('1. Siapkan Struktur Sheet', 'setupSpreadsheet')
    .addItem('2. Buat Akun Awal (Kepsek/Waka/Bendahara)', 'setupPengguna')
    .addItem('3. Impor Program Awal (proker_sma)', 'importProgramAwal')
    .addItem('4. Perbarui Kolom Program (setelah update aplikasi)', 'migrasiKolomProgram')
    .addToUi();
}

/* ------------------------ FUNGSI BANTU ------------------------ */
function pad_(n, w) { return String(n).padStart(w, '0'); }
function rp_(n) { return String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

function cfg_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.CFG);
  if (!sh) return '';
  const v = sh.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === key) return v[i][1];
  return '';
}

function log_(aksi, detail) {
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(SH.LOG);
    if (!sh) { sh = ss.insertSheet(SH.LOG); sh.getRange(1, 1, 1, 3).setValues([['Waktu', 'Aksi', 'Detail']]); hdr_(sh, 3); }
    sh.appendRow([new Date(), aksi, detail]);
  } catch (e) { /* log tidak boleh menggagalkan proses utama */ }
}

// Baca tabel: baris dianggap ada bila kolom `keyHeader` tidak kosong. Hasil: array objek {judulKolom: nilai}
function readTable_(sheetName, keyHeader) {
  const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh) throw new Error('Sheet "' + sheetName + '" tidak ditemukan. Jalankan menu Web App → Siapkan Struktur Sheet.');
  const v = sh.getDataRange().getValues();
  const head = v[0].map(h => String(h).trim()), ki = head.indexOf(keyHeader);
  if (ki < 0) throw new Error('Kolom "' + keyHeader + '" tidak ada di sheet ' + sheetName + '.');
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i][ki] === '' || v[i][ki] === null) continue;
    const o = {};
    head.forEach((h, j) => { o[h] = v[i][j]; });
    out.push(o);
  }
  return out;
}

function nextRow_(sh, col) {
  const v = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === '') return i + 1;
  sh.insertRowsAfter(sh.getMaxRows(), 50);
  return v.length + 1;
}

function nextNum_(sh, col, prefix) {
  const v = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  let max = 0;
  for (let i = 1; i < v.length; i++) {
    const s = String(v[i][0]);
    if (s.indexOf(prefix) === 0) { const n = parseInt(s.slice(prefix.length), 10); if (n > max) max = n; }
  }
  return max + 1;
}
function nextId_(sh, col, prefix, digits) { return prefix + pad_(nextNum_(sh, col, prefix), digits); }

function hdr_(sh, n) {
  sh.getRange(1, 1, 1, n).setBackground('#1F4E79').setFontColor('#FFFFFF').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true);
  sh.setFrozenRows(1);
}


/* --------- MIGRASI: kolom Program_Tahunan disesuaikan dengan data proker (aman dijalankan berulang) --------- */
// Program → Kategori, Indikator Keberhasilan → Tujuan, + kolom Kerjasama, + daftar Kategori di Referensi.
// Catatan hasil impor lama ("Tujuan: … | Kerja sama: …") dipecah ke kolom Tujuan dan Kerjasama.
function migrasiKolomProgram_() {
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SH.PROG), ref = ss.getSheetByName(SH.REF);
  if (!sh) return { pecah: 0 };
  if (sh.getMaxColumns() < 15) sh.insertColumnsAfter(sh.getMaxColumns(), 15 - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, 15).getValues()[0].map(h => String(h).trim());
  if (head[2] === 'Program') sh.getRange(1, 3).setValue('Kategori');
  if (head[5] === 'Indikator Keberhasilan') sh.getRange(1, 6).setValue('Tujuan');
  if (head[14] !== 'Kerjasama') {
    sh.getRange(1, 14).copyTo(sh.getRange(1, 15), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(1, 15).setValue('Kerjasama'); sh.setColumnWidth(15, 160);
  }
  // pecah Catatan hasil impor lama
  const n = Math.max(sh.getMaxRows() - 1, 1), v = sh.getRange(2, 1, n, 15).getValues();
  const tuj = v.map(r => [r[5]]), cn = v.map(r => [r[13], r[14]]);
  let pecah = 0;
  v.forEach((r, i) => {
    const m = String(r[0]) && String(r[13]).match(/^(?:Tujuan: (.*?))?(?: \| )?(?:Kerja sama: (.*))?$/);
    if (!m || (!m[1] && !m[2]) || r[5] !== '' || r[14] !== '') return;
    tuj[i] = [m[1] || '']; cn[i] = ['', m[2] || '']; pecah++;
  });
  if (pecah) { sh.getRange(2, 6, n, 1).setValues(tuj); sh.getRange(2, 14, n, 2).setValues(cn); }
  // daftar Kategori di Referensi
  if (ref) {
    const hr = ref.getRange(1, 1, 1, Math.max(ref.getLastColumn(), 1)).getValues()[0].map(h => String(h).trim());
    if (hr.indexOf('Kategori') < 0) {
      const col = hr.length + 1;
      ref.getRange(1, 1).copyTo(ref.getRange(1, col), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      ref.getRange(1, col).setValue('Kategori');
      ref.getRange(2, col, KATEGORI_PROGRAM.length, 1).setValues(KATEGORI_PROGRAM.map(x => [x]));
      ref.setColumnWidth(col, 170);
    }
    const kc = ref.getRange(1, 1, 1, ref.getLastColumn()).getValues()[0].map(h => String(h).trim()).indexOf('Kategori') + 1;
    sh.getRange(2, 3, MAX_PROG, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(ref.getRange(2, kc, 20, 1), true).setAllowInvalid(true).build());
  }
  if (pecah) log_('Migrasi kolom program', pecah + ' baris dipecah ke Tujuan/Kerjasama');
  return { pecah: pecah };
}
function migrasiKolomProgram() {
  const r = migrasiKolomProgram_();
  SpreadsheetApp.getUi().alert('Perbarui Kolom Program', 'Selesai.\n\nKolom Program_Tahunan: Kategori, Tujuan, Kerjasama.\nCatatan lama dipecah ke Tujuan/Kerjasama: ' + r.pecah + ' baris.\n\nSekarang deploy ulang web app (New version).', SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ------------------ PEMBUAT STRUKTUR SHEET ------------------ */
// Aman dijalankan berulang: sheet yang sudah ada TIDAK diubah atau ditimpa.
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActive(), dibuat = [], dilewati = [];
  const buat = (nama, fn) => { if (ss.getSheetByName(nama)) { dilewati.push(nama); return; } fn(ss.insertSheet(nama)); dibuat.push(nama); };
  const ID = "IFERROR(INDEX(Program_Tahunan!$%C:$%C,MATCH($C%r,Program_Tahunan!$A:$A,0)),\"\")";
  const idx = (kol, r) => ID.replace(/%C/g, kol).replace('%r', r);

  buat(SH.CFG, sh => {
    sh.getRange(1, 1, 1, 2).setValues([['Pengaturan', 'Isi']]); hdr_(sh, 2);
    sh.getRange(2, 1, 9, 2).setValues([
      ['Nama Sekolah', 'Nama Sekolah Anda'], ['Tahun Ajaran', '2026/2027'], ['Tanggal Mulai Tahun Ajaran', new Date(2026, 6, 13)],
      ['Kepala Sekolah', ''], ['Email Kepala Sekolah', ''], ['Email Wakil Kepala Sekolah (Verifikator)', ''],
      ['Bendahara', ''], ['Email Bendahara', ''], ['ID Folder Drive Laporan (opsional)', '']]);
    sh.getRange(4, 2).setNumberFormat('dd/mm/yyyy');
    sh.setColumnWidth(1, 300); sh.setColumnWidth(2, 320);
  });

  buat(SH.REF, sh => {
    const kolom = {
      'Bidang': ['Kurikulum', 'Kesiswaan', 'Sarana & Prasarana', 'Humas & Kemitraan', 'Keagamaan & Karakter', 'Keuangan & Administrasi', 'SDM & Pengembangan Guru'],
      'Sumber Dana': ['BOS', 'BOP', 'Komite / Iuran Orang Tua', 'Donatur / CSR', 'Lainnya'],
      'Status Program': ['Direncanakan', 'Berjalan', 'Selesai', 'Ditunda', 'Dibatalkan'],
      'Status RAB': ['Draft', 'Diajukan', 'Diverifikasi', 'Disetujui', 'Ditolak', 'Dicairkan', 'Selesai'],
      'Periode Evaluasi': ['TW1', 'TW2', 'TW3', 'TW4', 'SMT1', 'SMT2'],
      'Jenis Transaksi': ['Pemasukan', 'Pengeluaran'],
      'Status Laporan': ['Draft', 'Final'],
      'Kategori': KATEGORI_PROGRAM
    };
    const names = Object.keys(kolom);
    sh.getRange(1, 1, 1, names.length).setValues([names]); hdr_(sh, names.length);
    names.forEach((n, i) => sh.getRange(2, i + 1, kolom[n].length, 1).setValues(kolom[n].map(x => [x])));
    sh.setColumnWidths(1, names.length, 170);
  });

  buat(SH.PROG, sh => {
    const h = ['ID Kegiatan', 'Bidang', 'Kategori', 'Kegiatan', 'Sasaran', 'Tujuan', 'Target (angka)', 'Penanggung Jawab',
      'Tgl Mulai', 'Tgl Selesai', 'Pagu Anggaran (Rp)', 'Sumber Dana', 'Status', 'Catatan', 'Kerjasama'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    sh.getRange(2, 9, MAX_PROG, 2).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 11, MAX_PROG, 1).setNumberFormat('#,##0');
    const dv = (col) => SpreadsheetApp.newDataValidation().requireValueInRange(ss.getSheetByName(SH.REF).getRange(2, col, 20, 1), true).setAllowInvalid(true).build();
    sh.getRange(2, 2, MAX_PROG, 1).setDataValidation(dv(1));
    sh.getRange(2, 12, MAX_PROG, 1).setDataValidation(dv(2));
    sh.getRange(2, 13, MAX_PROG, 1).setDataValidation(dv(3));
    sh.getRange(2, 3, MAX_PROG, 1).setDataValidation(dv(8));
    sh.setColumnWidths(1, 15, 130); sh.setColumnWidth(4, 240);
  });

  buat(SH.RABH, sh => {
    const h = ['No RAB', 'Tanggal', 'ID Kegiatan', 'Kegiatan', 'Bidang', 'Pengaju', 'Email Pengaju', 'Total RAB (Rp)', 'Pagu Kegiatan (Rp)',
      'Cek Pagu', 'Status', 'Catatan Verifikator/Kepsek', 'Update Terakhir'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    const f = [];
    for (let r = 2; r < 2 + BARIS_RUMUS; r++) f.push([
      '=IF($C' + r + '="","",' + idx('D', r) + ')', '=IF($C' + r + '="","",' + idx('B', r) + ')'
    ]);
    sh.getRange(2, 4, BARIS_RUMUS, 2).setFormulas(f);
    const g = [];
    for (let r = 2; r < 2 + BARIS_RUMUS; r++) g.push([
      '=IF($A' + r + '="","",SUMIF(RAB_Detail!$A:$A,$A' + r + ',RAB_Detail!$F:$F))',
      '=IF($C' + r + '="","",' + idx('K', r) + ')',
      '=IF($A' + r + '="","",IF($H' + r + '>N($I' + r + '),"MELEBIHI PAGU","OK"))'
    ]);
    sh.getRange(2, 8, BARIS_RUMUS, 3).setFormulas(g);
    sh.getRange(2, 2, BARIS_RUMUS, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 8, BARIS_RUMUS, 2).setNumberFormat('#,##0');
    sh.getRange(2, 13, BARIS_RUMUS, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    sh.setColumnWidths(1, 13, 120); sh.setColumnWidth(4, 220); sh.setColumnWidth(12, 240);
  });

  buat(SH.RABD, sh => {
    const h = ['No RAB', 'Uraian', 'Volume', 'Satuan', 'Harga Satuan (Rp)', 'Jumlah (Rp)', 'Keterangan'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    sh.getRange(2, 5, 2000, 2).setNumberFormat('#,##0');
    sh.setColumnWidths(1, 7, 120); sh.setColumnWidth(2, 260);
  });

  buat(SH.LAP, sh => {
    const h = ['ID Laporan', 'ID Kegiatan', 'Kegiatan', 'Tgl Pelaksanaan', 'Tempat', 'Jumlah Peserta', 'Uraian Hasil', 'Kendala',
      'Tindak Lanjut', 'Link Dokumentasi', 'Pelapor', 'Realisasi Biaya (Rp)', 'Status Laporan'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    sh.getRange(2, 4, 2000, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 12, 2000, 1).setNumberFormat('#,##0');
    sh.setColumnWidths(1, 13, 130); sh.setColumnWidth(7, 280);
  });

  buat(SH.KEU, sh => {
    const h = ['ID Transaksi', 'Tanggal', 'No RAB', 'ID Kegiatan', 'Bidang', 'Uraian', 'Jenis', 'Sumber Dana', 'Jumlah (Rp)', 'No Bukti', 'Link Bukti', 'Dicatat Oleh'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    sh.getRange(2, 2, 5000, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 9, 5000, 1).setNumberFormat('#,##0');
    sh.setColumnWidths(1, 12, 120); sh.setColumnWidth(6, 260);
  });

  buat(SH.EVAL, sh => {
    const h = ['ID Evaluasi', 'Periode', 'ID Kegiatan', 'Kegiatan', 'Target', 'Capaian', '% Capaian', 'Penilaian', 'Kendala', 'Tindak Lanjut',
      'Evaluator', 'Tgl Evaluasi', 'Realisasi Anggaran (Rp)', 'Serapan %'];
    sh.getRange(1, 1, 1, h.length).setValues([h]); hdr_(sh, h.length);
    const n = BARIS_RUMUS, a = [], b = [], c = [];
    for (let r = 2; r < 2 + n; r++) {
      a.push(['=IF($C' + r + '="","",' + idx('D', r) + ')', '=IF($C' + r + '="","",' + idx('G', r) + ')']);
      b.push(['=IF(OR($A' + r + '="",$F' + r + '="",N($E' + r + ')=0),"",$F' + r + '/$E' + r + ')',
        '=IF($G' + r + '="","",IF($G' + r + '>=1,"Tercapai",IF($G' + r + '>=0.6,"Sebagian","Belum Tercapai")))']);
      c.push(['=IF($C' + r + '="","",SUMIFS(Keuangan!$I:$I,Keuangan!$D:$D,$C' + r + ',Keuangan!$G:$G,"Pengeluaran"))',
        '=IF($C' + r + '="","",IFERROR($M' + r + '/INDEX(Program_Tahunan!$K:$K,MATCH($C' + r + ',Program_Tahunan!$A:$A,0)),""))']);
    }
    sh.getRange(2, 4, n, 2).setFormulas(a);
    sh.getRange(2, 7, n, 2).setFormulas(b);
    sh.getRange(2, 13, n, 2).setFormulas(c);
    sh.getRange(2, 7, n, 1).setNumberFormat('0%'); sh.getRange(2, 14, n, 1).setNumberFormat('0%');
    sh.getRange(2, 13, n, 1).setNumberFormat('#,##0'); sh.getRange(2, 12, n, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    sh.setColumnWidths(1, 14, 120); sh.setColumnWidth(4, 220);
  });

  buat(SH.DASH, sh => {
    sh.getRange(1, 1).setValue('DASHBOARD PROGRAM KERJA').setFontWeight('bold').setFontSize(14);
    const h = ['Bidang', 'Jumlah Kegiatan', 'Selesai', '% Selesai', 'Pagu (Rp)', 'Ajuan RAB (Rp)', 'RAB Disetujui (Rp)', 'Realisasi (Rp)', 'Sisa Pagu (Rp)', 'Serapan %'];
    sh.getRange(3, 1, 1, 10).setValues([h]); hdr_(sh, 10); sh.setFrozenRows(0);
    const P = 'Program_Tahunan', R = 'RAB_Header';
    const rows = [];
    for (let r = 4; r <= 10; r++) {
      const sum = (extra) => 'SUMIFS(' + R + '!$H:$H,' + R + '!$E:$E,$A' + r + (extra || '') + ')';
      rows.push([
        '=IF(Referensi!A' + (r - 2) + '="","",Referensi!A' + (r - 2) + ')',
        '=IF($A' + r + '="","",COUNTIF(' + P + '!$B:$B,$A' + r + '))',
        '=IF($A' + r + '="","",COUNTIFS(' + P + '!$B:$B,$A' + r + ',' + P + '!$M:$M,"Selesai"))',
        '=IF($A' + r + '="","",IF(B' + r + '=0,0,C' + r + '/B' + r + '))',
        '=IF($A' + r + '="","",SUMIF(' + P + '!$B:$B,$A' + r + ',' + P + '!$K:$K))',
        '=IF($A' + r + '="","",' + sum() + '-' + sum(',' + R + '!$K:$K,"Draft"') + '-' + sum(',' + R + '!$K:$K,"Ditolak"') + ')',
        '=IF($A' + r + '="","",' + sum(',' + R + '!$K:$K,"Disetujui"') + '+' + sum(',' + R + '!$K:$K,"Dicairkan"') + '+' + sum(',' + R + '!$K:$K,"Selesai"') + ')',
        '=IF($A' + r + '="","",SUMIFS(Keuangan!$I:$I,Keuangan!$E:$E,$A' + r + ',Keuangan!$G:$G,"Pengeluaran"))',
        '=IF($A' + r + '="","",E' + r + '-H' + r + ')',
        '=IF($A' + r + '="","",IF(E' + r + '=0,0,H' + r + '/E' + r + '))'
      ]);
    }
    sh.getRange(4, 1, 7, 10).setFormulas(rows);
    const tot = ['TOTAL', '=SUM(B4:B10)', '=SUM(C4:C10)', '=IF(B11=0,0,C11/B11)', '=SUM(E4:E10)', '=SUM(F4:F10)', '=SUM(G4:G10)', '=SUM(H4:H10)', '=SUM(I4:I10)', '=IF(E11=0,0,H11/E11)'];
    sh.getRange(11, 1, 1, 10).setFormulas([tot]).setFontWeight('bold').setBackground('#E8EDF3');
    sh.getRange(4, 4, 8, 1).setNumberFormat('0%'); sh.getRange(4, 10, 8, 1).setNumberFormat('0%');
    sh.getRange(4, 5, 8, 5).setNumberFormat('#,##0'); sh.getRange(4, 10, 8, 1).setNumberFormat('0%');
    sh.getRange(13, 1).setValue('KAS').setFontWeight('bold');
    sh.getRange(14, 1, 3, 2).setFormulas([
      ['Total Pemasukan', '=SUMIFS(Keuangan!$I:$I,Keuangan!$G:$G,"Pemasukan")'],
      ['Total Pengeluaran', '=SUMIFS(Keuangan!$I:$I,Keuangan!$G:$G,"Pengeluaran")'],
      ['Saldo Kas', '=B14-B15']]);
    sh.getRange(14, 2, 3, 1).setNumberFormat('#,##0');
    sh.setColumnWidths(1, 10, 130); sh.setColumnWidth(1, 200);
  });

  // Urutan tab rapi + hapus lembar kosong bawaan bila ada
  const bawaan = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet1'.replace('Sheet', 'Lembar'));
  if (bawaan && ss.getSheets().length > 1 && bawaan.getLastRow() === 0 && bawaan.getLastColumn() === 0) ss.deleteSheet(bawaan);
  SpreadsheetApp.flush();
  const pesan = (dibuat.length ? 'Sheet dibuat: ' + dibuat.join(', ') + '.\n\n' : 'Tidak ada sheet baru.\n\n') +
    (dilewati.length ? 'Sudah ada (tidak diubah): ' + dilewati.join(', ') + '.\n\n' : '') +
    'LANGKAH BERIKUTNYA:\n1) Isi sheet Config (nama sekolah, tanggal mulai tahun ajaran, email Kepala Sekolah/Wakasek/Bendahara).\n2) Menu Web App → Buat Akun Awal.';
  try { SpreadsheetApp.getUi().alert('Struktur Sheet', pesan, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { console.log(pesan); }
}