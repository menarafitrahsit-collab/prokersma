/**
 * =====================================================================
 *  WEB APP – PROGRAM KERJA SEKOLAH  (tambahan untuk Code.gs)
 *  File ini bergantung pada Code.gs (SH, readTable_, cfg_, nextId_, dst).
 *  Pasangkan dengan file HTML bernama "Index".
 *
 *  PERBAIKAN: total RAB kini dihitung langsung dari sheet RAB_Detail
 *  (totalPerRAB_), tidak lagi membaca kolom rumus "Total RAB" di
 *  RAB_Header. Ini menghilangkan pesan keliru "RAB belum memiliki rincian".
 * =====================================================================
 */

const BLOKIR_MELEBIHI_PAGU = true;   // RAB yang melebihi pagu tidak bisa diajukan
const RAB_DISETUJUI = ['Disetujui', 'Dicairkan', 'Selesai'];
const REFKEY = {
  'Bidang': 'bidang', 'Sumber Dana': 'sumber', 'Status Program': 'statusProgram', 'Status RAB': 'statusRab',
  'Periode Evaluasi': 'periode', 'Jenis Transaksi': 'jenis', 'Status Laporan': 'statusLaporan', 'Kategori': 'kategori'
};
// status lama → { status baru : [peran yang boleh] }
const TRANSISI = {
  'Draft':        { 'Diajukan': ['owner', 'waka', 'kepsek'] },
  'Ditolak':      { 'Diajukan': ['owner', 'waka', 'kepsek'] },
  'Diajukan':     { 'Diverifikasi': ['waka', 'kepsek'], 'Ditolak': ['waka', 'kepsek'] },
  'Diverifikasi': { 'Disetujui': ['kepsek'], 'Ditolak': ['kepsek'] },
  'Disetujui':    { 'Dicairkan': ['bendahara', 'kepsek'] },
  'Dicairkan':    { 'Selesai': ['bendahara', 'kepsek'] }
};

/* ============================ ENTRY ============================ */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Program Kerja Sekolah')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* Endpoint JSON untuk frontend di GitHub Pages (fetch POST). doGet di atas tetap dipakai sebagai cadangan. */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents), a = q.args || [];
    let r;
    if (q.fn === 'login') r = login(a[0], a[1]);
    else if (q.fn === 'logout') r = logout(a[0] || q.token);
    else if (q.fn === 'mintaResetPin') r = mintaResetPin(a[0]);
    else r = rpc(q.token, q.fn, a);
    out = { ok: true, data: r === undefined ? null : r };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ============================ UTIL ============================ */
function lc_(s) { return String(s || '').trim().toLowerCase(); }
function iso_(d, t) {
  if (!(d instanceof Date) || isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), t ? "yyyy-MM-dd'T'HH:mm" : 'yyyy-MM-dd');
}
function date_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
}
const tdkLaksana_ = s => lc_(s) === 'tidak terlaksana';   // kegiatan lewat waktunya tetapi tidak jadi dilaksanakan; tetap dievaluasi (Belum Tercapai)
const tangguh_ = s => lc_(s) === 'ditangguhkan';   // program ditangguhkan: tidak tampil di Beranda/Kalender, tanggal tidak wajib
function sheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function locked_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function findRow_(sh, col, val) {
  const v = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === val) return i + 1;
  return 0;
}
function emptyRows_(sh, col, n) {
  const v = sh.getRange(1, col, sh.getMaxRows(), 1).getValues(), out = [];
  for (let i = 1; i < v.length && out.length < n; i++) if (v[i][0] === '') out.push(i + 1);
  if (out.length < n) {
    const start = sh.getMaxRows() + 1, need = n - out.length;
    sh.insertRowsAfter(sh.getMaxRows(), need + 10);
    for (let k = 0; k < need; k++) out.push(start + k);
  }
  return out;
}
function need_(u, roles) { if (roles.indexOf(u.role) < 0) throw new Error('Anda tidak memiliki akses untuk tindakan ini.'); }
function req_(v, msg) { if (v === undefined || v === null || String(v).trim() === '') throw new Error(msg); }

/* ---------- PJ BIDANG: akun yang hanya boleh mengakses satu bidang ---------- */
const pj_ = u => u.role === 'pj';
const lihatSaldo_ = u => u.role === 'kepsek' || u.role === 'bendahara';   // saldo kas & sisa dana: hanya Kepala Sekolah dan Bendahara
const noFin_ = u => u.role === 'guru' || u.role === 'pj';   // tidak melihat angka pagu/realisasi & kas
const bidangSama_ = (a, b) => lc_(a) === lc_(b);
function daftarBidang_() {
  const sh = sheet_(SH.REF);
  return sh ? sh.getRange(2, 1, 30, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean) : [];
}
function cocokBidang_(nama) { const n = lc_(nama); return daftarBidang_().filter(b => lc_(b) === n)[0] || ''; }
function bidangKegiatan_(id) {
  const k = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === id)[0];
  return k ? String(k['Bidang']) : '';
}
// PJ hanya boleh menyentuh kegiatan di bidangnya sendiri
function aksesKeg_(u, idKeg) {
  if (pj_(u) && !bidangSama_(bidangKegiatan_(idKeg), u.bidang)) throw new Error('Kegiatan ini bukan bagian dari bidang Anda (' + u.bidang + ').');
}
function idKegBidang_(u) {
  const o = {};
  readTable_(SH.PROG, 'ID Kegiatan').forEach(k => { if (bidangSama_(k['Bidang'], u.bidang)) o[k['ID Kegiatan']] = 1; });
  return o;
}

/* ============================ BOOTSTRAP & DASHBOARD ============================ */
function getBootstrap() {
  const u = who_(), ref = {};
  const v = sheet_(SH.REF).getDataRange().getValues();
  v[0].forEach((h, i) => { const k = REFKEY[h]; if (k) ref[k] = v.slice(1).map(r => r[i]).filter(x => x !== ''); });
  if (pj_(u)) ref.bidang = [cocokBidang_(u.bidang) || u.bidang];   // PJ hanya melihat bidangnya
  ref.jenisProgram = JENIS_PROGRAM; ref.prioritas = PRIORITAS_PROGRAM; ref.kategoriKendala = KATEGORI_KENDALA_; ref.statusTL = TL_STATUS_; ref.keputusan = KEPUTUSAN_;
  if (ref.statusProgram && !ref.statusProgram.some(x => tdkLaksana_(x))) ref.statusProgram.push('Tidak Terlaksana');
  let bulanTA = 7;
  try { const d = new Date(cfg_('Tanggal Mulai Tahun Ajaran')); if (!isNaN(d)) bulanTA = d.getMonth() + 1; } catch (e) {}
  return { user: u, sekolah: String(cfg_('Nama Sekolah')), ta: String(cfg_('Tahun Ajaran')), bulanTA: bulanTA, ambangEv: ambangEv_(), bobotEv: bobotEv_(), ref: ref };
}

function getDashboard() {
  const u = who_(), fin = !noFin_(u), sh = sheet_(SH.DASH);
  const raw = sh.getRange('A4:J10').getValues().filter(r => r[0] !== '' && (!pj_(u) || bidangSama_(r[0], u.bidang)));
  const rows = raw.map(r => fin
    ? { bidang: r[0], jml: r[1], selesai: r[2], pct: r[3], pagu: r[4], ajuan: r[5], setuju: r[6], real: r[7], sisa: r[8], serap: r[9] }
    : { bidang: r[0], jml: r[1], selesai: r[2], pct: r[3] });
  let t = sh.getRange('A11:J11').getValues()[0];
  if (pj_(u)) {   // total hanya untuk bidang PJ
    const jml = raw.reduce((a, r) => a + (Number(r[1]) || 0), 0), sel = raw.reduce((a, r) => a + (Number(r[2]) || 0), 0);
    t = ['', jml, sel, jml ? sel / jml : 0];
  }
  const out = { fin: fin, rows: rows, total: { jml: t[1], selesai: t[2], pct: t[3] } };
  if (fin) {
    out.total = { jml: t[1], selesai: t[2], pct: t[3], pagu: t[4], ajuan: t[5], setuju: t[6], real: t[7], sisa: t[8], serap: t[9] };
    // Realisasi mengikuti Rekap Dana: angka Laporan Kegiatan menggantikan transaksi Keuangan (bukan rumus sheet Dashboard)
    const dana = danaPerKegiatan_(), perBid = {};
    readTable_(SH.PROG, 'ID Kegiatan').forEach(k => { const b = lc_(k['Bidang']); perBid[b] = (perBid[b] || 0) + (dana.pakai[k['ID Kegiatan']] || 0); });
    let tr = 0;
    rows.forEach(r => { r.real = perBid[lc_(r.bidang)] || 0; r.sisa = (Number(r.pagu) || 0) - r.real; r.serap = Number(r.pagu) ? r.real / Number(r.pagu) : 0; tr += r.real; });
    out.total.real = tr; out.total.sisa = (Number(t[4]) || 0) - tr; out.total.serap = Number(t[4]) ? tr / Number(t[4]) : 0;
    if (lihatSaldo_(u)) {
      const kas = sh.getRange('B14:B16').getValues().flat();
      out.kas = { masuk: kas[0], keluar: kas[1], saldo: kas[2] };
    }
  }
  return out;
}

/* ============================ BERANDA: PERHATIAN, JADWAL, RINGKASAN DANA ============================ */
// Satu panggilan untuk Beranda. Peringatan & dana disesuaikan peran; PJ hanya melihat bidangnya, guru hanya jadwal.
function getPerhatian() {
  const u = who_(), fin = !noFin_(u), adm = ['kepsek', 'waka'].indexOf(u.role) >= 0, now = new Date(), tz = Session.getScriptTimeZone();
  const hari = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd'), today = hari(now), plus7 = hari(new Date(now.getTime() + 7 * 864e5));
  const kegSemua = readTable_(SH.PROG, 'ID Kegiatan').filter(k => k['Status'] !== 'Dibatalkan' && !tangguh_(k['Status']));
  const milik_ = k => !pj_(u) || bidangSama_(k['Bidang'], u.bidang);   // PJ: program bidang lain hanya untuk dilihat di jadwal
  const keg = kegSemua.filter(milik_);
  const lapAda = {}; readTable_(SH.LAP, 'ID Kegiatan').forEach(l => { lapAda[l['ID Kegiatan']] = 1; });
  const out = { fin: fin, perhatian: [], berjalan: [], akan: [], nBerjalan: 0, nAkan: 0, dana: null };
  const rk = k => ({ id: k['ID Kegiatan'], kegiatan: String(k['Kegiatan'] || ''), bidang: String(k['Bidang'] || ''), pj: String(k['Penanggung Jawab'] || ''),
    mulai: iso_(k['Tgl Mulai']), selesai: iso_(k['Tgl Selesai']), status: String(k['Status'] || ''), milik: milik_(k) });
  const jadwal = kegSemua.filter(k => k['Status'] !== 'Selesai' && !tdkLaksana_(k['Status'])).map(rk).filter(r => r.mulai);
  const brj = jadwal.filter(r => r.mulai <= today && (!r.selesai || r.selesai >= today)).sort((a, b) => (a.selesai || '9') < (b.selesai || '9') ? -1 : 1);
  const akn = jadwal.filter(r => r.mulai > today && r.mulai <= plus7).sort((a, b) => a.mulai < b.mulai ? -1 : 1);
  out.nBerjalan = brj.length; out.nAkan = akn.length; out.berjalan = brj.slice(0, 8); out.akan = akn.slice(0, 8);

  const add = (kode, level, judul, daftar, tab, periode) => {
    if (!daftar.length) return;
    out.perhatian.push({ kode: kode, level: level, judul: judul, n: daftar.length, tab: tab, periode: periode || '',
      items: daftar.slice(0, 3).map(x => x.id + ' – ' + x.kegiatan) });
  };
  const nm = k => ({ id: k['ID Kegiatan'], kegiatan: String(k['Kegiatan'] || '') });
  if (adm || pj_(u)) {
    add('lambat', 'merah', 'kegiatan lewat tanggal selesai tetapi belum berstatus Selesai',
      keg.filter(k => k['Status'] !== 'Selesai' && !tdkLaksana_(k['Status']) && iso_(k['Tgl Selesai']) && iso_(k['Tgl Selesai']) < today).map(nm), 'kegiatan');
    add('lap', 'kuning', 'kegiatan selesai belum memiliki laporan', keg.filter(k => k['Status'] === 'Selesai' && !lapAda[k['ID Kegiatan']]).map(nm), 'laporan');
    try {   // evaluasi yang dikembalikan verifikator (PJ: hanya bidangnya)
      const milikEv = {}; keg.forEach(k => { milikEv[k['ID Kegiatan']] = 1; });
      add('revisi', 'merah', 'evaluasi perlu direvisi sesuai catatan verifikator',
        readTable_(SH.EVAL, 'ID Evaluasi').filter(e => e['Status Evaluasi'] === 'Revisi' && milikEv[e['ID Kegiatan']]).map(e => ({ id: e['ID Kegiatan'], kegiatan: String(e['Kegiatan'] || '') })), 'evaluasi');
    } catch (e) {}
  }
  if (fin) {
    const d = danaPerKegiatan_(), id = k => k['ID Kegiatan'];
    add('lebih', 'merah', 'kegiatan dengan dana digunakan melebihi yang dicairkan', keg.filter(k => (d.pakai[id(k)] || 0) > (d.cair[id(k)] || 0)).map(nm), 'rekap');
    add('selisih', 'kuning', 'kegiatan dengan angka laporan berbeda dari RAB/Keuangan',
      keg.filter(k => (d.lapC[id(k)] && d.cairAuto[id(k)] && d.cair[id(k)] !== d.cairAuto[id(k)]) || (d.lapP[id(k)] && d.pakaiAuto[id(k)] && d.pakai[id(k)] !== d.pakaiAuto[id(k)])).map(nm), 'rekap');
    let cair = 0, pakai = 0, setuju = 0, waktu = 0;
    keg.forEach(k => { cair += d.cair[id(k)] || 0; pakai += d.pakai[id(k)] || 0; setuju += d.setuju[id(k)] || 0; });
    try {
      const st = new Date(cfg_('Tanggal Mulai Tahun Ajaran'));
      if (!isNaN(st)) { let a = new Date(now.getFullYear(), st.getMonth(), st.getDate()); if (a > now) a = new Date(now.getFullYear() - 1, st.getMonth(), st.getDate()); waktu = Math.max(0, Math.min(1, (now - a) / (365 * 864e5))); }
    } catch (e) {}
    out.dana = { cair: cair, pakai: pakai, sisa: lihatSaldo_(u) ? cair - pakai : null, setuju: setuju, waktu: waktu };
  }
  if (adm) {
    try {   // evaluasi triwulan berjalan yang capaiannya belum diisi
      const st = new Date(cfg_('Tanggal Mulai Tahun Ajaran'));
      if (!isNaN(st)) {
        const diff = (now.getMonth() - st.getMonth() + 12) % 12, tw = 'TW' + (Math.floor(diff / 3) + 1);
        const qs = new Date(now.getFullYear(), now.getMonth() - (diff % 3), 1), qe = new Date(qs.getFullYear(), qs.getMonth() + 3, 0, 23, 59, 59), ada = {};
        keg.forEach(k => { if (k['Tgl Mulai'] instanceof Date && k['Tgl Selesai'] instanceof Date && layakEv_(k) && relevanEv_(k, qs, qe)) ada[k['ID Kegiatan']] = 1; });
        add('eval', 'kuning', 'evaluasi ' + tw + ' belum diisi capaiannya',
          readTable_(SH.EVAL, 'ID Evaluasi').filter(e => e['Periode'] === tw && ada[e['ID Kegiatan']] && (e['Capaian'] === '' || e['Capaian'] === null)).map(e => ({ id: e['ID Kegiatan'], kegiatan: String(e['Kegiatan'] || '') })), 'evaluasi', tw);
      }
    } catch (e) {}
    try {   // evaluasi yang sudah diisi tetapi belum diverifikasi
      add('verif', 'kuning', 'evaluasi menunggu verifikasi',
        readTable_(SH.EVAL, 'ID Evaluasi').filter(e => e['Capaian'] !== '' && e['Capaian'] !== null && (String(e['Status Evaluasi'] || '') === '' || e['Status Evaluasi'] === 'Diisi')).map(e => ({ id: e['ID Kegiatan'], kegiatan: String(e['Kegiatan'] || '') })), 'evaluasi');
    } catch (e) {}
    add('pin', 'kuning', 'pengguna meminta reset PIN', users_().filter(x => x.aktif && x.minta).map(x => ({ id: x.nama, kegiatan: x.email })), 'pengguna');
  }
  out.perhatian.sort((a, b) => (a.level === b.level ? 0 : a.level === 'merah' ? -1 : 1));
  return out;
}

/* ============================ KEGIATAN ============================ */
function listKegiatan() {
  const u = who_(), fin = !noFin_(u), dana = fin ? danaPerKegiatan_() : null;   // angka dana: laporan menggantikan RAB/Keuangan
  const pm = prgMap_();
  return readTable_(SH.PROG, 'ID Kegiatan').filter(k => !pj_(u) || bidangSama_(k['Bidang'], u.bidang)).map(k => Object.assign(prgInfo_(k, pm), {
    id: k['ID Kegiatan'], bidang: k['Bidang'], kegiatan: k['Kegiatan'], sasaran: k['Sasaran'],
    tujuan: k['Tujuan'], kerjasama: k['Kerjasama'], target: k['Target (angka)'], pj: k['Penanggung Jawab'],
    mulai: iso_(k['Tgl Mulai']), selesai: iso_(k['Tgl Selesai']),
    pagu: fin ? (Number(k['Pagu Anggaran (Rp)']) || 0) : null, realisasi: fin ? (dana.pakai[k['ID Kegiatan']] || 0) : null, cair: fin ? (dana.cair[k['ID Kegiatan']] || 0) : null,
    sumber: k['Sumber Dana'], status: k['Status'], catatan: k['Catatan']
  }));
}

// Data ringan untuk Kalender. PJ Bidang juga melihat program bidang lain (hanya info jadwal, tanpa dana/tujuan/catatan).
function listKegiatanKalender() {
  const u = who_(), pm = prgMap_();
  return readTable_(SH.PROG, 'ID Kegiatan').filter(k => k['Status'] !== 'Dibatalkan' && !tangguh_(k['Status'])).map(k => {
    const milik = !pj_(u) || bidangSama_(k['Bidang'], u.bidang), tag = String(k['Catatan'] || '').match(/\[\[POLA:[^\]]*\]\]/);
    return Object.assign(prgInfo_(k, pm), { id: k['ID Kegiatan'], bidang: k['Bidang'], kegiatan: k['Kegiatan'], sasaran: k['Sasaran'], pj: k['Penanggung Jawab'],
      mulai: iso_(k['Tgl Mulai']), selesai: iso_(k['Tgl Selesai']), status: k['Status'], milik: milik,
      catatan: milik ? k['Catatan'] : (tag ? tag[0] : '') });
  });
}

function saveKegiatan(p) {
  const u = who_(), adm = ['kepsek', 'waka'].indexOf(u.role) >= 0;
  req_(p.kegiatan, 'Nama kegiatan wajib diisi.'); req_(p.idProgram, 'Program induk wajib dipilih.');
  const prg = prgMap_()[p.idProgram];
  if (!prg) throw new Error('Program induk ' + p.idProgram + ' tidak ditemukan.');
  if (pj_(u) && !bidangSama_(prg.bidang, u.bidang)) throw new Error('Program induk ini bukan milik bidang Anda (' + u.bidang + ').');
  p.bidang = prg.bidang; p.kategori = prg.jenis;   // bidang & jenis kegiatan selalu mengikuti program induknya
  return locked_(() => {
    const sh = progKol_().sh;
    let row, id = p.id, pagu = 0, status = 'Direncanakan';
    if (id) {
      need_(u, ['kepsek', 'waka']);
      row = findRow_(sh, 1, id); if (!row) throw new Error('Kegiatan tidak ditemukan.');
      status = p.status || sh.getRange(row, 13).getValue();
      pagu = Number(p.pagu) || 0;
    } else {
      id = nextId_(sh, 1, 'KG-', 3); row = nextRow_(sh, 1);
      if (row > MAX_PROG + 1) throw new Error('Kapasitas program kerja penuh (' + MAX_PROG + ' kegiatan).');
      if (adm) { pagu = Number(p.pagu) || 0; status = p.status || 'Direncanakan'; }
    }
    if (!tangguh_(status)) {   // tanggal wajib, kecuali program ditangguhkan
      req_(p.mulai, 'Tanggal mulai wajib diisi.'); req_(p.selesai, 'Tanggal selesai wajib diisi.');
    }
    if (p.mulai && p.selesai && p.selesai < p.mulai) throw new Error('Tanggal selesai tidak boleh sebelum tanggal mulai.');
    if ((tangguh_(status) || lc_(status) === 'dibatalkan') && !String(p.catatan || '').replace(POLA_TAG_, '').trim())
      throw new Error('Isi alasan pada kolom Catatan untuk status ' + status + ' (dipakai di rekap "Program tidak dievaluasi").');
    const stSelesai = lc_(status) === 'selesai', stTT = tdkLaksana_(status);
    const barisBaru = { 'Tgl Mulai': date_(p.mulai), 'Tgl Selesai': date_(p.selesai), 'Catatan': p.catatan || '' };
    if ((stSelesai || stTT) && !tangguh_(status)) {   // pelaksanaan (terakhir) harus sudah lewat
      const akhir = akhirPelaksanaan_(barisBaru);
      if (akhir && akhir > hariIni_()) {
        const tgl = Utilities.formatDate(akhir, Session.getScriptTimeZone(), 'dd/MM/yyyy');
        throw new Error(stSelesai
          ? 'Status Selesai belum bisa dipilih: pelaksanaan terakhir baru berakhir pada ' + tgl + '. Ubah tanggal pelaksanaan terlebih dahulu.'
          : 'Status Tidak Terlaksana hanya untuk kegiatan yang tanggal pelaksanaannya sudah lewat (berakhir ' + tgl + '). Untuk kegiatan yang dibatalkan sebelum waktunya, gunakan status Dibatalkan atau Ditangguhkan.');
      }
    }
    let tglLama = null;
    if (p.id && row) { const o = sh.getRange(row, 9, 1, 2).getValues()[0]; tglLama = [iso_(o[0]), iso_(o[1])]; }
    sh.getRange(row, 1, 1, 15).setValues([[id, p.bidang, p.kategori || '', p.kegiatan, p.sasaran || '', p.tujuan || '',
      p.target === '' || p.target == null ? '' : Number(p.target), p.pj || u.nama, date_(p.mulai), date_(p.selesai),
      pagu, p.sumber || '', status, p.catatan || '', p.kerjasama || '']]);
    sh.getRange(row, progKol_().col).setValue(p.idProgram);
    log_('Web: Kegiatan', id + ' oleh ' + u.email);
    if ((stSelesai || stTT) && tglLama && (tglLama[0] !== (p.mulai || '') || tglLama[1] !== (p.selesai || '')))   // jejak perubahan tanggal agar tidak disalahgunakan
      log_('Web: Ubah tanggal kegiatan', id + ' (' + status + '): ' + tglLama[0] + ' s/d ' + tglLama[1] + ' → ' + (p.mulai || '') + ' s/d ' + (p.selesai || '') + ' oleh ' + u.email);
    let evBaru = 0;
    if (stSelesai || stTT) {   // kartu evaluasi muncul otomatis begitu program Selesai / Tidak Terlaksana
      try { SpreadsheetApp.flush(); const kg = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === id)[0]; if (kg) evBaru = evOtomatis_(kg); } catch (e) {}
    }
    return { ok: true, id: id, evaluasi: evBaru };
  });
}


/* ============================ HAPUS KEGIATAN ============================ */
// Hanya Kepsek/Waka. Kegiatan yang sudah punya RAB, laporan, atau transaksi TIDAK dihapus (ubah statusnya menjadi "Dibatalkan").
function hapusKegiatan(ids) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  ids = (ids || []).map(String).filter(Boolean).slice(0, 200);
  if (!ids.length) throw new Error('Pilih minimal satu kegiatan.');
  return locked_(() => {
    const pakai = {};
    const tandai = (rows, kolom, ket) => rows.forEach(r => { const k = r[kolom]; if (k) { (pakai[k] = pakai[k] || []).indexOf(ket) < 0 && pakai[k].push(ket); } });
    tandai(readTable_(SH.RABH, 'No RAB'), 'ID Kegiatan', 'RAB');
    tandai(readTable_(SH.LAP, 'ID Kegiatan'), 'ID Kegiatan', 'laporan');
    tandai(readTable_(SH.KEU, 'Jumlah (Rp)'), 'ID Kegiatan', 'transaksi');
    ppRows_(dmS_(), DM_HDR.length).forEach(x => { const k = String(x.v[2]); if (k) { (pakai[k] = pakai[k] || []).indexOf('input dana') < 0 && pakai[k].push('input dana'); } });
    const sh = sheet_(SH.PROG), ev = sheet_(SH.EVAL), hasil = { dihapus: [], ditolak: [] }, kp = progKol_().col;
    ids.forEach(id => {
      if (pakai[id]) { hasil.ditolak.push({ id: id, alasan: 'sudah memiliki ' + pakai[id].join(', ') }); return; }
      const row = findRow_(sh, 1, id);
      if (!row) { hasil.ditolak.push({ id: id, alasan: 'tidak ditemukan' }); return; }
      sh.getRange(row, 1, 1, 15).clearContent(); sh.getRange(row, kp).clearContent();
      const col = ev.getRange(1, 3, ev.getMaxRows(), 1).getValues();   // baris evaluasi milik kegiatan ini ikut dikosongkan
      for (let i = 1; i < col.length; i++) if (col[i][0] === id) { const r = i + 1; ev.getRange(r, 1, 1, 3).clearContent(); ev.getRange(r, 6).clearContent(); ev.getRange(r, 9, 1, 4).clearContent(); }
      hasil.dihapus.push(id);
    });
    if (hasil.dihapus.length) log_('Web: Hapus kegiatan', hasil.dihapus.join(', ') + ' oleh ' + u.email);
    return hasil;
  });
}

/* ============================ RAB ============================ */
// Total tiap RAB dihitung langsung dari RAB_Detail (volume x harga satuan),
// TIDAK bergantung pada rumus di sheet, sehingga selalu akurat saat dibaca.
function totalPerRAB_() {
  const v = sheet_(SH.RABD).getDataRange().getValues(), t = {};
  for (let i = 1; i < v.length; i++) {
    const no = v[i][0];
    if (no === '' || no === null || no === undefined) continue;
    t[no] = (t[no] || 0) + (Number(v[i][2]) || 0) * (Number(v[i][4]) || 0);
  }
  return t;
}
function paguKegiatan_(id) {
  const k = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === id)[0];
  return k ? (Number(k['Pagu Anggaran (Rp)']) || 0) : 0;
}

function listRAB() {
  const u = who_(), adm = !noFin_(u), tot = totalPerRAB_(), pagu = {}, bid = {};
  readTable_(SH.PROG, 'ID Kegiatan').forEach(k => { pagu[k['ID Kegiatan']] = Number(k['Pagu Anggaran (Rp)']) || 0; bid[k['ID Kegiatan']] = k['Bidang']; });
  // admin: semua | PJ Bidang: semua RAB di bidangnya | guru: hanya miliknya
  const boleh = r => adm || (pj_(u) ? bidangSama_(bid[r['ID Kegiatan']], u.bidang) : lc_(r['Email Pengaju']) === u.email);
  return readTable_(SH.RABH, 'No RAB').filter(boleh).map(r => {
    const t = tot[r['No RAB']] || 0;
    return {
      no: r['No RAB'], tgl: iso_(r['Tanggal']), idKeg: r['ID Kegiatan'], kegiatan: r['Kegiatan'], bidang: r['Bidang'],
      pengaju: r['Pengaju'], email: lc_(r['Email Pengaju']), total: t,
      cek: t > (pagu[r['ID Kegiatan']] || 0) ? 'MELEBIHI PAGU' : 'OK', status: r['Status'],
      catatan: r['Catatan Verifikator/Kepsek'], update: iso_(r['Update Terakhir'], true)
    };
  }).reverse();
}

function getRAB(no) {
  const u = who_();
  const h = listRAB().filter(x => x.no === no)[0];
  if (!h) throw new Error('RAB tidak ditemukan atau bukan milik Anda.');
  const v = sheet_(SH.RABD).getDataRange().getValues(), items = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === no && (v[i][1] !== '' || v[i][2] !== '')) {
      items.push({ uraian: v[i][1], volume: v[i][2], satuan: v[i][3], harga: v[i][4], ket: v[i][6] });
    }
  }
  return { h: h, items: items };
}

function saveRAB(p) {
  const u = who_();
  const items = (p.items || []).filter(i => String(i.uraian || '').trim() && Number(i.volume) > 0 && Number(i.harga) >= 0);
  if (!items.length) throw new Error('Isi minimal satu rincian belanja (uraian, volume, harga).');
  req_(p.idKegiatan, 'Pilih kegiatan.'); req_(p.pengaju, 'Nama pengaju wajib diisi.');
  if (!readTable_(SH.PROG, 'ID Kegiatan').some(k => k['ID Kegiatan'] === p.idKegiatan)) throw new Error('Kegiatan tidak ditemukan.');
  aksesKeg_(u, p.idKegiatan);

  const no = locked_(() => {
    const h = sheet_(SH.RABH), d = sheet_(SH.RABD);
    let no = p.no, row;
    if (no) {
      row = findRow_(h, 1, no); if (!row) throw new Error('RAB tidak ditemukan.');
      const st = h.getRange(row, 11).getValue();
      const owner = lc_(h.getRange(row, 7).getValue()) === u.email;
      if (['Draft', 'Ditolak'].indexOf(st) < 0) throw new Error('RAB berstatus "' + st + '" tidak dapat diubah.');
      const sebidang = pj_(u) && bidangSama_(bidangKegiatan_(h.getRange(row, 3).getValue()), u.bidang);
      if (!owner && !sebidang && ['kepsek', 'waka'].indexOf(u.role) < 0) throw new Error('RAB ini bukan milik Anda.');
      const col = d.getRange(1, 1, d.getMaxRows(), 1).getValues();
      for (let i = 1; i < col.length; i++) if (col[i][0] === no) { d.getRange(i + 1, 1, 1, 5).clearContent(); d.getRange(i + 1, 7).clearContent(); }
      h.getRange(row, 3).setValue(p.idKegiatan); h.getRange(row, 6).setValue(p.pengaju); h.getRange(row, 11).setValue('Draft');
    } else {
      no = nextId_(h, 1, 'RAB-', 3); row = nextRow_(h, 1);
      h.getRange(row, 1, 1, 3).setValues([[no, new Date(), p.idKegiatan]]);
      h.getRange(row, 6, 1, 2).setValues([[p.pengaju, u.email]]);
      h.getRange(row, 11).setValue('Draft');
    }
    h.getRange(row, 13).setValue(new Date());
    const rows = emptyRows_(d, 1, items.length);
    items.forEach((it, i) => {
      const r = rows[i];
      d.getRange(r, 1, 1, 5).setValues([[no, it.uraian, Number(it.volume), it.satuan || '', Number(it.harga)]]);
      d.getRange(r, 6).setFormula('=IF(OR(C' + r + '="",E' + r + '=""),"",C' + r + '*E' + r + ')');
      d.getRange(r, 7).setValue(it.ket || '');
    });
    SpreadsheetApp.flush();
    log_('Web: Simpan RAB', no + ' oleh ' + u.email);
    return no;
  });

  if (p.ajukan) {
    try { ubahStatusRAB(no, 'Diajukan', ''); return { ok: true, no: no, status: 'Diajukan' }; }
    catch (e) { return { ok: true, no: no, status: 'Draft', warning: e.message }; }
  }
  return { ok: true, no: no, status: 'Draft' };
}

function ubahStatusRAB(no, baru, catatan) {
  const u = who_();
  const v = locked_(() => {
    const h = sheet_(SH.RABH), row = findRow_(h, 1, no);
    if (!row) throw new Error('RAB tidak ditemukan.');
    const x = h.getRange(row, 1, 1, 13).getValues()[0], lama = x[10];
    const owner = lc_(x[6]) === u.email || (pj_(u) && bidangSama_(bidangKegiatan_(x[2]), u.bidang));   // PJ bertindak sbg pengaju untuk RAB bidangnya
    const izin = (TRANSISI[lama] || {})[baru];
    if (!izin) throw new Error('Perubahan status ' + lama + ' → ' + baru + ' tidak diizinkan.');
    if (!izin.some(r => r === 'owner' ? owner : r === u.role)) throw new Error('Anda tidak berwenang mengubah status ini.');
    // total dihitung langsung dari RAB_Detail (bukan dari kolom rumus di RAB_Header)
    const total = totalPerRAB_()[no] || 0;
    x[7] = total;   // dipakai juga oleh email notifikasi
    if (baru === 'Diajukan') {
      if (total <= 0) throw new Error('RAB belum memiliki rincian.');
      if (BLOKIR_MELEBIHI_PAGU && total > paguKegiatan_(x[2])) throw new Error('Total RAB melebihi pagu kegiatan. Kurangi rincian atau minta revisi pagu.');
    }
    if (baru === 'Ditolak') req_(catatan, 'Alasan penolakan wajib diisi.');
    h.getRange(row, 11).setValue(baru);
    if (catatan) h.getRange(row, 12).setValue(u.nama + ': ' + catatan);
    h.getRange(row, 13).setValue(new Date());
    log_('Web: Status RAB', no + ': ' + lama + ' → ' + baru + ' oleh ' + u.email);
    return x;
  });
  notifRAB_(v, baru, catatan, u);
  return { ok: true, status: baru };
}

function notifRAB_(x, baru, cat, u) {
  try {
    let to = [], pesan = '';
    switch (baru) {
      case 'Diajukan': to = emailsByRole_('waka'); if (!to.length) to = emailsByRole_('kepsek'); pesan = 'menunggu VERIFIKASI Anda.'; break;
      case 'Diverifikasi': to = emailsByRole_('kepsek'); pesan = 'menunggu PERSETUJUAN Kepala Sekolah.'; break;
      case 'Disetujui': to = [x[6]].concat(emailsByRole_('bendahara')); pesan = 'telah DISETUJUI. Bendahara dapat memproses pencairan.'; break;
      case 'Ditolak': to = [x[6]]; pesan = 'DITOLAK / perlu revisi.'; break;
      case 'Dicairkan': to = [x[6]]; pesan = 'telah DICAIRKAN.'; break;
    }
    to = to.map(lc_).filter((v, i, arr) => v && arr.indexOf(v) === i).join(',');
    if (!to) return;
    MailApp.sendEmail(to, '[RAB] ' + x[0] + ' – ' + baru,
      'RAB ' + x[0] + ' (' + x[3] + ')\nPengaju: ' + x[5] + '\nTotal: Rp ' + rp_(Number(x[7]) || 0) +
      '\n\nStatus: ' + baru + ' – ' + pesan + (cat ? '\nCatatan (' + u.nama + '): ' + cat : '') +
      '\n\nBuka aplikasi: ' + ScriptApp.getService().getUrl());
  } catch (e) { log_('ERROR notif', String(e)); }
}

/* ============================ LAPORAN KEGIATAN ============================ */
// Dua kolom dana pada sheet Laporan. Dibuat otomatis (di kolom kosong setelah kolom terakhir) bila belum ada.
const LAP_DANA = ['Dana Dicairkan (Rp)', 'Dana Digunakan (Rp)'];
function blankNull_(v) { return (v === '' || v === null || v === undefined) ? null : (Number(v) || 0); }
function danaIsi_(v, nama) {
  if (v === '' || v === null || v === undefined) return '';
  const n = Number(v);
  if (isNaN(n) || n < 0) throw new Error(nama + ' harus berupa angka 0 atau lebih.');
  return n;
}
function lapKolDana_() {
  const sh = sheet_(SH.LAP);
  let last = sh.getLastColumn();
  const hdr = sh.getRange(1, 1, 1, last).getValues()[0].map(x => String(x).trim()), out = [];
  LAP_DANA.forEach(nama => {
    let i = hdr.indexOf(nama);
    if (i < 0) {
      last++;
      if (last > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
      sh.getRange(1, last - 1).copyTo(sh.getRange(1, last), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(1, last).setValue(nama); sh.setColumnWidth(last, 140);
      sh.getRange(2, last, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('#,##0');
      hdr.push(nama); i = last - 1;
    }
    out.push(i + 1);
  });
  return out;
}
function listLaporan() {
  const u = who_(), fin = !noFin_(u), ids = pj_(u) ? idKegBidang_(u) : null;
  const dana = fin ? danaPerKegiatan_() : { cair: {}, pakai: {} };
  return readTable_(SH.LAP, 'ID Kegiatan').filter(l => !ids || ids[l['ID Kegiatan']]).map(l => ({
    id: l['ID Laporan'], idKeg: l['ID Kegiatan'], kegiatan: l['Kegiatan'], tgl: iso_(l['Tgl Pelaksanaan']), tempat: l['Tempat'],
    peserta: l['Jumlah Peserta'], uraian: l['Uraian Hasil'], kendala: l['Kendala'], tl: l['Tindak Lanjut'],
    link: l['Link Dokumentasi'], pelapor: l['Pelapor'], biaya: fin ? (dana.pakai[l['ID Kegiatan']] || 0) : null, cair: fin ? (dana.cair[l['ID Kegiatan']] || 0) : null,
    danaCair: fin ? blankNull_(l[LAP_DANA[0]]) : null, danaPakai: fin ? blankNull_(l[LAP_DANA[1]]) : null
  })).sort((a, b) => (b.tgl > a.tgl ? 1 : -1));
}

function saveLaporan(p) {
  const u = who_();
  req_(p.idKegiatan, 'Pilih kegiatan.'); req_(p.tgl, 'Tanggal pelaksanaan wajib diisi.'); req_(p.uraian, 'Uraian hasil wajib diisi.');
  aksesKeg_(u, p.idKegiatan);
  const dc = danaIsi_(p.danaCair, 'Dana dicairkan'), dp = danaIsi_(p.danaPakai, 'Dana digunakan');
  const links = uploadFiles_(p.files, p.idKegiatan);
  return locked_(() => {
    const sh = sheet_(SH.LAP);
    const id = nextId_(sh, 1, 'LP-', 3), r = nextRow_(sh, 1);
    sh.getRange(r, 1, 1, 2).setValues([[id, p.idKegiatan]]);
    sh.getRange(r, 3).setFormula('=IF(B' + r + '="","",IFERROR(INDEX(Program_Tahunan!$D:$D,MATCH(B' + r + ',Program_Tahunan!$A:$A,0)),""))');
    sh.getRange(r, 4, 1, 8).setValues([[date_(p.tgl), p.tempat || '', Number(p.peserta) || '', p.uraian, p.kendala || '', p.tl || '',
      [p.link || ''].concat(links).filter(Boolean).join('\n'), u.nama]]);
    sh.getRange(r, 12).setFormula('=IF(B' + r + '="","",SUMIFS(Keuangan!$I:$I,Keuangan!$D:$D,B' + r + ',Keuangan!$G:$G,"Pengeluaran"))');
    sh.getRange(r, 13).setValue('Final');
    const kd = lapKolDana_(); sh.getRange(r, kd[0]).setValue(dc); sh.getRange(r, kd[1]).setValue(dp);   // kosong = tidak menggantikan data RAB/Keuangan
    let warn = '';
    if (p.tandaiSelesai) {
      const pr = findRow_(sheet_(SH.PROG), 1, p.idKegiatan), kg = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === p.idKegiatan)[0];
      const akhir = kg ? akhirPelaksanaan_(kg) : null;
      if (pr && akhir && akhir > hariIni_()) {
        warn = 'Laporan tersimpan, tetapi status kegiatan belum diubah menjadi Selesai karena pelaksanaannya baru berakhir pada ' +
          Utilities.formatDate(akhir, Session.getScriptTimeZone(), 'dd/MM/yyyy') + '. Ubah tanggal di tab Kegiatan, lalu tandai Selesai.';
      } else if (pr) {
        sheet_(SH.PROG).getRange(pr, 13).setValue('Selesai');
        try { SpreadsheetApp.flush(); const k2 = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === p.idKegiatan)[0]; if (k2) evOtomatis_(k2); } catch (e) {}
      }
    }
    log_('Web: Laporan', id + ' (' + p.idKegiatan + ') oleh ' + u.email);
    return { ok: true, id: id, warn: warn };
  });
}

/* ============================ KEUANGAN ============================ */
function getRABPilihan() {
  const u = who_(); need_(u, ['kepsek', 'bendahara']);
  const pakai = {}, tot = totalPerRAB_();
  readTable_(SH.KEU, 'Jumlah (Rp)').forEach(t => {
    if (t['Jenis'] === 'Pengeluaran') pakai[t['No RAB']] = (pakai[t['No RAB']] || 0) + (Number(t['Jumlah (Rp)']) || 0);
  });
  return readTable_(SH.RABH, 'No RAB').filter(r => RAB_DISETUJUI.indexOf(r['Status']) >= 0).map(r => ({
    no: r['No RAB'], kegiatan: r['Kegiatan'], total: tot[r['No RAB']] || 0, terpakai: pakai[r['No RAB']] || 0
  }));
}

function listTransaksi() {
  const u = who_(); need_(u, ['kepsek', 'waka', 'bendahara']);
  return readTable_(SH.KEU, 'Jumlah (Rp)').map(t => ({
    id: t['ID Transaksi'], tgl: iso_(t['Tanggal']), noRab: t['No RAB'], idKeg: t['ID Kegiatan'], bidang: t['Bidang'],
    uraian: t['Uraian'], jenis: t['Jenis'], sumber: t['Sumber Dana'], jumlah: Number(t['Jumlah (Rp)']) || 0,
    noBukti: t['No Bukti'], link: t['Link Bukti'], oleh: t['Dicatat Oleh']
  })).sort((a, b) => (b.tgl > a.tgl ? 1 : b.tgl < a.tgl ? -1 : (b.id > a.id ? 1 : -1))).slice(0, 150);
}

function saveTransaksi(p) {
  const u = who_(); need_(u, ['kepsek', 'bendahara']);
  req_(p.tanggal, 'Tanggal wajib diisi.'); req_(p.uraian, 'Uraian wajib diisi.');
  const jumlah = Number(p.jumlah);
  if (!(jumlah > 0)) throw new Error('Jumlah harus lebih dari 0.');
  if (['Pemasukan', 'Pengeluaran'].indexOf(p.jenis) < 0) throw new Error('Jenis transaksi tidak valid.');
  if (p.jenis === 'Pengeluaran') {
    req_(p.noRab, 'Pengeluaran harus dikaitkan dengan No RAB.');
    const info = getRABPilihan().filter(r => r.no === p.noRab)[0];
    if (!info) throw new Error('RAB ' + p.noRab + ' belum disetujui atau tidak ditemukan.');
    if (!p.force && info.terpakai + jumlah > info.total) {
      return { warning: 'Pengeluaran total akan menjadi Rp ' + rp_(info.terpakai + jumlah) + ', melebihi RAB Rp ' + rp_(info.total) + '. Tetap simpan?' };
    }
  }
  const links = uploadFiles_(p.files, 'bukti-' + (p.noRab || 'umum'));
  return locked_(() => {
    const sh = sheet_(SH.KEU), r = nextRow_(sh, 1), id = nextId_(sh, 1, 'TX-', 4);
    sh.getRange(r, 1, 1, 3).setValues([[id, date_(p.tanggal), p.noRab || '']]);
    sh.getRange(r, 4).setFormula('=IF(C' + r + '="","",IFERROR(INDEX(RAB_Header!$C:$C,MATCH(C' + r + ',RAB_Header!$A:$A,0)),""))');
    sh.getRange(r, 5).setFormula('=IF(D' + r + '="","",IFERROR(INDEX(Program_Tahunan!$B:$B,MATCH(D' + r + ',Program_Tahunan!$A:$A,0)),""))');
    sh.getRange(r, 6, 1, 7).setValues([[p.uraian, p.jenis, p.sumber || '', jumlah, p.noBukti || '', links.join('\n'), u.nama]]);
    log_('Web: Transaksi', id + ' ' + p.jenis + ' Rp ' + rp_(jumlah) + ' oleh ' + u.email);
    return { ok: true, id: id };
  });
}

/* ============================ EVALUASI ============================ */
/* ---------- POLA PELAKSANAAN → JADWAL EVALUASI ----------
 * Pola (Sekali / Harian / Mingguan = Pekanan / Bulanan / Tahunan) disimpan sebagai penanda [[POLA:...]] di kolom Catatan kegiatan;
 * Tgl Mulai & Tgl Selesai di sheet hanyalah pelaksanaan PERTAMA. Aturan ini sama dengan tglPola()/kejadian() di Index.html.
 *   Sekali / Tahunan    : dievaluasi di periode tempat pelaksanaan SELESAI (capaian terhadap target).
 *   Harian / Pekanan / Bulanan : dievaluasi di setiap periode yang punya jadwal; ukuran utama = terlaksana dari jadwal. */
const POLA_TAG_ = /\s*\[\[POLA:(Harian|Mingguan|Bulanan|Tahunan)\|FREK:(\d+)(?:\|BLN:([\d,]*))?(?:\|PKN:([\d,]*))?(?:\|HR:([\d,]*))?(?:\|TGL:([\d,-]*))?\]\]\s*/;
const EV_MAP_ = { TW1: [0, 2], TW2: [3, 5], TW3: [6, 8], TW4: [9, 11], SMT1: [0, 5], SMT2: [6, 11] };
const EV_FAM_ = { TW: ['TW1', 'TW2', 'TW3', 'TW4'], SMT: ['SMT1', 'SMT2'] };
const EV_AMBANG_ = { tercapai: 0.8, sebagian: 0.5 };
/* Dimensi evaluasi tambahan (kolom baru di sheet Evaluasi dibuat otomatis oleh evKol_):
 *  Skor Hasil (1-4) = kualitas hasil; Kategori Kendala; Status Tindak Lanjut (Belum/Berjalan/Selesai);
 *  Status Evaluasi (Diisi/Diverifikasi/Revisi) + Verifikator, Catatan Verifikasi, Tgl Verifikasi. */
const KATEGORI_KENDALA_ = ['Dana', 'Waktu/Jadwal', 'SDM', 'Sarpras', 'Eksternal/Cuaca', 'Koordinasi', 'Lainnya'];
const TL_STATUS_ = ['Belum', 'Berjalan', 'Selesai'];
const EV_KOLOM_ = ['Skor Hasil', 'Kategori Kendala', 'Status Tindak Lanjut', 'Status Evaluasi', 'Verifikator', 'Catatan Verifikasi', 'Tgl Verifikasi'];
const KEPUTUSAN_ = ['Lanjutkan', 'Ubah', 'Hentikan'];
const KP_SHEET = 'Keputusan_Program';
const KP_HDR = ['ID Kegiatan', 'Tahun Ajaran', 'Keputusan', 'Catatan', 'Diputuskan Oleh', 'Tgl'];
const kpS_ = () => ppSheet_(KP_SHEET, KP_HDR, [95, 110, 110, 320, 160, 130], [[2, 1, '@'], [6, 1, 'dd/mm/yyyy hh:mm']]);   // penilaian kegiatan berulang: >= 80% Tercapai, >= 50% Sebagian, selain itu Belum Tercapai

function polaDari_(k) { const m = String(k['Catatan'] || '').match(POLA_TAG_); return m ? m[1] : 'Sekali'; }
function rutinKeg_(k) { const p = polaDari_(k); return p === 'Harian' || p === 'Mingguan' || p === 'Bulanan'; }
function bulanTA_() {   // bulan mulai tahun ajaran (0 = Januari); bawaan Juli
  try { const d = new Date(cfg_('Tanggal Mulai Tahun Ajaran')); if (!isNaN(d)) return d.getMonth(); } catch (e) {}
  return 6;
}
let LIBUR_SET_ = null;   // tanggal libur dari sheet Hari_Libur (dibaca sekali per eksekusi)
function liburSet_() {
  if (LIBUR_SET_) return LIBUR_SET_;
  const set = {};
  bacaLibur_().forEach(l => {
    for (let d = new Date(l.mulai.getFullYear(), l.mulai.getMonth(), l.mulai.getDate()), i = 0; d <= l.akhir && i < 400; d.setDate(d.getDate() + 1), i++) set[d.toDateString()] = 1;
  });
  return (LIBUR_SET_ = set);
}
// semua pelaksanaan kegiatan: [{mulai, selesai}] (Date)
function jadwalKeg_(k) {
  const m0 = k['Tgl Mulai'], s0 = k['Tgl Selesai'];
  if (!(m0 instanceof Date) || !(s0 instanceof Date) || isNaN(m0) || isNaN(s0)) return [];
  const mu = new Date(m0.getFullYear(), m0.getMonth(), m0.getDate()), dur = Math.round((s0 - m0) / 864e5);
  const plus = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
  const geser = (pola, i) => {
    if (pola === 'Mingguan') return plus(mu, 7 * i);
    const t = mu.getMonth() + (pola === 'Bulanan' ? i : 12 * i), y = mu.getFullYear() + Math.floor(t / 12), mo = t % 12;
    return new Date(y, mo, Math.min(mu.getDate(), new Date(y, mo + 1, 0).getDate()));
  };
  const lama = d => ({ mulai: d, selesai: plus(d, dur) }), sehari = d => ({ mulai: d, selesai: d });
  const m = String(k['Catatan'] || '').match(POLA_TAG_);
  if (!m) return [lama(mu)];
  const angka = s => String(s || '').split(',').filter(x => x !== '').map(Number);
  const pola = m[1], frek = Math.min(366, Math.max(2, +m[2] || 2)), bln = angka(m[3]).filter(n => n >= 0 && n < 12), hr = angka(m[5]);
  const out = [], akhir12 = new Date(mu.getFullYear(), mu.getMonth() + 12, 1);
  if (pola === 'Harian') {   // sampai akhir tahun ajaran, melewati hari libur
    const bt = bulanTA_(), akhir = new Date(mu.getFullYear() + (mu.getMonth() >= bt ? 1 : 0), bt, 1), libur = liburSet_();
    for (let d = mu; d < akhir; d = plus(d, 1)) if (hr.indexOf(d.getDay()) >= 0 && !libur[d.toDateString()]) out.push(sehari(d));
    return out;
  }
  if (pola === 'Mingguan' && hr.length) {   // hari yang dicentang, di bulan yang dicentang
    for (let d = mu; d < akhir12; d = plus(d, 1)) if (hr.indexOf(d.getDay()) >= 0 && (!bln.length || bln.indexOf(d.getMonth()) >= 0)) out.push(sehari(d));
  } else if (pola !== 'Tahunan' && bln.length) {   // hanya pada bulan yang dicentang, 12 bulan sejak bulan Tgl mulai
    if (pola === 'Mingguan') {
      for (let i = 0; ; i++) { const x = plus(mu, 7 * i); if (x >= akhir12) break; if (bln.indexOf(x.getMonth()) >= 0) out.push(lama(x)); }
    } else {
      const pilih = String(m[6] || '').split(',').map(date_).filter(Boolean).sort((a, b) => a - b);
      for (let i = 0; i < 12; i++) {
        const x = geser('Bulanan', i); if (bln.indexOf(x.getMonth()) < 0) continue;
        const p = pilih.filter(d => d.getFullYear() === x.getFullYear() && d.getMonth() === x.getMonth() && d >= mu);
        if (p.length) p.forEach(d => out.push(sehari(d))); else out.push(lama(x));
      }
    }
  } else for (let i = 0; i < frek; i++) out.push(lama(i ? geser(pola, i) : mu));
  if (!out.length) return [lama(mu)];
  if (pola === 'Mingguan') { const libur = liburSet_(); return out.filter(x => !libur[x.mulai.toDateString()]); }   // Pekanan: pekan yang jatuh pada hari libur dilewati (tidak digeser)
  return out;
}
// teks pola & jadwal untuk unduhan Excel
function teksJadwal_(k) {
  const row = { 'Tgl Mulai': date_(k.mulai), 'Tgl Selesai': date_(k.selesai), 'Catatan': k.catatan }, m = String(k.catatan || '').match(POLA_TAG_);
  if (!m) return { pola: 'Sekali', jadwal: '' };
  const pola = m[1], nama = pola === 'Mingguan' ? 'Pekanan' : pola, jd = jadwalKeg_(row);
  if (!(row['Tgl Mulai'] instanceof Date)) return { pola: nama, jadwal: '' };
  const NM = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'], HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const hr = String(m[5] || '').split(',').filter(x => x !== '').map(Number).sort((a, b) => (a || 7) - (b || 7)).map(n => HARI[n]).join(', ');
  const per = {}, urut = [];
  jd.forEach(x => { const key = NM[x.mulai.getMonth()] + ' ' + x.mulai.getFullYear(); if (!per[key]) { per[key] = []; urut.push(key); } per[key].push(x.mulai.getDate()); });
  const rinci = urut.map(key => pola === 'Harian' ? key + ': ' + per[key].length + ' hari' : key + ': ' + per[key].join(', ')).join('; ');
  return { pola: nama + ' (' + jd.length + '×)', jadwal: (hr ? 'Setiap ' + hr + '. ' : '') + rinci };
}
function hariIni_() { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
// tanggal berakhirnya pelaksanaan: Sekali / Tahunan = Tgl Selesai di sheet; Harian / Pekanan / Bulanan = pelaksanaan TERAKHIR dalam jadwal
function akhirPelaksanaan_(k) {
  const jd = jadwalKeg_(k); if (!jd.length) return null;
  return rutinKeg_(k) ? new Date(Math.max.apply(null, jd.map(x => x.selesai.getTime()))) : jd[0].selesai;
}
// program boleh punya kartu evaluasi?  Sekali/Tahunan: hanya bila Selesai atau Tidak Terlaksana. Harian/Pekanan/Bulanan: dievaluasi per periode, tanpa menunggu Selesai.
// Dibatalkan & Ditangguhkan tidak pernah dievaluasi.
function layakEv_(k) {
  const s = k['Status']; if (s === 'Dibatalkan' || tangguh_(s)) return false;
  return rutinKeg_(k) || lc_(s) === 'selesai' || tdkLaksana_(s);
}
function tambahEv_(periode, daftar) {   // dipanggil di dalam locked_
  const ev = sheet_(SH.EVAL), nb = ev.getMaxRows() - 1, exist = nb > 0 ? ev.getRange(2, 2, nb, 2).getValues().map(x => x[0] + '|' + x[1]) : [];
  const baru = daftar.filter(k => exist.indexOf(periode + '|' + k['ID Kegiatan']) < 0);
  if (!baru.length) return 0;
  const rows = emptyRows_(ev, 1, baru.length), num = nextNum_(ev, 1, 'EV-');
  baru.forEach((k, i) => ev.getRange(rows[i], 1, 1, 3).setValues([['EV-' + pad_(num + i, 3), periode, k['ID Kegiatan']]]));
  return baru.length;
}
// buat kartu evaluasi satu program di rumpun periode yang sudah dipakai (TW dan/atau SMT; bawaan TW); dipanggil di dalam locked_
function evOtomatis_(k) {
  if (!layakEv_(k) || !(k['Tgl Mulai'] instanceof Date) || !(k['Tgl Selesai'] instanceof Date)) return 0;
  const start = new Date(cfg_('Tanggal Mulai Tahun Ajaran')); if (isNaN(start)) return 0;
  const ev = sheet_(SH.EVAL), nb = ev.getMaxRows() - 1, fam = {};
  if (nb > 0) ev.getRange(2, 2, nb, 1).getValues().forEach(x => { const p = String(x[0] || ''); if (p) fam[p.indexOf('SMT') === 0 ? 'SMT' : 'TW'] = 1; });
  if (!fam.TW && !fam.SMT) fam.TW = 1;
  let n = 0;
  Object.keys(fam).forEach(f => EV_FAM_[f].forEach(per => { const w = jendelaEv_(per, start); if (relevanEv_(k, w.from, w.to)) n += tambahEv_(per, [k]); }));
  return n;
}
function jendelaEv_(periode, startTA) {
  const mp = EV_MAP_[periode]; if (!mp) throw new Error('Periode tidak valid.');
  return { from: new Date(startTA.getFullYear(), startTA.getMonth() + mp[0], 1), to: new Date(startTA.getFullYear(), startTA.getMonth() + mp[1] + 1, 0, 23, 59, 59) };
}
// kegiatan ikut dievaluasi pada jendela [from, to]?
function relevanEv_(k, from, to) {
  const rut = rutinKeg_(k);
  return jadwalKeg_(k).some(x => rut ? (x.mulai >= from && x.mulai <= to) : (x.selesai >= from && x.selesai <= to));
}
// pelaksanaan kegiatan berulang yang jatuh di periode; tahun ajaran = tahun ajaran tempat kegiatan dimulai
function jadwalPeriode_(k, periode, bt) {
  const mu = k['Tgl Mulai'], y = mu.getMonth() >= bt ? mu.getFullYear() : mu.getFullYear() - 1, w = jendelaEv_(periode, new Date(y, bt, 1));
  return jadwalKeg_(k).filter(x => x.mulai >= w.from && x.mulai <= w.to);
}
let AMBANG_EV_ = null;
function ambangEv_() {   // bawaan 80% / 50%; dapat diganti dengan mengisi dua kunci di sheet Config (kolom A = nama kunci, kolom B = angka 1-100)
  if (AMBANG_EV_) return AMBANG_EV_;
  const baca = (kunci, def) => { try { const v = Number(String(cfg_(kunci)).replace('%', '').replace(',', '.')); return v > 0 && v <= 100 ? v / 100 : def; } catch (e) { return def; } };
  const t = baca('Ambang Tercapai (%)', EV_AMBANG_.tercapai), s = baca('Ambang Sebagian (%)', EV_AMBANG_.sebagian);
  return (AMBANG_EV_ = { tercapai: t, sebagian: Math.min(s, t) });
}
function nilaiDariPct_(p) { const a = ambangEv_(); return p >= a.tercapai ? 'Tercapai' : (p >= a.sebagian ? 'Sebagian' : 'Belum Tercapai'); }
function nilaiRutin_(capaian, jadwal) {
  if (capaian === '' || capaian == null || isNaN(Number(capaian)) || !jadwal) return { pct: '', nilai: '' };
  const p = Number(capaian) / jadwal;
  return { pct: p, nilai: nilaiDariPct_(p) };
}
// SATU sumber penilaian semua jenis kegiatan (rumus % Capaian / Penilaian di sheet tidak lagi dipakai untuk tampilan)
//  - Tidak Terlaksana : 0% Belum Tercapai
//  - berulang         : terlaksana / jadwal periode
//  - bertarget        : capaian / target
//  - tanpa target     : capaian > 0 dianggap terlaksana (100% Tercapai), 0 = Belum Tercapai
function penilaianEv_(capaian, target, rutin, jadwal, tt) {
  if (tt) return { pct: 0, nilai: 'Belum Tercapai' };
  if (capaian === '' || capaian == null || isNaN(Number(capaian))) return { pct: '', nilai: '' };
  const c = Number(capaian);
  if (rutin) return nilaiRutin_(c, jadwal);
  const t = Number(target);
  if (t > 0) { const p = c / t; return { pct: p, nilai: nilaiDariPct_(p) }; }
  return { pct: c > 0 ? 1 : 0, nilai: c > 0 ? 'Tercapai' : 'Belum Tercapai' };
}
// kumulatif terlaksana vs jadwal sejak awal rumpun periode (TW1..TWn atau SMT1..SMTn); isi = { 'TW1|KG-001': capaian }
function kumRutin_(k, periode, isi, bt) {
  const id = k['ID Kegiatan'], fam = periode.indexOf('TW') === 0 ? EV_FAM_.TW : EV_FAM_.SMT, idx = fam.indexOf(periode);
  let tj = 0, tc = 0;
  fam.slice(0, idx + 1).forEach(p => {
    const nj = jadwalPeriode_(k, p, bt).length; if (!nj) return;
    tj += nj; const c = isi[p + '|' + id]; if (c !== '' && c != null && !isNaN(Number(c))) tc += Number(c);
  });
  return { terlaksana: tc, jadwal: tj };
}

// kolom tambahan sheet Evaluasi: dicari menurut nama header; yang belum ada ditambahkan di kanan (aman untuk sheet lama)
let EVK_ = null;
function evKol_() {
  if (EVK_) return EVK_;
  const sh = sheet_(SH.EVAL), hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(h => String(h).trim()), K = {};
  let baru = false;
  EV_KOLOM_.forEach(n => {
    let i = hdr.indexOf(n);
    if (i < 0) {
      i = hdr.length; hdr.push(n);
      const col = i + 1;
      if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
      sh.getRange(1, col).setValue(n);
      sh.getRange(1, 12).copyTo(sh.getRange(1, col), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.setColumnWidth(col, n === 'Catatan Verifikasi' ? 220 : 130);
      if (n === 'Tgl Verifikasi' && sh.getMaxRows() > 1) sh.getRange(2, col, sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
      baru = true;
    }
    K[n] = i + 1;
  });
  if (baru) SpreadsheetApp.flush();
  return (EVK_ = K);
}
let BOBOT_EV_ = null;
function bobotEv_() {   // bobot skor akhir (%); bawaan 50/30/20, dapat diganti di sheet Config (kolom A = nama kunci, kolom B = angka): Bobot Pelaksanaan (%), Bobot Hasil (%), Bobot Serapan (%)
  if (BOBOT_EV_) return BOBOT_EV_;
  const baca = (kunci, def) => { try { const t = String(cfg_(kunci)).replace('%', '').replace(',', '.').trim(); const v = Number(t); return t !== '' && v >= 0 && v <= 100 ? v : def; } catch (e) { return def; } };
  return (BOBOT_EV_ = { pelaksanaan: baca('Bobot Pelaksanaan (%)', 50), hasil: baca('Bobot Hasil (%)', 30), serapan: baca('Bobot Serapan (%)', 20) });
}
// skor akhir 0..1 = rata-rata berbobot komponen yang tersedia: pelaksanaan (wajib ada), hasil (skor 1-4 → ÷4), serapan anggaran (hanya kegiatan tidak berulang;
// serapan ≤ 100% dinilai apa adanya, melebihi 100% dikurangi sebesar kelebihannya)
function skorEv_(pctLaksana, skorHasil, serap) {
  if (pctLaksana === '' || pctLaksana == null || isNaN(Number(pctLaksana))) return '';
  const b = bobotEv_(), bagian = [[b.pelaksanaan, Math.min(1, Number(pctLaksana))]];
  if (skorHasil >= 1 && skorHasil <= 4) bagian.push([b.hasil, skorHasil / 4]);
  if (serap !== null && serap !== undefined && !isNaN(serap)) bagian.push([b.serapan, serap <= 1 ? serap : Math.max(0, 2 - serap)]);
  const w = bagian.reduce((t, x) => t + x[0], 0);
  return w ? bagian.reduce((t, x) => t + x[0] * x[1], 0) / w : '';
}

function evBaris_(periode, ringan) {   // periode kosong = semua periode; ringan = tanpa angka dana
  const u = who_(), fin = !ringan && !noFin_(u), ids = pj_(u) ? idKegBidang_(u) : null, pagu = {}, info = {}, bt = bulanTA_();
  evKol_();
  let dana = null;   // dana juga dibaca untuk komponen serapan skor akhir; angkanya hanya dikirim ke peran yang boleh melihat keuangan
  if (fin || bobotEv_().serapan > 0) { try { dana = danaPerKegiatan_(); } catch (err) { dana = null; } }
  readTable_(SH.PROG, 'ID Kegiatan').forEach(k => {
    const id = k['ID Kegiatan'], rut = rutinKeg_(k) && k['Tgl Mulai'] instanceof Date && k['Tgl Selesai'] instanceof Date;
    pagu[id] = Number(k['Pagu Anggaran (Rp)']) || 0;
    info[id] = { bidang: String(k['Bidang'] || ''), mulai: iso_(k['Tgl Mulai']), pola: polaDari_(k), k: rut ? k : null, layak: layakEv_(k), tt: tdkLaksana_(k['Status']) };
  });
  const semua = readTable_(SH.EVAL, 'ID Evaluasi'), isi = {}, tlIdx = {};
  semua.forEach(e => {
    isi[e['Periode'] + '|' + e['ID Kegiatan']] = e['Capaian'];
    const tl = String(e['Tindak Lanjut'] || '').trim();
    if (tl) { const m = tlIdx[e['ID Kegiatan']] = tlIdx[e['ID Kegiatan']] || {}; m[String(e['Periode'])] = { id: e['ID Evaluasi'], tl: tl, status: String(e['Status Tindak Lanjut'] || '') || 'Belum' }; }
  });
  // tindak lanjut terdekat dari periode sebelumnya (rumpun yang sama) untuk kegiatan yang sama
  const prevTL = (idKeg, per) => {
    const fam = String(per).indexOf('SMT') === 0 ? EV_FAM_.SMT : EV_FAM_.TW, i = fam.indexOf(per), m = tlIdx[idKeg];
    if (!m || i < 1) return null;
    for (let j = i - 1; j >= 0; j--) if (m[fam[j]]) return { id: m[fam[j]].id, periode: fam[j], tl: m[fam[j]].tl, status: m[fam[j]].status };
    return null;
  };
  const terisi = e => (e['Capaian'] !== '' && e['Capaian'] != null) || String(e['Kendala'] || '').trim() !== '' || String(e['Tindak Lanjut'] || '').trim() !== '';
  return semua.filter(e => (!periode || e['Periode'] === periode) && (!ids || ids[e['ID Kegiatan']]) && (!info[e['ID Kegiatan']] || info[e['ID Kegiatan']].layak || terisi(e))).map(e => {   // baris kosong milik program yang belum Selesai disembunyikan (data tidak dihapus)
    const id = e['ID Kegiatan'], f = info[id] || {}, per = String(e['Periode']), finOk = fin && dana;
    const o = {
      id: e['ID Evaluasi'], periode: per, idKeg: id, kegiatan: e['Kegiatan'], bidang: f.bidang || '', mulai: f.mulai || '', pola: f.pola || 'Sekali', target: e['Target'], capaian: e['Capaian'],
      pct: e['% Capaian'], nilai: e['Penilaian'], kendala: e['Kendala'], tl: e['Tindak Lanjut'], evaluator: e['Evaluator'],
      tgl: iso_(e['Tgl Evaluasi']), realisasi: finOk ? (dana.pakai[id] || 0) : null, serap: finOk ? (pagu[id] ? (dana.pakai[id] || 0) / pagu[id] : '') : null
    };
    let jmlJ = 0;
    if (f.k) {   // Harian / Pekanan / Bulanan: ukuran utama = terlaksana dari jadwal di periode ini
      const jd = jadwalPeriode_(f.k, per, bt); jmlJ = jd.length;
      o.jadwal = jd.length; o.jdw = jd.map(x => iso_(x.mulai)); o.target = jd.length;
      o.kum = kumRutin_(f.k, per, isi, bt);
    }
    o.tt = !!f.tt; o.tanpaTarget = !f.k && !f.tt && !(Number(e['Target']) > 0);
    const hn = penilaianEv_(e['Capaian'], e['Target'], !!f.k, jmlJ, !!f.tt);
    o.pct = hn.pct; o.nilai = hn.nilai;
    // dimensi tambahan: hasil, kategori kendala, status tindak lanjut, verifikasi, skor akhir
    const hasilN = Number(e['Skor Hasil']) || 0, capIsi = e['Capaian'] !== '' && e['Capaian'] != null;
    o.skorHasil = hasilN >= 1 && hasilN <= 4 ? hasilN : '';
    o.kat = String(e['Kategori Kendala'] || '');
    o.tlStatus = String(e['Tindak Lanjut'] || '').trim() ? (String(e['Status Tindak Lanjut'] || '') || 'Belum') : '';
    o.status = String(e['Status Evaluasi'] || '') || (capIsi ? 'Diisi' : '');
    o.verifikator = String(e['Verifikator'] || ''); o.catVerif = String(e['Catatan Verifikasi'] || ''); o.tglVerif = iso_(e['Tgl Verifikasi']);
    o.prev = prevTL(id, per);
    const serapRatio = (!f.k && pagu[id] > 0 && dana) ? (dana.pakai[id] || 0) / pagu[id] : null;
    o.skor = skorEv_(o.pct, o.skorHasil, serapRatio);
    o.skorNilai = o.skor === '' ? '' : nilaiDariPct_(o.skor);
    return o;
  });
}

function listEvaluasi(periode) { return evBaris_(periode, false); }
// data ringan untuk layar rekap Evaluasi: semua periode sekaligus
function rekapEvaluasi() {
  return evBaris_(null, true).map(o => ({ periode: o.periode, bidang: o.bidang, mulai: o.mulai, capaian: o.capaian, pct: o.pct, nilai: o.nilai, tt: !!o.tt,
    idKeg: o.idKeg, kegiatan: o.kegiatan, kat: o.kat, skor: o.skor, skorHasil: o.skorHasil, tlStatus: o.tlStatus, status: o.status }));
}

function saveEvaluasi(p) {
  const u = who_(); need_(u, ['kepsek', 'waka', 'guru', 'pj']);   // bendahara hanya melihat
  const adm = ['kepsek', 'waka'].indexOf(u.role) >= 0;
  let kosong = p.capaian === '' || p.capaian == null, c = kosong ? '' : Number(p.capaian);
  if (!kosong && (isNaN(c) || c < 0)) throw new Error('Capaian harus berupa angka 0 atau lebih.');
  const kend = String(p.kendala || '').trim(), tl = String(p.tl || '').trim();
  const hasil = p.skorHasil === '' || p.skorHasil == null ? '' : Number(p.skorHasil);
  if (hasil !== '' && !(hasil >= 1 && hasil <= 4 && Math.floor(hasil) === hasil)) throw new Error('Skor hasil harus 1 sampai 4.');
  let kat = String(p.kat || '').trim();
  if (kend) { if (KATEGORI_KENDALA_.indexOf(kat) < 0) throw new Error('Pilih kategori kendala.'); } else kat = '';
  return locked_(() => {
    const K = evKol_(), sh = sheet_(SH.EVAL), row = findRow_(sh, 1, p.id);
    if (!row) throw new Error('Data evaluasi tidak ditemukan.');
    const idKeg = sh.getRange(row, 3).getValue(), periode = String(sh.getRange(row, 2).getValue());
    aksesKeg_(u, idKeg);
    if (String(sh.getRange(row, K['Status Evaluasi']).getValue() || '') === 'Diverifikasi' && !adm)
      throw new Error('Evaluasi ini sudah diverifikasi dan terkunci. Hubungi Wakasek/Kepala Sekolah bila perlu direvisi.');
    const kg = readTable_(SH.PROG, 'ID Kegiatan').filter(x => x['ID Kegiatan'] === idKeg)[0];
    const rut = !!kg && rutinKeg_(kg) && kg['Tgl Mulai'] instanceof Date && kg['Tgl Selesai'] instanceof Date;
    const tt = !!kg && tdkLaksana_(kg['Status']);
    if (tt) { if (!kend) throw new Error('Kegiatan berstatus Tidak Terlaksana: alasan wajib diisi pada kolom Kendala.'); kosong = false; c = 0; }
    if (rut && !kosong && Math.floor(c) !== c) throw new Error('Jumlah pelaksanaan harus bilangan bulat.');
    const now = new Date(), tlStLama = String(sh.getRange(row, K['Status Tindak Lanjut']).getValue() || '');
    sh.getRange(row, 6).setValue(c);   // capaian boleh dikosongkan; kendala & tindak lanjut boleh disimpan tanpa capaian
    sh.getRange(row, 9, 1, 4).setValues([[kend, tl, kosong ? '' : u.nama, kosong ? '' : now]]);
    sh.getRange(row, K['Skor Hasil']).setValue(tt ? '' : hasil);
    sh.getRange(row, K['Kategori Kendala']).setValue(kat);
    sh.getRange(row, K['Status Tindak Lanjut']).setValue(tl ? (tlStLama || 'Belum') : '');
    sh.getRange(row, K['Status Evaluasi']).setValue(kosong ? '' : 'Diisi');   // setiap perubahan mengembalikan evaluasi ke "Diisi" sampai diverifikasi ulang
    ['Verifikator', 'Catatan Verifikasi', 'Tgl Verifikasi'].forEach(n => sh.getRange(row, K[n]).clearContent());
    SpreadsheetApp.flush();
    const out = { ok: true, capaian: c, kendala: kend, tl: tl, evaluator: kosong ? '' : u.nama, tgl: kosong ? '' : iso_(now), status: kosong ? '' : 'Diisi' };
    const bt = bulanTA_(), hn = penilaianEv_(c, sh.getRange(row, 5).getValue(), rut, rut ? jadwalPeriode_(kg, periode, bt).length : 0, tt);
    out.pct = hn.pct; out.nilai = hn.nilai;
    if (rut) {
      const isi = {};
      readTable_(SH.EVAL, 'ID Evaluasi').forEach(e => { if (e['ID Kegiatan'] === idKeg) isi[e['Periode'] + '|' + idKeg] = e['Capaian']; });
      out.kum = kumRutin_(kg, periode, isi, bt);
    }
    log_('Web: Evaluasi', p.id + ' oleh ' + u.email);
    return out;
  });
}

function generateEvaluasi(periode) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const map = EV_MAP_;
  if (!map[periode]) throw new Error('Periode tidak valid.');
  return locked_(() => {
    const start = new Date(cfg_('Tanggal Mulai Tahun Ajaran'));
    const from = new Date(start.getFullYear(), start.getMonth() + map[periode][0], 1);
    const to = new Date(start.getFullYear(), start.getMonth() + map[periode][1] + 1, 0, 23, 59, 59);
    const kandidat = readTable_(SH.PROG, 'ID Kegiatan').filter(k =>
      k['Tgl Mulai'] instanceof Date && k['Tgl Selesai'] instanceof Date && relevanEv_(k, from, to) &&
      k['Status'] !== 'Dibatalkan' && !tangguh_(k['Status']));
    const layak = kandidat.filter(layakEv_), n = tambahEv_(periode, layak);
    if (n) log_('Web: Generate Evaluasi', periode + ': ' + n + ' oleh ' + u.email);
    return { n: n, menunggu: kandidat.length - layak.length };   // menunggu = program periode ini yang belum berstatus Selesai / Tidak Terlaksana
  });
}

/* ---------- VERIFIKASI EVALUASI (Wakasek / Kepala Sekolah) ----------
 * Alur: PJ/guru mengisi → "Diisi"; Waka/Kepsek memeriksa → "Diverifikasi" atau "Revisi" (catatan wajib). Evaluasi yang sudah Diverifikasi terkunci
 * bagi PJ/guru; perubahan oleh siapa pun mengembalikan status ke "Diisi". */
function verifikasiEvaluasi(id, status, catatan) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  status = String(status || ''); catatan = String(catatan || '').trim();
  if (['Diverifikasi', 'Revisi'].indexOf(status) < 0) throw new Error('Status verifikasi tidak valid.');
  if (status === 'Revisi') req_(catatan, 'Catatan wajib diisi untuk meminta revisi.');
  return locked_(() => {
    const K = evKol_(), sh = sheet_(SH.EVAL), row = findRow_(sh, 1, id);
    if (!row) throw new Error('Data evaluasi tidak ditemukan.');
    const cap = sh.getRange(row, 6).getValue();
    if (cap === '' || cap == null) throw new Error('Capaian evaluasi ini belum diisi, belum bisa diverifikasi.');
    sh.getRange(row, K['Status Evaluasi']).setValue(status);
    sh.getRange(row, K['Verifikator']).setValue(u.nama);
    sh.getRange(row, K['Catatan Verifikasi']).setValue(catatan);
    sh.getRange(row, K['Tgl Verifikasi']).setValue(new Date());
    log_('Web: ' + (status === 'Diverifikasi' ? 'Verifikasi' : 'Revisi') + ' Evaluasi', id + ' oleh ' + u.email);
    return { ok: true, status: status };
  });
}

// status tindak lanjut (Belum / Berjalan / Selesai) dapat diperbarui kapan saja, termasuk pada kartu periode berikutnya
function ubahStatusTL(id, status) {
  const u = who_(); need_(u, ['kepsek', 'waka', 'guru', 'pj']);
  status = String(status || '');
  if (TL_STATUS_.indexOf(status) < 0) throw new Error('Status tindak lanjut tidak valid.');
  return locked_(() => {
    const K = evKol_(), sh = sheet_(SH.EVAL), row = findRow_(sh, 1, id);
    if (!row) throw new Error('Data evaluasi tidak ditemukan.');
    aksesKeg_(u, sh.getRange(row, 3).getValue());
    if (!String(sh.getRange(row, 10).getValue() || '').trim()) throw new Error('Kartu ini belum memiliki tindak lanjut.');
    sh.getRange(row, K['Status Tindak Lanjut']).setValue(status);
    log_('Web: Status Tindak Lanjut', id + ' → ' + status + ' oleh ' + u.email);
    return { ok: true, status: status };
  });
}

/* ---------- RAPOR TAHUNAN & KEPUTUSAN PER PROGRAM ----------
 * Satu rumpun periode (TW atau SMT) per tahun ajaran supaya satu kegiatan tidak terhitung dua kali. Skor program = rata-rata skor akhir kartunya.
 * Saran sistem: skor ≥ ambang Tercapai → Lanjutkan; ≥ ambang Sebagian → Ubah; di bawahnya → Hentikan. Keputusan akhir oleh Kepsek/Waka (sheet Keputusan_Program). */
function rekapTahunan(ta, fam) {
  who_();
  fam = fam === 'SMT' ? 'SMT' : 'TW'; ta = String(ta || '');
  const sm = bulanTA_() + 1, taDari = mulai => { if (!mulai) return ''; const y = +mulai.slice(0, 4), m = +mulai.slice(5, 7); return m >= sm ? y + '/' + (y + 1) : (y - 1) + '/' + y; };
  const amb = ambangEv_(), grup = {}, kep = {};
  ppRows_(kpS_(), KP_HDR.length).forEach(x => { kep[String(x.v[0]) + '|' + String(x.v[1])] = { keputusan: String(x.v[2] || ''), catatan: String(x.v[3] || ''), oleh: String(x.v[4] || ''), tgl: iso_(x.v[5]) }; });
  evBaris_(null, true).filter(o => (!ta || taDari(o.mulai) === ta) && (String(o.periode).indexOf('SMT') === 0 ? 'SMT' : 'TW') === fam).forEach(o => {
    const g = grup[o.idKeg] = grup[o.idKeg] || { idKeg: o.idKeg, kegiatan: o.kegiatan, bidang: o.bidang, n: 0, terisi: 0, sk: [], kat: {}, tl: { Belum: 0, Berjalan: 0, Selesai: 0 } };
    g.n++;
    if (o.capaian !== '' && o.capaian != null) g.terisi++;
    if (o.skor !== '' && !isNaN(Number(o.skor))) g.sk.push(Number(o.skor));
    if (o.kat) g.kat[o.kat] = (g.kat[o.kat] || 0) + 1;
    if (o.tlStatus && g.tl[o.tlStatus] != null) g.tl[o.tlStatus]++;
  });
  const program = Object.keys(grup).map(id => {
    const g = grup[id], skor = g.sk.length ? g.sk.reduce((t, x) => t + x, 0) / g.sk.length : '', k = kep[id + '|' + ta] || {};
    return { idKeg: id, kegiatan: g.kegiatan, bidang: g.bidang, n: g.n, terisi: g.terisi, skor: skor, nilai: skor === '' ? '' : nilaiDariPct_(skor),
      saran: skor === '' ? '' : (skor >= amb.tercapai ? 'Lanjutkan' : (skor >= amb.sebagian ? 'Ubah' : 'Hentikan')),
      kat: g.kat, tl: g.tl, keputusan: k.keputusan || '', catatan: k.catatan || '', oleh: k.oleh || '', tgl: k.tgl || '' };
  }).sort((a, b) => (a.bidang + a.idKeg) < (b.bidang + b.idKeg) ? -1 : 1);
  return { ta: ta, fam: fam, program: program };
}

function saveKeputusan(p) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const idKeg = String(p.idKeg || '').trim(), ta = String(p.ta || '').trim(), kep = String(p.keputusan || '').trim(), cat = String(p.catatan || '').trim();
  req_(idKeg, 'Program tidak valid.'); req_(ta, 'Tahun ajaran wajib dipilih.');
  if (kep && KEPUTUSAN_.indexOf(kep) < 0) throw new Error('Keputusan tidak valid.');
  if (kep === 'Ubah' || kep === 'Hentikan') req_(cat, 'Catatan wajib diisi untuk keputusan Ubah atau Hentikan.');
  return locked_(() => {
    const sh = kpS_(), ada = ppRows_(sh, KP_HDR.length).filter(x => String(x.v[0]) === idKeg && String(x.v[1]) === ta)[0];
    if (!kep) { if (ada) sh.getRange(ada.row, 1, 1, KP_HDR.length).clearContent(); return { ok: true, oleh: '' }; }   // pilihan kosong = mencabut keputusan
    const row = ada ? ada.row : Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(row, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, KP_HDR.length).setValues([[idKeg, ta, kep, cat, u.nama, new Date()]]);
    log_('Web: Keputusan Program', idKeg + ' (' + ta + '): ' + kep + ' oleh ' + u.email);
    return { ok: true, oleh: u.nama };
  });
}

// program yang tidak pernah dievaluasi (Ditangguhkan / Dibatalkan) beserta alasannya (diambil dari kolom Catatan), agar tetap tampak di rekap
function programTakDievaluasi() {
  const u = who_();
  return readTable_(SH.PROG, 'ID Kegiatan').filter(k => (k['Status'] === 'Dibatalkan' || tangguh_(k['Status'])) && (!pj_(u) || bidangSama_(k['Bidang'], u.bidang))).map(k => ({
    id: k['ID Kegiatan'], kegiatan: String(k['Kegiatan'] || ''), bidang: String(k['Bidang'] || ''), status: String(k['Status'] || ''),
    mulai: iso_(k['Tgl Mulai']), alasan: String(k['Catatan'] || '').replace(POLA_TAG_, '').trim()
  }));
}

/* ============================ HARI LIBUR ============================
 * Sheet Hari_Libur = sumber tunggal semua hari libur: ID | Tgl Mulai | Tgl Akhir | Agenda | Jenis | Sumber
 *   Sumber "Otomatis" = diisi sistem (libur nasional, cuti bersama, hari besar Islam); "Manual" = ditambah pengguna.
 *   Libur Akhir Semester / Akhir Tahun / Ramadan = libur sekolah; kegiatan Harian dan Pekanan tidak dijadwalkan pada tanggal libur. */
const LIBUR_JENIS_ = { 'Libur Nasional': 'L', 'Cuti Bersama': 'C', 'Hari Besar Islam': 'I', 'Libur Akhir Semester': 'S', 'Libur Akhir Tahun': 'S', 'Libur Ramadan': 'S', 'Libur Lainnya': 'L' };
const LIBUR_ISLAM_ = /Isra Mikraj|Idulfitri|Iduladha|Muharam|Maulid|Ramadan|Nuzulul|Arafah|Asyura/i;
const LIBUR_SEED_VER_ = '2026-2027-v1';   // naikkan bila daftar LIBUR_BAWAAN_ diperbarui
/* Tanggal merah & hari besar Islam. Sumber: SKB 3 Menteri (libur nasional & cuti bersama) 2026 dan 2027, serta penetapan Kemenag.
   Jenis: L = libur nasional, C = cuti bersama, I = hari besar Islam (bukan tanggal merah).
   Tanggal Ramadan/Arafah/Asyura 2027 bersifat perkiraan sampai ada penetapan resmi Kemenag. */
const LIBUR_BAWAAN_ = [
  ['2026-01-01', '', 'Tahun Baru 2026 Masehi', 'L'], ['2026-01-16', '', 'Isra Mikraj Nabi Muhammad SAW', 'L', 1],
  ['2026-02-16', '', 'Cuti Bersama Tahun Baru Imlek', 'C'], ['2026-02-17', '', 'Tahun Baru Imlek 2577 Kongzili', 'L'],
  ['2026-02-19', '', '1 Ramadan 1447 H (awal puasa)', 'I'], ['2026-03-07', '', 'Nuzulul Quran (17 Ramadan 1447 H)', 'I'],
  ['2026-03-18', '', 'Cuti Bersama Hari Suci Nyepi', 'C'], ['2026-03-19', '', 'Hari Suci Nyepi (Tahun Baru Saka 1948)', 'L'],
  ['2026-03-20', '', 'Cuti Bersama Idulfitri 1447 H', 'C', 1], ['2026-03-21', '2026-03-22', 'Idulfitri 1447 H', 'L', 1],
  ['2026-03-23', '2026-03-24', 'Cuti Bersama Idulfitri 1447 H', 'C', 1],
  ['2026-04-03', '', 'Wafat Yesus Kristus', 'L'], ['2026-04-05', '', 'Kebangkitan Yesus Kristus (Paskah)', 'L'],
  ['2026-05-01', '', 'Hari Buruh Internasional', 'L'], ['2026-05-14', '', 'Kenaikan Yesus Kristus', 'L'], ['2026-05-15', '', 'Cuti Bersama Kenaikan Yesus Kristus', 'C'],
  ['2026-05-26', '', 'Hari Arafah (9 Zulhijah 1447 H)', 'I'], ['2026-05-27', '', 'Iduladha 1447 H', 'L', 1], ['2026-05-28', '', 'Cuti Bersama Iduladha 1447 H', 'C', 1],
  ['2026-05-31', '', 'Hari Raya Waisak 2570 BE', 'L'], ['2026-06-01', '', 'Hari Lahir Pancasila', 'L'],
  ['2026-06-16', '', '1 Muharam – Tahun Baru Islam 1448 H', 'L', 1], ['2026-06-25', '', 'Hari Asyura (10 Muharam 1448 H)', 'I'],
  ['2026-08-17', '', 'Proklamasi Kemerdekaan RI', 'L'], ['2026-08-25', '', 'Maulid Nabi Muhammad SAW', 'L', 1],
  ['2026-12-24', '', 'Cuti Bersama Kelahiran Yesus Kristus', 'C'], ['2026-12-25', '', 'Kelahiran Yesus Kristus (Natal)', 'L'],
  ['2027-01-01', '', 'Tahun Baru 2027 Masehi', 'L'], ['2027-01-05', '', 'Isra Mikraj Nabi Muhammad SAW 1448 H', 'L', 1],
  ['2027-02-05', '', 'Cuti Bersama Tahun Baru Imlek', 'C'], ['2027-02-06', '', 'Tahun Baru Imlek 2578 Kongzili', 'L'],
  ['2027-02-08', '', '1 Ramadan 1448 H (awal puasa, perkiraan)', 'I'], ['2027-02-24', '', 'Nuzulul Quran (17 Ramadan 1448 H, perkiraan)', 'I'],
  ['2027-03-08', '', 'Hari Suci Nyepi (Tahun Baru Saka 1949)', 'L'], ['2027-03-09', '', 'Cuti Bersama Idulfitri 1448 H', 'C', 1],
  ['2027-03-10', '2027-03-11', 'Idulfitri 1448 H', 'L', 1], ['2027-03-12', '', 'Cuti Bersama Idulfitri 1448 H', 'C', 1], ['2027-03-15', '', 'Cuti Bersama Idulfitri 1448 H', 'C', 1],
  ['2027-03-25', '', 'Cuti Bersama Wafat Yesus Kristus', 'C'], ['2027-03-26', '', 'Wafat Yesus Kristus', 'L'], ['2027-03-28', '', 'Kebangkitan Yesus Kristus (Paskah)', 'L'],
  ['2027-05-01', '', 'Hari Buruh Internasional', 'L'], ['2027-05-06', '', 'Kenaikan Yesus Kristus', 'L'],
  ['2027-05-16', '', 'Hari Arafah (9 Zulhijah 1448 H, perkiraan)', 'I'], ['2027-05-17', '', 'Iduladha 1448 H', 'L', 1], ['2027-05-18', '', 'Cuti Bersama Iduladha 1448 H', 'C', 1],
  ['2027-05-19', '', 'Cuti Bersama Hari Raya Waisak', 'C'], ['2027-05-20', '', 'Hari Raya Waisak 2571 BE', 'L'], ['2027-06-01', '', 'Hari Lahir Pancasila', 'L'],
  ['2027-06-06', '', '1 Muharam – Tahun Baru Islam 1449 H', 'L', 1], ['2027-06-15', '', 'Hari Asyura (10 Muharam 1449 H, perkiraan)', 'I'],
  ['2027-08-15', '', 'Maulid Nabi Muhammad SAW', 'L', 1], ['2027-08-17', '', 'Proklamasi Kemerdekaan RI', 'L'],
  ['2027-12-24', '', 'Cuti Bersama Kelahiran Yesus Kristus', 'C'], ['2027-12-25', '', 'Kelahiran Yesus Kristus (Natal)', 'L'], ['2027-12-26', '', 'Isra Mikraj Nabi Muhammad SAW 1449 H', 'L', 1]
];
function liburSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Hari_Libur');
  if (!sh) {
    sh = ss.insertSheet('Hari_Libur');
    sh.getRange(1, 1, 1, 6).setValues([['ID', 'Tgl Mulai', 'Tgl Akhir', 'Agenda', 'Jenis', 'Sumber']]);
    hdrWeb_(sh, 6);
    sh.getRange(2, 2, 500, 2).setNumberFormat('dd/mm/yyyy');
    widthsWeb_(sh, [80, 110, 110, 320, 160, 90]);
    return sh;
  }
  if (String(sh.getRange(1, 5).getValue()).trim() !== 'Jenis') {   // sheet lama (4 kolom): tambah kolom Jenis & Sumber
    sh.getRange(1, 5, 1, 2).setValues([['Jenis', 'Sumber']]);
    hdrWeb_(sh, 6);
    widthsWeb_(sh, [80, 110, 110, 320, 160, 90]);
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const ids = sh.getRange(2, 1, n, 1).getValues(), isi = ids.map(r => r[0] === '' ? ['', ''] : ['Libur Lainnya', 'Manual']);
      sh.getRange(2, 5, n, 2).setValues(isi);
    }
  }
  return sh;
}
function bacaLibur_() {   // semua baris Hari_Libur yang punya tanggal mulai
  const sh = SpreadsheetApp.getActive().getSheetByName('Hari_Libur'); if (!sh) return [];
  const v = sh.getDataRange().getValues(); if (v.length < 2) return [];
  const h = v[0].map(x => String(x).trim()), c = n => h.indexOf(n), out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i], a = r[c('Tgl Mulai')]; if (!(a instanceof Date) || isNaN(a)) continue;
    const z = r[c('Tgl Akhir')];
    out.push({ id: String(r[c('ID')] || ''), mulai: a, akhir: z instanceof Date && !isNaN(z) ? z : a, agenda: String(r[c('Agenda')] || ''),
      jenis: c('Jenis') >= 0 ? String(r[c('Jenis')] || '') : '', sumber: c('Sumber') >= 0 ? String(r[c('Sumber')] || '') : '' });
  }
  return out;
}
// isi sheet dengan libur nasional / cuti bersama / hari besar Islam; hanya menambah yang belum ada (tidak menggandakan, tidak menimpa)
const KODE_JENIS_ = { L: 'Libur Nasional', C: 'Cuti Bersama', I: 'Hari Besar Islam' };
function seedLibur_(paksa) {
  const props = PropertiesService.getDocumentProperties();
  if (!paksa && props.getProperty('LIBUR_SEED') === LIBUR_SEED_VER_) return 0;
  return locked_(() => {
    if (!paksa && props.getProperty('LIBUR_SEED') === LIBUR_SEED_VER_) return 0;
    const sh = liburSheet_(), ada = {};
    bacaLibur_().forEach(l => { ada[iso_(l.mulai) + '|' + l.agenda.toLowerCase()] = 1; });
    const baru = LIBUR_BAWAAN_.filter(x => !ada[x[0] + '|' + x[2].toLowerCase()]);
    if (baru.length) {
      let no = Number(String(nextId_(sh, 1, 'LB-', 3)).replace(/\D/g, '')) || 1;
      const rows = emptyRows_(sh, 2, baru.length), isi = baru.map((x, i) => ['LB-' + pad_(no + i, 3), date_(x[0]), date_(x[1] || x[0]), x[2], KODE_JENIS_[x[3]], 'Otomatis']);
      if (rows.every((r, i) => r === rows[0] + i)) sh.getRange(rows[0], 1, isi.length, 6).setValues(isi);
      else isi.forEach((r, i) => sh.getRange(rows[i], 1, 1, 6).setValues([r]));
      sh.getRange(2, 2, sh.getMaxRows() - 1, 2).setNumberFormat('dd/mm/yyyy');
      log_('Web: Isi otomatis hari libur', baru.length + ' baris');
    }
    props.setProperty('LIBUR_SEED', LIBUR_SEED_VER_);
    return baru.length;
  });
}
function listLibur() {
  who_(); liburSheet_(); seedLibur_(false);
  return bacaLibur_().map(l => {
    const jenis = LIBUR_JENIS_[l.jenis] ? l.jenis : 'Libur Lainnya', kode = LIBUR_JENIS_[jenis];
    return { id: l.id, mulai: iso_(l.mulai), selesai: iso_(l.akhir), agenda: l.agenda, jenisNama: jenis, jenis: kode,
      islam: kode !== 'S' && LIBUR_ISLAM_.test(l.agenda), bawaan: l.sumber === 'Otomatis' };
  }).sort((a, b) => a.mulai < b.mulai ? -1 : a.mulai > b.mulai ? 1 : 0);
}
function isiUlangLibur() {   // mengembalikan libur otomatis yang terhapus (data manual tidak disentuh)
  const u = who_(); need_(u, ['kepsek', 'waka']);
  return { ok: true, n: seedLibur_(true) };
}
function saveLibur(p) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  req_(p.mulai, 'Tanggal mulai wajib diisi.');
  const jenis = String(p.jenis || 'Libur Lainnya');
  if (!LIBUR_JENIS_[jenis]) throw new Error('Jenis libur tidak valid.');
  const agenda = String(p.agenda || '').trim() || (jenis === 'Libur Lainnya' ? '' : jenis);
  req_(agenda, 'Agenda wajib diisi.');
  const akhir = p.selesai || p.mulai;
  if (akhir < p.mulai) throw new Error('Tanggal akhir tidak boleh sebelum tanggal mulai.');
  return locked_(() => {
    const sh = liburSheet_(), id = nextId_(sh, 1, 'LB-', 3), r = emptyRows_(sh, 2, 1)[0];
    sh.getRange(r, 1, 1, 6).setValues([[id, date_(p.mulai), date_(akhir), agenda, jenis, 'Manual']]);
    log_('Web: Hari libur', id + ' (' + jenis + ') oleh ' + u.email);
    return { ok: true, id: id };
  });
}
function hapusLibur(id) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  req_(id, 'ID hari libur kosong.');
  return locked_(() => {
    const sh = liburSheet_(), r = findRow_(sh, 1, id);
    if (!r) throw new Error('Data hari libur tidak ditemukan.');
    sh.getRange(r, 1, 1, 6).clearContent();
    log_('Web: Hapus hari libur', id + ' oleh ' + u.email);
    return { ok: true };
  });
}

/* ============================ PENGADAAN SARPRAS ============================
 * Daftar sarana & prasarana yang direncanakan untuk diadakan. Sheet "Pengadaan_Sarpras" dibuat otomatis.
 * Akses: PJ Bidang Sarana Prasarana (bidang yang namanya memuat "sarana", "prasarana" atau "sarpras"),
 *        Wakil Kepala Sekolah, dan Kepala Sekolah. Sarana = barang (meja, proyektor); Prasarana = ruang/bangunan/fasilitas. */
const SH_SP = 'Pengadaan_Sarpras';
const SP_HDR = ['ID', 'Tahun Ajaran', 'Nama Sarana/Prasarana', 'Kategori', 'Jumlah', 'Satuan', 'Perkiraan Harga Satuan (Rp)', 'Lokasi / Peruntukan', 'Prioritas', 'Keterangan', 'Status', 'Dibuat Oleh', 'Email', 'Dibuat', 'Update Terakhir'];
const SP_KATEGORI = ['Sarana', 'Prasarana'], SP_PRIORITAS = ['Tinggi', 'Sedang', 'Rendah'], SP_STATUS = ['Direncanakan', 'Diajukan', 'Terealisasi', 'Dibatalkan'];
const SARPRAS_RE_ = /sarana|prasarana|sarpras/i;
const spSheet_ = () => ppSheet_(SH_SP, SP_HDR, [80, 100, 260, 100, 70, 80, 140, 200, 90, 280, 110, 160, 210, 130, 130], [[7, 1, '#,##0'], [14, 2, 'dd/mm/yyyy hh:mm']]);
function sarprasBoleh_(u) {
  if (u.role === 'kepsek' || u.role === 'waka') return;
  if (pj_(u) && SARPRAS_RE_.test(String(u.bidang || ''))) return;
  throw new Error('Menu Pengadaan Sarpras hanya untuk PJ Sarana Prasarana, Wakil Kepala Sekolah, dan Kepala Sekolah.');
}
function spObj_(v) {
  const n = Number(v[4]) || 0, harga = Number(v[6]) || 0;
  return { id: String(v[0]), ta: String(v[1]), nama: String(v[2]), kategori: String(v[3]), jumlah: n, satuan: String(v[5]), harga: harga, total: n * harga,
    lokasi: String(v[7]), prioritas: String(v[8]), ket: String(v[9]), status: String(v[10]), pembuat: String(v[11]), dibuat: iso_(v[13], true), update: iso_(v[14], true) };
}
function listSarpras() {
  const u = who_(); sarprasBoleh_(u);
  const all = ppRows_(spSheet_(), SP_HDR.length).map(x => spObj_(x.v)).reverse();
  return { list: all, tas: all.map(x => x.ta).filter((t, i, a) => t && a.indexOf(t) === i), kategori: SP_KATEGORI, prioritas: SP_PRIORITAS, status: SP_STATUS };
}
function saveSarpras(p) {
  const u = who_(); sarprasBoleh_(u);
  req_(p.ta, 'Tahun ajaran wajib diisi.'); req_(p.nama, 'Nama sarana/prasarana wajib diisi.');
  const kat = String(p.kategori || 'Sarana'), pri = String(p.prioritas || 'Sedang'), sts = String(p.status || 'Direncanakan');
  if (SP_KATEGORI.indexOf(kat) < 0) throw new Error('Kategori tidak valid.');
  if (SP_PRIORITAS.indexOf(pri) < 0) throw new Error('Prioritas tidak valid.');
  if (SP_STATUS.indexOf(sts) < 0) throw new Error('Status tidak valid.');
  const jml = Number(p.jumlah), harga = p.harga === '' || p.harga == null ? 0 : Number(p.harga);
  if (!(jml > 0)) throw new Error('Jumlah harus lebih dari 0.');
  if (isNaN(harga) || harga < 0) throw new Error('Perkiraan harga satuan tidak valid.');
  const isi = [String(p.ta).trim(), String(p.nama).trim(), kat, jml, String(p.satuan || '').trim(), harga, String(p.lokasi || '').trim(), pri, String(p.ket || '').trim(), sts];
  return locked_(() => {
    const sh = spSheet_();
    if (p.id) {
      const row = findRow_(sh, 1, p.id); if (!row) throw new Error('Data tidak ditemukan (mungkin sudah dihapus).');
      sh.getRange(row, 2, 1, 10).setValues([isi]);
      sh.getRange(row, 15).setValue(new Date());
      log_('Web: Ubah pengadaan sarpras', p.id + ' oleh ' + u.email);
      return { ok: true, id: p.id };
    }
    const id = ppNid_(sh, 'SP-', 3), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, SP_HDR.length).setValues([[id].concat(isi, [u.nama, u.email, new Date(), new Date()])]);
    log_('Web: Tambah pengadaan sarpras', id + ' (' + isi[1] + ') oleh ' + u.email);
    return { ok: true, id: id };
  });
}
function hapusSarpras(ids) {   // satu ID atau daftar ID
  const u = who_(); sarprasBoleh_(u);
  ids = (Array.isArray(ids) ? ids : [ids]).map(String).filter(Boolean).slice(0, 200);
  if (!ids.length) throw new Error('Pilih minimal satu data.');
  return locked_(() => {
    const sh = spSheet_(), rows = [];
    ids.forEach(id => { const r = findRow_(sh, 1, id); if (r) rows.push(r); });
    rows.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
    if (rows.length) log_('Web: Hapus pengadaan sarpras', ids.join(', ') + ' oleh ' + u.email);
    return { ok: true, n: rows.length };
  });
}

/* ============================ UPLOAD FILE ============================ */
function folderDok_() {
  const fid = String(cfg_('ID Folder Drive Laporan (opsional)') || '').trim();
  const parent = fid ? DriveApp.getFolderById(fid) : DriveApp.getRootFolder();
  const it = parent.getFoldersByName('Dokumentasi Kegiatan');
  return it.hasNext() ? it.next() : parent.createFolder('Dokumentasi Kegiatan');
}
function uploadFiles_(files, tag) {
  files = (files || []).slice(0, 8);
  if (!files.length) return [];
  const folder = folderDok_(), out = [];
  files.forEach((f, i) => {
    if (!f || !f.data) return;
    if (f.data.length > 7000000) throw new Error('Ukuran file "' + f.name + '" terlalu besar (maks ± 5 MB).');
    const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'application/octet-stream', tag + '_' + (i + 1) + '_' + f.name);
    const file = folder.createFile(blob);
    out.push(file.getUrl());
  });
  return out;
}

/* =====================================================================
 *  AUTENTIKASI EMAIL + PIN (mendukung Gmail pribadi, banyak pengguna)
 *  Deploy: Execute as "Me", Who has access "Anyone".
 *  Satu-satunya pintu masuk data: login(), logout(), rpc().
 * ===================================================================== */
let _USER = null;
const SESSION_TTL = 21600;   // 6 jam (batas maksimum CacheService), diperpanjang tiap aktivitas
const PIN_MIN = 6;
const PERAN = ['kepsek', 'waka', 'bendahara', 'guru', 'pj'];   // pj = PJ Bidang (akses dibatasi pada satu bidang)

function who_() { if (!_USER) throw new Error('SESI_HABIS'); return _USER; }

function hdrWeb_(sh, n) {
  sh.getRange(1, 1, 1, n).setBackground('#1F4E79').setFontColor('#FFFFFF').setFontWeight('bold').setVerticalAlignment('middle');
  sh.setFrozenRows(1);
}
function widthsWeb_(sh, w) { w.forEach((x, i) => sh.setColumnWidth(i + 1, x)); }

function validasiPengguna_(sh) {
  sh.getRange(2, 3, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PERAN).build());
  const ref = sheet_(SH.REF);
  if (ref) sh.getRange(2, 9, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(ref.getRange(2, 1, 30, 1), true).setAllowInvalid(true).build());
}
function userSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Pengguna');
  if (sh) {
    // migrasi sekali: tambah kolom Bidang (untuk akun PJ Bidang) pada sheet lama
    if (sh.getMaxColumns() < 11) sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
    [[9, 'Bidang', 200], [10, 'PIN Diubah', 140], [11, 'Minta Reset PIN', 140]].forEach(c => {
      if (String(sh.getRange(1, c[0]).getValue()).trim() === c[1]) return;
      sh.getRange(1, 8).copyTo(sh.getRange(1, c[0]), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(1, c[0]).setValue(c[1]); sh.setColumnWidth(c[0], c[2]);
      if (c[0] === 9) validasiPengguna_(sh); else sh.getRange(2, c[0], 500, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    });
    return sh;
  }
  sh = ss.insertSheet('Pengguna');
  sh.getRange(1, 1, 1, 9).setValues([['Email', 'Nama', 'Peran', 'PIN Hash', 'Salt', 'Aktif', 'Wajib Ganti PIN', 'Login Terakhir', 'Bidang', 'PIN Diubah', 'Minta Reset PIN']]);
  hdrWeb_(sh, 11);
  const yn = SpreadsheetApp.newDataValidation().requireValueInList(['YA', 'TIDAK']).build();
  sh.getRange(2, 6, 500, 2).setDataValidation(yn);
  sh.getRange(2, 8, 500, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange(2, 10, 500, 2).setNumberFormat('dd/mm/yyyy hh:mm');
  validasiPengguna_(sh);
  widthsWeb_(sh, [240, 180, 100, 80, 80, 70, 110, 140, 200, 140, 140]);
  sh.hideColumns(4, 2);
  sh.protect().setWarningOnly(true);
  return sh;
}
function users_() {
  const sh = userSheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 11).getValues().map((r, i) => ({
    row: i + 2, login: r[7], pinDiubah: r[9], minta: r[10], email: lc_(r[0]), nama: String(r[1]), role: String(r[2]), hash: String(r[3]), salt: String(r[4]), bidang: String(r[8] || '').trim(),
    aktif: String(r[5]).toUpperCase() === 'YA', wajib: String(r[6]).toUpperCase() === 'YA'
  })).filter(u => u.email);
}
function findUser_(email) { email = lc_(email); return users_().filter(u => u.email === email)[0] || null; }
function emailsByRole_(role) { return users_().filter(u => u.aktif && u.role === role).map(u => u.email); }
function hash_(pin, salt) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function newPin_() { return String(Math.floor(100000 + Math.random() * 900000)); }
function setPin_(sh, row, pin, wajib) {
  const salt = Utilities.getUuid();
  sh.getRange(row, 4, 1, 2).setValues([[hash_(pin, salt), salt]]);
  sh.getRange(row, 7).setValue(wajib ? 'YA' : 'TIDAK');
  sh.getRange(row, 10).setValue(new Date());
}
function kirimPin_(email, nama, pin) {
  try {
    MailApp.sendEmail(email, 'Akun Program Kerja Sekolah',
      'Halo ' + nama + ',\n\nAkun Anda untuk aplikasi Program Kerja Sekolah sudah siap.\n\nEmail: ' + email +
      '\nPIN sementara: ' + pin + '\nLink: ' + ScriptApp.getService().getUrl() +
      '\n\nAnda akan diminta mengganti PIN saat pertama kali masuk. Jangan bagikan PIN ini kepada siapa pun.');
  } catch (e) { log_('ERROR kirim PIN', email + ': ' + e); }
}

/* ---- pintu masuk publik ---- */
function login(email, pin) {
  email = lc_(email); pin = String(pin || '');
  const cache = CacheService.getScriptCache(), key = 'fail_' + email;
  const fails = Number(cache.get(key)) || 0;
  if (fails >= 5) throw new Error('Terlalu banyak percobaan gagal. Coba lagi dalam 15 menit.');
  const u = email ? findUser_(email) : null;
  if (!u || !u.aktif || !u.hash || hash_(pin, u.salt) !== u.hash) {
    cache.put(key, String(fails + 1), 900);
    throw new Error('Email atau PIN salah, atau akun tidak aktif.');
  }
  if (u.role === 'pj' && !cocokBidang_(u.bidang)) throw new Error('Akun PJ Bidang ini belum diberi bidang yang valid. Hubungi Kepala Sekolah / Wakasek.');
  cache.remove(key);
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('sess_' + token, email + '|' + (cache.get('ver_' + email) || '0'), SESSION_TTL);
  userSheet_().getRange(u.row, 8).setValue(new Date());
  log_('Login', email);
  return { token: token };
}
function logout(token) { CacheService.getScriptCache().remove('sess_' + token); return { ok: true }; }

// Sesi disimpan sebagai "email|versi". Menaikkan versi (keluarkanSesi_) membuat semua sesi lama pengguna itu tidak berlaku.
function keluarkanSesi_(email) { CacheService.getScriptCache().put('ver_' + lc_(email), String(Date.now()), SESSION_TTL); }
function sessionUser_(token) {
  const cache = CacheService.getScriptCache(), raw = token ? cache.get('sess_' + token) : null;
  if (!raw) throw new Error('SESI_HABIS');
  const p = String(raw).split('|'), email = p[0], ver = cache.get('ver_' + email);
  if ((p[1] || '0') !== (ver || '0')) { cache.remove('sess_' + token); throw new Error('SESI_HABIS'); }
  const u = findUser_(email);
  if (!u || !u.aktif) { cache.remove('sess_' + token); throw new Error('SESI_HABIS'); }
  if (ver) cache.put('ver_' + email, ver, SESSION_TTL);
  cache.put('sess_' + token, raw, SESSION_TTL);
  return { email: u.email, nama: u.nama, role: u.role, wajib: u.wajib, bidang: u.bidang };
}

const API = {
  getBootstrap: getBootstrap, getDashboard: getDashboard, listKegiatan: listKegiatan, listKegiatanKalender: listKegiatanKalender, saveKegiatan: saveKegiatan, hapusKegiatan: hapusKegiatan,
  listRAB: listRAB, getRAB: getRAB, saveRAB: saveRAB, ubahStatusRAB: ubahStatusRAB,
  listLaporan: listLaporan, saveLaporan: saveLaporan, getRABPilihan: getRABPilihan,
  listTransaksi: listTransaksi, saveTransaksi: saveTransaksi,
  listEvaluasi: listEvaluasi, rekapEvaluasi: rekapEvaluasi, saveEvaluasi: saveEvaluasi, generateEvaluasi: generateEvaluasi,
  verifikasiEvaluasi: verifikasiEvaluasi, ubahStatusTL: ubahStatusTL, rekapTahunan: rekapTahunan, saveKeputusan: saveKeputusan, programTakDievaluasi: programTakDievaluasi,
  getFileData: getFileData, gantiPin: gantiPin,
  listLibur: listLibur, saveLibur: saveLibur, hapusLibur: hapusLibur, isiUlangLibur: isiUlangLibur,
  listSarpras: listSarpras, saveSarpras: saveSarpras, hapusSarpras: hapusSarpras,
  listUsers: listUsers, tambahPengguna: tambahPengguna, saveUser: saveUser, resetPin: resetPin,
  listPengajuan: listPengajuan, getPengajuan: getPengajuan, savePengajuan: savePengajuan, hapusPengajuan: hapusPengajuan,
  saveItemPengajuan: saveItemPengajuan, hapusItemPengajuan: hapusItemPengajuan, ubahStatusPengajuan: ubahStatusPengajuan,
  salinProgramKePengajuan: salinProgramKePengajuan, programBerjalan: programBerjalan,
  hapusRAB: hapusRAB, rekapDana: rekapDana, hapusLaporan: hapusLaporan, hapusEvaluasi: hapusEvaluasi, hapusTransaksi: hapusTransaksi, unduhRABWord: unduhRABWord, hapusPengajuanBanyak: hapusPengajuanBanyak, unduhProgramExcel: unduhProgramExcel,
  saveDanaManual: saveDanaManual, hapusDanaManual: hapusDanaManual, hapusPengguna: hapusPengguna, paksaKeluar: paksaKeluar, getPerhatian: getPerhatian,
  listProgramInduk: listProgramInduk, saveProgramInduk: saveProgramInduk, hapusProgramInduk: hapusProgramInduk
};
function rpc(token, fn, args) {
  if (!Object.prototype.hasOwnProperty.call(API, fn)) throw new Error('Fungsi tidak dikenal.');
  _USER = sessionUser_(token);
  if (_USER.role === 'pj') { _USER.bidang = cocokBidang_(_USER.bidang); if (!_USER.bidang) throw new Error('Akun PJ Bidang belum diberi bidang yang valid.'); }
  if (_USER.wajib && fn !== 'gantiPin' && fn !== 'getBootstrap') throw new Error('WAJIB_GANTI_PIN');
  return API[fn].apply(null, args || []);
}

/* ---- PIN ---- */
function gantiPin(lama, baru) {
  const u = who_(), d = findUser_(u.email);
  lama = String(lama || ''); baru = String(baru || '');
  if (!d || hash_(lama, d.salt) !== d.hash) throw new Error('PIN lama salah.');
  if (baru.length < PIN_MIN) throw new Error('PIN baru minimal ' + PIN_MIN + ' karakter.');
  if (baru === lama) throw new Error('PIN baru harus berbeda dari PIN lama.');
  if (/^(.)\1+$/.test(baru) || baru === '123456' || baru === '654321') throw new Error('PIN terlalu mudah ditebak.');
  locked_(() => setPin_(userSheet_(), d.row, baru, false));
  log_('Ganti PIN', u.email);
  return { ok: true };
}

/* ---- manajemen pengguna (Kepala Sekolah & Wakasek) ---- */
function listUsers() {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  return users_().map(x => ({ email: x.email, nama: x.nama, role: x.role, aktif: x.aktif, bidang: x.bidang, wajib: x.wajib,
    login: x.login ? iso_(x.login, true) : '', pinDiubah: x.pinDiubah ? iso_(x.pinDiubah, true) : '', minta: x.minta ? iso_(x.minta, true) : '' }));
}
function tambahPengguna(rows) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const out = [], kirim = [];
  locked_(() => {
    const sh = userSheet_(), ada = users_().map(x => x.email);
    (rows || []).slice(0, 100).forEach(r => {
      const email = lc_(r.email), nama = String(r.nama || '').trim();
      let role = PERAN.indexOf(r.role) >= 0 ? r.role : 'guru';
      if (u.role !== 'kepsek' && role !== 'pj') role = 'guru';   // Wakasek hanya boleh membuat akun guru / PJ Bidang
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { out.push({ email: r.email, nama: nama, status: 'Email tidak valid' }); return; }
      if (ada.indexOf(email) >= 0) { out.push({ email: email, nama: nama, status: 'Sudah terdaftar' }); return; }
      let bid = '';
      if (role === 'pj' || (role === 'waka' && String(r.bidang || '').trim())) {   // PJ: wajib & membatasi akses | Wakasek: opsional (keterangan saja)
        bid = cocokBidang_(r.bidang);
        if (!bid) { out.push({ email: email, nama: nama, status: 'Bidang tidak dikenal: "' + (r.bidang || '') + '"' }); return; }
      }
      const row = emptyRows_(sh, 1, 1)[0], pin = newPin_(), nm = nama || email.split('@')[0];
      sh.getRange(row, 1, 1, 3).setValues([[email, nm, role]]);
      sh.getRange(row, 9).setValue(bid);
      setPin_(sh, row, pin, true);
      sh.getRange(row, 6).setValue('YA');
      ada.push(email);
      out.push({ email: email, nama: nm, role: role, bidang: bid, pin: pin, status: 'OK' });
      kirim.push([email, nm, pin]);
    });
    log_('Web: Tambah pengguna', out.filter(o => o.status === 'OK').length + ' akun oleh ' + u.email);
  });
  kirim.forEach(k => kirimPin_(k[0], k[1], k[2]));
  return out;
}
function bolehKelola_(u, target) {
  if (u.role === 'kepsek') return;
  if (['guru', 'pj'].indexOf(target.role) < 0) throw new Error('Wakil Kepala Sekolah hanya dapat mengelola akun guru dan PJ Bidang.');
}
function saveUser(p) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const t = findUser_(p.email); if (!t) throw new Error('Pengguna tidak ditemukan.');
  bolehKelola_(u, t);
  const role = PERAN.indexOf(p.role) >= 0 ? p.role : t.role;
  if (u.role !== 'kepsek' && ['guru', 'pj'].indexOf(role) < 0) throw new Error('Hanya Kepala Sekolah yang dapat menetapkan peran ini.');
  if (t.email === u.email && (!p.aktif || role !== t.role)) throw new Error('Anda tidak dapat menonaktifkan atau mengubah peran akun sendiri.');
  let bid = '';
  if (role === 'pj') {
    bid = cocokBidang_(p.bidang || t.bidang);
    if (!bid) throw new Error('Pilih bidang untuk akun PJ Bidang.');
  } else if (role === 'waka' && String(p.bidang || '').trim()) {   // Wakasek: bidang opsional, hanya keterangan (akses tidak dibatasi)
    bid = cocokBidang_(p.bidang);
    if (!bid) throw new Error('Bidang tidak dikenal.');
  }
  // Ganti email: hanya Kepala Sekolah, dan tidak untuk akun sendiri (mencegah terkunci karena salah ketik)
  const eb = lc_(p.emailBaru || ''), ganti = !!eb && eb !== t.email;
  if (ganti) {
    need_(u, ['kepsek']);
    if (t.email === u.email) throw new Error('Anda tidak dapat mengubah email akun sendiri.');
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(eb)) throw new Error('Format email baru tidak valid.');
  }
  const hasil = locked_(() => {
    const sh = userSheet_(), out = { ok: true };
    if (ganti) {
      if (findUser_(eb)) throw new Error('Email ' + eb + ' sudah terdaftar pada pengguna lain.');
      sh.getRange(t.row, 1).setValue(eb);
      gantiEmailRef_(t.email, eb);
      if (p.kirimPin) { out.pin = newPin_(); setPin_(sh, t.row, out.pin, true); }
      out.emailBaru = eb;
    }
    sh.getRange(t.row, 2, 1, 2).setValues([[String(p.nama || t.nama).trim(), role]]);
    sh.getRange(t.row, 6).setValue(p.aktif ? 'YA' : 'TIDAK');
    sh.getRange(t.row, 9).setValue(bid);
    return out;
  });
  if (ganti) {
    log_('Web: Ganti email pengguna', t.email + ' → ' + eb + ' oleh ' + u.email);
    if (hasil.pin) kirimPin_(eb, String(p.nama || t.nama).trim(), hasil.pin);
  } else log_('Web: Ubah pengguna', t.email + ' oleh ' + u.email);
  return hasil;
}
// Email juga tersimpan sebagai pemilik data: RAB (kolom Email Pengaju) dan Pengajuan_Program. Ikut diganti agar kepemilikan tidak hilang.
function gantiEmailRef_(lama, baru) {
  const cf = SpreadsheetApp.getActive().getSheetByName(SH.CFG);   // email Kepsek/Wakasek/Bendahara di sheet Config (dipakai menu "Buat Akun Awal")
  if (cf && cf.getLastRow() > 1) {
    const rg = cf.getRange(2, 1, cf.getLastRow() - 1, 2), v = rg.getValues(); let ubah = false;
    v.forEach(r => { if (/^Email /.test(String(r[0])) && lc_(r[1]) === lama) { r[1] = baru; ubah = true; } });
    if (ubah) rg.setValues(v);
  }
  [[sheet_(SH.RABH), 7], [ppH_(), 6]].forEach(x => {
    const sh = x[0], n = sh.getLastRow(); if (n < 2) return;
    const rg = sh.getRange(2, x[1], n - 1, 1), v = rg.getValues(); let ubah = false;
    v.forEach(r => { if (lc_(r[0]) === lama) { r[0] = baru; ubah = true; } });
    if (ubah) rg.setValues(v);
  });
}
function hapusPengguna(email) {
  const u = who_(); need_(u, ['kepsek']);
  email = lc_(email);
  if (email === u.email) throw new Error('Anda tidak dapat menghapus akun sendiri.');
  return locked_(() => {
    const t = findUser_(email); if (!t) throw new Error('Pengguna tidak ditemukan.');
    userSheet_().getRange(t.row, 1, 1, 9).clearContent();
    log_('Web: Hapus pengguna', t.email + ' (' + t.role + ') oleh ' + u.email);
    return { ok: true, email: t.email, nama: t.nama };
  });
}
function resetPin(email) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const t = findUser_(email); if (!t) throw new Error('Pengguna tidak ditemukan.');
  bolehKelola_(u, t);
  const pin = newPin_();
  locked_(() => { const sh = userSheet_(); setPin_(sh, t.row, pin, true); sh.getRange(t.row, 11).clearContent(); });
  keluarkanSesi_(t.email);   // perangkat yang sedang login dengan PIN lama otomatis keluar
  kirimPin_(t.email, t.nama, pin);
  log_('Web: Reset PIN', t.email + ' oleh ' + u.email);
  return { pin: pin, email: t.email, nama: t.nama };
}

function paksaKeluar(email) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  const t = findUser_(email); if (!t) throw new Error('Pengguna tidak ditemukan.');
  bolehKelola_(u, t);
  if (t.email === u.email) throw new Error('Untuk akun sendiri, gunakan tombol Keluar.');
  keluarkanSesi_(t.email);
  log_('Web: Paksa keluar', t.email + ' oleh ' + u.email);
  return { ok: true, email: t.email, nama: t.nama };
}
// Pintu masuk PUBLIK (tanpa login), seperti login(): pengguna yang lupa PIN menandai permintaan reset.
// Jawaban selalu sama agar tidak bisa dipakai menebak email yang terdaftar; maks 1 permintaan / 15 menit per email.
function mintaResetPin(email) {
  email = lc_(email);
  const out = { ok: true };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return out;
  const cache = CacheService.getScriptCache(), key = 'rst_' + email;
  if (cache.get(key)) return out;
  cache.put(key, '1', 900);
  const u = findUser_(email);
  if (u && u.aktif) { locked_(() => userSheet_().getRange(u.row, 11).setValue(new Date())); log_('Minta reset PIN', email); }
  return out;
}

/* ---- berkas dokumentasi/bukti: disajikan lewat aplikasi (Drive tetap privat) ---- */
function getFileData(id) {
  who_();
  if (!/^[\w-]{10,}$/.test(String(id))) throw new Error('ID berkas tidak valid.');
  const f = DriveApp.getFileById(id), folderId = folderDok_().getId();
  let ok = false; const it = f.getParents();
  while (it.hasNext()) if (it.next().getId() === folderId) ok = true;
  if (!ok) throw new Error('Berkas tidak diizinkan.');
  const b = f.getBlob();
  return { name: f.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

/* ---- siapkan akun awal dari Config (dijalankan sekali via menu) ---- */
function setupPengguna() {
  const ui = SpreadsheetApp.getUi();   // sengaja: gagal bila dipanggil dari web
  const sh = userSheet_(), ada = users_().map(x => x.email), hasil = [];
  [['Email Kepala Sekolah', 'Kepala Sekolah', 'kepsek'], ['Email Wakil Kepala Sekolah (Verifikator)', 'Wakil Kepala Sekolah', 'waka'],
   ['Email Bendahara', 'Bendahara', 'bendahara']].forEach(c => {
    const email = lc_(cfg_(c[0]));
    if (!email || ada.indexOf(email) >= 0) return;
    const nama = String((c[2] === 'kepsek' ? cfg_('Kepala Sekolah') : c[2] === 'bendahara' ? cfg_('Bendahara') : '') || c[1]);
    const row = emptyRows_(sh, 1, 1)[0], pin = newPin_();
    sh.getRange(row, 1, 1, 3).setValues([[email, nama, c[2]]]);
    setPin_(sh, row, pin, true); sh.getRange(row, 6).setValue('YA');
    hasil.push(c[2].toUpperCase() + ' – ' + email + ' – PIN: ' + pin);
    kirimPin_(email, nama, pin);
  });
  ui.alert('Akun Web App', hasil.length
    ? 'Akun dibuat. PIN sementara (juga dikirim ke email masing-masing, wajib diganti saat login pertama):\n\n' + hasil.join('\n') + '\n\nCatat sekarang, PIN tidak dapat dilihat lagi.'
    : 'Tidak ada akun baru. Pastikan email Kepala Sekolah/Wakasek/Bendahara sudah diisi di sheet Config, atau akun sudah terdaftar. Guru didaftarkan lewat tab "Pengguna" di aplikasi.', ui.ButtonSet.OK);
}

/* ---- menu spreadsheet: dipanggil dari onOpen() milik Code.gs (jangan buat onOpen kedua) ---- */
function tambahMenuWebApp_() {
  SpreadsheetApp.getUi().createMenu('Web App')
    .addItem('Buat Akun Awal (Kepsek/Waka/Bendahara)', 'setupPengguna')
    .addItem('Migrasi ke Struktur Program Induk (sekali)', 'migrasiStrukturProgramMenu')
    .addToUi();
}
function migrasiStrukturProgramMenu() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Migrasi struktur program', 'Membuat sheet Program_Induk (50 program) dan mengisi kolom ID Program untuk kegiatan 2026/2027. Sebaiknya buat salinan spreadsheet dulu (File > Buat salinan). Lanjutkan?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert('Migrasi selesai', migrasiStrukturProgram(), ui.ButtonSet.OK);
}

/* ---- cek ketergantungan pada Code.gs: jalankan sekali dari editor, lihat hasil di Log eksekusi ---- */
function cekDependensi() {
  const perlu = ['SH', 'MAX_PROG', 'readTable_', 'cfg_', 'nextId_', 'nextRow_', 'nextNum_', 'pad_', 'log_', 'rp_'];
  const hilang = perlu.filter(n => { try { return typeof eval(n) === 'undefined'; } catch (e) { return true; } });
  let sheets = '';
  try { sheets = JSON.stringify(SH); } catch (e) {}
  console.log(hilang.length ? 'HILANG di Code.gs: ' + hilang.join(', ') : 'Semua ketergantungan ada.');
  console.log('SH = ' + sheets);
}

/* =====================================================================
 *  PENGAJUAN PROGRAM KERJA TAHUNAN
 *  Diajukan oleh Wakil Kepala Sekolah dan PJ Bidang untuk tiap tahun ajaran.
 *  Alur : Draft -> Diajukan -> Diverifikasi (Wakasek) -> Disetujui (Kepala Sekolah)
 *         Ditolak (wajib alasan) -> diperbaiki -> diajukan ulang.
 *  Pengajuan Wakasek/Kepsek melewati tahap verifikasi (langsung ke Kepala Sekolah).
 *  Saat DISETUJUI, setiap program di dalamnya otomatis masuk ke Program_Tahunan
 *  (menjadi Kegiatan) dengan pagu = perkiraan biaya.
 *  Data disimpan di 2 sheet baru yang dibuat otomatis:
 *    Pengajuan_Program (header) dan Pengajuan_Item (daftar program).
 * ===================================================================== */
const SH_PP = 'Pengajuan_Program', SH_PI = 'Pengajuan_Item';
const PP_HDR = ['ID Pengajuan', 'Tahun Ajaran', 'Bidang', 'Judul / Keterangan', 'Pengaju', 'Email Pengaju', 'Status', 'Catatan Verifikator/Kepsek', 'Dibuat', 'Update Terakhir'];
const PI_HDR = ['ID Item', 'ID Pengajuan', 'Kategori', 'Kegiatan', 'Sasaran', 'Tujuan', 'Kerjasama', 'Target (angka)', 'Penanggung Jawab', 'Tgl Mulai', 'Tgl Selesai', 'Perkiraan Biaya (Rp)', 'Sumber Dana', 'Catatan', 'ID Kegiatan', 'Pagu Tahun Lalu (Rp)', 'ID Program'];
const PP_PERAN = ['kepsek', 'waka', 'pj'];
const TRANSISI_PP = {
  'Draft':        { 'Diajukan': ['pj', 'waka', 'kepsek'] },
  'Ditolak':      { 'Diajukan': ['pj', 'waka', 'kepsek'] },
  'Diajukan':     { 'Diverifikasi': ['waka', 'kepsek'], 'Ditolak': ['waka', 'kepsek'] },
  'Diverifikasi': { 'Disetujui': ['kepsek'], 'Ditolak': ['kepsek'] }
};

function ppSheet_(nama, hdr, widths, fmt) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nama);
  if (sh) return sh;
  sh = ss.insertSheet(nama);
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  hdrWeb_(sh, hdr.length);
  widthsWeb_(sh, widths);
  (fmt || []).forEach(f => sh.getRange(2, f[0], 2000, f[1]).setNumberFormat(f[2]));
  return sh;
}
const ppH_ = () => ppSheet_(SH_PP, PP_HDR, [95, 100, 170, 280, 160, 210, 100, 280, 130, 130], [[9, 2, 'dd/mm/yyyy hh:mm']]);
const ppI_ = () => {
  const sh = ppSheet_(SH_PI, PI_HDR, [85, 95, 140, 280, 140, 220, 140, 90, 160, 100, 100, 130, 120, 220, 95, 130, 95], [[10, 2, 'dd/mm/yyyy'], [12, 1, '#,##0'], [16, 1, '#,##0']]);
  if (String(sh.getRange(1, 16).getValue()).trim() !== PI_HDR[15]) {   // migrasi sheet lama: tambah kolom Pagu Tahun Lalu
    if (sh.getMaxColumns() < 16) sh.insertColumnsAfter(sh.getMaxColumns(), 16 - sh.getMaxColumns());
    sh.getRange(1, 15).copyTo(sh.getRange(1, 16), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(1, 16).setValue(PI_HDR[15]); sh.setColumnWidth(16, 130); sh.getRange(2, 16, 2000, 1).setNumberFormat('#,##0');
  }
  if (String(sh.getRange(1, 17).getValue()).trim() !== PI_HDR[16]) {   // migrasi sheet lama: tambah kolom ID Program
    if (sh.getMaxColumns() < 17) sh.insertColumnsAfter(sh.getMaxColumns(), 17 - sh.getMaxColumns());
    sh.getRange(1, 15).copyTo(sh.getRange(1, 17), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(1, 17).setValue(PI_HDR[16]); sh.setColumnWidth(17, 95);
  }
  return sh;
};
function ppRows_(sh, n) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, n).getValues().map((v, i) => ({ row: i + 2, v: v })).filter(x => x.v[0] !== '');
}
function ppNid_(sh, pre, pad) {
  const last = sh.getLastRow(); let m = 0;
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(r => {
    const s = String(r[0]);
    if (s.indexOf(pre) === 0) { const n = parseInt(s.slice(pre.length), 10); if (n > m) m = n; }
  });
  return pre + pad_(m + 1, pad);
}
function ppObj_(v, n, biaya) {
  return { id: v[0], ta: String(v[1]), bidang: String(v[2]), judul: String(v[3]), pengaju: String(v[4]), email: lc_(v[5]), status: String(v[6]),
    catatan: String(v[7]), dibuat: iso_(v[8], true), update: iso_(v[9], true), n: n || 0, biaya: biaya || 0 };
}
function ppItemObj_(v) {
  return { id: v[0], idPengajuan: v[1], kategori: String(v[2]), kegiatan: String(v[3]), sasaran: String(v[4]), tujuan: String(v[5]), kerjasama: String(v[6]),
    target: v[7], pj: String(v[8]), mulai: iso_(v[9]), selesai: iso_(v[10]), biaya: Number(v[11]) || 0, sumber: String(v[12]), catatan: String(v[13]), idKeg: String(v[14] || ''), paguLalu: v[15] === '' || v[15] == null ? null : Number(v[15]),
    idProgram: String(v[16] || '') };
}
// PJ Bidang hanya boleh menyentuh pengajuan bidangnya; Wakasek & Kepsek semua bidang
function ppBoleh_(u, v) {
  need_(u, PP_PERAN);
  if (pj_(u) && !bidangSama_(v[2], u.bidang)) throw new Error('Pengajuan ini bukan milik bidang Anda (' + u.bidang + ').');
}
function ppEditable_(v) {
  if (['Draft', 'Ditolak'].indexOf(v[6]) < 0) throw new Error('Pengajuan berstatus "' + v[6] + '" tidak dapat diubah. Hanya Draft atau Ditolak yang bisa diedit/dihapus.');
}

function listPengajuan(ta) {
  const u = who_(); need_(u, PP_PERAN);
  const agg = {};
  ppRows_(ppI_(), PI_HDR.length).forEach(x => { const a = agg[x.v[1]] = agg[x.v[1]] || { n: 0, biaya: 0 }; a.n++; a.biaya += Number(x.v[11]) || 0; });
  const all = ppRows_(ppH_(), 10).map(x => x.v).filter(v => !pj_(u) || bidangSama_(v[2], u.bidang));
  const tas = all.map(v => String(v[1])).filter((t, i, a) => t && a.indexOf(t) === i);
  const list = all.filter(v => !ta || String(v[1]) === ta).map(v => ppObj_(v, (agg[v[0]] || {}).n, (agg[v[0]] || {}).biaya)).reverse();
  return { list: list, tas: tas };
}

function getPengajuan(id) {
  const u = who_(); need_(u, PP_PERAN);
  const x = ppRows_(ppH_(), 10).filter(r => r.v[0] === id)[0];
  if (!x) throw new Error('Pengajuan tidak ditemukan.');
  ppBoleh_(u, x.v);
  const pm = prgMap_();
  const items = ppRows_(ppI_(), PI_HDR.length).filter(r => r.v[1] === id).map(r => ppItemObj_(r.v))
    .map(i => { const g = pm[i.idProgram]; i.program = g ? g.nama : ''; i.prioritas = g ? g.prioritas : ''; if (g) i.kategori = g.jenis; return i; });
  return { h: ppObj_(x.v, items.length, items.reduce((s, i) => s + i.biaya, 0)), items: items };
}

// Buat / ubah kepala pengajuan (tahun ajaran, bidang, judul)
function savePengajuan(p) {
  const u = who_(); need_(u, PP_PERAN);
  req_(p.ta, 'Tahun ajaran wajib diisi.');
  const bid = pj_(u) ? u.bidang : cocokBidang_(p.bidang);
  if (!bid) throw new Error('Pilih bidang.');
  const ta = String(p.ta).trim(), judul = String(p.judul || '').trim();
  return locked_(() => {
    const sh = ppH_();
    if (p.id) {
      const row = findRow_(sh, 1, p.id); if (!row) throw new Error('Pengajuan tidak ditemukan.');
      const v = sh.getRange(row, 1, 1, 10).getValues()[0];
      ppBoleh_(u, v); ppEditable_(v);
      sh.getRange(row, 2, 1, 3).setValues([[ta, bid, judul]]);
      sh.getRange(row, 10).setValue(new Date());
      log_('Web: Ubah pengajuan', p.id + ' oleh ' + u.email);
      return { ok: true, id: p.id };
    }
    const id = ppNid_(sh, 'PP-', 3), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 10).setValues([[id, ta, bid, judul, u.nama, u.email, 'Draft', '', new Date(), new Date()]]);
    log_('Web: Buat pengajuan', id + ' (' + ta + ', ' + bid + ') oleh ' + u.email);
    return { ok: true, id: id };
  });
}

// Hapus pengajuan beserta programnya (satu / banyak).
//  - Kepala Sekolah : semua status (program yang sudah masuk ke Program_Tahunan TIDAK ikut terhapus)
//  - Wakasek / PJ Bidang : hanya Draft atau Ditolak
function hapusPengajuanBanyak(ids) {
  const u = who_(); need_(u, PP_PERAN);
  ids = (ids || []).map(String).filter(Boolean).slice(0, 200);
  if (!ids.length) throw new Error('Pilih minimal satu pengajuan.');
  return locked_(() => {
    const sh = ppH_(), it = ppI_(), hasil = { dihapus: [], ditolak: [] };
    ids.forEach(id => {
      const row = findRow_(sh, 1, id);
      if (!row) { hasil.ditolak.push({ id: id, alasan: 'tidak ditemukan' }); return; }
      const v = sh.getRange(row, 1, 1, 10).getValues()[0];
      try { ppBoleh_(u, v); if (u.role !== 'kepsek') ppEditable_(v); }
      catch (e) { hasil.ditolak.push({ id: id, alasan: String(e.message || e) }); return; }
      ppRows_(it, 16).filter(x => x.v[1] === id).map(x => x.row).sort((a, b) => b - a).forEach(r => it.deleteRow(r));
      sh.deleteRow(row);
      hasil.dihapus.push(id);
    });
    if (hasil.dihapus.length) log_('Web: Hapus pengajuan', hasil.dihapus.join(', ') + ' oleh ' + u.email);
    return hasil;
  });
}
function hapusPengajuan(id) {
  const r = hapusPengajuanBanyak([id]);
  if (r.ditolak.length) throw new Error(r.ditolak[0].alasan);
  return { ok: true };
}

// Tambah / ubah satu program di dalam pengajuan
function saveItemPengajuan(p) {
  const u = who_(); need_(u, PP_PERAN);
  req_(p.idPengajuan, 'Pengajuan tidak dikenal.'); req_(p.kegiatan, 'Nama program/kegiatan wajib diisi.');
  req_(p.mulai, 'Tanggal mulai wajib diisi.'); req_(p.selesai, 'Tanggal selesai wajib diisi.');
  if (p.selesai < p.mulai) throw new Error('Tanggal selesai tidak boleh sebelum tanggal mulai.');
  const biaya = p.biaya === '' || p.biaya == null ? 0 : Number(p.biaya);
  if (isNaN(biaya) || biaya < 0) throw new Error('Perkiraan biaya tidak valid.');
  return locked_(() => {
    const h = ppH_(), hr = findRow_(h, 1, p.idPengajuan); if (!hr) throw new Error('Pengajuan tidak ditemukan.');
    const hv = h.getRange(hr, 1, 1, 10).getValues()[0];
    ppBoleh_(u, hv); ppEditable_(hv);
    req_(p.idProgram, 'Program induk wajib dipilih.');
    const prg = prgMap_()[p.idProgram];
    if (!prg) throw new Error('Program induk ' + p.idProgram + ' tidak ditemukan.');
    if (!bidangSama_(prg.bidang, hv[2])) throw new Error('Program induk harus dari bidang ' + hv[2] + '.');
    p.kategori = prg.jenis;
    const sh = ppI_();
    let id = p.id, row;
    if (id) {
      row = findRow_(sh, 1, id); if (!row) throw new Error('Program tidak ditemukan.');
      if (sh.getRange(row, 2).getValue() !== p.idPengajuan) throw new Error('Program ini bukan bagian dari pengajuan tersebut.');
    } else { id = ppNid_(sh, 'PI-', 4); row = sh.getLastRow() + 1; }
    const tar = p.target === '' || p.target == null ? '' : Number(p.target);
    sh.getRange(row, 1, 1, 15).setValues([[id, p.idPengajuan, p.kategori || '', String(p.kegiatan).trim(), p.sasaran || '', p.tujuan || '', p.kerjasama || '',
      isNaN(tar) ? '' : tar, p.pj || hv[4], date_(p.mulai), date_(p.selesai), biaya, p.sumber || '', p.catatan || '', '']]);
    sh.getRange(row, 17).setValue(p.idProgram);
    h.getRange(hr, 10).setValue(new Date());
    log_('Web: Program pengajuan', id + ' di ' + p.idPengajuan + ' oleh ' + u.email);
    return { ok: true, id: id };
  });
}

function hapusItemPengajuan(id) {
  const u = who_(); need_(u, PP_PERAN);
  return locked_(() => {
    const sh = ppI_(), row = findRow_(sh, 1, id); if (!row) throw new Error('Program tidak ditemukan.');
    const idp = sh.getRange(row, 2).getValue();
    const h = ppH_(), hr = findRow_(h, 1, idp); if (!hr) throw new Error('Pengajuan tidak ditemukan.');
    const hv = h.getRange(hr, 1, 1, 10).getValues()[0];
    ppBoleh_(u, hv); if (u.role !== 'kepsek') ppEditable_(hv);   // Kepala Sekolah dapat menghapus program di status apa pun
    sh.deleteRow(row);
    h.getRange(hr, 10).setValue(new Date());
    log_('Web: Hapus program pengajuan', id + ' dari ' + idp + ' oleh ' + u.email);
    return { ok: true };
  });
}

function ubahStatusPengajuan(id, baru, catatan) {
  const u = who_(); need_(u, PP_PERAN);
  const hasil = locked_(() => {
    const h = ppH_(), hr = findRow_(h, 1, id); if (!hr) throw new Error('Pengajuan tidak ditemukan.');
    const v = h.getRange(hr, 1, 1, 10).getValues()[0], lama = String(v[6]);
    ppBoleh_(u, v);
    const izin = (TRANSISI_PP[lama] || {})[baru];
    if (!izin) throw new Error('Perubahan status ' + lama + ' → ' + baru + ' tidak diizinkan.');
    if (izin.indexOf(u.role) < 0) throw new Error('Anda tidak berwenang mengubah status ini.');
    const items = ppRows_(ppI_(), PI_HDR.length).filter(x => x.v[1] === id);
    let akhir = baru, jumlah = 0;
    if (baru === 'Diajukan') {
      if (!items.length) throw new Error('Pengajuan belum memiliki program. Tambahkan minimal satu program.');
      if (u.role === 'waka' || u.role === 'kepsek') akhir = 'Diverifikasi';   // Wakasek/Kepsek tidak perlu verifikasi diri sendiri
    }
    if (baru === 'Ditolak') req_(catatan, 'Alasan penolakan wajib diisi.');
    if (baru === 'Disetujui') {
      const prog = progKol_().sh, kp = progKol_().col, isi = ppI_(), baruItem = items.filter(x => !x.v[14]), pm = prgMap_();
      const tanpa = baruItem.filter(x => !pm[x.v[16]]);
      if (tanpa.length) throw new Error('Pilih program induk untuk: ' + tanpa.slice(0, 5).map(x => x.v[3]).join('; ') + (tanpa.length > 5 ? ' (dan ' + (tanpa.length - 5) + ' lainnya)' : '') + '.');
      const row0 = nextRow_(prog, 1);
      if (row0 + baruItem.length - 1 > MAX_PROG + 1) throw new Error('Kapasitas program kerja tidak cukup (maks ' + MAX_PROG + ' kegiatan).');
      baruItem.forEach(x => {
        const kid = nextId_(prog, 1, 'KG-', 3), row = nextRow_(prog, 1), t = x.v;
        prog.getRange(row, 1, 1, 15).setValues([[kid, v[2], pm[t[16]].jenis, t[3], t[4], t[5], t[7], t[8] || v[4], t[9], t[10],
          Number(t[11]) || 0, t[12], 'Direncanakan', t[13], t[6]]]);
        prog.getRange(row, kp).setValue(t[16]);
        isi.getRange(x.row, 15).setValue(kid);
        jumlah++;
      });
    }
    h.getRange(hr, 7).setValue(akhir);
    if (catatan) h.getRange(hr, 8).setValue(u.nama + ': ' + catatan);
    h.getRange(hr, 10).setValue(new Date());
    log_('Web: Status pengajuan', id + ': ' + lama + ' → ' + akhir + ' oleh ' + u.email + (jumlah ? ' (' + jumlah + ' program masuk Program_Tahunan)' : ''));
    return { v: v, status: akhir, masuk: jumlah, n: items.length };
  });
  notifPP_(hasil.v, hasil.status, catatan, u);
  return { ok: true, status: hasil.status, masuk: hasil.masuk };
}

function notifPP_(v, status, cat, u) {
  try {
    let to = [], pesan = '';
    switch (status) {
      case 'Diajukan': to = emailsByRole_('waka'); if (!to.length) to = emailsByRole_('kepsek'); pesan = 'menunggu VERIFIKASI Anda.'; break;
      case 'Diverifikasi': to = emailsByRole_('kepsek'); pesan = 'menunggu PERSETUJUAN Kepala Sekolah.'; break;
      case 'Disetujui': to = [v[5]].concat(emailsByRole_('waka')); pesan = 'telah DISETUJUI dan program masuk ke daftar Kegiatan.'; break;
      case 'Ditolak': to = [v[5]]; pesan = 'DITOLAK / perlu revisi.'; break;
    }
    to = to.map(lc_).filter((x, i, a) => x && a.indexOf(x) === i).join(',');
    if (!to) return;
    MailApp.sendEmail(to, '[Pengajuan Program] ' + v[0] + ' – ' + status,
      'Pengajuan program kerja ' + v[0] + ' (TA ' + v[1] + ', ' + v[2] + ')\nPengaju: ' + v[4] + (v[3] ? '\nKeterangan: ' + v[3] : '') +
      '\n\nStatus: ' + status + ' – ' + pesan + (cat ? '\nCatatan (' + u.nama + '): ' + cat : '') +
      '\n\nBuka aplikasi: ' + ScriptApp.getService().getUrl());
  } catch (e) { log_('ERROR notif', String(e)); }
}

// Ambil program tahun berjalan (Program_Tahunan) sebagai calon program pengajuan: tanggal digeser +1 tahun.
// Biaya awal = pagu lama (bisa diubah); pagu lama juga disimpan terpisah sebagai referensi (kolom Pagu Tahun Lalu).
function salinProgramKePengajuan(idp, ids) {
  const u = who_(); need_(u, PP_PERAN);
  ids = (ids || []).map(String).filter(Boolean).slice(0, 300);
  if (!ids.length) throw new Error('Pilih minimal satu program.');
  return locked_(() => {
    const h = ppH_(), hr = findRow_(h, 1, idp); if (!hr) throw new Error('Pengajuan tidak ditemukan.');
    const hv = h.getRange(hr, 1, 1, 10).getValues()[0];
    ppBoleh_(u, hv); ppEditable_(hv);
    const geser = d => {
      if (!(d instanceof Date) || isNaN(d)) return '';
      const y = d.getFullYear() + 1, m = d.getMonth();
      return new Date(y, m, Math.min(d.getDate(), new Date(y, m + 1, 0).getDate()));
    };
    const sh = ppI_(), ada = {};
    ppRows_(sh, PI_HDR.length).filter(x => x.v[1] === idp).forEach(x => ada[lc_(x.v[3])] = 1);
    const sumber = {}, kpS = kegPrg_();
    readTable_(SH.PROG, 'ID Kegiatan').forEach(k => { sumber[k['ID Kegiatan']] = k; });
    const first = ppNid_(sh, 'PI-', 4), num = parseInt(first.slice(3), 10), out = [];
    let lewat = 0;
    ids.forEach(id => {
      const k = sumber[id];
      if (!k || !bidangSama_(k['Bidang'], hv[2])) { lewat++; return; }
      if (ada[lc_(k['Kegiatan'])]) { lewat++; return; }
      ada[lc_(k['Kegiatan'])] = 1;
      out.push(['PI-' + pad_(num + out.length, 4), idp, k['Kategori'] || '', k['Kegiatan'], k['Sasaran'] || '', k['Tujuan'] || '', k['Kerjasama'] || '',
        k['Target (angka)'] === '' ? '' : k['Target (angka)'], k['Penanggung Jawab'] || hv[4], geser(k['Tgl Mulai']), geser(k['Tgl Selesai']),
        Number(k['Pagu Anggaran (Rp)']) || 0, k['Sumber Dana'] || '', k['Catatan'] || '', '', Number(k['Pagu Anggaran (Rp)']) || 0, kpS[id] || '']);
    });
    if (out.length) {
      sh.getRange(sh.getLastRow() + 1, 1, out.length, PI_HDR.length).setValues(out);
      h.getRange(hr, 10).setValue(new Date());
    }
    log_('Web: Salin program ke pengajuan', idp + ': ' + out.length + ' program oleh ' + u.email);
    return { ok: true, n: out.length, lewat: lewat };
  });
}

// Daftar program tahun berjalan untuk bidang pada pengajuan (untuk daftar centang)
function programBerjalan(idp) {
  const u = who_(); need_(u, PP_PERAN);
  const x = ppRows_(ppH_(), 10).filter(r => r.v[0] === idp)[0]; if (!x) throw new Error('Pengajuan tidak ditemukan.');
  ppBoleh_(u, x.v);
  const pm = prgMap_();
  return readTable_(SH.PROG, 'ID Kegiatan').filter(k => bidangSama_(k['Bidang'], x.v[2])).map(k => Object.assign(prgInfo_(k, pm), {
    id: k['ID Kegiatan'], kegiatan: String(k['Kegiatan']), sasaran: String(k['Sasaran'] || ''),
    pj: String(k['Penanggung Jawab'] || ''), mulai: iso_(k['Tgl Mulai']), selesai: iso_(k['Tgl Selesai']), status: String(k['Status'] || ''), pagu: Number(k['Pagu Anggaran (Rp)']) || 0
  }));
}

/* =====================================================================
 *  HAPUS RAB  &  DOKUMEN WORD RAB
 * ===================================================================== */
// Hapus satu / banyak RAB beserta rincian belanjanya.
//  - RAB belum disetujui : pengaju, PJ Bidang bidangnya, Wakasek, atau Kepsek
//  - RAB Disetujui / Dicairkan / Selesai : hanya Kepsek / Wakasek
//  - RAB yang sudah punya transaksi di Keuangan TIDAK dihapus (menjaga kas tetap konsisten)
function hapusRAB(nos) {
  const u = who_();
  nos = (nos || []).map(String).filter(Boolean).slice(0, 200);
  if (!nos.length) throw new Error('Pilih minimal satu RAB.');
  return locked_(() => {
    const h = sheet_(SH.RABH), d = sheet_(SH.RABD), hasil = { dihapus: [], ditolak: [] };
    const trx = {};
    readTable_(SH.KEU, 'Jumlah (Rp)').forEach(t => { if (t['No RAB']) trx[t['No RAB']] = 1; });
    const adm = ['kepsek', 'waka'].indexOf(u.role) >= 0;
    const kolDet = d.getRange(1, 1, d.getMaxRows(), 1).getValues();
    nos.forEach(no => {
      const row = findRow_(h, 1, no);
      if (!row) { hasil.ditolak.push({ no: no, alasan: 'tidak ditemukan' }); return; }
      const x = h.getRange(row, 1, 1, 13).getValues()[0], st = String(x[10]);
      const owner = lc_(x[6]) === u.email || (pj_(u) && bidangSama_(bidangKegiatan_(x[2]), u.bidang));
      const setuju = RAB_DISETUJUI.indexOf(st) >= 0;
      if (setuju ? !adm : !(owner || adm)) {
        hasil.ditolak.push({ no: no, alasan: setuju ? 'sudah berstatus ' + st + ' (hanya Kepala Sekolah/Wakasek yang dapat menghapus)' : 'bukan milik Anda' });
        return;
      }
      if (trx[no]) { hasil.ditolak.push({ no: no, alasan: 'sudah memiliki transaksi keuangan' }); return; }
      for (let i = 1; i < kolDet.length; i++) if (kolDet[i][0] === no) { const r = i + 1; d.getRange(r, 1, 1, 5).clearContent(); d.getRange(r, 7).clearContent(); kolDet[i][0] = ''; }
      h.getRange(row, 1, 1, 3).clearContent(); h.getRange(row, 6, 1, 2).clearContent(); h.getRange(row, 11, 1, 3).clearContent();
      hasil.dihapus.push(no);
    });
    if (hasil.dihapus.length) log_('Web: Hapus RAB', hasil.dihapus.join(', ') + ' oleh ' + u.email);
    return hasil;
  });
}

const BULAN_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
function tglId_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? (+m[3]) + ' ' + BULAN_ID[+m[2] - 1] + ' ' + m[1] : ''; }


// Identitas kop surat & logo sekolah (PNG base64, dipakai di dokumen Word RAB)
const KOP_SEKOLAH = [
  { t: 'SEKOLAH MENENGAH ATAS', s: 12, b: true, c: '#1F4E79' },
  { t: 'ISLAM TERPADU MENARA FITRAH', s: 15, b: true, c: '#1F4E79' },
  { t: 'Jl. Lintas Timur Km. 34 Komplek Pendidikan SIT Menara Fitrah Kel. Indralaya Indah, Kab. Ogan Ilir.', s: 8.5, c: '#333333' },
  { t: 'Telp. 0711-581649, Kode Pos 30662, Website: www.sit-menarafitrah.sch.id', s: 8.5, c: '#333333' }
];
const LOGO_SEKOLAH_B64 = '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';
// Dokumen Word RAB (hanya RAB yang sudah disetujui) — format resmi, tanda tangan Kepala Sekolah
function terbilang_(n) {
  n = Math.floor(Math.abs(Number(n) || 0));
  const s = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
  const f = x => {
    if (x < 12) return s[x];
    if (x < 20) return f(x - 10) + ' belas';
    if (x < 100) return f(Math.floor(x / 10)) + ' puluh' + (x % 10 ? ' ' + f(x % 10) : '');
    if (x < 200) return 'seratus' + (x > 100 ? ' ' + f(x - 100) : '');
    if (x < 1000) return f(Math.floor(x / 100)) + ' ratus' + (x % 100 ? ' ' + f(x % 100) : '');
    if (x < 2000) return 'seribu' + (x > 1000 ? ' ' + f(x - 1000) : '');
    if (x < 1e6) return f(Math.floor(x / 1000)) + ' ribu' + (x % 1000 ? ' ' + f(x % 1000) : '');
    if (x < 1e9) return f(Math.floor(x / 1e6)) + ' juta' + (x % 1e6 ? ' ' + f(x % 1e6) : '');
    if (x < 1e12) return f(Math.floor(x / 1e9)) + ' miliar' + (x % 1e9 ? ' ' + f(x % 1e9) : '');
    return f(Math.floor(x / 1e12)) + ' triliun' + (x % 1e12 ? ' ' + f(x % 1e12) : '');
  };
  const t = n === 0 ? 'nol' : f(n);
  return t.charAt(0).toUpperCase() + t.slice(1) + ' rupiah';
}

function unduhRABWord(no) {
  const u = who_();
  const r = getRAB(no), h = r.h;   // getRAB sudah memeriksa hak akses
  if (RAB_DISETUJUI.indexOf(h.status) < 0) throw new Error('Dokumen Word hanya tersedia untuk RAB yang sudah disetujui.');
  let sekolah = '', ta = '', namaKs = '', nip = '';
  try { sekolah = String(cfg_('Nama Sekolah') || ''); ta = String(cfg_('Tahun Ajaran') || ''); namaKs = String(cfg_('Kepala Sekolah') || ''); } catch (e) {}
  try { nip = String(cfg_('NIP Kepala Sekolah') || '').trim(); } catch (e) {}
  if (!namaKs) { const k = users_().filter(x => x.aktif && x.role === 'kepsek')[0]; namaKs = k ? k.nama : ''; }
  const items = r.items.map(i => ({ uraian: String(i.uraian), ket: String(i.ket || ''), volume: Number(i.volume) || 0, satuan: String(i.satuan || ''), harga: Number(i.harga) || 0 }));
  const total = items.reduce((s, i) => s + i.volume * i.harga, 0);
  const BIRU = '#1F4E79', GARIS = '#9AA8B8';

  const doc = DocumentApp.create('RAB ' + no + ' (sementara)'), id = doc.getId();
  try {
    const b = doc.getBody(), A = DocumentApp.Attribute, H = DocumentApp.HorizontalAlignment;
    b.clear();
    b.setMarginTop(48).setMarginBottom(48).setMarginLeft(56).setMarginRight(56);
    const st = {}; st[A.FONT_FAMILY] = 'Arial'; st[A.FONT_SIZE] = 10; b.setAttributes(st);
    // ambil paragraf pertama sel (atau buat bila kosong), isi teks, kembalikan paragrafnya
    const cell0 = (cell, text) => {
      const p = cell.getNumChildren() > 0 ? cell.getChild(0).asParagraph() : cell.appendParagraph('');
      p.setText(text);
      return p;
    };
    const par = (t, sz, bold, al, color) => {
      const p = b.appendParagraph(t); p.setHeading(DocumentApp.ParagraphHeading.NORMAL).setAlignment(al || H.CENTER).setSpacingBefore(0).setSpacingAfter(0);
      const x = p.editAsText(); x.setFontFamily('Arial').setFontSize(sz).setBold(!!bold).setItalic(false).setForegroundColor(color || '#000000');
      return p;
    };
    // ---- kop surat: logo + identitas sekolah ----
    const kop = b.appendTable([['', '']]); kop.setBorderWidth(0);
    const cl = kop.getRow(0).getCell(0), cr = kop.getRow(0).getCell(1), VA = DocumentApp.VerticalAlignment.CENTER;
    cl.setWidth(84).setVerticalAlignment(VA).setPaddingLeft(0); cr.setWidth(402).setVerticalAlignment(VA);
    // Logo: coba beberapa cara sisip gambar; bila semua gagal, dokumen tetap dibuat dan pesan galat dikembalikan ke pengguna
    let peringatan = '';
    const blobLogo = () => Utilities.newBlob(Utilities.base64Decode(LOGO_SEKOLAH_B64), 'image/png', 'logo.png');
    const caraLogo = [
      () => { const pl = cell0(cl, ''); pl.setAlignment(H.LEFT); pl.appendInlineImage(blobLogo()).setWidth(74).setHeight(74); },
      () => { cl.clear(); const im = cl.appendImage(blobLogo()); im.setWidth(74).setHeight(74); },
      () => {   // lewat berkas sementara di Drive
        const tmp = DriveApp.createFile(blobLogo().setName('logo_tmp.png'));
        try { cl.clear(); const im = cl.appendImage(tmp.getBlob()); im.setWidth(74).setHeight(74); } finally { try { tmp.setTrashed(true); } catch (x) {} }
      }
    ];
    const galat = [];
    for (let k = 0; k < caraLogo.length; k++) {
      try { caraLogo[k](); galat.length = 0; break; } catch (e) { galat.push('cara ' + (k + 1) + ': ' + String(e && e.message || e)); }
    }
    if (galat.length) { peringatan = 'Logo gagal disisipkan ke dokumen (' + galat.join(' | ') + ')'; log_('ERROR logo RAB', peringatan); }
    KOP_SEKOLAH.forEach((l, i) => {
      const pr = i === 0 ? cell0(cr, l.t) : cr.appendParagraph(l.t);
      pr.setAlignment(H.CENTER).setSpacingBefore(0).setSpacingAfter(i < 2 ? 0 : 1);
      pr.editAsText().setFontFamily('Arial').setFontSize(l.s).setBold(!!l.b).setItalic(false).setForegroundColor(l.c || '#000000');
    });
    b.appendHorizontalRule();
    par('RENCANA ANGGARAN BIAYA (RAB)', 13, true, H.CENTER).setSpacingBefore(6);
    par(ta ? 'Tahun Ajaran ' + ta : ' ', 10, false, H.CENTER, '#4A5666').setSpacingAfter(4);
    // ---- identitas ----
    const info = b.appendTable([['Nomor RAB', ': ' + h.no], ['Tanggal', ': ' + tglId_(h.tgl)], ['Kegiatan', ': ' + h.kegiatan], ['Bidang', ': ' + h.bidang], ['Pengaju', ': ' + h.pengaju]]);
    info.setBorderWidth(0);
    for (let i = 0; i < info.getNumRows(); i++) {
      const c0 = info.getRow(i).getCell(0), c1 = info.getRow(i).getCell(1);
      c0.setWidth(95).setPaddingTop(2).setPaddingBottom(2); c1.setWidth(391).setPaddingTop(2).setPaddingBottom(2);
      c0.editAsText().setFontFamily('Arial').setFontSize(10).setBold(true); c1.editAsText().setFontFamily('Arial').setFontSize(10).setBold(false);
    }
    par(' ', 6, false).setSpacingAfter(2);
    // ---- tabel rincian ----
    const rows = [['No', 'Uraian Belanja', 'Volume', 'Satuan', 'Harga Satuan (Rp)', 'Jumlah (Rp)']];
    items.forEach((i, n) => rows.push([String(n + 1), i.uraian + (i.ket ? '\n' + i.ket : ''), String(i.volume), i.satuan, rp_(i.harga), rp_(i.volume * i.harga)]));
    rows.push(['', 'TOTAL ANGGARAN', '', '', '', rp_(total)]);
    const t = b.appendTable(rows), last = t.getNumRows() - 1, W = [28, 188, 46, 52, 82, 90];
    t.setBorderColor(GARIS).setBorderWidth(0.75);
    for (let i = 0; i <= last; i++) for (let c = 0; c < 6; c++) {
      const cell = t.getRow(i).getCell(c), tx = cell.editAsText(), pg = cell.getChild(0).asParagraph();
      cell.setWidth(W[c]).setPaddingTop(4).setPaddingBottom(4).setPaddingLeft(5).setPaddingRight(5);
      tx.setFontFamily('Arial').setFontSize(9.5).setBold(i === 0 || i === last).setForegroundColor(i === 0 ? '#FFFFFF' : '#000000');
      cell.setBackgroundColor(i === 0 ? BIRU : i === last ? '#DDE7F2' : (i % 2 === 0 ? '#F3F6FA' : '#FFFFFF'));
      pg.setAlignment(i === 0 ? H.CENTER : (c === 0 || c === 3) ? H.CENTER : (c >= 4 || c === 2) ? H.RIGHT : H.LEFT);
      if (i > 0 && i < last && c === 1 && items[i - 1].ket) {   // keterangan: baris kedua, kecil & abu-abu
        const s0 = items[i - 1].uraian.length;
        tx.setFontSize(s0 + 1, tx.getText().length - 1, 8.5).setForegroundColor(s0 + 1, tx.getText().length - 1, '#5A6675').setItalic(s0 + 1, tx.getText().length - 1, true).setBold(s0 + 1, tx.getText().length - 1, false);
      }
    }
    par(' ', 6, false).setSpacingAfter(2);
    // ---- terbilang ----
    const tb = par('Terbilang: ' + terbilang_(total), 10, false, H.LEFT); tb.editAsText().setItalic(true).setBold(0, 9, true).setItalic(0, 9, false);
    if (h.catatan) par('Catatan: ' + h.catatan, 9, false, H.LEFT, '#4A5666').setSpacingBefore(4);
    par(' ', 10, false).setSpacingAfter(8);
    // ---- tanda tangan: Kepala Sekolah ----
    const ttd = b.appendTable([['', '']]);
    ttd.setBorderWidth(0);
    const kiri = ttd.getRow(0).getCell(0), kanan = ttd.getRow(0).getCell(1);
    kiri.setWidth(266); kanan.setWidth(220);
    const garis = (cell, lines) => {
      lines.forEach((l, i) => {
        const p = i === 0 ? cell0(cell, l.t) : cell.appendParagraph(l.t);
        p.setAlignment(H.CENTER).setSpacingBefore(0).setSpacingAfter(0);
        p.editAsText().setFontFamily('Arial').setFontSize(10).setBold(!!l.b).setUnderline(!!l.u);
      });
    };
    garis(kanan, [{ t: '.........................., ......................... 20....' }, { t: 'Menyetujui,' }, { t: 'Kepala Sekolah' }, { t: ' ' }, { t: ' ' }, { t: ' ' }, { t: ' ' },
      { t: namaKs || '..............................', b: true, u: !!namaKs }].concat(nip ? [{ t: 'NIP. ' + nip }] : []));
    garis(kiri, [{ t: ' ' }]);
    // ---- footer ----
    const ft = doc.addFooter().appendParagraph('RAB ' + h.no + '  •  ' + (sekolah || 'Program Kerja Sekolah') + '  •  Dicetak ' + tglId_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')));
    ft.setAlignment(H.CENTER).editAsText().setFontFamily('Arial').setFontSize(8).setForegroundColor('#7A8594');
    doc.saveAndClose();
    const resp = UrlFetchApp.fetch('https://docs.google.com/document/d/' + id + '/export?format=docx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Gagal membuat dokumen Word (kode ' + resp.getResponseCode() + ').');
    log_('Web: Unduh RAB Word', no + ' oleh ' + u.email);
    return { name: 'RAB_' + no + '.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', data: Utilities.base64Encode(resp.getBlob().getBytes()), warn: peringatan };
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  }
}

/* =====================================================================
 *  UNDUH PROGRAM KERJA (EXCEL) — filter periode ajaran, bidang, jenis program (kategori)
 *  Berkas dibuat sebagai Google Sheet sementara lalu diekspor ke .xlsx dan dihapus.
 *  Kolom pagu/realisasi hanya ikut bila pengguna berhak melihat angka keuangan.
 * ===================================================================== */
function unduhProgramExcel(p) {
  const u = who_(); p = p || {};
  const fin = !noFin_(u), NOKAT = 'Belum dikategorikan';
  const ref = getBootstrap().ref, kats = JENIS_PROGRAM;
  let bulan = 7;
  try { const d = new Date(cfg_('Tanggal Mulai Tahun Ajaran')); if (!isNaN(d)) bulan = d.getMonth() + 1; } catch (e) {}
  const katOf = k => kats.indexOf(k.kategori) >= 0 ? k.kategori : NOKAT;
  const taOf = k => { if (!k.mulai) return ''; const y = +k.mulai.slice(0, 4), m = +k.mulai.slice(5, 7); return m >= bulan ? y + '/' + (y + 1) : (y - 1) + '/' + y; };
  const bidFilter = pj_(u) ? u.bidang : String(p.bidang || '');
  const list = listKegiatan().filter(k => (!p.ta || taOf(k) === p.ta) && (!bidFilter || bidangSama_(k.bidang, bidFilter)) && (!p.kategori || katOf(k) === p.kategori) && (!p.prioritas || k.prioritas === p.prioritas));
  if (!list.length) throw new Error('Tidak ada program yang cocok dengan filter yang dipilih.');

  const TAG = /\s*\[\[POLA:(Harian|Mingguan|Bulanan|Tahunan)\|FREK:(\d+)(?:\|BLN:([\d,]*))?(?:\|PKN:([\d,]*))?(?:\|HR:([\d,]*))?(?:\|TGL:([\d,-]*))?\]\]\s*/;
  const tj = {}, teks = k => tj[k.id] || (tj[k.id] = teksJadwal_(k));
  const cat = k => String(k.catatan || '').replace(TAG, '').trim();
  let sekolah = ''; try { sekolah = String(cfg_('Nama Sekolah') || ''); } catch (e) {}

  const cols = [
    { h: 'No', w: 38, al: 'center', v: (k, i) => i },
    { h: 'ID', w: 66, al: 'center', v: k => k.id },
    { h: 'Kegiatan', w: 270, v: k => k.kegiatan },
    { h: 'Jenis', w: 90, al: 'center', v: k => katOf(k) },
    { h: 'Sasaran', w: 130, v: k => k.sasaran || '' },
    { h: 'Tujuan', w: 230, v: k => k.tujuan || '' },
    { h: 'Kerja Sama', w: 120, v: k => k.kerjasama || '' },
    { h: 'Target', w: 62, al: 'right', fmt: '#,##0', v: k => k.target === '' || k.target == null ? '' : k.target },
    { h: 'Penanggung Jawab', w: 135, v: k => k.pj || '' },
    { h: 'Tgl Mulai', w: 88, al: 'center', fmt: 'dd/mm/yyyy', v: k => date_(k.mulai) },
    { h: 'Tgl Selesai', w: 88, al: 'center', fmt: 'dd/mm/yyyy', v: k => date_(k.selesai) },
    { h: 'Pola', w: 100, al: 'center', v: k => teks(k).pola },
    { h: 'Jadwal Pelaksanaan', w: 260, v: k => teks(k).jadwal }
  ];
  if (fin) cols.push({ h: 'Pagu (Rp)', w: 115, al: 'right', fmt: '#,##0', money: 1, v: k => Number(k.pagu) || 0 },
                      { h: 'Realisasi (Rp)', w: 115, al: 'right', fmt: '#,##0', money: 1, v: k => Number(k.realisasi) || 0 });
  cols.push({ h: 'Sumber Dana', w: 105, v: k => k.sumber || '' }, { h: 'Status', w: 95, al: 'center', v: k => k.status || '' }, { h: 'Catatan', w: 210, v: k => cat(k) });
  const n = cols.length, iLab = 3, moneyCols = cols.map((c, i) => c.money ? i : -1).filter(i => i >= 0);
  const kol = i => { let s = '', x = i + 1; while (x > 0) { const m = (x - 1) % 26; s = String.fromCharCode(65 + m) + s; x = Math.floor((x - 1) / 26); } return s; };

  const grid = [], meta = [];
  const put = (type, vals) => { const r = new Array(n).fill(''); (vals || []).forEach((v, i) => { r[i] = v; }); grid.push(r); meta.push(type); return grid.length; };
  const ket = [p.ta ? 'Periode ajaran: ' + p.ta : 'Semua periode ajaran', bidFilter ? 'Bidang: ' + bidFilter : 'Semua bidang', p.kategori ? 'Jenis: ' + p.kategori : 'Semua jenis', p.prioritas ? 'Prioritas: ' + p.prioritas : ''].filter(Boolean).join('   •   ');
  put('t1', [sekolah.toUpperCase() || 'PROGRAM KERJA SEKOLAH']);
  put('t2', ['DAFTAR PROGRAM KERJA' + (p.ta ? ' TAHUN AJARAN ' + p.ta : '')]);
  put('t3', [ket]);
  const nProg = list.map(k => k.idProgram || '').filter((x, i, a) => a.indexOf(x) === i).length;
  put('t4', ['Dicetak: ' + tglId_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')) + '  •  oleh ' + u.nama + '  •  ' + nProg + ' program, ' + list.length + ' kegiatan']);
  put('sp');
  const hdr = put('hdr', cols.map(c => c.h));
  const bids = ref.bidang.concat(list.map(k => k.bidang)).filter((b, i, a) => b && a.indexOf(b) === i && list.some(k => k.bidang === b));
  const forms = [], subRows = [];
  const urutJ = k => kats.indexOf(katOf(k)) < 0 ? 99 : kats.indexOf(katOf(k));
  bids.forEach(b => {
    const isi = list.filter(k => k.bidang === b);
    const progs = isi.map(k => k.idProgram || '').filter((x, i, a) => a.indexOf(x) === i).map(id => isi.filter(k => (k.idProgram || '') === id))
      .sort((x, y) => (!x[0].idProgram) - (!y[0].idProgram) || (x[0].prioritas === 'Tinggi' ? 0 : 1) - (y[0].prioritas === 'Tinggi' ? 0 : 1) || urutJ(x[0]) - urutJ(y[0]) || String(x[0].program).localeCompare(String(y[0].program)));
    put('band', [b.toUpperCase() + '   (' + progs.length + ' program, ' + isi.length + ' kegiatan)']);
    const first = grid.length + 1;
    let no = 0;
    progs.forEach(g => {
      const h = g[0];
      put('prog', [h.idProgram ? h.idProgram + '  ' + h.program + '   •   ' + katOf(h) + (h.prioritas === 'Tinggi' ? '   •   PRIORITAS TINGGI' : '') + '   (' + g.length + ' kegiatan)' : 'Belum ada program induk   (' + g.length + ' kegiatan)']);
      g.sort((x, y) => (x.mulai > y.mulai ? 1 : x.mulai < y.mulai ? -1 : 0)).forEach(k => { no++; put('row' + (no % 2), cols.map(c => c.v(k, no))); });
    });
    const sr = put('sub', []); grid[sr - 1][iLab] = 'Subtotal ' + b + (fin ? '' : ': ' + isi.length + ' kegiatan'); subRows.push(sr);
    moneyCols.forEach(c => forms.push([sr, c + 1, '=SUM(' + kol(c) + first + ':' + kol(c) + (sr - 1) + ')']));
  });
  const tr = put('tot', []); grid[tr - 1][iLab] = 'TOTAL KESELURUHAN' + (fin ? '' : ': ' + list.length + ' kegiatan');
  moneyCols.forEach(c => forms.push([tr, c + 1, '=' + subRows.map(r => kol(c) + r).join('+')]));
  const R = grid.length;

  const ss = SpreadsheetApp.create('Program Kerja (sementara)'), id = ss.getId();
  try {
    const sh = ss.getSheets()[0]; sh.setName('Program Kerja'); sh.setHiddenGridlines(true); sh.setTabColor('#1F4E79');
    if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
    const all = sh.getRange(1, 1, R, n);
    all.setValues(grid).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('top').setFontColor('#1B2533');
    forms.forEach(f => sh.getRange(f[0], f[1]).setFormula(f[2]));
    cols.forEach((c, i) => {
      sh.setColumnWidth(i + 1, c.w);
      const rg = sh.getRange(hdr + 1, i + 1, R - hdr, 1);
      rg.setHorizontalAlignment(c.al || 'left'); if (c.fmt) rg.setNumberFormat(c.fmt); rg.setWrap(true);
    });
    const bg = [], fc = [], fw = [];
    for (let r = 0; r < R; r++) {
      const t = meta[r];
      const [b, f, w] = t === 'hdr' ? ['#1F4E79', '#FFFFFF', 'bold'] : t === 'band' ? ['#DDE7F2', '#1F4E79', 'bold'] : t === 'sub' ? ['#EEF2F7', '#1B2533', 'bold']
        : t === 'tot' ? ['#1F4E79', '#FFFFFF', 'bold'] : t === 'prog' ? ['#F2F5F9', '#2F6FAE', 'bold'] : t === 'row1' ? ['#F7F9FC', '#1B2533', 'normal'] : ['#FFFFFF', '#1B2533', 'normal'];
      bg.push(new Array(n).fill(b)); fc.push(new Array(n).fill(f)); fw.push(new Array(n).fill(w));
    }
    all.setBackgrounds(bg).setFontColors(fc).setFontWeights(fw);
    for (let r = 1; r <= R; r++) {
      const t = meta[r - 1];
      if (t === 'band' || t === 'prog' || t === 't1' || t === 't2' || t === 't3' || t === 't4') { sh.getRange(r, 1, 1, n).merge().setHorizontalAlignment('left'); }
      if (t === 'sub' || t === 'tot') sh.getRange(r, iLab + 1).setHorizontalAlignment('left');
    }
    sh.getRange(1, 1).setFontSize(15).setFontWeight('bold').setFontColor('#1F4E79');
    sh.getRange(2, 1).setFontSize(12).setFontWeight('bold');
    sh.getRange(3, 1, 2, 1).setFontSize(9).setFontColor('#5A6675').setFontStyle('italic');
    sh.setRowHeight(hdr, 34); sh.getRange(hdr, 1, 1, n).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.getRange(hdr, 1, R - hdr + 1, n).setBorder(true, true, true, true, true, true, '#B8C4D2', SpreadsheetApp.BorderStyle.SOLID);
    sh.setFrozenRows(hdr);

    // ---- sheet 2: rekap bidang x jenis program ----
    const kk = kats.concat([NOKAT]).filter(c => list.some(k => katOf(k) === c));
    const sh2 = ss.insertSheet('Rekap'); sh2.setHiddenGridlines(true); sh2.setTabColor('#2F6FAE');
    const hd2 = ['Bidang', 'Jumlah Program', 'Program Prioritas Tinggi'].concat(kk.map(c => 'Kegiatan ' + c), ['Jumlah Kegiatan'], fin ? ['Total Pagu (Rp)', 'Total Realisasi (Rp)'] : []);
    const g2 = [hd2.slice()];
    const progOf = isi => isi.filter((k, i, a) => k.idProgram && a.findIndex(x => x.idProgram === k.idProgram) === i);
    bids.forEach(b => { const isi = list.filter(k => k.bidang === b), pg = progOf(isi); g2.push([b, pg.length, pg.filter(k => k.prioritas === 'Tinggi').length || ''].concat(kk.map(c => isi.filter(k => katOf(k) === c).length || ''), [isi.length], fin ? [isi.reduce((s, k) => s + (Number(k.pagu) || 0), 0), isi.reduce((s, k) => s + (Number(k.realisasi) || 0), 0)] : [])); });
    const m2 = hd2.length, akhir2 = g2.length + 3;   // tabel mulai di baris 4 (judul kolom), data baris 5..akhir2
    g2.push(['TOTAL'].concat(hd2.slice(1).map((_, i) => '=SUM(' + kol(i + 1) + '5:' + kol(i + 1) + akhir2 + ')')));
    sh2.getRange(1, 1, 1, m2).merge().setValue('REKAP PROGRAM KERJA' + (p.ta ? ' TAHUN AJARAN ' + p.ta : '')).setFontSize(13).setFontWeight('bold').setFontColor('#1F4E79').setFontFamily('Arial');
    sh2.getRange(2, 1, 1, m2).merge().setValue(ket).setFontSize(9).setFontStyle('italic').setFontColor('#5A6675').setFontFamily('Arial');
    const t2 = sh2.getRange(4, 1, g2.length, m2);
    t2.setValues(g2).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setBorder(true, true, true, true, true, true, '#B8C4D2', SpreadsheetApp.BorderStyle.SOLID);
    sh2.getRange(4, 1, 1, m2).setBackground('#1F4E79').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
    sh2.getRange(4 + g2.length - 1, 1, 1, m2).setBackground('#DDE7F2').setFontWeight('bold');
    sh2.getRange(5, 2, g2.length - 1, m2 - 1).setHorizontalAlignment('right').setNumberFormat('#,##0');
    sh2.setColumnWidth(1, 220); for (let c = 2; c <= m2; c++) sh2.setColumnWidth(c, 125);
    sh2.setRowHeight(4, 38);
    SpreadsheetApp.flush();
    const resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Gagal membuat berkas Excel (kode ' + resp.getResponseCode() + ').');
    const nama = 'Program_Kerja' + (p.ta ? '_' + String(p.ta).replace(/[^\w-]+/g, '-') : '') + (bidFilter ? '_' + bidFilter.replace(/[^\w-]+/g, '-') : '') + '.xlsx';
    log_('Web: Unduh program Excel', list.length + ' program (' + (p.ta || 'semua TA') + ' / ' + (bidFilter || 'semua bidang') + ' / ' + (p.kategori || 'semua jenis') + ') oleh ' + u.email);
    return { name: nama, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', data: Utilities.base64Encode(resp.getBlob().getBytes()), n: list.length };
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  }
}

/* =====================================================================
 *  HAPUS LAPORAN / EVALUASI / TRANSAKSI KEUANGAN  (hanya Kepala Sekolah)
 *  Baris dikosongkan (kolom rumus dibiarkan), sama seperti hapusKegiatan/hapusRAB.
 *  Berkas foto/bukti di Drive TIDAK ikut dihapus.
 * ===================================================================== */
function hapusDaftar_(u, ids, shName, kolom, label) {
  need_(u, ['kepsek']);
  ids = (ids || []).map(String).filter(Boolean).slice(0, 200);
  if (!ids.length) throw new Error('Pilih minimal satu data.');
  return locked_(() => {
    const sh = sheet_(shName), hasil = { dihapus: [], ditolak: [] };
    ids.forEach(id => {
      const row = findRow_(sh, 1, id);
      if (!row) { hasil.ditolak.push({ id: id, alasan: 'tidak ditemukan' }); return; }
      kolom.forEach(k => sh.getRange(row, k[0], 1, k[1]).clearContent());
      hasil.dihapus.push(id);
    });
    if (hasil.dihapus.length) log_('Web: Hapus ' + label, hasil.dihapus.join(', ') + ' oleh ' + u.email);
    return hasil;
  });
}
function hapusLaporan(ids)   { const u = who_(); need_(u, ['kepsek']); const kd = lapKolDana_(); return hapusDaftar_(u, ids, SH.LAP, [[1, 2], [4, 8], [13, 1], [kd[0], 1], [kd[1], 1]], 'laporan'); }
function hapusEvaluasi(ids)  { const K = evKol_(); return hapusDaftar_(who_(), ids, SH.EVAL, [[1, 3], [6, 1], [9, 4]].concat(EV_KOLOM_.map(n => [K[n], 1])), 'evaluasi'); }
function hapusTransaksi(ids) { return hapusDaftar_(who_(), ids, SH.KEU,  [[1, 3], [6, 7]], 'transaksi'); }

/* =====================================================================
 *  REKAP DANA: DICAIRKAN vs DIGUNAKAN (terintegrasi Laporan Kegiatan, RAB, Keuangan, input manual)
 *  Sumber otomatis (dipakai bila kegiatan BELUM punya angka dana di laporan):
 *    Dicairkan = total RAB berstatus "Dicairkan" / "Selesai"  + input manual "Dicairkan"
 *    Digunakan = transaksi "Pengeluaran" di sheet Keuangan     + input manual "Digunakan"
 *  Bila Laporan Kegiatan memuat angka dana (kolom tidak kosong), ANGKA LAPORAN MENGGANTIKAN
 *  sumber otomatis itu (tidak dijumlahkan) — dihitung terpisah untuk dicairkan dan digunakan.
 *  Beberapa laporan pada satu kegiatan dijumlahkan.
 *  Disetujui = RAB yang sudah disetujui tetapi belum dicairkan (informasi saja).
 *  Input manual (hanya Kepala Sekolah) disimpan di sheet Dana_Manual (dibuat otomatis).
 * ===================================================================== */
const DM_SHEET = 'Dana_Manual';
const DM_HDR = ['ID Dana', 'Tanggal', 'ID Kegiatan', 'Jenis', 'Jumlah (Rp)', 'Keterangan', 'Dicatat Oleh'];
const dmS_ = () => ppSheet_(DM_SHEET, DM_HDR, [85, 100, 95, 100, 130, 300, 160], [[2, 1, 'dd/mm/yyyy'], [5, 1, '#,##0']]);

function danaPerKegiatan_() {
  const tot = totalPerRAB_(), cairRab = {}, setuju = {}, pakaiKeu = {}, pakaiRab = {};
  readTable_(SH.RABH, 'No RAB').forEach(r => {
    const k = r['ID Kegiatan']; if (!k) return;
    const t = tot[r['No RAB']] || 0, st = r['Status'];
    if (st === 'Dicairkan' || st === 'Selesai') cairRab[k] = (cairRab[k] || 0) + t;
    else if (st === 'Disetujui') setuju[k] = (setuju[k] || 0) + t;
  });
  readTable_(SH.KEU, 'Jumlah (Rp)').forEach(t => {
    if (t['Jenis'] !== 'Pengeluaran') return;
    const j = Number(t['Jumlah (Rp)']) || 0;
    if (t['ID Kegiatan']) pakaiKeu[t['ID Kegiatan']] = (pakaiKeu[t['ID Kegiatan']] || 0) + j;
    if (t['No RAB']) pakaiRab[t['No RAB']] = (pakaiRab[t['No RAB']] || 0) + j;
  });
  const man = { cair: {}, pakai: {} }, lap = { cair: {}, pakai: {}, adaC: {}, adaP: {} };
  ppRows_(dmS_(), DM_HDR.length).forEach(x => {
    const k = String(x.v[2]), j = Number(x.v[4]) || 0; if (!k || !j) return;
    const m = x.v[3] === 'Dicairkan' ? man.cair : x.v[3] === 'Digunakan' ? man.pakai : null;
    if (m) m[k] = (m[k] || 0) + j;
  });
  readTable_(SH.LAP, 'ID Kegiatan').forEach(l => {
    const k = l['ID Kegiatan']; if (!k) return;
    const c = blankNull_(l[LAP_DANA[0]]), p = blankNull_(l[LAP_DANA[1]]);
    if (c !== null) { lap.adaC[k] = 1; lap.cair[k] = (lap.cair[k] || 0) + c; }
    if (p !== null) { lap.adaP[k] = 1; lap.pakai[k] = (lap.pakai[k] || 0) + p; }
  });
  const ids = {}, cair = {}, pakai = {}, cairAuto = {}, pakaiAuto = {};
  [cairRab, pakaiKeu, man.cair, man.pakai, lap.cair, lap.pakai].forEach(o => Object.keys(o).forEach(k => { ids[k] = 1; }));
  Object.keys(ids).forEach(k => {
    cairAuto[k] = (cairRab[k] || 0) + (man.cair[k] || 0);
    pakaiAuto[k] = (pakaiKeu[k] || 0) + (man.pakai[k] || 0);
    cair[k] = lap.adaC[k] ? (lap.cair[k] || 0) : cairAuto[k];       // angka laporan menggantikan
    pakai[k] = lap.adaP[k] ? (lap.pakai[k] || 0) : pakaiAuto[k];
  });
  return { cair: cair, setuju: setuju, pakai: pakai, pakaiRab: pakaiRab, tot: tot, cairAuto: cairAuto, pakaiAuto: pakaiAuto, lapC: lap.adaC, lapP: lap.adaP, man: man };
}

function rekapDana() {
  const u = who_(); need_(u, ['kepsek', 'waka', 'bendahara']);
  const d = danaPerKegiatan_(), lap = {};
  readTable_(SH.LAP, 'ID Kegiatan').forEach(l => { const k = l['ID Kegiatan']; if (k) lap[k] = (lap[k] || 0) + 1; });
  const pm = prgMap_();
  const keg = readTable_(SH.PROG, 'ID Kegiatan').map(k => {
    const id = k['ID Kegiatan'], cair = d.cair[id] || 0, pakai = d.pakai[id] || 0;
    return { id: id, bidang: k['Bidang'], kategori: prgInfo_(k, pm).kategori, program: prgInfo_(k, pm).program, kegiatan: k['Kegiatan'], status: k['Status'], mulai: iso_(k['Tgl Mulai']),
      pagu: Number(k['Pagu Anggaran (Rp)']) || 0, setuju: d.setuju[id] || 0, cair: cair, pakai: pakai, laporan: lap[id] || 0,
      cairAuto: d.cairAuto[id] || 0, pakaiAuto: d.pakaiAuto[id] || 0, lapC: !!d.lapC[id], lapP: !!d.lapP[id],
      manC: (d.man.cair[id] || 0) > 0, manP: (d.man.pakai[id] || 0) > 0 };
  });
  const rab = readTable_(SH.RABH, 'No RAB').filter(r => RAB_DISETUJUI.indexOf(r['Status']) >= 0).map(r => ({
    no: r['No RAB'], idKeg: r['ID Kegiatan'], status: r['Status'], tgl: iso_(r['Tanggal']), total: d.tot[r['No RAB']] || 0, pakai: d.pakaiRab[r['No RAB']] || 0
  }));
  const man = ppRows_(dmS_(), DM_HDR.length).map(x => ({
    id: String(x.v[0]), tgl: iso_(x.v[1]), idKeg: String(x.v[2]), jenis: String(x.v[3]), jumlah: Number(x.v[4]) || 0, ket: String(x.v[5]), oleh: String(x.v[6])
  }));
  return { keg: keg, rab: rab, man: man };
}

/* ---------- input dana manual (hanya Kepala Sekolah) ---------- */
function saveDanaManual(p) {
  const u = who_(); need_(u, ['kepsek']);
  req_(p.idKegiatan, 'Pilih kegiatan.'); req_(p.tanggal, 'Tanggal wajib diisi.');
  if (['Dicairkan', 'Digunakan'].indexOf(p.jenis) < 0) throw new Error('Jenis dana tidak valid.');
  const jumlah = Number(p.jumlah);
  if (!(jumlah > 0)) throw new Error('Jumlah harus lebih dari 0.');
  if (!readTable_(SH.PROG, 'ID Kegiatan').some(k => k['ID Kegiatan'] === p.idKegiatan)) throw new Error('Kegiatan tidak ditemukan.');
  const d = danaPerKegiatan_();
  if ((p.jenis === 'Dicairkan' ? d.lapC : d.lapP)[p.idKegiatan]) {
    throw new Error('Kegiatan ini sudah punya laporan dengan angka dana ' + p.jenis.toLowerCase() + '. Rekap Dana memakai angka laporan; input manual tidak berlaku. Ubah lewat Laporan Kegiatan (hapus lalu isi ulang laporannya).');
  }
  return locked_(() => {
    const sh = dmS_(), id = ppNid_(sh, 'DM-', 4), r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, DM_HDR.length).setValues([[id, date_(p.tanggal), p.idKegiatan, p.jenis, jumlah, p.ket || '', u.nama]]);
    log_('Web: Dana manual', id + ' ' + p.idKegiatan + ' ' + p.jenis + ' Rp ' + rp_(jumlah) + ' oleh ' + u.email);
    return { ok: true, id: id };
  });
}
function hapusDanaManual(ids) { const u = who_(); need_(u, ['kepsek']); dmS_(); return hapusDaftar_(u, ids, DM_SHEET, [[1, DM_HDR.length]], 'dana manual'); }

/* =====================================================================
 *  PROGRAM INDUK  (struktur: Bidang → Program Induk → Kegiatan)
 *  - Sheet "Program_Induk" (dibuat otomatis) menyimpan daftar program.
 *  - Program_Tahunan mendapat kolom "ID Program" (ditambahkan di kolom kosong
 *    pertama setelah header terakhir, kolom yang sudah ada tidak digeser).
 *  - JENIS dan PRIORITAS ditetapkan per program. Kolom "Kategori" kegiatan
 *    selalu diisi ulang dengan Jenis program induknya (rekap lama tetap jalan).
 *  - Status "Ditangguhkan" hanya di kolom Status, bukan kategori.
 * ===================================================================== */
const SH_PRG = 'Program_Induk';
const PRG_HDR = ['ID Program', 'Bidang', 'Nama Program', 'Jenis', 'Prioritas', 'Tujuan / Indikator', 'Dibuat', 'Update Terakhir'];
const JENIS_PROGRAM = ['Unggulan', 'Reguler', 'Pengadaan', 'Tata Kelola'];
const PRIORITAS_PROGRAM = ['Tinggi', 'Normal'];
const BATAS_PRIORITAS = 0.35;   // anjuran: maksimal 35% program per bidang berprioritas Tinggi
const prgS_ = () => ppSheet_(SH_PRG, PRG_HDR, [95, 170, 320, 110, 90, 360, 130, 130], [[7, 2, 'dd/mm/yyyy hh:mm']]);
function prgObj_(v) {
  return { id: String(v[0]), bidang: String(v[1]), nama: String(v[2]), jenis: String(v[3]), prioritas: String(v[4] || 'Normal'), tujuan: String(v[5] || '') };
}
function prgMap_() {
  const m = {}; ppRows_(prgS_(), PRG_HDR.length).forEach(x => { m[x.v[0]] = prgObj_(x.v); });
  Object.defineProperty(m, '_keg', { value: kegPrg_(), enumerable: false });
  return m;
}
// ID Kegiatan → ID Program, dibaca langsung dari sheet (tidak bergantung pada readTable_)
function kegPrg_() {
  const pk = progKol_(), n = pk.sh.getLastRow(), o = {};
  if (n < 2) return o;
  const a = pk.sh.getRange(2, 1, n - 1, 1).getValues(), b = pk.sh.getRange(2, pk.col, n - 1, 1).getValues();
  a.forEach((r, i) => { if (r[0] !== '' && b[i][0] !== '') o[r[0]] = String(b[i][0]); });
  return o;
}
// info program untuk satu baris kegiatan (readTable_)
function prgInfo_(k, pm) {
  const g = pm[pm._keg[k['ID Kegiatan']] || k['ID Program']];
  return { idProgram: g ? g.id : '', program: g ? g.nama : '', prioritas: g ? g.prioritas : '', kategori: g ? g.jenis : String(k['Kategori'] || '') };
}
// Kolom "ID Program" di Program_Tahunan: dicari menurut judul, dibuat bila belum ada
function progKol_() {
  const sh = sheet_(SH.PROG), lastC = Math.max(sh.getLastColumn(), 15);
  const hdr = sh.getRange(1, 1, 1, lastC).getValues()[0].map(h => String(h).trim());
  let col = hdr.indexOf('ID Program') + 1;
  if (!col) {
    col = lastC + 1;
    if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
    sh.getRange(1, 1).copyTo(sh.getRange(1, col), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(1, col).setValue('ID Program'); sh.setColumnWidth(col, 95);
  }
  return { sh: sh, col: col };
}

function listProgramInduk() {
  const u = who_(), fin = !noFin_(u), agg = {}, kp = kegPrg_();
  readTable_(SH.PROG, 'ID Kegiatan').forEach(k => {
    const p = kp[k['ID Kegiatan']]; if (!p) return;
    const a = agg[p] = agg[p] || { n: 0, pagu: 0 }; a.n++; a.pagu += Number(k['Pagu Anggaran (Rp)']) || 0;
  });
  return ppRows_(prgS_(), PRG_HDR.length).map(x => prgObj_(x.v)).filter(p => !pj_(u) || bidangSama_(p.bidang, u.bidang))
    .map(p => Object.assign(p, { n: (agg[p.id] || {}).n || 0, pagu: fin ? ((agg[p.id] || {}).pagu || 0) : null }));
}

// Tambah / ubah program induk. Kepsek & Wakasek: semua bidang; PJ Bidang: bidangnya sendiri.
// Mengubah bidang atau jenis ikut memperbarui semua kegiatan di dalam program tersebut.
function saveProgramInduk(p) {
  const u = who_(); need_(u, ['kepsek', 'waka', 'pj']);
  req_(p.nama, 'Nama program wajib diisi.');
  const bid = pj_(u) ? (cocokBidang_(u.bidang) || u.bidang) : cocokBidang_(p.bidang);
  if (!bid) throw new Error('Pilih bidang.');
  if (JENIS_PROGRAM.indexOf(p.jenis) < 0) throw new Error('Pilih jenis program: ' + JENIS_PROGRAM.join(', ') + '.');
  const pri = PRIORITAS_PROGRAM.indexOf(p.prioritas) >= 0 ? p.prioritas : 'Normal';
  const nama = String(p.nama).trim();
  return locked_(() => {
    const sh = prgS_(), rows = ppRows_(sh, PRG_HDR.length);
    if (rows.some(x => x.v[0] !== p.id && bidangSama_(x.v[1], bid) && lc_(x.v[2]) === lc_(nama))) throw new Error('Program "' + nama + '" sudah ada di bidang ' + bid + '.');
    let id = p.id, row;
    if (id) {
      const x = rows.filter(r => r.v[0] === id)[0]; if (!x) throw new Error('Program induk tidak ditemukan.');
      if (pj_(u) && !bidangSama_(x.v[1], u.bidang)) throw new Error('Program ini bukan milik bidang Anda.');
      row = x.row;
      sh.getRange(row, 2, 1, 5).setValues([[bid, nama, p.jenis, pri, p.tujuan || '']]);
      sh.getRange(row, 8).setValue(new Date());
      // sinkronkan bidang & jenis ke kegiatan anggota
      const pk = progKol_(), ps = pk.sh, n = ps.getLastRow();
      if (n >= 2) {
        const v = ps.getRange(2, 1, n - 1, pk.col).getValues();
        v.forEach((r, i) => { if (r[pk.col - 1] === id && (r[1] !== bid || r[2] !== p.jenis)) ps.getRange(i + 2, 2, 1, 2).setValues([[bid, p.jenis]]); });
      }
    } else {
      id = ppNid_(sh, 'PRG-', 3); row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, PRG_HDR.length).setValues([[id, bid, nama, p.jenis, pri, p.tujuan || '', new Date(), new Date()]]);
    }
    log_('Web: Program induk', id + ' (' + bid + ', ' + p.jenis + ', ' + pri + ') oleh ' + u.email);
    // peringatan bila porsi prioritas Tinggi di bidang ini melewati anjuran
    const semua = ppRows_(sh, PRG_HDR.length).filter(x => bidangSama_(x.v[1], bid)), t = semua.filter(x => x.v[4] === 'Tinggi').length;
    const peringatan = semua.length >= 3 && t / semua.length > BATAS_PRIORITAS
      ? 'Bidang ' + bid + ' kini punya ' + t + ' dari ' + semua.length + ' program berprioritas Tinggi (' + Math.round(t / semua.length * 100) + '%). Anjuran maksimal ' + Math.round(BATAS_PRIORITAS * 100) + '%.' : '';
    return { ok: true, id: id, peringatan: peringatan };
  });
}

// Hapus program induk: hanya Kepsek/Waka, dan hanya bila belum dipakai kegiatan atau pengajuan.
function hapusProgramInduk(ids) {
  const u = who_(); need_(u, ['kepsek', 'waka']);
  ids = (ids || []).map(String).filter(Boolean).slice(0, 200);
  if (!ids.length) throw new Error('Pilih minimal satu program.');
  return locked_(() => {
    const pakai = {};
    const kp = kegPrg_(); Object.keys(kp).forEach(k => { pakai[kp[k]] = (pakai[kp[k]] || 0) + 1; });
    const ip = {}; ppRows_(ppI_(), PI_HDR.length).forEach(x => { if (x.v[16]) ip[x.v[16]] = 1; });
    const sh = prgS_(), hasil = { dihapus: [], ditolak: [] };
    ids.forEach(id => {
      if (pakai[id]) { hasil.ditolak.push({ id: id, alasan: 'masih berisi ' + pakai[id] + ' kegiatan' }); return; }
      if (ip[id]) { hasil.ditolak.push({ id: id, alasan: 'dipakai di pengajuan program' }); return; }
      const row = findRow_(sh, 1, id);
      if (!row) { hasil.ditolak.push({ id: id, alasan: 'tidak ditemukan' }); return; }
      sh.deleteRow(row); hasil.dihapus.push(id);
    });
    if (hasil.dihapus.length) log_('Web: Hapus program induk', hasil.dihapus.join(', ') + ' oleh ' + u.email);
    return hasil;
  });
}

/* =====================================================================
 *  MIGRASI SEKALI JALAN: Program Kerja 2026/2027 → struktur Program Induk
 *  Jalankan dari editor Apps Script: pilih fungsi migrasiStrukturProgram → Run.
 *  Hasil ditulis di Log eksekusi. Aman dijalankan ulang (program ditimpa menurut ID,
 *  kegiatan yang namanya tidak cocok dilewati).
 *  Yang dilakukan:
 *   1. Membuat sheet Program_Induk berisi 50 program usulan.
 *   2. Menambah kolom "ID Program" di Program_Tahunan & Pengajuan_Item lalu mengisinya.
 *   3. Mengganti isi Kategori di Referensi menjadi 4 jenis program, dan memastikan
 *      "Ditangguhkan" ada di Status Program.
 *   4. Per kegiatan: memindahkan bidang bila perlu, mengisi Kategori = Jenis,
 *      mengubah status 3 ekskul menjadi Ditangguhkan, memperbaiki salah ketik nama,
 *      dan (bila MIG_RAPIKAN = true) menyeragamkan penulisan Sasaran & Penanggung Jawab.
 *  Yang TIDAK dilakukan otomatis (dicatat di log untuk dikerjakan manual):
 *   penggabungan kegiatan berulang, pemindahan barang ke RAB, dan penghapusan baris.
 * ===================================================================== */
const MIG_RAPIKAN = true;
function migrasiStrukturProgram() {
  const norm = s => lc_(s).replace(/[’‘`]/g, "'");
  const bidRef = daftarBidang_();
  const B = nama => { const b = bidRef.filter(x => norm(x) === norm(nama))[0]; if (!b) throw new Error('Bidang "' + nama + '" tidak ada di Referensi.'); return b; };
  const UM = B('Umum'), MD = B('Medinfo'), TQ = B("Tahsin dan Tahfidz Qur'an"), SP = B('Sarpras'), KR = B('Kurikulum'), KS = B('Kesiswaan');
  const range = (a, b) => { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; };
  // [bidang, nama program, jenis, prioritas, [nomor KG]]
  const P = [
    [UM, 'Pengembangan Kompetensi Guru', 'Reguler', 'Tinggi', [4, 5, 6, 7, 8]],
    [UM, 'Supervisi Akademik & Administrasi', 'Tata Kelola', 'Normal', [9, 10, 11, 12, 13]],
    [UM, 'Tata Kelola & Kinerja PTK', 'Tata Kelola', 'Normal', [14, 15, 16]],
    [UM, 'Kemitraan & Hubungan Lembaga', 'Tata Kelola', 'Normal', [17, 18]],
    [UM, 'PPDB 2027/2028', 'Reguler', 'Tinggi', [19]],
    [UM, 'Kebersamaan & Kesejahteraan Pegawai', 'Reguler', 'Normal', [20, 21]],
    [UM, 'Evaluasi Diri Sekolah (EDS/PMP)', 'Tata Kelola', 'Tinggi', [91]],
    [MD, 'Podcast Sekolah', 'Unggulan', 'Tinggi', [25, 26]],
    [MD, 'Produksi Konten Kreatif Siswa', 'Unggulan', 'Normal', [33]],
    [MD, 'Publikasi Kegiatan Sekolah', 'Reguler', 'Normal', [23, 24]],
    [MD, 'Website Sekolah', 'Pengadaan', 'Tinggi', [32, 34]],
    [MD, 'Langganan Aplikasi Media', 'Pengadaan', 'Normal', [27, 28, 29]],
    [MD, 'Pengembangan SDM Humas', 'Reguler', 'Normal', [30]],
    [MD, 'Hubungan Wali Siswa', 'Reguler', 'Normal', [31]],
    [MD, 'Dokumentasi Angkatan', 'Reguler', 'Normal', [35, 36]],
    [TQ, "Pembinaan Al-Qur'an Guru", 'Unggulan', 'Tinggi', [1, 2, 3, 22]],
    [TQ, 'Pembelajaran Tahsin & Tahfidz Siswa', 'Unggulan', 'Tinggi', [44, 45, 46, 52]],
    [TQ, "Sertifikasi & Evaluasi Al-Qur'an Siswa", 'Unggulan', 'Tinggi', [47, 48, 49, 50, 51, 53]],
    [TQ, "Event Al-Qur'an (Lomba & Camp)", 'Unggulan', 'Normal', [54, 160]],
    [TQ, 'Perencanaan & Administrasi TTQ', 'Tata Kelola', 'Normal', range(37, 43)],
    [SP, 'Pembangunan & Perbaikan Fisik', 'Pengadaan', 'Tinggi', [82]],
    [SP, 'Pengembangan Lab & Perpustakaan', 'Pengadaan', 'Tinggi', [73, 74, 75, 77, 79]],
    [SP, 'Pengadaan Sarpras Kelas', 'Pengadaan', 'Normal', [64, 65, 66, 67, 68]],
    [SP, 'Pengadaan Sarpras Kantor & ATK', 'Pengadaan', 'Normal', [70, 61, 71, 78, 80, 81]],
    [SP, 'Pengadaan Sarpras Kebersihan & Penghijauan', 'Pengadaan', 'Normal', [69]],
    [SP, 'Pengadaan Alat Olahraga, Ekskul & Kesenian', 'Pengadaan', 'Normal', [72]],
    [SP, 'Pengadaan Perlengkapan Kesehatan (UKS)', 'Pengadaan', 'Normal', [76]],
    [SP, 'Pengelolaan Inventaris', 'Tata Kelola', 'Normal', [55, 56, 57, 58, 59, 60, 62, 63]],
    [KR, 'Perencanaan Kurikulum & Pembelajaran', 'Tata Kelola', 'Normal', [84, 85, 86, 87, 89, 90, 93, 94, 95, 142]],
    [KR, 'Asesmen Sumatif Tengah Semester Ganjil', 'Reguler', 'Normal', range(99, 105)],
    [KR, 'Asesmen Sumatif Akhir Semester Ganjil', 'Reguler', 'Normal', range(113, 119)],
    [KR, 'Asesmen Sumatif Tengah Semester Genap', 'Reguler', 'Normal', range(106, 112)],
    [KR, 'Asesmen Sumatif Akhir Semester Genap', 'Reguler', 'Normal', range(120, 127)],
    [KR, 'Asesmen Akhir Jenjang & Kelulusan Kelas XII', 'Reguler', 'Tinggi', range(128, 135)],
    [KR, 'Tes Kemampuan Akademik (TKA)', 'Reguler', 'Tinggi', [137, 138]],
    [KR, 'Survei Lingkungan Belajar (Sulingjar)', 'Reguler', 'Normal', [136]],
    [KR, 'Program Bahasa Inggris & Arab', 'Unggulan', 'Tinggi', [96, 150, 157]],
    [KR, 'Bimbingan Studi Lanjut', 'Unggulan', 'Tinggi', [97, 98]],
    [KS, 'Masa Pengenalan Lingkungan Sekolah (MPLS)', 'Reguler', 'Tinggi', [143]],
    [KS, 'Pembiasaan Ibadah', 'Unggulan', 'Tinggi', [146, 147, 149, 152, 153, 188]],
    [KS, 'Pembinaan Karakter & Kepemimpinan', 'Unggulan', 'Tinggi', [161, 162, 163, 166, 167, 176]],
    [KS, 'Peringatan Hari Besar & Sosial Keagamaan', 'Reguler', 'Normal', [155, 168, 169, 174]],
    [KS, 'Disiplin & Tata Tertib', 'Reguler', 'Normal', [148, 154, 170, 171, 177, 178, 179, 182, 183, 184, 185, 186, 187]],
    [KS, 'Apresiasi Siswa', 'Reguler', 'Normal', [180, 181]],
    [KS, 'Literasi & Kreativitas', 'Unggulan', 'Normal', [144, 151, 164]],
    [KS, 'Kecakapan Hidup', 'Reguler', 'Normal', [165, 173, 175]],
    [KS, 'Kunjungan & Wisata Edukasi', 'Unggulan', 'Normal', [145, 156]],
    [KS, 'Olahraga Renang', 'Unggulan', 'Normal', [158, 159]],
    [KS, 'Ekstrakurikuler', 'Reguler', 'Normal', [189, 190, 191, 192]],
    [KS, 'Layanan Aspirasi Siswa', 'Reguler', 'Normal', [172]]
  ];
  const NAMA = {
    'KG-024': 'Mempublikasikan Kegiatan SMA IT Menara Fitrah', 'KG-177': 'Menyusun Tata Tertib Sekolah', 'KG-161': 'Mental and Emotional Training',
    'KG-160': "Qur'an Camp", 'KG-052': "Akselerasi Al-Qur'an", 'KG-033': 'Siswa Wajib Ngonten (Film Pendek)',
    'KG-187': 'Kumpulan SOP Perizinan, Peminjaman, dan Pelaksanaan Kegiatan', 'KG-102': 'Pelaksanaan Analisis Hasil Asesmen Sumatif Tengah Semester Ganjil'
  };
  const TANGGUH = ['KG-189', 'KG-191', 'KG-192'];
  const SAS = { 'siswa': 'Siswa', 'guru': 'Guru', 'guru & siswa': 'Guru & Siswa', 'guru ttq': 'Guru TTQ', 'sarpras sma it': 'Sekolah (Sarpras)', 'humas unit': 'Tim Humas',
    'sma it menara fitrah': 'Sekolah', 'kelas sma': 'Kelas', 'siswa & wali siswa': 'Siswa & Wali Siswa', 'guru & stakeholder terkait': 'Guru & Mitra', 'komite': 'Komite',
    'lembaga / stakeholder terkait': 'Lembaga Mitra', 'umum': 'Masyarakat Umum', 'wali siswa': 'Wali Siswa', 'siswa kelas xii': 'Siswa Kelas XII' };
  const SAS_ID = { 'KG-019': 'Calon Siswa & Wali', 'KG-038': 'Guru TTQ', 'KG-039': 'Guru TTQ', 'KG-042': 'Guru TTQ', 'KG-099': 'Guru', 'KG-106': 'Guru', 'KG-113': 'Guru',
    'KG-120': 'Guru', 'KG-128': 'Guru', 'KG-026': 'Masyarakat Umum' };
  const PJ = { 'wakasek bidang kurikulum': 'Wakasek Kurikulum', 'tim kurikulum dan guru mata pelajaran': 'Tim Kurikulum & Guru Mapel', 'kepsek, wakur dan waksis': 'Kepala Sekolah, Wakasek Kurikulum & Kesiswaan',
    'bidang ttq': 'Koordinator TTQ', 'kaur. sarpras': 'Kaur Sarpras', 'b. kesi': 'Wakasek Kesiswaan', 'waka kesiswaan': 'Wakasek Kesiswaan', 'tim sentra': 'Tim Sentra TTQ',
    'ks&sarpras': 'Kepala Sekolah & Kaur Sarpras', 'wali kelas dan guru ttq': 'Wali Kelas & Guru TTQ', 'guru bk dan kesiswaan': 'Guru BK & Wakasek Kesiswaan' };
  const MANUAL = [
    ['KG-009..013', 'Gabung jadi 1 kegiatan "Supervisi Akademik & Administrasi" dengan pola 5x'],
    ['KG-183..186', 'Gabung jadi 1 kegiatan "SIDAK (SOP)" dengan pola 4x'],
    ['KG-158, 159', 'Gabung jadi 1 kegiatan "Renang" dengan pola 2x'],
    ['KG-048..051', "Gabung jadi 1 kegiatan \"Tasmi' & Sertifikasi Tahfidz\" dengan pola 4x"],
    ['KG-034 → 032, KG-025 → 026, KG-023 → 024', 'Tahapan; gabungkan ke kegiatan utamanya'],
    ['KG-064, 069, 070, 072, 076', 'Baris berpagu 0 yang sebenarnya nama program; hapus setelah barangnya dipindah'],
    ['KG-061, 065..068, 071, 078, 080, 081, 027..029', 'Barang/langganan; jadikan rincian RAB program induknya'],
    ['KG-096..098', 'Unggulan prioritas tetapi pagu 0; isi pagu'],
    ['KG-128..133', 'Tanggal 1 Mar 2027 tampak sementara; perbaiki jadwal']
  ];

  const L = [];
  // 1. Referensi: Kategori → 4 jenis, Status Program ⊇ Ditangguhkan
  const ref = sheet_(SH.REF), rv = ref.getDataRange().getValues(), hdr = rv[0].map(h => String(h).trim());
  const kc = hdr.indexOf('Kategori') + 1;
  if (kc) { ref.getRange(2, kc, Math.max(rv.length - 1, 1), 1).clearContent(); ref.getRange(2, kc, JENIS_PROGRAM.length, 1).setValues(JENIS_PROGRAM.map(x => [x])); L.push('Referensi: Kategori diganti menjadi ' + JENIS_PROGRAM.join(', ')); }
  const sc = hdr.indexOf('Status Program') + 1;
  if (sc) {
    const st = rv.slice(1).map(r => String(r[sc - 1]).trim()).filter(Boolean);
    if (!st.some(x => lc_(x) === 'ditangguhkan')) { ref.getRange(st.length + 2, sc).setValue('Ditangguhkan'); L.push('Referensi: status "Ditangguhkan" ditambahkan'); }
  }
  // 2. Program_Induk
  const ps = prgS_(), ada = {};
  ppRows_(ps, PRG_HDR.length).forEach(x => { ada[x.v[0]] = x.row; });
  const kgPrg = {}, prgBid = {}, prgJen = {};
  P.forEach((p, i) => {
    const id = 'PRG-' + pad_(i + 1, 3), row = ada[id] || ps.getLastRow() + 1;
    ps.getRange(row, 1, 1, PRG_HDR.length).setValues([[id, p[0], p[1], p[2], p[3], '', new Date(), new Date()]]);
    prgBid[id] = p[0]; prgJen[id] = p[2];
    p[4].forEach(n => { kgPrg['KG-' + pad_(n, 3)] = id; });
  });
  L.push('Program_Induk: ' + P.length + ' program ditulis');
  // 3. Program_Tahunan
  const pk = progKol_(), sh = pk.sh, n = sh.getLastRow();
  const v = sh.getRange(2, 1, n - 1, pk.col).getValues();
  let ok = 0, pindah = 0, rapi = 0; const lewat = [];
  v.forEach((r, i) => {
    const id = String(r[0]); if (!id) return;
    const pid = kgPrg[id]; if (!pid) { if (!r[pk.col - 1]) lewat.push(id + ' (tidak ada di pemetaan)'); return; }
    if (!bidangSama_(r[1], prgBid[pid])) { r[1] = prgBid[pid]; pindah++; }
    r[2] = prgJen[pid];
    if (NAMA[id]) r[3] = NAMA[id];
    if (TANGGUH.indexOf(id) >= 0) r[12] = 'Ditangguhkan';
    if (MIG_RAPIKAN) {
      const s0 = r[4], p0 = r[7];
      r[4] = SAS_ID[id] || SAS[lc_(r[4])] || r[4];
      r[7] = PJ[lc_(r[7])] || r[7];
      if (s0 !== r[4] || p0 !== r[7]) rapi++;
    }
    r[pk.col - 1] = pid; ok++;
  });
  // tulis hanya kolom 1..15 dan kolom ID Program (kolom lain, termasuk rumus, tidak disentuh)
  sh.getRange(2, 1, v.length, 15).setValues(v.map(r => r.slice(0, 15)));
  sh.getRange(2, pk.col, v.length, 1).setValues(v.map(r => [r[pk.col - 1]]));
  L.push('Program_Tahunan: ' + ok + ' kegiatan diberi program induk, ' + pindah + ' pindah bidang, ' + rapi + ' baris sasaran/PJ dirapikan');
  if (lewat.length) L.push('Dilewati: ' + lewat.join(', '));
  // 4. Pengajuan_Item yang sudah masuk menjadi kegiatan
  const it = ppI_(), ir = ppRows_(it, PI_HDR.length); let nIt = 0;
  const kp = kegPrg_();
  ir.forEach(x => { const pid = kp[x.v[14]]; if (pid && !x.v[16]) { it.getRange(x.row, 17).setValue(pid); it.getRange(x.row, 3).setValue(prgJen[pid] || x.v[2]); nIt++; } });
  L.push('Pengajuan_Item: ' + nIt + ' baris diberi program induk');
  L.push('--- Perlu ditindaklanjuti manual ---');
  MANUAL.forEach(m => L.push(m[0] + ': ' + m[1]));
  log_('Migrasi struktur program', ok + ' kegiatan → ' + P.length + ' program induk');
  console.log(L.join('\n'));
  return L.join('\n');
}
