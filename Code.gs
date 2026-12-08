/**
 * Jurnal Mengajar — backend Google Apps Script
 * Tempel di: Google Sheets > Ekstensi > Apps Script
 * Lalu: Terapkan > Deployment baru > Aplikasi web
 *       (Jalankan sebagai: Saya | Yang memiliki akses: Siapa saja)
 */

// GANTI dengan kata sandi pilihan Anda; isi sama persis di website (tab Sinkronisasi).
const TOKEN = 'GANTI_DENGAN_KATA_SANDI_ANDA';

const IDENT = [
  ['sekolah', 'Satuan Pendidikan'], ['guru', 'Nama Guru'], ['nip', 'NIP'],
  ['mapel', 'Mata Pelajaran'], ['kelas', 'Kelas'], ['fase', 'Fase'],
  ['semester', 'Semester'], ['tahunAjaran', 'Tahun Ajaran'],
  ['kepsek', 'Kepala Sekolah'], ['nipKepsek', 'NIP Kepala Sekolah']
];
const BAB_H = ['ID', 'No', 'Judul Bab', 'Alokasi JP'];
const TP_H = ['ID', 'ID Bab', 'Kode', 'Tujuan Pembelajaran (TP)'];
const JUR_H = ['Tanggal', 'Hari', 'Kelas', 'Jam Ke', 'JP', 'Bab', 'TP', 'Materi',
  'Pendahuluan', 'Inti', 'Penutup', 'Metode/Model', 'Media/Sumber',
  'Hadir', 'Sakit', 'Izin', 'Alpa', 'Status', 'Refleksi', 'ID', 'ID Bab', 'ID TP'];
const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

// Catatan: doGet/doPost dipanggil otomatis oleh Web App. Jika dijalankan dengan tombol
// "Run" di editor, parameter 'e' kosong (undefined). Kode di bawah aman untuk kasus itu.
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!e) return out({ ok: true, info: 'Web App aktif. Buka lewat URL /exec dari website, bukan tombol Run.' });
  return out(handle(p, null));
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); }
  catch (err) { return out({ ok: false, error: 'Format data tidak valid' }); }
  return out(handle(b, b));
}

// Jalankan fungsi ini dengan tombol "Run" untuk memberi izin akses pertama kali
// dan memastikan skrip tersambung ke spreadsheet ini.
function uji() {
  const r = handle({ token: TOKEN, action: 'ping' }, null);
  Logger.log(JSON.stringify(r));
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle(p, body) {
  try {
    if (p.token !== TOKEN) return { ok: false, error: 'Kata sandi (token) salah' };
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (p.action === 'ping') return { ok: true, sheet: SpreadsheetApp.getActive().getName() };
      if (p.action === 'load') return { ok: true, data: readAll() };
      if (p.action === 'save') { writeAll(body.data); return { ok: true, savedAt: new Date().toISOString() }; }
      return { ok: false, error: 'Aksi tidak dikenal' };
    } finally { lock.releaseLock(); }
  } catch (err) { return { ok: false, error: String(err) }; }
}

/* ---------- helpers ---------- */
function sheet(name) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function put(sh, head, rows, textCols) {
  sh.clear();
  const n = head.length;
  sh.getRange(1, 1, 1, n).setValues([head]).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  if (rows.length) {
    (textCols || []).forEach(function (c) { sh.getRange(2, c, rows.length, 1).setNumberFormat('@'); });
    sh.getRange(2, 1, rows.length, n).setValues(rows).setVerticalAlignment('top').setWrap(true);
  }
  sh.setFrozenRows(1);
}

function table(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const h = v.shift();
  return v.filter(function (r) { return r.some(function (c) { return c !== ''; }); })
    .map(function (r) { const o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; });
}

function col(h, name) { return String.fromCharCode(65 + h.indexOf(name)); }
function uid() { return Utilities.getUuid().replace(/-/g, '').slice(0, 8); }
function s(v) { return v === null || v === undefined ? '' : String(v); }

/* ---------- tulis ---------- */
function writeAll(d) {
  const ss = SpreadsheetApp.getActive();
  const bab = (d.bab || []).slice().sort(function (a, b) { return a.no - b.no; });
  const tp = d.tp || [];
  const siswa = d.siswa || [];
  const jur = (d.jurnal || []).slice().sort(function (a, b) { return s(a.tanggal).localeCompare(s(b.tanggal)); });

  // Ringkasan dibuat lebih dulu agar menjadi tab pertama
  const shR = sheet('Ringkasan'), shK = sheet('Rekap Kehadiran');
  const shI = sheet('Identitas'), shB = sheet('Bab'), shT = sheet('TP'), shS = sheet('Siswa'),
    shJ = sheet('Jurnal'), shA = sheet('Absensi');

  put(shI, ['Keterangan', 'Isi', 'Kunci'],
    IDENT.map(function (x) { return [x[1], s((d.identitas || {})[x[0]]), x[0]]; }), [2]);

  put(shB, BAB_H, bab.map(function (b) { return [s(b.id), Number(b.no) || 0, s(b.judul), Number(b.jp) || 0]; }), [1]);

  put(shT, TP_H, tp.map(function (t) { return [s(t.id), s(t.babId), s(t.kode), s(t.deskripsi)]; }), [1, 2, 3]);

  const babById = {}; bab.forEach(function (b) { babById[b.id] = b; });
  const tpById = {}; tp.forEach(function (t) { tpById[t.id] = t; });
  const tz = ss.getSpreadsheetTimeZone();
  const rowsJ = jur.map(function (j) {
    const b = babById[j.babId];
    const dt = j.tanggal ? new Date(j.tanggal + 'T00:00:00') : null;
    const ids = j.tpIds || [];
    return [
      s(j.tanggal), dt ? HARI[dt.getDay()] : '', s(j.kelas), s(j.jamKe), Number(j.jp) || 0,
      b ? 'Bab ' + b.no + ' - ' + b.judul : '',
      ids.map(function (i) { return tpById[i] ? tpById[i].kode : ''; }).filter(String).join(', '),
      s(j.materi), s(j.pendahuluan), s(j.inti), s(j.penutup), s(j.metode), s(j.media),
      j.hadir === '' || j.hadir == null ? '' : Number(j.hadir),
      j.sakit === '' || j.sakit == null ? '' : Number(j.sakit),
      j.izin === '' || j.izin == null ? '' : Number(j.izin),
      j.alpa === '' || j.alpa == null ? '' : Number(j.alpa),
      s(j.status), s(j.refleksi), s(j.id), s(j.babId), ids.join(',')
    ];
  });
  put(shJ, JUR_H, rowsJ, [1, 4, 20, 21, 22]);
  const widths = { 'Tanggal': 95, 'Hari': 70, 'Kelas': 70, 'Jam Ke': 60, 'JP': 40, 'Bab': 180, 'TP': 90, 'Materi': 220,
    'Pendahuluan': 220, 'Inti': 260, 'Penutup': 220, 'Metode/Model': 140, 'Media/Sumber': 140, 'Refleksi': 240 };
  Object.keys(widths).forEach(function (k) { shJ.setColumnWidth(JUR_H.indexOf(k) + 1, widths[k]); });
  [20, 21, 22].forEach(function (c) { shJ.getRange(1, c, 1, 1).setBackground('#7f7f7f'); });

  // Ringkasan progres (rumus hidup + TP tercapai)
  const jp = col(JUR_H, 'JP'), jb = col(JUR_H, 'ID Bab'), js = col(JUR_H, 'Status');
  const doneJ = jur.filter(function (j) { return j.status === 'Terlaksana'; });
  const covered = {};
  doneJ.forEach(function (j) { (j.tpIds || []).forEach(function (i) { covered[i] = true; }); });
  const rowsR = bab.map(function (b, i) {
    const r = i + 2;
    const tpDone = tp.filter(function (t) { return t.babId === b.id && covered[t.id]; }).length;
    return [
      Number(b.no) || 0, s(b.judul),
      '=COUNTIF(TP!$B$2:$B,"' + b.id + '")',
      tpDone,
      Number(b.jp) || 0,
      '=SUMIFS(Jurnal!$' + jp + '$2:$' + jp + ',Jurnal!$' + jb + '$2:$' + jb + ',"' + b.id + '",Jurnal!$' + js + '$2:$' + js + ',"Terlaksana")',
      '=IFERROR(F' + r + '/E' + r + ',0)',
      '=COUNTIFS(Jurnal!$' + jb + '$2:$' + jb + ',"' + b.id + '",Jurnal!$' + js + '$2:$' + js + ',"Terlaksana")'
    ];
  });
  put(shR, ['No', 'Judul Bab', 'Jumlah TP', 'TP Tercapai', 'Alokasi JP', 'JP Terlaksana', 'Progres JP', 'Pertemuan Terlaksana'], rowsR, []);
  if (rowsR.length) shR.getRange(2, 7, rowsR.length, 1).setNumberFormat('0%');
  shR.setColumnWidth(2, 260);
  shR.getRange(rowsR.length + 4, 1).setValue('Diperbarui: ' + Utilities.formatDate(new Date(), tz, 'dd MMM yyyy HH:mm')).setFontColor('#6b7785');

  // Siswa (urutan per kelas sesuai urutan di website)
  const kelasOrder = [];
  siswa.forEach(function (x) { if (kelasOrder.indexOf(x.kelas) < 0) kelasOrder.push(x.kelas); });
  const siswaSorted = [];
  kelasOrder.forEach(function (k) {
    siswa.forEach(function (x) { if (x.kelas === k) siswaSorted.push(x); });
  });
  const cnt = {};
  put(shS, ['ID', 'Kelas', 'No', 'Nama', 'NIS', 'L/P'], siswaSorted.map(function (x) {
    cnt[x.kelas] = (cnt[x.kelas] || 0) + 1;
    return [s(x.id), s(x.kelas), cnt[x.kelas], s(x.nama), s(x.nis), s(x.jk)];
  }), [1, 2, 5]);

  // Absensi (format panjang: satu baris per siswa per pertemuan; dipakai untuk memuat kembali)
  const nameById = {};
  siswa.forEach(function (x) { nameById[x.id] = x.nama; });
  const rowsA = [];
  jur.forEach(function (j) {
    Object.keys(j.absen || {}).forEach(function (sid) {
      if (nameById[sid] !== undefined) rowsA.push([s(j.id), s(j.tanggal), s(j.kelas), sid, s(nameById[sid]), s(j.absen[sid])]);
    });
  });
  put(shA, ['ID Jurnal', 'Tanggal', 'Kelas', 'ID Siswa', 'Nama', 'Status'], rowsA, [1, 2, 3, 4]);

  // Rekap Kehadiran (matriks siswa x pertemuan per kelas, untuk dibaca)
  const grid = [], styles = [];
  let width = 0;
  kelasOrder.forEach(function (k) {
    const ro = siswaSorted.filter(function (x) { return x.kelas === k; });
    const ms = jur.filter(function (j) { return j.kelas === k && j.status === 'Terlaksana'; });
    grid.push(['Kelas ' + k + ' - ' + ms.length + ' pertemuan terlaksana']);
    styles.push([grid.length, 'title']);
    grid.push(['No', 'Nama'].concat(
      ms.map(function (j) { return s(j.tanggal).slice(8, 10) + '/' + s(j.tanggal).slice(5, 7); }),
      ['H', 'S', 'I', 'A', '% Hadir']));
    styles.push([grid.length, 'head']);
    ro.forEach(function (x, i) {
      const c = { H: 0, S: 0, I: 0, A: 0 };
      let n = 0;
      const cells = ms.map(function (j) {
        const v = (j.absen || {})[x.id] || '';
        if (c[v] !== undefined) { c[v]++; n++; }
        return v;
      });
      grid.push([String(i + 1), s(x.nama)].concat(cells,
        [String(c.H), String(c.S), String(c.I), String(c.A), n ? Math.round(c.H / n * 100) + '%' : '']));
    });
    grid.push([]);
  });
  shK.clear();
  if (grid.length) {
    grid.forEach(function (r) { width = Math.max(width, r.length); });
    grid.forEach(function (r) { while (r.length < width) r.push(''); });
    shK.getRange(1, 1, grid.length, width).setNumberFormat('@').setValues(grid).setHorizontalAlignment('center');
    shK.getRange(1, 2, grid.length, 1).setHorizontalAlignment('left');
    styles.forEach(function (st) {
      const r = shK.getRange(st[0], 1, 1, width);
      if (st[1] === 'title') r.setFontWeight('bold').setFontSize(12).setHorizontalAlignment('left');
      else r.setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
    });
    shK.setColumnWidth(2, 220);
  } else {
    shK.getRange(1, 1).setValue('Belum ada data siswa.');
  }

  // Hapus lembar bawaan yang kosong
  ['Sheet1', 'Lembar1'].forEach(function (n) {
    const x = ss.getSheetByName(n);
    if (x && ss.getSheets().length > 1 && x.getLastRow() === 0) ss.deleteSheet(x);
  });
  ss.setActiveSheet(shR);
  ss.moveActiveSheet(1);
}

/* ---------- baca ---------- */
function readAll() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const ident = {};
  table('Identitas').forEach(function (r) { if (r['Kunci']) ident[r['Kunci']] = s(r['Isi']); });
  const bab = table('Bab').map(function (r) {
    return { id: s(r['ID']) || uid(), no: Number(r['No']) || 0, judul: s(r['Judul Bab']), jp: Number(r['Alokasi JP']) || 0 };
  });
  const tp = table('TP').map(function (r) {
    return { id: s(r['ID']) || uid(), babId: s(r['ID Bab']), kode: s(r['Kode']), deskripsi: s(r['Tujuan Pembelajaran (TP)']) };
  });
  const siswa = table('Siswa').map(function (r) {
    return { id: s(r['ID']) || uid(), kelas: s(r['Kelas']), nama: s(r['Nama']), nis: s(r['NIS']), jk: s(r['L/P']) };
  });
  const ab = {};
  table('Absensi').forEach(function (r) {
    const jid = s(r['ID Jurnal']);
    if (!ab[jid]) ab[jid] = {};
    ab[jid][s(r['ID Siswa'])] = s(r['Status']);
  });
  const jurnal = table('Jurnal').map(function (r) {
    const t = r['Tanggal'];
    const num = function (v) { return v === '' || v == null ? '' : Number(v) || 0; };
    return {
      id: s(r['ID']) || uid(),
      tanggal: t instanceof Date ? Utilities.formatDate(t, tz, 'yyyy-MM-dd') : s(t),
      kelas: s(r['Kelas']), jamKe: s(r['Jam Ke']), jp: Number(r['JP']) || 0,
      babId: s(r['ID Bab']),
      tpIds: s(r['ID TP']).split(',').map(function (x) { return x.trim(); }).filter(String),
      materi: s(r['Materi']), pendahuluan: s(r['Pendahuluan']), inti: s(r['Inti']), penutup: s(r['Penutup']),
      metode: s(r['Metode/Model']), media: s(r['Media/Sumber']),
      hadir: num(r['Hadir']), sakit: num(r['Sakit']), izin: num(r['Izin']), alpa: num(r['Alpa']),
      status: s(r['Status']) || 'Terlaksana', refleksi: s(r['Refleksi']),
      absen: ab[s(r['ID'])] || {}
    };
  });
  return { identitas: ident, bab: bab, tp: tp, siswa: siswa, jurnal: jurnal, updatedAt: Date.now() };
}
