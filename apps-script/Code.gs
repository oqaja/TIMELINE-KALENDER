/**
 * TIMELINE KALENDER — penghubung Google Sheet <-> kalender (GitHub Pages)
 * Pasang di: Google Sheet > Ekstensi > Apps Script, lalu Deploy sebagai Web App.
 *
 * CATATAN: sekarang Apps Script cuma berisi apps-script/Loader.gs. File INI diambil otomatis dari GitHub
 * oleh loader (±5–10 menit setelah push), jadi update cukup di-push ke repo — tanpa copas/deploy ulang.
 * Wajib tetap ada teks "TIMELINE KALENDER" dan "function doPost" di file ini (dicek loader).
 *
 * Kolom dibaca berdasarkan NAMA HEADER di baris 1 (urutan kolom bebas).
 * Kolom tambahan di luar daftar FIELDS tetap ikut terbaca/tersimpan lewat item.cols {HEADER: nilai},
 * jadi kolom baru cukup ditambah dari sisi kalender — script tidak perlu di-deploy ulang.
 * Tab KONTEN : ID | TANGGAL | JUDUL KONTEN | JENIS KONTEN | BRAND TAP IN | AKUN | SEGMEN | ... | DIUBAH
 * Tab KONTEN : sekarang khusus PREVIEW (tidak pernah masuk ke KALENDER KONTEN)
 * Tab BRAND  : BRAND | WARNA
 * Tab TODO   : ID | TANGGAL | ORANG | TUGAS | SELESAI | CATATAN | DIUBAH   (to-do manual per orang — dibuat otomatis)
 *
 * Konten beneran dibaca & ditulis langsung ke DASHBOARD KULTURAMA V1 > KALENDER KONTEN.
 * Di sana struktur kolom TIDAK diubah: baris dicari lewat EVENT ID, atau judul + tanggal,
 * dan yang ditulis cuma sel yang berubah (biar catatan/status dari otomasi lain nggak ketimpa).
 *
 * PIN EDIT: semua perubahan (tambah/edit/hapus) wajib bawa PIN. PIN TIDAK ditulis di kode ini —
 * isi lewat Apps Script > Setelan project (⚙) > Properti skrip:  EDIT_PIN = <pin kamu>
 * Tanpa EDIT_PIN, semua perubahan ditolak (kalender cuma bisa dilihat).
 * Tab OPSI   : DAFTAR | NILAI   (pilihan tambahan: akun, segmen, tim, status — dibuat otomatis;
 *              daftar '<nama>_hapus' = pilihan yang disembunyiin, mis. tim_hapus = orang yang dihapus dari daftar)
 */
const TZ = 'Asia/Jakarta';
const SCRIPT_VER = 22; // kalender pakai fitur baru (cek bentrok, preview per kolom) cuma kalau versi ini >= 2
const JENIS = { carousel: 'Desain', short: 'Video Pendek', long: 'Video Panjang', story: 'Story' };

// key di kalender  ->  nama header di sheet
const FIELDS = {
  id: 'ID', date: 'TANGGAL', title: 'JUDUL KONTEN', type: 'JENIS KONTEN', brand: 'BRAND TAP IN',
  akun: 'AKUN', segmen: 'SEGMEN',
  jamYT: 'JAM UP YT', jamIG: 'JAM UP IG', jamTT: 'JAM UP TT', jamFB: 'JAM UP FB',
  producer: 'PRODUCER', writing: 'WRITING', shooting: 'SHOOTING', designer: 'DESIGNER', editor: 'EDITOR',
  talent1: 'TALENT 1', talent2: 'TALENT 2', production: 'PRODUCTION',
  stYT: 'STATUS YT', stIG: 'STATUS IG', stTT: 'STATUS TT', stFB: 'STATUS FB',
  idYT: 'POST ID YT', idIG: 'POST ID IG', idTT: 'POST ID TT', idFB: 'POST ID FB',
  catatan: 'CATATAN', eventId: 'EVENT ID', updated: 'DIUBAH'
};

function sh_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function ensureCol_(map, header) {
  const h = String(header).trim().toUpperCase();
  let i = map._head.indexOf(h);
  if (i >= 0) return i + 1;
  const ks = sh_('KONTEN');
  if (ks.getMaxColumns() <= map._width) ks.insertColumnsAfter(map._width, 1);
  map._width++;
  ks.getRange(1, map._width).setValue(h);
  map._head.push(h);
  return map._width;
}
// pastikan semua header ada (yang belum ada ditambah di kanan), kembalikan {key: kolom (1-based)}
function cols_() {
  const ks = sh_('KONTEN');
  let lastCol = Math.max(ks.getLastColumn(), 1);
  const head = ks.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (h) { return String(h).trim().toUpperCase(); });
  const map = {};
  Object.keys(FIELDS).forEach(function (k) {
    let i = head.indexOf(FIELDS[k]);
    if (i < 0) {
      if (ks.getMaxColumns() <= lastCol) ks.insertColumnsAfter(lastCol, 1);
      lastCol++;
      ks.getRange(1, lastCol).setValue(FIELDS[k]);
      head.push(FIELDS[k]);
      i = lastCol - 1;
    }
    map[k] = i + 1;
  });
  map._width = lastCol;
  map._head = head;
  return map;
}
function typeId_(v) {
  const s = String(v || '').toLowerCase().replace(/[^a-z]/g, '');
  if (s.indexOf('carousel') === 0 || s === 'crs' || s === 'desain') return 'carousel';
  if (s.indexOf('story') === 0 || s === 'str') return 'story';
  if (s.indexOf('panjang') >= 0 || s === 'pjg' || s === 'long') return 'long';
  if (s.indexOf('pendek') >= 0 || s === 'pdk' || s === 'short') return 'short';
  return 'carousel';
}
function date_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/); // dd/mm/yyyy
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = s.match(/^(\d{1,2})[\s\-]([A-Za-z]{3})[A-Za-z]*[\s\-](\d{4})$/); // 02-Nov-2026 / 30-Okt-2026
  if (m) {
    const mon = { jan: 1, feb: 2, mar: 3, apr: 4, mei: 5, may: 5, jun: 6, jul: 7, agu: 8, ags: 8, aug: 8, sep: 9, okt: 10, oct: 10, nov: 11, des: 12, dec: 12 }[m[2].toLowerCase()];
    if (mon) return m[3] + '-' + ('0' + mon).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  }
  return '';
}
function opsiSheet_() {
  let s = sh_('OPSI');
  if (!s) { s = SpreadsheetApp.getActive().insertSheet('OPSI'); s.getRange(1, 1, 1, 2).setValues([['DAFTAR', 'NILAI']]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
function readOpsi_() {
  const s = opsiSheet_(), last = s.getLastRow(), o = {};
  if (last > 1) s.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function (r) {
    const l = String(r[0]).trim().toLowerCase(), v = String(r[1]).trim();
    if (l && v) { o[l] = o[l] || []; if (o[l].indexOf(v) < 0) o[l].push(v); }
  });
  return o;
}
function addOpsi_(list, value) {
  const l = String(list || '').trim().toLowerCase(), v = String(value || '').trim();
  if (!l || !v) return;
  if (l === 'brand') { try { kkListAdd_('brand', v); } catch (e) {} } // biar dropdown BRAND TAP IN di KALENDER KONTEN ikut nambah
  const cur = readOpsi_()[l] || [];
  if (cur.some(function (x) { return x.toLowerCase() === v.toLowerCase(); })) return;
  opsiSheet_().appendRow([l, v]);
}
// ===================== BANK KONTEN (tab BANK) =====================
// konten tanpa tanggal, disimpan buat dipakai kapan aja. Kalau dijadwalin → jadi konten di KALENDER KONTEN & hilang dari bank.
const BANK_HEAD = ['ID', 'JUDUL', 'JENIS', 'SEGMEN', 'AKUN', 'BRAND TAP IN', 'CATATAN', 'ASAL', 'DIBUAT', 'DIUBAH'];
function bankSheet_() {
  let s = sh_('BANK');
  if (!s) {
    s = SpreadsheetApp.getActive().insertSheet('BANK');
    s.getRange(1, 1, 1, BANK_HEAD.length).setValues([BANK_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function readBank_() {
  const s = bankSheet_(), last = s.getLastRow(), out = [];
  if (last < 2) return out;
  const v = s.getRange(2, 1, last - 1, BANK_HEAD.length).getDisplayValues();
  for (let i = 0; i < v.length; i++) {
    const title = String(v[i][1] || '').trim();
    if (!title) continue;
    let id = String(v[i][0] || '').trim();
    if (!id) { id = newId_(); s.getRange(i + 2, 1).setValue(id); }
    out.push({ id: id, title: title, type: typeId_(v[i][2]), segmen: String(v[i][3] || '').trim(), akun: String(v[i][4] || '').trim(),
      brand: String(v[i][5] || '').trim(), catatan: String(v[i][6] || ''), from: String(v[i][7] || '').trim(), created: String(v[i][8] || '').trim() });
  }
  return out;
}
function bankRow_(id) {
  const s = bankSheet_(), last = s.getLastRow();
  if (last < 2) return -1;
  const ids = s.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function bankUpsert_(b) {
  if (!b || !b.id || !b.title) throw new Error('bank konten butuh judul');
  const s = bankSheet_(), r = bankRow_(b.id), row = r > 0 ? r : s.getLastRow() + 1, now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const created = r > 0 ? s.getRange(r, 9).getDisplayValue() : now;
  const rng = s.getRange(row, 1, 1, BANK_HEAD.length);
  rng.setNumberFormat('@');
  rng.setValues([[b.id, b.title, JENIS[b.type] || b.type || '', b.segmen || '', b.akun || '', b.brand || '', b.catatan || '', b.from || '', created || now, now]]);
}
function bankDelete_(id) { const r = bankRow_(id); if (r > 0) bankSheet_().deleteRow(r); }
// dijadwalin: pindah ke arsip "BANK TERPAKAI" (riset/brief nggak masuk CATATAN KALENDER KONTEN, catatan itu buat otomasi upload)
const BANKU_HEAD = BANK_HEAD.concat(['DIJADWALIN', 'TANGGAL KONTEN', 'JUDUL KONTEN']);
function bankUsedSheet_() {
  let s = sh_('BANK TERPAKAI');
  if (!s) {
    s = SpreadsheetApp.getActive().insertSheet('BANK TERPAKAI');
    s.getRange(1, 1, 1, BANKU_HEAD.length).setValues([BANKU_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function bankUse_(op) {
  const s = bankSheet_(), r = bankRow_(op.id), now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), b = op.bank || {};
  let row = r > 0 ? s.getRange(r, 1, 1, BANK_HEAD.length).getDisplayValues()[0]
    : [op.id, b.title || '', JENIS[b.type] || b.type || '', b.segmen || '', b.akun || '', b.brand || '', b.catatan || '', b.from || '', now, now];
  const u = bankUsedSheet_(), ur = u.getLastRow() + 1, rng = u.getRange(ur, 1, 1, BANKU_HEAD.length);
  rng.setNumberFormat('@');
  rng.setValues([row.concat([now, op.date || '', op.title || row[1]])]);
  if (r > 0) s.deleteRow(r);
}
function readBankUsed_() {
  const s = sh_('BANK TERPAKAI');
  if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(2, 1, s.getLastRow() - 1, BANKU_HEAD.length).getDisplayValues(), out = [];
  v.forEach(function (x) { if (x[1] || x[12]) out.push({ id: x[0], title: x[1], catatan: x[6], from: x[7], used: x[10], date: x[11], cTitle: x[12] }); });
  return out;
}

// ===================== IDE KONTEN SP, NSP & FP (DASHBOARD KULTURAMA, diisi agent riset) =====================
// dibaca semua kolomnya; dari web cuma kolom Status & kolom Brief (minta brief, SP & FP) yang diubah
// src 'sp'  -> tab "Ide Konten SP" (dulu "Ide Konten SMO"; nama lama masih dikenali)
// src 'nsp' -> tab "Ide Konten NSP"
// src 'fp'  -> tab "Ide Konten FP" (femme_police; punya agent Content Writer FP & Doc brief sendiri)
const IDE_TABS = { sp: ['Ide Konten SP', 'Ide Konten SMO'], nsp: ['Ide Konten NSP'], fp: ['Ide Konten FP'] };
const IDE_SHEET_ID = { sp: 2044770584, fp: 276736585 }; // ID tab tetap walau namanya diganti
const BRIEF_SRC = ['sp', 'fp']; // sumber ide yang punya agent Content Writer
const PEL_SRC = { sp: 'SP', nsp: 'NSP', fp: 'FP' }; // label SUMBER di tab Pelajaran Agent
const SMO_COLS = { date: 'Tanggal', title: 'Judul', angle: 'Angle/POV', trigger: 'Pemicu', research: 'Bahan Riset', flow: 'Alur Isi',
  hook: 'Hook', format: 'Format', urgency: 'Urgensi', sources: 'Sumber', status: 'Status', brief: 'Brief', rev: 'Revisi' };
function smoSrc_(src) { return src === 'nsp' || src === 'fp' ? src : 'sp'; }
function smoSheet_(src) {
  const names = IDE_TABS[smoSrc_(src)], b = kkBook_();
  for (let i = 0; i < names.length; i++) { const sh = b.getSheetByName(names[i]); if (sh) return sh; }
  const id = IDE_SHEET_ID[smoSrc_(src)];
  if (id != null) { const byId = b.getSheets().filter(function (x) { return x.getSheetId() === id; })[0]; if (byId) return byId; }
  throw new Error('Tab "' + names[0] + '" nggak ketemu');
}
function smoCols_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h).trim().toLowerCase(); }), c = {};
  Object.keys(SMO_COLS).forEach(function (k) { const i = head.indexOf(SMO_COLS[k].toLowerCase()); if (i >= 0) c[k] = i; });
  if (c.title == null) throw new Error('Kolom Judul nggak ketemu di ' + sh.getName());
  return c;
}
function smoRead_(from, src) {
  const sh = smoSheet_(src), last = sh.getLastRow();
  if (last < 2) return [];
  const c = smoCols_(sh), w = sh.getLastColumn(), rng = sh.getRange(2, 1, last - 1, w), raw = rng.getValues(), disp = rng.getDisplayValues(), out = [];
  for (let i = 0; i < raw.length; i++) {
    const g = function (k) { return c[k] == null ? '' : String(disp[i][c[k]] || '').trim(); };
    const title = g('title');
    if (!title) continue;
    const d = c.date == null ? '' : (date_(raw[i][c.date]) || date_(disp[i][c.date]) || '');
    if (from && d && d < from) continue;
    out.push({ row: i + 2, date: d, title: title, angle: g('angle'), trigger: g('trigger'), research: g('research'), flow: g('flow'),
      hook: g('hook'), format: g('format'), urgency: g('urgency'), sources: g('sources'), status: g('status'), brief: g('brief'), rev: g('rev') });
  }
  return out;
}
function smoStatus_(ref, status, src) {
  const sh = smoSheet_(src), c = smoCols_(sh);
  if (c.status == null) throw new Error('Kolom Status nggak ada di ' + sh.getName());
  let row = Number(ref && ref.row) || 0;
  const titleAt = function (r) { return r >= 2 && r <= sh.getLastRow() ? String(sh.getRange(r, c.title + 1).getDisplayValue()).trim() : ''; };
  if (titleAt(row) !== String(ref.title || '').trim()) { // baris geser → cari pakai judul
    const t = sh.getRange(2, c.title + 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues();
    row = 0;
    for (let i = 0; i < t.length; i++) if (String(t[i][0]).trim() === String(ref.title || '').trim()) { row = i + 2; break; }
    if (!row) throw new Error('notfound: ide "' + ref.title + '" nggak ketemu di ' + sh.getName());
  }
  sh.getRange(row, c.status + 1).setValue(status || '');
}
// cari baris ide (pakai nomor baris, kalau geser cari pakai judul)
function smoFindRow_(sh, c, ref) {
  let row = Number(ref && ref.row) || 0;
  const titleAt = function (r) { return r >= 2 && r <= sh.getLastRow() ? String(sh.getRange(r, c.title + 1).getDisplayValue()).trim() : ''; };
  if (titleAt(row) === String(ref.title || '').trim()) return row;
  const t = sh.getRange(2, c.title + 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues();
  for (let i = 0; i < t.length; i++) if (String(t[i][0]).trim() === String(ref.title || '').trim()) return i + 2;
  throw new Error('notfound: ide "' + ref.title + '" nggak ketemu di ' + sh.getName());
}
// Edit ide (koreksi arah konten) dari web: cuma buat sumber yang punya Content Writer (SP & FP).
// Judul cuma boleh diganti selama brief belum ada (brief dicocokkan ke Doc pakai judul).
// Perubahan dicatet di Pelajaran Agent (JENIS "ide") biar agent riset belajar arah yang dimau.
const SMO_EDITABLE = ['title', 'angle', 'hook', 'flow', 'format', 'research'];
const SMO_LBL = { title: 'Judul', angle: 'Angle/POV', hook: 'Hook', flow: 'Alur Isi', format: 'Format', research: 'Bahan Riset' };
function smoEdit_(ref, fields, src) {
  src = smoSrc_(src);
  if (BRIEF_SRC.indexOf(src) < 0) return { ok: false, error: 'edit_src: edit ide belum bisa buat sumber ini' };
  const sh = smoSheet_(src), c = smoCols_(sh), row = smoFindRow_(sh, c, ref), w = sh.getLastColumn();
  const cur = sh.getRange(row, 1, 1, w).getDisplayValues()[0], get = function (k) { return c[k] == null ? '' : String(cur[c[k]] || ''); };
  const briefNow = String(get('brief')).trim(), changed = [];
  fields = fields || {};
  SMO_EDITABLE.forEach(function (k) {
    if (fields[k] == null || c[k] == null) return;
    const nv = String(fields[k]).replace(/\r/g, '').trim(), ov = get(k).trim();
    if (nv === ov) return;
    if (k === 'format' && /^(proses|revisi)/i.test(briefNow)) throw new Error('edit_format: format nggak bisa diganti pas brief lagi dibikin/direvisi');
    if (k === 'title') {
      if (!nv) throw new Error('edit_title: judul nggak boleh kosong');
      if (briefNow) throw new Error('edit_title: judul nggak bisa diganti karena brief-nya udah ada/diminta');
    }
    const cell = sh.getRange(row, c[k] + 1);
    if (cell.getDataValidation()) cell.clearDataValidations();
    cell.setValue(nv);
    changed.push({ k: k, o: ov, n: nv });
  });
  if (!changed.length) return { ok: true, changed: 0 };
  SpreadsheetApp.flush();
  const title = changed.filter(function (x) { return x.k === 'title'; }).map(function (x) { return x.n; })[0] || get('title');
  const detail = changed.map(function (x) { return SMO_LBL[x.k] + ':\n- ' + (x.o || '(kosong)').slice(0, 400) + '\n+ ' + x.n.slice(0, 400); }).join('\n');
  try { pelLog_(PEL_SRC[src], 'ide', title, detail); } catch (e) {}
  return { ok: true, changed: changed.length, title: title, summary: changed.map(function (x) { return SMO_LBL[x.k]; }).join(', ') };
}
// Tombol "Bikin Brief": nulis "antri · <waktu>" di kolom Brief (L). Agent Content Writer cuma ngerjain baris "antri".
// Isi kolom Brief: kosong | antri · … | proses · … | gagal: … | <link brief> — <Jenis>
function smoBrief_(ref, action, src) {
  src = smoSrc_(src);
  if (BRIEF_SRC.indexOf(src) < 0) return { ok: false, error: 'brief_status: Bikin Brief cuma buat Ide SP & Ide FP' };
  const sh = smoSheet_(src), c = smoCols_(sh);
  if (c.brief == null) { // kolom Brief belum ada → pakai kolom L
    const L = 12, h = String(sh.getRange(1, L).getDisplayValue()).trim();
    if (h && h.toLowerCase() !== 'brief') throw new Error('Kolom L di ' + sh.getName() + ' udah dipakai "' + h + '", bukan Brief');
    sh.getRange(1, L).setValue('Brief');
    c.brief = L - 1;
  }
  const row = smoFindRow_(sh, c, ref), cell = sh.getRange(row, c.brief + 1), cur = String(cell.getDisplayValue()).trim(), low = cur.toLowerCase();
  // kolom Brief teks bebas: buang dropdown yang kebawa dari kolom Status (bikin setValue ditolak)
  if (cell.getDataValidation()) cell.clearDataValidations();
  if (action === 'cancel') {
    if (low.indexOf('antri') !== 0) return { ok: false, error: 'brief_busy: brief udah nggak di antrian (' + (cur || 'kosong') + ')', brief: cur };
    cell.setValue('');
    return { ok: true, brief: '' };
  }
  const st = c.status == null ? '' : String(sh.getRange(row, c.status + 1).getDisplayValue()).trim().toLowerCase();
  if (st !== 'ambil' && st !== 'bank') return { ok: false, error: 'brief_status: ide ini belum "ambil"', brief: cur };
  if (action === 'redo') { // bikin ulang (mis. format diganti): brief lama tetap di Doc, kolom Brief balik jadi antrian
    if (!/https?:\/\//.test(cur) || /^(antri|proses|revisi)/.test(low)) return { ok: false, error: 'brief_busy: brief lagi diproses, tunggu beres dulu', brief: cur };
    // koreksi format-nya udah dicatet smoEdit_ (JENIS "ide"), jadi di sini nggak dicatet lagi
  } else if (cur && low.indexOf('gagal') !== 0) return { ok: true, brief: cur }; // udah antri / proses / jadi → biarin
  const v = 'antri · ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  cell.setValue(v);
  SpreadsheetApp.flush();
  return { ok: true, brief: v, fired: briefFire_(src) };
}
// Colek agent Content Writer biar langsung jalan (API trigger routine Claude).
// Isi di Properti skrip: BRIEF_FIRE_URL (URL /fire dari claude.ai/code/routines) + BRIEF_FIRE_TOKEN (sk-ant-oat01-…).
// Agent FP: BRIEF_FIRE_URL_FP (+ BRIEF_FIRE_TOKEN_FP; kalau kosong pakai BRIEF_FIRE_TOKEN).
// Kosong → nggak nyolek, antrian tetap dikerjain run per jam. Jeda min. 2 menit antar colekan biar agent nggak jalan dobel.
function briefFire_(src) {
  const fp = smoSrc_(src) === 'fp', pr = PropertiesService.getScriptProperties();
  const url = pr.getProperty(fp ? 'BRIEF_FIRE_URL_FP' : 'BRIEF_FIRE_URL'), tok = (fp && pr.getProperty('BRIEF_FIRE_TOKEN_FP')) || pr.getProperty('BRIEF_FIRE_TOKEN');
  if (!url || !tok) return 'off';
  const cache = CacheService.getScriptCache(), ck = fp ? 'brief_fired_fp' : 'brief_fired';
  if (cache.get(ck)) return 'soon'; // baru dicolek, run itu bakal ngambil antrian ini juga / run berikutnya
  try {
    const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + tok, 'anthropic-version': '2023-06-01', 'anthropic-beta': 'experimental-cc-routine-2026-04-01' },
      payload: JSON.stringify({ text: 'Dipicu tombol Bikin Brief di TIMELINE KALENDER.' }) });
    const code = r.getResponseCode();
    if (code >= 200 && code < 300) { cache.put(ck, '1', 120); return 'ok'; }
    console.warn('briefFire_ HTTP ' + code + ': ' + r.getContentText().slice(0, 300));
    return 'err';
  } catch (err) { console.warn('briefFire_: ' + err); return 'err'; }
}

// ===================== BRIEF (Doc "Brief Konten SMO Shoe Police") =====================
// Brief = 1 Heading 2 (judul) + semua paragraf di bawahnya sampai heading 1/2 berikutnya, di tab sesuai link kolom Brief.
// Isinya dikirim/diterima sebagai teks: **tebal**, link polos / [teks](url). Edit dari app nulis ulang paragrafnya di Doc.
const BRIEF_DOC_ID = '108W3MvSjq_1ySIomf8xUeq5x7DrFxFLFymzRlDt_YHY';
const BRIEF_DOC_FP_ID = '1PTcngtRnlN-UBSZEkTukWPnwbO58hiP4JkdVvDpuJBI'; // "Brief Konten FP femme_police" (ID Doc diambil dari link di kolom Brief)
function izinDocs() { Logger.log('Doc brief: ' + DocumentApp.openById(BRIEF_DOC_ID).getName() + ' · ' + DocumentApp.openById(BRIEF_DOC_FP_ID).getName()); }
function brNorm_(t) { return String(t || '').toLowerCase().replace(/[“”"'‘’`]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }
function briefCell_(ref, src) {
  src = smoSrc_(src);
  if (BRIEF_SRC.indexOf(src) < 0) throw new Error('brief_none: sumber ide ini nggak punya brief');
  const sh = smoSheet_(src), c = smoCols_(sh);
  if (c.brief == null) throw new Error('brief_none: kolom Brief belum ada');
  const row = smoFindRow_(sh, c, ref), v = String(sh.getRange(row, c.brief + 1).getDisplayValue()).trim();
  const m = v.match(/https?:\/\/docs\.google\.com\/document\/d\/([\w-]+)[^\s|]*/);
  if (!m) throw new Error('brief_none: ide ini belum punya brief (' + (v || 'kolom Brief kosong') + ')');
  const tab = (m[0].match(/[?&]tab=([\w.]+)/) || [])[1] || '';
  return { src: src, sh: sh, c: c, row: row, val: v, url: m[0], docId: m[1], tabId: tab, title: String(sh.getRange(row, c.title + 1).getDisplayValue()).trim() };
}
function briefBody_(docId, tabId) {
  const doc = DocumentApp.openById(docId);
  let tab = null;
  if (tabId && doc.getTab) { try { tab = doc.getTab(tabId); } catch (e) {} }
  if (tab) return { body: tab.asDocumentTab().getBody(), tabName: tab.getTitle() };
  return { body: doc.getBody(), tabName: '' };
}
function briefHead_(el) {
  const t = el.getType();
  if (t !== DocumentApp.ElementType.PARAGRAPH) return '';
  const h = el.asParagraph().getHeading(), H = DocumentApp.ParagraphHeading;
  return h === H.HEADING1 ? 'h1' : h === H.HEADING2 ? 'h2' : '';
}
// cari heading 2 brief: judul sama persis (abaikan huruf besar/kecil & tanda kutip) → judul mirip
function briefFind_(body, title) {
  const n = body.getNumChildren(), want = brNorm_(title), wt = want.split(' ');
  let best = -1, bestS = 0;
  for (let i = 0; i < n; i++) {
    const el = body.getChild(i);
    if (briefHead_(el) !== 'h2') continue;
    const h = brNorm_(el.asParagraph().getText());
    if (!h) continue;
    if (h === want) return i;
    const ht = h.split(' '), inter = wt.filter(function (w) { return ht.indexOf(w) >= 0; }).length, sc = inter / Math.max(wt.length, ht.length);
    if (sc > bestS) { bestS = sc; best = i; }
  }
  return bestS >= 0.6 ? best : -1;
}
function briefEnd_(body, start) {
  const n = body.getNumChildren();
  let i = start + 1;
  while (i < n && !briefHead_(body.getChild(i))) i++;
  return i; // indeks pertama SETELAH brief
}
function brRunsMd_(txt) { // Text → md (**tebal**, link)
  const s = txt.getText();
  if (!s) return '';
  const idx = txt.getTextAttributeIndices();
  let out = '';
  for (let k = 0; k < idx.length; k++) {
    const a = idx[k], b = k + 1 < idx.length ? idx[k + 1] : s.length, part = s.slice(a, b);
    if (!part) continue;
    const url = txt.getLinkUrl(a), bold = txt.isBold(a);
    if (url && part.trim()) out += (part.trim() === url ? part : '[' + part + '](' + url + ')');
    else if (bold && part.trim()) { const lead = part.match(/^\s*/)[0], trail = part.match(/\s*$/)[0]; out += lead + '**' + part.trim() + '**' + trail; }
    else out += part;
  }
  return out.replace(/\*\*\*\*/g, '');
}
function brElMd_(el) {
  const T = DocumentApp.ElementType, t = el.getType();
  if (t === T.PARAGRAPH || t === T.LIST_ITEM) return [brRunsMd_(el.editAsText())];
  if (t === T.TABLE) { const tb = el.asTable(), o = []; for (let r = 0; r < tb.getNumRows(); r++) { const row = tb.getRow(r), cells = []; for (let c = 0; c < row.getNumCells(); c++) cells.push(row.getCell(c).getText().replace(/\n/g, ' ')); o.push(cells.join(' | ')); } return o; }
  return [];
}
function brHash_(md) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, md, Utilities.Charset.UTF_8).map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('').slice(0, 16); }
function briefLocate_(ref, src) {
  const bc = briefCell_(ref, src), bb = briefBody_(bc.docId, bc.tabId), i = briefFind_(bb.body, bc.title);
  if (i < 0) throw new Error('brief_notfound: brief "' + bc.title + '" nggak ketemu di tab ' + (bb.tabName || 'Doc') + ' (judulnya mungkin diganti di Doc)');
  const end = briefEnd_(bb.body, i);
  let lines = [];
  for (let k = i + 1; k < end; k++) lines = lines.concat(brElMd_(bb.body.getChild(k)));
  while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
  while (lines.length && !lines[0].trim()) lines.shift();
  const md = lines.join('\n');
  return { bc: bc, body: bb.body, tabName: bb.tabName, at: i, end: end, md: md, hash: brHash_(md), heading: bb.body.getChild(i).asParagraph().getText().trim() };
}
function briefRead_(ref, src) {
  const L = briefLocate_(ref, src);
  return { title: L.heading, tab: L.tabName, md: L.md, hash: L.hash, url: L.bc.url };
}
// satu baris md → teks polos + rentang tebal & link
function brParse_(line) {
  let text = '';
  const bold = [], link = [], re = /\*\*([^*]+?)\*\*|\[([^\]]+)\]\((https?:[^)\s]+)\)|(https?:\/\/[^\s)]+)/g;
  let last = 0, m;
  while ((m = re.exec(line))) {
    text += line.slice(last, m.index);
    const s0 = text.length;
    if (m[1] != null) { text += m[1]; bold.push([s0, text.length - 1]); }
    else if (m[2] != null) { text += m[2]; link.push([s0, text.length - 1, m[3]]); }
    else { text += m[4]; link.push([s0, text.length - 1, m[4]]); }
    last = re.lastIndex;
  }
  text += line.slice(last);
  return { text: text, bold: bold, link: link };
}
function briefSave_(ref, md, base, src) {
  md = String(md || '').replace(/\r/g, '');
  if (!md.trim()) throw new Error('brief_empty: brief nggak boleh kosong');
  const L = briefLocate_(ref, src);
  if (base && base !== L.hash) return { ok: false, error: 'brief_conflict: brief di Doc baru aja berubah', hash: L.hash };
  const body = L.body;
  if (L.end >= body.getNumChildren()) body.appendParagraph(''); // Doc wajib diakhiri paragraf
  for (let k = L.end - 1; k > L.at; k--) body.removeChild(body.getChild(k));
  const lines = md.split('\n');
  for (let k = 0; k < lines.length; k++) {
    const r = brParse_(lines[k]), para = body.insertParagraph(L.at + 1 + k, r.text);
    para.setHeading(DocumentApp.ParagraphHeading.NORMAL);
    if (!r.text) continue;
    const t = para.editAsText();
    t.setBold(false); t.setLinkUrl(null);
    r.bold.forEach(function (b) { if (b[1] >= b[0]) t.setBold(b[0], b[1], true); });
    r.link.forEach(function (b) { if (b[1] >= b[0]) t.setLinkUrl(b[0], b[1], b[2]); });
  }
  body.insertParagraph(L.at + 1 + lines.length, ''); // jarak ke brief berikutnya
  try { pelLog_(PEL_SRC[L.bc.src], 'edit', L.bc.title, brDiff_(L.md, md)); } catch (e) {}
  let h = '';
  try { h = briefLocate_(ref, src).hash; } catch (e) {}
  return { ok: true, hash: h };
}
function brDiff_(a, b) {
  const A = a.split('\n').map(function (x) { return x.trim(); }).filter(Boolean), B = b.split('\n').map(function (x) { return x.trim(); }).filter(Boolean);
  const del = A.filter(function (x) { return B.indexOf(x) < 0; }), add = B.filter(function (x) { return A.indexOf(x) < 0; });
  const cut = function (arr, mark) { let o = '', n = 0; for (let i = 0; i < arr.length && o.length < 1400; i++) { o += mark + ' ' + arr[i].slice(0, 300) + '\n'; n++; } return o + (arr.length > n ? '(' + (arr.length - n) + ' baris lagi)\n' : ''); };
  return ('DIHAPUS:\n' + (del.length ? cut(del, '-') : '(nggak ada)\n') + 'DITAMBAH / DIGANTI JADI:\n' + (add.length ? cut(add, '+') : '(nggak ada)\n')).trim();
}
// Minta revisi: kolom Brief jadi "revisi · <waktu> | <link> — <Jenis>", catatannya di kolom Revisi, terus colek agent
function briefRevise_(ref, note, src) {
  note = String(note || '').trim();
  if (!note) throw new Error('brief_note: catatan revisi kosong');
  const bc = briefCell_(ref, src), low = bc.val.toLowerCase();
  if (/^(proses revisi|revisi)/.test(low)) return { ok: false, error: 'brief_busy: revisi sebelumnya belum beres', brief: bc.val };
  const linkPart = bc.val.slice(bc.val.indexOf('http'));
  let revCol = bc.c.rev;
  if (revCol == null) { revCol = bc.sh.getLastColumn(); bc.sh.getRange(1, revCol + 1).setValue('Revisi'); }
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), v = 'revisi · ' + now + ' | ' + linkPart;
  const rc = bc.sh.getRange(bc.row, revCol + 1);
  if (rc.getDataValidation()) rc.clearDataValidations();
  rc.setValue(note);
  bc.sh.getRange(bc.row, bc.c.brief + 1).setValue(v);
  SpreadsheetApp.flush();
  bumpRev_();
  try { pelLog_(PEL_SRC[bc.src], 'revisi', bc.title, note); } catch (e) {}
  return { ok: true, brief: v, fired: briefFire_(bc.src) };
}

// ===================== PELAJARAN AGENT =====================
// Tab "Pelajaran Agent" (DASHBOARD): log feedback mentah (edit brief, minta revisi, alasan skip). STATUS baru → dipakai (diisi agent).
// Tab "Aturan Agent": aturan singkat hasil rangkuman agent. AKTIF ya | dihapus (dihapus dari app = agent nggak boleh bikin lagi).
const PEL_TAB = 'Pelajaran Agent', PEL_HEAD = ['TANGGAL', 'SUMBER', 'JENIS', 'JUDUL', 'DETAIL', 'STATUS'];
const ATR_TAB = 'Aturan Agent', ATR_HEAD = ['ID', 'UNTUK', 'ATURAN', 'ALASAN', 'DIBUAT', 'AKTIF'];
function pelTab_(name, head) {
  const b = kkBook_();
  let sh = b.getSheetByName(name);
  if (!sh) { sh = b.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function pelLog_(src, kind, title, detail) {
  kind = String(kind || '').toLowerCase();
  if (['edit', 'revisi', 'skip', 'ambil', 'ide'].indexOf(kind) < 0) throw new Error('jenis feedback nggak dikenal');
  const sh = pelTab_(PEL_TAB, PEL_HEAD);
  sh.appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), src, kind, String(title || '').slice(0, 200), String(detail || '').slice(0, 3000), 'baru']);
}
function pelRead_() {
  const b = kkBook_(), P = b.getSheetByName(PEL_TAB), A = b.getSheetByName(ATR_TAB), log = [], rules = [];
  if (P && P.getLastRow() > 1) {
    const n = P.getLastRow() - 1, from = Math.max(2, P.getLastRow() - 59), v = P.getRange(from, 1, P.getLastRow() - from + 1, 6).getDisplayValues();
    v.forEach(function (r) { log.push({ at: r[0], src: r[1], kind: r[2], title: r[3], detail: r[4], status: r[5] }); });
    log.reverse();
    log.total = n;
  }
  if (A && A.getLastRow() > 1) A.getRange(2, 1, A.getLastRow() - 1, 6).getDisplayValues().forEach(function (r, i) {
    if (String(r[2]).trim()) rules.push({ row: i + 2, id: r[0], untuk: r[1], text: r[2], why: r[3], at: r[4], aktif: String(r[5]).trim().toLowerCase() || 'ya' });
  });
  return { log: log, rules: rules, pending: log.filter(function (x) { return x.status === 'baru'; }).length };
}
function ruleAdd_(untuk, text) {
  text = String(text || '').trim();
  if (!text) throw new Error('aturan kosong');
  const ok = ['brief', 'riset SP', 'riset NSP', 'brief FP', 'riset FP', 'semua'];
  if (ok.indexOf(untuk) < 0) untuk = 'semua';
  const sh = pelTab_(ATR_TAB, ATR_HEAD), id = 'u' + Date.now().toString(36);
  sh.appendRow([id, untuk, text.slice(0, 300), 'Ditambah manual dari TIMELINE KALENDER', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), 'ya']);
  return { ok: true, id: id };
}
function ruleDel_(id, text) {
  const sh = kkBook_().getSheetByName(ATR_TAB);
  if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  for (let i = 0; i < v.length; i++) {
    if ((id && String(v[i][0]).trim() === String(id)) || (!id && String(v[i][2]).trim() === String(text || '').trim())) { sh.getRange(i + 2, 6).setValue('dihapus'); return; }
  }
}

// ===================== BRAND DEAL (tab SOW BRAND DEAL: 1 baris = 1 deal) =====================
const SOW_TAB = 'SOW BRAND DEAL';
const SOW_MAP = { bulan: 'BULAN', brand: 'BRAND', artikel: 'ARTIKEL', jml: 'JUMLAH SEPATU', barang: 'STATUS BARANG',
  car: 'CAROUSEL', stCar: 'STATUS CAROUSEL', vp: 'VIDEO PENDEK', stVp: 'STATUS VIDEO PENDEK', vpj: 'VIDEO PANJANG', stVpj: 'STATUS VIDEO PANJANG', sto: 'STORY', stSto: 'STATUS STORY',
  aff: 'AFFILIATE', stAff: 'STATUS AFFILIATE', ket: 'KETERANGAN', id: 'ID' };
function sowSheet_() { const sh = kkBook_().getSheetByName(SOW_TAB); if (!sh) throw new Error('sow_tab: tab "' + SOW_TAB + '" nggak ketemu'); return sh; }
function sowCols_(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function (x) { return String(x).trim().toUpperCase(); }), c = {};
  Object.keys(SOW_MAP).forEach(function (k) { const i = h.indexOf(SOW_MAP[k]); if (i >= 0) c[k] = i; });
  if (c.id == null || c.brand == null) throw new Error('sow_head: header ID / BRAND nggak ada di tab ' + SOW_TAB);
  c._w = h.length; return c;
}
function sowMonth_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM');
  const t = String(v || '').trim(), m = t.match(/^(\d{4})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  const B = ['januari', 'februari', 'maret', 'april', 'mei', 'juni', 'juli', 'agustus', 'september', 'oktober', 'november', 'desember'], w = t.toLowerCase().split(/\s+/);
  const bi = B.findIndex(function (b) { return w[0] && b.indexOf(w[0].slice(0, 3)) === 0; });
  return bi >= 0 && /^\d{4}$/.test(w[1] || '') ? w[1] + '-' + ('0' + (bi + 1)).slice(-2) : '';
}
function sowRead_() {
  const sh = sowSheet_(), c = sowCols_(sh), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const raw = sh.getRange(2, 1, n, c._w).getValues(), disp = sh.getRange(2, 1, n, c._w).getDisplayValues(), out = [];
  for (let i = 0; i < n; i++) {
    const g = function (k) { return c[k] == null ? '' : String(disp[i][c[k]]).trim(); };
    if (!g('brand') && !g('id')) continue;
    const o = { row: i + 2 };
    Object.keys(SOW_MAP).forEach(function (k) { o[k] = g(k); });
    o.bulan = c.bulan == null ? '' : sowMonth_(raw[i][c.bulan]);
    out.push(o);
  }
  return out;
}
function sowRow_(sh, c, id) {
  const n = sh.getLastRow() - 1; if (n < 1 || !id) return -1;
  const v = sh.getRange(2, c.id + 1, n, 1).getDisplayValues();
  for (let i = 0; i < n; i++) if (String(v[i][0]).trim() === String(id)) return i + 2;
  return -1;
}
function sowVal_(k, v) {
  v = v == null ? '' : String(v).trim();
  if (k === 'bulan') { const m = sowMonth_(v); return m ? new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)) - 1, 1) : ''; }
  if (['jml', 'car', 'vp', 'vpj', 'sto', 'aff'].indexOf(k) >= 0) return v === '' ? '' : (isNaN(Number(v)) ? v : Number(v));
  return v;
}
function sowAdd_(rec) {
  rec = rec || {};
  if (!String(rec.brand || '').trim()) throw new Error('sow_brand: brand wajib diisi');
  const sh = sowSheet_(), c = sowCols_(sh), id = String(rec.id || ('sow' + Date.now().toString(36)));
  if (sowRow_(sh, c, id) > 0) return { ok: true, id: id, dup: true };
  const row = new Array(c._w).fill('');
  Object.keys(SOW_MAP).forEach(function (k) { if (c[k] != null && k !== 'id') row[c[k]] = sowVal_(k, rec[k]); });
  row[c.id] = id;
  sh.appendRow(row);
  return { ok: true, id: id };
}
function sowUpdate_(id, patch) {
  const sh = sowSheet_(), c = sowCols_(sh), r = sowRow_(sh, c, id);
  if (r < 0) throw new Error('sow_notfound: deal ' + id + ' nggak ketemu (mungkin dihapus di Sheet)');
  Object.keys(patch || {}).forEach(function (k) { if (c[k] != null && k !== 'id') sh.getRange(r, c[k] + 1).setValue(sowVal_(k, patch[k])); });
}
function sowDelete_(id) {
  const sh = sowSheet_(), c = sowCols_(sh), r = sowRow_(sh, c, id);
  if (r > 0) sh.deleteRow(r);
}


// ===================== ISI KONTEN (lihat file di SIAP UPLOAD + caption di BRIEF 2026) =====================
// Pencocokan nama file & caption SAMA dengan uploader/preflight (ops-pipeline-core): judul dinormalisasi,
// "Judul" = file utama, "Judul 1"/"Judul-2"/"Judul_3" = slide, "Judul Cover" = cover.
// Folder & Docs bisa diganti lewat Properti skrip: SIAP_UPLOAD_FOLDER_ID, BRIEF_MASTER_DOC_ID.
const SIAP_UPLOAD_FOLDER_ID = '1G9Y03U12GRHKtUR0kjvWL5hXrzqXGk7V', BRIEF_MASTER_DOC_ID = '1xLigBTT0Ite4ItD5MhazsUlyFO2n98GO-xsdXNdgFq8';
function isiProp_(k, d) { return PropertiesService.getScriptProperties().getProperty(k) || d; }
function isiNorm_(v) {
  return String(v == null ? '' : v).normalize('NFKC')
    .replace(/[‐‑‒–—―−]/g, '-').replace(/[‘’‚‛′´`]/g, "'").replace(/[“”„″]/g, '"').replace(/[×✕✖]/g, ' x ')
    .toLowerCase().replace(/\s+/g, ' ').trim().replace(/[.,;:!?]+$/, '').trim();
}
function isiFolder_() { return DriveApp.getFolderById(isiProp_('SIAP_UPLOAD_FOLDER_ID', SIAP_UPLOAD_FOLDER_ID)); }
function isiKonten_(title) {
  const target = isiNorm_(title);
  if (!target) throw new Error('isi: judul kosong');
  const folder = isiFolder_();
  // cari kasar pakai kata terpanjang di judul (Drive search nggak kenal normalisasi), terus saring ketat
  const kata = String(title).split(/[^0-9A-Za-zÀ-ÿ]+/).filter(function (w) { return w.length >= 2; }).sort(function (a, b) { return b.length - a.length; })[0] || String(title).trim();
  const it = folder.searchFiles("title contains '" + kata.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "' and trashed = false");
  const esc = target.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), numRe = new RegExp('^' + esc + '[\\s\\-_]+(\\d+)$', 'i'), cover = isiNorm_(target + ' Cover');
  const out = { main: [], slides: [], cover: [] };
  let n = 0;
  while (it.hasNext() && n < 200) {
    const f = it.next(); n++;
    const name = f.getName(), dot = name.lastIndexOf('.'), base = isiNorm_(dot > 0 ? name.slice(0, dot) : name);
    const o = { id: f.getId(), name: name, mime: f.getMimeType(), size: f.getSize(), upd: f.getLastUpdated().getTime() };
    if (base === target) out.main.push(o);
    else if (base === cover) out.cover.push(o);
    else { const m = base.match(numRe); if (m) { o.n = parseInt(m[1], 10); out.slides.push(o); } }
  }
  out.slides.sort(function (a, b) { return a.n - b.n; });
  const gaps = [];
  if (out.slides.length) { const max = out.slides[out.slides.length - 1].n; for (let i = 1; i <= max; i++) if (!out.slides.some(function (x) { return x.n === i; })) gaps.push(i); }
  let cap = null, capErr = '';
  try { cap = isiCaption_(target); } catch (err) { capErr = String(err).slice(0, 160); }
  return { ok: true, ver: SCRIPT_VER, files: out, gaps: gaps, caption: cap, captionError: capErr,
    folderUrl: 'https://drive.google.com/drive/folders/' + isiProp_('SIAP_UPLOAD_FOLDER_ID', SIAP_UPLOAD_FOLDER_ID) };
}
// semua blok "Tanggal Upload: ... Judul Konten: ... Caption + Hashtag: ..." di BRIEF 2026 (semua tab), di-cache selama dokumennya nggak berubah
function isiBriefMap_() {
  const id = isiProp_('BRIEF_MASTER_DOC_ID', BRIEF_MASTER_DOC_ID);
  const key = 'b26v2|' + DriveApp.getFileById(id).getLastUpdated().getTime();
  const hit = cacheGet_(key);
  if (hit) return JSON.parse(hit);
  const LABELS = ['tanggal upload:', 'judul konten:', 'thumbnail/cover:', 'segmen:', 'collaborator:', 'deskripsi youtube:', 'caption + hashtag:', 'isi konten:'];
  const map = {};
  const parse = function (text) {
    let buf = null, lab = null;
    const save = function () {
      if (!buf || !buf['judul konten:']) return;
      const j = buf['judul konten:'].join('\n').trim(); if (!j) return;
      const k = isiNorm_(j); if (map[k]) return;
      map[k] = { judul: j, cap: (buf['caption + hashtag:'] || []).join('\n').trim(), desc: (buf['deskripsi youtube:'] || []).join('\n').trim(), isi: (buf['isi konten:'] || []).join('\n').trim(),
        tgl: (buf['tanggal upload:'] || []).join(' ').trim() };
    };
    String(text).replace(/[\r\v]+/g, '\n').split('\n').forEach(function (line) {
      const b = line.trim(), bl = b.toLowerCase();
      if (bl.indexOf('tanggal upload:') === 0) { save(); buf = {}; lab = 'tanggal upload:'; buf[lab] = [b.slice(lab.length).trim()].filter(String); return; }
      const l = LABELS.filter(function (x) { return bl.indexOf(x) === 0; })[0];
      if (l && buf) { lab = l; buf[l] = buf[l] || []; const rest = b.slice(l.length).trim(); if (rest) buf[l].push(rest); }
      else if (lab && buf) buf[lab].push(b);
    });
    save();
  };
  const walk = function (tabs) { (tabs || []).forEach(function (t) { try { parse(t.asDocumentTab().getBody().getText()); } catch (e) {} walk(t.getChildTabs()); }); };
  const doc = DocumentApp.openById(id);
  if (doc.getTabs) walk(doc.getTabs()); else parse(doc.getBody().getText());
  try { cachePut_(key, JSON.stringify(map), 21600); } catch (e) {}
  return map;
}
function isiCaption_(target) { const m = isiBriefMap_(); return m[target] || null; }
// thumbnail 1 file (cuma file di folder SIAP UPLOAD), balikin data URI biar bisa dilihat tanpa login Google
function isiThumb_(id, sz) {
  id = String(id || ''); sz = Math.min(1600, Math.max(200, parseInt(sz, 10) || 800));
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('thumb: id nggak valid');
  const f = DriveApp.getFileById(id), fid = isiProp_('SIAP_UPLOAD_FOLDER_ID', SIAP_UPLOAD_FOLDER_ID);
  let ok = false; const ps = f.getParents(); while (ps.hasNext()) if (ps.next().getId() === fid) { ok = true; break; }
  if (!ok) throw new Error('thumb: file bukan dari folder SIAP UPLOAD');
  const key = 'th|' + id + '|' + sz + '|' + f.getLastUpdated().getTime();
  const hit = cacheGet_(key);
  if (hit) return { ok: true, src: hit, cached: true };
  const tok = ScriptApp.getOAuthToken(), h = { Authorization: 'Bearer ' + tok };
  const meta = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink&supportsAllDrives=true', { headers: h, muteHttpExceptions: true }).getContentText() || '{}');
  let blob = null;
  if (meta.thumbnailLink) {
    const r = UrlFetchApp.fetch(meta.thumbnailLink.replace(/=s\d+(-[a-z]+)?$/, '') + '=s' + sz, { headers: h, muteHttpExceptions: true });
    if (r.getResponseCode() === 200) blob = r.getBlob();
  }
  if (!blob && /^image\//.test(f.getMimeType()) && f.getSize() < 4 * 1024 * 1024) blob = f.getBlob();
  if (!blob) return { ok: false, error: 'thumbnail belum ada (Drive masih proses file-nya?)' };
  const src = 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  try { cachePut_(key, src, 21600); } catch (e) {}
  return { ok: true, src: src };
}

// ===================== UPLOAD SEKARANG (status Gagal → coba upload lagi) =====================
// Balikin STATUS <platform> ke "Acc", terus colek GitHub Actions di repo automation (ops-pipeline-core)
// bawa nomor baris + judul. Automation-nya ngeloloskan baris itu walau tanggalnya udah lewat.
// Isi di Properti skrip: GH_DISPATCH_TOKEN = token GitHub (fine-grained, repo ops-pipeline-core, izin Contents: Read and write)
//                        GH_DISPATCH_REPO  = oqaja/ops-pipeline-core (boleh kosong, default itu)
// CATATAN nggak disentuh — itu tempat automation nulis hasil/errornya.
const UPLOAD_PF = { YT: 'content-acc-yt', TT: 'content-acc-tt', IG: { SP: 'content-acc-ig-sp', NSP: 'content-acc-ig-nsp', FP: 'content-acc-ig-fp' } };
// ===================== STATUS DIUBAH KE "Acc" DARI KALENDER → COLEK PREFLIGHT =====================
// Edit dari kalender ditulis lewat script, jadi trigger onEdit (TriggerAccGithub.gs) di DASHBOARD nggak kepicu.
// Gantinya: tiap STATUS YT/IG/TT yang disimpan jadi "Acc", kirim event content-acc-* ke ops-pipeline-core,
// sama persis kayak onEdit. Preflight di sana yang ngecek kelengkapan (Acc -> Ready / Gagal).
// Pakai GH_DISPATCH_TOKEN yang sama dengan "Upload sekarang". Gagal nyolek nggak bikin simpan gagal:
// penyapu preflight (tiap ±10 menit) tetap bakal ngambil baris Acc-nya.
function ghDispatch_(ev, payload) {
  const pr = PropertiesService.getScriptProperties(), tok = pr.getProperty('GH_DISPATCH_TOKEN'), repo = pr.getProperty('GH_DISPATCH_REPO') || 'oqaja/ops-pipeline-core';
  if (!tok) throw new Error('GH_DISPATCH_TOKEN belum diisi di Properti skrip Apps Script');
  const r = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + '/dispatches', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' },
    payload: JSON.stringify({ event_type: ev, client_payload: payload || {} }) });
  const code = r.getResponseCode();
  if (code !== 204) throw new Error('HTTP ' + code + ': ' + r.getContentText().slice(0, 200));
}
function accFire_(sh, c, row, keys) {
  const pfs = ['YT', 'IG', 'TT'].filter(function (pf) { return keys.indexOf('st' + pf) >= 0 && c['st' + pf]; });
  if (!pfs.length) return;
  const v = sh.getRange(row, 1, 1, c._width).getDisplayValues()[0], g = function (k) { return c[k] ? String(v[c[k] - 1]).trim() : ''; };
  pfs.forEach(function (pf) {
    if (g('st' + pf).toLowerCase() !== 'acc') return;
    let ev = UPLOAD_PF[pf];
    if (pf === 'IG') { ev = ev[g('akun').toUpperCase()]; if (!ev) return; } // akun tanpa automation IG: biar preflight sapuan yang nandain
    try { ghDispatch_(ev, { from: 'timeline-kalender-acc' }); }
    catch (err) { console.warn('accFire_ ' + ev + ' baris ' + row + ': ' + err); }
  });
}

function uploadNow_(ref, pf) {
  pf = String(pf || '').toUpperCase();
  if (!UPLOAD_PF[pf]) throw new Error('upload_now: ' + (pf === 'FB' ? 'Facebook belum diurus automation, upload manual dulu' : 'platform tidak dikenal'));
  const pr = PropertiesService.getScriptProperties(), tok = pr.getProperty('GH_DISPATCH_TOKEN'), repo = pr.getProperty('GH_DISPATCH_REPO') || 'oqaja/ops-pipeline-core';
  if (!tok) throw new Error('upload_now: GH_DISPATCH_TOKEN belum diisi di Properti skrip Apps Script');
  const sh = kkSheet_(), c = kkCols_(sh), row = kkFind_(sh, c, ref);
  if (row === -2) throw new Error('upload_now: ada lebih dari satu baris "' + ref.title + '" di tanggal ' + ref.date);
  if (row < 0) throw new Error('upload_now: baris "' + ref.title + '" nggak ketemu, tarik ulang data dulu');
  if (!c['st' + pf]) throw new Error('upload_now: kolom STATUS ' + pf + ' nggak ada');
  const v = sh.getRange(row, 1, 1, c._width).getDisplayValues()[0], g = function (k) { return c[k] ? String(v[c[k] - 1]).trim() : ''; };
  const st = g('st' + pf), title = g('title');
  if (st.toLowerCase() !== 'gagal') return { ok: false, error: 'upload_now: status ' + pf + ' sekarang "' + (st || 'kosong') + '", bukan Gagal', st: st };
  if (g('id' + pf)) throw new Error('upload_now: POST ID ' + pf + ' udah keisi (' + g('id' + pf) + '), kosongin dulu kalau mau upload ulang');
  if (pf !== 'IG' && g('production') !== '✅') throw new Error('upload_now: PRODUCTION belum ✅');
  let ev = UPLOAD_PF[pf];
  if (pf === 'IG') { ev = ev[g('akun').toUpperCase()]; if (!ev) throw new Error('upload_now: akun "' + g('akun') + '" nggak punya automation IG'); }
  sh.getRange(row, c['st' + pf]).setValue('Acc');
  SpreadsheetApp.flush();
  bumpRev_();
  let fired = 'err', info = '';
  try {
    const r = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + '/dispatches', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' },
      payload: JSON.stringify({ event_type: ev, client_payload: { row: String(row), title: title, pf: pf, from: 'timeline-kalender' } }) });
    const code = r.getResponseCode();
    if (code === 204) fired = 'ok'; else { info = 'HTTP ' + code; console.warn('uploadNow_ ' + info + ': ' + r.getContentText().slice(0, 300)); }
  } catch (err) { info = String(err).slice(0, 120); console.warn('uploadNow_: ' + err); }
  if (fired !== 'ok') { // GitHub nggak kesolek → balikin ke Gagal biar tombolnya bisa diklik lagi (tanpa colekan, IG tanggal lewat nggak bakal keambil)
    sh.getRange(row, c['st' + pf]).setValue('Gagal');
    SpreadsheetApp.flush();
    bumpRev_();
    return { ok: false, error: 'upload_now: gagal nyolek GitHub (' + (info || 'error') + '), cek GH_DISPATCH_TOKEN. Status tetap Gagal.' };
  }
  return { ok: true, st: 'Acc', row: row, fired: fired };
}

// ===================== TO-DO MANUAL (tab TODO) =====================
const TODO_HEAD = ['ID', 'TANGGAL', 'ORANG', 'TUGAS', 'SELESAI', 'CATATAN', 'DIUBAH'];
function todoSheet_() {
  let s = sh_('TODO');
  if (!s) {
    s = SpreadsheetApp.getActive().insertSheet('TODO');
    s.getRange(1, 1, 1, TODO_HEAD.length).setValues([TODO_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function readTodo_() {
  const s = todoSheet_(), last = s.getLastRow(), out = [];
  if (last < 2) return out;
  const raw = s.getRange(2, 1, last - 1, 6).getValues(), disp = s.getRange(2, 1, last - 1, 6).getDisplayValues();
  for (let i = 0; i < raw.length; i++) {
    const text = String(disp[i][3] || '').trim(), date = date_(raw[i][1]) || date_(disp[i][1]);
    if (!text || !date) continue;
    let id = String(disp[i][0] || '').trim();
    if (!id) { id = newId_(); s.getRange(i + 2, 1).setValue(id); }
    out.push({ id: id, date: date, who: String(disp[i][2] || '').trim(), text: text, done: String(disp[i][4] || '').trim() === '✅', note: String(disp[i][5] || '').trim() });
  }
  return out;
}
function todoRow_(id) {
  const s = todoSheet_(), last = s.getLastRow();
  if (last < 2) return -1;
  const ids = s.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function todoUpsert_(t) {
  if (!t || !t.id || !t.text || !t.date) throw new Error('to-do butuh tugas & tanggal');
  const s = todoSheet_(), r = todoRow_(t.id), row = r > 0 ? r : s.getLastRow() + 1;
  const rng = s.getRange(row, 1, 1, TODO_HEAD.length);
  rng.setNumberFormat('@');
  rng.setValues([[t.id, t.date, t.who || '', t.text, t.done ? '✅' : '', t.note || '', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')]]);
}
function todoDelete_(id) { const r = todoRow_(id); if (r > 0) todoSheet_().deleteRow(r); }
function delOpsi_(list, value) {
  const l = String(list || '').trim().toLowerCase(), v = String(value || '').trim().toLowerCase();
  const s = opsiSheet_();
  for (let r = s.getLastRow(); r >= 2; r--) {
    const row = s.getRange(r, 1, 1, 2).getDisplayValues()[0];
    if (String(row[0]).trim().toLowerCase() === l && String(row[1]).trim().toLowerCase() === v) s.deleteRow(r);
  }
}
function newId_() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

function read_() {
  const ks = sh_('KONTEN'), bs = sh_('BRAND');
  const c = cols_();
  const items = [];
  const last = ks.getLastRow();
  if (last > 1) {
    const rng = ks.getRange(2, 1, last - 1, c._width);
    const raw = rng.getValues(), disp = rng.getDisplayValues();
    disp.forEach(function (r, i) {
      const title = String(r[c.title - 1] || '').trim();
      const date = date_(raw[i][c.date - 1]);
      if (!title || !date) return;
      const it = {};
      Object.keys(FIELDS).forEach(function (k) { if (k !== 'updated') it[k] = String(r[c[k] - 1] || '').trim(); });
      const known = Object.keys(FIELDS).map(function (k) { return FIELDS[k]; });
      it.cols = {};
      c._head.forEach(function (h, j) { if (h && known.indexOf(h) < 0) it.cols[h] = String(r[j] || '').trim(); });
      it.title = title; it.date = date; it.type = typeId_(it.type);
      if (!it.id) { it.id = newId_(); ks.getRange(i + 2, c.id).setValue(it.id); } // baris yang diisi manual di sheet
      items.push(it);
    });
  }
  const brandColors = {};
  const bl = bs.getLastRow();
  if (bl > 1) {
    bs.getRange(2, 1, bl - 1, 2).getValues().forEach(function (r) {
      const b = String(r[0] || '').trim().toLowerCase(), col = String(r[1] || '').trim();
      if (b && /^#[0-9a-f]{6}$/i.test(col)) brandColors[b] = col;
    });
  }
  items.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return { items: items, brandColors: brandColors, options: readOpsi_() };
}

function rowOf_(id, c) {
  const ks = sh_('KONTEN'), last = ks.getLastRow();
  if (last < 2) return -1;
  const ids = ks.getRange(2, c.id, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function upsert_(it) {
  if (!it || !it.id || !it.title || !it.date) return;
  const ks = sh_('KONTEN'), c = cols_();
  Object.keys(it.cols || {}).forEach(function (h) { ensureCol_(c, h); });
  const r = rowOf_(it.id, c);
  const row = r > 0 ? r : ks.getLastRow() + 1;
  const range = ks.getRange(row, 1, 1, c._width);
  const vals = r > 0 ? range.getValues()[0] : new Array(c._width).fill('');
  Object.keys(FIELDS).forEach(function (k) {
    let v;
    if (k === 'updated') v = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    else if (k === 'type') v = JENIS[it.type] || 'Carousel';
    else v = it[k] == null ? '' : String(it[k]);
    vals[c[k] - 1] = v;
  });
  Object.keys(it.cols || {}).forEach(function (h) {
    const j = c._head.indexOf(String(h).trim().toUpperCase());
    if (j >= 0) vals[j] = it.cols[h] == null ? '' : String(it.cols[h]);
  });
  range.setNumberFormat('@'); // POST ID panjang jangan jadi angka
  range.setValues([vals]);
}
function pvUpdate_(id, changes, cols, prev, force) {
  const ks = sh_('KONTEN'), c = cols_();
  Object.keys(cols || {}).forEach(function (h) { ensureCol_(c, h); });
  const r = rowOf_(id, c);
  if (r < 0) throw new Error('notfound: preview ini sudah dihapus orang lain');
  const range = ks.getRange(r, 1, 1, c._width), disp = range.getDisplayValues()[0];
  const set = []; // [kolom, nilai baru, nilai lama yang dilihat pengguna, nama]
  Object.keys(changes || {}).forEach(function (k) {
    if (!FIELDS[k] || k === 'updated' || k === 'id') return;
    set.push([c[k], k === 'type' ? (JENIS[changes[k]] || 'Desain') : String(changes[k] == null ? '' : changes[k]), prev ? prev[k] : undefined, FIELDS[k], k]);
  });
  Object.keys(cols || {}).forEach(function (h) {
    const j = c._head.indexOf(String(h).trim().toUpperCase());
    if (j >= 0) set.push([j + 1, String(cols[h] == null ? '' : cols[h]), prev && prev.cols ? prev.cols[h] : undefined, h, 'col']);
  });
  if (prev && !force) {
    const clash = [];
    set.forEach(function (x) {
      if (x[2] === undefined) return;
      const k = x[4] === 'col' ? 'x' : x[4];
      if (conflicts_(k, disp[x[0] - 1], k === 'type' ? (JENIS[x[2]] || x[2]) : x[2], x[1])) clash.push({ k: x[4], col: x[3], cur: String(disp[x[0] - 1]).trim() });
    });
    if (clash.length) return { conflict: clash };
  }
  set.forEach(function (x) { ks.getRange(r, x[0]).setNumberFormat('@').setValue(x[1]); });
  ks.getRange(r, c.updated).setValue(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
  return r;
}
function remove_(id) { const c = cols_(); const r = rowOf_(id, c); if (r > 0) sh_('KONTEN').deleteRow(r); }
function color_(brand, color) {
  const b = String(brand || '').trim().toLowerCase();
  if (!b || !/^#[0-9a-f]{6}$/i.test(color)) return;
  const bs = sh_('BRAND'), last = bs.getLastRow();
  if (last > 1) {
    const names = bs.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < names.length; i++) {
      if (String(names[i][0]).trim().toLowerCase() === b) { bs.getRange(i + 2, 2).setValue(color); return; }
    }
  }
  bs.appendRow([b, color]);
}


// ===================== POST ID YT VIDEO PANJANG (otomatis dari "Shoe Police - Content Insights" > Landscape Videos) =====================
// Video Panjang diupload manual, jadi POST ID YT-nya diambil dari data insight. Aturan cocok:
//  1) baris KALENDER KONTEN: JENIS = Video Panjang, AKUN SP (atau kosong), POST ID YT kosong, TANGGAL <= hari ini
//  2) kandidat = video di Landscape Videos dengan tanggal (WIB) yang sama; kalau nggak ada, +1 hari asal judulnya mirip
//  3) >1 kandidat / >1 baris di tanggal itu -> dipasangkan berdasarkan jam terdekat ke JAM UP YT
//  4) 1 video cuma buat 1 baris, video yang Video ID-nya udah dipakai baris lain dilewatin
//  5) yang meragukan (jam jauh + judul nggak mirip) dilewatin, bukan ditebak
// Ketemu -> isi POST ID YT + STATUS YT = Uploaded. Jalan tiap jam (06-23 WIB) lewat pemicu "tiapJam" di Loader.
const YTL_SS_ID = '1bv0i1ZdjNg8emGRHZL4zUWt-2n6o68_ug-shuZOIWr8', YTL_TAB = 'Landscape Videos';
const YTL_BULAN = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, agu: 8, agt: 8, sep: 9, oct: 10, okt: 10, nov: 11, dec: 12, des: 12 };
function ytlWhen_(v) { // "07 Dec 2026 14:28" / Date -> {date:'yyyy-MM-dd', min}
  if (v instanceof Date) return { date: Utilities.formatDate(v, 'Asia/Jakarta', 'yyyy-MM-dd'), min: +Utilities.formatDate(v, 'Asia/Jakarta', 'H') * 60 + +Utilities.formatDate(v, 'Asia/Jakarta', 'm') };
  const m = String(v || '').trim().match(/^(\d{1,2})[\s\-\/]+([A-Za-z]{3})[A-Za-z]*[\s\-\/]+(\d{4})(?:[\sT,]+(\d{1,2})[:.](\d{2}))?/);
  if (!m || !YTL_BULAN[m[2].toLowerCase()]) return null;
  return { date: m[3] + '-' + String(YTL_BULAN[m[2].toLowerCase()]).padStart(2, '0') + '-' + String(m[1]).padStart(2, '0'), min: m[4] ? +m[4] * 60 + +m[5] : null };
}
function ytlJam_(v) { const m = String(v || '').match(/(\d{1,2})\s*[.,:]\s*(\d{2})/); return m ? +m[1] * 60 + +m[2] : null; }
function ytlTok_(s) {
  const stop = { yang: 1, dan: 1, ini: 1, itu: 1, buat: 1, dari: 1, kita: 1, the: 1, vs: 1, sama: 1, jadi: 1, bisa: 1, gak: 1, lebih: 1 };
  return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').split(' ').filter(function (w) { return w.length >= 3 && !stop[w]; });
}
function ytlSim_(a, b) {
  const A = ytlTok_(a), B = {}; ytlTok_(b).forEach(function (w) { B[w] = 1; });
  if (!A.length) return 0;
  const hit = A.filter(function (w) { return B[w] || Object.keys(B).some(function (x) { return x.length >= 5 && w.length >= 5 && (x.indexOf(w) === 0 || w.indexOf(x) === 0); }); }).length;
  return hit / Math.min(A.length, Math.max(1, Object.keys(B).length));
}
function ytlAddDay_(d, n) { const t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
function ytLongMatch_(dry) {
  const lk = LockService.getScriptLock();
  if (!lk.tryLock(20000)) return { ok: false, error: 'lagi ada proses lain, coba sebentar lagi' };
  try {
    // 1) video dari Landscape Videos
    const vs = SpreadsheetApp.openById(YTL_SS_ID).getSheetByName(YTL_TAB);
    if (!vs) throw new Error('Tab "' + YTL_TAB + '" nggak ketemu di Content Insights');
    const vh = vs.getRange(1, 1, 1, vs.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
    const ci = function (n) { return vh.indexOf(n); }, cT = ci('judul video'), cD = ci('tanggal upload'), cI = ci('video id');
    if (cT < 0 || cD < 0 || cI < 0) throw new Error('Kolom Judul Video / Tanggal Upload / Video ID nggak ketemu di ' + YTL_TAB);
    const vn = vs.getLastRow() - 1, vraw = vn > 0 ? vs.getRange(2, 1, vn, vh.length).getDisplayValues() : [];
    const vids = [];
    vraw.forEach(function (r) {
      const id = String(r[cI] || '').trim(), w = ytlWhen_(r[cD]);
      if (/^[\w-]{11}$/.test(id) && w) vids.push({ id: id, title: String(r[cT] || '').trim(), date: w.date, min: w.min });
    });
    // 2) baris KALENDER KONTEN
    const sh = kkSheet_(), c = kkCols_(sh), last = sh.getLastRow();
    if (!c.idYT || !c.type) throw new Error('Kolom POST ID YT / JENIS KONTEN nggak ketemu');
    const rng = sh.getRange(2, 1, Math.max(0, last - 1), c._width), raw = rng.getValues(), disp = rng.getDisplayValues();
    const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'), used = {}, need = [], vpDates = {};
    for (let i = 0; i < disp.length; i++) {
      const pid = String(disp[i][c.idYT - 1] || '').trim();
      const isVP = String(disp[i][c.type - 1] || '').trim().toLowerCase() === 'video panjang';
      if (isVP) { const dd = kkDate_(raw[i][c.date - 1]) || date_(disp[i][c.date - 1]); if (dd) vpDates[dd] = 1; }
      if (pid) { used[pid] = 1; const m = pid.match(/(?:v=|youtu\.be\/|shorts\/)([\w-]{11})/); if (m) used[m[1]] = 1; continue; }
      if (!isVP) continue;
      const akun = c.akun ? String(disp[i][c.akun - 1] || '').trim().toUpperCase() : '';
      if (akun && akun !== 'SP') continue;
      const date = kkDate_(raw[i][c.date - 1]) || date_(disp[i][c.date - 1]), title = String(disp[i][c.title - 1] || '').trim();
      if (!date || !title || date > today) continue;
      need.push({ row: i + 2, title: title, date: date, jam: c.jamYT ? ytlJam_(disp[i][c.jamYT - 1]) : null });
    }
    const free = vids.filter(function (v) { return !used[v.id]; });
    // 3) pasangkan per tanggal
    const byDate = {};
    need.forEach(function (n) { (byDate[n.date] = byDate[n.date] || []).push(n); });
    const filled = [], skipped = [], taken = {};
    Object.keys(byDate).sort().forEach(function (d) {
      const rows = byDate[d];
      let cands = free.filter(function (v) { return v.date === d && !taken[v.id]; }), plus1 = false;
      // nggak ada video di tanggal itu -> coba H+1 (tayang lewat tengah malam / mundur sehari).
      // Kalau H+1 punya baris Video Panjang sendiri, video H+1 cuma boleh dipakai kalau judulnya jelas mirip.
      if (!cands.length) { cands = free.filter(function (v) { return v.date === ytlAddDay_(d, 1) && !taken[v.id]; }); plus1 = true; }
      const p1Own = plus1 && vpDates[ytlAddDay_(d, 1)];
      const pairs = [];
      rows.forEach(function (r) {
        cands.forEach(function (v) {
          const sim = ytlSim_(r.title, v.title), dt = r.jam != null && v.min != null ? Math.abs(r.jam - v.min) : null;
          const ok = plus1 ? (sim >= 0.34 || (!p1Own && (sim >= 0.2 || (dt != null && dt <= 60))))
            : (sim >= 0.2 || (dt != null && dt <= 120) || (rows.length === 1 && cands.length === 1));
          if (ok) pairs.push({ r: r, v: v, sim: sim, cost: plus1 ? 1 - sim : (dt != null ? dt : 600) - sim * 60 });
        });
      });
      pairs.sort(function (a, b) { return a.cost - b.cost; });
      const done = {};
      pairs.forEach(function (p) {
        if (done[p.r.row] || taken[p.v.id]) return;
        done[p.r.row] = 1; taken[p.v.id] = 1;
        filled.push({ row: p.r.row, title: p.r.title, date: d, id: p.v.id, ytTitle: p.v.title, ytDate: p.v.date, sim: Math.round(p.sim * 100) / 100 });
      });
      rows.forEach(function (r) {
        if (done[r.row]) return;
        if (d === today && !cands.length) return; // tayang hari ini & videonya belum masuk insight: wajar, bukan "perlu dicek"
        skipped.push({ row: r.row, title: r.title, date: d,
          why: !cands.length ? 'belum ada videonya di Landscape Videos (tanggal ini / H+1)'
            : (plus1 ? 'nggak ada video di tanggal ini; ' : '') + 'kandidat ' + (plus1 ? 'H+1' : 'di tanggal ini') + ' jam & judulnya beda jauh',
          cands: cands.slice(0, 3).map(function (v) { return { id: v.id, title: v.title, date: v.date, jam: v.min != null ? String(Math.floor(v.min / 60)).padStart(2, '0') + ':' + String(v.min % 60).padStart(2, '0') : '' }; }) });
      });
    });
    // 4) tulis
    if (!dry && filled.length) {
      filled.forEach(function (f) {
        const cell = sh.getRange(f.row, c.idYT); cell.setNumberFormat('@'); cell.setValue(f.id);
        if (c.stYT) sh.getRange(f.row, c.stYT).setValue('Uploaded');
      });
      SpreadsheetApp.flush(); bumpRev_();
    }
    const res = { ok: true, ver: SCRIPT_VER, dry: !!dry, at: new Date().toISOString(), filled: filled, skipped: skipped.slice(-30), videos: vids.length };
    if (!dry) try { PropertiesService.getScriptProperties().setProperty('YTL_LAST', JSON.stringify({ at: res.at, filled: filled.slice(-20), skipped: res.skipped })); } catch (e) {}
    return res;
  } finally { lk.releaseLock(); }
}
// pilih manual dari daftar "perlu dicek": isi POST ID YT 1 baris (cuma kalau barisnya Video Panjang & masih kosong)
function ytLongSet_(row, id) {
  row = parseInt(row, 10); id = String(id || '').trim();
  if (!(row >= 2) || !/^[\w-]{11}$/.test(id)) throw new Error('ytLongSet: baris / Video ID nggak valid');
  const lk = LockService.getScriptLock(); lk.waitLock(20000);
  try {
    const sh = kkSheet_(), c = kkCols_(sh), v = sh.getRange(row, 1, 1, c._width).getDisplayValues()[0];
    if (String(v[c.type - 1] || '').trim().toLowerCase() !== 'video panjang') throw new Error('baris ' + row + ' bukan Video Panjang (urutan sheet berubah?) — klik Cocokin sekarang dulu');
    if (String(v[c.idYT - 1] || '').trim()) throw new Error('POST ID YT baris ini udah keisi');
    const cell = sh.getRange(row, c.idYT); cell.setNumberFormat('@'); cell.setValue(id);
    if (c.stYT) sh.getRange(row, c.stYT).setValue('Uploaded');
    SpreadsheetApp.flush(); bumpRev_();
    try { const L = ytLongLast_(); if (L) { L.skipped = (L.skipped || []).filter(function (x) { return x.row !== row; }); PropertiesService.getScriptProperties().setProperty('YTL_LAST', JSON.stringify(L)); } } catch (e) {}
    return { ok: true, row: row, id: id };
  } finally { lk.releaseLock(); }
}
function ytLongLast_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('YTL_LAST') || 'null'); } catch (e) { return null; } }
// dipanggil pemicu "tiapJam" di Loader. Jam 00-05 WIB dilewatin biar hemat kuota.
function tiapJam_() {
  const h = +Utilities.formatDate(new Date(), 'Asia/Jakarta', 'H');
  if (h < 6) return;
  try { ytLongMatch_(false); } catch (e) { console.warn('ytLongMatch_: ' + e); }
}

// ===================== KOMENTAR YOUTUBE SP (tab Data > Komentar YT) =====================
// Komentar ditarik workflow "SP YouTube - Comments Tracker" (ops-pipeline-core) ke tab YTK_TAB di
// spreadsheet insight. Balasan dari kalender masuk antrian YTK_Q_TAB (STATUS Antri); tombol
// "Kirim semua balasan" nyolek workflow "SP YouTube - Kirim Balasan Komentar" (event kirim-balasan-yt).
const YTK_TAB = 'Youtube Sp Comments', YTK_Q_TAB = 'Youtube Sp Balasan';
const YTK_Q_HEAD = ['ID', 'COMMENT ID', 'VIDEO ID', 'KOMENTAR', 'BALASAN', 'STATUS', 'DIBUAT', 'DIKIRIM', 'REPLY ID', 'CATATAN'];
const YTK_SCAN_ROWS = 6000; // tab komentarnya gede banget; yang dibaca cuma baris paling bawah (paling baru ditarik)
function ytkBook_() { return SpreadsheetApp.openById(YTL_SS_ID); }
function ytkQSheet_() {
  const ss = ytkBook_();
  let sh = ss.getSheetByName(YTK_Q_TAB);
  if (!sh) { sh = ss.insertSheet(YTK_Q_TAB); sh.getRange(1, 1, 1, YTK_Q_HEAD.length).setValues([YTK_Q_HEAD]); sh.setFrozenRows(1); }
  return sh;
}
function ytkQCols_(sh) {
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (h) { return String(h).trim(); });
  const c = {};
  YTK_Q_HEAD.forEach(function (h) { const i = head.indexOf(h); if (i < 0) throw new Error('ytk: kolom "' + h + '" nggak ada di tab ' + YTK_Q_TAB); c[h] = i + 1; });
  return c;
}
function ytkNow_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function ytkWhen_(v) { // Date / "2026-08-29 14:11:26" -> {ms, s:'yyyy-MM-dd HH:mm'}
  let d = null;
  if (v instanceof Date) d = v;
  else { const m = String(v || '').match(/(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})/); if (m) d = new Date(m[1] + '-' + m[2] + '-' + m[3] + 'T' + ('0' + m[4]).slice(-2) + ':' + m[5] + ':00+07:00'); }
  if (!d || isNaN(d.getTime())) return null;
  return { ms: d.getTime(), s: Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm') };
}
function ytkQRead_(sh) {
  const c = ytkQCols_(sh), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, sh.getLastColumn()).getDisplayValues().map(function (r, i) {
    const g = function (h) { return String(r[c[h] - 1] || '').trim(); };
    return { row: i + 2, id: g('ID'), cid: g('COMMENT ID'), text: g('BALASAN'), status: g('STATUS'), at: g('DIBUAT'), sent: g('DIKIRIM'), note: g('CATATAN') };
  });
}
function ytkRead_(days) {
  days = Math.min(Math.max(Number(days) || 30, 1), 120);
  const sh = ytkBook_().getSheetByName(YTK_TAB);
  if (!sh) throw new Error('ytk: tab "' + YTK_TAB + '" nggak ketemu di spreadsheet insight');
  const last = sh.getLastRow(), width = Math.min(sh.getLastColumn(), 11);
  const head = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  const ix = function (h) { return head.indexOf(h); };
  const I = { vid: ix('Video ID'), title: ix('Judul Video'), cid: ix('Comment ID'), nama: ix('Nama'), text: ix('Komentar'), likes: ix('Likes'),
    at: ix('Tanggal Komentar'), parent: ix('Parent Comment ID'), ch: ix('Dari Channel?') };
  if (I.cid < 0 || I.text < 0) throw new Error('ytk: kolom Comment ID / Komentar nggak ketemu');
  const start = Math.max(2, last - YTK_SCAN_ROWS + 1), vals = last >= 2 ? sh.getRange(start, 1, last - start + 1, width).getValues() : [];
  const cut = Date.now() - days * 86400000, tops = {}, order = [], replies = {}, chNames = {};
  const extra = String(PropertiesService.getScriptProperties().getProperty('YT_CHANNEL_NAMES') || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  extra.forEach(function (n) { chNames[n] = 1; });
  vals.forEach(function (r) {
    const cid = String(r[I.cid] || '').trim(); if (!cid) return;
    const nama = String(r[I.nama] || ''), w = ytkWhen_(r[I.at]), parent = I.parent >= 0 ? String(r[I.parent] || '').trim() : '';
    if (I.ch >= 0 && String(r[I.ch]).trim() === 'Ya') chNames[nama] = 1;
    if (parent) { (replies[parent] = replies[parent] || []).push({ nama: nama, text: String(r[I.text] || ''), at: w ? w.s : '', ms: w ? w.ms : 0, ch: I.ch >= 0 && String(r[I.ch]).trim() === 'Ya' }); return; }
    if (!w || w.ms < cut || tops[cid]) return;
    tops[cid] = { id: cid, vid: String(r[I.vid] || ''), video: String(r[I.title] || ''), nama: nama, text: String(r[I.text] || ''),
      likes: Number(r[I.likes]) || 0, at: w.s, ms: w.ms };
    order.push(cid);
  });
  const q = {}; let antri = 0;
  ytkQRead_(ytkQSheet_()).forEach(function (x) {
    if (!x.cid) return;
    if (x.status === 'Antri') antri++;
    const cur = q[x.cid];
    if (!cur || x.status === 'Antri' || cur.status !== 'Antri') q[x.cid] = x; // yang Antri menang, selain itu yang paling bawah
  });
  const threads = order.map(function (id) {
    const t = tops[id], rs = (replies[id] || []).sort(function (a, b) { return a.ms - b.ms; });
    rs.forEach(function (x) { if (chNames[x.nama]) x.ch = true; delete x.ms; });
    t.replies = rs;
    t.q = q[id] || null;
    t.replied = rs.some(function (x) { return x.ch; }) || !!(t.q && t.q.status === 'Terkirim');
    return t;
  }).sort(function (a, b) { return b.ms - a.ms; }).slice(0, 400);
  threads.forEach(function (t) { delete t.ms; });
  return { threads: threads, antri: antri, days: days, channel: Object.keys(chNames), scanned: vals.length };
}
function ytkSave_(op) {
  const cid = String(op.cid || '').trim(), text = String(op.text || '').trim();
  if (!cid) throw new Error('ytk: komentar nggak dikenali');
  if (!text) throw new Error('ytk: balasan masih kosong');
  if (text.length > 9000) throw new Error('ytk: balasan kepanjangan');
  const sh = ytkQSheet_(), c = ytkQCols_(sh);
  const cur = ytkQRead_(sh).filter(function (x) { return x.cid === cid && x.status === 'Antri'; })[0];
  if (cur) {
    sh.getRange(cur.row, c['BALASAN']).setValue(text);
    sh.getRange(cur.row, c['CATATAN']).setValue('');
    return { ok: true, id: cur.id, status: 'Antri', updated: true };
  }
  const id = 'yr' + newId_(), row = [];
  YTK_Q_HEAD.forEach(function (h) { row.push(''); });
  row[c['ID'] - 1] = id; row[c['COMMENT ID'] - 1] = cid; row[c['VIDEO ID'] - 1] = String(op.vid || '');
  row[c['KOMENTAR'] - 1] = String(op.komentar || '').slice(0, 500); row[c['BALASAN'] - 1] = text;
  row[c['STATUS'] - 1] = 'Antri'; row[c['DIBUAT'] - 1] = ytkNow_();
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]); // teks polos: balasan diawali "=" / "+" nggak jadi rumus
  return { ok: true, id: id, status: 'Antri' };
}
function ytkCancel_(id) {
  const sh = ytkQSheet_(), c = ytkQCols_(sh), x = ytkQRead_(sh).filter(function (y) { return y.id === String(id || ''); })[0];
  if (!x) throw new Error('ytk: balasan nggak ketemu, tarik ulang dulu');
  if (x.status !== 'Antri') throw new Error('ytk: balasan statusnya "' + x.status + '", udah nggak bisa dibatalin');
  sh.getRange(x.row, c['STATUS']).setValue('Batal');
  return { ok: true };
}
function ytkSend_() {
  const n = ytkQRead_(ytkQSheet_()).filter(function (x) { return x.status === 'Antri'; }).length;
  if (!n) throw new Error('ytk: nggak ada balasan yang antri');
  ghDispatch_('kirim-balasan-yt', { from: 'timeline-kalender', n: n });
  return { ok: true, n: n };
}

// ===================== KALENDER KONTEN (DASHBOARD KULTURAMA V1) =====================
const DASH_ID = '1raiIO1HccW7IxN9bh9BqUJ7DOHDVBN05GKRQ5xrrfeI';
const DASH_TAB = 'KALENDER KONTEN';
const KK = {
  date: 'TANGGAL', title: 'JUDUL KONTEN', akun: 'AKUN', segmen: 'SEGMEN',
  jamYT: 'JAM UP YT', jamIG: 'JAM UP IG', jamTT: 'JAM UP TT', jamFB: 'JAM UP FB',
  type: 'JENIS KONTEN', producer: 'PRODUCER', writing: 'WRITING', shooting: 'SHOOTING',
  designer: 'DESIGNER', editor: 'EDITOR', talent1: 'TALENT 1', talent2: 'TALENT 2',
  production: 'PRODUCTION', cover: 'COVER/THUMB',
  stYT: 'STATUS YT', stIG: 'STATUS IG', stTT: 'STATUS TT', stFB: 'STATUS FB',
  idYT: 'POST ID YT', idIG: 'POST ID IG', idTT: 'POST ID TT', idFB: 'POST ID FB',
  brand: 'BRAND TAP IN', catatan: 'CATATAN', eventId: 'EVENT ID'
};
const KK_TEXT = ['jamYT', 'jamIG', 'jamTT', 'jamFB', 'idYT', 'idIG', 'idTT', 'idFB']; // simpan sebagai teks
let kkSs_ = null;
function kkBook_() { return kkSs_ || (kkSs_ = SpreadsheetApp.openById(DASH_ID)); }
function kkSheet_() { return kkBook_().getSheetByName(DASH_TAB); }
// urutan kolom standar KALENDER KONTEN — dipakai cadangan kalau judul kolomnya kehapus
const KK_DEFAULT = ['date', 'title', 'akun', 'segmen', 'jamYT', 'jamIG', 'jamTT', 'jamFB', 'type', 'producer', 'writing', 'shooting',
  'designer', 'editor', 'talent1', 'talent2', 'production', 'cover', 'stYT', 'stIG', 'stTT', 'stFB', 'idYT', 'idIG', 'idTT', 'idFB',
  'brand', 'catatan', 'eventId'];
let kkWarn_ = [];
function kkCols_(sh) {
  const w = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, w).getDisplayValues()[0].map(function (h) { return String(h).trim().toUpperCase(); });
  const c = { _width: w }, warn = [];
  Object.keys(KK).forEach(function (k) {
    let i = head.indexOf(KK[k]);
    if (i < 0) { // judul hilang: pakai posisi standar, tapi cuma kalau sel judul di posisi itu kosong
      const d = KK_DEFAULT.indexOf(k);
      if (d >= 0 && d < w && !head[d]) { i = d; warn.push(KK[k]); }
    }
    c[k] = i + 1; // 0 = kolom tidak ada
  });
  kkWarn_ = warn;
  if (!c.date || !c.title) throw new Error('Kolom TANGGAL / JUDUL KONTEN tidak ketemu di ' + DASH_TAB);
  return c;
}
function kkDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, kkBook_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return date_(v);
}
function kkRead_(from, to) {
  const sh = kkSheet_(), c = kkCols_(sh), last = sh.getLastRow(), items = [];
  if (last < 2) return items;
  const rng = sh.getRange(2, 1, last - 1, c._width), raw = rng.getValues(), disp = rng.getDisplayValues(), bankOf = kkBankRows_(sh);
  for (let i = 0; i < raw.length; i++) {
    const title = String(disp[i][c.title - 1] || '').trim();
    const date = kkDate_(raw[i][c.date - 1]) || date_(disp[i][c.date - 1]);
    if (!title || !date) continue;
    if ((from && date < from) || (to && date > to)) continue;
    const it = { src: 'kk', row: i + 2 };
    Object.keys(KK).forEach(function (k) { it[k] = c[k] ? String(disp[i][c[k] - 1] || '').trim() : ''; });
    it.title = title; it.date = date;
    it.jenis = it.type; it.type = typeId_(it.type);
    it.id = it.eventId ? 'ev:' + it.eventId : 'row:' + it.row;
    if (bankOf[it.row]) it.bankId = bankOf[it.row];
    items.push(it);
  }
  return items;
}
// penanda tersembunyi di baris KALENDER KONTEN (developer metadata, nggak kelihatan & nggak ngisi sel apa pun):
// konten ini asalnya dari bank konten mana. Ikut pindah kalau baris digeser/di-sort, tetap nyambung walau judul/tanggal diganti.
const KK_BANK_KEY = 'tl_bank';
function kkMarkBank_(sh, row, bankId) {
  if (!bankId) return;
  try { sh.getRange(row + ':' + row).addDeveloperMetadata(KK_BANK_KEY, String(bankId)); } catch (e) {}
}
function kkBankRows_(sh) {
  const out = {};
  try {
    sh.createDeveloperMetadataFinder().withKey(KK_BANK_KEY).find().forEach(function (md) {
      const loc = md.getLocation();
      if (String(loc.getLocationType()) === 'ROW') out[loc.getRow().getRow()] = md.getValue();
    });
  } catch (e) {}
  return out;
}
// pilihan dropdown langsung dari aturan validasi di KALENDER KONTEN
function kkLists_() {
  const sh = kkSheet_(), c = kkCols_(sh), row = Math.max(2, sh.getLastRow());
  const want = { akun: 'akun', segmen: 'segmen', producer: 'tim', stYT: 'status', brand: 'brand' }, out = {};
  Object.keys(want).forEach(function (k) {
    if (!c[k]) return;
    try {
      const rule = sh.getRange(row, c[k]).getDataValidation();
      if (rule && String(rule.getCriteriaType()) === 'VALUE_IN_LIST') out[want[k]] = (rule.getCriteriaValues()[0] || []).map(String);
    } catch (e) {}
  });
  return out;
}
// tambah pilihan ke dropdown kolom KALENDER KONTEN (aturan validasinya di-copy, cuma daftarnya yang ditambah)
function kkListAdd_(key, value) {
  const sh = kkSheet_(), c = kkCols_(sh);
  if (!c[key]) return false;
  const rule = sh.getRange(2, c[key]).getDataValidation();
  if (!rule || String(rule.getCriteriaType()) !== 'VALUE_IN_LIST') return false;
  const args = rule.getCriteriaValues(), list = (args[0] || []).map(String);
  if (list.some(function (x) { return x.toLowerCase() === String(value).toLowerCase(); })) return false;
  const nr = rule.copy().withCriteria(rule.getCriteriaType(), [list.concat([value]), args[1] !== false]).build();
  sh.getRange(2, c[key], sh.getMaxRows() - 1, 1).setDataValidation(nr);
  return true;
}
// cari baris: EVENT ID dulu, lalu baris lama (dicek judul+tanggal), lalu judul+tanggal yang unik
function kkFind_(sh, c, ref) {
  const last = sh.getLastRow();
  if (!ref || last < 2) return -1;
  if (ref.eventId && c.eventId) {
    const ev = sh.getRange(2, c.eventId, last - 1, 1).getDisplayValues();
    for (let i = 0; i < ev.length; i++) if (String(ev[i][0]).trim() === String(ref.eventId)) return i + 2;
  }
  const titles = sh.getRange(2, c.title, last - 1, 1).getDisplayValues();
  const dates = sh.getRange(2, c.date, last - 1, 1).getValues();
  const same = function (i) { return String(titles[i][0]).trim() === String(ref.title) && kkDate_(dates[i][0]) === ref.date; };
  if (ref.row >= 2 && ref.row <= last && same(ref.row - 2)) return ref.row;
  let found = -1;
  for (let i = 0; i < titles.length; i++) if (same(i)) { if (found > 0) return -2; found = i + 2; }
  return found;
}
function kkVal_(k, v) {
  v = v == null ? '' : String(v);
  if (k === 'type') return JENIS[v] || v;
  if (KK_TEXT.indexOf(k) >= 0 && v) return "'" + v;
  return v; // tanggal yyyy-MM-dd dibaca Sheets sebagai tanggal
}
// bandingkan isi sel sekarang dengan yang dilihat pengguna terakhir kali (prev)
function same_(k, cur, prev) {
  cur = String(cur == null ? '' : cur).trim(); prev = String(prev == null ? '' : prev).trim();
  if (k === 'type') return typeId_(cur) === typeId_(prev);
  if (k === 'date') return (date_(cur) || cur) === (date_(prev) || prev);
  return cur === prev;
}
function conflicts_(k, cur, prev, next) { return !same_(k, cur, prev) && !same_(k, cur, next); }
function kkUpdate_(ref, changes, prev, force) {
  const sh = kkSheet_(), c = kkCols_(sh), row = kkFind_(sh, c, ref);
  if (row === -2) throw new Error('dobel: ada lebih dari satu baris "' + ref.title + '" di tanggal ' + ref.date);
  if (row < 0) throw new Error('notfound: baris "' + ref.title + '" (' + ref.date + ') tidak ketemu, mungkin sudah diubah/dihapus');
  const keys = Object.keys(changes || {}).filter(function (k) { return c[k] && k !== 'eventId'; });
  if (changes && changes.brand) { try { kkListAdd_('brand', String(changes.brand)); } catch (e) {} }
  if (prev && !force) {
    const disp = sh.getRange(row, 1, 1, c._width).getDisplayValues()[0], raw = sh.getRange(row, 1, 1, c._width).getValues()[0];
    const clash = [];
    keys.forEach(function (k) {
      if (!(k in prev)) return;
      const cur = k === 'date' ? kkDate_(raw[c[k] - 1]) : disp[c[k] - 1];
      if (conflicts_(k, cur, prev[k], changes[k])) clash.push({ k: k, col: KK[k], cur: String(cur).trim() });
    });
    if (clash.length) return { conflict: clash, row: row };
  }
  keys.forEach(function (k) { sh.getRange(row, c[k]).setValue(kkVal_(k, changes[k])); });
  if (keys.indexOf('date') >= 0) kkDateFmt_(sh, row, c);
  accFire_(sh, c, row, keys);
  return row;
}
// tanggal ditulis "yyyy-MM-dd" → Sheets ikut pakai format itu; samain ke format kolom TANGGAL (01-Nov-2026)
const KK_DATE_FMT = 'dd"-"mmm"-"yyyy';
function kkDateFmt_(sh, row, c) { if (c.date) sh.getRange(row, c.date).setNumberFormat(KK_DATE_FMT); }
function kkAdd_(it) {
  if (!it || !it.title || !it.date) throw new Error('judul & tanggal wajib');
  const sh = kkSheet_(), c = kkCols_(sh);
  if (it.brand) { try { kkListAdd_('brand', String(it.brand)); } catch (e) {} }
  const vals = new Array(c._width).fill('');
  Object.keys(KK).forEach(function (k) { if (c[k] && k !== 'eventId') vals[c[k] - 1] = kkVal_(k, it[k]); });
  sh.appendRow(vals);
  const row = sh.getLastRow();
  kkDateFmt_(sh, row, c);
  kkMarkBank_(sh, row, it.bankId);
  accFire_(sh, c, row, Object.keys(KK).filter(function (k) { return it[k] != null && it[k] !== ''; }));
  return row;
}
function kkDelete_(ref) {
  const sh = kkSheet_(), c = kkCols_(sh), row = kkFind_(sh, c, ref);
  if (row === -2) throw new Error('dobel: ada lebih dari satu baris "' + ref.title + '" di tanggal ' + ref.date);
  if (row > 0) sh.deleteRow(row);
}

function doGet(e) {
  const t0 = Date.now(), p = (e && e.parameter) || {};
  if (p.update === '1' && typeof updateSekarang === 'function') { try { updateSekarang(); } catch (err) {} }
  if (p.ytk === '1') { // tab Komentar YT (nggak di-cache: antrian balasan harus selalu terbaru)
    try { return out_({ ok: true, ver: SCRIPT_VER, ytk: ytkRead_(p.days), ms: Date.now() - t0 }); }
    catch (err) { return out_({ ok: false, ver: SCRIPT_VER, error: String(err) }); }
  }
  const useCache = !p.cek && !p.nocache && p.update !== '1';
  const key = (p.smo === '1' ? 's' + smoSrc_(p.src) + '|' : p.ins === '1' ? 'i|' : 'g|') + dataRev_() + '|' + (p.from || '') + '|' + (p.to || '');
  if (useCache) {
    const hit = cacheGet_(key);
    if (hit) { const d = JSON.parse(hit); d.cached = true; d.ms = Date.now() - t0; return out_(d); }
  }
  if (p.brief === '1') { // isi 1 brief dari Doc (nggak di-cache: bisa diedit kapan aja)
    try { return out_({ ok: true, ver: SCRIPT_VER, brief: briefRead_({ row: p.row, title: p.title }, p.src) }); }
    catch (err) { return out_({ ok: false, ver: SCRIPT_VER, error: String(err) }); }
  }
  if (p.ytl === '1') return out_({ ok: true, ver: SCRIPT_VER, last: ytLongLast_() }); // hasil terakhir cocokin POST ID YT Video Panjang
  if (p.isi === '1' || p.isi === 'thumb') { // isi konten: file di SIAP UPLOAD + caption BRIEF 2026
    try { return out_(p.isi === 'thumb' ? isiThumb_(p.id, p.sz) : isiKonten_(p.title || '')); }
    catch (err) { return out_({ ok: false, ver: SCRIPT_VER, error: String(err) }); }
  }
  if (p.pel === '1') { // pelajaran & aturan agent
    try { return out_({ ok: true, ver: SCRIPT_VER, pel: pelRead_() }); }
    catch (err) { return out_({ ok: false, ver: SCRIPT_VER, error: String(err) }); }
  }
  if (p.smo === '1') { // tab Ide SMO
    const d = { ok: true, ver: SCRIPT_VER };
    try { d.smo = smoRead_(p.from || '', p.src); d.src = smoSrc_(p.src); } catch (err) { d.smo = null; d.smoError = String(err); }
    if (useCache && d.smo) { try { cachePut_(key, JSON.stringify(d), READ_TTL); } catch (err) {} }
    d.cached = false; d.ms = Date.now() - t0;
    return out_(d);
  }
  if (p.sow === '1') { // tab Brand Deal (SOW BRAND DEAL)
    const k2 = 'w|' + dataRev_();
    if (useCache) { const hit = cacheGet_(k2); if (hit) { const d = JSON.parse(hit); d.cached = true; return out_(d); } }
    const d = { ok: true, ver: SCRIPT_VER };
    try { d.sow = sowRead_(); } catch (err) { d.sow = null; d.sowError = String(err); }
    if (useCache && d.sow) { try { cachePut_(k2, JSON.stringify(d), READ_TTL); } catch (err) {} }
    return out_(d);
  }
  if (p.ins === '1') { // tab Insight: cuma data INSIGHT, terpisah biar tarikan kalender tetap ringan
    const d = { ok: true, ver: SCRIPT_VER };
    try { d.ins = insightRead_(p.from || '', p.to || ''); } catch (err) { d.ins = null; d.insError = String(err); }
    if (useCache && d.ins) { try { cachePut_(key, JSON.stringify(d), READ_TTL); } catch (err) {} }
    d.cached = false; d.ms = Date.now() - t0;
    return out_(d);
  }
  const data = read_();
  data.items.forEach(function (it) { it.src = 'pv'; });
  data.ver = SCRIPT_VER;
  try { data.todos = readTodo_(); } catch (err) { data.todos = null; }
  try { data.bank = readBank_(); } catch (err) { data.bank = null; }
  try { data.bankUsed = readBankUsed_(); } catch (err) { data.bankUsed = null; }
  try { data.kk = kkRead_(p.from || '', p.to || ''); data.lists = kkLists_(); if (kkWarn_.length) data.kkWarn = kkWarn_; }
  catch (err) { data.kk = null; data.kkError = String(err); }
  data.range = { from: p.from || '', to: p.to || '' };
  data.loader = typeof LOADER_SRC !== 'undefined';
  if (p.cek === 'drive') data.drive = driveCek_();
  if (useCache && data.kk) { try { cachePut_(key, JSON.stringify(data), READ_TTL); } catch (err) {} }
  data.cached = false; data.ms = Date.now() - t0;
  return out_(data);
}

// ---- INSIGHT (DASHBOARD KULTURAMA): cuma dibaca, nggak pernah ditulis dari web
const INS_TAB = 'INSIGHT';
const INS_COLS = { date: 'Tanggal Upload', title: 'Judul', jenis: 'Jenis Konten', platform: 'Platform', akun: 'Akun', link: 'Link Video',
  views: 'Views', subs: 'Subscriber Gained', likes: 'Likes', comments: 'Comments', shares: 'Shares', saved: 'Saved',
  updated: 'Terakhir Update', postId: 'POST ID', brand: 'BRAND TAP IN' };
const INS_PF = { youtube: 'YT', instagram: 'IG', tiktok: 'TT', facebook: 'FB' };
function insNum_(raw, disp) {
  if (typeof raw === 'number') return raw;
  const s = String(disp || '').trim();
  if (!s || s === '-') return null;
  const n = Number(s.replace(/\./g, '').replace(',', '.'));
  return isNaN(n) ? null : n;
}
function insDate_(raw, disp, tz) { // -> ['yyyy-MM-dd', 'HH:mm']
  if (raw instanceof Date) return [Utilities.formatDate(raw, tz, 'yyyy-MM-dd'), Utilities.formatDate(raw, tz, 'HH:mm')];
  const m = String(disp || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (!m) return ['', ''];
  return [m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2), m[4] ? ('0' + m[4]).slice(-2) + ':' + m[5] : ''];
}
function insightRead_(from, to) {
  const book = kkBook_(), sh = book.getSheetByName(INS_TAB);
  if (!sh) throw new Error('Tab INSIGHT nggak ketemu');
  const last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 2) return [];
  const head = sh.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const c = {};
  Object.keys(INS_COLS).forEach(function (k) { const i = head.indexOf(INS_COLS[k].toLowerCase()); if (i >= 0) c[k] = i; });
  if (c.date == null || c.title == null) throw new Error('Kolom Tanggal Upload / Judul nggak ketemu di INSIGHT');
  const rng = sh.getRange(2, 1, last - 1, width), raw = rng.getValues(), disp = rng.getDisplayValues(), tz = book.getSpreadsheetTimeZone(), out = [];
  const g = function (i, k) { return c[k] == null ? '' : String(disp[i][c[k]] || '').trim(); };
  const n = function (i, k) { return c[k] == null ? null : insNum_(raw[i][c[k]], disp[i][c[k]]); };
  for (let i = 0; i < raw.length; i++) {
    const dt = insDate_(raw[i][c.date], disp[i][c.date], tz);
    if (!dt[0] || (from && dt[0] < from) || (to && dt[0] > to)) continue;
    const pf = g(i, 'platform');
    out.push({ d: dt[0], tm: dt[1], ti: g(i, 'title'), j: g(i, 'jenis'), pf: INS_PF[pf.toLowerCase()] || pf, ak: g(i, 'akun'), url: g(i, 'link'),
      v: n(i, 'views'), sg: n(i, 'subs'), l: n(i, 'likes'), c: n(i, 'comments'), sh: n(i, 'shares'), sv: n(i, 'saved'),
      up: g(i, 'updated'), id: g(i, 'postId'), br: g(i, 'brand') });
  }
  return out;
}

// ---- Simpanan sementara hasil baca (biar narik data cepat). Dianggap basi tiap ada yang nyimpen lewat app.
// Edit langsung di Google Sheet kebaca paling lambat READ_TTL detik.
const READ_TTL = 60;
function dataRev_() {
  const c = CacheService.getScriptCache();
  let r = c.get('data_rev');
  if (!r) { r = String(Date.now()); c.put('data_rev', r, 21600); }
  return r;
}
function bumpRev_() { CacheService.getScriptCache().put('data_rev', String(Date.now()) + Math.random().toString(36).slice(2, 6), 21600); }
// CacheService maks 100KB per nilai -> dipecah
function cachePut_(key, str, ttl) {
  const size = 90000, n = Math.ceil(str.length / size), o = {};
  if (n > 20) return;
  for (let i = 0; i < n; i++) o[key + '#' + i] = str.slice(i * size, (i + 1) * size);
  o[key + '#n'] = String(n);
  CacheService.getScriptCache().putAll(o, ttl);
}
function cacheGet_(key) {
  const c = CacheService.getScriptCache(), n = Number(c.get(key + '#n') || 0);
  if (!n) return '';
  const ks = []; for (let i = 0; i < n; i++) ks.push(key + '#' + i);
  const got = c.getAll(ks); let s = '';
  for (let i = 0; i < n; i++) { if (got[ks[i]] == null) return ''; s += got[ks[i]]; }
  return s;
}

// ---- PIN: cek + kunci sementara kalau salah terus (anti tebak-tebakan)
function pinCheck_(pin) {
  const want = PropertiesService.getScriptProperties().getProperty('EDIT_PIN');
  if (!want) throw new Error('pin_not_set: PIN belum diatur di Properti skrip (EDIT_PIN)');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pin_fails') || 0);
  if (fails >= 10) throw new Error('pin_locked: kebanyakan salah PIN, coba lagi 15 menit lagi');
  if (String(pin || '') !== String(want)) {
    cache.put('pin_fails', String(fails + 1), 900);
    throw new Error('pin_wrong: PIN salah');
  }
}

function doPost(e) {
  const t0 = Date.now();
  let op0 = {};
  try { op0 = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  if (/^mkt/.test(String(op0.op || ''))) { // tab Marketing: dikunci PIN khusus (MKT_PIN), bukan PIN edit
    const lk = LockService.getScriptLock();
    try { mktPinCheck_(op0.mpin); lk.waitLock(25000); return out_(mktOp_(op0)); }
    catch (err) { return out_({ ok: false, error: String(err) }); }
    finally { try { lk.releaseLock(); } catch (e) {} }
  }
  try { pinCheck_(op0.pin); } catch (err) { return out_({ ok: false, error: String(err) }); }
  if (op0.op === 'checkPin') return out_({ ok: true });
  if (op0.op === 'invoiceSave') { try { return out_(invoiceSave_(op0)); } catch (err) { return out_({ ok: false, error: String(err) }); } }
  if (op0.op === 'ytLongSet') { try { return out_(ytLongSet_(op0.row, op0.id)); } catch (err) { return out_({ ok: false, error: String(err) }); } }
  if (op0.op === 'ytLongMatch') { try { return out_(ytLongMatch_(!!op0.dry)); } catch (err) { return out_({ ok: false, error: String(err) }); } }
  if (op0.op === 'invNextRef') { try { return out_(invNextRef_(op0.ym)); } catch (err) { return out_({ ok: false, error: String(err) }); } }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (op0.op === 'batch') {
      // banyak perubahan sekaligus dalam 1 request; berhenti di perubahan pertama yang gagal
      const ops = op0.ops || [], results = [];
      for (let i = 0; i < ops.length; i++) {
        let r;
        try { r = runOp_(ops[i]); } catch (err) { r = { ok: false, error: String(err) }; }
        if (!r.ok) { if (results.length) bumpRev_(); return out_({ ok: true, done: results.length, results: results, fail: r, ms: Date.now() - t0 }); }
        results.push(r);
      }
      SpreadsheetApp.flush(); bumpRev_();
      return out_({ ok: true, done: results.length, results: results, ms: Date.now() - t0 });
    }
    const r = runOp_(op0);
    SpreadsheetApp.flush(); if (r.ok) bumpRev_();
    r.ms = Date.now() - t0;
    return out_(r);
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
function runOp_(op) {
  if (op.op === 'upsert') upsert_(op.item);
  else if (op.op === 'delete') remove_(op.id);
  else if (op.op === 'color') color_(op.brand, op.color);
  else if (op.op === 'option') addOpsi_(op.list, op.value);
  else if (op.op === 'optionDel') delOpsi_(op.list, op.value);
  else if (op.op === 'todoUpsert') todoUpsert_(op.todo);
  else if (op.op === 'todoDelete') todoDelete_(op.id);
  else if (op.op === 'bankUpsert') bankUpsert_(op.bank);
  else if (op.op === 'bankDelete') bankDelete_(op.id);
  else if (op.op === 'bankUse') bankUse_(op);
  else if (op.op === 'smoStatus') smoStatus_(op.ref, op.status, op.src);
  else if (op.op === 'sowAdd') return sowAdd_(op.rec);
  else if (op.op === 'sowUpdate') sowUpdate_(op.id, op.patch);
  else if (op.op === 'sowDelete') sowDelete_(op.id);
  else if (op.op === 'smoBrief') return smoBrief_(op.ref, op.action, op.src);
  else if (op.op === 'smoEdit') return smoEdit_(op.ref, op.fields, op.src);
  else if (op.op === 'uploadNow') return uploadNow_(op.ref, op.pf);
  else if (op.op === 'ytkSave') return ytkSave_(op);
  else if (op.op === 'ytkCancel') return ytkCancel_(op.id);
  else if (op.op === 'ytkSend') return ytkSend_();
  else if (op.op === 'briefSave') return briefSave_(op.ref, op.md, op.base, op.src);
  else if (op.op === 'briefRevise') return briefRevise_(op.ref, op.note, op.src);
  else if (op.op === 'agentFb') pelLog_(PEL_SRC[smoSrc_(op.src)], op.kind, op.title, op.detail);
  else if (op.op === 'ruleAdd') return ruleAdd_(op.untuk, op.text);
  else if (op.op === 'ruleDel') ruleDel_(op.id, op.text);
  else if (op.op === 'kkAdd') {
    if (op.dedupe) { // dikirim ulang setelah app ditutup: jangan bikin baris dobel kalau ternyata udah masuk
      const sh = kkSheet_(), row = kkFind_(sh, kkCols_(sh), { title: op.item && op.item.title, date: op.item && op.item.date });
      if (row > 0) return { ok: true, row: row };
    }
    return { ok: true, row: kkAdd_(op.item) };
  }
  else if (op.op === 'kkUpdate') {
    const res = kkUpdate_(op.ref, op.changes, op.prev, op.force);
    return res && res.conflict ? { ok: false, conflict: res.conflict, error: 'conflict' } : { ok: true, row: res };
  }
  else if (op.op === 'pvUpdate') {
    const res = pvUpdate_(op.id, op.changes, op.cols, op.prev, op.force);
    return res && res.conflict ? { ok: false, conflict: res.conflict, error: 'conflict' } : { ok: true };
  }
  else if (op.op === 'kkDelete') kkDelete_(op.ref);
  else if (op.op === 'bulk') { // pindahan data lama dari browser, cuma kalau sheet masih kosong
    if (read_().items.length === 0) {
      (op.items || []).forEach(upsert_);
      Object.keys(op.brandColors || {}).forEach(function (b) { color_(b, op.brandColors[b]); });
    }
  }
  else return { ok: false, error: 'op tidak dikenal: ' + op.op };
  return { ok: true };
}

// ---- INVOICE: salinan PDF dari invoice.html disimpan ke folder Drive SEBELUM boleh di-download
// Folder bisa diganti lewat Properti skrip: INVOICE_FOLDER_ID = <id folder>
const INVOICE_FOLDER_ID = '1pUNqU1aVozohDB_cRLr7EmmBSt0BjSrF';
function invoiceFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('INVOICE_FOLDER_ID') || INVOICE_FOLDER_ID;
  try { return DriveApp.getFolderById(id); }
  catch (err) {
    // bedain: izin Drive belum ada vs folder nggak bisa diakses akun pemilik script
    let me = '';
    try { me = DriveApp.getRootFolder().getOwner().getEmail(); } catch (e2) {
      throw new Error('drive_scope: Apps Script belum dapet izin Drive (' + String(e2) + ')');
    }
    throw new Error('drive_folder: folder invoice (' + id + ') nggak bisa dibuka akun ' + me + '. Share folder itu ke akun ini sebagai Editor. (' + String(err) + ')');
  }
}
function driveCek_() {
  try { const f = invoiceFolder_(); return { ok: true, folder: f.getName() }; }
  catch (err) { return { ok: false, error: String(err) }; }
}
function invoiceSave_(op) {
  const name = String(op.name || '').replace(/[\\/:*?"<>|]+/g, '_').trim();
  if (!/\.pdf$/i.test(name)) throw new Error('nama file harus .pdf');
  const b64 = String(op.data || '').replace(/^data:[^,]*,/, '');
  if (!b64) throw new Error('file kosong');
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length < 1000) throw new Error('file PDF rusak/kekecilan');
  const folder = invoiceFolder_();
  // jaring pengaman: No. Ref yang udah dipakai invoice LAIN (brand/perusahaan beda) ditolak, kecuali user milih timpa
  if (op.meta && !op.overwrite) {
    const no = String(op.meta.no || op.ref || '').trim(), ym = (no.match(/^(\d{6})\d+$/) || [])[1];
    if (ym) {
      const used = invRefUsed_(ym, folder), u = used[no];
      const nk = function (x) { return String(x || '').toLowerCase().replace(/[^a-z0-9]+/g, ''); };
      const sama = u && (u.brand != null || u.company != null
        ? nk(u.brand) === nk(op.meta.brand) && nk(u.company) === nk(op.meta.company)
        : u.files.indexOf(name) >= 0); // invoice lama yang cuma ada PDF-nya: sama kalau nama file-nya sama
      if (u && !sama) throw new Error('ref_dipakai:' + JSON.stringify({ no: no, brand: u.brand || '', company: u.company || '', date: u.date || '', file: u.files[0] || '', next: invNext_(ym, used) }));
    }
  }
  // invoice dengan nama yang sama (mis. di-download ulang setelah diedit) -> versi lama dibuang ke Sampah
  const old = folder.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  const f = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', name));
  let logged = false;
  if (op.meta) { try { mktInvLog_(op.meta, f.getUrl()); logged = true; } catch (err) { console.warn('mktInvLog_: ' + err); } }
  return { ok: true, fileId: f.getId(), url: f.getUrl(), name: f.getName(), logged: logged };
}
// No. Ref yang udah kepakai di 1 bulan (YYYYMM): dari tab INVOICE + nama file PDF di folder invoice (invoice lama sebelum kecatet)
function invRefUsed_(ym, folder) {
  const used = {}, add = function (no) { return used[no] || (used[no] = { files: [] }); };
  try {
    mktRows_(MKT_INV, MKT_INV_H, MKT_INV_K).forEach(function (r) {
      if (new RegExp('^' + ym + '\\d+$').test(r.no)) { const u = add(r.no); u.brand = r.brand; u.company = r.company; u.date = r.date; if (r.file) u.url = r.file; }
    });
  } catch (e) {}
  // semua file di folder dicek (pencarian Drive cuma nyocokin awalan kata, nomor di tengah nama file bisa kelewat)
  const it = (folder || invoiceFolder_()).getFiles();
  let n = 0;
  while (it.hasNext() && n < 3000) { const f = it.next(); n++; if (f.isTrashed()) continue; const nm = f.getName(), m = nm.match(new RegExp('_(' + ym + '\\d+)\\.pdf$', 'i')); if (m) { const u = add(m[1]); u.files.push(nm); if (!u.url) u.url = f.getUrl(); } }
  return used;
}
function invNext_(ym, used) {
  let max = 0;
  Object.keys(used).forEach(function (no) { const k = parseInt(no.slice(6), 10); if (k > max) max = k; });
  return ym + String(max + 1).padStart(3, '0');
}
function invNextRef_(ym) {
  ym = String(ym || '');
  if (!/^\d{6}$/.test(ym)) throw new Error('invNextRef: bulan harus YYYYMM');
  const used = invRefUsed_(ym);
  return { ok: true, ver: SCRIPT_VER, next: invNext_(ym, used),
    used: Object.keys(used).sort().map(function (no) { const u = used[no]; return { no: no, brand: u.brand || '', company: u.company || '', date: u.date || '', file: u.files[0] || '', url: /^https:\/\//.test(u.url || '') ? u.url : '' }; }) };
}
// ===================== MARKETING (omset, DP/lunas, termin) =====================
// Tab INVOICE   : NO INVOICE | TANGGAL | BRAND | PERUSAHAAN | PIC | DESKRIPSI | SUBTOTAL | DISKON | TOTAL | TERMIN | JATUH TEMPO | CATATAN | FILE | ID | DIBUAT
// Tab PEMBAYARAN: ID | INVOICE ID | TANGGAL | NOMINAL | KETERANGAN | DICATAT
// Dua tab ini di sheet TIMELINE KALENDER (bukan DASHBOARD). Invoice yang disimpan ke Drive otomatis kecatet.
// Dibaca/diubah cuma lewat PIN khusus: Properti skrip MKT_PIN (beda dari EDIT_PIN).
const MKT_INV = 'INVOICE', MKT_PAY = 'PEMBAYARAN';
const MKT_INV_H = ['NO INVOICE', 'TANGGAL', 'BRAND', 'PERUSAHAAN', 'PIC', 'DESKRIPSI', 'SUBTOTAL', 'DISKON', 'TOTAL', 'TERMIN', 'JATUH TEMPO', 'CATATAN', 'FILE', 'ID', 'DIBUAT', 'PPH'];
const MKT_PAY_H = ['ID', 'INVOICE ID', 'TANGGAL', 'NOMINAL', 'KETERANGAN', 'DICATAT', 'JENIS']; // JENIS: kosong = transfer/uang masuk, 'PPh' = potongan pajak (ngelunasin, tapi bukan uang masuk)
const MKT_INV_K = ['no', 'date', 'brand', 'company', 'pic', 'desc', 'sub', 'disc', 'total', 'termin', 'due', 'note', 'file', 'id', 'created', 'pph']; // pph: 'Ya' = dipotong brand, 'Tidak' = disetor sendiri, kosong = belum tahu
const MKT_PAY_K = ['id', 'inv', 'date', 'amount', 'note', 'created', 'kind'];
// Tab ADSENSE: omset jalur AdSense per bulan (BULAN = tanggal 1 bulan itu), boleh lebih dari 1 baris per bulan (per channel)
// Tab PENGELUARAN: uang keluar (sekarang: PPh yang disetor sendiri). MASA = bulan pajak (YYYY-MM).
const MKT_EXP = 'PENGELUARAN', MKT_EXP_H = ['ID', 'TANGGAL', 'KATEGORI', 'JENIS', 'MASA', 'NOMINAL', 'INVOICE ID', 'KETERANGAN', 'BUKTI', 'DICATAT'], MKT_EXP_K = ['id', 'date', 'cat', 'kind', 'masa', 'amount', 'inv', 'note', 'file', 'created'];
const MKT_ADS = 'ADSENSE', MKT_ADS_H = ['BULAN', 'NOMINAL', 'SUMBER', 'KETERANGAN', 'ID', 'DICATAT'], MKT_ADS_K = ['date', 'amount', 'src', 'note', 'id', 'created'];
function mktPinCheck_(pin) {
  const want = PropertiesService.getScriptProperties().getProperty('MKT_PIN');
  if (!want) throw new Error('mkt_not_set: PIN Marketing belum diatur — isi MKT_PIN di Properti skrip Apps Script');
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('mkt_fails') || 0);
  if (fails >= 8) throw new Error('mkt_locked: kebanyakan salah PIN Marketing, coba lagi 15 menit lagi');
  if (String(pin || '') !== String(want)) { cache.put('mkt_fails', String(fails + 1), 900); throw new Error('mkt_wrong: PIN Marketing salah'); }
}
function mktTab_(name, head) {
  let s = sh_(name);
  if (!s) {
    s = SpreadsheetApp.getActive().insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#111111').setFontColor('#ffffff');
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < head.length) { // kolom baru (mis. JENIS) ditambahin ke tab lama
    const w = s.getLastColumn();
    s.getRange(1, w + 1, 1, head.length - w).setValues([head.slice(w)]).setFontWeight('bold').setBackground('#111111').setFontColor('#ffffff');
  }
  return s;
}
function mktNum_(v) { if (typeof v === 'number') return v; const n = Number(String(v || '').replace(/[^\d-]/g, '')); return isNaN(n) ? 0 : n; }
function mktDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const m = String(v || '').match(/(\d{4})-(\d{2})-(\d{2})/); return m ? m[0] : String(v || '').trim();
}
function mktRows_(name, head, keys) {
  const s = mktTab_(name, head), n = s.getLastRow() - 1;
  if (n < 1) return [];
  const v = s.getRange(2, 1, n, head.length).getValues(), out = [];
  v.forEach(function (r, i) {
    if (!String(r[keys.indexOf('id')]).trim()) return;
    const o = { row: i + 2 };
    keys.forEach(function (k, j) { if (k === 'masa') { o[k] = r[j] instanceof Date ? Utilities.formatDate(r[j], TZ, 'yyyy-MM') : String(r[j]).trim().slice(0, 7); return; } o[k] = (k === 'date' || k === 'due' || k === 'created') ? mktDate_(r[j]) : (['sub', 'disc', 'total', 'amount'].indexOf(k) >= 0 ? mktNum_(r[j]) : String(r[j]).trim()); });
    out.push(o);
  });
  return out;
}
function mktFind_(name, head, keys, field, val) {
  const s = mktTab_(name, head), n = s.getLastRow() - 1;
  if (n < 1 || !val) return -1;
  const col = keys.indexOf(field) + 1, v = s.getRange(2, col, n, 1).getDisplayValues();
  for (let i = 0; i < n; i++) if (String(v[i][0]).trim() === String(val)) return i + 2;
  return -1;
}
function mktWrite_(name, head, keys, row, rec) {
  const s = mktTab_(name, head);
  const vals = keys.map(function (k) {
    const v = rec[k];
    if (v == null) return '';
    if (['sub', 'disc', 'total', 'amount'].indexOf(k) >= 0) return v === '' ? '' : mktNum_(v);
    if (k === 'masa') return v ? "'" + String(v).slice(0, 7) : ''; // teks, biar Sheets nggak ngubah jadi tanggal
    if ((k === 'date' || k === 'due') && /^\d{4}-\d{2}-\d{2}$/.test(String(v))) { const p = String(v).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
    return String(v);
  });
  if (row > 0) {
    const cur = s.getRange(row, 1, 1, keys.length).getValues()[0];
    keys.forEach(function (k, j) { if (rec[k] == null) vals[j] = cur[j]; });
    s.getRange(row, 1, 1, keys.length).setValues([vals]);
  } else s.appendRow(vals);
}
// dipanggil dari invoiceSave_: invoice yang sama (no. invoice sama) di-update, pembayarannya nggak hilang
function mktInvLog_(m, url) {
  const no = String(m.no || '').trim();
  if (!no) return;
  const row = mktFind_(MKT_INV, MKT_INV_H, MKT_INV_K, 'no', no);
  const rec = { no: no, date: m.date, brand: m.brand, company: m.company, pic: m.pic, desc: String(m.desc || '').slice(0, 1500), sub: m.sub, disc: m.disc, total: m.total, file: url };
  if (row < 0) { rec.id = 'inv' + Date.now().toString(36); rec.created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
  mktWrite_(MKT_INV, MKT_INV_H, MKT_INV_K, row, rec);
}
function mktOp_(op) {
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  switch (op.op) {
    case 'mktRead':
      return { ok: true, ver: SCRIPT_VER, inv: mktRows_(MKT_INV, MKT_INV_H, MKT_INV_K), pay: mktRows_(MKT_PAY, MKT_PAY_H, MKT_PAY_K), ads: mktRows_(MKT_ADS, MKT_ADS_H, MKT_ADS_K), exp: mktRows_(MKT_EXP, MKT_EXP_H, MKT_EXP_K) };
    case 'mktInvSave': {
      const r = op.rec || {};
      let row = r.id ? mktFind_(MKT_INV, MKT_INV_H, MKT_INV_K, 'id', r.id) : -1;
      if (row < 0 && !String(r.brand || r.company || '').trim()) throw new Error('mkt_brand: brand / perusahaan wajib diisi');
      if ((row < 0 || r.total != null) && !(mktNum_(r.total) > 0)) throw new Error('mkt_total: total tagihan wajib diisi');
      const rec = {};
      ['no', 'date', 'brand', 'company', 'pic', 'desc', 'sub', 'disc', 'total', 'termin', 'due', 'note'].forEach(function (k) { if (r[k] != null) rec[k] = r[k]; });
      if (r.pph != null) rec.pph = r.pph === 'Ya' || r.pph === 'Tidak' ? r.pph : '';
      if (row < 0) { rec.id = r.id || ('inv' + Date.now().toString(36)); rec.created = now; if (rec.sub == null || rec.sub === '') rec.sub = rec.total; }
      // upload invoice lama (pendataan): file PDF/gambar disimpan ke folder invoice di Drive, link-nya masuk kolom FILE
      if (op.file && op.file.data) {
        const nm = String(op.file.name || 'invoice').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'invoice';
        const bytes = Utilities.base64Decode(String(op.file.data).replace(/^data:[^,]*,/, ''));
        if (bytes.length > 15 * 1024 * 1024) throw new Error('mkt_file: file kegedean (maks 15 MB)');
        rec.file = invoiceFolder_().createFile(Utilities.newBlob(bytes, String(op.file.mime || 'application/pdf'), nm)).getUrl();
      }
      mktWrite_(MKT_INV, MKT_INV_H, MKT_INV_K, row, rec);
      const invId = rec.id || r.id;
      // langsung catat pembayaran (mis. invoice lama yang udah lunas)
      if (op.paid && mktNum_(op.paid.amount) > 0) mktWrite_(MKT_PAY, MKT_PAY_H, MKT_PAY_K, -1, { id: 'pay' + Date.now().toString(36), inv: invId, date: op.paid.date || rec.date || now, amount: op.paid.amount, note: op.paid.note || '', created: now });
      return { ok: true, id: invId, file: rec.file || '' };
    }
    case 'mktInvDelete': {
      const row = mktFind_(MKT_INV, MKT_INV_H, MKT_INV_K, 'id', op.id);
      if (row > 0) mktTab_(MKT_INV, MKT_INV_H).deleteRow(row);
      const ps = mktTab_(MKT_PAY, MKT_PAY_H), n = ps.getLastRow() - 1;
      if (n > 0) { const v = ps.getRange(2, 2, n, 1).getDisplayValues(); for (let i = n - 1; i >= 0; i--) if (String(v[i][0]).trim() === String(op.id)) ps.deleteRow(i + 2); }
      return { ok: true };
    }
    case 'mktPayAdd': {
      const p = op.rec || {};
      if (mktFind_(MKT_INV, MKT_INV_H, MKT_INV_K, 'id', p.inv) < 0) throw new Error('mkt_inv: invoice-nya nggak ketemu');
      if (!(mktNum_(p.amount) > 0)) throw new Error('mkt_amount: nominal pembayaran wajib diisi');
      const id = p.id || ('pay' + Date.now().toString(36));
      if (mktFind_(MKT_PAY, MKT_PAY_H, MKT_PAY_K, 'id', id) > 0) return { ok: true, id: id, dup: true };
      mktWrite_(MKT_PAY, MKT_PAY_H, MKT_PAY_K, -1, { id: id, inv: p.inv, date: p.date || now, amount: p.amount, note: p.note || '', created: now, kind: p.kind === 'pph' ? 'PPh' : '' });
      return { ok: true, id: id };
    }
    case 'mktPayDelete': {
      const row = mktFind_(MKT_PAY, MKT_PAY_H, MKT_PAY_K, 'id', op.id);
      if (row > 0) mktTab_(MKT_PAY, MKT_PAY_H).deleteRow(row);
      return { ok: true };
    }
    case 'mktAdsSave': {
      const r = op.rec || {};
      if (!/^\d{4}-\d{2}/.test(String(r.date || ''))) throw new Error('mkt_ads: bulan wajib diisi');
      if (!(mktNum_(r.amount) > 0)) throw new Error('mkt_ads: nominal AdSense wajib diisi');
      const row = r.id ? mktFind_(MKT_ADS, MKT_ADS_H, MKT_ADS_K, 'id', r.id) : -1;
      const rec = { date: String(r.date).slice(0, 7) + '-01', amount: r.amount, src: r.src || '', note: r.note || '' };
      if (row < 0) { rec.id = r.id || ('ads' + Date.now().toString(36)); rec.created = now; }
      mktWrite_(MKT_ADS, MKT_ADS_H, MKT_ADS_K, row, rec);
      return { ok: true, id: rec.id || r.id };
    }
    case 'mktAdsDelete': {
      const row = mktFind_(MKT_ADS, MKT_ADS_H, MKT_ADS_K, 'id', op.id);
      if (row > 0) mktTab_(MKT_ADS, MKT_ADS_H).deleteRow(row);
      return { ok: true };
    }
    case 'mktExpSave': {
      const r = op.rec || {};
      if (!(mktNum_(r.amount) > 0)) throw new Error('mkt_exp: nominal wajib diisi');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date || ''))) throw new Error('mkt_exp: tanggal bayar wajib diisi');
      if (r.inv && mktFind_(MKT_INV, MKT_INV_H, MKT_INV_K, 'id', r.inv) < 0) throw new Error('mkt_inv: invoice-nya nggak ketemu');
      let row = r.id ? mktFind_(MKT_EXP, MKT_EXP_H, MKT_EXP_K, 'id', r.id) : -1;
      const rec = { date: r.date, cat: r.cat || 'Pajak', kind: r.kind || 'PPh', masa: String(r.masa || r.date).slice(0, 7), amount: r.amount, inv: r.inv || '', note: String(r.note || '').slice(0, 500) };
      if (op.file && op.file.data) {
        const nm = String(op.file.name || 'bukti').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'bukti';
        const bytes = Utilities.base64Decode(String(op.file.data).replace(/^data:[^,]*,/, ''));
        if (bytes.length > 15 * 1024 * 1024) throw new Error('mkt_file: file kegedean (maks 15 MB)');
        const par = invoiceFolder_(), it = par.getFoldersByName('BUKTI PAJAK'), fd = it.hasNext() ? it.next() : par.createFolder('BUKTI PAJAK');
        rec.file = fd.createFile(Utilities.newBlob(bytes, String(op.file.mime || 'application/pdf'), nm)).getUrl();
      }
      if (row < 0) {
        rec.id = r.id || ('exp' + Date.now().toString(36)); rec.created = now;
        if (mktFind_(MKT_EXP, MKT_EXP_H, MKT_EXP_K, 'id', rec.id) > 0) return { ok: true, id: rec.id, dup: true };
      }
      mktWrite_(MKT_EXP, MKT_EXP_H, MKT_EXP_K, row, rec);
      return { ok: true, id: rec.id || r.id, file: rec.file || '' };
    }
    case 'mktExpDelete': {
      const row = mktFind_(MKT_EXP, MKT_EXP_H, MKT_EXP_K, 'id', op.id);
      if (row > 0) mktTab_(MKT_EXP, MKT_EXP_H).deleteRow(row);
      return { ok: true };
    }
    case 'mktCheck': return { ok: true, ver: SCRIPT_VER };
  }
  throw new Error('mkt_op: perintah nggak dikenal');
}
// Jalankan SEKALI dari editor (pilih fungsi ini > Run) buat ngasih izin akses Drive
function izinDrive() { Logger.log('Folder invoice: ' + invoiceFolder_().getName()); }
