/**
 * LOADER — TIMELINE KALENDER + INVOICE (Shoe Police)
 * Tempel SEKALI di Apps Script (gantiin semua isi Code.gs), lalu file ini nggak perlu diubah lagi.
 *
 * Kode aslinya diambil otomatis dari GitHub: oqaja/timeline-kalender -> apps-script/Code.gs
 * Update di GitHub kepakai sendiri paling lambat ±1 jam (dicek otomatis tiap jam di belakang layar,
 * jadi request dari app nggak pernah nunggu GitHub). Mau langsung: Run updateSekarang,
 * atau buka <URL exec>?update=1 di browser. Nggak perlu copas / Deploy ulang.
 * Kalau GitHub lagi nggak bisa diakses, dipakai salinan terakhir yang tersimpan.
 *
 * Fungsi yang bisa di-Run manual dari editor:
 *   izinSemua      -> SEKALI di awal, buat ngasih izin (Sheet, Drive, Docs, internet) + pasang cek update tiap jam
 *   updateSekarang -> paksa ambil kode terbaru dari GitHub saat itu juga
 *   pasangTiapJam  -> pasang pemicu kerjaan rutin tiap jam (mis. ngisi POST ID YT Video Panjang). izinSemua juga masang ini.
 */
const LOADER_SRC = 'https://raw.githubusercontent.com/oqaja/timeline-kalender/main/apps-script/Code.gs';
const LOADER_TTL = 21600; // detik: simpanan kode di cache (maks 6 jam; diperbarui tiap jam oleh pemicu)
const LOADER_KEY = 'LOADER_SRC_';

function doGet(e) { return app_('doGet')(e); }
function doPost(e) { return app_('doPost')(e); }

function izinSemua() {
  // nyentuh semua layanan yang dipakai kode utama, biar Google minta izinnya sekalian
  SpreadsheetApp.getActive().getName();
  DriveApp.getRootFolder().getName();
  UrlFetchApp.fetch(LOADER_SRC, { muteHttpExceptions: true });
  CacheService.getScriptCache().get('x');
  LockService.getScriptLock();
  PropertiesService.getScriptProperties().getKeys();
  // pemicu: ambil kode terbaru dari GitHub tiap jam (dibuang dulu yang lama biar nggak dobel)
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'updateOtomatis') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('updateOtomatis').timeBased().everyHours(1).create();
  pasangTiapJam();
  updateSekarang();
  ['izinDrive', 'izinDocs'].forEach(function (n) { const f = app_(n); if (f) { try { f(); } catch (e) { Logger.log(n + ': ' + e); } } });
}

function updateSekarang() {
  CacheService.getScriptCache().remove('app_src');
  const src = fetchSrc_();
  if (!src) throw new Error('Gagal ambil kode dari GitHub');
  Logger.log('Kode terbaru kepasang (' + src.length + ' karakter).');
}

function updateOtomatis() { try { updateSekarang(); } catch (err) {} }

// kerjaan rutin dari kode utama (tiapJam_ di Code.gs). Pemicunya dipasang sekali; isi kerjaannya bisa nambah tanpa ubah Loader.
function tiapJam() { const f = app_('tiapJam_'); if (f) f(); }
function pasangTiapJam() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tiapJam') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tiapJam').timeBased().everyHours(1).create();
  Logger.log('Pemicu tiapJam kepasang (jalan tiap jam).');
}

// ---------------------------------------------------------------------------
function fetchSrc_() {
  try {
    const r = UrlFetchApp.fetch(LOADER_SRC + '?t=' + Date.now(), { muteHttpExceptions: true });
    const s = r.getResponseCode() === 200 ? r.getContentText() : '';
    if (s.indexOf('TIMELINE KALENDER') >= 0 && s.indexOf('function doPost') >= 0) {
      saveBackup_(s); // salinan utama di Properti skrip (nggak ada batas 100KB per isi kayak cache)
      // Cache cuma pelengkap biar cepat: maks 100KB per isi, Code.gs bisa lebih gede -> gagal di-cache juga nggak apa-apa
      try { CacheService.getScriptCache().put('app_src', s, LOADER_TTL); } catch (e) {}
      return s;
    }
  } catch (err) {}
  return '';
}
function saveBackup_(s) {
  const p = PropertiesService.getScriptProperties(), size = 8000, n = Math.ceil(s.length / size), o = {};
  for (let i = 0; i < n; i++) o[LOADER_KEY + i] = s.slice(i * size, (i + 1) * size);
  o[LOADER_KEY + 'N'] = String(n);
  p.setProperties(o, false); // false = properti lain (EDIT_PIN dll) tetap aman
}
function readBackup_() {
  const all = PropertiesService.getScriptProperties().getProperties(), n = Number(all[LOADER_KEY + 'N'] || 0);
  let s = '';
  for (let i = 0; i < n; i++) s += all[LOADER_KEY + i] || '';
  return s;
}
let app__ = null;
function app_(name) {
  if (!app__) {
    // urutan: cache (cepat) -> salinan di Properti (cepat) -> GitHub (lambat, cuma kalau belum pernah ada)
    let src = CacheService.getScriptCache().get('app_src');
    if (!src) { src = readBackup_(); if (src) { try { CacheService.getScriptCache().put('app_src', src, LOADER_TTL); } catch (e) {} } }
    if (!src) src = fetchSrc_();
    if (!src) throw new Error('loader: kode belum pernah ke-download dari GitHub. Run updateSekarang.');
    // eval di dalam closure ini bisa ngakses semua fungsi/const dari Code.gs
    app__ = new Function(src + '\n;return function (n) { try { return eval(n); } catch (e) { return null; } };')();
  }
  const f = app__(name);
  if (typeof f !== 'function' && name.indexOf('izin') !== 0) throw new Error('loader: fungsi ' + name + ' nggak ada di Code.gs');
  return f;
}

// Biar Google minta izin Drive PENUH (bikin file), bukan cuma baca.
// Google nentuin izin dari kode yang kelihatan di file ini, dan kode dari GitHub nggak kebaca,
// jadi fungsi ini wajib ada walau nggak pernah dipanggil.
function izinDriveTulis_() { DriveApp.createFile('x', 'x').setTrashed(true); }

// Biar Google minta izin Google Docs (baca & edit brief di Doc "Brief Konten SMO"). Sama kayak di atas:
// wajib ada di file ini walau nggak pernah dipanggil.
function izinDocsTulis_() { DocumentApp.openById('x').getBody().appendParagraph('x'); }
