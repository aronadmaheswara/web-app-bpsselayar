/**
 * APLIKASI WEB SOSIAL SELAYAR
 * Daftar aplikasi dibaca dari Google Sheet dengan kolom:
 * Nama | Link/URL | Spreadsheet | Editor | Gambar (opsional) | Deskripsi (opsional) | Tahun (opsional)
 * Tambah baris baru di sheet = aplikasi baru otomatis muncul.
 */

// Kosongkan jika script dibuat dari menu Ekstensi > Apps Script di dalam sheet daftar.
// Isi dengan ID spreadsheet jika script berdiri sendiri.
const SHEET_ID = '';
// Kosongkan untuk memakai sheet (tab) pertama.
const SHEET_NAME = '';
// Ikon tab untuk versi Apps Script: isi dengan URL https gambar PNG (misal favicon.png di GitHub Pages Anda). Boleh kosong.
const FAVICON_URL = '';

function doPost(e) {
  // Dipakai saat halaman di-hosting di GitHub Pages / Netlify untuk menambah aplikasi.
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    out = addApp(b.data, b.pin);
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  // Mode API: dipakai saat halaman di-hosting di GitHub Pages / Netlify.
  if (e && e.parameter && e.parameter.api) {
    return ContentService.createTextOutput(JSON.stringify(getApps()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('APLIKASI WEB SOSIAL SELAYAR')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  if (FAVICON_URL) out.setFaviconUrl(FAVICON_URL);
  return out;
}

function getApps() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  const sh = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('Sheet "' + SHEET_NAME + '" tidak ditemukan.');

  const rt = sh.getDataRange().getRichTextValues();
  if (rt.length < 2) return [];

  // Kolom dikenali dari nama header, jadi urutan kolom boleh berubah.
  const head = rt[0].map(c => String(c.getText()).trim().toLowerCase());
  const col = names => head.findIndex(h => names.includes(h));
  const iNama = col(['nama', 'aplikasi', 'judul']);
  const iUrl = col(['link/url', 'link', 'url']);
  const iSheet = col(['spreadsheet', 'sheet']);
  const iEdit = col(['editor', 'script', 'kode']);
  const iImg = col(['gambar', 'image', 'foto']);
  const iDesc = col(['deskripsi', 'keterangan']);
  const iTahun = col(['tahun', 'year']);
  if (iNama < 0 || iUrl < 0) throw new Error('Header "Nama" dan "Link/URL" wajib ada di baris pertama.');

  const link = (row, i) => {
    if (i < 0) return '';
    const c = row[i];
    const u = (c.getLinkUrl() || c.getText() || '').trim();
    return /^https?:\/\//i.test(u) ? u : '';
  };

  return rt.slice(1)
    .map(r => ({
      nama: String(r[iNama].getText()).trim(),
      url: link(r, iUrl),
      sheet: link(r, iSheet),
      editor: link(r, iEdit),
      gambar: link(r, iImg),
      deskripsi: iDesc < 0 ? '' : String(r[iDesc].getText()).trim(),
      tahun: iTahun < 0 ? '' : String(r[iTahun].getText()).trim()
    }))
    .filter(a => a.nama && a.url);
}

// Preferensi tampilan (tema dan warna) tersimpan per pengguna.
function getPrefs() {
  return PropertiesService.getUserProperties().getProperty('abem_prefs');
}
function setPrefs(s) {
  PropertiesService.getUserProperties().setProperty('abem_prefs', String(s).slice(0, 9000));
}

// ---------- Tambah aplikasi lewat halaman ----------
// PIN admin disimpan di Project Settings > Script Properties dengan nama ADMIN_PIN.
// Jika belum diisi, fitur tambah ditolak.
const ALIAS_ = {
  nama: ['nama', 'aplikasi', 'judul'],
  url: ['link/url', 'link', 'url'],
  sheet: ['spreadsheet', 'sheet'],
  editor: ['editor', 'script', 'kode'],
  gambar: ['gambar', 'image', 'foto'],
  deskripsi: ['deskripsi', 'keterangan'],
  tahun: ['tahun', 'year']
};
const HEADER_ = { sheet: 'Spreadsheet', editor: 'Editor', gambar: 'Gambar', deskripsi: 'Deskripsi', tahun: 'Tahun' };

function checkPin_(pin) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!real) throw new Error('PIN admin belum diatur di Script Properties (ADMIN_PIN).');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pin_fail') || 0);
  if (fails >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
  if (String(pin || '') !== real) {
    cache.put('pin_fail', String(fails + 1), 600);
    throw new Error('PIN salah.');
  }
}

function addApp(data, pin) {
  checkPin_(pin);
  data = data || {};
  const text = v => {
    v = String(v == null ? '' : v).trim().slice(0, 500);
    return /^[=+\-@]/.test(v) ? "'" + v : v; // cegah formula tersisip
  };
  const link = k => {
    const v = String(data[k] || '').trim().slice(0, 1000);
    if (v && !/^https?:\/\//i.test(v)) throw new Error('Link harus diawali http:// atau https://');
    return v;
  };
  const rec = {
    nama: text(data.nama), url: link('url'), sheet: link('sheet'), editor: link('editor'),
    gambar: link('gambar'), deskripsi: text(data.deskripsi), tahun: text(data.tahun)
  };
  if (!rec.nama) throw new Error('Nama wajib diisi.');
  if (!rec.url) throw new Error('Link/URL wajib diisi.');
  if (rec.tahun && !/^\d{4}$/.test(rec.tahun)) throw new Error('Tahun harus 4 angka, misalnya 2026.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
    const sh = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
    if (!sh) throw new Error('Sheet tidak ditemukan.');
    const head = sh.getLastColumn()
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim().toLowerCase())
      : [];
    const idx = {};
    Object.keys(ALIAS_).forEach(k => {
      let i = head.findIndex(h => ALIAS_[k].includes(h));
      if (i < 0 && rec[k] && HEADER_[k]) {       // kolom opsional dibuat otomatis bila perlu
        i = head.length;
        head.push(HEADER_[k].toLowerCase());
        sh.getRange(1, i + 1).setValue(HEADER_[k]);
      }
      idx[k] = i;
    });
    if (idx.nama < 0 || idx.url < 0) throw new Error('Header "Nama" dan "Link/URL" wajib ada di baris pertama.');

    const last = sh.getLastRow();
    if (last > 1) {
      const vals = sh.getRange(2, 1, last - 1, head.length).getValues();
      const dup = vals.some(r =>
        String(r[idx.nama]).trim().toLowerCase() === rec.nama.toLowerCase() &&
        (idx.tahun < 0 ? '' : String(r[idx.tahun]).trim()) === rec.tahun);
      if (dup) throw new Error('Aplikasi dengan nama dan tahun yang sama sudah ada.');
    }
    const row = new Array(head.length).fill('');
    Object.keys(idx).forEach(k => { if (idx[k] >= 0) row[idx[k]] = rec[k]; });
    sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}
