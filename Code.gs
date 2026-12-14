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
