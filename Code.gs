/**
 * Penulis balik Dashboard Commercial VexaGame ke Google Sheets.
 * Dipasang di spreadsheet: Extensions > Apps Script. Lihat README.md.
 */
const PIPELINE = 'Pipeline';
const LOGSHEET = 'Update Harian';
// nomor kolom di tab Pipeline (A=1), sesuai urutan kolom sheet
const COL = {name: 1, prioritas: 2, tipe: 3, kategori: 4, sumber: 5, worker: 6, picPartner: 7, kontak: 8,
             stage: 9, enteredAt: 10, nextAction: 11, nextFollow: 12, estimasi: 13, alasan: 14, notes: 15};
const NCOL = 15;
// ID spreadsheet tujuan. Dipakai bila skrip dibuat terpisah (bukan dari Extensions > Apps Script di spreadsheet).
const SHEET_ID = '1cschlw30iYU0DTZS6WirXSQs4W2IfQtvIf07NpWbJ8U';
function ss_() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID); }
const DATE_KEYS = ['enteredAt', 'nextFollow'];

// Kode akses edit (bagikan hanya ke tim). Ganti kalau bocor, lalu deploy versi baru.
const TOKEN = '3-zx3DjvKvLI1sHNqTDMO_8aBis7_ff4';

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function norm_(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function ok_(t) { return !!TOKEN && t === TOKEN; }

function logSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(LOGSHEET);
  if (!sh) {
    sh = ss.insertSheet(LOGSHEET);
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('G:G').setNumberFormat('@');
    sh.appendRow(['ts', 'tanggal', 'partner', 'pekerja', 'apa yang terjadi', 'follow up', 'tanggal follow up', 'tahap']);
    sh.setFrozenRows(1);
  }
  return sh;
}


// ===== Berita langsung (tanpa GitHub Actions) =====
// Dashboard memanggil ?action=news. Hasil disimpan 30 menit agar tidak membebani kuota.
const NEWS_FEEDS = [
  {source: 'detikInet', url: 'https://rss.detik.com/index.php/inet', type: 'filter'},
  {source: 'Kompas.com', url: 'https://tekno.kompas.com/rss', type: 'filter'},
  {source: 'CNN Indonesia', url: 'https://www.cnnindonesia.com/teknologi/rss', type: 'filter'},
  {source: 'Antara', url: 'https://www.antaranews.com/rss/tekno.xml', type: 'filter'},
  {source: 'Tempo', url: 'https://rss.tempo.co/tekno', type: 'filter'},
  {source: 'DailySocial', url: 'https://dailysocial.id/feed', type: 'filter'},
  {source: 'Esports.id', url: 'https://www.esports.id/feed', type: 'game'},
  {source: 'PC Gamer', url: 'https://www.pcgamer.com/rss/', type: 'game'},
  {source: 'IGN', url: 'https://feeds.feedburner.com/ign/all', type: 'game'},
  {source: 'Game Developer', url: 'https://www.gamedeveloper.com/rss.xml', type: 'game'},
  {source: 'Esports Insider', url: 'https://esportsinsider.com/feed', type: 'game'},
  {source: 'The Verge', url: 'https://www.theverge.com/rss/index.xml', type: 'tech'},
  {source: 'TechCrunch', url: 'https://techcrunch.com/feed/', type: 'tech'}
];
const NEWS_KEEP = /\b(game|gim|gamer|esports?|e-sports?|mobile legends|mlbb|mpl|dota|valorant|league of legends|honor of kings|wild rift|free fire|pubg|roblox|steam|nintendo|playstation|ps5|xbox|gpu|nvidia|rtx|konsol|console|top[- ]?up|voucher game|e-?wallet|dompet digital|gopay|shopeepay|qris|ppob|payment gateway)\b/i;
const NEWS_TECH = /\b(ai|chip|gpu|semikonduktor|semiconductor|smartphone|nvidia|openai|anthropic|google|apple|microsoft|teknologi)\b/i;

function newsDecode_(s) {
  return String(s).replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&')
    .replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
}
function newsTag_(b, name) {
  const m = b.match(new RegExp('<' + name + '(?:\\s[^>]*)?>([\\s\\S]*?)</' + name + '>', 'i'));
  return m ? newsDecode_(m[1]) : '';
}
function newsParse_(xml) {
  const out = [];
  const blocks = xml.match(/<item[\s>][\s\S]*?<\/item>|<entry[\s>][\s\S]*?<\/entry>/gi) || [];
  blocks.forEach(b => {
    const title = newsTag_(b, 'title');
    let link = newsTag_(b, 'link');
    if (!link) { const m = b.match(/<link[^>]*href=["']([^"']+)["']/i); link = m ? m[1] : ''; }
    const when = newsTag_(b, 'pubDate') || newsTag_(b, 'published') || newsTag_(b, 'updated') || newsTag_(b, 'dc:date');
    const ts = Date.parse(when);
    if (title && /^https:\/\//.test(link) && !isNaN(ts)) out.push({title: title, url: link, ts: ts});
  });
  return out;
}
function news_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('news_v1');
  if (hit) return JSON.parse(hit);
  const reqs = NEWS_FEEDS.map(f => ({url: f.url, muteHttpExceptions: true, followRedirects: true, headers: {'User-Agent': 'Mozilla/5.0 (VexaGame dashboard)'}}));
  const res = UrlFetchApp.fetchAll(reqs);
  const items = [];
  res.forEach((r, i) => {
    const f = NEWS_FEEDS[i];
    try {
      if (r.getResponseCode() !== 200) return;
      newsParse_(r.getContentText())
        .filter(e => f.type !== 'filter' || NEWS_KEEP.test(e.title) || NEWS_TECH.test(e.title))
        .sort((a, b) => b.ts - a.ts).slice(0, 12)
        .forEach(e => items.push({
          id: 'live-' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, e.url)).slice(0, 12),
          title: e.title.slice(0, 200), summary: '', source: f.source, url: e.url, ts: e.ts,
          date: Utilities.formatDate(new Date(e.ts), 'Asia/Jakarta', 'yyyy-MM-dd'),
          category: f.type === 'tech' ? 'Tech' : 'Industri Game'
        }));
    } catch (err) { /* feed yang gagal dilewati */ }
  });
  items.sort((a, b) => b.ts - a.ts);
  const out = {ok: true, at: Date.now(), news: items.slice(0, 120)};
  try { cache.put('news_v1', JSON.stringify(out), 1800); } catch (err) { /* terlalu besar, lewati cache */ }
  return out;
}

// Dashboard membaca riwayat update harian dari sini
function doGet(e) {
  try {
    if (e.parameter.action === 'news') return out_(news_());  // berita publik, tanpa kode akses
    if (!ok_(e.parameter.token)) return out_({ok: false, error: 'Kode akses salah'});
    if (e.parameter.action === 'updates') {
      const v = logSheet_().getDataRange().getValues().slice(1).slice(-500);
      return out_({ok: true, updates: v.map(r => ({
        id: 'u' + r[0], ts: Number(r[0]), date: String(r[1]), partnerName: String(r[2]), worker: String(r[3]),
        happened: String(r[4]), todo: String(r[5]), nextDate: String(r[6]), stage: String(r[7])
      }))});
    }
    return out_({ok: true});
  } catch (err) { return out_({ok: false, error: String(err)}); }
}

function date_(v, tz) {
  if (v === '' || v == null) return '';
  const m = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) throw new Error('Format tanggal tidak valid: ' + v);
  return Utilities.parseDate(m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2), tz, 'yyyy-MM-dd');
}
function val_(k, v, tz) {
  if (DATE_KEYS.indexOf(k) >= 0) return date_(v, tz);
  if (k === 'estimasi') { const n = Number(String(v).replace(/[^0-9.]/g, '')); return v === '' || isNaN(n) ? '' : n; }
  return v;
}
function apply_(sh, row, f, tz) {
  for (const k in f) {
    const c = COL[k]; if (!c) continue;
    sh.getRange(row, c).setValue(val_(k, f[k], tz));
  }
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (!ok_(b.token)) return out_({ok: false, error: 'Kode akses salah'});
    const ss = ss_();
    // zona waktu spreadsheet kadang kosong; cadangan: zona waktu skrip, lalu WIB
    const tz = String(ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Jakarta');
    const sh = ss.getSheetByName(PIPELINE);
    if (!sh) throw new Error('Tab Pipeline tidak ditemukan');
    const data = sh.getDataRange().getValues();
    const hdr = data.findIndex(r => String(r[0]).trim() === 'Nama partner');
    if (hdr < 0) throw new Error('Header "Nama partner" tidak ditemukan');
    const find = n => { const k = norm_(n); for (let i = hdr + 1; i < data.length; i++) if (norm_(data[i][0]) === k) return i + 1; return -1; };

    if (b.action === 'add') {
      const r = b.row || {};
      if (!String(r.name || '').trim()) throw new Error('Nama partner kosong');
      if (find(r.name) > 0) throw new Error('Nama partner sudah ada di sheet');
      // pakai baris kosong pertama di bawah header; kalau tidak ada, tambah baris baru di akhir
      let target = -1;
      for (let i = hdr + 1; i < data.length; i++) {
        if (data[i].slice(0, NCOL).every(v => String(v).trim() === '')) { target = i + 1; break; }
      }
      if (target < 0) target = data.length + 1;
      if (target > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
      // salin format dan dropdown dari baris di atasnya supaya tampilan sama dengan baris lain
      const srcRow = target - 1 > hdr + 1 ? target - 1 : hdr + 2;
      const dst = sh.getRange(target, 1, 1, NCOL);
      if (srcRow !== target) {
        const src = sh.getRange(srcRow, 1, 1, NCOL);
        src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      }
      const row = new Array(NCOL).fill('');
      for (const k in COL) if (r[k] !== undefined) row[COL[k] - 1] = val_(k, r[k], tz);
      if (!r.sumber) row[COL.sumber - 1] = 'Dashboard';
      dst.setValues([row]);
    } else if (b.action === 'update' || b.action === 'logUpdate') {
      const row = find(b.name);
      if (row > 0) apply_(sh, row, b.fields || {}, tz);
      else if (b.action === 'update') throw new Error('Partner tidak ditemukan di sheet: ' + b.name);
      if (b.action === 'logUpdate' && b.log) {
        const l = b.log;
        logSheet_().appendRow([Date.now(), l.date || '', l.partnerName || '', l.worker || '', l.happened || '', l.todo || '', l.nextDate || '', l.stage || '']);
      }
    } else if (b.action === 'delete') {
      const row = find(b.name);
      if (row < 0) throw new Error('Partner tidak ditemukan di sheet: ' + b.name);
      sh.deleteRow(row);
    } else {
      throw new Error('Aksi tidak dikenal');
    }
    return out_({ok: true});
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  } finally {
    lock.releaseLock();
  }
}
