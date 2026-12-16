// Penampung kiriman tugas PJJ -> Google Sheets.
// Cara pasang: lihat PANDUAN.md
const NAMA_SHEET = 'Kiriman';
const KEBIASAAN = ['Bangun pagi','Beribadah','Berolahraga','Makan sehat dan bergizi','Gemar belajar','Bermasyarakat','Tidur cepat'];
const KELAS = [];
['7','8','9'].forEach(j => 'ABCDEFGHIJ'.split('').forEach(h => KELAS.push(j + h)));

function aman(s, maks) {
  s = String(s || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, maks);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // cegah rumus nyasar di Sheet
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return ContentService.createTextOutput('ok'); // jebakan bot
  const nama = aman(p.nama, 80), kelas = aman(p.kelas, 4), kebiasaan = aman(p.kebiasaan, 40),
        tautan = String(p.tautan || '').trim().slice(0, 500), catatan = aman(p.catatan, 300);
  if (!nama || KELAS.indexOf(kelas) < 0 || KEBIASAAN.indexOf(kebiasaan) < 0 || !/^https?:\/\/\S+$/i.test(tautan))
    return ContentService.createTextOutput('invalid');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(NAMA_SHEET);
    if (!sh) {
      sh = ss.insertSheet(NAMA_SHEET);
      sh.appendRow(['Waktu','Kelas','Nama','Kebiasaan 7KAIH','Tautan video','Catatan']);
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date(), kelas, nama, kebiasaan, tautan, catatan]);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput('ok');
}

function doGet() { return ContentService.createTextOutput('Penampung tugas PJJ aktif.'); }
