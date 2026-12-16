// Penampung kiriman tugas PJJ -> Google Sheets.
// Cara pasang: lihat PANDUAN.md
const KEBIASAAN = ['Bangun pagi','Beribadah','Berolahraga','Makan sehat dan bergizi','Gemar belajar','Bermasyarakat','Tidur cepat'];
const TUGAS = ['Resume 1','Resume 2','Resume 3','Video 7KAIH'];
const HEADER = ['Waktu','Nama','Tugas','Kebiasaan 7KAIH','Tautan','Catatan'];
const KELAS = [];
['7','8','9'].forEach(j => 'ABCDEFGHIJ'.split('').forEach(h => KELAS.push(j + h)));

function aman(s, maks) {
  s = String(s || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, maks);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // cegah rumus nyasar di Sheet
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return ContentService.createTextOutput('ok'); // jebakan bot
  const nama = aman(p.nama, 80), kelas = aman(p.kelas, 4), tugas = aman(p.tugas, 20), kebiasaan = aman(p.kebiasaan, 40),
        tautan = String(p.tautan || '').trim().slice(0, 500), catatan = aman(p.catatan, 300);
  if (!nama || KELAS.indexOf(kelas) < 0 || TUGAS.indexOf(tugas) < 0 ||
      (tugas === 'Video 7KAIH' && KEBIASAAN.indexOf(kebiasaan) < 0) || !/^https?:\/\/\S+$/i.test(tautan))
    return ContentService.createTextOutput('invalid');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(kelas);
    if (!sh) {
      sh = ss.insertSheet(kelas);
      sh.appendRow(HEADER);
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date(), nama, tugas, kebiasaan, tautan, catatan]);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput('ok');
}

function doGet() { return ContentService.createTextOutput('Penampung tugas PJJ aktif.'); }

// Jalankan sekali dari editor: membuat tab Beranda (daftar tautan + jumlah kiriman) dan 30 tab kelas.
function siapkan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const b = ss.getSheetByName('Beranda') || ss.insertSheet('Beranda', 0);
  b.clear();
  b.getRange(1, 1, 1, 3).setValues([['Kelas', 'Buka', 'Jumlah kiriman']]).setFontWeight('bold');
  KELAS.forEach((k, i) => {
    let sh = ss.getSheetByName(k);
    if (!sh) {
      sh = ss.insertSheet(k);
      sh.appendRow(HEADER);
      sh.setFrozenRows(1);
    } else {
      sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
    }
    const r = i + 2;
    b.getRange(r, 1).setValue(k);
    b.getRange(r, 2).setFormula('=HYPERLINK("#gid=' + sh.getSheetId() + '","Buka sheet ' + k + '")');
    b.getRange(r, 3).setFormula("=MAX(0,COUNTA('" + k + "'!B:B)-1)");
  });
  b.setFrozenRows(1);
  ss.setActiveSheet(b);
  ss.moveActiveSheet(1);
}
