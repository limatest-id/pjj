// Penampung kiriman tugas PJJ -> Google Sheets (+ foto resume ke Google Drive).
// Cara pasang: lihat PANDUAN.md
const KEBIASAAN = ['Bangun pagi','Beribadah','Berolahraga','Makan sehat dan bergizi','Gemar belajar','Bermasyarakat','Tidur cepat'];
const TUGAS = ['Resume 1','Resume 2','Resume 3','Video 7KAIH'];
const HEADER = ['Waktu','Nama','Tugas','Kebiasaan 7KAIH','Tautan','Catatan'];
const MAKS_FOTO = 5;
const KELAS = [];
['7','8','9'].forEach(j => 'ABCDEFGHIJ'.split('').forEach(h => KELAS.push(j + h)));

function aman(s, maks) {
  s = String(s || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, maks);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // cegah rumus nyasar di Sheet
}

// Folder "Resume PJJ" di Drive Ibu, dengan subfolder per kelas.
function folderKelas(kelas) {
  const props = PropertiesService.getScriptProperties();
  let root = null;
  try { const id = props.getProperty('FOLDER'); if (id) root = DriveApp.getFolderById(id); } catch (e) {}
  if (!root) { root = DriveApp.createFolder('Resume PJJ'); props.setProperty('FOLDER', root.getId()); }
  const it = root.getFoldersByName(kelas);
  return it.hasNext() ? it.next() : root.createFolder(kelas);
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (x) { p = (e && e.parameter) || {}; }
  if (p.website) return ContentService.createTextOutput('ok'); // jebakan bot
  const nama = aman(p.nama, 80), kelas = aman(p.kelas, 4), tugas = aman(p.tugas, 20),
        kebiasaan = aman(p.kebiasaan, 40), catatan = aman(p.catatan, 300);
  let tautan = String(p.tautan || '').trim().slice(0, 500);
  const video = tugas === 'Video 7KAIH';
  const foto = Array.isArray(p.foto) ? p.foto.slice(0, MAKS_FOTO) : [];
  if (!nama || KELAS.indexOf(kelas) < 0 || TUGAS.indexOf(tugas) < 0) return ContentService.createTextOutput('invalid');
  if (video) {
    if (KEBIASAAN.indexOf(kebiasaan) < 0 || !/^https?:\/\/\S+$/i.test(tautan)) return ContentService.createTextOutput('invalid');
  } else {
    if (!foto.length) return ContentService.createTextOutput('invalid');
    const dir = folderKelas(kelas), stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd-HHmmss');
    const bersih = nama.replace(/[^A-Za-z0-9]+/g, '_').slice(0, 30);
    const tautanFoto = [];
    for (let i = 0; i < foto.length; i++) {
      if (typeof foto[i] !== 'string' || foto[i].length > 4000000) continue;
      const bytes = Utilities.base64Decode(foto[i]);
      if (bytes[0] !== -1 || bytes[1] !== -40) continue; // harus JPEG
      const berkas = dir.createFile(Utilities.newBlob(bytes, 'image/jpeg',
        kelas + '_' + bersih + '_' + tugas.replace(' ', '') + '_' + (i + 1) + '_' + stamp + '.jpg'));
      tautanFoto.push(berkas.getUrl());
    }
    if (!tautanFoto.length) return ContentService.createTextOutput('invalid');
    tautan = tautanFoto.join('\n');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(kelas);
    if (!sh) { sh = ss.insertSheet(kelas); sh.appendRow(HEADER); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), nama, tugas, kebiasaan, tautan, catatan]);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput('ok');
}

// Daftar nama per kelas dari tab "Siswa" (kolom A = Nama, kolom C = Kelas). Hanya nama yang dikirim.
function doGet(e) {
  const kelas = e && e.parameter && e.parameter.kelas;
  if (!kelas || KELAS.indexOf(kelas) < 0) return ContentService.createTextOutput('Penampung tugas PJJ aktif.');
  const cache = CacheService.getScriptCache(), kunci = 'nama_' + kelas;
  let isi = cache.get(kunci);
  if (!isi) {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Siswa');
    const nama = [];
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
        if (String(r[2]).trim() === kelas && String(r[0]).trim()) nama.push(String(r[0]).trim());
      });
    }
    nama.sort((a, b) => a.localeCompare(b, 'id'));
    isi = JSON.stringify({ nama: nama });
    cache.put(kunci, isi, 21600);
  }
  return ContentService.createTextOutput(isi).setMimeType(ContentService.MimeType.JSON);
}

// Jalankan sekali dari editor: membuat tab Beranda, 30 tab kelas, dan folder Drive per kelas.
function siapkan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  CacheService.getScriptCache().removeAll(KELAS.map(k => 'nama_' + k)); // segarkan daftar nama
  const b = ss.getSheetByName('Beranda') || ss.insertSheet('Beranda', 0);
  b.clear();
  b.getRange(1, 1, 1, 3).setValues([['Kelas', 'Buka', 'Jumlah kiriman']]).setFontWeight('bold');
  KELAS.forEach((k, i) => {
    folderKelas(k);
    let sh = ss.getSheetByName(k);
    if (!sh) { sh = ss.insertSheet(k); sh.appendRow(HEADER); sh.setFrozenRows(1); }
    else { sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]); }
    const r = i + 2;
    b.getRange(r, 1).setValue(k);
    b.getRange(r, 2).setFormula('=HYPERLINK("#gid=' + sh.getSheetId() + '","Buka sheet ' + k + '")');
    b.getRange(r, 3).setFormula("=MAX(0,COUNTA('" + k + "'!B:B)-1)");
  });
  b.setFrozenRows(1);
  ss.setActiveSheet(b);
  ss.moveActiveSheet(1);
}
