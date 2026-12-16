# Pasang penampung Google Sheets (sekali saja, ±3 menit)

1. Buka sheets.new, beri nama misalnya **Tugas PJJ**.
2. Menu **Ekstensi → Apps Script**. Hapus isi bawaan, tempel seluruh isi `Code.gs`, lalu simpan.
3. Klik **Terapkan → Deployment baru → jenis: Aplikasi web**.
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja**
4. Klik **Terapkan**, izinkan akses, lalu salin **URL aplikasi web** (berakhiran `/exec`).
5. Di `index.html`, ganti nilai `ENDPOINT` dengan URL itu, lalu commit.

Jalankan fungsi `siapkan` sekali untuk membuat tab Beranda dan 30 tab kelas. Kiriman masuk ke tab sesuai kelas: Waktu, Nama, Tugas, Kebiasaan 7KAIH, Tautan, Catatan.
Kalau Code.gs diubah, buat **Deployment baru** (bukan sekadar simpan) agar perubahan berlaku.

## Daftar nama siswa
Tempel data siswa (kolom Nama, Jenis Kelamin, Kelas, Agama) ke tab bernama **Siswa** di Sheet, baris 1 judul. Formulir hanya memakai kolom Nama dan Kelas, dan hanya nama yang ditampilkan ke siswa. Setelah mengubah data, jalankan `siapkan` untuk menyegarkan.

## Foto resume
Foto resume diunggah siswa langsung, lalu disimpan di folder **Resume PJJ** (subfolder per kelas) di Google Drive pemilik skrip. Tautan fotonya tercatat di kolom Tautan. Saat pertama kali dijalankan, Apps Script meminta izin akses Drive.
