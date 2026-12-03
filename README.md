# Pendaftaran PTI — Sekolah Binekas

Aplikasi booking jadwal **Parent-Teacher Interview** (guru kelas, guru bidang studi, tasmi).

- **Halaman orang tua:** `index.html` (GitHub Pages)
- **Halaman admin:** `index.html#admin` (login email + password)
- **Backend:** Google Apps Script (`Code.gs` + `index.html` sebagai `Index`) di akun PTI sekolah. Data tersimpan di Google Sheet, email dikirim lewat Gmail, dan ekspor disimpan ke Google Drive (folder "Arsip PTI").

Halaman di GitHub Pages memanggil Web App Apps Script lewat `API_URL` di `index.html`.
