# Web Desa DIGIDES — Versi GitHub Aman

Repositori ini berisi versi Google Apps Script (GAS) web desa yang sudah dibersihkan untuk GitHub publik.

## Isi

- `setup.gs` — menyiapkan Spreadsheet, folder Drive, dan sheet DIGIDES.
- `code.gs` — backend Apps Script untuk login, CRUD, portal publik, pengaduan, Bansos, export, upload Drive, dan notifikasi WhatsApp Fonnte.
- `index.html` — frontend Apps Script.
- `SECURITY.md` — aturan keamanan sebelum deploy.
- `MIGRASI-DOKPLOY.md` — peta migrasi dari GAS ke Dokploy.

## Cara memakai di Apps Script

1. Buat proyek Google Apps Script baru.
2. Salin isi `setup.gs`, `code.gs`, dan `index.html` ke proyek tersebut.
3. Jalankan `setupDatabase` sekali untuk membuat Spreadsheet dan sheet.
4. Buat admin pertama secara manual di sheet `TB_USERS`. Jangan menulis password admin di kode.
5. Deploy sebagai Web App dari Apps Script.

## Catatan penting

Versi publik ini menonaktifkan seed data contoh dan admin default. Token Fonnte harus diisi lewat pengaturan aplikasi/Spreadsheet atau Script Properties, bukan ditulis di GitHub. Data warga asli, NIK, nomor WhatsApp, password, token, dan ID produksi tidak boleh di-commit ke repositori publik.
