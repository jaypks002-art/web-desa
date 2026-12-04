# Migrasi GAS ke Dokploy

GAS tidak berjalan langsung di Dokploy. Peta migrasinya:

| GAS | Dokploy |
|---|---|
| SpreadsheetApp | PostgreSQL atau Google Sheets API dari backend |
| HtmlService/doGet | Server Node.js menyajikan frontend |
| google.script.run | fetch ke endpoint API |
| DriveApp | Object storage/volume server atau Drive API |
| UrlFetchApp ke Fonnte | HTTP request dari backend |
| PropertiesService/settings | Environment variable Dokploy |
| setupDatabase | Migration dan seed database |

Urutan migrasi yang aman: buat API kecil untuk login dan CRUD penduduk, sambungkan frontend ke API, lalu pindahkan modul surat, pengaduan, APBDes, Bansos, berita/potensi/Bumdes, dan WA Fonnte satu per satu.
