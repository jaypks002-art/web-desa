# Keamanan

- Jangan commit token Fonnte, API key, password, PIN, atau kredensial admin.
- Jangan commit data warga asli, NIK, nomor WhatsApp, atau ekspor Spreadsheet produksi.
- Buat admin pertama manual di `TB_USERS` dengan password kuat.
- Untuk produksi, pertimbangkan hashing password dan audit akses sebelum migrasi ke server sendiri.
- Repositori publik hanya untuk kode yang sudah dibersihkan. Backup GAS asli sebaiknya disimpan di repositori Private.
