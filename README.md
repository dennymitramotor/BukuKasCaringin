# Buku Kas POS Caringin

Aplikasi pencatatan kas harian (pemasukan Cash/Debit/QRIS, pengeluaran, setoran, laporan WhatsApp).

- `index.html` : aplikasi (satu file, tanpa build)
- `Code.gs`    : Google Apps Script penghubung ke Google Sheet "Buku Kas Caringin"

## Deploy
1. Upload `index.html` ke repo GitHub baru "Buku-Kas-POS-Caringin", lalu Settings > Pages > Deploy from branch (main).
2. Di Google Sheet "Buku Kas Caringin": Extensions > Apps Script, tempel isi `Code.gs`, Deploy > New deployment > Web app (Execute as: Me, Access: Anyone), salin URL /exec.
3. Buka aplikasi, ketuk tombol ⚙, tempel URL /exec.
