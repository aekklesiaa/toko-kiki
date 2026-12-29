# Toko KIKI — Kasir & Stok

Tampilan aplikasi (GitHub Pages). Data disimpan di Google Sheets lewat Apps Script.

- `index.html` — aplikasi (dibuka di HP, login pakai PIN)
- `apps-script/Code.gs` — salinan kode server di Apps Script (akun Zavee). Mengubah file ini **tidak** mengubah server; tempel ke editor Apps Script lalu Deploy → Kelola deployment → Versi baru.

Tambah pengguna: di Sheet "Toko KIKI - Data" tab **Pengguna**, isi `nama` dan `pin` (4–8 angka, tiap orang beda). PIN otomatis diacak saat login pertama. Kolom `peran`: kosong = akses penuh, `admin` = hanya catat pesanan & cetak nota.
