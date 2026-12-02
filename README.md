# Checklist Maintenance Mesin - KAME Label

Program checklist maintenance harian per mesin (Durst, Plotter RTS, Plotter RTS 2 Station, Plotter RTR, Laser, Slitter, Sheeter, Flatbed).

## Fitur
- Pilih mesin, bulan, tahun, lalu centang item per tanggal.
- **Nama operator wajib diisi** sebelum mencentang dan sebelum menyimpan.
- Arahkan kursor ke centang untuk melihat nama operator yang mengisi.
- **Simpan ke PDF** (A4 landscape) dan export ke Excel.
- **Riwayat online**: tersimpan di server dan terlihat di semua komputer yang membuka program ini.
  Centang dari beberapa komputer digabung, tidak saling menimpa.

## Struktur
- `index.html` - seluruh tampilan program.
- `api/history.js` - API riwayat (Vercel Serverless Function), menyimpan data di Redis.

## Menyambungkan penyimpanan online (sekali saja)
Tanpa langkah ini program tetap jalan, tetapi riwayat hanya tersimpan di browser komputer masing-masing
(muncul tulisan "MODE LOKAL" di bagian atas).

1. Buka project di Vercel, tab **Storage**.
2. Klik **Create Database**, pilih **Upstash (Redis)**, lalu ikuti langkahnya (paket gratis cukup).
3. Setelah jadi, klik **Connect Project** dan pilih project ini. Vercel mengisi variabel
   environment (`KV_REST_API_URL`, `KV_REST_API_TOKEN`) otomatis.
4. Buka tab **Deployments**, klik titik tiga pada deployment terbaru, lalu **Redeploy**.
5. Buka program. Tulisan di bagian atas berubah menjadi **ONLINE**.

## Catatan
- Siapa pun yang punya link program bisa mengisi dan menyimpan checklist.
- Riwayat lama yang tersimpan di browser dapat diunggah ke server saat program pertama kali dibuka
  setelah mode online aktif (akan muncul pertanyaan).
