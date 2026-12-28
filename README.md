# DAILAH Sales Dashboard

Upload laporan POS (Sales by Item + Summary Sales), dashboard langsung jadi. FastAPI + HTML, siap untuk Vercel.

| File | Isi |
|---|---|
| `app.py` | Server FastAPI (entrypoint Vercel) |
| `dailah.py` | Baca file, hitung KPI, chart, laporan HTML/Excel, CLI |
| `report.py` | Isi template Excel REPORT PERFORMANCE SALES OUTLET |
| `rumus.py` | Hitung rumus template supaya hasilnya tampil tanpa Excel |
| `templates/index.html` | Halaman dashboard |

## Isi report bulanan otomatis

1. Upload template **REPORT PERFORMANCE SALES OUTLET** (.xlsx) dan semua file **Sales by Item** bulan itu (W1, W2, …) sekaligus.
2. Buka tab **Isi Report**. Periksa peringatan, tabel "Sel yang diisi", dan "Cek isi file".
3. Klik **Unduh report**. Hasil rumus sudah tersimpan di file, jadi angkanya langsung tampil di HP.

- Bulan yang diisi mengikuti sel *Bulan Laporan* di sheet SUMMARY.
- Minggu yang tidak di-upload tidak disentuh. Top 10 dan New Product hanya diisi bila semua minggu di report ada filenya.
- Export POS **per minggu**: diskon bill hanya ada di baris TOTAL, jadi dari 1 file sebulan pembagian per minggunya hanya perkiraan.
- Tetap manual karena tidak ada di file POS: target, pax, channel, menu engineering, dan sheet COMPLAIN sampai ISSUE.

## Jalankan di komputer sendiri

    pip install -r requirements.txt uvicorn
    uvicorn app:app --reload

Buka http://127.0.0.1:8000

## Deploy ke Vercel

1. Push repo ini ke GitHub.
2. Di vercel.com pilih **Add New > Project**, lalu import repo-nya.
3. Klik **Deploy**. Tidak perlu mengubah pengaturan build atau environment variable.

Atau lewat terminal: `npx vercel`, lalu `npx vercel --prod`.

## Yang perlu diketahui

- Server tidak menyimpan data ke disk atau database. Data ada di tab browser dan hanya singgah di memori server saat dihitung.
  Setelah halaman dimuat ulang, upload lagi. Paling cepat: unduh **Arsip data gabungan** lalu upload arsip itu + file bulan baru.
- Batas Vercel 4,5 MB per kiriman berlaku untuk tiap file dan untuk total data setelah dipadatkan.
- Siapa pun yang tahu URL-nya bisa membuka halaman, tetapi tidak bisa melihat data Anda.

## Laporan HTML lewat terminal

    python dailah.py html "ITEM.xlsx" "SUMMARY.xlsx" --bulan 2026-11 --bandingkan 2026-10 -o laporan.html
