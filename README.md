# Radar Ketahanan Obat

Web app interaktif untuk membaca data e-Purchasing obat 2026: ketergantungan impor, konsentrasi penyedia, harga zonasi, explorer zat aktif, dan simulator kebijakan. Dibuat untuk training BKPK Kemenkes sebagai bahan penyusunan policy brief kemandirian farmasi.

Situsnya statis (satu `index.html` + satu `data.json`). Tidak ada build step dan tidak ada server, jadi bisa di-hosting di Vercel, Netlify, GitHub Pages, atau server mana pun.

## Struktur

```
public/
  index.html        halaman web app (HTML + CSS + JS tanpa framework)
  data.json         data agregat hasil scripts/build_data.py (~1,9 MB)
scripts/
  build_data.py     mengubah ekspor .xlsx e-Purchasing menjadi public/data.json
requirements.txt    dependensi Python untuk skrip
vercel.json         konfigurasi Vercel (folder output + cache)
```

File mentah `.xlsx` sengaja tidak ikut di repo (lihat `.gitignore`).

## Deploy ke Vercel

1. Push folder ini ke repo GitHub.
2. Di vercel.com, pilih **Add New → Project**, lalu import repo tersebut.
3. Framework Preset: **Other**. Build Command dan Install Command dikosongkan. `vercel.json` sudah mengarahkan Output Directory ke `public`.
4. Klik **Deploy**. Setiap push ke branch utama akan otomatis men-deploy ulang.

Alternatif lewat CLI: `npm i -g vercel`, lalu jalankan `vercel --prod` dari folder ini.

Untuk mencoba di komputer sendiri: `python -m http.server 8000 -d public`, lalu buka http://localhost:8000. Halaman harus dibuka lewat server, bukan dengan klik dua kali file-nya, karena `data.json` dimuat dengan `fetch`.

## Memperbarui data

```
pip install -r requirements.txt
python scripts/build_data.py path/ke/e_purchasing_obat_vX.xlsx public/data.json
```

Skrip ini membaca kolom ekspor e-Purchasing (qty, final_price, origin_price, product_id, product_name, order_id, order_date, kode_klpd, kode_satker, nama_satker, shipment_status, nama_kategori_2/3, status_pdn, nilai_tkdn, nama_penyedia, apakah_harga_zonasi, harga_zonasi, spesifikasi_produk). Prosesnya sekitar 2 menit untuk ~470 ribu baris. Setelah itu, commit `public/data.json` yang baru.

## Metode singkat

- **Nilai** = qty × final_price.
- **Zat aktif** diambil dari teks spesifikasi. Kekuatan dosis dibuang dan kombinasi diurutkan (A + B). Nama garam tidak disatukan.
- **Satker** = kombinasi kode K/L/PD dan kode satker, karena kode satker saja dipakai ulang di daerah berbeda.
- **HHI** = jumlah kuadrat pangsa nilai tiap penyedia per zat aktif.
- **Skor risiko** = 40% × pangsa impor + 35% × HHI + 25% × kelangkaan produsen lokal (0 produsen = 1; 1 = 0,6; 2 = 0,25; ≥3 = 0). Bobotnya masih usulan untuk didiskusikan.
- **Simulator substitusi** membandingkan harga unit impor dan lokal pada zat aktif, kekuatan, dan bentuk sediaan yang sama. Pasangan dengan selisih lebih dari 20× diabaikan karena kemungkinan beda satuan.
- **Zonasi** = rasio harga zona provinsi terhadap zona termurah per produk, ditimbang dengan nilai belanja. Rasio di atas 3× dianggap salah input.

Basis "Semua pesanan" memuat status pengiriman DRAFT (pesanan sudah dibuat, belum dikirim). Basis "Tanpa DRAFT" tidak memuatnya.
