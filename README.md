# Inventaris & Peminjaman – Sie Perlengkapan Bidang II 2026

**Analogi:** GitHub Pages adalah *etalase toko* (halaman yang dilihat orang), Google Apps Script adalah *petugas gudang* (satu-satunya yang boleh menulis data), dan Google Sheets adalah *buku besar* (tempat semua data tersimpan).

```
Browser (GitHub Pages: index.html)
        │  fetch POST (JSON)
        ▼
Google Apps Script (apps-script/Code.gs)  ──►  Google Spreadsheet (database)
```

## Isi repo
| File | Fungsi |
|---|---|
| `index.html` | Frontend (Tailwind CDN + JavaScript). Di-host di GitHub Pages |
| `apps-script/Code.gs` | Backend API: setup sheet, rumus stok, peminjaman, approval, pengembalian, CRUD, log mutasi |
| `apps-script/Data.gs` | Data katalog PDF (198 baris inventaris + 33 riwayat mutasi) dan fungsi `importKatalog` |

## Langkah 1 – Siapkan database & backend (Google)
1. Buat Google Spreadsheet baru, misalnya `DB Inventaris Perlengkapan 2026`.
2. Buka **Extensions → Apps Script**.
3. Ganti isi `Code.gs` dengan isi `apps-script/Code.gs`.
4. Klik **+ → Script**, beri nama `Data`, lalu tempel isi `apps-script/Data.gs`.
5. Simpan. Pilih fungsi `setup`, klik **Run**, lalu setujui izin akses (satu kali). Ini membuat 5 sheet inventaris, `Log_Mutasi_Kondisi`, `Log_Peminjaman`, dan `Dashboard`.
6. Pilih fungsi `importKatalog`, klik **Run**, lalu jawab **Ya**. Sheet akan terisi data katalog. Kalau muncul peringatan pada menu, muat ulang spreadsheet lalu pakai menu **Perlengkapan**.
7. **Ganti PIN admin.** Di `Code.gs` ubah `ISI_PIN_BARU` pada fungsi `setAdminPin` menjadi PIN pilihanmu, jalankan fungsinya sekali, lalu kembalikan teksnya ke semula (jangan commit PIN ke GitHub). PIN awal: `ganti-pin-2026`.

## Langkah 2 – Deploy backend sebagai Web App
1. Klik **Deploy → New deployment → Web app**.
2. *Execute as*: **Me**. *Who has access*: **Anyone**.
3. Klik **Deploy**, setujui izin, lalu salin **URL Web App** (berakhiran `/exec`).
4. Tes: buka URL itu di browser. Tampilannya `{"ok":true,"data":"API Inventaris Sie Perlengkapan aktif"}`.

## Langkah 3 – Hubungkan frontend
Buka `index.html`, cari baris berikut, lalu ganti dengan URL dari Langkah 2:
```js
const API_URL='GANTI_DENGAN_URL_WEB_APP_APPS_SCRIPT';
```

## Langkah 4 – Upload ke GitHub & aktifkan Pages
1. Buat repository baru di GitHub (misalnya `inventaris-perlengkapan`).
2. Upload `index.html`, `README.md`, dan folder `apps-script/` (lewat **Add file → Upload files**, atau dengan git di bawah).
   ```bash
   git init && git add . && git commit -m "Inventaris Sie Perlengkapan"
   git branch -M main
   git remote add origin https://github.com/USERNAME/inventaris-perlengkapan.git
   git push -u origin main
   ```
3. Buka **Settings → Pages**. Pada *Build and deployment* pilih **Deploy from a branch**, branch **main**, folder **/ (root)**, lalu **Save**.
4. Tunggu 1–2 menit. Alamatnya `https://USERNAME.github.io/inventaris-perlengkapan/`. Bagikan link itu ke anggota.

## Cara pakai
- **Peminjam** (tanpa login): Katalog → `+ Keranjang` → tab Pinjam → isi form → Ajukan.
- **Admin**: klik **Login Admin**, masukkan PIN dan nama (tercatat sebagai PIC di log mutasi). Lalu setujui pengajuan, proses pengembalian, edit barang, lihat Mutasi, dan unduh laporan.
- Data bisa dilihat dan diedit langsung di Google Spreadsheet. Kolom `Jumlah_Tersedia` dan `Jumlah_Dipinjam` berisi rumus, jangan ditimpa.

## Mengubah kode setelah deploy
Setiap kali `Code.gs` atau `Data.gs` diubah: **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy**. URL tetap sama.

## Troubleshooting
| Gejala | Penyebab / solusi |
|---|---|
| "Failed to fetch" / data tidak muncul | *Who has access* belum **Anyone**, URL salah, atau belum deploy versi baru. Cek ulang Langkah 2 |
| "API_URL di index.html belum diisi" | Langkah 3 belum dilakukan |
| "Sheet ... belum ada" saat impor | Jalankan `setup` dulu |
| PIN ditolak | PIN di Script Properties belum diganti, atau salah ketik |
| Halaman GitHub Pages 404 | Pages belum aktif, atau `index.html` tidak berada di root repo |

## Keamanan & batasan
- Admin dibedakan lewat **PIN** yang dicek di server. PIN tidak ada di kode frontend, tapi sebaiknya hanya dibagikan ke pengurus.
- Pengguna yang mengetahui URL Web App bisa memanggil API-nya. Fungsi tulis untuk admin tetap butuh PIN, sedangkan pengajuan pinjaman memang terbuka untuk umum.
- NIM/No. HP peminjam hanya dikirim ke sesi admin.
- Kuota Apps Script gratis cukup untuk organisasi kecil, tapi tiap permintaan butuh sekitar 1–3 detik.
- Dua pengajuan di detik yang sama untuk barang terakhir sudah ditangani oleh `LockService`, dan admin tetap mengecek stok lagi saat menyetujui.
- Foto barang belum terisi. Isi kolom `Link_Foto` dengan link gambar (misalnya Google Drive atau GitHub) lewat Katalog → Edit.
