# POS STC

Aplikasi kasir untuk UMKM minuman. Dipakai dari tablet atau HP lewat browser, tanpa server dan tanpa biaya hosting, karena berjalan di Google Apps Script dengan Google Sheets sebagai database.

![Halaman depan](docs/depan.jpg)

## Fitur

**Kasir, tanpa login**
- Pilih minuman dan ukuran: Regular, Medium, atau Large
- Bayar tunai dengan hitungan kembalian, atau QRIS dengan foto bukti
- Struk siap cetak ukuran 58 mm

**Admin, dengan PIN**
- Tambah, ubah, dan hapus menu beserta foto dan harga
- Ringkasan penjualan hari ini dan bulan ini
- Batalkan transaksi yang salah input
- Unduh laporan PDF per rentang tanggal

| Kasir | Kelola menu |
| --- | --- |
| ![Kasir](docs/kasir.jpg) | ![Menu](docs/menu.jpg) |

## Yang dijaga di balik layar

- Total dan harga dihitung ulang di server, jadi tidak bisa diubah dari browser
- Transaksi yang terkirim dua kali karena koneksi putus hanya tercatat sekali
- Penulisan data dikunci supaya dua kasir tidak saling menimpa
- PIN salah lima kali akan dikunci sementara

## Teknologi

Google Apps Script, JavaScript, HTML, CSS, Google Sheets, dan Google Drive untuk foto.

## Memasang sendiri

1. Buat Google Spreadsheet kosong dan salin ID-nya dari alamat halaman.
2. Buat project di [script.google.com](https://script.google.com), lalu salin `Kode.gs`, `Index.html`, dan `appsscript.json`.
3. Isi `ID_SPREADSHEET` di `Kode.gs`.
4. Jalankan fungsi `setup` dan setujui izinnya.
5. Pilih **Terapkan > Deployment baru > Aplikasi web**.
6. Buka halaman admin dan ganti PIN bawaan sebelum dipakai.

Repo ini salinan untuk portofolio. ID spreadsheet, PIN, dan data penjualan toko tidak disertakan.

Dibuat oleh Faris Ayyas Auzan ([@aauzaannnnn](https://github.com/aauzaannnnn)) dengan bantuan AI (Claude dan Gemini).
