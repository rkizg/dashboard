# ERP Jahit - Ngide-Gem

Dashboard ERP produksi jahit terintegrasi dengan Google Sheets (spreadsheet **BIGDATAAPP**).

## Modul

| Modul | Fungsi |
|-------|--------|
| Dashboard | KPI produksi, keuangan, kasbon, 6 grafik Chart.js |
| Input Data | Fast paste batch ke DATA JAHIT |
| Estimasi Waktu Kerja | Ringkasan penjahit, cutting, export tiket |
| Penggajian Penjahit | Hitung borongan + uang makan + potong kasbon |
| Penggajian Karyawan | Gaji pokok, absensi, komisi, finalisasi |
| Kasbon | Pinjaman JP/mingguan, bayar FIFO |
| Biaya Operasional | Catatan biaya + posting Arus Kas |
| Pembelian BB | Pembelian bahan baku, hutang supplier |
| Arus Kas | Saldo kas, transfer internal, input manual |
| Jurnal Stock | Pemasukan/pengurangan stok |
| Stock Opname | Opname fisik + koreksi otomatis |
| Kontak | Team, supplier, pelanggan |

Detail alur antar modul ada di [ARCHITECTURE.md](./ARCHITECTURE.md).

## Deploy Google Apps Script

1. Buka [Google Apps Script](https://script.google.com) atau buat project baru dari spreadsheet BIGDATAAPP.
2. Upload / salin isi `code.gs` ke file `Code.gs`.
3. Buat file HTML bernama `index`, salin isi `index.html`.
4. Di `code.gs`, sesuaikan jika perlu:
   - `SPREADSHEET_ID` — ID spreadsheet BIGDATAAPP
   - `ALLOWED_USERS` — `['*']` untuk semua akun Google, atau daftar email
5. Deploy → New deployment → Type: **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone with Google account** (bukan anonymous)
6. Buka URL deployment di browser (login Google diperlukan).

## Struktur Repo

```
dashboard/
├── code.gs          # Backend Apps Script (semua modul + integrasi sheet)
├── index.html       # Frontend Web App (google.script.run)
├── ARCHITECTURE.md  # Diagram alur modul
└── README.md
```

## Catatan Keamanan

- Semua endpoint tulis memakai **Script Lock** (`runWithScriptLock_`).
- Auth via `assertAuthorized_()` — hanya email di `ALLOWED_USERS` yang boleh akses.
- Transaksi keuangan memakai soft delete **VOID**, bukan hapus fisik.

## Spreadsheet Sheets

DATA JAHIT, DATA PROSES, Master Produk HPP, PERSONIL, HELPER, ABSENSI, GAJI, KASBON, CATATAN BIAYA OPS, CATATAN PEMBELIAN BB, ARUS KAS, JURNAL STOCK, STOCK OPNAME, HUTANG SUPPLIER, PEMBAYARAN SUPPLIER, PAYROLL RUN, PAYROLL DETAIL, KONTAK.
