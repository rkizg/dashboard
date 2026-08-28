# Diagram Alur Detail — ERP Jahit - Ngide-Gem

Peta alur lengkap berdasarkan `code.gs` dan `index.html`. Semua modul tulis data memakai **Script Lock** (`runWithScriptLock_`) agar tidak bentrok saat input bersamaan.

---

## 1. Arsitektur Besar (Hub Integrasi)

```mermaid
flowchart TB
    subgraph UI["Frontend (index.html)"]
        D[Dashboard]
        ID[Input Data]
        RK[Estimasi Kerja]
        GP[Penggajian Penjahit]
        GK[Penggajian Karyawan]
        KB[Kasbon]
        BO[Biaya Ops]
        PB[Pembelian BB]
        AK[Arus Kas]
        JS[Jurnal Stock]
        SO[Stock Opname]
        KT[Kontak]
    end

    subgraph SS["Spreadsheet BIGDATAAPP"]
        DJ[DATA JAHIT]
        DP[DATA PROSES]
        MH[Master Produk HPP]
        PR[PERSONIL]
        HL[HELPER]
        AB[ABSENSI]
        GJ[GAJI]
        KS[KASBON]
        BO_S[CATATAN BIAYA OPS]
        PB_S[CATATAN PEMBELIAN BB]
        AK_S[ARUS KAS]
        JS_S[JURNAL STOCK]
        SO_S[STOCK OPNAME]
        HS[HUTANG SUPPLIER]
        PS[PEMBAYARAN SUPPLIER]
        PR_RUN[PAYROLL RUN]
        PR_DET[PAYROLL DETAIL]
        KT_S[KONTAK]
    end

    ID --> DJ
    RK --> DJ
    RK --> DP
    RK --> MH
    GP --> DJ
    GP --> DP
    GP --> GJ
    GP --> HL
    GP --> KS
    GK --> HL
    GK --> AB
    GK --> GJ
    GK --> KS
    KB --> KS
    BO --> BO_S
    PB --> PB_S
    D --> DJ
    D --> BO_S
    D --> PB_S
    D --> AK_S
    D --> KS
    KT --> KT_S

  AK_S <-->|integrasi otomatis| KB
  AK_S <-->|integrasi otomatis| BO
  AK_S <-->|integrasi otomatis| PB
  AK_S <-->|integrasi otomatis| GK
  AK_S <-->|integrasi otomatis| GP
  AK_S <-->|integrasi otomatis| PS

  JS_S <-->|pembelian & produksi| PB
  JS_S <-->|opname & manual| SO
  SO_S -->|update balance| JS_S

  PB_S --> HS
  HS --> PS
```

---

## 2. Lapisan Akses & Request

```mermaid
sequenceDiagram
    participant U as User (Google Account)
    participant W as Web App (doGet)
    participant F as index.html
    participant G as code.gs
    participant S as Spreadsheet

    U->>W: Buka URL Web App
    W->>F: Render index.html
    F->>G: google.script.run → fungsi publik
    G->>G: assertAuthorized_()
    alt Baca data
        G->>G: runPublicRead_()
    else Tulis data
        G->>G: runWithScriptLock_()
    end
    G->>S: getRange / setValues
    G-->>F: { status, data, message }
    F-->>U: Toast + update UI
```

| Mekanisme | Fungsi |
|-----------|--------|
| Auth | `ALLOWED_USERS` — `*` = semua akun Google, atau daftar email |
| Cache baca | TTL 120 detik untuk DATA PROSES, HPP, PERSONIL, HELPER, GAJI |
| VOID | Soft delete: Status = `VOID`, tidak hapus baris fisik |
| Transaction ID | Prefix: `KB` Kasbon, `BO` Biaya, `PB` Pembelian, `PAY` Payroll, `PRD` Produksi, `PS` Pembayaran Supplier, `TF` Transfer |

---

## 3. Dashboard

```mermaid
flowchart LR
    A[User pilih periode] --> B[getDashboardData]
    B --> C1[aggregateJahitDashboard_<br/>DATA JAHIT × DATA PROSES × HPP]
    B --> C2[aggregateBiayaDashboard_<br/>CATATAN BIAYA OPS]
    B --> C3[aggregatePembelianDashboard_<br/>CATATAN PEMBELIAN BB]
    B --> C4[aggregateArusKasDashboard_<br/>ARUS KAS]
    B --> C5[aggregateKasbonDashboard_<br/>KASBON]
    C1 --> D[buildDashboardChartPayload_]
    C2 --> D
    C3 --> D
    C4 --> D
    C5 --> D
    D --> E[Kartu statistik + 6 grafik Chart.js]
```

**Yang dihitung:**
- Nilai produksi estimasi = qty jahit × harga DATA PROSES (bukan uang masuk real)
- HPP terjual, margin, profit top 10 SKU dari Master HPP
- Saldo Debit / Petty Cash kumulatif sampai akhir periode
- Kasbon: sisa hutang (snapshot) + pinjam/bayar dalam periode

---

## 4. Input Data (Fast Input)

```mermaid
flowchart TD
    A[User paste raw text tab-separated] --> B[Client: parse live preview]
    B --> C{Baris valid?}
    C -->|Ya| D[Preview: SKU, warna, qty, penjahit]
    C -->|Tidak| E[Ditandai error di preview]
    D --> F[User: Eksekusi & Simpan]
    F --> G[submitBatchData]
    G --> H[Script Lock]
    H --> I[Tulis batch ke DATA JAHIT]
    I --> J[Invalidate cache]
    J --> K[Sukses toast]

    I -.->|mempengaruhi| L[Estimasi Kerja]
    I -.->|mempengaruhi| M[Penggajian Penjahit]
    I -.->|mempengaruhi| N[Dashboard]
```

**Format input:** `Nama Barang [tab] Warna [tab] Jumlah [tab] Penjahit`

---

## 5–15. Modul Lainnya

Modul Estimasi Kerja, Penggajian (Penjahit & Karyawan), Kasbon, Biaya Ops, Pembelian BB, Arus Kas, Jurnal Stock, Stock Opname, Kontak, dan alur VOID mengikuti diagram yang sama seperti spesifikasi Begood.bdg asli.

Lihat fungsi publik di `code.gs` untuk mapping endpoint:

| Modul | Fungsi utama |
|-------|-------------|
| Estimasi Kerja | `getRingkasanAllPenjahit`, `getEstimasiWaktuPotong` |
| Penggajian Penjahit | `getPenggajian`, `finalizePayroll` |
| Penggajian Karyawan | `getGajiKaryawan`, `finalizePayroll` |
| Kasbon | `addKasbonEntry`, `getKasbonData` |
| Biaya Ops | `addBiayaOperasional`, `getBiayaOperasional` |
| Pembelian BB | `addPembelianBahanBaku`, `addPembayaranSupplier` |
| Arus Kas | `addArusKasEntry`, `getArusKasData` |
| Jurnal Stock | `postPemakaianBahanProduksi_`, entri manual |
| Stock Opname | opname fisik + koreksi jurnal |
| Kontak | `saveKontak`, `deleteKontak` |
| VOID | `voidPayrollRun`, void per tipe ID (KB-, BO-, PB-, PAY-, dll.) |

---

## 16. Peta Sheet ↔ Modul

| Sheet | Modul yang pakai | Arah data |
|-------|------------------|-----------|
| DATA JAHIT | Input Data, Estimasi, Penggajian Penjahit, Dashboard | Tulis ← Input Data |
| DATA PROSES | Estimasi, Penggajian Penjahit | Baca |
| Master Produk HPP | Estimasi, Dashboard (HPP/margin) | Baca |
| PERSONIL | Penggajian, Kasbon, Dashboard | Baca |
| HELPER (KARYAWAN, GAJI) | Penggajian Karyawan | Baca |
| ABSENSI | Penggajian Karyawan | Baca |
| GAJI | Penggajian (override tarif per orang) | Baca |
| KASBON | Kasbon, Penggajian | Tulis ← Kasbon & Payroll |
| CATATAN BIAYA OPS | Biaya Ops, Dashboard | Tulis ← Biaya Ops |
| CATATAN PEMBELIAN BB | Pembelian BB, Dashboard | Tulis ← Pembelian |
| ARUS KAS | Arus Kas, semua modul keuangan | Tulis ← integrasi |
| JURNAL STOCK | Jurnal Stock, Pembelian, Opname, Produksi | Tulis ← multi sumber |
| STOCK OPNAME | Stock Opname, Jurnal Stock | Tulis ← mutasi |
| HUTANG SUPPLIER | Pembelian BB | Tulis ← DP/Tempo |
| PEMBAYARAN SUPPLIER | Pembelian BB | Tulis ← bayar hutang |
| PAYROLL RUN / DETAIL | Penggajian | Tulis ← finalisasi |
| KONTAK | Kontak | Tulis ← Kontak |

---

## 17. Urutan Operasional Harian

```mermaid
flowchart LR
    subgraph Pagi
        A1[Input Data Jahit] --> A2[Estimasi Kerja + tiket cutting]
    end

    subgraph Siang
        B1[Input Data Jahit sesi SIANG] --> B2[Pembelian BB jika ada]
        B2 --> B3[Biaya Ops harian]
    end

    subgraph AkhirPeriode
        C1[Hitung Gaji preview] --> C2[Finalisasi + Slip PDF]
        C2 --> C3[Arus Kas otomatis keluar]
        C3 --> C4[Kasbon dipotong non-cash]
    end

    subgraph Inventori
        D1[Stock Opname berkala] --> D2[Jurnal koreksi otomatis]
        D1 --> D3[Pemakaian bahan produksi]
    end

    subgraph Monitoring
        E1[Dashboard periode] --> E2[Review margin & kas]
    end
```
