# Midtrans Revenue & Payout Sync — Setup Guide

Panduan instalasi **Google Sheets + Google Apps Script** untuk otomatis mencatat pendapatan harian Midtrans (`Raw_Transactions`), potongan MDR & payout (`Raw_Payouts`), pengeluaran manual (`Manual_Expenses`), dan laporan P&L + Rekonsiliasi Bank (`Summary_PnL`).

---

## 1. Buat 2 Filter Gmail (di Akun Penerima Email Midtrans)

Buka **Gmail** → klik ikon **Search options** (garis tiga/filter di kotak pencarian) → buat **2 filter** berikut:

### Filter A — Daily Transaction Report (`Midtrans-Daily`)
- **From:** `noreply@midtrans.com`
- **Subject:** `"Midtrans Daily Report"`
- Klik **Create filter** → centang:
  - **Apply the label:** buat label baru bernama `Midtrans-Daily`
  - **Also apply filter to matching conversations** *(centang agar email historis ikut ter-sync pada run pertama!)*

### Filter B — Payout Request (`Midtrans-Payout`)
- **From:** `noreply@midtrans.com`
- **Subject:** `"Payout Request"` *(jangan masukkan `"Pembayaran Berhasil"` agar tidak dobel)*
- Klik **Create filter** → centang:
  - **Apply the label:** buat label baru bernama `Midtrans-Payout`
  - **Also apply filter to matching conversations** *(centang agar semua payout lama ikut masuk ke `Raw_Payouts`)*

> **Catatan:** Label `Midtrans-Processed` akan **dibuat otomatis** oleh script setelah email berhasil diproses.

---

## 2. Pasang Script ke Google Sheets

### Opsi A — Copy-Paste Langsung (Paling Cepat)
1. Buat Google Spreadsheet baru di akun Google yang sama dengan Gmail di atas (beri nama misalnya `Midtrans Keuangan`).
2. Klik **Extensions > Apps Script**.
3. Di editor Apps Script, buka **Project Settings** (ikon gerigi kiri) → centang **Show "appsscript.json" manifest file in editor**.
4. Kembali ke tab **Editor**:
   - Buka `appsscript.json` → ganti seluruh isinya dengan file `appsscript.json` dari folder ini → **Save**.
   - Buka `Code.gs` → ganti seluruh isinya dengan file `Code.gs` dari folder ini → **Save**.
5. Tutup atau refresh halaman Google Sheets. Setelah reload (~5 detik), akan muncul menu baru **`Midtrans Sync`** di toolbar atas.

### Opsi B — Via `clasp` CLI (Opsional)
Folder ini sudah kompatibel dengan `clasp`:
```bash
npm install -g @google/clasp
clasp login
clasp create --type sheets --title "Midtrans Keuangan"
clasp push
```
*(Pastikan menambahkan `tests/` ke `.claspignore` agar file test lokal tidak ikut ter-push.)*

---

## 3. Inisialisasi, Autorisasi & Uji Coba Pertama

1. Di Google Sheets, klik **`Midtrans Sync > Setup / Repair Sheets`**.
   - Saat diminta izin akses (OAuth), klik **Continue → Advanced → Go to ... (unsafe) → Allow**.
   - Script hanya meminta 4 scope minimal: Spreadsheet ini saja, Gmail (`gmail.modify`), Triggers, dan External Request (untuk mengunduh link CSV Midtrans).
   - 5 tab akan terbuat otomatis: `Raw_Transactions`, `Raw_Payouts`, `Manual_Expenses`, `Summary_PnL`, dan `Sync_Log`.
2. Klik **`Midtrans Sync > Dry Run Latest Emails`**:
   - Membaca email terbaru di `Midtrans-Daily` & `Midtrans-Payout` **tanpa mengubah Sheet maupun label Gmail**.
   - Buka **Extensions > Apps Script > Executions** untuk memeriksa log header, tier ekstraksi (`csv_link` / `html_fallback`), dan jumlah baris yang terdeteksi.
3. Jika hasil Dry Run sesuai, klik **`Midtrans Sync > Sync All Now (Daily + Payouts)`**:
   - Email Daily Report yang link CSV-nya masih aktif (<48 jam) otomatis diunduh full per `Order ID`.
   - Email Daily Report lama yang link-nya sudah expire otomatis diparsing lewat **HTML summary table fallback** (ditandai `_source_type = html_fallback`).
   - Semua email `Payout Request` (lama maupun baru) otomatis masuk ke `Raw_Payouts` lengkap dengan Gross, MDR, Fee, Refund, dan Net Payout.
4. Klik **`Midtrans Sync > Install Daily Trigger (07:30 WIB)`**:
   - Menjadwalkan sync otomatis setiap pagi sekitar **07:30 WIB** (email Midtrans masuk ~04:04–04:28 WIB dan link CSV berlaku 48 jam, sehingga selalu tertangkap aman sebelum expire).

---

## 4. Pemakaian Sehari-hari

- **Pendapatan & Potongan Midtrans:** Sudah 100% otomatis setiap pagi. Cek `Sync_Log` atau strip **Data Freshness & Integrity Check** di bagian atas `Summary_PnL` untuk memantau tanggal sync terbaru dan status konsistensi payout.
- **P&L Cash Basis & Profit Split (`Summary_PnL` Bagian 1):**
  - Bagian 1 memakai `Raw_Payouts` (`Status = "Processed"`) sebagai satu sumber kebenaran agar tidak terjadi pencampuran tanggal transaksi vs tanggal payout (T+2).
  - Gunakan **Profit Split Helper** tepat di bawah Bagian 1 (atur sel kuning `Reserve Retained (%)` dan `Split Count`) untuk menghitung pembagian profit bulanan sesuai bulan di sel `E2`.
- **Pengeluaran Non-Midtrans (`Manual_Expenses`):** Tulis langsung di tab `Manual_Expenses` (Date format `YYYY-MM-DD`, pilih dropdown `Category` & `Payment Method`, isi `Amount (IDR)`). Otomatis langsung mengurangi `Net Profit (Cash Basis)` di `Summary_PnL`.
- **Rekonsiliasi Bank (`Summary_PnL` Bagian 2):**
  - Membandingkan `Expected Payable (Nett)` dari `Raw_Payouts` dengan mutasi rekening bank kamu, lengkap dengan kolom `Status` (`Pending Manual Input` / `Matched` / `Check Variance`).
  - Isi total dana yang benar-benar masuk rekening bank di sel kuning **`Received in Bank (Manual Input)`**.
  - Baris `Withdrawal` dan transfer payout ke rekening sendiri tidak pernah dihitung sebagai pengeluaran P&L.
- **Rincian Harian Terpisah (`Summary_PnL` Bagian 3 & 4):**
  - **Bagian 3 (`Daily Payouts / Cash Breakdown`)** mengikuti `Payout Date` dari `Raw_Payouts` + `Manual_Expenses` (totalnya selalu 100% sama dengan Bagian 1 untuk bulan terpilih).
  - **Bagian 4 (`Daily Sales Breakdown`)** adalah referensi penjualan per tanggal transaksi (`_txn_date`) lengkap dengan `Order Count` (berdasarkan `_row_count`) dan `Source Type` (`csv_link` vs `html_fallback`), tanpa mengurangi biaya MDR payout.
- **Filter Tahun & Bulan di `Summary_PnL`:**
  - Ubah sel kuning **`B2`** (`Report Year`) untuk berpindah tahun laporan (mis. `2026` → `2027`).
  - Ubah sel kuning **`E2`** (`Daily Month`, format `YYYY-MM`) untuk melihat rincian harian & profit split bulan tertentu.

---

## 5. Opsional: Paste Manual Payout Report CSV dari Midtrans Dashboard

Karena email `Payout Request` sudah tersync otomatis, langkah ini **tidak wajib**. Namun jika suatu saat kamu mengunduh arsip `.7z` dari **Midtrans Dashboard > Billings > Transfer History**:
1. Extract file `.7z` di komputer menggunakan password dari Midtrans.
2. Copy baris datanya lalu paste ke bawah baris terakhir di tab `Raw_Payouts` (sesuaikan dengan nama kolom header).
3. Klik **`Midtrans Sync > Deduplicate Raw_Payouts`** untuk menormalkan angka/tanggal, menghapus duplikat berdasarkan `Payout ID`, dan me-refresh formula `Summary_PnL`.

---

## 6. Header yang Perlu Diverifikasi (Jika Format Midtrans Berubah)

Semua kolom dibaca berdasarkan nama header di `COLUMN_ALIASES` (bagian atas `Code.gs`), bukan posisi kolom.

| Sumber | Header Terverifikasi | Catatan |
|---|---|---|
| Daily Report CSV (`Midtrans-Daily`) | `Payment Type`, `Transaction time`, `Order ID`, `Currency`, `Amount`, `Transaction status` | Sudah diverifikasi dari sample CSV asli. Leading `'` pada `Order ID` dibersihkan otomatis. Kolom baru di masa depan otomatis ditambahkan di ujung kanan baris 1. |
| Payout Request Email (`Midtrans-Payout`) | `Gross payout amount`, `MDR`, `Transaction fee`, `Refund`, `Transfer fee`, `Net (Rounded) Payout Amount`, `Bank Name` | Sudah diverifikasi dari screenshot email `Payout Request` asli. Nilai negatif seperti `-Rp 500,00` otomatis disimpan sebagai biaya positif `500`. |
| Manual Dashboard Payout CSV *(opsional)* | `Payout ID` / `Reference ID`, `Payout Date` / `Settlement Date`, `Total MDR`, `Total Transaction Fee`, `Bank Transfer Fee`, `Refund`, `Refund Type`, `Payable (Nett)` | Jika nama header export Dashboard berbeda, tambahkan alias-nya di `COLUMN_ALIASES.payouts` lalu jalankan `Refresh Summary Formulas`. |

---

## 7. Menjalankan Test Lokal (Node.js)

Sebelum deploy atau setelah memodifikasi `Code.gs`, jalankan test suite lokal:
```bash
node tests/run_tests.js
```
