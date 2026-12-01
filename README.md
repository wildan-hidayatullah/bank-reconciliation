# REKONSILIASI BANK OTOMATIS

Upload 2 file, klik proses, langsung dapat hasil rekonsiliasi dalam bentuk Excel. Tanpa input manual satu per satu.

[Python](https://img.shields.io/badge/Python-3.9+-3776AB?style=flat-square&logo=python&logoColor=white)
[Streamlit](https://img.shields.io/badge/Streamlit-1.x-FF4B4B?style=flat-square&logo=streamlit&logoColor=white)
[License](https://img.shields.io/badge/License-MIT-green?style=flat-square)
[Banks](https://img.shields.io/badge/Bank-7%20Bank-blue?style=flat-square)

> Rekening Koran (PDF) + Histori Bank Accurate (Excel) &rarr; Hasil Rekonsiliasi (Excel)

---

## Kenapa Pakai Ini?

Rekonsiliasi manual itu lama dan rawan salah ketik. Aplikasi ini yang mencocokkan:

- **Nominal dan tanggal sama persis** &rarr; langsung cocok
- **Biaya admin yang dicatat gabungan per tanggal** di buku, tapi di koran muncul banyak baris kecil &rarr; tetap cocok
- **Satu jurnal buku yang dibayar lewat banyak transfer koran** &rarr; tetap cocok
- **Transfer KB yang fee-nya sudah termasuk di nominalnya** &rarr; tetap cocok
- **Selisih kecil karena pembulatan** &rarr; tetap dicocokkan, tapi ditandai supaya bisa dikoreksi jurnalnya

File tidak disimpan di server. Hanya diproses di memori selama sesi berjalan.

---

## Bank yang Didukung

Terdeteksi otomatis dari isi PDF, tidak perlu pilih bank manual.

| Bank | Format Koran |
|---|---|
| BNI | Rekening Koran PDF |
| Mandiri | Rekening Koran PDF |
| BCA | Rekening Koran PDF |
| BRI | Rekening Koran PDF |
| Mega | Rekening Koran PDF |
| OCBC | Rekening Koran PDF |
| KB | Rekening Koran PDF |

Buku yang dipakai adalah **export Histori Bank Accurate** (`.xlsx` / `.xls`).

---

## Cara Kerja

Urutan pencocokannya seperti ini:

1. **Transfer KB Sudah Termasuk Fee** — Khusus KB.
   Fee KB tidak muncul sebagai baris sendiri di koran, tapi sudah nyatu di nominal transfernya.
   Tarifnya dilihat dari keterangan koran: **BI Fast 2.500**, **RTGS 25.000**.
   Contoh: Koran BIFast `-375.000` = pokok `-372.500` + fee `-2.500`.
   Pokok dipasangkan langsung dari fee-nya, jadi kalau total admin di buku meleset sedikit, pokoknya tetap cocok.

2. **Biaya Admin Gabungan** — `BIAYA ADMIN BANK` / `ADMIN BANK` yang dicatat 1 baris gabungan per tanggal di buku, dipasangkan ke banyak biaya kecil di koran pada tanggal yang sama.

3. **Cocok Persis** — Nominal dan tanggal sama persis.

4. **Jurnal Gabungan** — 1 baris buku = banyak baris koran. Contoh: 1 jurnal perputaran dana = 25x setoran tunai, atau 1 pembayaran = 4x transfer.

5. **Selisih Kecil** — Selisih ≤ toleransi (default Rp 100). Biasanya pembulatan / salah input sen. Tetap dipasangkan dan ditandai supaya bisa dikoreksi.

Sisanya masuk ke `Belum_Cocok` untuk ditelusur manual.

---

## Hasil Excel

Satu file hasil, 5 sheet:

| Sheet | Isinya |
|---|---|
| **Ringkasan** | Saldo awal, total mutasi masuk / keluar, saldo akhir bank vs buku, selisih, dan rekap hasil pencocokan. Check = 0 artinya seluruh selisih sudah dijelaskan. |
| **Hasil_Cocok** | Semua baris buku yang cocok, lengkap dengan pasangan korannya dan jenis cocoknya: Cocok Persis, Biaya Admin Gabungan, Transfer KB Sudah Termasuk Fee, Jurnal Gabungan, Selisih Kecil. |
| **Rincian_Biaya** | Rincian tiap `BIAYA ADMIN BANK` — fee per transfernya berapa saja. Untuk KB, fee-nya ditampilkan per transfer (2.500 / 25.000). |
| **Selisih_Kecil** | Daftar baris yang selisihnya kecil, untuk koreksi jurnal. |
| **Belum_Cocok** | Baris buku dan koran yang belum cocok, lengkap dengan kolom Pembayaran / Penerimaan. |

Judul di `Ringkasan` hanya **REKONSILIASI BANK OTOMATIS**, tanpa nama bank dan tanpa nomor rekening.

---

## Cara Pakai

### 1. Pakai Langsung (Streamlit Cloud)

1. Buka aplikasinya
2. Upload **Rekening Koran (PDF)**
3. Upload **Histori Bank Accurate (Excel)**
4. Atur **Toleransi Selisih Kecil** kalau perlu (default Rp 100)
5. Klik **Proses Rekonsiliasi**
6. Download **Hasil Rekonsiliasi (Excel)**

### 2. Jalankan di Laptop Sendiri

```bash
git clone https://github.com/wildan-hidayatullah/bank-reconciliation.git
cd bank-reconciliation
pip install -r requirements.txt
streamlit run App.py
```

Buka `http://localhost:8501` di browser.

---

## Struktur File

```
bank-reconciliation/
├── App.py            # Aplikasi utama (1 file, Streamlit)
├── requirements.txt  # streamlit, PyMuPDF, pypdf, openpyxl, pandas
└── README.md
```

---

## Contoh Kasus yang Sudah Ditangani

- **BNI:** Banyak `BY TRX 2.500` di koran, di buku jadi 1 `BIAYA ADMIN BANK` gabungan per tanggal
- **Mandiri:** Biaya admin gabungan per tanggal yang sama, plus transfer yang terpotong ganti halaman
- **KB:** Fee BIFast / RTGS sudah termasuk di nominal transfer, bukan baris sendiri
- **Jurnal gabungan:** 1 buku = 25 koran, atau 1 pembayaran = 4 transfer
- **Selisih sen:** Buku `108.468.625` vs koran `108.468.626` &rarr; tetap cocok sebagai Selisih Kecil

---

## Tips Supaya Hasilnya Bersih

1. **Tanggal harus sama.** Koran tanggal 2, buku tanggal 2. Kalau beda tanggal, tidak akan cocok.
2. **BIAYA ADMIN BANK di buku harus 1 baris per tanggal.** Jangan dipecah per transfer, biar mudah dipasangkan ke banyak biaya di koran.
3. **Khusus KB:** Pastikan pokok di buku = koran − fee. Koran BIFast 375.000 &rarr; pokok buku 372.500. Koran RTGS 294.150.000 &rarr; pokok buku 294.125.000.
4. **Kalau masih ada di Belum_Cocok:** Cek dulu apakah nominalnya memang beda, tanggalnya beda, atau fee-nya belum dicatat di buku.

---

## Troubleshooting

| Masalah | Solusi |
|---|---|
| `No module named fitz` / `pypdf` | Pastikan `requirements.txt` sudah ter-upload di GitHub, lalu **Manage app → Reboot** |
| `No module named openpyxl` | Sama, cek `requirements.txt`, lalu Reboot |
| PDF terbaca 0 transaksi | Pastikan PDF adalah rekening koran asli (bukan hasil scan / foto), dan tidak ter-password |
| Excel terbaca 0 transaksi | Pastikan file adalah export Histori Bank Accurate, kolomnya tidak diubah |
| `min() arg is an empty sequence` | Biasanya file PDF / Excel salah pasangan atau formatnya beda. Coba upload ulang pasangan yang benar |

---

## Roadmap

- [x] 7 bank: BNI, Mandiri, BCA, BRI, Mega, OCBC, KB
- [x] Biaya admin gabungan per tanggal
- [x] Transfer KB sudah termasuk fee (BI Fast 2.500 / RTGS 25.000)
- [x] Jurnal gabungan 1 buku = banyak koran
- [x] Selisih kecil (pembulatan)
- [ ] Riwayat hasil rekonsiliasi per bulan
- [ ] Export PDF ringkasan

---

## Kontribusi

Pull request dan issue dipersilakan. Kalau menemukan format koran baru yang belum terbaca, sertakan contoh (tanpa data sensitif) supaya bisa ditambahkan parsernya.

---

Hosted on Github by Wildan Hidayatullah
