# Rekonsiliasi Bank Trinusa Group - Web Based

Aplikasi web untuk rekonsiliasi Rekening Koran (PDF) vs Histori Bank Accurate (Excel).

## Fitur
- Upload PDF + Excel dari browser
- Logika: GROUPED_FEE dulu (BIAYA ADMIN BANK gabungan per tanggal) → EXACT → SPLIT 1 ke 2 s/d 4 → NEAR_MISS
- Preview Belum Cocok langsung di web
- Download hasil Excel (Ringkasan, Hasil_Cocok, Rincian_Biaya, Selisih_Kecil, Belum_Cocok)
- Judul output: REKONSILIASI BANK TRINUSA GROUP (tanpa nama bank / nomor rekening)

## Jalankan Lokal
```bash
pip install -r requirements.txt
streamlit run app.py
```
Buka http://localhost:8501

## Deploy ke Streamlit Cloud (Gratis)
1. Buat repo baru di GitHub, upload semua file di folder ini
2. Buka https://share.streamlit.io → New app → pilih repo, branch main, file `app.py`
3. Klik Deploy

## Struktur
- `app.py` - UI web (Streamlit)
- `rekonsiliasi.py` - logika inti (parsing PDF, parsing Excel, pencocokan, export)
- `requirements.txt` - dependensi

## Versi CLI (opsional)
Logika yang sama juga bisa jalan lewat terminal:
```bash
python rekonsiliasi.py --help
```
