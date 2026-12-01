"""
Rekonsiliasi Bank Trinusa Group - Versi Web 1 File (Streamlit)
Semua logika ada di file ini, tidak perlu file rekonsiliasi.py terpisah.
Jalankan: python -m streamlit run app.py
"""

"""
Core Rekonsiliasi Bank Trinusa Group - dipakai versi CLI dan Web
Sistem Rekonsiliasi Bank Trinusa Group — Rekening Koran (PDF) vs Histori Bank Accurate (Excel)

Cara pakai:
    python rekonsiliasi_bank.py --bank "rekening_koran.pdf" \
        --book "histori_bank.xlsx" \
        --output "Hasil_Rekonsiliasi.xlsx"

Dependensi: PyMuPDF (fitz), openpyxl
    pip install PyMuPDF openpyxl

Logika pencocokan (berurutan) - V2 FIX ADMIN GABUNGAN:
  0. GROUPED_FEE : DIJALANKAN PALING DULUAN supaya fee tidak dicuri EXACT.
                   1 baris BIAYA ADMIN BANK / ADMIN BANK di buku = jumlah
                   seluruh / sebagian biaya bank di tanggal yang sama.
                   - Buku dikenali fleksibel: ket mengandung kata ADMIN
                     (BIAYA ADMIN BANK, ADMIN BANK, BIAYA ADMIN REKENING, dll)
                     bukan lagi harus persis == "ADMIN BANK".
                   - Bank dikenali fleksibel: BY TRX apa pun (BIFAST 2.500,
                     ATM PRIMA 6.500, ATM BERSAMA 6.500, dll), BIAYA ADM REK,
                     dan RTGS fee 30.000. BY KLIRING sengaja TIDAK masuk
                     grouped karena biasanya punya baris admin sendiri.
                   - Cari subset fee yang jumlahnya sama dengan admin buku,
                     bukan harus semua fee di tanggal itu. Jadi kalau di
                     tanggal yang sama ada 1 grouped + 1 single, tetap ketemu.
  1. EXACT      : nominal (dibulatkan ke rupiah) + tanggal sama persis
                   (dijalankan setelah GROUPED, dari sisa bank yang belum terpakai)
  2. SPLIT_1_TO_N: 1 baris buku = 2 s/d 4 baris bank di tanggal yang sama
                   yang jumlahnya sama (mis. BIAYA SEWA 65 jt = 7,5 jt + 50 jt
                   + 7,5 jt, atau Pengembalian Dana 39 M = 15 M + 24 M)
  3. NEAR_MISS   : nominal sama + tanggal sama, selisih <= Rp 100
                   (pembulatan / salah input sen). Tetap dicocokkan
                   tapi selisihnya dicatat di sheet Selisih_Kecil.
  4. Sisa       : masuk Belum_Cocok untuk ditelusur manual.
"""
import argparse
import re
from datetime import datetime
from collections import defaultdict, deque
import itertools

try:
    import pymupdf  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False
    try:
        from pypdf import PdfReader
    except ImportError:
        PdfReader = None
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------- parsing Rekening Koran
def parse_bni_pdf(path_or_bytes):
    # Terima path file atau bytes (untuk upload web)
    # Pakai PyMuPDF kalau ada, kalau tidak ada pakai pypdf (lebih ringan untuk Streamlit Cloud)
    if HAS_PYMUPDF:
        if isinstance(path_or_bytes, (bytes, bytearray)):
            doc = pymupdf.open(stream=bytes(path_or_bytes), filetype="pdf")
        else:
            doc = pymupdf.open(path_or_bytes)
        full = ""
        for i, page in enumerate(doc):
            t = page.get_text("text")
            full += f"\n---PAGE {i+1}---\n" + t
    else:
        import io
        if isinstance(path_or_bytes, (bytes, bytearray)):
            reader = PdfReader(io.BytesIO(bytes(path_or_bytes)))
        else:
            with open(path_or_bytes, "rb") as fh:
                reader = PdfReader(io.BytesIO(fh.read()))
        full = ""
        for i, page in enumerate(reader.pages):
            t = page.extract_text() or ""
            full += f"\n---PAGE {i+1}---\n" + t

    # Perbaikan khas PDF rekening koran:
    #  a) saldo "107,797,474,633.0\n0" -> "107,797,474,633.00"
    full = full.replace(".0\n0", ".00")
    #  b) nominal terpotong di ganti halaman "7,834,992,528.\n" -> "...528.00"
    full = re.sub(r"(\d,\d{3}\.)\n", r"\g<1>00\n", full)

    # Saldo awal (Ledger Balance) dan saldo akhir (angka terakhir di file)
    m = re.search(r"Ledger Balance:\s*([\d,\.]+)", full)
    ledger = float(m.group(1).replace(",", "")) if m else 0.0
    all_amounts = re.findall(r"\d{1,3}(?:,\d{3})+\.\d{2}", full)
    ending = float(all_amounts[-1].replace(",", "")) if all_amounts else 0.0
    # Total Debet / Credit di footer (urutan teks: debet, credit, count, count, ending)
    footer_idx = full.rfind("Ending Balance")
    footer_nums = re.findall(r"\d{1,3}(?:,\d{3})+\.\d{2}", full[footer_idx:footer_idx + 2000])
    total_debet = float(footer_nums[0].replace(",", "")) if len(footer_nums) > 0 else 0.0
    total_credit = float(footer_nums[1].replace(",", "")) if len(footer_nums) > 1 else 0.0

    pat = re.compile(r"(\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2})\s+(\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2})")
    splits = list(pat.finditer(full))
    txns = []
    for idx, mm in enumerate(splits):
        start = mm.start()
        end = splits[idx + 1].start() if idx + 1 < len(splits) else len(full)
        chunk = full[start:end]
        posting = mm.group(1)
        dk_match = None
        for dm in re.finditer(r"\n([DK])\n", chunk):
            dk_match = dm
        if not dk_match:
            continue
        dk = dk_match.group(1)
        before = chunk[:dk_match.start()]
        after = chunk[dk_match.end():]
        amounts = re.findall(r"(\d{1,3}(?:,\d{3})+\.\d{2})", before)
        bal_m = re.search(r"(\d{1,3}(?:,\d{3})+\.\d{2})", after)
        bal = float(bal_m.group(1).replace(",", "")) if bal_m else None
        if idx == len(splits) - 1:
            bal = ending  # saldo baris terakhir tidak tercetak, pakai Ending Balance
        desc = before
        desc = re.sub(r"^\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2}\s+\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2}\s*", "", desc, count=1)
        desc = re.sub(r"(\d{1,3}(?:,\d{3})+\.\d{2}\s*)+$", "", desc).strip()
        desc = re.sub(r"\s+0\.00$", "", desc)  # sisa artefak "0.00" dari kolom Amount
        desc_clean = " ".join(desc.split())
        if desc_clean == "RTGS KE | PT TRINUSA MINING":
            desc_clean = "RTGS KE | PT TRINUSA MINING SERVICES"  # terpotong ganti halaman
        amt = max([float(a.replace(",", "")) for a in amounts]) if amounts else 0.0
        amt_int = int(round(amt))
        journal_m = re.search(r"\b(\d{6})\b", after)
        journal = journal_m.group(1) if journal_m else ""
        if "SENAYAN" in after:
            branch = "SENAYAN"
        elif "DUMMY" in after:
            branch = "DUMMY BRANCH RTGS"
        elif "INTERNAL" in after:
            branch = "INTERNAL BRANCH"
        else:
            branch = "TBS"
        d = datetime.strptime(posting[:10], "%d/%m/%Y").date()
        signed = amt_int if dk == "K" else -amt_int
        txns.append({
            "no": idx + 1, "date": d, "datetime": posting,
            "desc": desc_clean, "amount": amt_int, "dk": dk,
            "signed": signed, "balance": bal,
            "journal": journal, "branch": branch,
        })
    return txns, ledger, ending, total_debet, total_credit


# ------------------------------------------------------- parsing Histori Bank
def parse_histori_bank(path_or_bytes):
    import io
    if isinstance(path_or_bytes, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(bytes(path_or_bytes)), data_only=True)
    else:
        wb = openpyxl.load_workbook(path_or_bytes, data_only=True)
    ws = wb.active
    # Saldo awal: cari baris yang memuat "Saldo Awal", ambil angka di baris itu
    saldo_awal = 0.0
    header_row = None
    for r in range(1, 12):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and "Saldo Awal" in v:
                for cc in range(1, ws.max_column + 1):
                    vv = ws.cell(row=r, column=cc).value
                    if isinstance(vv, (int, float)):
                        saldo_awal = float(vv)
            if isinstance(v, str) and v.strip() == "Tanggal":
                header_row = r
    if header_row is None:
        header_row = 7
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        tanggal = ws.cell(row=r, column=2).value  # B
        if tanggal is None or not hasattr(tanggal, "date"):
            continue  # baris total / footer
        _ket_preview = (ws.cell(row=r, column=13).value or "").strip()
        _nb = ws.cell(row=r, column=5).value
        _nt = ws.cell(row=r, column=9).value
        if _ket_preview.startswith("Saldo per") or (not _nb and not _nt):
            continue  # baris saldo awal, bukan transaksi
        no_bukti = ws.cell(row=r, column=5).value   # E
        no_trans = ws.cell(row=r, column=9).value   # I
        tipe = ws.cell(row=r, column=11).value      # K
        ket = ws.cell(row=r, column=13).value       # M
        debit = float(ws.cell(row=r, column=20).value or 0)   # T
        kredit = float(ws.cell(row=r, column=23).value or 0)  # W
        saldo = ws.cell(row=r, column=25).value      # Y
        signed = int(round(debit - kredit))  # dibulatkan, buang galat float sen
        rows.append({
            "row": r, "date": tanggal.date(),
            "no_bukti": no_bukti or "", "no_trans": no_trans or "",
            "tipe": tipe or "", "ket": (ket or "").strip(),
            "debit": debit, "kredit": kredit,
            "signed": signed, "saldo": saldo,
        })
    return rows, saldo_awal


# ----------------------------------------------------------------- pencocokan
def is_bank_fee(b):
    """Apakah baris koran ini biaya bank?"""
    desc = (b["desc"] or "").upper().strip()
    # BY TRX apa pun: BIFAST, ATM PRIMA, ATM BERSAMA, dll
    if desc.startswith("BY TRX"):
        return True
    # BIAYA ADM REK (admin rekening bulanan)
    if desc.startswith("BIAYA ADM"):
        return True
    # Fee RTGS 30.000: desc sama dengan transfer RTGS pokoknya, bedakan dari nominal
    if desc.startswith("RTGS KE") and b["amount"] == 30000:
        return True
    # Sengaja TIDAK termasuk BY KLIRING di sini: kliring biasanya punya
    # baris BIAYA ADMIN BANK sendiri (-8.700) dan dicocokkan lewat EXACT.
    return False


def is_admin_book(ket):
    """Apakah baris buku ini admin bank? Fleksibel, tidak harus persis 'ADMIN BANK'."""
    k = (ket or "").upper()
    # BIAYA ADMIN BANK, ADMIN BANK, BIAYA ADMIN REKENING, ADMIN REKENING, dll
    return "ADMIN" in k


def _find_fee_subset(fees, target, bank):
    """Cari subset fee (len >= 2) yang jumlah signed-nya == target. Return list atau None."""
    if len(fees) < 2:
        return None
    # 1) Coba semua fee dulu (kasus paling umum)
    if sum(bank[i]["signed"] for i in fees) == target:
        return list(fees)
    # 2) Coba subset: dari besar ke kecil supaya grouped besar ketemu duluan
    # Batasi supaya tidak meledak kalau fee di tanggal itu sangat banyak
    if len(fees) > 18:
        return None
    # Coba kombinasi dari yang hampir semua fee sampai 2 fee
    for k in range(len(fees) - 1, 1, -1):
        for combo in itertools.combinations(fees, k):
            if sum(bank[i]["signed"] for i in combo) == target:
                return list(combo)
    return None


def reconcile(bank, book, tolerance=100):
    book_match = {}  # book_idx -> (bank_idx_list, jenis, selisih)
    bank_used = set()

    # 0. GROUPED_FEE DULUAN - supaya fee tidak dicuri EXACT
    fees_by_date = defaultdict(list)
    for i, b in enumerate(bank):
        if is_bank_fee(b):
            fees_by_date[b["date"]].append(i)
    admin_by_date = defaultdict(list)
    for j, bk in enumerate(book):
        if is_admin_book(bk["ket"]):
            admin_by_date[bk["date"]].append(j)
    for date, admin_idxs in admin_by_date.items():
        # Urutkan admin di tanggal itu dari nominal terbesar dulu:
        # yang gabungan (mis. -185.000) harus dapat fee duluan sebelum yang single (-2.500)
        admin_sorted = sorted(admin_idxs, key=lambda j: abs(book[j]["signed"]), reverse=True)
        remaining_fees = list(fees_by_date.get(date, []))
        for j in admin_sorted:
            if j in book_match:
                continue
            bk = book[j]
            found = _find_fee_subset(remaining_fees, bk["signed"], bank)
            if found:
                book_match[j] = (found, "GROUPED_FEE", 0)
                for i in found:
                    bank_used.add(i)
                    remaining_fees.remove(i)

    # 1. EXACT (dari sisa bank yang belum terpakai)
    bank_by_key = defaultdict(deque)
    for i, b in enumerate(bank):
        if i in bank_used:
            continue
        bank_by_key[(b["signed"], b["date"])].append(i)
    for j, bk in enumerate(book):
        if j in book_match:
            continue
        key = (bk["signed"], bk["date"])
        if key in bank_by_key and bank_by_key[key]:
            i = bank_by_key[key].popleft()
            book_match[j] = ([i], "EXACT", 0)
            bank_used.add(i)

    # 2. SPLIT 1 buku = 2 s/d 4 bank (tanggal sama, jumlah sama)
    remaining_bank = [i for i in range(len(bank)) if i not in bank_used]
    bank_by_date = defaultdict(list)
    for i in remaining_bank:
        bank_by_date[bank[i]["date"]].append(i)
    for j, bk in enumerate(book):
        if j in book_match:
            continue
        cands = bank_by_date.get(bk["date"], [])
        if len(cands) < 2:
            continue
        found = None
        found_k = 0
        # Coba 2 dulu, lalu 3, lalu 4
        for k in (2, 3, 4):
            if len(cands) < k:
                break
            # Batasi kombinasi supaya tidak berat kalau cands sangat banyak
            if len(cands) > 22 and k >= 3:
                break
            for combo in itertools.combinations(cands, k):
                if sum(bank[i]["signed"] for i in combo) == bk["signed"]:
                    found = list(combo)
                    found_k = k
                    break
            if found:
                break
        if found:
            book_match[j] = (found, f"SPLIT_1_TO_{found_k}", 0)
            for i in found:
                bank_used.add(i)
                bank_by_date[bk["date"]].remove(i)

    # 3. NEAR_MISS (selisih <= tolerance, tanggal sama)
    remaining_bank = [i for i in range(len(bank)) if i not in bank_used]
    bank_by_date2 = defaultdict(list)
    for i in remaining_bank:
        bank_by_date2[bank[i]["date"]].append(i)
    for j, bk in enumerate(book):
        if j in book_match:
            continue
        best, bestdiff = None, None
        for i in bank_by_date2.get(bk["date"], []):
            diff = abs(bank[i]["signed"] - bk["signed"])
            if diff <= tolerance and diff > 0 and (bestdiff is None or diff < bestdiff):
                best, bestdiff = i, diff
        if best is not None:
            selisih = bank[best]["signed"] - bk["signed"]  # bank - buku
            book_match[j] = ([best], f"NEAR_MISS_{bestdiff}", selisih)
            bank_used.add(best)
            bank_by_date2[bk["date"]].remove(best)

    book_unmatched = [j for j in range(len(book)) if j not in book_match]
    bank_unmatched = [i for i in range(len(bank)) if i not in bank_used]
    return book_match, book_unmatched, bank_unmatched


# ------------------------------------------------------------------- export
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SUB_FONT = Font(bold=True, size=10)
MONEY = '#,##0'
MONEY2 = '#,##0.00'
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def style_row(ws, row, ncols, money_cols=()):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        if c in money_cols:
            cell.number_format = MONEY
            cell.alignment = Alignment(horizontal="right", vertical="center")


def export_excel(path_out, bank, book, book_match, book_unmatched, bank_unmatched,
                 bank_open, bank_end, book_open, book_end):
    wb = openpyxl.Workbook()

    # ---- Ringkasan
    ws = wb.active
    ws.title = "Ringkasan"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws["A1"] = "REKONSILIASI BANK TRINUSA GROUP"
    ws["A1"].font = TITLE_FONT
    _periode = f"{min(b['date'] for b in bank)} s/d {max(b['date'] for b in bank)}" if bank else "Periode: -"
    ws["A2"] = f"Periode: {_periode}  |  Dibuat dari: Rekening Koran (PDF) vs Histori Bank Accurate (Excel)"
    ws["A2"].font = Font(italic=True, size=9, color="555555")
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 42

    n_exact = sum(1 for v in book_match.values() if v[1] == "EXACT")
    n_group = sum(1 for v in book_match.values() if v[1] == "GROUPED_FEE")
    n_split = sum(1 for v in book_match.values() if v[1].startswith("SPLIT_"))
    n_near = sum(1 for v in book_match.values() if v[1].startswith("NEAR_MISS"))
    near_total = sum(v[2] for v in book_match.values() if v[1].startswith("NEAR_MISS"))
    opening_diff = bank_open - book_open  # bank - buku
    ending_diff = bank_end - book_end

    rows = [
        ("", "Bank (Rekening Koran)", "Buku (Histori Bank)", "Selisih (Bank - Buku)"),
        ("Saldo Awal", bank_open, book_open, opening_diff),
        ("Total Mutasi Masuk (Kredit Bank / Debit Buku)", sum(b["signed"] for b in bank if b["signed"] > 0), sum(b["signed"] for b in book if b["signed"] > 0), ""),
        ("Total Mutasi Keluar (Debet Bank / Kredit Buku)", sum(-b["signed"] for b in bank if b["signed"] < 0), sum(-b["signed"] for b in book if b["signed"] < 0), ""),
        ("Saldo Akhir", bank_end, book_end, ending_diff),
    ]
    r = 4
    for label, a, b, c in rows:
        ws.cell(row=r, column=1, value=label).font = SUB_FONT if r == 4 else Font(size=10)
        ws.cell(row=r, column=2, value=a)
        ws.cell(row=r, column=3, value=b)
        ws.cell(row=r, column=4, value=c)
        for col in (2, 3, 4):
            if isinstance(ws.cell(row=r, column=col).value, (int, float)):
                ws.cell(row=r, column=col).number_format = MONEY
        r += 1
    style_header(ws, 4, 4)

    ws.cell(row=r + 1, column=1, value="HASIL PENCOCOKAN").font = SUB_FONT
    hasil = [
        ("Baris buku yang dicocokkan", f"{len(book_match)} dari {len(book)}"),
        ("— Cocok persis (EXACT: nominal + tanggal sama)", n_exact),
        ("— Biaya bank gabungan (GROUPED_FEE: 1 BIAYA ADMIN BANK = banyak biaya)", n_group),
        ("— Transfer pecah (SPLIT_1_TO_N: 1 buku = 2 s/d 4 bank)", n_split),
        ("— Selisih kecil (NEAR_MISS: selisih ≤ Rp 100)", n_near),
        ("Baris buku belum cocok", len(book_unmatched)),
        ("Baris koran belum cocok", len(bank_unmatched)),
        ("", ""),
        (f"PENJELASAN SELISIH SALDO AKHIR (Rp {ending_diff:,.0f})", ""),
        ("Selisih saldo awal (Bank - Buku, bawaan bulan lalu)", opening_diff),
        ("Total selisih kecil NEAR_MISS (Bank - Buku)", near_total),
        ("Selisih saldo awal + selisih kecil", opening_diff + near_total),
        ("Selisih saldo akhir", ending_diff),
        ("Check (harus 0)", (opening_diff + near_total) - ending_diff),
    ]
    for label, val in hasil:
        ws.cell(row=r + 1, column=1, value=label).font = Font(size=10)
        ws.cell(row=r + 1, column=2, value=val)
        if isinstance(val, (int, float)):
            ws.cell(row=r + 1, column=2).number_format = MONEY
        r += 1
    catatan = (
        f"CATATAN: Selisih saldo akhir Rp {ending_diff:,.0f} = selisih saldo awal Rp {opening_diff:,.0f} "
        f"+ total selisih kecil NEAR_MISS Rp {near_total:,.0f} + selisih dari baris yang masih di Belum_Cocok. "
        f"Check di atas = 0 artinya seluruh selisih sudah dijelaskan oleh saldo awal + NEAR_MISS. "
        f"Check != 0 artinya masih ada baris di Belum_Cocok yang perlu ditelusur (bukan salah hitung admin). "
        f"NEAR_MISS sebanyak {n_near} baris adalah pembulatan / salah input sen di buku, perlu koreksi jurnal "
        f"senilai total Rp {near_total:,.0f} (Bank - Buku) agar saldo buku sama dengan koran."
    )
    ws.cell(row=r + 2, column=1, value=catatan).font = Font(italic=True, size=9)
    ws.merge_cells(start_row=r + 2, start_column=1, end_row=r + 2, end_column=4)
    ws.row_dimensions[r + 2].height = 45
    ws.cell(row=r + 2, column=1).alignment = Alignment(wrap_text=True, vertical="top")

    # ---- Hasil_Cocok (satu baris per baris buku)
    ws2 = wb.create_sheet("Hasil_Cocok")
    headers = ["Tanggal Buku", "No. Trans Buku", "No. Bukti Buku", "Tipe", "Keterangan Buku",
               "Nominal Buku (Debit-Kredit)", "Jenis Cocok", "Tanggal Bank", "Keterangan Bank",
               "Nominal Bank", "Selisih (Bank-Buku)", "Journal Bank"]
    ws2.append(headers)
    style_header(ws2, 1, len(headers))
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    for j, bk in enumerate(book):
        if j not in book_match:
            continue
        idxs, jenis, selisih = book_match[j]
        bank_dates = ", ".join(str(bank[i]["date"]) for i in idxs)
        bank_descs = " | ".join(bank[i]["desc"] for i in idxs)
        bank_nom = sum(bank[i]["signed"] for i in idxs)
        journals = ", ".join(bank[i]["journal"] for i in idxs)
        ws2.append([bk["date"], bk["no_trans"], bk["no_bukti"], bk["tipe"], bk["ket"],
                    bk["signed"], jenis, bank_dates, bank_descs, bank_nom, selisih, journals])
    for row in ws2.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)
        row[0].number_format = "DD-MMM-YYYY"
        row[5].number_format = MONEY
        row[9].number_format = MONEY
        row[10].number_format = MONEY
    widths = [13, 20, 17, 18, 55, 20, 16, 14, 55, 20, 16, 16]
    for i, w in enumerate(widths, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ---- Rincian_Biaya (detail GROUPED_FEE)
    ws3 = wb.create_sheet("Rincian_Biaya")
    ws3.append(["Tanggal", "No. Trans Buku (BIAYA ADMIN BANK)", "Total BIAYA ADMIN BANK di Buku",
                "Tanggal Bank", "Keterangan Biaya di Koran", "Nominal Biaya", "Journal"])
    style_header(ws3, 1, 7)
    ws3.freeze_panes = "A2"
    for j, bk in enumerate(book):
        if j not in book_match:
            continue
        idxs, jenis, _ = book_match[j]
        if jenis != "GROUPED_FEE":
            continue
        for k, i in enumerate(idxs):
            ws3.append([bk["date"] if k == 0 else "", bk["no_trans"] if k == 0 else "",
                        bk["signed"] if k == 0 else "", bank[i]["date"], bank[i]["desc"],
                        bank[i]["signed"], bank[i]["journal"]])
    for row in ws3.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
        row[0].number_format = "DD-MMM-YYYY"
        row[3].number_format = "DD-MMM-YYYY"
        row[2].number_format = MONEY
        row[5].number_format = MONEY
    for i, w in enumerate([13, 22, 22, 13, 50, 18, 12], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    # ---- Selisih_Kecil
    ws4 = wb.create_sheet("Selisih_Kecil")
    ws4.append(["Tanggal", "No. Trans Buku", "Keterangan Buku", "Nominal Buku",
                "Keterangan Bank", "Nominal Bank", "Selisih (Bank-Buku)", "Journal Bank"])
    style_header(ws4, 1, 8)
    ws4.freeze_panes = "A2"
    for j, bk in enumerate(book):
        if j not in book_match:
            continue
        idxs, jenis, selisih = book_match[j]
        if not jenis.startswith("NEAR_MISS"):
            continue
        i = idxs[0]
        ws4.append([bk["date"], bk["no_trans"], bk["ket"], bk["signed"],
                    bank[i]["desc"], bank[i]["signed"], selisih, bank[i]["journal"]])
    for row in ws4.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)
        row[0].number_format = "DD-MMM-YYYY"
        row[3].number_format = MONEY
        row[5].number_format = MONEY
        row[6].number_format = MONEY
    for i, w in enumerate([13, 20, 55, 20, 55, 20, 18, 12], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    # ---- Belum_Cocok
    ws5 = wb.create_sheet("Belum_Cocok")
    ws5.append(["Sumber", "Tanggal", "Keterangan", "Nominal", "No. Trans / Journal"])
    style_header(ws5, 1, 5)
    ws5.freeze_panes = "A2"
    for j in book_unmatched:
        bk = book[j]
        ws5.append(["BUKU", bk["date"], bk["ket"], bk["signed"], bk["no_trans"]])
    for i in bank_unmatched:
        b = bank[i]
        ws5.append(["BANK", b["date"], b["desc"], b["signed"], b["journal"]])
    if not book_unmatched and not bank_unmatched:
        ws5.append(["—", "", "Nihil — semua baris sudah cocok.", "", ""])
    for row in ws5.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
        row[1].number_format = "DD-MMM-YYYY"
        row[3].number_format = MONEY
    for i, w in enumerate([10, 13, 60, 20, 22], start=1):
        ws5.column_dimensions[get_column_letter(i)].width = w

    wb.save(path_out)



def run_rekonsiliasi(pdf_bytes, excel_bytes, tolerance=100):
    """Versi web: input bytes, output (excel_bytes_io, stats, preview_dict)"""
    import io
    bank, bank_open, bank_end, _, _ = parse_bni_pdf(pdf_bytes)
    if not bank:
        raise ValueError("PDF terbaca 0 transaksi. Parser pypdf tidak cocok dengan format koran ini, pakai PyMuPDF. Pastikan requirements.txt berisi PyMuPDF lalu Reboot.")
    book, book_open = parse_histori_bank(excel_bytes)
    if not book:
        raise ValueError("Excel terbaca 0 transaksi. Pastikan file adalah export Histori Bank Accurate dan kolomnya sama.")
    book_end = int(round(float(book[-1]["saldo"]))) if book else 0
    book_match, book_unmatched, bank_unmatched = reconcile(bank, book, tolerance=tolerance)
    out = io.BytesIO()
    export_excel(out, bank, book, book_match, book_unmatched, bank_unmatched,
                 bank_open, bank_end, book_open, book_end)
    out.seek(0)
    n_exact = sum(1 for v in book_match.values() if v[1] == "EXACT")
    n_group = sum(1 for v in book_match.values() if v[1] == "GROUPED_FEE")
    n_split = sum(1 for v in book_match.values() if v[1].startswith("SPLIT_"))
    n_near = sum(1 for v in book_match.values() if v[1].startswith("NEAR_MISS"))
    stats = {
        "bank_rows": len(bank),
        "book_rows": len(book),
        "matched_book": len(book_match),
        "unmatched_book": len(book_unmatched),
        "unmatched_bank": len(bank_unmatched),
        "bank_open": bank_open,
        "bank_end": bank_end,
        "book_open": book_open,
        "book_end": book_end,
        "n_exact": n_exact,
        "n_group": n_group,
        "n_split": n_split,
        "n_near": n_near,
    }
    preview = {
        "bank": bank,
        "book": book,
        "book_match": book_match,
        "book_unmatched": book_unmatched,
        "bank_unmatched": bank_unmatched,
    }
    return out, stats, preview


# ================= UI STREAMLIT =================
import streamlit as st
import pandas as pd

st.set_page_config(page_title="Rekonsiliasi Bank Trinusa Group", layout="wide")
st.title("REKONSILIASI BANK TRINUSA GROUP")
st.caption("Upload Rekening Koran (PDF) dan Histori Bank Accurate (Excel), lalu download hasil rekonsiliasinya.")

col1, col2 = st.columns(2)
with col1:
    pdf_file = st.file_uploader("1. Rekening Koran (PDF)", type=["pdf"])
with col2:
    excel_file = st.file_uploader("2. Histori Bank Accurate (Excel)", type=["xlsx", "xls"])

tolerance = st.number_input("Toleransi NEAR_MISS (Rp)", min_value=0, max_value=1000, value=100, step=10,
                            help="Selisih kecil akibat pembulatan / salah input sen. Default 100.")

if st.button("Proses Rekonsiliasi", type="primary", disabled=(pdf_file is None or excel_file is None)):
    with st.spinner("Memproses..."):
        try:
            out, stats, preview = run_rekonsiliasi(pdf_file.getvalue(), excel_file.getvalue(), tolerance=int(tolerance))
        except Exception as e:
            st.error(f"Gagal memproses: {e}")
            st.info("Cek format file: PDF harus rekening koran, Excel harus export Histori Bank Accurate dengan kolom yang sama.")
            st.stop()

    st.success("Selesai!")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris Buku Cocok", f"{stats['matched_book']} / {stats['book_rows']}")
    c2.metric("GROUPED_FEE (Admin Gabungan)", stats['n_group'])
    c3.metric("Belum Cocok - Buku", stats['unmatched_book'])
    c4.metric("Belum Cocok - Koran", stats['unmatched_bank'])

    st.subheader("Ringkasan")
    st.write({
        "Saldo Awal Bank": f"Rp {stats['bank_open']:,.0f}",
        "Saldo Awal Buku": f"Rp {stats['book_open']:,.0f}",
        "Saldo Akhir Bank": f"Rp {stats['bank_end']:,.0f}",
        "Saldo Akhir Buku": f"Rp {stats['book_end']:,.0f}",
        "Selisih Saldo Akhir (Bank - Buku)": f"Rp {stats['bank_end'] - stats['book_end']:,.0f}",
        "EXACT": stats['n_exact'],
        "SPLIT": stats['n_split'],
        "NEAR_MISS": stats['n_near'],
    })

    if stats['unmatched_book'] or stats['unmatched_bank']:
        st.subheader("Belum Cocok - Preview")
        rows = []
        for j in preview['book_unmatched']:
            bk = preview['book'][j]
            rows.append({"Sumber": "BUKU", "Tanggal": str(bk["date"]), "Keterangan": bk["ket"], "Nominal": bk["signed"], "No. Trans": bk["no_trans"]})
        for i in preview['bank_unmatched']:
            b = preview['bank'][i]
            rows.append({"Sumber": "BANK", "Tanggal": str(b["date"]), "Keterangan": b["desc"], "Nominal": b["signed"], "No. Trans": b["journal"]})
        st.dataframe(pd.DataFrame(rows), use_container_width=True)
    else:
        st.info("Nihil - semua baris sudah cocok.")

    st.download_button(
        "Download Hasil Rekonsiliasi (Excel)",
        data=out.getvalue(),
        file_name="Hasil_Rekonsiliasi_Trinusa_Group.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.divider()
st.markdown("""
**Cara pakai:** Upload 2 file di atas, klik Proses, lalu download hasilnya.
**Logika:** GROUPED_FEE dulu (BIAYA ADMIN BANK gabungan per tanggal) → EXACT → SPLIT 1 ke 2 s/d 4 → NEAR_MISS ≤ toleransi.
**Catatan:** File tidak disimpan di server. Hanya diproses di memori selama sesi berjalan.
""")
