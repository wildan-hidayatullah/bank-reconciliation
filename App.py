"""
Rekonsiliasi Bank Otomatis (7 Bank) - Versi Web 1 File (Streamlit)
Semua logika ada di file ini, tidak perlu file rekonsiliasi.py terpisah.
Jalankan: python -m streamlit run app.py
"""

# Core Rekonsiliasi Bank Otomatis - dipakai versi CLI dan Web
# Logika: GROUPED_FEE dulu, lalu EXACT, SPLIT_1_TO_N, NEAR_MISS, sisa ke Belum_Cocok.
# Detail lengkap ada di README / komentar fungsi reconcile.
import argparse
import re
from datetime import datetime, date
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
def parse_bni_text(full):
    # Parser BNI dari full text (dipakai dispatcher multi-bank)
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
        amounts = re.findall(r"(\d{1,3}(?:,\d{3})+\.\d{1,2})", before)
        bal_m = re.search(r"(\d{1,3}(?:,\d{3})+\.\d{1,2})", after)
        bal = float(bal_m.group(1).replace(",", "")) if bal_m else None
        if idx == len(splits) - 1:
            bal = ending  # saldo baris terakhir tidak tercetak, pakai Ending Balance
        desc = before
        desc = re.sub(r"^\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2}\s+\d{2}/\d{2}/\d{4} \d{2}\.\d{2}\.\d{2}\s*", "", desc, count=1)
        desc = re.sub(r"(\d{1,3}(?:,\d{3})+\.\d{1,2}\s*)+$", "", desc).strip()
        desc = re.sub(r"\s+0\.00?$", "", desc)  # sisa artefak "0.00" / "0.0" dari kolom Amount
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


def parse_bni_pdf(path_or_bytes):
    # Kompatibilitas lama: baca PDF lalu panggil parse_bni_text
    full = _get_pdf_text(path_or_bytes)
    return parse_bni_text(full)




# ------------------------------------------------------- parsing Mandiri & BCA
MONTH_ID = {"JANUARI":1,"FEBRUARI":2,"MARET":3,"APRIL":4,"MEI":5,"JUNI":6,"JULI":7,"AGUSTUS":8,"SEPTEMBER":9,"OKTOBER":10,"NOVEMBER":11,"DESEMBER":12}

def _get_pdf_text(path_or_bytes):
    # Helper: ambil full text pakai PyMuPDF kalau ada, kalau tidak pakai pypdf
    if HAS_PYMUPDF:
        if isinstance(path_or_bytes, (bytes, bytearray)):
            doc = pymupdf.open(stream=bytes(path_or_bytes), filetype="pdf")
        else:
            doc = pymupdf.open(path_or_bytes)
        full = ""
        for i, page in enumerate(doc):
            t = page.get_text("text")
            full += f"\n---PAGE {i+1}---\n" + t
        return full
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
        return full

def parse_mandiri_text(full):
    m_open = re.search(r"Opening Balance.*?([\d,]+\.\d{2})", full, re.DOTALL)
    ledger = float(m_open.group(1).replace(",","")) if m_open else 0.0
    m_close = re.search(r"Closing Balance.*?([\d,]+\.\d{2})", full, re.DOTALL)
    ending = float(m_close.group(1).replace(",","")) if m_close else 0.0
    date_pat = re.compile(r"(\d{2} (?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{4}),\s*\n?\s*(\d{2}:\d{2}:\d{2})")
    matches = list(date_pat.finditer(full))
    txns=[]
    for idx, m in enumerate(matches):
        start = m.start()
        end = matches[idx+1].start() if idx+1 < len(matches) else len(full)
        block = full[start:end]
        for cut in ["For further questions", "Page "]:
            pos = block.find(cut)
            if pos>50:
                block = block[:pos]
                break
        triples = list(re.finditer(r"([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})", block))
        if not triples:
            continue
        tm = triples[-1]
        debit = float(tm.group(1).replace(",",""))
        credit = float(tm.group(2).replace(",",""))
        bal = float(tm.group(3).replace(",",""))
        amt = credit if credit>0 else debit
        dk = "K" if credit>0 else "D"
        signed = amt if dk=="K" else -amt
        before = block[:tm.start()]
        before = re.sub(r"^\d{2} \w{3} \d{4},?\s*\n?\s*\d{2}:\d{2}:\d{2}", "", before, flags=re.MULTILINE)
        lines=[]
        for ln in before.splitlines():
            s=ln.strip()
            if not s: continue
            if s.startswith("Posting Date"): continue
            if s.startswith("Reference No"): continue
            if re.fullmatch(r"[-\d,\.]+", s): continue
            if re.fullmatch(r"\d+", s): continue
            if s in ["02","991"]: continue
            lines.append(s)
        lines = [l for l in lines if re.search(r"[A-Za-z]", l)]
        desc = " ".join(lines)
        desc = re.sub(r"\s+", " ", desc).strip()
        # Bersihkan prefix DR ... KE ... dan tanda "-" di depan/belakang
        desc = re.sub(r"^DR\s+\d+\s+KE\s+(\d+\s+)?", "", desc)
        desc = desc.strip().lstrip("- ").rstrip("- ").strip()
        if "Transaction Fee" in desc and not desc.startswith("Transaction Fee"):
            desc = "Transaction Fee - " + desc.replace("Transaction Fee","").strip()
            desc = re.sub(r"\s+", " ", desc).strip()
        d_str = m.group(1)
        t_str = m.group(2)
        try:
            dt = datetime.strptime(f"{d_str} {t_str}", "%d %b %Y %H:%M:%S")
        except:
            continue
        d = dt.date()
        posting = dt.strftime("%d/%m/%Y %H.%M.%S")
        txns.append({"no": len(txns)+1, "date": d, "datetime": posting, "desc": desc, "amount": int(round(amt)), "dk": dk, "signed": int(round(signed)), "balance": int(round(bal)), "journal": desc[:60], "branch": "MANDIRI"})
    total_debet = sum(t["amount"] for t in txns if t["dk"]=="D")
    total_credit = sum(t["amount"] for t in txns if t["dk"]=="K")
    return txns, ledger, ending, total_debet, total_credit

def parse_bca_text(full):
    m_per = re.search(r"PERIODE\s*:\s*([A-Z]+)\s+(\d{4})", full)
    year = int(m_per.group(2)) if m_per else 2026
    m_open = re.search(r"SALDO AWAL\s+([\d,]+\.\d{2})", full)
    opening = float(m_open.group(1).replace(",","")) if m_open else 0.0
    m_close = re.search(r"SALDO AKHIR\s*:\s*([\d,]+\.\d{2})", full)
    ending = float(m_close.group(1).replace(",","")) if m_close else 0.0
    date_pat = re.compile(r"(?m)^(\d{2}/\d{2})\s+")
    matches = list(date_pat.finditer(full))
    txns=[]
    running = opening
    for idx, m in enumerate(matches):
        start = m.start()
        end = matches[idx+1].start() if idx+1 < len(matches) else len(full)
        block = full[start:end]
        for cut in ["Bersambung ke halaman", "REKENING GIRO", "SALDO AWAL", "MUTASI CR", "MUTASI DB", "SALDO AKHIR"]:
            pos = block.find(cut)
            if pos!=-1 and pos>20:
                block = block[:pos]
                break
        block = block.replace("---PAGE", "")
        ddmm = m.group(1)
        dd, mm = int(ddmm[:2]), int(ddmm[3:5])
        try:
            d = date(year, mm, dd)
        except:
            continue
        amt_iter = list(re.finditer(r"([\d,]+\.\d{2})\s*(DB)?", block))
        if not amt_iter:
            continue
        if "SALDO AWAL" in block[:30]:  # hanya transaksi SALDO AWAL, bukan summary di akhir blok PAJAK
            continue
        mutasi = float(amt_iter[0].group(1).replace(",",""))
        mutasi_db = amt_iter[0].group(2)
        saldo = float(amt_iter[1].group(1).replace(",","")) if len(amt_iter)>=2 else None
        dk = "D" if mutasi_db else "K"
        signed = -mutasi if dk=="D" else mutasi
        if saldo is not None:
            running = saldo
            bal = saldo
        else:
            running = running + signed
            bal = running
        desc_raw = block
        desc_raw = re.sub(r"^\d{2}/\d{2}\s+", "", desc_raw, count=1)
        desc_raw = re.sub(r"([\d,]+\.\d{2})\s*(DB)?", " ", desc_raw)
        desc_raw = re.sub(r"\b\d{4}\b", " ", desc_raw)
        desc_raw = desc_raw.replace("Bersambung ke halaman berikut","").replace("REKENING GIRO","")
        desc = re.sub(r"\s+", " ", desc_raw).strip()
        posting = d.strftime("%d/%m/%Y 00.00.00")
        txns.append({"no": len(txns)+1, "date": d, "datetime": posting, "desc": desc, "amount": int(round(mutasi)), "dk": dk, "signed": int(round(signed)), "balance": int(round(bal)), "journal": desc[:60], "branch": "BCA"})
    total_debet = sum(t["amount"] for t in txns if t["dk"]=="D")
    total_credit = sum(t["amount"] for t in txns if t["dk"]=="K")
    return txns, opening, ending, total_debet, total_credit


# ------------------------------------------------------- parser BRI (BPI)
def parse_bri_text(full):
    """BRI - LAPORAN TRANSAKSI FINANSIAL. Pola: DD/MM/YY HH:MM:SS, desc, teller 7 digit, Debet, Kredit, Saldo."""
    opening = ending = td = tc = 0.0
    m = re.search(r"Saldo Akhir.*?([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})", full, re.DOTALL)
    if m:
        opening = float(m.group(1).replace(",", "")); td = float(m.group(2).replace(",", ""))
        tc = float(m.group(3).replace(",", "")); ending = float(m.group(4).replace(",", ""))
    pat = re.compile(r"(\d{2}/\d{2}/\d{2} \d{2}:\d{2}:\d{2})")
    splits = list(pat.finditer(full))
    txns = []
    for idx, mm in enumerate(splits):
        start = mm.start()
        end = splits[idx + 1].start() if idx + 1 < len(splits) else len(full)
        chunk = full[start:end]
        amt_pat = re.compile(r"(\d{1,3}(?:,\d{3})*\.\d{2}|0\.00)")
        amts = list(amt_pat.finditer(chunk))
        if len(amts) < 3:
            continue
        # Ambil 3 pertama (bukan 3 terakhir) agar footer Saldo Awal di chunk terakhir tidak ikut
        debit = float(amts[0].group(1).replace(",", ""))
        credit = float(amts[1].group(1).replace(",", ""))
        bal = float(amts[2].group(1).replace(",", ""))
        if debit == 0 and credit == 0:
            continue
        desc_raw = chunk[len(mm.group(1)):amts[0].start()]
        desc_raw = re.sub(r"\b\d{7}\b\s*$", "", desc_raw)
        desc_clean = " ".join(desc_raw.split())
        d = datetime.strptime(mm.group(1)[:8], "%d/%m/%y").date()
        signed = int(round(credit - debit))
        amt = int(round(debit if debit != 0 else credit))
        journal_m = re.search(r"(\d{7})", chunk)
        journal = journal_m.group(1) if journal_m else ""
        esb = re.search(r"ESB:[^\s]+", chunk)
        if esb:
            journal = esb.group(0)
        txns.append({"no": len(txns) + 1, "date": d, "datetime": mm.group(1), "desc": desc_clean,
                     "amount": amt, "dk": "K" if signed > 0 else "D", "signed": signed,
                     "balance": bal, "journal": journal, "branch": "BRI"})
    if opening == 0 and txns:
        opening = txns[0]["balance"] - txns[0]["signed"]
    if ending == 0 and txns:
        ending = txns[-1]["balance"]
    return txns, opening, ending, td, tc


# ------------------------------------------------------- parser Bank Mega (UKK)
def parse_mega_text(full):
    """Bank Mega - SALINAN REKENING KORAN. MUTASI '7,388,993,257.00 CR/DR' + BALANCE.
    Perhatian: 25/10/26 punya 3 transaksi (Bunga, Biaya Service, Pajak) dengan 1 tanggal saja,
    jadi parsing per TRANS CODE, bukan per tanggal."""
    m_open = re.search(r"LAST STATEMENT BAL\.\s*:\s*([\d,]+\.\d{2})", full)
    opening = float(m_open.group(1).replace(",", "")) if m_open else 0.0
    code_pat = re.compile(r"(\d{4}/\d{3})")
    date_pat = re.compile(r"(\d{1,2}/\d{1,2}/\d{2})")
    dates = list(date_pat.finditer(full))
    codes = list(code_pat.finditer(full))
    txns = []
    for ci, cm in enumerate(codes):
        d = None
        for dm in dates:
            if dm.start() < cm.start():
                d = dm
            else:
                break
        if d is None:
            continue
        if ci == 0:
            seg_start = d.end()
        else:
            prev_chunk = full[codes[ci - 1].end():cm.start()]
            amt_prev = list(re.finditer(r"([\d,]+\.\d{2})\s+(?:CR|DR)\s*\n?([\d,]+\.\d{2})", prev_chunk))
            if amt_prev:
                seg_start = codes[ci - 1].end() + amt_prev[0].end(2)
                dates_in_prev = list(date_pat.finditer(prev_chunk))
                if dates_in_prev:
                    seg_start = codes[ci - 1].end() + dates_in_prev[-1].end()
            else:
                seg_start = d.end()
        desc_raw = full[seg_start:cm.start()]
        desc_raw = re.sub(r"B/F|TRANS|DATE|DESCRIPTION|CODE|CHEQUE|MUTASI|BALANCE", "", desc_raw, flags=re.I)
        desc_clean = " ".join(desc_raw.split())
        after = full[cm.end():cm.end() + 500]
        m_mut = re.search(r"([\d,]+\.\d{2})\s+(CR|DR)\s*\n?([\d,]+\.\d{2})", after)
        if not m_mut:
            continue
        mut_amt = float(m_mut.group(1).replace(",", ""))
        crdr = m_mut.group(2)
        bal = float(m_mut.group(3).replace(",", ""))
        signed = int(round(mut_amt if crdr == "CR" else -mut_amt))
        try:
            d_date = datetime.strptime(d.group(1), "%d/%m/%y").date()
        except Exception:
            continue
        txns.append({"no": len(txns) + 1, "date": d_date, "datetime": d.group(1), "desc": desc_clean,
                     "amount": int(round(mut_amt)), "dk": "K" if crdr == "CR" else "D",
                     "signed": signed, "balance": bal, "journal": cm.group(1), "branch": "MEGA"})
    ending = txns[-1]["balance"] if txns else opening
    td = sum(-t["signed"] for t in txns if t["signed"] < 0)
    tc = sum(t["signed"] for t in txns if t["signed"] > 0)
    return txns, opening, ending, td, tc


# ------------------------------------------------------- parser OCBC (TR)
def parse_ocbc_text(full):
    """OCBC - ACCOUNT STATEMENT. Tiap transaksi: Tgl + Jam + Value Date + Ref, lalu desc, lalu 1 amount (Debit/Kredit) + Balance.
    Debit/Kredit dibedakan dari delta saldo (naik = Kredit, turun = Debit)."""
    pat = re.compile(r"(\d{2}/\d{2}/\d{4})\s*\n(\d{2}:\d{2}:\d{2})\n(\d{2}/\d{2}/\d{4})\n(\d+)")
    splits = list(pat.finditer(full))
    txns = []
    for idx, mm in enumerate(splits):
        start = mm.end()
        end = splits[idx + 1].start() if idx + 1 < len(splits) else len(full)
        chunk = full[start:end]
        amts = list(re.finditer(r"(\d{1,3}(?:,\d{3})+\.\d{2})", chunk))
        if len(amts) < 2:
            continue
        bal = float(amts[-1].group(1).replace(",", ""))
        amt = float(amts[-2].group(1).replace(",", ""))
        desc_raw = chunk[:amts[-2].start()]
        desc_clean = " ".join(desc_raw.split())
        d = datetime.strptime(mm.group(1), "%d/%m/%Y").date()
        txns.append({"no": len(txns) + 1, "date": d, "datetime": mm.group(1) + " " + mm.group(2),
                     "desc": desc_clean, "amount": int(round(amt)), "balance": bal,
                     "journal": mm.group(4), "branch": "OCBC", "_amt": amt})
    m_open = re.search(r"([\d,]+\.\d{2})\s*\nOpening Balance", full)
    opening = float(m_open.group(1).replace(",", "")) if m_open else 0.0
    prev = opening
    for t in txns:
        delta = t["balance"] - prev
        if abs(abs(delta) - t["_amt"]) < 1.0:
            signed = int(round(delta))
        else:
            desc_up = t["desc"].upper()
            if "TRANSFER MASUK" in desc_up or "BUNGA" in desc_up or "CREDIT" in desc_up:
                signed = int(round(t["_amt"]))
            else:
                signed = int(round(-t["_amt"]))
        t["signed"] = signed
        t["dk"] = "K" if signed > 0 else "D"
        prev = t["balance"]
    if opening == 0 and txns:
        opening = txns[0]["balance"] - txns[0]["signed"]
    ending = txns[-1]["balance"] if txns else opening
    td = sum(-t["signed"] for t in txns if t["signed"] < 0)
    tc = sum(t["signed"] for t in txns if t["signed"] > 0)
    for t in txns:
        t.pop("_amt", None)
    return txns, opening, ending, td, tc


# ------------------------------------------------------- parser KB Bank
def parse_kb_text(full):
    """KB Bank - Catatan Mutasi Rekening Nasabah. Pola: YYYY-MM-DD + HH:MM:SS, desc, Referensi, Debit, Kredit, Saldo.
    Baris 'Saldo Sebelumnya' adalah saldo awal, bukan transaksi."""
    m_open = re.search(r"Saldo Awal\s*:\s*([\d,]+\.\d{2})", full)
    opening = float(m_open.group(1).replace(",", "")) if m_open else 0.0
    pat = re.compile(r"(\d{4}-\d{2}-\d{2})\n(\d{2}:\d{2}:\d{2})")
    splits = list(pat.finditer(full))
    txns = []
    for idx, mm in enumerate(splits):
        start = mm.start()
        end = splits[idx + 1].start() if idx + 1 < len(splits) else len(full)
        chunk = full[start:end]
        if "Saldo Sebelumnya" in chunk:
            m_bal = re.search(r"([\d,]+\.\d{2})", chunk)
            if m_bal and opening == 0:
                opening = float(m_bal.group(1).replace(",", ""))
            continue
        amt_pat = re.compile(r"(\d{1,3}(?:,\d{3})*\.\d{2}|0\.00)")
        amts = list(amt_pat.finditer(chunk))
        if len(amts) < 3:
            continue
        # 3 pertama (bukan 3 terakhir) agar footer Total di chunk terakhir tidak ikut
        debit = float(amts[0].group(1).replace(",", ""))
        credit = float(amts[1].group(1).replace(",", ""))
        bal = float(amts[2].group(1).replace(",", ""))
        if debit == 0 and credit == 0:
            continue
        desc_raw = chunk[len(mm.group(0)):amts[0].start()]
        lines = [ln.strip() for ln in desc_raw.split("\n") if ln.strip() != ""]
        desc_lines = lines[:]
        while desc_lines and re.fullmatch(r"[A-Za-z]{1,3}", desc_lines[-1]):
            desc_lines = desc_lines[:-1]
        while desc_lines and re.search(r"\d{3}a[0-9a-f]{4,}", desc_lines[-1]):
            desc_lines = desc_lines[:-1]
        while desc_lines and re.fullmatch(r"\d{15,}", desc_lines[-1].replace(" ", "")):
            desc_lines = desc_lines[:-1]
        desc_clean = " ".join(desc_lines)
        if "Catatan Mutasi" in desc_clean:
            desc_clean = desc_clean.split("Catatan Mutasi")[0].strip()
        d = datetime.strptime(mm.group(1), "%Y-%m-%d").date()
        signed = int(round(credit - debit))
        amt = int(round(debit if debit != 0 else credit))
        journal_m = re.search(r"(\d{3}a[0-9a-zA-Z]{6,})", chunk)
        journal = journal_m.group(1) if journal_m else ""
        txns.append({"no": len(txns) + 1, "date": d, "datetime": mm.group(1) + " " + mm.group(2),
                     "desc": desc_clean, "amount": amt, "dk": "K" if signed > 0 else "D",
                     "signed": signed, "balance": bal, "journal": journal, "branch": "KB"})
    ending = txns[-1]["balance"] if txns else opening
    td = sum(-t["signed"] for t in txns if t["signed"] < 0)
    tc = sum(t["signed"] for t in txns if t["signed"] > 0)
    return txns, opening, ending, td, tc


def parse_bank_pdf(path_or_bytes):
    """Deteksi bank otomatis dari isi PDF, lalu pakai parser yang sesuai. Return + nama bank."""
    full = _get_pdf_text(path_or_bytes)
    low = full.lower()
    # PENTING: deteksi hanya dari KOP SURAT (3500 karakter pertama), bukan dari isi transaksi.
    # Penyebab error sebelumnya: koran BNI UKK ada transfer ke "OCBC NISP" dan "BANK MANDIRI"
    # sebagai lawan transaksi, sehingga kalau dicek di seluruh teks, file BNI salah dikira OCBC / Mandiri.
    # Kop suratnya sendiri tidak mengandung nama bank lain, jadi aman dipakai untuk deteksi.
    header = low[:3500]
    # --- BNI: Posting Date + Effective Date + Transaction Description di kop surat ---
    # BNI dan OCBC sama-sama punya "ACCOUNT STATEMENT" + "Ledger Balance", jadi tidak bisa dipakai.
    # Pembeda BNI: ada Posting Date / Effective Date / DB/CR. OCBC tidak punya itu di kop surat.
    if "posting date" in header and "effective date" in header:
        txns, ledger, ending, td, tc = parse_bni_text(full)
        return txns, ledger, ending, td, tc, "BNI"
    # --- BRI: Giro Special Rate / Laporan Transaksi Finansial / KCP BRI di kop surat ---
    if "laporan transaksi finansial" in header or "statement of financial transaction" in header or "bpindo_" in header or "kcp bri" in header or "giro special rate" in header:
        txns, opening, ending, td, tc = parse_bri_text(full)
        return txns, opening, ending, td, tc, "BRI"
    # --- Bank Mega: BANK MEGA di kop surat, atau nomor rekeningnya 10200016000240 ---
    if "bank mega" in header or "operations-printing.bankmega" in header or "10200016000240" in low:
        txns, opening, ending, td, tc = parse_mega_text(full)
        return txns, opening, ending, td, tc, "MEGA"
    # --- OCBC: nomor rekeningnya 547800003493, atau Available + Closing Balance di kop surat ---
    # Jangan pakai kata "ocbc" saja di seluruh teks, karena bisa muncul sebagai lawan transaksi di bank lain.
    if "547800003493" in low or ("available balance" in header and "closing balance" in header):
        txns, opening, ending, td, tc = parse_ocbc_text(full)
        return txns, opening, ending, td, tc, "OCBC"
    # --- KB Bank: Catatan Mutasi Rekening Nasabah + KBstarbiz / 10000004293 di kop surat ---
    if ("catatan mutasi rekening nasabah" in header and ("kbstarbiz" in header or "10000004293" in header)) or "kcu pondok indah" in header or "10000004293" in low:
        txns, opening, ending, td, tc = parse_kb_text(full)
        return txns, opening, ending, td, tc, "KB"
    # --- Mandiri: Kopra / Account Statement Summary di kop surat ---
    # Jangan pakai kata "mandiri" saja di seluruh teks, karena bisa muncul sebagai lawan transaksi di bank lain.
    if "kopra" in header or "account statement summary" in header or "opening balance" in header:
        txns, ledger, ending, td, tc = parse_mandiri_text(full)
        return txns, ledger, ending, td, tc, "MANDIRI"
    # --- BCA: Rekening Giro / No. Rekening di kop surat ---
    if "rekening giro" in header or "no. rekening" in header or ("bca" in header and "saldo awal" in header):
        txns, opening, ending, td, tc = parse_bca_text(full)
        return txns, opening, ending, td, tc, "BCA"
    # Default BNI - pakai parser lama (butuh full text, jadi panggil parse_bni_text)
    txns, ledger, ending, td, tc = parse_bni_text(full)
    return txns, ledger, ending, td, tc, "BNI"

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
    # BNI - BY TRX apa pun: BIFAST, ATM PRIMA, ATM BERSAMA, dll
    if desc.startswith("BY TRX"):
        return True
    # BNI / BCA / Mandiri - BIAYA ADM REK, BIAYA ADM, BIAYA ADMIN, dll
    if "BIAYA ADM" in desc or "BIAYA ADMIN" in desc:
        return True
    # Mandiri - Transaction Fee per transfer (desc diawali Transaction Fee)
    if desc.startswith("TRANSACTION FEE"):
        return True
    # Mandiri PIM - Transfer Fee per transfer (desc diawali Transfer Fee, mis. "Transfer Fee Transfer Fee 99102")
    # Aman: transfer pokok Mandiri desc-nya diawali MCM / Pembelian / Petty Cash / dll,
    # bukan diawali Transfer Fee, jadi tidak ikut ke sini.
    if desc.startswith("TRANSFER FEE"):
        return True
    if desc.startswith("ADMIN FEE") or desc.startswith("FEE ADMIN"):
        return True
    # BNI - Fee RTGS 30.000: desc sama dengan transfer RTGS pokoknya, bedakan dari nominal
    if desc.startswith("RTGS KE") and b["amount"] == 30000:
        return True
    # Mandiri PIM - Fee BI-FAST 2.500 yang desc-nya hanya nomor referensi,
    # mis. "20261002BMRIIDJA010O9" tanpa label Transfer Fee (labelnya hilang di ekstraksi PDF).
    # Ciri: desc satu token referensi, mengandung BMRIIDJA, nominal kecil 2.500.
    # Transfer pokok yang desc-nya juga referensi (mis. UBP...) nominalnya jutaan, jadi tidak ikut.
    if b["amount"] == 2500 and re.match(r"^\d+BMRIIDJA", desc):
        return True
    # --- 4 bank baru ---
    # Mega - BIAYA SERVICE 40.000
    if "BIAYA SERVICE" in desc:
        return True
    # OCBC - Biaya cetak buku cek / Biaya Materai Buku Cek
    if "BIAYA CETAK" in desc or "BIAYA MATERAI" in desc:
        return True
    # KB - Monthly Maintenance Charges / Charge 25 Warkat BG / BY BILATERAL BG (biaya kliring 100.000)
    if desc.startswith("MONTHLY MAINTENANCE") or desc.startswith("CHARGE 25 WARKAT") or desc.startswith("BY BILATERAL BG"):
        return True
    # BRI - fee transfer yang desc-nya sama dengan pokoknya, bedakan dari nominal kecil:
    # BFST/TRF fee 2.500 / 6.500, PINDAH BUKU (GAJI) fee 30.000. Pokok asli jutaan, jadi aman.
    if b["amount"] in (2500, 6500) and ("BFST" in desc or desc.startswith("TRF")):
        return True
    if b["amount"] == 30000 and (desc.startswith("PINDAH BUKU") or desc.startswith("RTGS#") or desc.startswith("RTGS ")):
        return True
    # Sengaja TIDAK termasuk BY KLIRING di sini: kliring biasanya punya
    # baris BIAYA ADMIN BANK sendiri (-8.700) dan dicocokkan lewat EXACT.
    return False


def is_admin_book(ket):
    """Apakah baris buku ini admin bank? Fleksibel, tidak harus persis 'ADMIN BANK'."""
    k = (ket or "").upper()
    # BIAYA ADMIN BANK, ADMIN BANK, BIAYA ADMIN REKENING, ADMIN REKENING, dll
    if "ADMIN" in k:
        return True
    # Variasi tanpa kata ADMIN: BIAYA BANK, BIAYA ADM, BIAYA TRANSFER, TRANSACTION FEE
    if "BIAYA ADM" in k:
        return True
    if "BIAYA BANK" in k:
        return True
    if "BIAYA TRANSFER" in k:
        return True
    if "TRANSACTION FEE" in k:
        return True
    return False


def _find_fee_subset(fees, target, bank):
    """Cari subset fee (len >= 2) yang jumlah signed-nya == target. Return list atau None."""
    if len(fees) < 2:
        return None
    # 1) Coba semua fee dulu (kasus paling umum: admin gabungan = semua fee hari itu)
    if sum(bank[i]["signed"] for i in fees) == target:
        return list(fees)
    # 2) Subset via DP (tidak meledak walau fee >18, mis. BNI banyak BY TRX per tanggal)
    # dp: sum -> list idx yang membentuk sum itu (pilih yang paling banyak fee dulu agar grouped besar menang)
    dp = {0: []}
    for i in fees:
        s = bank[i]["signed"]
        # Snapshot agar satu fee tidak dipakai 2x dalam iterasi yang sama
        for cur_sum, cur_list in list(dp.items()):
            new_sum = cur_sum + s
            new_list = cur_list + [i]
            if new_sum not in dp or len(new_list) > len(dp[new_sum]):
                dp[new_sum] = new_list
    if target in dp and len(dp[target]) >= 2:
        return list(dp[target])
    return None


def reconcile(bank, book, tolerance=100, bank_name=""):
    book_match = {}  # book_idx -> (bank_idx_list, jenis, selisih)
    bank_used = set()

    # 0a. MERGED_FEE khusus KB - fee sudah INCLUDE di nominal transfer.
    # Tarif pasti dari keterangan koran (bukan tebakan):
    #   BI Fast -> 2.500, RTGS -> 25.000. SKN -> 2.900.
    # Contoh: Koran BIFast -375.000 = pokok -372.500 + fee -2.500.
    #          Koran RTGS -294.150.000 = pokok -294.125.000 + fee -25.000.
    # Pokok dipasangkan langsung dari fee-nya, tidak menunggu total admin harus pas dulu.
    # Kalau total admin di buku meleset sedikit, pokok tetap cocok, jadi Belum_Cocok tidak menumpuk 1 tanggal penuh.
    if bank_name == "KB":
        def _kb_fee_from_desc(desc):
            d = (desc or "").upper()
            if "BIFAST" in d or "BI FAST" in d or "BI-FAST" in d:
                return 2500
            if "RTGS" in d and "INCOMING" not in d:
                return 25000
            if "SKN" in d:
                return 2900
            return None

        _bank_by_date_m = defaultdict(list)
        for _i, _b in enumerate(bank):
            _bank_by_date_m[_b["date"]].append(_i)
        _book_by_date_m = defaultdict(list)
        for _j, _bk in enumerate(book):
            _book_by_date_m[_bk["date"]].append(_j)

        for _date in sorted(_bank_by_date_m.keys()):
            _bank_idxs = _bank_by_date_m.get(_date, [])
            _book_idxs = _book_by_date_m.get(_date, [])
            if not _bank_idxs or not _book_idxs:
                continue
            _merged_bank = []
            _separate_bank = []
            for _i in _bank_idxs:
                if _i in bank_used:
                    continue
                _b = bank[_i]
                if is_bank_fee(_b):
                    _separate_bank.append(_i)
                elif _b["signed"] < 0 and _kb_fee_from_desc(_b["desc"]) is not None:
                    _merged_bank.append(_i)
            if not _merged_bank:
                continue
            _admins = [_j for _j in _book_idxs if _j not in book_match and is_admin_book(book[_j]["ket"])]
            _principals = [_j for _j in _book_idxs if _j not in book_match and not is_admin_book(book[_j]["ket"]) and book[_j]["signed"] < 0]
            if not _principals:
                continue
            # Pokok per nominal, untuk cari pokok = koran + fee (fee pasti, jadi 1 kandidat saja)
            from collections import deque as _deque
            _princ_by_signed = defaultdict(_deque)
            for _j in _principals:
                _princ_by_signed[book[_j]["signed"]].append(_j)
            _pairings = []  # (bank_idx, princ_idx, fee)
            for _i in sorted(_merged_bank):
                _b = bank[_i]
                _fee = _kb_fee_from_desc(_b["desc"])
                _need = _b["signed"] + _fee  # mis. -375.000 + 2.500 = -372.500
                if _need in _princ_by_signed and _princ_by_signed[_need]:
                    _pj = _princ_by_signed[_need].popleft()
                    _pairings.append((_i, _pj, _fee))
            if not _pairings:
                continue
            # Langsung tandai pokoknya sebagai MERGED_FEE, jangan gagalkan 1 tanggal hanya karena adminnya meleset.
            _paired_bank_idxs = []
            for _bi, _pj, _fee in _pairings:
                book_match[_pj] = ([_bi], "MERGED_FEE", -_fee)
                bank_used.add(_bi)
                _paired_bank_idxs.append(_bi)
            # Baru setelah itu coba pasangkan adminnya (kalau ada).
            # Admin cocok kalau totalnya == total fee hasil pairing, atau == total fee + fee terpisah hari itu.
            # Kalau tidak cocok, admin dibiarkan untuk GROUPED_FEE / Belum_Cocok, tapi pokoknya sudah cocok.
            if _admins:
                _merged_fees = sum(_f for _, _, _f in _pairings)
                _separate_sum = sum(-bank[_i]["signed"] for _i in _separate_bank)
                _target_merged = _merged_fees
                _target_both = _merged_fees + _separate_sum
                _admin_sum = sum(-book[_j]["signed"] for _j in _admins)
                _chosen_admins = None
                _include_separate = False
                if _admin_sum == _target_merged:
                    _chosen_admins = list(_admins)
                    _include_separate = False
                elif _admin_sum == _target_both:
                    _chosen_admins = list(_admins)
                    _include_separate = True
                elif len(_admins) <= 20:
                    _found = None
                    _found_both = None
                    for _mask in range(1, 1 << len(_admins)):
                        _sub = [_admins[k] for k in range(len(_admins)) if _mask >> k & 1]
                        _s = sum(-book[_j]["signed"] for _j in _sub)
                        if _s == _target_merged and _found is None:
                            _found = _sub
                        if _s == _target_both and _found_both is None:
                            _found_both = _sub
                    if _found is not None:
                        _chosen_admins = _found
                        _include_separate = False
                    elif _found_both is not None:
                        _chosen_admins = _found_both
                        _include_separate = True
                if _chosen_admins is not None:
                    _admin_bank_idxs = list(_paired_bank_idxs)
                    if _include_separate:
                        for _si in _separate_bank:
                            bank_used.add(_si)
                            _admin_bank_idxs.append(_si)
                    for _aj in _chosen_admins:
                        book_match[_aj] = (_admin_bank_idxs, "MERGED_FEE_ADMIN", 0)

    # 0. GROUPED_FEE DULUAN - supaya fee tidak dicuri EXACT
    # (untuk KB, MERGED_FEE sudah jalan di atas, jadi fee yang sudah dipakai MERGED tidak dihitung lagi)
    fees_by_date = defaultdict(list)
    for i, b in enumerate(bank):
        if i in bank_used:
            continue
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

    # 2. SPLIT 1 buku = 2 s/d 30+ bank (tanggal sama, jumlah sama) via DP
    # Kasus jurnal gabungan: 1 buku = banyak bank, mis. PERPUTARAN DANA 10 M = 25x SETOR TUNAI,
    # atau PEMBAYARAN 4 ROSTER = 3-4x TRF 1.500.000. Brute force kombinasi 2-4 tidak cukup
    # dan mentok kalau cands >22. DP + filter tanda (hanya bank searah dengan buku) membuatnya kuat.
    remaining_bank = [i for i in range(len(bank)) if i not in bank_used]
    bank_by_date = defaultdict(list)
    for i in remaining_bank:
        bank_by_date[bank[i]["date"]].append(i)
    for j, bk in enumerate(book):
        if j in book_match:
            continue
        cands_all = bank_by_date.get(bk["date"], [])
        if len(cands_all) < 2:
            continue
        # Hanya bank searah: buku keluar (-) hanya dicari dari bank keluar (-), begitu juga masuk.
        # Ini memotong cands dari puluhan jadi segelintir untuk roster, dan memisahkan
        # SETOR TUNAI (masuk) dari TRF keluar di tanggal yang sama.
        if bk["signed"] > 0:
            cands = [i for i in cands_all if bank[i]["signed"] > 0]
        elif bk["signed"] < 0:
            cands = [i for i in cands_all if bank[i]["signed"] < 0]
        else:
            continue
        if len(cands) < 2:
            continue
        found = None
        # 2a) Kalau jumlah semua bank searah hari itu == buku, langsung ambil semua.
        # Ini kasus paling umum untuk PERPUTARAN DANA: semua SETOR TUNAI hari itu = 1 buku.
        if sum(bank[i]["signed"] for i in cands) == bk["signed"]:
            found = list(cands)
        else:
            # 2b) DP subset sum: dp[sum] = list idx yang membentuk sum itu.
            # Simpan subset terbesar per sum agar jurnal gabungan besar menang.
            dp = {0: []}
            for i in cands:
                s = bank[i]["signed"]
                for cur_sum, cur_list in list(dp.items()):
                    ns = cur_sum + s
                    nl = cur_list + [i]
                    if ns not in dp or len(nl) > len(dp[ns]):
                        dp[ns] = nl
                    # Batasi memori kalau tanggal itu sangat ramai (mis. >200k sum)
                    if len(dp) > 300000:
                        break
                if len(dp) > 300000:
                    break
                # Kalau target sudah ketemu dengan subset yang besar, bisa berhenti lebih awal
                # tidak perlu, DP sudah cukup cepat untuk cands <= 40.
            if bk["signed"] in dp and len(dp[bk["signed"]]) >= 2:
                found = list(dp[bk["signed"]])
        if found:
            found_k = len(found)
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


def label_jenis(jenis):
    """Ubah kode internal (EXACT / SPLIT / NEAR_MISS / MERGED_FEE) jadi teks yang mudah dipahami user.
    Kode internal tetap dipakai untuk logika, yang diubah hanya tampilannya di Excel & di web."""
    if jenis == "EXACT":
        return "Cocok Persis"
    if jenis == "GROUPED_FEE":
        return "Biaya Admin Gabungan"
    if jenis == "MERGED_FEE":
        return "Transfer KB Sudah Termasuk Fee"
    if jenis == "MERGED_FEE_ADMIN":
        return "Biaya Admin KB Sudah Termasuk"
    if isinstance(jenis, str) and jenis.startswith("SPLIT_1_TO_"):
        n = jenis.replace("SPLIT_1_TO_", "")
        return f"Jurnal Gabungan (1 Buku = {n} Koran)"
    if isinstance(jenis, str) and jenis.startswith("NEAR_MISS"):
        parts = jenis.split("_")
        if len(parts) == 3 and parts[2].isdigit():
            return f"Selisih Kecil (Rp {int(parts[2]):,})"
        return "Selisih Kecil"
    return jenis


def export_excel(path_out, bank, book, book_match, book_unmatched, bank_unmatched,
                 bank_open, bank_end, book_open, book_end, bank_name=""):
    wb = openpyxl.Workbook()

    # ---- Ringkasan
    ws = wb.active
    ws.title = "Ringkasan"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws["A1"] = "REKONSILIASI BANK OTOMATIS"
    ws["A1"].font = TITLE_FONT
    # Tidak ada teks lagi di atas / di sekitar judul. Periode tetap tercatat di bawah via tabel,
    # tapi baris subtitle A2 dihapus agar judul jadi baris paling atas yang bersih.
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 42

    n_exact = sum(1 for v in book_match.values() if v[1] == "EXACT")
    n_group = sum(1 for v in book_match.values() if v[1] == "GROUPED_FEE")
    n_merged = sum(1 for v in book_match.values() if v[1] == "MERGED_FEE")
    n_merged_admin = sum(1 for v in book_match.values() if v[1] == "MERGED_FEE_ADMIN")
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
    r = 3
    for label, a, b, c in rows:
        ws.cell(row=r, column=1, value=label).font = SUB_FONT if r == 3 else Font(size=10)
        ws.cell(row=r, column=2, value=a)
        ws.cell(row=r, column=3, value=b)
        ws.cell(row=r, column=4, value=c)
        for col in (2, 3, 4):
            if isinstance(ws.cell(row=r, column=col).value, (int, float)):
                ws.cell(row=r, column=col).number_format = MONEY
        r += 1
    style_header(ws, 3, 4)

    ws.cell(row=r + 1, column=1, value="HASIL PENCOCOKAN").font = SUB_FONT
    hasil = [
        ("Baris buku yang dicocokkan", f"{len(book_match)} dari {len(book)}"),
        ("— Cocok Persis (nominal dan tanggal sama)", n_exact),
        ("— Biaya Admin Gabungan (1 BIAYA ADMIN BANK = banyak biaya di koran)", n_group),
    ]
    # Transfer KB Sudah Termasuk Fee hanya relevan kalau banknya KB.
    # Di bank lain (BNI / Mandiri / BCA / BRI / Mega / OCBC) fee selalu baris sendiri,
    # jadi yang muncul hanya Biaya Admin Gabungan di atas.
    if bank_name == "KB":
        hasil += [
            ("— Transfer KB Sudah Termasuk Fee (1 koran = pokok + fee)", n_merged),
            ("— Biaya Admin KB Sudah Termasuk (fee sudah di dalam transfer)", n_merged_admin),
        ]
    hasil += [
        ("— Jurnal Gabungan (1 buku = banyak koran)", n_split),
        ("— Selisih Kecil (selisih ≤ Rp 100, biasanya pembulatan)", n_near),
        ("Baris buku belum cocok", len(book_unmatched)),
        ("Baris koran belum cocok", len(bank_unmatched)),
        ("", ""),
        (f"PENJELASAN SELISIH SALDO AKHIR (Rp {ending_diff:,.0f})", ""),
        ("Selisih saldo awal (Bank - Buku, bawaan bulan lalu)", opening_diff),
        ("Total Selisih Kecil (Bank - Buku)", near_total),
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
        f"+ total Selisih Kecil Rp {near_total:,.0f} + selisih dari baris yang masih di Belum_Cocok. "
        f"Check di atas = 0 artinya seluruh selisih sudah dijelaskan oleh saldo awal + Selisih Kecil. "
        f"Check != 0 artinya masih ada baris di Belum_Cocok yang perlu ditelusur (bukan salah hitung admin). "
        f"Selisih Kecil sebanyak {n_near} baris adalah pembulatan / salah input sen di buku, perlu koreksi jurnal "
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
        if jenis == "MERGED_FEE_ADMIN":
            # Admin KB tidak punya baris fee sendiri di koran; fee-nya sudah nyatu di transfer.
            # Tampilkan bank_nom = total fee (== nominal admin) agar tidak double count di Hasil_Cocok.
            bank_dates = str(bk["date"])
            bank_descs = "Fee sudah include di nominal transfer KB (lihat baris MERGED_FEE tanggal sama)"
            bank_nom = bk["signed"]
            journals = ""
        else:
            bank_dates = ", ".join(str(bank[i]["date"]) for i in idxs)
            bank_descs = " | ".join(bank[i]["desc"] for i in idxs)
            bank_nom = sum(bank[i]["signed"] for i in idxs)
            journals = ", ".join(bank[i]["journal"] for i in idxs)
        ws2.append([bk["date"], bk["no_trans"], bk["no_bukti"], bk["tipe"], bk["ket"],
                    bk["signed"], label_jenis(jenis), bank_dates, bank_descs, bank_nom, selisih, journals])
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
    # Buat peta bank -> pokok MERGED_FEE untuk hitung fee per transfer
    _merged_princ = {}
    for _jj, (_idxs, _jenis, _sel) in book_match.items():
        if _jenis == "MERGED_FEE" and _idxs:
            _merged_princ[_idxs[0]] = _jj
    for j, bk in enumerate(book):
        if j not in book_match:
            continue
        idxs, jenis, _ = book_match[j]
        if jenis == "GROUPED_FEE":
            for k, i in enumerate(idxs):
                ws3.append([bk["date"] if k == 0 else "", bk["no_trans"] if k == 0 else "",
                            bk["signed"] if k == 0 else "", bank[i]["date"], bank[i]["desc"],
                            bank[i]["signed"], bank[i]["journal"]])
        elif jenis == "MERGED_FEE_ADMIN":
            # Tiap bank di admin ini: fee = bank - pokok (mis. -375.000 - (-372.500) = -2.500)
            # Baris fee terpisah (BY BILATERAL dll) yang ikut admin ini tampil apa adanya.
            for k, i in enumerate(idxs):
                if i in _merged_princ:
                    _pj = _merged_princ[i]
                    _fee_signed = bank[i]["signed"] - book[_pj]["signed"]
                    _desc_fee = f"{bank[i]['desc']} | Fee include: pokok {book[_pj]['ket'][:40]}"
                    ws3.append([bk["date"] if k == 0 else "", bk["no_trans"] if k == 0 else "",
                                bk["signed"] if k == 0 else "", bank[i]["date"], _desc_fee,
                                _fee_signed, bank[i]["journal"]])
                else:
                    # Fee terpisah yang ikut admin ini (mis. BY BILATERAL BG)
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
    ws5.append(["Sumber", "Tanggal", "Keterangan", "Pembayaran / Penerimaan", "Nominal", "No. Trans / Journal"])
    style_header(ws5, 1, 6)
    ws5.freeze_panes = "A2"
    for j in book_unmatched:
        bk = book[j]
        tipe = (bk.get("tipe") or "").strip()
        # Buku: pakai Tipe dari Histori Bank. Jurnal Umum tidak ada Pembayaran/Penerimaan,
        # jadi tentukan dari arah nominal: keluar (-) = Pembayaran, masuk (+) = Penerimaan.
        if "Penerimaan" in tipe:
            jenis = "Penerimaan"
        elif "Pembayaran" in tipe:
            jenis = "Pembayaran"
        else:
            jenis = "Pembayaran" if bk["signed"] < 0 else "Penerimaan" if bk["signed"] > 0 else ""
        ws5.append(["BUKU", bk["date"], bk["ket"], jenis, bk["signed"], bk["no_trans"]])
    for i in bank_unmatched:
        b = bank[i]
        # Koran: Debet / keluar (-) = Pembayaran, Kredit / masuk (+) = Penerimaan.
        # Pakai D/K dulu supaya baris nominal 0 (artefak parsing) tetap kebaca arahnya.
        if (b.get("dk") or "") == "D":
            jenis = "Pembayaran"
        elif (b.get("dk") or "") == "K":
            jenis = "Penerimaan"
        else:
            jenis = "Pembayaran" if b["signed"] < 0 else "Penerimaan" if b["signed"] > 0 else ""
        ws5.append(["BANK", b["date"], b["desc"], jenis, b["signed"], b["journal"]])
    if not book_unmatched and not bank_unmatched:
        ws5.append(["—", "", "Nihil — semua baris sudah cocok.", "", "", ""])
    for row in ws5.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
        row[1].number_format = "DD-MMM-YYYY"
        row[4].number_format = MONEY
    for i, w in enumerate([10, 13, 60, 22, 20, 22], start=1):
        ws5.column_dimensions[get_column_letter(i)].width = w

    wb.save(path_out)



def run_rekonsiliasi(pdf_bytes, excel_bytes, tolerance=100):
    """Versi web: input bytes, output (excel_bytes_io, stats, preview_dict)"""
    import io
    bank, bank_open, bank_end, _, _, bank_name = parse_bank_pdf(pdf_bytes)
    if not bank:
        raise ValueError("PDF terbaca 0 transaksi. Pastikan file adalah rekening koran BNI / Mandiri / BCA / BRI / Mega / OCBC / KB dan tidak ter-password / hasil scan.")
    book, book_open = parse_histori_bank(excel_bytes)
    if not book:
        raise ValueError("Excel terbaca 0 transaksi. Pastikan file adalah export Histori Bank Accurate dan kolomnya sama.")
    book_end = int(round(float(book[-1]["saldo"]))) if book else 0
    book_match, book_unmatched, bank_unmatched = reconcile(bank, book, tolerance=tolerance, bank_name=bank_name)
    out = io.BytesIO()
    export_excel(out, bank, book, book_match, book_unmatched, bank_unmatched,
                 bank_open, bank_end, book_open, book_end, bank_name=bank_name)
    out.seek(0)
    n_exact = sum(1 for v in book_match.values() if v[1] == "EXACT")
    n_group = sum(1 for v in book_match.values() if v[1] == "GROUPED_FEE")
    n_merged = sum(1 for v in book_match.values() if v[1] == "MERGED_FEE")
    n_merged_admin = sum(1 for v in book_match.values() if v[1] == "MERGED_FEE_ADMIN")
    n_split = sum(1 for v in book_match.values() if v[1].startswith("SPLIT_"))
    n_near = sum(1 for v in book_match.values() if v[1].startswith("NEAR_MISS"))
    stats = {
        "bank_name": bank_name,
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
        "n_merged": n_merged,
        "n_merged_admin": n_merged_admin,
        "n_split": n_split,
        "n_near": n_near,
    }
    preview = {
        "bank_name": bank_name,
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

st.set_page_config(page_title="Rekonsiliasi Bank Otomatis", layout="wide")
st.markdown(
    '<p style="font-size:12px; color:#888888; margin-bottom:0; margin-top:0;">'
    'Hosted on <a href="https://github.com/wildan-hidayatullah/bank-reconciliation" '
    'target="_blank" style="color:#888888; text-decoration:underline;">'
    'https://github.com/wildan-hidayatullah/bank-reconciliation</a></p>',
    unsafe_allow_html=True,
)
st.title("REKONSILIASI BANK OTOMATIS")
st.caption("Upload Rekening Koran (PDF) - BNI / Mandiri / BCA / BRI / Mega / OCBC / KB, terdeteksi otomatis - dan Histori Bank Accurate (Excel), lalu download hasil rekonsiliasinya.")

col1, col2 = st.columns(2)
with col1:
    pdf_file = st.file_uploader("1. Rekening Koran (PDF)", type=["pdf"])
with col2:
    excel_file = st.file_uploader("2. Histori Bank Accurate (Excel)", type=["xlsx", "xls"])

tolerance = st.number_input("Toleransi Selisih Kecil (Rp)", min_value=0, max_value=1000, value=100, step=10,
                            help="Selisih kecil akibat pembulatan / salah input sen. Default 100.")

if st.button("Proses Rekonsiliasi", type="primary", disabled=(pdf_file is None or excel_file is None)):
    with st.spinner("Memproses..."):
        try:
            out, stats, preview = run_rekonsiliasi(pdf_file.getvalue(), excel_file.getvalue(), tolerance=int(tolerance))
        except Exception as e:
            st.error(f"Gagal memproses: {e}")
            st.info("Cek format file: PDF harus rekening koran BNI / Mandiri / BCA / BRI / Mega / OCBC / KB, Excel harus export Histori Bank Accurate dengan kolom yang sama.")
            st.stop()

    st.success(f"Selesai! Bank terdeteksi: {stats.get('bank_name', '-')}")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris Buku Cocok", f"{stats['matched_book']} / {stats['book_rows']}")
    # Transfer KB Sudah Termasuk Fee hanya muncul kalau banknya KB.
    # Di bank lain, kolom kedua jadi Biaya Admin Gabungan (1 BIAYA ADMIN BANK = banyak biaya di koran).
    if stats.get('bank_name') == "KB":
        c2.metric("Transfer KB Sudah Termasuk Fee", stats.get('n_merged', 0))
    else:
        c2.metric("Biaya Admin Gabungan", stats['n_group'])
    c3.metric("Belum Cocok - Buku", stats['unmatched_book'])
    c4.metric("Belum Cocok - Koran", stats['unmatched_bank'])

    st.subheader("Ringkasan")
    _ringkasan = {
        "Saldo Awal Bank": f"Rp {stats['bank_open']:,.0f}",
        "Saldo Awal Buku": f"Rp {stats['book_open']:,.0f}",
        "Saldo Akhir Bank": f"Rp {stats['bank_end']:,.0f}",
        "Saldo Akhir Buku": f"Rp {stats['book_end']:,.0f}",
        "Selisih Saldo Akhir (Bank - Buku)": f"Rp {stats['bank_end'] - stats['book_end']:,.0f}",
        "Cocok Persis": stats['n_exact'],
        "Biaya Admin Gabungan": stats['n_group'],
        "Jurnal Gabungan": stats['n_split'],
        "Selisih Kecil": stats['n_near'],
    }
    # Transfer KB hanya ditampilkan kalau banknya KB, supaya di BRI / BNI / Mandiri / BCA / Mega / OCBC tidak muncul angka 0 yang membingungkan.
    if stats.get('bank_name') == "KB":
        _ringkasan["Transfer KB Sudah Termasuk Fee"] = stats.get('n_merged', 0)
        _ringkasan["Biaya Admin KB Sudah Termasuk"] = stats.get('n_merged_admin', 0)
    st.write(_ringkasan)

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
        file_name="Hasil_Rekonsiliasi_Bank_Otomatis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.divider()
st.markdown("""
**Cara pakai:** Upload 2 file di atas, klik Proses, lalu download hasilnya.
**Bank:** BNI / Mandiri / BCA / BRI / Mega / OCBC / KB terdeteksi otomatis dari isi PDF.\n**Cara kerja:** 1. Transfer KB yang fee-nya sudah termasuk di nominalnya dipasangkan dulu ke pokok + biaya adminnya. 2. Biaya admin bank yang dicatat gabungan per tanggal dipasangkan ke biaya-biaya di koran. 3. Baris yang nominal dan tanggalnya sama persis dipasangkan. 4. Satu jurnal buku yang dibayar lewat banyak transfer koran dipasangkan. 5. Sisanya yang selisihnya kecil (≤ toleransi, biasanya pembulatan) tetap dipasangkan dan ditandai sebagai Selisih Kecil.
**Catatan:** File tidak disimpan di server. Hanya diproses di memori selama sesi berjalan.

Hosted on Github by Wildan Hidayatullah
""")
