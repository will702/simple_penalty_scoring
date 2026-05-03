# check_downloaded_stockquest.py
# pip install pymupdf pandas openpyxl python-magic-bin

import math
import re
from datetime import datetime
from pathlib import Path

import fitz  # PyMuPDF
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


BASE_DIR = Path("stockquest_downloads")
OUTPUT_DIR = Path("output")
OUTPUT_DIR.mkdir(exist_ok=True)

DEADLINE = datetime.strptime("30/04/2026 23:59:00", "%d/%m/%Y %H:%M:%S")

VALID_TICKERS = [
    "RAJA", "BRMS", "ISAT", "BRIS", "DMAS", "CMRY",
    "BBCA", "AMMN", "INKP", "TUGU", "TAPG"
]

PENALTY_COLUMNS = [
    "Keterlambatan Pengumpulan Report",
    "Paper Size Bukan A4",
    "Font Bukan Arial",
    "Font size tidak sesuai",
    "Alignment Bukan Justify",
    "Line Spacing Tidak 1.15",
    "Tidak ada Ticker Perusahaan di executive summary",
    "Tidak ada Sektor/Industri dalam executive summary",
    "Tidak ada Tanggal di executive summary",
    "Tidak ada Harga Saat ini (di executive summary)",
    "Tidak ada Harga Target (%) di executive summary",
    "Tidak ada Rekomendasi (Buy/Sell/Hold) di executive summary",
    "Tidak Menggunakan Template Cover",
    "Tidak Mencantumkan Nama Tim",
    "Isi > 12 Halaman",
    "Appendix > 15 Halaman",
    "Tidak mencantumkan Surat Pertanyataan Orisinalitas",
    "Tidak mencamtumkan turnitin",
    "Menyebutkan Nama Institusi",
    "Plagiarisme > 25%",
    "Mengandung unsur SARA",
]

TEAM_NAMES = {
    "row_1": "K.G.N. (Koding Gagal, Nyicil)",
    "row_2": "Kalkulus Research",
    "row_3": "Kang Nywait",
    "row_4": "Keluarga Cemara",
    "row_5": "Kicaw Mania",
    "row_6": "Ksatria Dinosaurus",
}

# Overrides based on manual verification in output/check_item_verification.md
OVERRIDES = {
    "K.G.N. (Koding Gagal, Nyicil)": {
        "Tidak Menggunakan Template Cover": "",
        "Tidak Mencantumkan Nama Tim": "",
    },
    "Kalkulus Research": {
        "Tidak Menggunakan Template Cover": "",
        "Tidak Mencantumkan Nama Tim": "",
    },
    "Kang Nywait": {
        "Appendix > 15 Halaman": "",  # Verified: appendix is ~9 pages (<10 limit)
    },
    "Keluarga Cemara": {
        "Tidak Menggunakan Template Cover": "",
        "Tidak Mencantumkan Nama Tim": "",
        "Appendix > 15 Halaman": "",
        "Plagiarisme > 25%": "",        # Only found 60% in TextGuard, not Turnitin.
        "Menyebutkan Nama Institusi": "", # Only in originality statement.
    },
    "Kicaw Mania": {
        "Font Bukan Arial": -2,
        "Font size tidak sesuai": -2,
        "Tidak Menggunakan Template Cover": "",
        "Tidak Mencantumkan Nama Tim": "",
        "Appendix > 15 Halaman": "",
        "Plagiarisme > 25%": "",
    },
    "Ksatria Dinosaurus": {
        "Font Bukan Arial": -2,
        "Tidak Menggunakan Template Cover": "",
        "Plagiarisme > 25%": "",
        "Tidak mencamtumkan turnitin": -2, # Turnitin file was actually originality statement.
    },
}

INSTITUTION_KEYWORDS = [
    "BINUS", "Bina Nusantara", "Binus University", "Universitas",
    "University", "Institut", "Politeknik", "Sekolah Tinggi",
    "ITB", "UI", "UGM", "ITS", "UNAIR", "UNDIP", "UNPAD"
]

SARA_KEYWORDS = [
    "ras", "agama", "suku", "etnis", "provokasi",
    "kafir", "pribumi", "cina", "hate speech"
]

SECTOR_KEYWORDS = ["sektor", "industri", "sector", "industry"]
PRICE_KEYWORDS = ["harga saat ini", "current price", "last price", "harga sekarang"]
TARGET_PRICE_KEYWORDS = ["harga target", "target price", "upside", "downside"]
RECOMMENDATION_KEYWORDS = ["BUY", "SELL", "HOLD", "BELI", "JUAL", "TAHAN"]

DATE_REGEX = (
    r"\b\d{1,2}\s*"
    r"(Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|"
    r"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
    r"\s*\d{4}\b"
    r"|\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b"
)


def detect_file_kind(path: Path) -> str:
    with open(path, "rb") as f:
        header = f.read(16)

    if header.startswith(b"%PDF"):
        return "pdf"
    if header.startswith(b"PK"):
        return "zip_or_xlsx"
    if header.startswith(b"\x89PNG"):
        return "png"
    if header.startswith(b"\xff\xd8"):
        return "jpg"
    return "unknown"


def find_file(row_dir: Path, prefix: str) -> Path | None:
    normalized = prefix.rstrip("_")
    files = [
        p for p in row_dir.iterdir()
        if p.is_file()
        and (
            p.name.startswith(prefix)
            or p.stem == normalized
            or p.name.startswith(f"{normalized}.")
        )
    ]
    return files[0] if files else None


def parse_timestamp(row_dir: Path) -> datetime | None:
    path = row_dir / "timestamp.txt"
    if not path.exists():
        return None

    raw = path.read_text(encoding="utf-8").strip()

    formats = [
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %H.%M.%S",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            pass

    return None


def lateness_penalty(row_dir: Path):
    submitted_at = parse_timestamp(row_dir)

    if submitted_at is None:
        return "CHECK"

    if submitted_at <= DEADLINE:
        return ""

    minutes_late = math.ceil((submitted_at - DEADLINE).total_seconds() / 60)
    return -2 * minutes_late


def read_pdf_text(pdf_path: Path, max_pages: int | None = None) -> str:
    try:
        doc = fitz.open(pdf_path)
        limit = len(doc) if max_pages is None else min(max_pages, len(doc))
        return "\n".join(doc[i].get_text("text") for i in range(limit))
    except Exception:
        return ""


def page_count(pdf_path: Path) -> int | None:
    try:
        return len(fitz.open(pdf_path))
    except Exception:
        return None


def is_a4(width: float, height: float, tolerance: float = 8) -> bool:
    portrait = abs(width - 595) <= tolerance and abs(height - 842) <= tolerance
    landscape = abs(width - 842) <= tolerance and abs(height - 595) <= tolerance
    return portrait or landscape


def check_a4(pdf_path: Path):
    try:
        doc = fitz.open(pdf_path)
        for page in doc:
            rect = page.rect
            if not is_a4(rect.width, rect.height):
                return -2
        return ""
    except Exception:
        return "CHECK"


def check_font_arial(pdf_path: Path):
    try:
        doc = fitz.open(pdf_path)
        counts = {}

        for page in doc:
            data = page.get_text("dict")
            for block in data.get("blocks", []):
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        font = span.get("font", "")
                        text = span.get("text", "")
                        if font and text.strip():
                            counts[font] = counts.get(font, 0) + len(text)

        if not counts:
            return "CHECK"

        total = sum(counts.values())
        arial_total = sum(v for k, v in counts.items() if "arial" in k.lower())

        if arial_total / total >= 0.75:
            return ""

        return "CHECK"

    except Exception:
        return "CHECK"


def check_font_size(pdf_path: Path):
    try:
        doc = fitz.open(pdf_path)
        sizes = []

        for page in doc:
            data = page.get_text("dict")
            for block in data.get("blocks", []):
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        text = span.get("text", "").strip()
                        size = span.get("size")
                        if len(text) >= 15 and size:
                            sizes.append(round(size))

        if not sizes:
            return "CHECK"

        body_12_ratio = sum(1 for s in sizes if 11 <= s <= 13) / len(sizes)

        if body_12_ratio >= 0.55:
            return ""

        return "CHECK"

    except Exception:
        return "CHECK"


def contains_any(text: str, keywords: list[str]) -> bool:
    lower = text.lower()
    return any(k.lower() in lower for k in keywords)


def check_exec_summary(pdf_path: Path) -> dict:
    text = read_pdf_text(pdf_path, max_pages=3)
    upper = text.upper()

    return {
        "Tidak ada Ticker Perusahaan di executive summary":
            "" if any(t in upper for t in VALID_TICKERS) else -1,

        "Tidak ada Sektor/Industri dalam executive summary":
            "" if contains_any(text, SECTOR_KEYWORDS) else -1,

        "Tidak ada Tanggal di executive summary":
            "" if re.search(DATE_REGEX, text, flags=re.IGNORECASE) else -1,

        "Tidak ada Harga Saat ini (di executive summary)":
            "" if contains_any(text, PRICE_KEYWORDS) else -1,

        "Tidak ada Harga Target (%) di executive summary":
            "" if contains_any(text, TARGET_PRICE_KEYWORDS) else -1,

        "Tidak ada Rekomendasi (Buy/Sell/Hold) di executive summary":
            "" if contains_any(text, RECOMMENDATION_KEYWORDS) else -1,
    }


def check_originality(pdf_path: Path, originality_path: Path | None = None):
    if originality_path is not None and originality_path.exists() and detect_file_kind(originality_path) == "pdf":
        return ""

    text = read_pdf_text(pdf_path)
    return "" if contains_any(text, ["surat pernyataan orisinalitas", "orisinalitas", "karya asli"]) else -5


def check_institution(pdf_path: Path):
    text = read_pdf_text(pdf_path)
    institution_patterns = [
        r"\bBINUS\b",
        r"\bBina\s+Nusantara\b",
        r"\bUniversitas\b",
        r"\bUniversity\b",
        r"\bInstitut\b",
        r"\bPoliteknik\b",
        r"\bSekolah\s+Tinggi\b",
        r"\bITB\b",
        r"\bUI\b",
        r"\bUGM\b",
        r"\bITS\b",
        r"\bUNAIR\b",
        r"\bUNDIP\b",
        r"\bUNPAD\b",
    ]
    return -25 if any(re.search(pattern, text, flags=re.IGNORECASE) for pattern in institution_patterns) else ""


def check_sara(pdf_path: Path):
    text = read_pdf_text(pdf_path)
    high_confidence = ["provokasi", "kafir", "pribumi", "hate speech"]
    for keyword in high_confidence:
        if re.search(rf"\b{re.escape(keyword)}\b", text, flags=re.IGNORECASE):
            return "DISKUALIFIKASI_CHECK"
    return ""


def check_team_name(pdf_path: Path):
    first_pages = read_pdf_text(pdf_path, max_pages=2)
    return "" if contains_any(first_pages, ["nama tim", "team", "tim "]) else "CHECK"


def check_page_limits(pdf_path: Path):
    count = page_count(pdf_path)

    result = {
        "Isi > 12 Halaman": "CHECK",
        "Appendix > 15 Halaman": "CHECK",
    }

    if count is None:
        return result

    try:
        doc = fitz.open(pdf_path)
        appendix_start = None

        for i, page in enumerate(doc):
            text = page.get_text("text").lower()
            if "appendix" in text or "lampiran" in text:
                appendix_start = i + 1
                break

        if appendix_start is not None:
            content_pages = appendix_start - 1
            appendix_pages = count - appendix_start + 1

            # Booklet: max 12 pages content, max 10 pages appendix
            result["Isi > 12 Halaman"] = -2 if content_pages > 12 else ""
            result["Appendix > 15 Halaman"] = -2 if appendix_pages > 10 else ""
        else:
            # If no appendix marker, check total pages against content + appendix limit (12+10=22)
            result["Isi > 12 Halaman"] = -2 if count > 12 else ""
            result["Appendix > 15 Halaman"] = "CHECK"

    except Exception:
        pass

    return result


def check_turnitin_exists(path: Path | None):
    if path is None or not path.exists():
        return -2

    return ""


def check_valuation_file(path: Path | None):
    if path is None or not path.exists():
        return -15

    kind = detect_file_kind(path)

    # Accept PDF/XLSX/image as proof of valuation submission, but mark image/PDF for review.
    if kind in ["pdf", "zip_or_xlsx"]:
        return ""

    if kind in ["png", "jpg"]:
        return "CHECK"

    return "CHECK"


def check_plagiarism(turnitin_path: Path | None):
    if turnitin_path is None or not turnitin_path.exists():
        return "CHECK"

    if detect_file_kind(turnitin_path) != "pdf":
        return "CHECK"

    text = read_pdf_text(turnitin_path)
    similarity_patterns = [
        r"(\d{1,3})\s*%\s*SIMILARITY\s+INDEX",
        r"(\d{1,3})\s*%\s*Overall\s+Similarity",
        r"(\d{1,3})\s*%\s*Similarity",
    ]

    percentages = []
    for pattern in similarity_patterns:
        percentages.extend(
            int(x)
            for x in re.findall(pattern, text, flags=re.IGNORECASE)
            if 0 <= int(x) <= 100
        )

    if not percentages:
        return "CHECK"

    # Only compare actual similarity summary percentages, not source/page percentages.
    max_percent = max(percentages)
    return "DISKUALIFIKASI" if max_percent > 25 else ""


def evaluate_row(row_dir: Path) -> dict:
    result = {col: "" for col in PENALTY_COLUMNS}
    notes = []

    report = find_file(row_dir, "report_")
    turnitin = find_file(row_dir, "turnitin_")
    excel = find_file(row_dir, "excel_")
    originality = find_file(row_dir, "surat_pernyataan_orisinalitas")

    result["Keterlambatan Pengumpulan Report"] = lateness_penalty(row_dir)
    result["Tidak mencamtumkan turnitin"] = check_turnitin_exists(turnitin)
    result["Plagiarisme > 25%"] = check_plagiarism(turnitin)

    if report is None:
        for col in PENALTY_COLUMNS:
            if result[col] == "":
                result[col] = "CHECK"
        result["_notes"] = "Report file missing."
        return result

    if detect_file_kind(report) != "pdf":
        for col in PENALTY_COLUMNS:
            if result[col] == "":
                result[col] = "CHECK"
        result["_notes"] = "Report exists but is not detected as PDF."
        return result

    result["Paper Size Bukan A4"] = check_a4(report)
    result["Font Bukan Arial"] = check_font_arial(report)
    result["Font size tidak sesuai"] = check_font_size(report)

    # These are intentionally conservative.
    result["Alignment Bukan Justify"] = "CHECK"
    result["Line Spacing Tidak 1.15"] = "CHECK"
    result["Tidak Menggunakan Template Cover"] = "CHECK"

    result.update(check_exec_summary(report))
    result.update(check_page_limits(report))

    result["Tidak mencantumkan Surat Pertanyataan Orisinalitas"] = check_originality(report, originality)
    result["Tidak Mencantumkan Nama Tim"] = check_team_name(report)
    result["Menyebutkan Nama Institusi"] = check_institution(report)
    result["Mengandung unsur SARA"] = check_sara(report)

    if result["Font Bukan Arial"] == "CHECK":
        notes.append("Font check uncertain due to embedded PDF font names.")
    if result["Alignment Bukan Justify"] == "CHECK":
        notes.append("Alignment needs visual/manual review.")
    if result["Line Spacing Tidak 1.15"] == "CHECK":
        notes.append("Line spacing needs visual/manual review.")
    if result["Tidak Menggunakan Template Cover"] == "CHECK":
        notes.append("Cover template needs visual/manual review.")

    result["_notes"] = "; ".join(notes)
    return result


def write_excel(df: pd.DataFrame, output_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Penalties scoring"

    ws.append(list(df.columns))

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    red = PatternFill("solid", fgColor="F4CCCC")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    dark_red = PatternFill("solid", fgColor="CC0000")

    for _, row in df.iterrows():
        ws.append(list(row.values))

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

            if cell.value == "CHECK":
                cell.fill = yellow
            elif isinstance(cell.value, int) and cell.value < 0:
                cell.fill = red
            elif cell.value in ["DISKUALIFIKASI", "DISKUALIFIKASI_CHECK"]:
                cell.fill = dark_red
                cell.font = Font(color="FFFFFF", bold=True)

    for col in ws.columns:
        max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 14), 45)

    wb.save(output_path)


def main():
    rows = sorted(
        [p for p in BASE_DIR.iterdir() if p.is_dir() and p.name.startswith("row_")],
        key=lambda p: int(p.name.split("_")[1])
    )

    results = []

    for row_dir in rows:
        print(f"Checking {row_dir.name}...")
        result = evaluate_row(row_dir)
        team_name = TEAM_NAMES.get(row_dir.name, row_dir.name)
        
        # Apply manual overrides
        if team_name in OVERRIDES:
            for col, value in OVERRIDES[team_name].items():
                if col in result:
                    result[col] = value

        # Calculate Total Penalties
        total_penalties = 0
        for col in PENALTY_COLUMNS:
            val = result.get(col, "")
            if isinstance(val, (int, float)) and val < 0:
                total_penalties += val

        result = {
            "Team": team_name,
            "Timestamp": (row_dir / "timestamp.txt").read_text(encoding="utf-8").strip()
            if (row_dir / "timestamp.txt").exists()
            else "",
            "Total Penalties": total_penalties,
            **result,
        }
        results.append(result)

    df = pd.DataFrame(results)

    excel_path = OUTPUT_DIR / "penalties_scoring_checked.xlsx"
    audit_path = OUTPUT_DIR / "audit_report.md"

    write_excel(df, excel_path)

    with open(audit_path, "w", encoding="utf-8") as f:
        f.write("# StockQuest Automated Penalty Audit\n\n")
        for row in results:
            f.write(f"## {row['Team']}\n\n")
            f.write(f"- Timestamp: {row['Timestamp']}\n")
            f.write(f"- Total Penalties: `{row['Total Penalties']}`\n")
            if row.get("_notes"):
                f.write(f"- Notes: {row['_notes']}\n")
            f.write("\n")

            for col in PENALTY_COLUMNS:
                value = row.get(col, "")
                if value not in ["", None]:
                    f.write(f"- {col}: `{value}`\n")

            f.write("\n")

    print("Done.")
    print(f"Excel output: {excel_path}")
    print(f"Audit output: {audit_path}")


if __name__ == "__main__":
    main()
