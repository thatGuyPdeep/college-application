"""Build human-readable, categorized Google Sheets packs from wide ledgers."""

from __future__ import annotations

import csv
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SRC = Path("data/google_sheets_import")
OUT = Path("data/google_sheets_import")

CATEGORIES = {
    "applicants.csv": {
        "folder": "00_Sample_Applicants",
        "title": "Sample Applicants",
        "category": "Sample / Demo",
    },
    "class3_class4_ledger.csv": {
        "folder": "01_Class3_Class4_Staff",
        "title": "Class III & Class IV Staff",
        "category": "Non-Teaching Staff",
    },
    "commerce_faculty_ledger.csv": {
        "folder": "02_Commerce_Faculty",
        "title": "Commerce Faculty",
        "category": "Faculty",
    },
    "computer_science_faculty_ledger.csv": {
        "folder": "03_Computer_Science_Faculty",
        "title": "Computer Science Faculty",
        "category": "Faculty",
    },
    "hindi_english_faculty_ledger.csv": {
        "folder": "04_Hindi_English_Faculty",
        "title": "Hindi & English Faculty",
        "category": "Faculty",
    },
    "librarian_ledger.csv": {
        "folder": "05_Librarian",
        "title": "Librarian",
        "category": "Library",
    },
    "life_science_faculty_ledger.csv": {
        "folder": "06_Life_Science_Faculty",
        "title": "Life Science Faculty",
        "category": "Faculty",
    },
    "social_science_faculty_ledger.csv": {
        "folder": "07_Social_Science_Faculty",
        "title": "Social Science Faculty",
        "category": "Faculty",
    },
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
SUBTITLE_FONT = Font(bold=True, color="2E86AB", name="Calibri", size=12)
TITLE_FONT = Font(bold=True, color="1F4E79", name="Calibri", size=16)
NORMAL_FONT = Font(name="Calibri", size=11)
ALT_FILL = PatternFill("solid", fgColor="F5F8FA")
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(
    left=Side(style="thin", color="D0D7DE"),
    right=Side(style="thin", color="D0D7DE"),
    top=Side(style="thin", color="D0D7DE"),
    bottom=Side(style="thin", color="D0D7DE"),
)

OVERVIEW_HEADERS = [
    "SL No",
    "Name",
    "Father's Name",
    "Category / Caste",
    "Date of Birth",
    "Age",
    "Subject / Post Area",
    "Phone",
    "Address",
    "Education Summary",
    "Highest Qualification",
    "Technical / Other Qualifications",
    "Experience",
    "Source File",
]


# Excel/XML forbids most C0 control chars (except tab/LF/CR).
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


def clean(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    text = _ILLEGAL_XML_RE.sub("", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def read_csv(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        return [{k: clean(v) for k, v in row.items()} for row in csv.DictReader(f)]


def find_age_col(row: dict[str, str]) -> str | None:
    for key in row:
        if key.startswith("AGE ON"):
            return key
    return None


def collect_education(row: dict[str, str]) -> list[dict[str, str]]:
    entries: list[dict[str, str]] = []
    nums: set[int] = set()
    for key in row:
        match = re.match(r"Edu (\d+) CLASS$", key)
        if match:
            nums.add(int(match.group(1)))
        match = re.match(r"Education (\d+) Class$", key)
        if match:
            nums.add(int(match.group(1)))
    for n in sorted(nums):
        if f"Edu {n} CLASS" in row:
            klass = row.get(f"Edu {n} CLASS", "")
            board = row.get(f"Edu {n} BOARD/UNIV", "")
            pct = row.get(f"Edu {n} %", "")
            gr = row.get(f"Edu {n} Gr %", "")
        else:
            klass = row.get(f"Education {n} Class", "")
            board = row.get(f"Education {n} Board", "")
            pct = row.get(f"Education {n} Percentage", "")
            gr = ""
        if not any([klass, board, pct, gr]):
            continue
        entries.append(
            {
                "level": klass,
                "board": board,
                "percentage": pct,
                "grade_pct": gr,
            }
        )
    return entries


def collect_tech(row: dict[str, str]) -> list[dict[str, str]]:
    entries: list[dict[str, str]] = []
    nums: set[int] = set()
    for key in row:
        match = re.match(r"Tech (\d+) TYP$", key)
        if match:
            nums.add(int(match.group(1)))
        match = re.match(r"Technical Qualification (\d+) Type$", key)
        if match:
            nums.add(int(match.group(1)))
    if "Tech TYP" in row and any(
        row.get(k) for k in ("Tech TYP", "Tech COMP", "Tech BOARD/UNIV", "Tech OTHER")
    ):
        entries.append(
            {
                "type": row.get("Tech TYP", ""),
                "comp": row.get("Tech COMP", ""),
                "board": row.get("Tech BOARD/UNIV", ""),
                "other": row.get("Tech OTHER", ""),
            }
        )
    for n in sorted(nums):
        if f"Tech {n} TYP" in row:
            typ = row.get(f"Tech {n} TYP", "")
            comp = row.get(f"Tech {n} COMP", "")
            board = row.get(f"Tech {n} BOARD/UNIV", "")
            other = row.get(f"Tech {n} OTHER", "")
        else:
            typ = row.get(f"Technical Qualification {n} Type", "")
            board = row.get(f"Technical Qualification {n} Board", "")
            comp = row.get(f"Technical Qualification {n} Projects", "")
            other = row.get(f"Technical Qualification {n} Publications", "")
        if not any([typ, comp, board, other]):
            continue
        entries.append({"type": typ, "comp": comp, "board": board, "other": other})
    return entries


def format_education_summary(entries: list[dict[str, str]]) -> str:
    lines: list[str] = []
    for entry in entries:
        parts = [entry["level"]] if entry["level"] else []
        if entry["board"]:
            parts.append(entry["board"])
        score = entry["percentage"] or entry["grade_pct"]
        if score:
            parts.append(f"{score}%")
        if parts:
            lines.append(" · ".join(parts))
    return "\n".join(lines)


def format_tech_summary(entries: list[dict[str, str]]) -> str:
    lines: list[str] = []
    for entry in entries:
        head = entry["type"] or "Qualification"
        bits = [b for b in (entry["comp"], entry["board"], entry["other"]) if b]
        detail = " — ".join(bits) if bits else ""
        if len(detail) > 220:
            detail = detail[:217] + "..."
        lines.append(f"{head}: {detail}" if detail else head)
    return "\n".join(lines)


def extract_subject_from_source(source: str) -> str:
    match = re.search(r"\[([^\]]+)\]\s*\[([^\]]+)\]", source)
    if match:
        return match.group(2)
    match = re.search(r"\[([^\]]+)\]", source)
    if match:
        return match.group(1)
    return ""


def style_header_row(ws, row: int, col_count: int) -> None:
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN


def style_data_row(ws, row: int, col_count: int, alt: bool) -> None:
    fill = ALT_FILL if alt else None
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = NORMAL_FONT
        cell.alignment = WRAP
        cell.border = THIN
        if fill:
            cell.fill = fill


def autosize(ws, widths: dict[int, int], max_width: int = 55) -> None:
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(width, max_width)


def write_title_block(ws, title: str, subtitle: str, col_span: int) -> int:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=col_span)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=col_span)
    cell1 = ws.cell(row=1, column=1, value=title)
    cell1.font = TITLE_FONT
    cell1.alignment = Alignment(vertical="center")
    cell2 = ws.cell(row=2, column=1, value=subtitle)
    cell2.font = SUBTITLE_FONT
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20
    return 4


def overview_row_values(idx: int, row: dict[str, str]) -> list[str]:
    age_col = find_age_col(row)
    source = row.get("SOURCE FILE") or row.get("Source PDF") or ""
    edu = collect_education(row)
    tech = collect_tech(row)
    return [
        row.get("SL NO") or str(idx + 1),
        row.get("NAME") or row.get("Applicant Name") or "",
        row.get("FATHERS NAME") or row.get("Father's Name") or "",
        row.get("CASTE") or row.get("Caste") or "",
        row.get("DATE OF BIRTH") or row.get("Date of Birth") or "",
        row.get(age_col, "") if age_col else "",
        extract_subject_from_source(source),
        row.get("Phone/Mobile No.") or row.get("Phone Number") or "",
        row.get("ADDRESS") or row.get("Address") or "",
        format_education_summary(edu),
        edu[0]["level"] if edu else "",
        format_tech_summary(tech),
        row.get("EXPERIENCE") or "",
        source,
    ]


def build_workbook(meta: dict, rows: list[dict[str, str]]) -> Workbook:
    wb = Workbook()

    ws_help = wb.active
    ws_help.title = "How to use"
    help_lines = [
        ("How to import into Google Sheets", TITLE_FONT),
        ("", NORMAL_FONT),
        (
            "1. Open Google Drive → New → File upload → select this .xlsx file",
            NORMAL_FONT,
        ),
        (
            "2. Or in Google Sheets: File → Import → Upload → this file → Replace spreadsheet",
            NORMAL_FONT,
        ),
        ("3. Use the tabs at the bottom:", NORMAL_FONT),
        ("    • Overview — one row per applicant (best for screening)", NORMAL_FONT),
        (
            "    • Education — one row per degree/exam (best for filtering by qualification)",
            NORMAL_FONT,
        ),
        (
            "    • Technical & Other — certifications, skills, awards",
            NORMAL_FONT,
        ),
        ("", NORMAL_FONT),
        ("Tips", SUBTITLE_FONT),
        (
            "• Click column headers to filter (Name, Subject, Caste, Highest Qualification).",
            NORMAL_FONT,
        ),
        ("• Freeze is already set — scroll while keeping headers visible.", NORMAL_FONT),
        (
            "• Education Summary and Technical columns wrap text for readability.",
            NORMAL_FONT,
        ),
        ("", NORMAL_FONT),
        (f"Position group: {meta['title']}", SUBTITLE_FONT),
        (f"Category: {meta['category']}", NORMAL_FONT),
        (f"Applicants in this file: {len(rows)}", NORMAL_FONT),
    ]
    for i, (text, font) in enumerate(help_lines, 1):
        cell = ws_help.cell(row=i, column=1, value=text)
        cell.font = font
        cell.alignment = WRAP
    ws_help.column_dimensions["A"].width = 100

    ws = wb.create_sheet("Overview")
    header_row = write_title_block(
        ws,
        meta["title"],
        (
            f"Category: {meta['category']}  |  {len(rows)} applicants  |  "
            "Human-readable overview"
        ),
        len(OVERVIEW_HEADERS),
    )
    for i, header in enumerate(OVERVIEW_HEADERS, 1):
        ws.cell(row=header_row, column=i, value=header)
    style_header_row(ws, header_row, len(OVERVIEW_HEADERS))
    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(len(OVERVIEW_HEADERS))}"
        f"{header_row + max(len(rows), 1)}"
    )

    edu_detail_rows: list[list[str]] = []
    tech_detail_rows: list[list[str]] = []

    for idx, row in enumerate(rows):
        values = overview_row_values(idx, row)
        excel_row = header_row + 1 + idx
        for col, value in enumerate(values, 1):
            ws.cell(row=excel_row, column=col, value=value)
        style_data_row(ws, excel_row, len(OVERVIEW_HEADERS), idx % 2 == 1)
        edu_summary = values[9]
        tech_summary = values[11]
        ws.row_dimensions[excel_row].height = max(
            45,
            18 + 12 * max(edu_summary.count("\n"), tech_summary.count("\n"), 1),
        )

        sl = values[0]
        name = values[1]
        subject = values[6]
        source = values[13]
        for entry in collect_education(row):
            edu_detail_rows.append(
                [
                    sl,
                    name,
                    subject,
                    entry["level"],
                    entry["board"],
                    entry["percentage"],
                    entry["grade_pct"],
                    source,
                ]
            )
        for entry in collect_tech(row):
            tech_detail_rows.append(
                [
                    sl,
                    name,
                    subject,
                    entry["type"],
                    entry["comp"],
                    entry["board"],
                    entry["other"],
                    source,
                ]
            )

    autosize(
        ws,
        {
            1: 8,
            2: 24,
            3: 22,
            4: 14,
            5: 14,
            6: 8,
            7: 18,
            8: 16,
            9: 40,
            10: 42,
            11: 18,
            12: 42,
            13: 40,
            14: 35,
        },
    )

    ws_edu = wb.create_sheet("Education")
    edu_headers = [
        "SL No",
        "Name",
        "Subject / Post Area",
        "Qualification",
        "Board / University",
        "Percentage",
        "Grade %",
        "Source File",
    ]
    edu_header_row = write_title_block(
        ws_edu,
        f"{meta['title']} — Education Details",
        "One row per educational qualification (easy to filter & sort)",
        len(edu_headers),
    )
    for i, header in enumerate(edu_headers, 1):
        ws_edu.cell(row=edu_header_row, column=i, value=header)
    style_header_row(ws_edu, edu_header_row, len(edu_headers))
    ws_edu.freeze_panes = f"A{edu_header_row + 1}"
    if edu_detail_rows:
        ws_edu.auto_filter.ref = (
            f"A{edu_header_row}:{get_column_letter(len(edu_headers))}"
            f"{edu_header_row + len(edu_detail_rows)}"
        )
    for i, vals in enumerate(edu_detail_rows):
        excel_row = edu_header_row + 1 + i
        for col, value in enumerate(vals, 1):
            ws_edu.cell(row=excel_row, column=col, value=value)
        style_data_row(ws_edu, excel_row, len(edu_headers), i % 2 == 1)
    autosize(ws_edu, {1: 8, 2: 24, 3: 18, 4: 22, 5: 28, 6: 12, 7: 12, 8: 40})

    ws_tech = wb.create_sheet("Technical & Other")
    tech_headers = [
        "SL No",
        "Name",
        "Subject / Post Area",
        "Type",
        "Course / Component",
        "Board / University",
        "Details",
        "Source File",
    ]
    tech_header_row = write_title_block(
        ws_tech,
        f"{meta['title']} — Technical & Other Qualifications",
        "Certifications, skills, awards, and other technical details",
        len(tech_headers),
    )
    for i, header in enumerate(tech_headers, 1):
        ws_tech.cell(row=tech_header_row, column=i, value=header)
    style_header_row(ws_tech, tech_header_row, len(tech_headers))
    ws_tech.freeze_panes = f"A{tech_header_row + 1}"
    if tech_detail_rows:
        ws_tech.auto_filter.ref = (
            f"A{tech_header_row}:{get_column_letter(len(tech_headers))}"
            f"{tech_header_row + len(tech_detail_rows)}"
        )
    for i, vals in enumerate(tech_detail_rows):
        excel_row = tech_header_row + 1 + i
        for col, value in enumerate(vals, 1):
            ws_tech.cell(row=excel_row, column=col, value=value)
        style_data_row(ws_tech, excel_row, len(tech_headers), i % 2 == 1)
        ws_tech.row_dimensions[excel_row].height = 36
    autosize(
        ws_tech,
        {1: 8, 2: 24, 3: 18, 4: 18, 5: 24, 6: 22, 7: 50, 8: 40},
        max_width=60,
    )

    return wb


def build_master_index(summaries: list[dict]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "All Categories"
    headers = [
        "Category Folder",
        "Position / Group",
        "Broad Category",
        "Applicants",
        "Workbook File",
        "What is inside",
    ]
    header_row = write_title_block(
        ws,
        "College Applicants — Google Sheets Pack",
        "Start here. Open each category workbook, or upload this index first.",
        len(headers),
    )
    for i, header in enumerate(headers, 1):
        ws.cell(row=header_row, column=i, value=header)
    style_header_row(ws, header_row, len(headers))
    ws.freeze_panes = f"A{header_row + 1}"
    for i, summary in enumerate(summaries):
        excel_row = header_row + 1 + i
        values = [
            summary["folder"],
            summary["title"],
            summary["category"],
            summary["count"],
            summary["workbook"],
            "Overview + Education + Technical & Other tabs",
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row=excel_row, column=col, value=value)
        style_data_row(ws, excel_row, len(headers), i % 2 == 1)
    autosize(ws, {1: 28, 2: 28, 3: 18, 4: 12, 5: 42, 6: 45})

    ws2 = wb.create_sheet("Import Guide")
    guide = [
        "Import guide for Google Sheets",
        "",
        "Recommended workflow",
        "1. Upload the whole google_sheets_import folder to Google Drive.",
        "2. Open 00_Master_Index.xlsx first to see all categories.",
        "3. Open each numbered category folder and import the .xlsx workbook.",
        "4. Each workbook has 4 tabs: How to use, Overview, Education, Technical & Other.",
        "",
        "Why Excel instead of raw CSV?",
        "• Raw ledgers had 100–250 sparse columns (Edu 1…Edu 50) — hard to read.",
        "• These workbooks collapse education/tech into readable summaries.",
        "• Detail tabs keep full data in a tidy one-row-per-item layout.",
        "• Formatting (headers, filters, freeze panes) survives Google Sheets import.",
    ]
    for i, line in enumerate(guide, 1):
        cell = ws2.cell(row=i, column=1, value=line)
        if i == 1:
            cell.font = TITLE_FONT
        elif line in ("Recommended workflow", "Why Excel instead of raw CSV?"):
            cell.font = SUBTITLE_FONT
        else:
            cell.font = NORMAL_FONT
        cell.alignment = WRAP
    ws2.column_dimensions["A"].width = 95
    return wb


def safe_filename(title: str) -> str:
    return re.sub(r"[^\w\s&-]", "", title).strip().replace(" ", "_")


def write_overview_csv(path: Path, rows: list[dict[str, str]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(OVERVIEW_HEADERS)
        for idx, row in enumerate(rows):
            writer.writerow(overview_row_values(idx, row))


def main() -> None:
    summaries: list[dict] = []
    for csv_name, meta in CATEGORIES.items():
        src = SRC / csv_name
        if not src.exists():
            print(f"SKIP missing: {csv_name}")
            continue
        rows = read_csv(src)
        folder = OUT / meta["folder"]
        folder.mkdir(parents=True, exist_ok=True)

        workbook_name = f"{safe_filename(meta['title'])}_Readable.xlsx"
        out_path = folder / workbook_name
        build_workbook(meta, rows).save(out_path)

        overview_csv = folder / f"{safe_filename(meta['title'])}_Overview.csv"
        write_overview_csv(overview_csv, rows)

        summaries.append(
            {
                "folder": meta["folder"],
                "title": meta["title"],
                "category": meta["category"],
                "count": len(rows),
                "workbook": f"{meta['folder']}/{workbook_name}",
            }
        )
        print(f"OK {meta['folder']}: {len(rows)} applicants -> {out_path.name}")
        src.unlink()

    master_path = OUT / "00_Master_Index.xlsx"
    build_master_index(summaries).save(master_path)
    print(f"Master index: {master_path}")
    print("Done.")


if __name__ == "__main__":
    main()
