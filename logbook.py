"""logbook.py — Hello CGPAR v2: auto Excel log for forwarding letters.

Pure logic, no Streamlit imports, so it can be tested headlessly.
The app (app.py) imports these helpers; the log itself lives in
letters_log.json (one dict per company-letter).

Excel format recreates the user's Forwarding_Letter.xlsx layout:
one sheet per school+semester, columns
  SL | Name | ID | Major | (School — Others sheets only) | Email |
  Company Name | Address | Designation
entries grouped under a date separator row, plus a Total row,
plus a Summary sheet (counts by school / semester / month).
"""

import json
import os
from collections import Counter, OrderedDict
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Font

LOG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "letters_log.json")

# Full school name -> short code used for the sheet name.
SCHOOL_SHORT = {
    "School of Business & Entrepreneurship (SBE)": "SBE",
    "School of Engineering, Technology & Sciences (SETS)": "SETS",
    "School of Environment & Life Sciences (SELS)": "Others",
    "School of Liberal Arts & Social Sciences (SLASS)": "Others",
    "School of Pharmacy & Public Health (SPPH)": "Others",
}

# Short major (as shown in the Excel) -> full major (as printed in the letter).
MAJOR_FULL = {
    "MIS": "Management Information Systems (MIS)",
    "CSE": "Computer Science & Engineering (CSE)",
    "CS": "Computer Science (CS)",
    "EEE": "Electrical & Electronic Engineering (EEE)",
    "Accounting": "Accounting",
    "Finance": "Finance",
    "HRM": "Human Resources Management (HRM)",
    "Marketing": "Marketing",
}


def semester_for_date(d):
    """IUB semesters: Jan-Apr Spring, May-Aug Summer, Sep-Dec Autumn."""
    month = d.month if isinstance(d, (date, datetime)) else int(str(d)[5:7])
    if month <= 4:
        return "Spring"
    if month <= 8:
        return "Summer"
    return "Autumn"


def sheet_name_for(school, d):
    """e.g. 'SBE Autumn 2026', 'SETS Autumn 2026', 'Others Autumn 2026'."""
    short = SCHOOL_SHORT.get(school, "Others")
    sem = semester_for_date(d)
    year = d.year if isinstance(d, (date, datetime)) else int(str(d)[:4])
    return f"{short} {sem} {year}"


def parse_date(value):
    """Accept a date, or 'YYYY-MM-DD' / 'DD.MM.YYYY' string."""
    if isinstance(value, (date, datetime)):
        return value if isinstance(value, date) else value.date()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Unrecognised date: {value!r}")


def next_sl(log, sheet_name):
    """Next serial number for a sheet: existing rows in that sheet + 1."""
    return sum(1 for row in log if row.get("sheet_name") == sheet_name) + 1


def make_entry(*, letter_date, name, student_id, major, school,
               company, address_lines, official="Director",
               start_month=None, designation="Head of HR", gender="Male", log=None):
    """Build one log row (one company = one row). `log` is used for the SL."""
    d = parse_date(letter_date)
    sheet = sheet_name_for(school, d)
    short_major = major.strip()
    return {
        "letter_date": d.isoformat(),
        "sl": next_sl(log or [], sheet),
        "name": name.strip(),
        "student_id": str(student_id).strip(),
        "major": short_major,
        "major_full": MAJOR_FULL.get(short_major, short_major),
        "school": school,
        "school_short": SCHOOL_SHORT.get(school, "Others"),
        "email": f"{str(student_id).strip()}@iub.edu.bd",
        "company": company.strip(),
        "address_lines": [a.strip() for a in address_lines if str(a).strip()],
        "address_text": "\n".join(a.strip() for a in address_lines if str(a).strip()),
        "designation": designation,
        "gender": gender,
        "official": official,
        "start_month": start_month or d.strftime("%B, %Y"),
        "semester": semester_for_date(d),
        "year": d.year,
        "sheet_name": sheet,
    }


def load_log(path=LOG_FILE):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    return []


def save_log(log, path=LOG_FILE):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)


def headers_for_sheet(sheet_name):
    """Others sheets carry an extra School column, like the original file."""
    base = ["SL", "Name", "ID", "Major"]
    if sheet_name.startswith("Others"):
        base.append("School")
    return base + ["Email", "Company Name", "Address", "Designation"]


def row_values(entry, sheet_name):
    vals = [entry["sl"], entry["name"], entry["student_id"], entry["major"]]
    if sheet_name.startswith("Others"):
        vals.append(entry["school_short"])
    vals += [entry["email"], entry["company"], entry["address_text"],
             entry["designation"]]
    return vals


def build_excel(log, path=None):
    """Build the workbook (openpyxl) from the log. Returns the Workbook.

    If `path` is given, also saves it there and returns the Workbook.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheets = OrderedDict()
    for entry in sorted(log, key=lambda e: (e["sheet_name"], e["letter_date"], e["sl"])):
        sheets.setdefault(entry["sheet_name"], []).append(entry)

    for sheet_name, entries in sheets.items():
        ws = wb.create_sheet(sheet_name)
        ws.append([sheet_name])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append([])  # blank row, like the original file
        headers = headers_for_sheet(sheet_name)
        ws.append(headers)
        for cell in ws[3]:
            cell.font = Font(bold=True)
        # Group entries under a date separator row (date is not a column).
        current_date = None
        for entry in entries:
            if entry["letter_date"] != current_date:
                current_date = entry["letter_date"]
                d = parse_date(current_date)
                ws.append([d.strftime("%d.%m.%Y")])
                ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
            ws.append(row_values(entry, sheet_name))
        ws.append([f"Total: {len(entries)} letter(s)"])
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
        # Readable column widths.
        widths = [6, 28, 12, 14, 10, 26, 30, 34, 14]
        for i, w in enumerate(widths, 1):
            if i <= ws.max_column:
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Summary sheet: counts by school, by semester, by month.
    ws = wb.create_sheet("Summary")
    ws.append(["Hello CGPAR — Forwarding Letter Summary"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([f"Total letters: {len(log)}"])
    ws.append([])
    for title, counter in [
        ("By school", Counter(e["school_short"] for e in log)),
        ("By semester", Counter(f"{e['semester']} {e['year']}" for e in log)),
        ("By month", Counter(parse_date(e["letter_date"]).strftime("%B %Y") for e in log)),
    ]:
        ws.append([title])
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
        for key, count in sorted(counter.items()):
            ws.append([key, count])
        ws.append([])

    if path:
        wb.save(path)
    return wb
