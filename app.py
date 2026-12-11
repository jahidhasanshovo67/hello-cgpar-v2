import streamlit as st
import json
import re
import os
import zipfile
import shutil
import tempfile
import subprocess
import datetime
from io import BytesIO
from xml.sax.saxutils import escape as xml_escape

from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_JUSTIFY
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

with open(os.path.join(BASE_DIR, "students.json"), encoding="utf-8") as f:
    STUDENT_DATA = json.load(f)

with open(os.path.join(BASE_DIR, "companies.json"), encoding="utf-8") as f:
    COMPANY_DATA = json.load(f)

COMPANY_NAMES = sorted(COMPANY_DATA.keys(), key=str.casefold)

ADD_NEW_COMPANY = "➕ Add New Company"

OFFICIALS = {
    "Director": {
        "name": "Manjurul Haque Khan",
        "title": "Director",
        "phone": "01883498080",
        "email": "director.cgpar@iub.edu.bd",
        "show_phone": True,
    },
    "Deputy Director": {
        "name": "Sharmeen Islam",
        "title": "Deputy Director",
        "phone": "01709963681",
        "email": "cgp@iub.edu.bd",
        "show_phone": False,
    },
    "Senior Analyst": {
        "name": "Md.Hasanuzzaman",
        "title": "Senior Analyst (Senior Officer)",
        "phone": "01736692582",
        "email": "cgp@iub.edu.bd",
        "show_phone": True,
    },
}

def classify_student(record):
    reg = str(record.get("register", "")).strip()
    if reg == "BBA499A":
        return "eligible", "✓ ELIGIBLE FOR INTERNSHIP", "#2e7d32", True
    if reg == "Rejected":
        return "rejected", "✕ NOT ELIGIBLE FOR INTERNSHIP", "#c62828", False
    if "Contact to BBA Program Office" in reg:
        return "contact", "⚠ CONTACT BBA PROGRAM OFFICE", "#ef6c00", False
    return "other", "⚠ CHECK BBA PROGRAM OFFICE", "#ef6c00", False

def make_address(lines):
    return [str(x).strip() for x in lines if str(x).strip()]

def apply_letter_transform(xml, name, student_id, org, address_lines,
                           selected_date, start_month, school, major, official_key, gender):
    """Fill an exact Director/Deputy template while preserving every original
    paragraph, blank line, font, alignment, bold run, and spacing."""
    name = xml_escape(name.strip())
    student_id = xml_escape(student_id.strip())
    org = xml_escape(org.strip())
    school = xml_escape(school.strip())
    major = xml_escape(major.strip())
    start_month = xml_escape(start_month.strip())
    gender = gender.strip().lower()

    if gender == "female":
        pronoun, object_pronoun, subject = "her", "her", "she"
    else:
        pronoun, object_pronoun, subject = "his", "him", "he"

    address_lines = make_address(address_lines)
    if not address_lines:
        raise ValueError("Organization address is required.")

    # The address paragraph in the supplied reference files is a single
    # formatted paragraph. Replace only its text while preserving its paragraph
    # and run formatting.
    address_xml = "</w:t><w:br/><w:t>".join(xml_escape(x) for x in address_lines)

    official = OFFICIALS[official_key]

    replacements = {
        b"{{DATE}}": selected_date.strftime("%B %d, %Y").replace(" 0", " ").encode(),
        b"{{NAME}}": name.encode(),
        b"{{ID}}": student_id.encode(),
        b"{{ORG}}": org.encode(),
        b"{{ADDRESS}}": address_xml.encode(),
        b"{{START_MONTH}}": start_month.encode(),
        b"{{SCHOOL}}": school.encode(),
        b"{{MAJOR}}": major.encode(),
        b"{{PRONOUN}}": pronoun.encode(),
        b"{{OBJECT_PRONOUN}}": object_pronoun.encode(),
        b"{{SUBJECT}}": subject.encode(),
        b"{{EMAIL}}": xml_escape(official["email"]).encode(),
        b"{{OFFICIAL_NAME}}": xml_escape(official["name"]).encode(),
        b"{{OFFICIAL_TITLE}}": xml_escape(official["title"]).encode(),
        b"{{OFFICIAL_PHONE}}": xml_escape(official["phone"]).encode(),
    }

    for placeholder, value in replacements.items():
        xml = xml.replace(placeholder, value)

    return xml
def build_docx(entries, name, student_id, selected_date, start_month, school, major, official_key, gender):
    # Director and Deputy Director outputs are based directly on the two
    # supplied reference letters. Senior Analyst uses the Director layout
    # because it includes the signature/phone block.
    if official_key == "Deputy Director":
        template_name = "template_deputy.docx"
    else:
        template_name = "template_director.docx"

    template_path = os.path.join(BASE_DIR, template_name)
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Missing formatting template: {template_name}")

    work_dir = tempfile.mkdtemp(prefix="hello_cgpar_")
    try:
        extracted = os.path.join(work_dir, "extracted")
        with zipfile.ZipFile(template_path, "r") as z:
            z.extractall(extracted)

        doc_path = os.path.join(extracted, "word", "document.xml")
        original = open(doc_path, "rb").read()

        body_open = b"<w:body>"
        body_start = original.index(body_open) + len(body_open)
        sect_start = original.rindex(b"<w:sectPr")
        head = original[:body_start]
        body = original[body_start:sect_start]
        tail = original[sect_start:]

        page_break = b'<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
        pages = []
        for org, address in entries:
            pages.append(apply_letter_transform(
                body, name, student_id, org, address, selected_date,
                start_month, school, major, official_key, gender
            ))

        final_xml = head + page_break.join(pages) + tail
        with open(doc_path, "wb") as f:
            f.write(final_xml)

        output = BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as z:
            for root, _, files in os.walk(extracted):
                for file in files:
                    full = os.path.join(root, file)
                    arc = os.path.relpath(full, extracted)
                    z.write(full, arc)
        return output.getvalue()
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
def _register_pdf_fonts():
    """Register Carlito, a metrically compatible open-source Calibri substitute."""
    font_dir = os.path.join(BASE_DIR, "fonts")
    regular = os.path.join(font_dir, "Carlito-Regular.ttf")
    bold = os.path.join(font_dir, "Carlito-Bold.ttf")
    if os.path.exists(regular) and os.path.exists(bold):
        if "Carlito" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("Carlito", regular))
        if "Carlito-Bold" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("Carlito-Bold", bold))
        pdfmetrics.registerFontFamily("Carlito", normal="Carlito", bold="Carlito-Bold")
        return "Carlito"
    return "Helvetica"


def _pdf_paragraph(text, style):
    # Escape user/company text first; formatting tags are intentionally supplied
    # by this function only for the fields that are bold in the original DOCX.
    return Paragraph(text, style)


def _build_pdf_reportlab_fallback(entries, name, student_id, selected_date, start_month, school, major, official_key, gender):
    """Fallback for environments where LibreOffice is unavailable."""
    official = OFFICIALS[official_key]
    female = gender.lower() == "female"
    pronoun = "her" if female else "his"
    obj = "her" if female else "him"
    subject = "she" if female else "he"
    font = _register_pdf_fonts()

    buf = BytesIO()
    # The supplied template is US Letter, not A4, with 1-inch margins.
    doc = SimpleDocTemplate(
        buf, pagesize=letter,
        rightMargin=1.0 * inch, leftMargin=1.0 * inch,
        topMargin=1.0 * inch, bottomMargin=1.0 * inch,
        title="Internship Forwarding Letter",
    )
    base = ParagraphStyle(
        "TemplateNormal", fontName=font, fontSize=12, leading=12.95,
        spaceBefore=0, spaceAfter=0, allowWidows=0, allowOrphans=0,
    )
    right = ParagraphStyle("TemplateRight", parent=base, alignment=2)
    justify = ParagraphStyle("TemplateJustify", parent=base, alignment=4)
    story = []
    date_str = selected_date.strftime("%B %d, %Y").replace(" 0", " ")
    esc = lambda x: xml_escape(str(x))

    for idx, (org, address) in enumerate(entries):
        story.extend([Spacer(1, 12.95)] * 4)
        story.append(Paragraph(esc(date_str), right))
        story.append(Spacer(1, 12.95))
        story.append(Paragraph("Head of HR", base))
        story.append(Paragraph("<b>" + esc(org) + "</b>", base))
        address_lines = make_address(address)
        story.append(Paragraph("<br/>".join(esc(line) for line in address_lines), base))
        # Heading 5 in the original template: bold + centered, 12 pt.
        story.append(Paragraph("<b>Re: Request for Internship</b>", ParagraphStyle(
            "ReLine", parent=base, alignment=1
        )))
        story.append(Spacer(1, 12.95))
        story.append(Paragraph("Dear Sir/Madam,", justify))
        story.append(Spacer(1, 12.95))
        p1 = (
            "We are pleased to inform you that <b>" + esc(name) + "</b> "
            "<b>(ID: " + esc(student_id) + ")</b> "
            "is about to complete " + esc(pronoun) + " bachelor with a major in <b>" + esc(major) + "</b> from the "
            "<b>" + esc(school) + "</b> of IUB. "
            "<b>" + esc(name) + "</b> is now prepared to join the job market. "
            "It will be helpful for " + esc(obj) + " to have hands-on-experience in an esteemed organization like yours."
        )
        story.append(Paragraph(p1, justify))
        story.append(Spacer(1, 12.95))
        p2 = (
            "The office of CGP &amp; AR requests you to kindly allow <b>" + esc(name) + "</b> with an internship opportunity "
            "at your esteemed organization. We are confident " + esc(subject) + " would be able to gather valuable experience "
            "from your company and will be able to contribute to the corporate world in the future. Also, we will greatly appreciate "
            "if you would please allow <b>" + esc(name) + "</b> one day each week to meet " + esc(pronoun) + " supervising faculty "
            "at IUB to report " + esc(pronoun) + " internship activities and progress."
        )
        story.append(Paragraph(p2, justify))
        story.append(Spacer(1, 12.95))
        story.append(Paragraph(
            "Please confirm if " + esc(subject) + " can start " + esc(pronoun) + " internship from " + esc(start_month) + ".",
            justify
        ))
        story.append(Spacer(1, 12.95))
        closing = (
            "Thank you for your kind cooperation. For any inquiries, please "
            + ("contact us at the following email, director.cgpar@iub.edu.bd"
               if official_key == "Director" else "contact cgp@iub.edu.bd.")
        )
        story.append(Paragraph(closing, justify))
        story.append(Spacer(1, 12.95))
        story.append(Paragraph("Yours sincerely,", justify))
        story.extend([Spacer(1, 12.95)] * 3)
        story.append(Paragraph("<b>" + esc(official["name"]) + "</b>", base))
        story.append(Paragraph(esc(official["title"]), base))
        story.append(Paragraph("Office of Career Guidance, Placement &amp; Alumni Relations", base))
        if official.get("show_phone", True):
            story.append(Paragraph("Phone :" + esc(official["phone"]), base))
        if idx < len(entries) - 1:
            story.append(PageBreak())
    doc.build(story)
    return buf.getvalue()


def build_pdf(entries, name, student_id, selected_date, start_month, school, major, official_key, gender):
    """Generate PDF from the SAME DOCX template used by Word.

    When LibreOffice is available (installed on Streamlit Cloud through
    packages.txt), the DOCX is converted directly to PDF. This preserves the
    template's exact page size, margins, styles, bold runs, paragraph spacing,
    alignment, and page breaks instead of redrawing the letter with a different
    layout engine. ReportLab remains as a safe fallback.
    """
    docx_bytes = build_docx(
        entries, name, student_id, selected_date,
        start_month, school, major, official_key, gender
    )

    work_dir = tempfile.mkdtemp(prefix="hello_cgpar_pdf_")
    try:
        docx_path = os.path.join(work_dir, "letter.docx")
        with open(docx_path, "wb") as f:
            f.write(docx_bytes)

        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice:
            result = subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", work_dir, docx_path],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=90,
                check=False,
            )
            pdf_path = os.path.join(work_dir, "letter.pdf")
            if result.returncode == 0 and os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f:
                    return f.read()

        return _build_pdf_reportlab_fallback(
            entries, name, student_id, selected_date,
            start_month, school, major, official_key, gender
        )
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


# =====================================================================
# Hello CGPAR v2 — simplified UI (2 tabs) + auto Excel log
# Letter formatting / DOCX / PDF code above is UNCHANGED from v1.
# What changed vs v1:
#  * 2 tabs only: "Letter Banano" and "Record / Dashboard".
#  * Letter tab = 3 steps, everything else has a sensible default
#    (Official: Director, Letter Date: today, Start Month: this month,
#    Designation: Head of HR, Email: <ID>@iub.edu.bd).
#  * Generate now ALSO logs the letter (letters_log.json) — no more
#    manual Excel entry. Download Updated Excel any time.
#  * NOTE on v1: its SETUP doc promised "Add New Company" would be saved
#    to GitHub, but v1's add_company_for_current_session() never wrote
#    to GitHub — new companies only lived in the session. v2 fixes that:
#    when Streamlit secrets GITHUB_TOKEN / GITHUB_REPO / GITHUB_BRANCH are
#    present, new companies AND the log are saved to GitHub; without them
#    everything still works, but the log lives only in this session /
#    local file, and the app says so plainly instead of failing.
# =====================================================================
import base64

import logbook
from logbook import (
    LOG_FILE, SCHOOL_SHORT, load_log, save_log, make_entry,
    sheet_name_for, semester_for_date, build_excel, parse_date,
)

st.set_page_config(page_title="Hello CGPAR", page_icon="📄", layout="centered")
st.title("Hello CGPAR")
st.caption("Online Internship Forwarding Letter Generator • CGP & AR, IUB")

SCHOOL_OPTIONS = list(SCHOOL_SHORT.keys())
MAJOR_MAP = {
    "School of Business & Entrepreneurship (SBE)": [
        "Accounting", "Finance", "General Management", "Human Resources Management (HRM)",
        "International Business", "Management Information Systems (MIS)", "Marketing",
    ],
    "School of Engineering, Technology & Sciences (SETS)": [
        "Computer Science & Engineering (CSE)", "Computer Science (CS)",
        "Electrical & Electronic Engineering (EEE)",
    ],
    "School of Environment & Life Sciences (SELS)": [
        "Environmental Science & Management", "Biochemistry & Biotechnology", "Microbiology",
    ],
    "School of Liberal Arts & Social Sciences (SLASS)": [
        "Economics", "English Literature", "English Language Teaching (ELT)",
        "Media & Communication", "Global Studies & Governance (GSG)", "Anthropology", "Sociology",
    ],
    "School of Pharmacy & Public Health (SPPH)": ["Pharmacy"],
}
# Short major shown in the Excel log -> full major printed in the letter.
SHORT_TO_FULL = {
    "Accounting": "Accounting", "Finance": "Finance", "Marketing": "Marketing",
    "MIS": "Management Information Systems (MIS)",
    "CSE": "Computer Science & Engineering (CSE)",
    "CS": "Computer Science (CS)", "EEE": "Electrical & Electronic Engineering (EEE)",
    "HRM": "Human Resources Management (HRM)",
}
FULL_TO_SHORT = {v: k for k, v in SHORT_TO_FULL.items()}


def github_secrets():
    """Return (token, repo, branch) or (None, None, None) if not configured."""
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
        repo = st.secrets.get("GITHUB_REPO", "")
        branch = st.secrets.get("GITHUB_BRANCH", "main")
    except Exception:
        return None, None, None
    if not token or not repo:
        return None, None, None
    return token, repo, branch


def github_save_file(path_in_repo, content_bytes, message):
    """Save a file to GitHub via the Contents API. Returns (ok, note).

    Never raises: any failure is reported as a plain message so the app
    keeps working (session + local file) instead of crashing.
    """
    import requests

    token, repo, branch = github_secrets()
    if not token:
        return False, "GitHub token set kora nei — shudhu session e save holo."
    url = f"https://api.github.com/repos/{repo}/contents/{path_in_repo}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    try:
        r = requests.get(url, headers=headers, params={"ref": branch}, timeout=15)
        if r.status_code == 401:
            return False, "GitHub token vul / expired (401) — session e save holo."
        if r.status_code == 403:
            return False, "GitHub permission nei (403) — session e save holo."
        if r.status_code == 404:
            return False, "GitHub repo/path vul (404) — session e save holo."
        sha = r.json().get("sha") if r.status_code == 200 else None
        payload = {
            "message": message, "branch": branch,
            "content": base64.b64encode(content_bytes).decode(),
        }
        if sha:
            payload["sha"] = sha
        r = requests.put(url, headers=headers, json=payload, timeout=20)
        if r.status_code in (200, 201):
            return True, "GitHub e permanently save hoyeche."
        return False, f"GitHub save hoyni ({r.status_code}) — session e save holo."
    except Exception as e:  # network etc. — never crash the letter flow
        return False, f"GitHub e connect kora jayni ({e}) — session e save holo."


def persist_log():
    """Save the log locally + to GitHub if configured. Returns a status line."""
    log = st.session_state.log
    try:
        save_log(log)
    except Exception:
        pass
    ok, note = github_save_file(
        "letters_log.json",
        json.dumps(log, ensure_ascii=False, indent=2).encode(),
        "CGPAR: update letters log",
    )
    st.session_state.github_ok = ok
    return note


def persist_companies():
    """Save companies.json locally + to GitHub if configured."""
    try:
        with open(os.path.join(BASE_DIR, "companies.json"), "w", encoding="utf-8") as f:
            json.dump(st.session_state.company_data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return github_save_file(
        "companies.json",
        json.dumps(st.session_state.company_data, ensure_ascii=False, indent=2).encode(),
        "CGPAR: add new company",
    )


# --- State: log + companies -------------------------------------------
if "log" not in st.session_state:
    st.session_state.log = load_log()
if "company_data" not in st.session_state:
    st.session_state.company_data = dict(COMPANY_DATA)
if "companies" not in st.session_state:
    st.session_state.companies = [{"name": "", "address": ["", "", ""]}]
if "github_ok" not in st.session_state:
    st.session_state.github_ok = None

token_present = github_secrets()[0] is not None
if token_present:
    st.success("✅ Permanent save ON — letter ar notun company GitHub e save hobe.")
else:
    st.warning(
        "⚠️ Log shudhu ei session e ache — Updated Excel download kore rakho. "
        "Permanent save chaile Streamlit Secrets e GITHUB_TOKEN / GITHUB_REPO bosao (README_V2_BANGLA.md dekho)."
    )


def _excel_bytes():
    from io import BytesIO
    buf = BytesIO()
    build_excel(st.session_state.log).save(buf)
    return buf.getvalue()


tab_letter, tab_record = st.tabs(["📄 Letter Banano", "📊 Record / Dashboard"])

# =====================================================================
# TAB 1 — Letter Banano (3 steps)
# =====================================================================
with tab_letter:
    # --- Step 1: Student ---------------------------------------------
    st.subheader("1️⃣ Student")
    student_id = st.text_input("Student ID", placeholder="Example: 2330737").strip()

    record = STUDENT_DATA.get(student_id) if student_id else None
    is_sbe_eligible = False
    auto_name, auto_gender = "", "Male"
    if record:
        state, status, _color, can = classify_student(record)
        if state == "eligible":
            st.success(status)
            is_sbe_eligible = True
            auto_name, auto_gender = record.get("name", ""), record.get("gender", "Male")
        elif state == "rejected":
            st.error(status + " — ei ID diye letter hobe na.")
        else:
            st.warning(status)
    elif student_id:
        st.info("ID ta SBE list e pelam na — nam manually likho (non-SBE).")

    # School: SBE by default for eligible students; otherwise pick it.
    # The major list follows the school, so the school is "auto-suggested"
    # by the eligibility check instead of being typed twice.
    school = st.selectbox(
        "School", SCHOOL_OPTIONS,
        index=0 if is_sbe_eligible or not record else 0,
    )
    major_full = st.selectbox("Major", MAJOR_MAP[school])
    major_short = FULL_TO_SHORT.get(major_full, major_full)
    student_name = st.text_input(
        "Student Name",
        value=auto_name,
        placeholder="Student er full name",
    ).strip()
    if auto_name:
        st.caption("✓ Nam SBE list theke auto-fill hoyeche — chaile edit koro.")
    gender = st.selectbox(
        "Student Gender", ["Male", "Female"],
        index=0 if auto_gender == "Male" else 1,
    )

    # --- Step 2: Company ----------------------------------------------
    st.subheader("2️⃣ Company")
    for i, row in enumerate(st.session_state.companies):
        st.markdown(f"**Company {i + 1}**")
        company_names = sorted(st.session_state.company_data.keys(), key=str.casefold)
        selected = st.selectbox(
            "Company (khujo — koyekta okkhor likhlei hobe)",
            [""] + company_names + ["➕ Add New Company"],
            key=f"company_{i}",
        )
        if selected == "➕ Add New Company":
            new_name = st.text_input("Notun company er nam", key=f"new_name_{i}").strip()
            cols = st.columns(3)
            new_addr = [cols[j].text_input(f"Address line {j + 1}", key=f"new_addr_{i}_{j}").strip()
                        for j in range(3)]
            if st.button("Use This Company", key=f"use_new_{i}", type="primary"):
                clean = [a for a in new_addr if a]
                if not new_name or not clean:
                    st.error("Company er nam ar ontoto ekta address line dao.")
                else:
                    st.session_state.company_data[new_name] = clean
                    st.session_state.companies[i] = {"name": new_name, "address": clean + [""] * (3 - len(clean))}
                    ok, note = persist_companies()
                    st.success(f"✓ {new_name} add holo. {note}")
                    st.rerun()
            continue
        if selected:
            addr = list(st.session_state.company_data.get(selected, ["", "", ""]))[:3]
            addr += [""] * (3 - len(addr))
            row["name"], row["address"] = selected, addr
            st.caption("✓ Address auto-fill hoyeche — chaile edit koro.")
        cols = st.columns(3)
        for j in range(3):
            row["address"][j] = cols[j].text_input(
                f"Address line {j + 1}", value=row["address"][j], key=f"addr_{i}_{j}"
            ).strip()
        row["name"] = selected
        if len(st.session_state.companies) > 1 and st.button("Remove", key=f"rm_{i}"):
            st.session_state.companies.pop(i)
            st.rerun()
    if st.button("＋ Aro ekta company", use_container_width=True):
        st.session_state.companies.append({"name": "", "address": ["", "", ""]})
        st.rerun()

    # --- Step 3: Generate (defaults hidden in an expander) -------------
    st.subheader("3️⃣ Generate")
    with st.expander("Settings (dorkar hole bodlao — default thik ache)"):
        official_key = st.selectbox("Authorized Official", list(OFFICIALS.keys()))
        today = datetime.date.today()
        letter_date = st.date_input("Letter Date", value=today)
        months = [(today.replace(day=1) + datetime.timedelta(days=32 * off)).replace(day=1)
                  for off in range(-12, 25)]
        start_month = st.selectbox(
            "Internship Start Month",
            [m.strftime("%B, %Y") for m in months], index=12,
        )
    # Defaults when the expander was never opened:
    official_key = locals().get("official_key", "Director")
    letter_date = locals().get("letter_date", datetime.date.today())
    start_month = locals().get("start_month", datetime.date.today().strftime("%B, %Y"))

    if st.button("🚀 Generate Letters", type="primary", use_container_width=True):
        entries = []
        for i, row in enumerate(st.session_state.companies, 1):
            org = row["name"].strip()
            addr = [a.strip() for a in row["address"] if a.strip()]
            if not org and not addr:
                continue
            if not org:
                st.error(f"Company {i}: company select koro."); st.stop()
            if not addr:
                st.error(f"Company {i} ({org}): address dao."); st.stop()
            entries.append((org, addr))
        if not student_id or not student_name:
            st.error("Student ID ar Name dao."); st.stop()
        if record and not is_sbe_eligible and school == SCHOOL_OPTIONS[0]:
            # SBE student who is not eligible: block, like v1.
            state, status, _c, _can = classify_student(record)
            if state != "eligible":
                st.error(status + " — letter generate kora jabe na."); st.stop()
        if not entries:
            st.error("Ontoto ekta company dao."); st.stop()
        if len({o for o, _ in entries}) != len(entries):
            st.error("Duplicate company ache."); st.stop()

        with st.spinner("Letter banano hocche..."):
            word_bytes = build_docx(entries, student_name, student_id, letter_date,
                                    start_month, school, major_full, official_key, gender)
            pdf_bytes = build_pdf(entries, student_name, student_id, letter_date,
                                  start_month, school, major_full, official_key, gender)

        # --- Auto-log: one row per company, SL auto per sheet ---------
        log = st.session_state.log
        for org, addr in entries:
            entry = make_entry(
                letter_date=letter_date, name=student_name, student_id=student_id,
                major=major_short, school=school, company=org, address_lines=addr,
                official=official_key, start_month=start_month, gender=gender, log=log,
            )
            log.append(entry)
        note = persist_log()
        st.success(f"✅ Done — {len(entries)} ta letter hoyeche, ar log e auto save hoyeche. {note}")

        safe = re.sub(r"[^A-Za-z0-9._ -]+", "", student_name).strip() or "Student"
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("⬇ Download Word (.docx)", data=word_bytes,
                               file_name=f"{safe} ({student_id}).docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               use_container_width=True)
        with c2:
            st.download_button("⬇ Download PDF (.pdf)", data=pdf_bytes,
                               file_name=f"{safe} ({student_id}).pdf",
                               mime="application/pdf", use_container_width=True)
        st.download_button("⬇ Download Updated Excel (sob record)", data=_excel_bytes(),
                           file_name="Forwarding_Letter_Updated.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           use_container_width=True)


# =====================================================================
# TAB 2 — Record / Dashboard
# =====================================================================
with tab_record:
    st.subheader("📊 Record / Dashboard")
    log = st.session_state.log
    today = datetime.date.today()
    this_sem = semester_for_date(today)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Mot letter", len(log))
    c2.metric("Ajke", sum(1 for e in log if e["letter_date"] == today.isoformat()))
    c3.metric("Ei mashe", sum(1 for e in log
                               if parse_date(e["letter_date"]).strftime("%Y-%m") == today.strftime("%Y-%m")))
    c4.metric(f"Ei semester ({this_sem})",
              sum(1 for e in log if e["semester"] == this_sem and e["year"] == today.year))

    # Search + filter
    q = st.text_input("🔍 Khujo — ID, nam, ba company", "").strip().lower()
    schools = ["Sob"] + sorted({e["school_short"] for e in log})
    f_school = st.selectbox("School", schools)
    sems = ["Sob"] + sorted({f"{e['semester']} {e['year']}" for e in log}, reverse=True)
    f_sem = st.selectbox("Semester", sems)
    filtered = log
    if q:
        filtered = [e for e in filtered
                    if q in e["name"].lower() or q in e["student_id"] or q in e["company"].lower()]
    if f_school != "Sob":
        filtered = [e for e in filtered if e["school_short"] == f_school]
    if f_sem != "Sob":
        filtered = [e for e in filtered if f"{e['semester']} {e['year']}" == f_sem]
    filtered = sorted(filtered, key=lambda e: (e["letter_date"], e["sl"]), reverse=True)

    if filtered:
        st.dataframe(
            [{"Date": e["letter_date"], "SL": e["sl"], "Name": e["name"], "ID": e["student_id"],
              "Major": e["major"], "School": e["school_short"], "Company": e["company"],
              "Sheet": e["sheet_name"]} for e in filtered],
            use_container_width=True, hide_index=True,
        )
    else:
        st.info("Kono record pelam na.")

    st.download_button("⬇ Download Updated Excel (sob record)", data=_excel_bytes(),
                       file_name="Forwarding_Letter_Updated.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)

    # Re-download an old letter
    st.subheader("🔁 Purono letter abar download koro")
    if log:
        labels = [f"{e['letter_date']} — {e['name']} ({e['student_id']}) — {e['company']}"
                  for e in sorted(log, key=lambda e: (e["letter_date"], e["sl"]), reverse=True)]
        pick = st.selectbox("Letter beche nao", labels)
        entry = sorted(log, key=lambda e: (e["letter_date"], e["sl"]), reverse=True)[labels.index(pick)]
        if st.button("Regenerate Word + PDF", use_container_width=True):
            d = parse_date(entry["letter_date"])
            entries = [(entry["company"], entry["address_lines"])]
            g = entry.get("gender", "Male")
            word_bytes = build_docx(entries, entry["name"], entry["student_id"], d,
                                    entry["start_month"], entry["school"],
                                    entry.get("major_full", entry["major"]),
                                    entry["official"], g)
            pdf_bytes = build_pdf(entries, entry["name"], entry["student_id"], d,
                                  entry["start_month"], entry["school"],
                                  entry.get("major_full", entry["major"]),
                                  entry["official"], g)
            st.download_button("⬇ Word", data=word_bytes,
                               file_name=f"{entry['name']} ({entry['student_id']}).docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            st.download_button("⬇ PDF", data=pdf_bytes,
                               file_name=f"{entry['name']} ({entry['student_id']}).pdf",
                               mime="application/pdf")
