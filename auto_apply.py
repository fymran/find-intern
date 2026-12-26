import argparse
import csv
import email
import email.policy
import email.utils
import hashlib
import imaplib
import json
import os
import re
import smtplib
import socket
import sys
import time
from datetime import datetime, timezone
from email.header import decode_header
from email.message import EmailMessage

from docx import Document
from docx2pdf import convert

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None


# ==============================================================================
# CONFIGURATION & SCHEMA
# ==============================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def load_local_env(env_path=os.path.join(BASE_DIR, ".env")):
    """Load simple KEY=VALUE pairs from .env without overriding real env vars."""
    if not os.path.exists(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as f:
        for raw_line in f:
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip().strip('"').strip("'")
            os.environ.setdefault(key, val)


PROFILE_PATH = os.path.join(BASE_DIR, "profile.json")

DEFAULT_PROFILE = {
    "full_name": "Your Full Name",
    "short_name": "Your Name",
    "phone": "+60 12-345 6789",
    "email": "",
    "university_short": "Your University",
    "university_full": "Your University Name",
    "faculty_short": "Your Faculty",
    "faculty_full_en": "Your Faculty Name",
    "faculty_full_bm": "Nama Fakulti Anda",
    "degree_en": "Bachelor of Computer Science (Hons.)",
    "degree_short_en": "B.Sc. (Hons.) Computer Science",
    "degree_bm": "Ijazah Sarjana Muda Sains Komputer (Kepujian)",
    "cgpa": "3.80",
    "start_date_en": "15 March 2027",
    "end_date_14w_en": "18 June 2027",
    "end_date_6m_en": "mid-September 2027",
    "month_range_en": "March - September 2027",
    "start_date_bm": "15 Mac 2027",
    "end_date_14w_bm": "18 Jun 2027",
    "end_date_6m_bm": "pertengahan September 2027",
    "duration_default": "14w (Ext. 6m: Mar-Sep 2027)",
    "subject_range_old_en": "15 Mar - 18 Jun 2027",
    "subject_range_old_bm": "15 Mac - 18 Jun 2027",
    "subject_range_new_en": "Mar - Sep 2027 | 3-6 Months",
    "subject_range_new_bm": "Mac - Sep 2027 | 3-6 Bulan",
    "followup_cutoff_date": "2026-12-18",
    "campaign_start": "2026-11-01",
    "resume_updated_en": "December 2026",
    "resume_updated_bm": "Disember 2026",
    "portal_blurb": (
        "14-week mandatory placement (15 March 2027 - 18 June 2027), extendable "
        "up to 6 months (through mid-September 2027) with faculty approval."
    ),
    "portal_experience_en": (
        "I have hands-on experience in backend automation, machine learning, SQL, and full-stack web engineering."
    ),
    "portal_experience_bm": (
        "Saya mempunyai pengalaman dalam automasi backend, pembelajaran mesin, SQL, dan pembangunan aplikasi web."
    ),
    "email_initial_experience_en": (
        "With hands-on experience in Python, SQL, machine learning, and backend web development, "
        "I am eager to contribute to your engineering and analytics initiatives."
    ),
    "email_initial_experience_bm": (
        "Berbekalkan pengalaman dalam Python, SQL, pembelajaran mesin, dan pembangunan aplikasi web, "
        "saya amat teruja untuk menyumbang kepada inisiatif kejuruteraan dan analitik data di {company}."
    ),
    "email_followup_experience_en": (
        "Attached is my updated resume highlighting my recent software engineering, data analytics, and machine learning projects."
    ),
    "email_followup_experience_bm": (
        "Saya turut melampirkan resume terkini beserta perkembangan projek kejuruteraan perisian dan analitik data saya."
    ),
    "sli02_template_en": "docs/SLI02_Template_EN.docx",
    "sli02_template_bm": "docs/SLI02_Template_BM.docx",
    "static_attachments": [
        "docs/Placement_Letter.pdf",
        "docs/Resume.pdf",
        "docs/Objectives_Scope.pdf",
        "docs/Transcript.pdf",
    ],
    "attachment_labels_en": [
        "Official University Placement Request Letter",
        "Formal Application Cover Letter",
        "Updated Resume",
        "Industrial Training Objectives & Scope",
        "Academic Mini Transcript",
    ],
    "attachment_labels_followup_en": [
        "Official University Placement Request Letter",
        "Updated Formal Application Cover Letter",
        "Updated Resume",
        "Industrial Training Objectives & Scope",
        "Academic Mini Transcript",
    ],
    "attachment_labels_bm": [
        "Surat Pengenalan Rasmi Latihan Industri",
        "Surat Permohonan Rasmi",
        "Resume Terkini",
        "Objektif dan Skop Latihan Industri",
        "Transkrip Akademik Ringkas",
    ],
    "attachment_labels_followup_bm": [
        "Surat Pengenalan Rasmi Latihan Industri",
        "Surat Permohonan Rasmi yang dikemas kini",
        "Resume Terkini",
        "Objektif dan Skop Latihan Industri",
        "Transkrip Akademik Ringkas",
    ],
    "placement_letter_code": "placement letter",
    "default_address_fallback": "Kuala Lumpur / Selangor",
}


def load_profile(profile_path=PROFILE_PATH):
    """Load applicant profile from gitignored profile.json with safe generic defaults."""
    profile = dict(DEFAULT_PROFILE)
    if os.path.exists(profile_path):
        with open(profile_path, "r", encoding="utf-8") as f:
            user_data = json.load(f)
        if isinstance(user_data, dict):
            profile.update(user_data)
    return profile


load_local_env()
PROFILE = load_profile()

GMAIL_USER = os.getenv("GMAIL_USER", PROFILE.get("email", "")).strip()
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "").strip()

LEADS_CSV = os.path.join(BASE_DIR, "leads.csv")
TRACKER_XLSX = os.path.join(BASE_DIR, "Internship_Leads_Tracker.xlsx")
OUTPUT_DIR = os.path.join(BASE_DIR, "generated_sli02")
EML_DIR = os.path.join(OUTPUT_DIR, "eml_drafts")

STATIC_ATTACHMENTS = list(PROFILE["static_attachments"])

BASE_FIELDNAMES = [
    "Company_Name",
    "Target_Role",
    "Location",
    "Lang_Pref",
    "HR_Name",
    "HR_Role",
    "Company_Address",
    "HR_Email",
    "Channel",
    "Status",
    "Notes",
]

EXTENDED_FIELDNAMES = [
    "Duration_Offered",
    "Sent_Date",
    "Last_FollowUp",
    "FollowUp_Count",
    "Message_ID",
    "Job_Status",
    "User_Notes",
]

FIELDNAMES = BASE_FIELDNAMES + EXTENDED_FIELDNAMES

DURATION_DEFAULT = PROFILE["duration_default"]

GENERIC_EMAIL_DOMAINS = {
    "gmail.com",
    "yahoo.com",
    "yahoo.com.my",
    "hotmail.com",
    "outlook.com",
    "live.com",
    "icloud.com",
    "proton.me",
    "protonmail.com",
}

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(EML_DIR, exist_ok=True)


# ==============================================================================
# CSV & EXCEL TRACKER HELPERS
# ==============================================================================
def normalize_row(row):
    """Ensure every row carries all expected schema columns cleanly."""
    normalized = {}
    for col in FIELDNAMES:
        val = row.get(col)
        normalized[col] = "" if val is None else str(val).strip()
    if not normalized["Duration_Offered"]:
        normalized["Duration_Offered"] = DURATION_DEFAULT
    if not normalized["FollowUp_Count"]:
        normalized["FollowUp_Count"] = "0"
    if not normalized["Job_Status"]:
        ch = normalized["Channel"]
        normalized["Job_Status"] = "Active" if ch.startswith("http") else "Direct"
    for extra_k, extra_v in row.items():
        if extra_k and extra_k not in normalized:
            normalized[extra_k] = "" if extra_v is None else str(extra_v).strip()
    return normalized


def load_leads(csv_path=LEADS_CSV):
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        return [normalize_row(r) for r in reader if any((v or "").strip() for v in r.values())]


def save_leads(rows, csv_path=LEADS_CSV):
    if not rows:
        return
    fieldnames = list(FIELDNAMES)
    for r in rows:
        for k in r.keys():
            if k and k not in fieldnames:
                fieldnames.append(k)

    while True:
        try:
            with open(csv_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(rows)
            return
        except PermissionError:
            backup_csv = os.path.join(BASE_DIR, "leads_updated.csv")
            with open(backup_csv, "w", newline="", encoding="utf-8") as bf:
                writer = csv.DictWriter(bf, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(rows)
            print(f"\n[!] Cannot write to '{csv_path}' because it is open in Excel or another program.")
            print(f"    (Backup saved to '{backup_csv}'.)")
            if not (sys.stdin and sys.stdin.isatty()):
                print("    [i] Non-interactive session detected; continuing with backup CSV saved.")
                return
            try:
                input("    Please close leads.csv in Excel and press Enter to retry saving...")
            except EOFError:
                return


def _contact_email():
    return GMAIL_USER or PROFILE.get("email") or "you@example.com"


def build_portal_cover_letter(row):
    """Build a concise copy-pasteable cover letter for JobStreet/Greenhouse/Form portals."""
    company = (row.get("Company_Name") or "").strip()
    role = (row.get("Target_Role") or "AI / Data / Software Intern").strip()
    lang = (row.get("Lang_Pref") or "EN").strip().upper()
    contact_email = _contact_email()

    if lang == "BM":
        return (
            f"Tuan/Puan,\n\n"
            f"Saya {PROFILE['full_name']}, pelajar tahun akhir {PROFILE['degree_bm']} "
            f"di {PROFILE['university_short']} (CGPA: {PROFILE['cgpa']}), ingin memohon jawatan {role} di {company} "
            f"bermula {PROFILE['start_date_bm']}.\n\n"
            f"Tempoh wajib latihan industri adalah 14 minggu ({PROFILE['start_date_bm']} - {PROFILE['end_date_14w_bm']}), namun pihak fakulti "
            f"({PROFILE['faculty_short']}) membenarkan pelanjutan sehingga 6 bulan penuh (sehingga {PROFILE['end_date_6m_bm']}) bagi memenuhi "
            f"keperluan projek organisasi.\n\n"
            f"{PROFILE['portal_experience_bm']}\n\n"
            f"Terima kasih atas pertimbangan pihak Tuan/Puan.\n"
            f"{PROFILE['full_name']} | {PROFILE['phone']} | {contact_email}"
        )

    return (
        f"Dear Hiring Team at {company},\n\n"
        f"I am a final-year {PROFILE['degree_short_en']} student at {PROFILE['university_short']} (CGPA: {PROFILE['cgpa']}) "
        f"applying for the {role} internship starting {PROFILE['start_date_en']}.\n\n"
        f"While my mandatory placement period is 14 weeks ({PROFILE['start_date_en']} - {PROFILE['end_date_14w_en']}), I have official {PROFILE['faculty_short']} faculty "
        f"approval to extend up to 6 months (through {PROFILE['end_date_6m_en']}) to support complete project lifecycles.\n\n"
        f"{PROFILE['portal_experience_en']}\n\n"
        f"Thank you for your time and consideration.\n"
        f"Best regards,\n"
        f"{PROFILE['full_name']} | {PROFILE['phone']} | {contact_email}"
    )


def _absorb_excel_user_notes(rows, xlsx_path):
    """Preserve manual User_Notes cells from an existing Excel tracker if CSV row lacks them."""
    if openpyxl is None or not os.path.exists(xlsx_path):
        return
    try:
        prev_wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception:
        return

    try:
        row_lookup = {
            (r.get("Company_Name", "").strip().lower(), r.get("Target_Role", "").strip().lower()): r
            for r in rows
        }
        if "Portal Apply Queue" not in prev_wb.sheetnames:
            return
        pq_prev = prev_wb["Portal Apply Queue"]
        hdr_row = next(pq_prev.iter_rows(min_row=3, max_row=3, values_only=True), None)
        if not hdr_row:
            return
        hdrs = [str(h).strip() if h is not None else "" for h in hdr_row]
        comp_idx = hdrs.index("Company_Name") if "Company_Name" in hdrs else 0
        role_idx = hdrs.index("Target_Role") if "Target_Role" in hdrs else 1
        unotes_idx = hdrs.index("User_Notes") if "User_Notes" in hdrs else None

        for vals in pq_prev.iter_rows(min_row=4, values_only=True):
            if not vals or len(vals) <= max(comp_idx, role_idx):
                continue
            comp = str(vals[comp_idx] or "").strip().lower()
            role = str(vals[role_idx] or "").strip().lower()
            if not comp:
                continue
            target_row = row_lookup.get((comp, role))
            if not target_row or target_row.get("User_Notes", "").strip():
                continue

            found_parts = []
            if unotes_idx is not None and unotes_idx < len(vals) and vals[unotes_idx]:
                found_parts.append(str(vals[unotes_idx]).strip())
            elif unotes_idx is None:
                for extra_v in vals[len(hdrs):]:
                    if extra_v is not None and str(extra_v).strip():
                        found_parts.append(str(extra_v).strip())
            if found_parts:
                target_row["User_Notes"] = " | ".join(found_parts)
    finally:
        prev_wb.close()


def sync_excel_tracker(rows, xlsx_path=TRACKER_XLSX):
    """Sync Internship_Leads_Tracker.xlsx with leads.csv + build a Portal Apply Queue sheet."""
    if openpyxl is None:
        print("[!] openpyxl not installed; skipping Excel tracker sync.")
        return

    _absorb_excel_user_notes(rows, xlsx_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Internship Leads"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    status_fills = {
        "Ready": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "Draft Created": PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
        "Sent": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
        "Followed Up": PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid"),
        "Replied": PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid"),
        "Applied (Portal": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
        "Action Required": PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid"),
        "Website Form": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
        "NA": PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid"),
        "Bounced": PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid"),
        "Rejected": PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid"),
        "Expired": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
    }

    ws.append(FIELDNAMES)
    for col_idx in range(1, len(FIELDNAMES) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    status_col_idx = FIELDNAMES.index("Status") + 1
    channel_col_idx = FIELDNAMES.index("Channel") + 1

    for row_idx, row in enumerate(rows, start=2):
        values = [row.get(col, "") for col in FIELDNAMES]
        ws.append(values)
        for col_idx in range(1, len(FIELDNAMES) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.alignment = Alignment(vertical="top", wrap_text=True)

        status_val = row.get("Status", "")
        matched_fill = None
        for prefix, fill in status_fills.items():
            if status_val == prefix or status_val.startswith(prefix):
                matched_fill = fill
                break
        if matched_fill:
            ws.cell(row=row_idx, column=status_col_idx).fill = matched_fill

        ch_val = row.get("Channel", "")
        if ch_val.startswith("http"):
            ch_cell = ws.cell(row=row_idx, column=channel_col_idx)
            ch_cell.hyperlink = ch_val
            ch_cell.font = Font(color="0563C1", underline="single")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(FIELDNAMES))}{max(1, len(rows)) + 1}"

    width_hints = {
        "Company_Name": 32,
        "Target_Role": 36,
        "Location": 22,
        "Lang_Pref": 10,
        "HR_Name": 24,
        "HR_Role": 22,
        "Company_Address": 42,
        "HR_Email": 30,
        "Channel": 38,
        "Status": 18,
        "Notes": 36,
        "Duration_Offered": 26,
        "Sent_Date": 13,
        "Last_FollowUp": 15,
        "FollowUp_Count": 14,
        "Message_ID": 28,
        "Job_Status": 12,
        "User_Notes": 38,
    }
    for col_idx, col_name in enumerate(FIELDNAMES, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width_hints.get(col_name, 18)

    # Sheet 2: Portal Apply Queue (non-email targets + quick 3-6 month copy-paste blurb & cover letters)
    pq = wb.create_sheet("Portal Apply Queue")
    blurb = PROFILE["portal_blurb"]
    pq.append(["6-Month Portal Pitch Blurb (Copy-Paste):", blurb])
    pq.cell(row=1, column=1).font = Font(bold=True)
    pq.cell(row=1, column=2).alignment = Alignment(wrap_text=True)
    pq.merge_cells("B1:J1")
    pq.row_dimensions[1].height = 42
    pq.append([])

    portal_headers = [
        "Company_Name",
        "Target_Role",
        "Location",
        "Status",
        "Job_Status",
        "Application_URL_or_Channel",
        "Notes",
        "User_Notes",
        "Portal_Cover_Letter",
        "SLI02_PDF",
    ]
    pq.append(portal_headers)
    for col_idx in range(1, len(portal_headers) + 1):
        cell = pq.cell(row=3, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    portal_rows = [
        r for r in rows
        if not r.get("HR_Email", "")
        or r.get("Status", "") in ("Website Form", "NA", "Pending Email", "Bounced", "Expired")
        or r.get("Status", "").startswith(("Applied (Portal", "Action Required"))
    ]

    def _portal_sort_key(r):
        st = r.get("Status", "")
        js = r.get("Job_Status", "")
        un = r.get("User_Notes", "").lower()
        if js == "Expired" or st == "Expired" or st.startswith("Rejected"):
            return (3, r.get("Company_Name", "").lower())
        if st.startswith(("Applied (Portal", "Replied")):
            return (2, r.get("Company_Name", "").lower())
        if "website error" in un or "not exists" in un or st == "NA":
            return (1, r.get("Company_Name", "").lower())
        return (0, r.get("Company_Name", "").lower())

    portal_rows.sort(key=_portal_sort_key)

    for r_idx, r in enumerate(portal_rows, start=4):
        slug = make_lead_slug(r.get("Company_Name", ""), r.get("Target_Role", ""))
        pdf_rel = os.path.join("generated_sli02", f"SLI02_{slug}.pdf")
        pdf_abs = os.path.join(BASE_DIR, pdf_rel)
        pdf_label = pdf_rel if os.path.exists(pdf_abs) else "(not generated)"
        is_closed_or_done = (
            r.get("Job_Status", "") == "Expired"
            or r.get("Status", "") == "Expired"
            or r.get("Status", "").startswith(("Applied (Portal", "Rejected"))
        )
        cover_text = "" if is_closed_or_done else build_portal_cover_letter(r)

        pq.append([
            r.get("Company_Name", ""),
            r.get("Target_Role", ""),
            r.get("Location", ""),
            r.get("Status", ""),
            r.get("Job_Status", ""),
            r.get("Channel", ""),
            r.get("Notes", ""),
            r.get("User_Notes", ""),
            cover_text,
            pdf_label,
        ])
        st_val = r.get("Status", "")
        for prefix, fill in status_fills.items():
            if st_val == prefix or st_val.startswith(prefix):
                pq.cell(row=r_idx, column=4).fill = fill
                break

        ch_val = r.get("Channel", "")
        if ch_val.startswith("http"):
            c = pq.cell(row=r_idx, column=6)
            c.hyperlink = ch_val
            c.font = Font(color="0563C1", underline="single")
        for col_idx in range(1, len(portal_headers) + 1):
            pq.cell(row=r_idx, column=col_idx).alignment = Alignment(vertical="top", wrap_text=True)

    pq.freeze_panes = "A4"
    pq.auto_filter.ref = f"A3:{get_column_letter(len(portal_headers))}{max(3, len(portal_rows) + 3)}"
    portal_widths = [30, 34, 20, 20, 12, 46, 32, 34, 62, 40]
    for col_idx, w in enumerate(portal_widths, start=1):
        pq.column_dimensions[get_column_letter(col_idx)].width = w

    while True:
        try:
            wb.save(xlsx_path)
            print(f"[✓] Synced Excel tracker: {xlsx_path} ({len(rows)} leads, {len(portal_rows)} in Portal Apply Queue)")
            return
        except PermissionError:
            alt_xlsx = os.path.join(BASE_DIR, "Internship_Leads_Tracker_updated.xlsx")
            try:
                wb.save(alt_xlsx)
                saved_msg = f"    (Backup saved to '{alt_xlsx}'.)"
            except Exception:
                saved_msg = "    (Could not save backup xlsx either.)"
            print(f"\n[!] Cannot save '{xlsx_path}' because it is open in Excel.")
            print(saved_msg)
            if not (sys.stdin and sys.stdin.isatty()):
                print("    [i] Non-interactive session detected; continuing with backup XLSX saved.")
                return
            try:
                input("    Please close Internship_Leads_Tracker.xlsx and press Enter to retry...")
            except EOFError:
                return


# ==============================================================================
# DOCX & PDF GENERATION
# ==============================================================================
def safe_slug(text, max_len=45):
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", text).strip("_")
    if len(cleaned) <= max_len:
        return cleaned or "item"
    digest = hashlib.md5(text.encode("utf-8")).hexdigest()[:6]
    return f"{cleaned[:max_len - 7].rstrip('_')}_{digest}"


def make_lead_slug(company, role):
    return f"{safe_slug(company, 45)}__{safe_slug(role, 35)}"


def _replace_in_paragraph(p, replacements):
    """Replace placeholders inside individual runs first so bold/normal run formatting stays intact."""
    if not p.runs:
        return
    for run in p.runs:
        if not run.text:
            continue
        new_text = run.text
        for key, val in replacements.items():
            if key in new_text:
                new_text = new_text.replace(key, val)
        if new_text != run.text:
            run.text = new_text

    # Fallback only if Word split a placeholder across multiple runs
    full_text = p.text
    if any(key in full_text for key in replacements):
        updated = full_text
        for key, val in replacements.items():
            updated = updated.replace(key, val)
        for idx, run in enumerate(p.runs):
            run.text = updated if idx == 0 else ""


def replace_placeholders_in_docx(template_path, output_docx_path, replacements):
    doc = Document(template_path)
    for p in doc.paragraphs:
        _replace_in_paragraph(p, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _replace_in_paragraph(p, replacements)
    doc.save(output_docx_path)


def build_sli02_for_company(row, rebuild=False):
    company = row["Company_Name"].strip()
    role = row["Target_Role"].strip()
    lang = row.get("Lang_Pref", "EN").strip().upper()
    hr_name = row.get("HR_Name", "").strip() or ("Pengurus Sumber Manusia" if lang == "BM" else "Hiring Manager")
    hr_role = row.get("HR_Role", "").strip() or ("Jabatan Sumber Manusia" if lang == "BM" else "Talent Acquisition Team")
    address = row.get("Company_Address", "").strip() or row.get("Location", PROFILE["default_address_fallback"])

    lead_slug = make_lead_slug(company, role)
    temp_docx = os.path.join(OUTPUT_DIR, f"SLI02_{lead_slug}.docx")
    final_pdf = os.path.join(OUTPUT_DIR, f"SLI02_{lead_slug}.pdf")

    now = datetime.now()
    today_en = now.strftime("%d %B %Y")
    bulan_map = {
        1: "Januari", 2: "Februari", 3: "Mac", 4: "April", 5: "Mei", 6: "Jun",
        7: "Julai", 8: "Ogos", 9: "September", 10: "Oktober", 11: "November", 12: "Disember",
    }
    today_bm = f"{now.day} {bulan_map[now.month]} {now.year}"

    if lang == "BM":
        template = os.path.join(BASE_DIR, PROFILE["sli02_template_bm"])
        replacements = {
            "{{TARIKH}}": today_bm,
            "{{NAMA_PEGAWAI}}": hr_name,
            "{{JAWATAN_PEGAWAI}}": hr_role,
            "{{NAMA_SYARIKAT}}": company,
            "{{ALAMAT_SYARIKAT}}": address,
            "{{JAWATAN_DIPOHON}}": role,
        }
    else:
        template = os.path.join(BASE_DIR, PROFILE["sli02_template_en"])
        replacements = {
            "{{DATE}}": today_en,
            "{{HR_NAME}}": hr_name,
            "{{HR_ROLE}}": hr_role,
            "{{COMPANY_NAME}}": company,
            "{{COMPANY_ADDRESS}}": address,
            "{{SALUTATION}}": hr_name,
            "{{TARGET_ROLE}}": role,
        }

    needs_build = (
        rebuild
        or not os.path.exists(final_pdf)
        or (os.path.exists(template) and os.path.getmtime(template) > os.path.getmtime(final_pdf))
    )
    if needs_build:
        print(f"    [*] Building SLI-02 PDF ({lang}): {os.path.basename(final_pdf)}")
        replace_placeholders_in_docx(template, temp_docx, replacements)
        convert(temp_docx, final_pdf)
    return final_pdf


# ==============================================================================
# EMAIL BUILDERS (INITIAL + 6-MONTH FOLLOW-UP)
# ==============================================================================
def _format_doc_list(labels):
    return "\n".join(f"{idx}. {label}" for idx, label in enumerate(labels, start=1))


def build_email_message(row, sli02_pdf_path, is_followup=False, reply_subject=None, in_reply_to=None):
    company = row["Company_Name"].strip()
    role = row["Target_Role"].strip()
    hr_email = row["HR_Email"].strip()
    lang = row.get("Lang_Pref", "EN").strip().upper()
    contact_email = _contact_email()
    short_name = PROFILE["short_name"]
    full_name = PROFILE["full_name"]
    phone = PROFILE["phone"]
    letter_code = PROFILE["placement_letter_code"]

    msg = EmailMessage()
    msg["From"] = f"{short_name} <{contact_email}>"
    msg["To"] = hr_email

    if is_followup:
        if reply_subject:
            clean_subj = reply_subject.strip()
            msg["Subject"] = clean_subj if clean_subj.lower().startswith("re:") else f"Re: {clean_subj}"
        elif lang == "BM":
            msg["Subject"] = f"Susulan Permohonan Latihan Industri (Tempoh Dilanjutkan ke 6 Bulan): {role} - {short_name}"
        else:
            msg["Subject"] = f"Follow-Up (Extended 6-Month Availability): {role} Application - {short_name}"

        if in_reply_to:
            msg["In-Reply-To"] = in_reply_to
            msg["References"] = in_reply_to

        sent_date = (row.get("Sent_Date") or "").strip()
        cutoff = PROFILE.get("followup_cutoff_date", "2026-12-18")
        is_recent_batch = bool(sent_date and sent_date >= cutoff)

        if lang == "BM":
            docs_bm = _format_doc_list(PROFILE["attachment_labels_followup_bm"])
            if is_recent_batch:
                body = f"""Assalamualaikum & Salam Sejahtera Pihak Pengurusan Sumber Manusia di {company},

Saya {full_name}, pelajar tahun akhir {PROFILE['degree_bm']} di {PROFILE['university_full']} (CGPA: {PROFILE['cgpa']}), ingin membuat susulan ringkas berhubung permohonan latihan industri saya pada {sent_date} bagi posisi {role} serta melampirkan resume terkini ({PROFILE['resume_updated_bm']}).

Sebagai makluman ringkas, saya sedia memulakan latihan industri bermula {PROFILE['start_date_bm']} bagi tempoh wajib 14 minggu ({PROFILE['start_date_bm']} - {PROFILE['end_date_14w_bm']}), dengan kelulusan pihak {PROFILE['faculty_short']} untuk melanjutkan tempoh sehingga 6 bulan penuh (sehingga {PROFILE['end_date_6m_bm']}) mengikut keperluan projek syarikat. {PROFILE['email_followup_experience_bm']}

Bersama-sama e-mel ini saya sertakan semula dokumen lengkap yang dikemas kini untuk rujukan pihak Tuan/Puan:
{docs_bm}

Saya amat menghargai peluang untuk ditemu duga dan menyumbang sekiranya pihak {company} sedang menilai calon bagi pengambilan Mac 2027 (3-6 bulan). Terima kasih atas masa dan pertimbangan Tuan/Puan.

Yang benar,
{full_name}
{phone} | {contact_email}
"""
            else:
                body = f"""Assalamualaikum & Salam Sejahtera Pihak Pengurusan Sumber Manusia di {company},

Saya {full_name}, pelajar tahun akhir {PROFILE['degree_bm']} di {PROFILE['university_full']} (CGPA: {PROFILE['cgpa']}), ingin membuat susulan ringkas berhubung permohonan latihan industri saya sebelum ini bagi posisi {role}.

Saya ingin memaklumkan dua kemas kini penting untuk pertimbangan pihak Tuan/Puan:
1. Kelulusan Tempoh Latihan Industri sehingga 6 Bulan: Walaupun surat pengenalan rasmi ({letter_code}) menyatakan tempoh minimum 14 minggu ({PROFILE['start_date_bm']} - {PROFILE['end_date_14w_bm']}), pihak {PROFILE['faculty_full_bm']} membenarkan pelanjutan tempoh sehingga 6 bulan ({PROFILE['start_date_bm']} - {PROFILE['end_date_6m_bm']}) mengikut keperluan projek syarikat.
2. Kemas Kini Resume Terkini ({PROFILE['resume_updated_bm']}): {PROFILE['email_followup_experience_bm']}

Bersama-sama e-mel ini saya sertakan semula dokumen lengkap untuk rujukan pihak Tuan/Puan:
{docs_bm}

Saya amat menghargai peluang untuk menyumbang dalam tempoh 6 bulan penuh sekiranya pihak {company} masih membuka pengambilan bagi bulan Mac 2027. Terima kasih atas masa dan pertimbangan Tuan/Puan.

Yang benar,
{full_name}
{phone} | {contact_email}
"""
        else:
            docs_en = _format_doc_list(PROFILE["attachment_labels_followup_en"])
            if is_recent_batch:
                body = f"""Dear Hiring Team at {company},

I hope you are doing well. I am writing to follow up on my internship application sent on {sent_date} for the {role} position at {company}, and to share my refreshed {PROFILE['resume_updated_en']} resume.

As a quick recap, I am a final-year {PROFILE['degree_short_en']} student at {PROFILE['university_short']} (CGPA: {PROFILE['cgpa']}), available starting {PROFILE['start_date_en']} for the mandatory 14-week period ({PROFILE['start_date_en']} - {PROFILE['end_date_14w_en']}) with {PROFILE['faculty_short']} approval to extend up to 6 months (through {PROFILE['end_date_6m_en']}). {PROFILE['email_followup_experience_en']}

For your convenience, I have attached my latest application package:
{docs_en}

If your team is reviewing candidates for a 3 to 6 month March 2027 intake, I would welcome the opportunity to interview and contribute. Thank you for your time and consideration.

Best regards,

{full_name}
Final-Year {PROFILE['degree_short_en']}, {PROFILE['university_short']}
{phone} | {contact_email}
"""
            else:
                body = f"""Dear Hiring Team at {company},

I hope you are doing well. I am writing to follow up on my earlier internship application for the {role} position at {company}, and to share two important updates regarding my availability and updated resume:

1. Confirmed 6-Month Availability ({PROFILE['month_range_en']}): While my placement letter ({letter_code}) lists the mandatory 14-week period ({PROFILE['start_date_en']} - {PROFILE['end_date_14w_en']}), I have confirmation from the {PROFILE['faculty_full_en']} that I am permitted to extend my internship up to 6 months (through {PROFILE['end_date_6m_en']}) to align with industry project cycles.
2. Updated {PROFILE['resume_updated_en']} Resume & FYP Progress: {PROFILE['email_followup_experience_en']}

For your convenience, I have re-attached my complete updated application package:
{docs_en}

Should your team be considering candidates for a 3 to 6 month March 2027 intake, I would welcome the opportunity to interview and contribute. Thank you for your time and consideration.

Best regards,

{full_name}
Final-Year {PROFILE['degree_short_en']}, {PROFILE['university_short']}
{phone} | {contact_email}
"""
    else:
        if lang == "BM":
            docs_bm = _format_doc_list(PROFILE["attachment_labels_bm"])
            exp_bm = PROFILE["email_initial_experience_bm"].format(company=company)
            msg["Subject"] = f"Permohonan Latihan Industri ({PROFILE['subject_range_new_bm']}): {role} - {short_name}"
            body = f"""Ke hadapan Pihak Pengurusan Sumber Manusia di {company},

Saya {full_name}, pelajar tahun akhir {PROFILE['degree_bm']} dari {PROFILE['university_full']} (CGPA: {PROFILE['cgpa']}).

Tujuan e-mel ini adalah untuk memohon penempatan latihan industri bagi posisi {role} di {company} bermula {PROFILE['start_date_bm']}. Untuk makluman pihak Tuan/Puan, tempoh wajib latihan industri ialah 14 minggu ({PROFILE['start_date_bm']} - {PROFILE['end_date_14w_bm']}) seperti yang tertera pada surat {letter_code}, namun pihak fakulti membenarkan pelanjutan tempoh sehingga 6 bulan (sehingga {PROFILE['end_date_6m_bm']}) sekiranya diperlukan oleh organisasi tuan/puan.

{exp_bm}

Bersama-sama e-mel ini, saya lampirkan dokumen rasmi berikut untuk rujukan pihak Tuan/Puan:
{docs_bm}

Segala perhatian dan pertimbangan daripada pihak Tuan/Puan amatlah saya hargai.

Sekian, terima kasih.

Yang benar,
{full_name}
{phone} | {contact_email}
"""
        else:
            docs_en = _format_doc_list(PROFILE["attachment_labels_en"])
            msg["Subject"] = f"Internship Application ({PROFILE['subject_range_new_en']}): {role} - {short_name}"
            body = f"""Dear Hiring Team at {company},

I am a final-year {PROFILE['degree_en']} student at {PROFILE['university_full']} (CGPA: {PROFILE['cgpa']}). I am writing to apply for the {role} internship position at {company} starting {PROFILE['start_date_en']}.

Please note that while my official placement letter ({letter_code}) specifies the mandatory 14-week minimum ({PROFILE['start_date_en']} - {PROFILE['end_date_14w_en']}), I am officially permitted by the faculty to extend my placement up to 6 months (through {PROFILE['end_date_6m_en']}) to support full project lifecycles if preferred by your team.

{PROFILE['email_initial_experience_en']}

Attached for your review are my university placement documents:
{docs_en}

Thank you for your time and consideration. I look forward to hearing from you.

Best regards,

{full_name}
{phone} | {contact_email}
"""

    msg.set_content(body)

    static_paths = [os.path.join(BASE_DIR, fname) for fname in STATIC_ATTACHMENTS]
    missing = [p for p in static_paths if not os.path.exists(p)]
    if missing:
        raise FileNotFoundError(f"Missing required attachment(s): {', '.join(missing)}")

    for path in [sli02_pdf_path] + static_paths:
        with open(path, "rb") as f:
            msg.add_attachment(
                f.read(),
                maintype="application",
                subtype="pdf",
                filename=os.path.basename(path),
            )
    return msg


# ==============================================================================
# NETWORK & GMAIL IMAP / SMTP HELPERS
# ==============================================================================
def ensure_credentials():
    if not GMAIL_USER or not GMAIL_APP_PASSWORD:
        raise RuntimeError(
            "Missing GMAIL_USER or GMAIL_APP_PASSWORD. Configure them in .env or environment variables."
        )


def open_imap_ipv4(host="imap.gmail.com", port=993, connect_timeout=15, io_timeout=120):
    ensure_credentials()
    ipv4_host = socket.gethostbyname(host)
    imap = imaplib.IMAP4_SSL(ipv4_host, port, timeout=connect_timeout)
    imap.sock.settimeout(io_timeout)
    imap.login(GMAIL_USER, GMAIL_APP_PASSWORD)
    return imap


def open_smtp_ipv4(host="smtp.gmail.com", connect_timeout=15, io_timeout=120):
    ensure_credentials()
    ipv4_host = socket.gethostbyname(host)
    try:
        smtp = smtplib.SMTP_SSL(ipv4_host, 465, timeout=connect_timeout)
        smtp.sock.settimeout(io_timeout)
        smtp.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        return smtp
    except OSError:
        smtp = smtplib.SMTP(ipv4_host, 587, timeout=connect_timeout)
        smtp.sock.settimeout(io_timeout)
        smtp.ehlo()
        smtp.starttls()
        smtp.ehlo()
        smtp.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        return smtp


def decode_mime_str(val):
    if not val:
        return ""
    parts = []
    for chunk, enc in decode_header(str(val)):
        if isinstance(chunk, bytes):
            parts.append(chunk.decode(enc or "utf-8", errors="replace"))
        else:
            parts.append(chunk)
    return "".join(parts).strip()


def extract_addrs(hdr_val):
    if not hdr_val:
        return []
    return [addr.strip().lower() for _, addr in email.utils.getaddresses([str(hdr_val)]) if addr]


def parse_email_date(date_val):
    if not date_val:
        return None
    try:
        dt = email.utils.parsedate_to_datetime(str(date_val))
        if dt.tzinfo is not None:
            dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
        return dt
    except Exception:
        return None


def fetch_folder_headers(imap_conn, folder_name, since_str="01-Oct-2026", batch_size=100, readonly=True):
    """Fetch parsed header dicts for messages in a Gmail folder using batched IMAP FETCH."""
    typ, _ = imap_conn.select(f'"{folder_name}"', readonly=readonly)
    if typ != "OK":
        return []
    if since_str:
        typ, data = imap_conn.search(None, "SINCE", since_str)
    else:
        typ, data = imap_conn.search(None, "ALL")
    if typ != "OK" or not data or not data[0]:
        return []

    msg_nums = data[0].split()
    records = []
    for i in range(0, len(msg_nums), batch_size):
        chunk = msg_nums[i : i + batch_size]
        seq_set = b",".join(chunk)
        typ, msg_data = imap_conn.fetch(
            seq_set, "(BODY.PEEK[HEADER.FIELDS (FROM TO CC SUBJECT DATE MESSAGE-ID IN-REPLY-TO)])"
        )
        if typ != "OK" or not msg_data:
            continue
        for part in msg_data:
            if not isinstance(part, tuple) or len(part) < 2:
                continue
            m = re.match(rb"^(\d+)\s+", part[0])
            seq_num = m.group(1) if m else b""
            raw_hdr = part[1]
            if not raw_hdr:
                continue
            hdr = email.message_from_bytes(raw_hdr, policy=email.policy.default)
            records.append({
                "num": seq_num,
                "from_raw": decode_mime_str(hdr.get("From")),
                "from": extract_addrs(hdr.get("From")),
                "to": extract_addrs(hdr.get("To")) + extract_addrs(hdr.get("Cc")),
                "subject": decode_mime_str(hdr.get("Subject")),
                "date": parse_email_date(hdr.get("Date")),
                "message_id": str(hdr.get("Message-ID", "")).strip(),
                "in_reply_to": str(hdr.get("In-Reply-To", "")).strip(),
            })
    return records


def match_sent_to_row(row, sent_records, all_rows):
    """Find Sent records matching a lead, disambiguating shared HR emails by role/company."""
    hr_email = row["HR_Email"].strip().lower()
    if not hr_email:
        return []
    same_email_rows = [r for r in all_rows if r["HR_Email"].strip().lower() == hr_email]
    role_lower = row["Target_Role"].strip().lower()
    company_token = re.sub(r"[^a-z0-9]+", " ", row["Company_Name"].lower()).split()[0]

    matches = []
    for rec in sent_records:
        if hr_email not in rec["to"]:
            continue
        subj_lower = rec["subject"].lower()
        if len(same_email_rows) > 1:
            if role_lower in subj_lower:
                matches.append(rec)
            elif company_token and company_token in subj_lower and not any(
                other["Target_Role"].strip().lower() in subj_lower
                for other in same_email_rows
                if other is not row
            ):
                matches.append(rec)
        else:
            matches.append(rec)
    matches.sort(key=lambda r: r["date"] or datetime.min)
    return matches


def _extract_part_text(part):
    try:
        return str(part.get_content())
    except (LookupError, UnicodeDecodeError):
        raw = part.get_payload(decode=True)
        return raw.decode("utf-8", errors="replace") if raw else ""
    except Exception:
        return ""


def fetch_plain_body(imap_conn, folder_name, msg_num):
    """Fetch normalized plain-text body (with HTML and charset fallbacks) for an IMAP sequence number."""
    try:
        imap_conn.select(f'"{folder_name}"', readonly=True)
        typ, data = imap_conn.fetch(msg_num, "(RFC822)")
        if typ != "OK" or not data:
            return ""
        raw = b"".join(p[1] for p in data if isinstance(p, tuple) and len(p) > 1)
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        plain_parts = []
        html_parts = []
        if msg.is_multipart():
            for part in msg.walk():
                ctype = part.get_content_type()
                content = _extract_part_text(part)
                if not content:
                    continue
                if ctype == "text/plain":
                    plain_parts.append(content)
                elif ctype == "text/html":
                    html_parts.append(content)
        else:
            content = _extract_part_text(msg)
            if msg.get_content_type() == "text/html":
                html_parts.append(content)
            else:
                plain_parts.append(content)
        text = "\n".join(plain_parts).strip()
        if not text and html_parts:
            text = re.sub(r"<[^>]+>", " ", "\n".join(html_parts))
        return " ".join(text.split())
    except Exception:
        return ""


ATS_DOMAINS = (
    "workablemail.com",
    "successfactors",
    "myworkdayjobs.com",
    "hiredly.com",
    "jobstreet.com",
    "spxexpress.com",
    "experian.com",
    "lenovo.com",
    "zurich.com",
    "petronas.com",
    "gotapway.com",
    "greenhouse-mail.io",
    "tyrellsys.com",
)

IGNORED_SENDER_TOKENS = (
    "affiliate",
    "newsletter",
    "aiaonline",
    "aihive.global",
    "jobalerts",
    "jobs-noreply",
    "seekpass.co",
)


def is_auto_ack_subject(subj_lower):
    return any(
        k in subj_lower
        for k in (
            "automatic reply:",
            "[request received]",
            "request received",
            "[gardinc] re:",
            "confirmation and further recruitment process",
            "share your feedback with us",
            "how would you rate the support",
            "thank you for your application",
            "thank you for your interest in",
            "we have received your job submission",
            "we have received your application",
            "your ai hive sdn bhd application is in",
            "application submitted -",
            "your application was successfully submitted",
            "wants you to verify your credentials",
            "has viewed your application for",
        )
    )


def strip_audit_note_tags(notes):
    stale_tails = {
        "modalku group",
        "complete the lenovo ai intern screeni",
        "3-6 months",
    }
    seen = set()
    parts = []
    for p in (notes or "").split("|"):
        clean = p.strip()
        if not clean:
            continue
        if clean.startswith(("Reply:", "Reply subj:", "Bounced:")):
            continue
        if clean.lower() in stale_tails:
            continue
        if clean not in seen:
            seen.add(clean)
            parts.append(clean)
    return " | ".join(parts)


def audit_gmail(rows, dry_run=False, sync_tracker=True):
    """Audit Sent Mail, Drafts, bounces, and INBOX replies against leads.csv."""
    print("[*] Connecting to Gmail IMAP for audit...", flush=True)
    imap_conn = open_imap_ipv4()
    bounced_emails = set()
    reply_bodies = {}
    try:
        print("    [*] Scanning [Gmail]/Sent Mail (since 01-Oct-2026)...", flush=True)
        sent_records = fetch_folder_headers(imap_conn, "[Gmail]/Sent Mail", "01-Oct-2026")
        print(f"        Found {len(sent_records)} sent message(s).", flush=True)

        print("    [*] Scanning [Gmail]/Drafts...", flush=True)
        draft_records = fetch_folder_headers(imap_conn, "[Gmail]/Drafts", None)
        print(f"        Found {len(draft_records)} draft(s).", flush=True)

        print("    [*] Scanning INBOX for HR replies & bounces (since 01-Oct-2026)...", flush=True)
        inbox_records = fetch_folder_headers(imap_conn, "INBOX", "01-Oct-2026")
        print(f"        Found {len(inbox_records)} inbox message(s).", flush=True)

        # Inspect permanent bounce notifications and candidate ATS messages
        for rec in inbox_records:
            from_str = ",".join(rec["from"])
            subj_low = rec["subject"].lower()
            if "mailer-daemon" in from_str and "failure" in subj_low and rec["num"]:
                body = fetch_plain_body(imap_conn, "INBOX", rec["num"])
                for addr in re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", body):
                    addr_low = addr.lower()
                    if addr_low != GMAIL_USER.lower() and "googlemail.com" not in addr_low:
                        bounced_emails.add(addr_low)
            elif any(d in from_str for d in ATS_DOMAINS) and not any(t in from_str for t in IGNORED_SENDER_TOKENS):
                if rec["num"]:
                    reply_bodies[rec["num"]] = fetch_plain_body(imap_conn, "INBOX", rec["num"]).lower()
    finally:
        try:
            imap_conn.logout()
        except Exception:
            pass

    self_email = GMAIL_USER.strip().lower()
    campaign_start = datetime.strptime(PROFILE.get("campaign_start", "2026-11-01"), "%Y-%m-%d")
    counts = {"replied": 0, "rejected": 0, "action": 0, "bounced": 0, "sent": 0, "portal": 0, "draft": 0, "ready": 0}
    stop_words = {
        "sdn", "bhd", "berhad", "malaysia", "holdings", "group", "international",
        "services", "solutions", "global", "business", "technologies", "technology",
        "marketing", "academy", "control", "motors", "life", "insurance",
        "auto", "digital", "mobile", "asia", "pacific", "data", "engineering",
        "centre", "center", "consulting", "system", "systems", "bright",
        "max", "apex", "capital", "network", "electronics", "company", "corporate",
        "help", "school", "bank", "berjaya", "your", "apply", "verify",
    }
    dedicated_brand_domains = {
        "petronas.com": "petronas",
        "zurich.com": "zurich",
        "lenovo.com": "lenovo",
        "experian.com": "experian",
        "spxexpress.com": "shopee",
        "gotapway.com": "tapway",
    }

    for row in rows:
        row["Notes"] = strip_audit_note_tags(row.get("Notes", ""))
        hr_email = row["HR_Email"].strip().lower()
        company_low = row["Company_Name"].strip().lower()
        sent_matches = match_sent_to_row(row, sent_records, rows) if hr_email else []
        draft_matches = match_sent_to_row(row, draft_records, rows) if hr_email else []

        domain = hr_email.split("@", 1)[1] if "@" in hr_email else ""
        company_words = [
            w for w in re.sub(r"[^a-z0-9]+", " ", company_low).split()
            if len(w) >= 4 and w not in stop_words
        ]
        if domain and domain not in GENERIC_EMAIL_DOMAINS:
            for srec in sent_records:
                if srec in sent_matches:
                    continue
                if not any(addr.endswith("@" + domain) for addr in srec["to"]):
                    continue
                if not hr_email.startswith(("support@", "noreply@", "no-reply@")) and all(
                    addr.startswith(("support@", "noreply@", "no-reply@")) for addr in srec["to"]
                ):
                    continue
                if any(w in srec["subject"].lower() for w in company_words) or row["Target_Role"].lower() in srec["subject"].lower():
                    sent_matches.append(srec)
            sent_matches.sort(key=lambda r: r["date"] or datetime.min)

        sent_msg_ids = {m["message_id"] for m in sent_matches if m["message_id"]}
        min_reply_dt = campaign_start
        if sent_matches:
            first_sent = sent_matches[0]
            if first_sent["date"]:
                row["Sent_Date"] = first_sent["date"].strftime("%Y-%m-%d")
                min_reply_dt = datetime(first_sent["date"].year, first_sent["date"].month, first_sent["date"].day)
            if first_sent["message_id"]:
                row["Message_ID"] = first_sent["message_id"]
            if len(sent_matches) > 1:
                last_fu = sent_matches[-1]
                row["FollowUp_Count"] = str(len(sent_matches) - 1)
                if last_fu["date"]:
                    row["Last_FollowUp"] = last_fu["date"].strftime("%Y-%m-%d")

        inbox_matches = []
        for rec in inbox_records:
            from_str = ",".join(rec["from"])
            if self_email in rec["from"] or "mailer-daemon" in from_str:
                continue
            if any(t in from_str for t in IGNORED_SENDER_TOKENS):
                continue
            if rec["date"] and rec["date"] < min_reply_dt:
                continue
            subj_lower = rec["subject"].lower()
            from_display_low = rec["from_raw"].split("<", 1)[0].lower()

            matched_brand = next(
                (brand for dom, brand in dedicated_brand_domains.items() if dom in from_str),
                None,
            )
            if matched_brand and matched_brand not in company_low:
                continue
            if any(skip in subj_lower for skip in ("security code", "your code for", "job alert from jobstreet")):
                continue

            body_for_rec = reply_bodies.get(rec["num"], "")
            is_jobstreet = "jobstreet.com" in from_str
            same_comp_rows = [r for r in rows if r["Company_Name"].strip().lower() == company_low]

            if hr_email and any(hr_email == addr for addr in rec["from"]):
                inbox_matches.append(rec)
            elif rec["in_reply_to"] and rec["in_reply_to"] in sent_msg_ids:
                inbox_matches.append(rec)
            elif domain and domain not in GENERIC_EMAIL_DOMAINS and any(addr.endswith("@" + domain) for addr in rec["from"]):
                if any(k in subj_lower for k in ("intern", "application", "latihan", "interview", "permohonan", "action required")) or any(
                    re.search(r"\b" + re.escape(w) + r"\b", subj_lower) for w in company_words
                ):
                    inbox_matches.append(rec)
            elif is_jobstreet and body_for_rec:
                if "new activity in jobs you applied for" in subj_lower:
                    continue
                js_head = body_for_rec[:1200]
                if (
                    f"submitted to {company_low}" in js_head
                    or f"{company_low} viewed your application" in js_head
                    or f"{company_low} would like candidates" in js_head
                    or f"advertised by {company_low}" in js_head
                    or f"job at {company_low}" in js_head
                ):
                    if len(same_comp_rows) == 1 or row["Target_Role"].strip().lower() in js_head:
                        inbox_matches.append(rec)
            elif any(d in from_str for d in ATS_DOMAINS) and company_words and any(
                re.search(r"\b" + re.escape(w) + r"\b", from_display_low) or re.search(r"\b" + re.escape(w) + r"\b", subj_lower)
                for w in company_words
            ):
                if any(k in subj_lower for k in ("intern", "application", "submission", "action required")) or any(
                    re.search(r"\b" + re.escape(w) + r"\b", subj_lower) for w in company_words
                ):
                    inbox_matches.append(rec)

        bounced = bool(hr_email and hr_email in bounced_emails)
        if bounced:
            row["Notes"] = f"{row['Notes']} | Bounced: {hr_email}".strip(" |")

        human_or_ats = [
            r for r in inbox_matches
            if not is_auto_ack_subject(r["subject"].lower())
            or ("gardinc.com" in ",".join(r["from"]) and "victor" in r["from_raw"].lower())
        ]
        auto_acks = [r for r in inbox_matches if r not in human_or_ats]

        if human_or_ats:
            latest = sorted(human_or_ats, key=lambda r: r["date"] or datetime.min)[-1]
            dt_str = latest["date"].strftime("%Y-%m-%d") if latest["date"] else "unknown"
            body_low = reply_bodies.get(latest["num"], "")
            subj_low = latest["subject"].lower()

            if (
                "not be moving forward" in body_low
                or "unsuccessful" in body_low
                or "regret to inform" in body_low
                or "unlikely to progress further" in body_low
                or "not to pursue" in body_low
            ):
                row["Status"] = f"Rejected ({dt_str})"
                counts["rejected"] += 1
            elif (
                row.get("Status", "").startswith("Applied (Portal")
                and ("action required" in subj_low or "screening form" in subj_low)
                and (
                    ("step 2" in subj_low and ("submitted step 2" in row.get("User_Notes", "").lower() or "step 2 done" in row.get("User_Notes", "").lower()))
                    or (
                        "step 2" not in subj_low
                        and (
                            "done" in row.get("User_Notes", "").lower()
                            or "already sent" in row.get("User_Notes", "").lower()
                            or ("step 1" in subj_low and "step 1" in row.get("User_Notes", "").lower())
                        )
                    )
                )
            ):
                counts["portal"] += 1
            elif "action required" in subj_low or "screening form" in subj_low:
                row["Status"] = f"Action Required ({dt_str})"
                counts["action"] += 1
            else:
                row["Status"] = f"Replied ({dt_str})"
                counts["replied"] += 1
            row["Notes"] = f"{row['Notes']} | Reply: {latest['subject'].replace('|', '-')[:55]}".strip(" |")
        elif bounced and auto_acks and row.get("Job_Status", "") != "Expired":
            latest_ack = sorted(auto_acks, key=lambda r: r["date"] or datetime.min)[-1]
            dt_str = latest_ack["date"].strftime("%Y-%m-%d") if latest_ack["date"] else "unknown"
            row["Status"] = f"Applied (Portal {dt_str})"
            counts["portal"] += 1
        elif bounced:
            row["Status"] = "Bounced"
            counts["bounced"] += 1
        elif auto_acks and not sent_matches:
            latest_ack = sorted(auto_acks, key=lambda r: r["date"] or datetime.min)[-1]
            dt_str = latest_ack["date"].strftime("%Y-%m-%d") if latest_ack["date"] else "unknown"
            row["Status"] = f"Applied (Portal {dt_str})"
            counts["portal"] += 1
        elif sent_matches:
            fu_count = int(row.get("FollowUp_Count", "0") or "0")
            if fu_count > 0 and row.get("Last_FollowUp"):
                row["Status"] = f"Followed Up ({row['Last_FollowUp']})"
            else:
                tag = "Auto-Reply " if auto_acks else ""
                row["Status"] = f"Sent ({tag}{row['Sent_Date']})".strip() if row["Sent_Date"] else "Sent"
            counts["sent"] += 1
        elif draft_matches:
            row["Status"] = "Draft Created"
            counts["draft"] += 1
        elif hr_email:
            row["Status"] = "Ready"
            counts["ready"] += 1
        elif not hr_email and row["Status"].startswith(("Replied", "Rejected")):
            # Recover portal leads previously mislabeled by false-positive reply matching
            row["Status"] = "NA" if "Hiredly" in row["Channel"] or row["Company_Name"].startswith(("Hong Leong", "Precision")) else "Website Form"

    print("\n=== GMAIL AUDIT RECONCILIATION SUMMARY ===", flush=True)
    print(f"  Replied / Interview : {counts['replied']}", flush=True)
    print(f"  Action Required     : {counts['action']}", flush=True)
    print(f"  Rejected            : {counts['rejected']}", flush=True)
    print(f"  Bounced             : {counts['bounced']}", flush=True)
    print(f"  Sent (Follow-up OK) : {counts['sent']}", flush=True)
    print(f"  Portal Applied      : {counts['portal']}", flush=True)
    print(f"  Draft Only          : {counts['draft']}", flush=True)
    print(f"  Ready               : {counts['ready']}", flush=True)

    if not dry_run:
        save_leads(rows)
        if sync_tracker:
            sync_excel_tracker(rows)
    else:
        print("  [dry-run] Skipping leads.csv and tracker write.")


def remove_existing_drafts_for_targets(imap_conn, target_keys):
    """Delete drafts matching (recipient_email, role_or_internship_subject) before re-staging."""
    try:
        draft_records = fetch_folder_headers(imap_conn, "[Gmail]/Drafts", None, readonly=False)
        to_delete = []
        for rec in draft_records:
            if not rec["num"]:
                continue
            subj = rec["subject"].lower()
            for hr_email, role_lower in target_keys:
                if hr_email in rec["to"] and (
                    not role_lower or role_lower in subj or "latihan industri" in subj or "internship application" in subj
                ):
                    to_delete.append(rec["num"])
                    break

        if to_delete:
            imap_conn.store(b",".join(to_delete), "+FLAGS", "\\Deleted")
            imap_conn.expunge()
        return len(to_delete)
    except Exception as e:
        print(f"    [!] Warning cleaning existing drafts: {e}")
        return 0


def list_existing_draft_keys(imap_conn):
    """Return set of (recipient_email, subject_lower) currently in [Gmail]/Drafts."""
    keys = set()
    for rec in fetch_folder_headers(imap_conn, "[Gmail]/Drafts", None):
        subj = rec["subject"].lower()
        for addr in rec["to"]:
            keys.add((addr, subj))
    return keys


# ==============================================================================
# PIPELINE ACTIONS: DRAFT / FOLLOW-UP / SEND
# ==============================================================================
def select_initial_targets(rows, refresh_drafts=False, limit=None):
    allowed = {"Ready"}
    if refresh_drafts:
        allowed.add("Draft Created")
    targets = [
        r for r in rows
        if r.get("Status", "").strip() in allowed and r.get("HR_Email", "").strip()
    ]
    return targets[:limit] if limit else targets


def select_followup_targets(rows, min_days=7, limit=None):
    now = datetime.now()
    targets = []
    for r in rows:
        status = r.get("Status", "").strip()
        hr_email = r.get("HR_Email", "").strip()
        if not hr_email or not status.startswith("Sent"):
            continue
        try:
            fu_count = int(r.get("FollowUp_Count", "0") or "0")
        except ValueError:
            fu_count = 0
        if fu_count > 0:
            continue
        sent_date_str = r.get("Sent_Date", "").strip()
        if sent_date_str:
            try:
                days_elapsed = (now - datetime.strptime(sent_date_str, "%Y-%m-%d")).days
                if days_elapsed < min_days:
                    continue
            except ValueError:
                pass
        targets.append(r)
    return targets[:limit] if limit else targets


def prepare_messages(targets, is_followup=False, rebuild_pdfs=False):
    prepared = []
    for row in targets:
        company = row["Company_Name"].strip()
        role = row["Target_Role"].strip()
        sli02_pdf = build_sli02_for_company(row, rebuild=rebuild_pdfs)

        reply_subject = None
        in_reply_to = row.get("Message_ID", "").strip() or None
        if is_followup:
            sent_date = row.get("Sent_Date", "").strip()
            is_bm = row.get("Lang_Pref", "EN").strip().upper() == "BM"
            cutoff = PROFILE.get("followup_cutoff_date", "2026-12-18")
            short_name = PROFILE["short_name"]
            if sent_date and sent_date < cutoff:
                reply_subject = (
                    f"Permohonan Latihan Industri ({PROFILE['subject_range_old_bm']}): {role} - {short_name}"
                    if is_bm
                    else f"Internship Application ({PROFILE['subject_range_old_en']}): {role} - {short_name}"
                )
            else:
                reply_subject = (
                    f"Permohonan Latihan Industri ({PROFILE['subject_range_new_bm']}): {role} - {short_name}"
                    if is_bm
                    else f"Internship Application ({PROFILE['subject_range_new_en']}): {role} - {short_name}"
                )

        msg = build_email_message(
            row,
            sli02_pdf,
            is_followup=is_followup,
            reply_subject=reply_subject,
            in_reply_to=in_reply_to,
        )
        prefix = "FollowUp" if is_followup else "Draft"
        eml_path = os.path.join(EML_DIR, f"{prefix}_{make_lead_slug(company, role)}.eml")
        with open(eml_path, "wb") as ef:
            ef.write(msg.as_bytes())
        prepared.append((row, company, role, msg, eml_path))
    return prepared


def run_dispatch(
    rows,
    mode="draft",
    is_followup=False,
    refresh_drafts=False,
    rebuild_pdfs=False,
    min_days=7,
    delay=4.0,
    limit=None,
    dry_run=False,
    sync_tracker=True,
):
    if is_followup:
        targets = select_followup_targets(rows, min_days=min_days, limit=limit)
    else:
        targets = select_initial_targets(rows, refresh_drafts=refresh_drafts, limit=limit)

    if not targets:
        kind = "follow-up" if is_followup else "initial"
        print(f"[*] No eligible {kind} leads found.")
        return

    print(f"[*] Preparing {len(targets)} {'follow-up' if is_followup else 'initial'} message(s)...")
    prepared = prepare_messages(targets, is_followup=is_followup, rebuild_pdfs=rebuild_pdfs)

    if dry_run:
        print("\n=== DRY RUN PREVIEW ===")
        for _, company, role, msg, eml_path in prepared:
            atts = [a.get_filename() for a in msg.iter_attachments()]
            print(f"  - {company} | {role} -> {msg['To']}")
            print(f"    Subject: {msg['Subject']}")
            if msg.get("In-Reply-To"):
                print(f"    In-Reply-To: {msg['In-Reply-To']}")
            print(f"    Attachments ({len(atts)}): {', '.join(atts)}")
            print(f"    Local .eml: {eml_path}")
        return

    if mode == "draft":
        print("\n[*] Connecting to Gmail IMAP (imap.gmail.com:993 via IPv4)...")
        try:
            imap_conn = open_imap_ipv4()
            print("    [✓] Connected to Gmail IMAP.")
        except Exception as e:
            print(f"[!] Could not connect to Gmail IMAP: {e}")
            print(f"    All {len(prepared)} PDFs and .eml previews were saved in '{EML_DIR}'.")
            return

        try:
            if refresh_drafts and not is_followup:
                target_keys = [
                    (r["HR_Email"].strip().lower(), r["Target_Role"].strip().lower())
                    for r in targets
                ]
                removed = remove_existing_drafts_for_targets(imap_conn, target_keys)
                if removed:
                    print(f"    [*] Removed {removed} outdated draft(s) before staging refreshed versions.")

            existing_keys = list_existing_draft_keys(imap_conn)

            for row, company, role, msg, _ in prepared:
                hr_email = row["HR_Email"].strip().lower()
                subj_lower = str(msg["Subject"]).strip().lower()
                if (hr_email, subj_lower) in existing_keys:
                    print(f"    [✓] Draft already staged in Gmail: {company} ({role})")
                    if not is_followup:
                        row["Status"] = "Draft Created"
                    continue

                for attempt in range(2):
                    try:
                        if imap_conn is None:
                            imap_conn = open_imap_ipv4()
                        imap_conn.append(
                            "[Gmail]/Drafts",
                            "",
                            imaplib.Time2Internaldate(time.time()),
                            msg.as_bytes(),
                        )
                        existing_keys.add((hr_email, subj_lower))
                        if not is_followup:
                            row["Status"] = "Draft Created"
                        print(f"    [✓] Staged {'Follow-Up' if is_followup else 'Initial'} Draft: {company} | {role} ({hr_email})")
                        break
                    except (imaplib.IMAP4.abort, imaplib.IMAP4.error, TimeoutError, OSError) as err:
                        imap_conn = None
                        if attempt == 0:
                            print(f"    [!] Timeout uploading {company}, reconnecting...")
                        else:
                            print(f"    [✗] Failed staging draft for {company}: {err}")
        finally:
            save_leads(rows)
            if sync_tracker:
                sync_excel_tracker(rows)
            if imap_conn:
                try:
                    imap_conn.logout()
                except Exception:
                    pass

    elif mode == "send":
        print("\n[*] Connecting to Gmail SMTP (smtp.gmail.com via IPv4)...")
        try:
            smtp_conn = open_smtp_ipv4()
            print("    [✓] Connected to Gmail SMTP.")
        except Exception as e:
            print(f"[!] Could not connect to Gmail SMTP: {e}")
            return

        today_str = datetime.now().strftime("%Y-%m-%d")
        try:
            for idx, (row, company, role, msg, _) in enumerate(prepared):
                hr_email = row["HR_Email"].strip()
                msg_id = email.utils.make_msgid(domain=GMAIL_USER.split("@")[-1])
                msg["Message-ID"] = msg_id

                sent = False
                for attempt in range(2):
                    try:
                        if smtp_conn is None:
                            smtp_conn = open_smtp_ipv4()
                        smtp_conn.send_message(msg)
                        sent = True
                        break
                    except (smtplib.SMTPException, TimeoutError, OSError) as err:
                        smtp_conn = None
                        if attempt == 0:
                            print(f"    [!] Timeout sending to {company}, reconnecting...")
                        else:
                            print(f"    [✗] Failed sending to {company}: {err}")

                if sent:
                    if is_followup:
                        prev = int(row.get("FollowUp_Count", "0") or "0")
                        row["FollowUp_Count"] = str(prev + 1)
                        row["Last_FollowUp"] = today_str
                        row["Status"] = f"Followed Up ({today_str})"
                    else:
                        row["Sent_Date"] = today_str
                        row["Message_ID"] = msg_id
                        row["Status"] = f"Sent ({today_str})"
                    print(f"    [✓] Sent {'Follow-Up' if is_followup else 'Application'}: {company} | {role} ({hr_email})")
                    if delay > 0 and idx < len(prepared) - 1:
                        time.sleep(delay)
        finally:
            save_leads(rows)
            if sync_tracker:
                sync_excel_tracker(rows)
            if smtp_conn:
                try:
                    smtp_conn.quit()
                except Exception:
                    pass


def parse_args():
    parser = argparse.ArgumentParser(description="Industrial Training Application Automation")
    parser.add_argument("--audit", action="store_true", help="Reconcile leads.csv with Gmail Sent, Drafts, and INBOX")
    parser.add_argument("--draft", action="store_true", help="Generate PDFs and stage drafts in Gmail (default)")
    parser.add_argument("--followup", action="store_true", help="Prepare 6-month + updated-resume follow-ups for Sent leads")
    parser.add_argument("--send", action="store_true", help="Send via SMTP instead of staging in Gmail Drafts")
    parser.add_argument("--refresh-drafts", action="store_true", help="Replace existing Draft Created items with updated templates/resume")
    parser.add_argument("--rebuild-pdfs", action="store_true", help="Force regeneration of SLI-02 PDFs")
    parser.add_argument("--sync-tracker", action="store_true", help="Sync Internship_Leads_Tracker.xlsx from leads.csv")
    parser.add_argument("--no-sync", action="store_true", help="Skip automatic Excel tracker sync")
    parser.add_argument("--min-days", type=int, default=7, help="Minimum days since Sent_Date before follow-up (default: 7)")
    parser.add_argument("--delay", type=float, default=4.0, help="Delay in seconds between SMTP sends (default: 4.0)")
    parser.add_argument("--limit", type=int, default=None, help="Max number of leads to process in this run")
    parser.add_argument("--dry-run", action="store_true", help="Preview outputs locally without touching Gmail or overwriting leads.csv")
    return parser.parse_args()


def main():
    args = parse_args()
    rows = load_leads()
    sync_tracker = not args.no_sync

    if args.audit:
        audit_gmail(rows, dry_run=args.dry_run, sync_tracker=sync_tracker)
        if not args.draft and not args.followup and not args.send and not args.sync_tracker:
            return

    if args.sync_tracker and not (args.draft or args.followup or args.send):
        sync_excel_tracker(rows)
        return

    mode = "send" if args.send else "draft"
    run_dispatch(
        rows,
        mode=mode,
        is_followup=args.followup,
        refresh_drafts=args.refresh_drafts,
        rebuild_pdfs=args.rebuild_pdfs,
        min_days=args.min_days,
        delay=args.delay,
        limit=args.limit,
        dry_run=args.dry_run,
        sync_tracker=sync_tracker,
    )


if __name__ == "__main__":
    main()
