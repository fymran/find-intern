import argparse
import csv
import json
import os
import re
from playwright.sync_api import sync_playwright

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LEADS_CSV = os.path.join(BASE_DIR, "leads.csv")
OUTPUT_CSV = os.path.join(BASE_DIR, "scraped_leads.csv")
PROFILE_PATH = os.path.join(BASE_DIR, "profile.json")


def load_duration_default(default="3-6 Months"):
    if os.path.exists(PROFILE_PATH):
        try:
            with open(PROFILE_PATH, "r", encoding="utf-8") as f:
                return json.load(f).get("duration_default", default)
        except Exception:
            pass
    return default

SEARCH_QUERIES = [
    "Data Analytics Intern",
    "AI Intern",
    "Machine Learning Intern",
    "Data Science Intern",
    "Python Intern",
    "Software Engineering Intern",
    "Data Engineering Intern",
    "Backend Developer Intern",
    "Computer Vision Intern",
]
LOCATIONS = ["Selangor", "Kuala Lumpur", "Cyberjaya", "Putrajaya"]

EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
JOB_ID_REGEX = re.compile(r"/job/(\d+)")
DURATION_REGEX = re.compile(
    r"(?:\b\d+\s*(?:-|to|–)\s*\d+|\b(?:[2-9]|1[0-2]|14|24|26))\s*(?:month|months|mth|mths|week|weeks|bulan|minggu)\b",
    re.IGNORECASE,
)

AGENCY_KEYWORDS = (
    "agensi pekerjaan",
    "recruitfirst",
    "techstreet",
    "randstad",
    "robert walters",
    "hays",
    "adecco",
    "persolkelly",
    "kelly services",
    "michael page",
    "manpower",
    "jac recruitment",
    "talentvis",
    "staffing",
    "headhunt",
)

NON_TARGET_ROLE_KEYWORDS = (
    "marketing",
    "social media",
    "content creator",
    "graphic design",
    "video edit",
    "sales",
    "business development",
    "business operation",
    "human resource",
    "hrit",
    "helpdesk",
    "desktop support",
    "customer service",
    "live host",
    "e-commerce",
    "management trainee",
    "internship placement",
    "qa ",
    "quality assurance",
    "manual testing",
    "intern, testing",
    "product analysis",
    "vision inspection",
    "intern, audit",
    "audit intern",
    "finance intern",
    "risk management",
    "product control",
    "merchandising",
    "electrical engineering",
    "intern – production",
    "intern - production",
    "technical support",
    "it infrastructure",
    "governance and privacy",
    "personal assistant",
)

INTERN_TITLE_KEYWORDS = (
    "intern",
    "internship",
    "latihan industri",
    "industrial training",
    "apprentice",
    "trainee",
    "practicum",
    "student",
)

TECH_KEYWORDS = (
    "Python",
    "SQL",
    "Machine Learning",
    "Deep Learning",
    "LLM",
    "GenAI",
    "NLP",
    "Computer Vision",
    "OpenCV",
    "PyTorch",
    "TensorFlow",
    "Flask",
    "FastAPI",
    "Django",
    "Node.js",
    "JavaScript",
    "TypeScript",
    "React",
    "Databricks",
    "Power BI",
    "Tableau",
    "Docker",
    "AWS",
    "GCP",
    "Azure",
    "MySQL",
    "PostgreSQL",
)

EXCLUDED_EMAIL_DOMAINS = (
    "jobstreet",
    "seek.com",
    "sentry",
    "example",
    "noreply",
    "no-reply",
    "donotreply",
    "wixpress",
    "schema.org",
    "w3.org",
)

FIELDNAMES = [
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
    "Duration_Offered",
    "Sent_Date",
    "Last_FollowUp",
    "FollowUp_Count",
    "Message_ID",
    "Job_Status",
]


def normalize_company(name):
    cleaned = re.sub(r"\b(sdn\.?\s*bhd\.?|bhd\.?|pte\.?\s*ltd\.?|malaysia)\b", "", name.lower())
    return re.sub(r"[^a-z0-9]+", " ", cleaned).strip()


def normalize_role(title):
    return re.sub(r"[^a-z0-9]+", " ", title.lower()).strip()


def extract_job_id(url):
    m = JOB_ID_REGEX.search(url or "")
    return m.group(1) if m else ""


def clean_job_url(url):
    if not url:
        return ""
    job_id = extract_job_id(url)
    if job_id:
        return f"https://my.jobstreet.com/job/{job_id}"
    return url.split("#", 1)[0].split("?", 1)[0]


def is_recruitment_agency(company):
    c_low = company.lower()
    return any(k in c_low for k in AGENCY_KEYWORDS)


def is_relevant_intern_role(title):
    t_low = title.lower()
    if not any(k in t_low for k in INTERN_TITLE_KEYWORDS):
        return False
    if any(k in t_low for k in NON_TARGET_ROLE_KEYWORDS):
        return False
    return True


def load_existing_keys(csv_path=LEADS_CSV):
    job_ids = set()
    company_roles = set()
    if not os.path.exists(csv_path):
        return job_ids, company_roles
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            jid = extract_job_id(row.get("Channel", ""))
            if jid:
                job_ids.add(jid)
            comp = normalize_company(row.get("Company_Name", ""))
            role = normalize_role(row.get("Target_Role", ""))
            if comp and role:
                company_roles.add((comp, role))
    return job_ids, company_roles


def extract_job_signals(body_text):
    """Extract duration hints, tech stack keywords, valid emails, and expiry flags from job text."""
    text_low = body_text.lower()
    expired = any(
        phrase in text_low
        for phrase in (
            "no longer accepting applications",
            "this job has expired",
            "job is no longer available",
            "advertisement has expired",
        )
    )
    durations = []
    for m in DURATION_REGEX.findall(body_text):
        cleaned = " ".join(m.split())
        if cleaned.lower() not in [d.lower() for d in durations]:
            durations.append(cleaned)
        if len(durations) >= 2:
            break

    techs = []
    for kw in TECH_KEYWORDS:
        pattern = r"\b" + re.escape(kw) + r"\b"
        if re.search(pattern, body_text, re.IGNORECASE):
            techs.append(kw)
        if len(techs) >= 6:
            break

    found_emails = EMAIL_REGEX.findall(body_text)
    valid_emails = [
        e for e in found_emails
        if not any(x in e.lower() for x in EXCLUDED_EMAIL_DOMAINS)
        and not e.lower().endswith((".png", ".jpg", ".jpeg", ".svg", ".webp"))
    ]
    return {
        "expired": expired,
        "duration_hint": ", ".join(durations),
        "techs": ", ".join(techs),
        "hr_email": valid_emails[0] if valid_emails else "",
    }


def check_existing_leads_expiry(csv_path=LEADS_CSV):
    """Verify whether JobStreet URLs already inside leads.csv are still Active or Expired."""
    if not os.path.exists(csv_path):
        return
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if not rows:
        return

    job_rows = [r for r in rows if "jobstreet.com/job/" in r.get("Channel", "")]
    if not job_rows:
        return

    print(f"[*] Checking expiry status for {len(job_rows)} JobStreet links in leads.csv...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        )
        page = context.new_page()
        for r in job_rows:
            url = clean_job_url(r["Channel"])
            try:
                page.goto(url, timeout=20000)
                page.wait_for_timeout(1200)
                sig = extract_job_signals(page.locator("body").inner_text())
                r["Job_Status"] = "Expired" if sig["expired"] else "Active"
                print(f"    [{r['Job_Status']:7s}] {r['Company_Name']} | {r['Target_Role']}")
            except Exception as e:
                print(f"    [Unknown] {r['Company_Name']} ({e})")
        browser.close()

    fieldnames = list(rows[0].keys())
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)
    print("[✓] Updated Job_Status in leads.csv")


def scrape_jobstreet(max_cards=15, include_existing=False):
    existing_job_ids, existing_company_roles = load_existing_keys()
    results = []
    seen_job_ids = set()
    seen_company_roles = set()
    skipped_agency = 0
    skipped_role = 0
    skipped_existing = 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        )
        page = context.new_page()

        for query in SEARCH_QUERIES:
            for loc in LOCATIONS:
                slug_q = query.lower().replace(" ", "-")
                slug_l = loc.lower().replace(" ", "-")
                url = f"https://my.jobstreet.com/{slug_q}-jobs/in-{slug_l}"
                print(f"[*] Scanning: {url}", flush=True)
                try:
                    page.goto(url, timeout=30000)
                    page.wait_for_timeout(2500)

                    cards = page.locator("article[data-automation='normalJob']").all()
                    for card in cards[:max_cards]:
                        try:
                            title_el = card.locator("[data-automation='jobTitle']").first
                            comp_el = card.locator("[data-automation='jobCompany']").first
                            loc_el = card.locator("[data-automation='jobLocation']").first

                            title = title_el.inner_text().strip() if title_el.count() else ""
                            company = comp_el.inner_text().strip() if comp_el.count() else ""
                            location = loc_el.inner_text().strip() if loc_el.count() else loc
                            href = title_el.get_attribute("href") if title_el.count() else ""
                            raw_url = f"https://my.jobstreet.com{href}" if href and href.startswith("/") else href
                            clean_url = clean_job_url(raw_url)
                            job_id = extract_job_id(clean_url)

                            if not title or not company or company.lower() == "private advertiser":
                                continue
                            if is_recruitment_agency(company):
                                skipped_agency += 1
                                continue
                            if not is_relevant_intern_role(title):
                                skipped_role += 1
                                continue

                            cr_key = (normalize_company(company), normalize_role(title))
                            if (job_id and job_id in seen_job_ids) or cr_key in seen_company_roles:
                                continue
                            if not include_existing and (
                                (job_id and job_id in existing_job_ids) or cr_key in existing_company_roles
                            ):
                                skipped_existing += 1
                                continue

                            if job_id:
                                seen_job_ids.add(job_id)
                            seen_company_roles.add(cr_key)

                            signals = {"expired": False, "duration_hint": "", "techs": "", "hr_email": ""}
                            if clean_url:
                                detail_page = context.new_page()
                                try:
                                    detail_page.goto(clean_url, timeout=20000)
                                    detail_page.wait_for_timeout(1200)
                                    body_text = detail_page.locator("body").inner_text()
                                    signals = extract_job_signals(body_text)
                                except Exception:
                                    pass
                                finally:
                                    detail_page.close()

                            if signals["expired"]:
                                continue

                            notes_parts = [f"Scraped ({query})"]
                            if signals["duration_hint"]:
                                notes_parts.append(f"Posting duration: {signals['duration_hint']}")
                            if signals["techs"]:
                                notes_parts.append(f"Tech: {signals['techs']}")

                            results.append({
                                "Company_Name": company,
                                "Target_Role": title,
                                "Location": location,
                                "Lang_Pref": "EN",
                                "HR_Name": "Hiring Team",
                                "HR_Role": "Talent Acquisition",
                                "Company_Address": location,
                                "HR_Email": signals["hr_email"],
                                "Channel": clean_url,
                                "Status": "Ready" if signals["hr_email"] else "Pending Email",
                                "Notes": " | ".join(notes_parts),
                                "Duration_Offered": load_duration_default(),
                                "Sent_Date": "",
                                "Last_FollowUp": "",
                                "FollowUp_Count": "0",
                                "Message_ID": "",
                                "Job_Status": "Active",
                            })
                            print(
                                f"    + {company} | {title} | Dur: {signals['duration_hint'] or '-'} | Email: {signals['hr_email'] or 'None'}",
                                flush=True,
                            )
                        except Exception:
                            continue
                except Exception as e:
                    print(f"[!] Error loading {url}: {e}", flush=True)

        browser.close()

    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writeheader()
        writer.writerows(results)

    print(
        f"\n[SUCCESS] Saved {len(results)} NEW filtered leads to {OUTPUT_CSV} "
        f"(skipped: {skipped_existing} already in leads.csv, {skipped_agency} agency, {skipped_role} non-target)."
    )


def parse_args():
    parser = argparse.ArgumentParser(description="JobStreet Internship Lead Scraper (Klang Valley AI/Data/SE)")
    parser.add_argument("--max-cards", type=int, default=15, help="Max JobStreet cards per query/location (default: 15)")
    parser.add_argument("--include-existing", action="store_true", help="Include listings already present in leads.csv")
    parser.add_argument("--check-existing", action="store_true", help="Check if existing JobStreet URLs in leads.csv are still active")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if args.check_existing:
        check_existing_leads_expiry()
    else:
        scrape_jobstreet(max_cards=args.max_cards, include_existing=args.include_existing)
