import email
import hashlib
import html
import imaplib
import json
import os
import re
import smtplib
from datetime import datetime, timezone
from email.header import decode_header
from email.message import EmailMessage
from pathlib import Path

from bs4 import BeautifulSoup
from google import genai
from google.genai import types
import openpyxl
from pydantic import BaseModel, Field
import requests

# --- CONFIGURATION ---

GREENHOUSE_BOARDS = [
    "databricks",
    "razorpaysoftwareprivatelimited",
    "sigmoid",
    "commerceiq",
    "6sense",
    "konovo",
    "taketwo",
    "merqube",
    "zinier",
    "cognite",
    "metropolis",
    "capco",
    "stripe",
    "phonepe",
    "rubrik",
    "postman",
]

ASHBY_BOARDS = [
    "sarvam",
    "g2",
    "altimate",
    "rearc",
    "elevenlabs",
    "aiprise",
    "augrade",
    "genera",
    "overview",
]

LEVER_BOARDS = [
    "meesho",
    "cred",
    "paytm",
    "atlan",
]

GMAIL_ALERT_LABEL = "JobAlerts"
MAX_EMAILS_PER_RUN = 15

TITLE_KEYWORDS = [
    "data engineer",
    "azure data engineer",
    "data engineering",
    "databricks engineer",
    "databricks developer",
    "data platform engineer",
    "genai engineer",
    "gen ai data engineer",
    "ai data engineer",
]

EXCLUDE_TITLES = ["intern", "staff", "principal", "director", "manager", "lead"]

INDIA_LOCATIONS = [
    "india", "bengaluru", "bangalore", "hyderabad", "pune",
    "gurugram", "gurgaon", "noida", "delhi", "ncr", "chennai", "mumbai", "remote",
]

CANDIDATE_PROFILE = """
Experience: 3.5 years total as a Data Engineer (Python & Data Engineering, 1 year AI/ML).
Programming & Querying: Java, Python, SQL, PySpark.
Big Data & Streaming: Apache Spark, Structured Streaming, Apache Kafka, Debezium (CDC).
Cloud Services: Databricks (Delta Lake, Unity Catalog, Lakebridge), Azure (ADLS Gen2, Blob Storage, ADF, ACI, Azure Synapse), AWS S3.
Data Engineering: Batch & Real-Time Processing, Data Governance, Data Modeling, Cloud Infrastructure Migration.
Databases: SQL Server, MySQL, PostgreSQL, Delta Lake.
DevOps & CI/CD: Databricks Asset Bundles (DABs), GitHub Actions, Docker, Azure DevOps.
Certifications: Databricks Generative AI certified.
Notice Period: 30 days.
Avoid: Pure frontend/UI roles, pure ML research PhDs, or routine PLM maintenance/reporting-only roles.
"""

MIN_FIT_SCORE = 8
GEMINI_MODEL = "gemini-3.5-flash-lite"

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GMAIL_ADDRESS = os.getenv("GMAIL_ADDRESS", "")
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")

TRACKER_FILE = Path("job_tracker.json")
PARTNERS_FILE = Path("Databricks Partners.xlsx")
gemini_client = genai.Client(api_key=GEMINI_API_KEY) if GEMINI_API_KEY else None

COMPANY_SUFFIX_RE = re.compile(
    r"\b(hq|inc|llc|ltd|limited|pvt|private|corp|corporation|gmbh|sa|sas|pte|pty|co|llp|"
    r"technologies|technology|consulting|solutions|services|group|analytics|software|systems|india)\b",
    re.IGNORECASE,
)


# --- STRUCTURED OUTPUT SCHEMAS ---

class ExtractedJob(BaseModel):
    company: str = Field(description="Company name.")
    title: str = Field(description="Job title.")
    location: str = Field(description="Job location, or 'India' if unspecified.")
    url: str = Field(description="Direct apply or job posting URL from the email, or empty string.")
    snippet: str = Field(description="Brief description, skills, or experience range mentioned.")


class ExtractedEmailJobs(BaseModel):
    jobs: list[ExtractedJob] = Field(description="All distinct job postings found in the alert email.")


class JobEvaluation(BaseModel):
    score: int = Field(description="Fit score from 1 to 10 based on stack and 3-5 YoE alignment.")
    matching_skills: list[str] = Field(description="Overlapping skills from the candidate profile.")
    missing_skills: list[str] = Field(description="Major required skills the candidate lacks.")
    summary: str = Field(description="One concise sentence explaining the fit.")
    tailored_bullets: list[str] = Field(
        description="2 short resume bullet angles to highlight for this specific role."
    )
    outreach_note: str = Field(
        description="A concise 2-sentence recruiter message highlighting relevant stack and 30-day notice."
    )


# --- DATABRICKS PARTNER MATCHING ---

def normalize_company_name(name: str) -> str:
    """Strips parentheticals, legal suffixes, and punctuation for reliable matching."""
    if not name:
        return ""
    cleaned = re.sub(r"\(.*?\)", " ", str(name))
    cleaned = COMPANY_SUFFIX_RE.sub(" ", cleaned)
    return re.sub(r"[^a-z0-9]", "", cleaned.lower())


def load_databricks_partners() -> dict[str, str]:
    """Loads Databricks Partners.xlsx into a {normalized_name: tier} lookup dict."""
    partners: dict[str, str] = {}
    if not PARTNERS_FILE.exists():
        print(f"Partner file '{PARTNERS_FILE}' not found; skipping partner boost.")
        return partners

    valid_tiers = {"Gold", "Silver", "Bronze"}
    tier_rank = {"Gold": 3, "Silver": 2, "Bronze": 1, "Official": 0}

    try:
        wb = openpyxl.load_workbook(PARTNERS_FILE, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = [str(c).strip().lower() if c else "" for c in next(rows, [])]

        name_idx = header.index("partner name") if "partner name" in header else 0
        tier_idx = header.index("tier") if "tier" in header else 1

        for row in rows:
            if not row or len(row) <= name_idx or not row[name_idx]:
                continue
            raw_name = str(row[name_idx]).strip()
            raw_tier = str(row[tier_idx]).strip() if len(row) > tier_idx and row[tier_idx] else ""
            tier = raw_tier if raw_tier in valid_tiers else "Official"

            keys = {normalize_company_name(raw_name)}
            if "formerly known as" in raw_name.lower():
                alias = re.split(r"formerly known as", raw_name, flags=re.IGNORECASE)[-1]
                keys.add(normalize_company_name(alias))

            for key in keys:
                if len(key) < 3:
                    continue
                if key not in partners or tier_rank[tier] > tier_rank[partners[key]]:
                    partners[key] = tier

        wb.close()
        print(f"Loaded {len(partners)} normalized Databricks partner keys from {PARTNERS_FILE}.")
    except Exception as exc:
        print(f"Failed to load {PARTNERS_FILE}: {exc}")

    return partners


def match_databricks_partner(company: str, partners: dict[str, str]) -> tuple[bool, str | None]:
    """Checks if a job's company name matches an official Databricks partner."""
    norm = normalize_company_name(company)
    if len(norm) < 3:
        return False, None
    if norm in partners:
        return True, partners[norm]
    return False, None


# --- HELPERS ---

def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def clean_html(raw_html: str) -> str:
    if not raw_html:
        return ""
    return BeautifulSoup(html.unescape(raw_html), "html.parser").get_text(" ", strip=True)


def html_to_text_with_links(raw_html: str) -> str:
    """Converts alert email HTML to plain text while preserving clickable job URLs."""
    soup = BeautifulSoup(html.unescape(raw_html), "html.parser")
    for tag in soup(["script", "style", "img"]):
        tag.decompose()
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        label = a.get_text(" ", strip=True)
        if href.startswith("http") and label:
            a.replace_with(f"{label} ({href})")
    return re.sub(r"\s+", " ", soup.get_text(" ", strip=True))


def decode_mime_header(value: str | None) -> str:
    if not value:
        return ""
    parts = decode_header(value)
    decoded = []
    for text, charset in parts:
        if isinstance(text, bytes):
            decoded.append(text.decode(charset or "utf-8", errors="replace"))
        else:
            decoded.append(text)
    return "".join(decoded)


def matches_title(title: str) -> bool:
    t = title.lower()
    return any(k in t for k in TITLE_KEYWORDS) and not any(e in t for e in EXCLUDE_TITLES)


def matches_location(location: str) -> bool:
    loc = (location or "").lower()
    return any(k in loc for k in INDIA_LOCATIONS)


def matches_experience_3_to_5(text: str) -> bool:
    matches = re.findall(r"(\d+)\s*(?:\+|plus|[-–to]+\s*(\d+))?\s*(?:years|yrs)", text.lower())
    if not matches:
        return True
    for low_str, high_str in matches:
        low = int(low_str)
        high = int(high_str) if high_str else low
        if 2 <= low <= 5 and high >= 3:
            return True
    return False


def load_tracker() -> dict:
    if TRACKER_FILE.exists():
        return json.loads(TRACKER_FILE.read_text())
    return {}


def save_tracker(data: dict) -> None:
    TRACKER_FILE.write_text(json.dumps(data, indent=2))


# --- INGESTION: GREENHOUSE, ASHBY, LEVER & GMAIL IMAP ---

def fetch_greenhouse(token: str) -> tuple[list[dict], bool]:
    url = f"https://boards-api.greenhouse.io/v1/boards/{token}/jobs?content=true"
    jobs = []
    try:
        resp = requests.get(url, timeout=15)
        if resp.status_code != 200:
            return jobs, False
        for item in resp.json().get("jobs", []):
            title = item.get("title", "")
            location = (item.get("location") or {}).get("name", "Unknown")
            description = clean_html(item.get("content", ""))
            if (
                matches_title(title)
                and matches_location(location)
                and matches_experience_3_to_5(description)
            ):
                jobs.append({
                    "id": f"gh_{token}_{item['id']}",
                    "source": "Greenhouse",
                    "board_key": f"gh_{token}",
                    "company": token.capitalize(),
                    "title": title,
                    "location": location,
                    "url": item.get("absolute_url", ""),
                    "description": description,
                })
        return jobs, True
    except requests.RequestException as exc:
        print(f"Greenhouse error ({token}): {exc}")
        return jobs, False


def fetch_ashby(slug: str) -> tuple[list[dict], bool]:
    url = f"https://api.ashbyhq.com/posting-api/job-board/{slug}"
    jobs = []
    try:
        resp = requests.get(url, timeout=15)
        if resp.status_code != 200:
            return jobs, False
        for item in resp.json().get("jobs", []):
            title = item.get("title", "")
            location = item.get("location", "Unknown")
            description = clean_html(item.get("descriptionHtml", "")) or item.get("descriptionPlain", "")
            if (
                matches_title(title)
                and matches_location(location)
                and matches_experience_3_to_5(description)
            ):
                jobs.append({
                    "id": f"ab_{slug}_{item['id']}",
                    "source": "Ashby",
                    "board_key": f"ab_{slug}",
                    "company": slug.capitalize(),
                    "title": title,
                    "location": location,
                    "url": item.get("jobUrl", ""),
                    "description": description,
                })
        return jobs, True
    except requests.RequestException as exc:
        print(f"Ashby error ({slug}): {exc}")
        return jobs, False


def fetch_lever(company: str) -> tuple[list[dict], bool]:
    url = f"https://api.lever.co/v0/postings/{company}?mode=json"
    jobs = []
    try:
        resp = requests.get(url, timeout=15)
        if resp.status_code != 200:
            return jobs, False
        for item in resp.json():
            title = item.get("text", "")
            location = (item.get("categories") or {}).get("location", "Unknown")
            description = item.get("descriptionPlain", "") + " " + " ".join(
                lst.get("content", "") for lst in item.get("lists", [])
            )
            if (
                matches_title(title)
                and matches_location(location)
                and matches_experience_3_to_5(description)
            ):
                jobs.append({
                    "id": f"lv_{company}_{item['id']}",
                    "source": "Lever",
                    "board_key": f"lv_{company}",
                    "company": company.capitalize(),
                    "title": title,
                    "location": location,
                    "url": item.get("hostedUrl", ""),
                    "description": description,
                })
        return jobs, True
    except requests.RequestException as exc:
        print(f"Lever error ({company}): {exc}")
        return jobs, False


def detect_portal_source(sender: str) -> str:
    s = sender.lower()
    if "naukri" in s:
        return "Naukri (Email)"
    if "instahyre" in s:
        return "Instahyre (Email)"
    if "linkedin" in s:
        return "LinkedIn (Email)"
    if "hirist" in s:
        return "Hirist (Email)"
    if "wellfound" in s or "angel.co" in s:
        return "Wellfound (Email)"
    return "JobAlert (Email)"


def extract_jobs_from_email_with_gemini(sender: str, subject: str, body_text: str) -> list[ExtractedJob]:
    if not gemini_client:
        return []
    prompt = (
        f"Extract all individual job listings from this job alert email.\n"
        f"Ignore unsubscribe links, privacy links, and promotional footers.\n\n"
        f"FROM: {sender}\nSUBJECT: {subject}\nCONTENT:\n{body_text[:12000]}"
    )
    try:
        response = gemini_client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=ExtractedEmailJobs,
                temperature=0.1,
            ),
        )
        return ExtractedEmailJobs.model_validate_json(response.text).jobs
    except Exception as exc:
        print(f"Gemini email extraction error ({subject}): {exc}")
        return []


def fetch_gmail_job_alerts() -> list[dict]:
    """Reads unread emails from GMAIL_ALERT_LABEL using BODY.PEEK[] and marks them read after parsing."""
    if not (GMAIL_ADDRESS and GMAIL_APP_PASSWORD and gemini_client):
        print("Gmail or Gemini credentials missing; skipping Gmail IMAP alerts.")
        return []

    jobs = []
    mail = None
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com")
        mail.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
        status, _ = mail.select(f'"{GMAIL_ALERT_LABEL}"')
        if status != "OK":
            print(f"Gmail label '{GMAIL_ALERT_LABEL}' not found. Create it in Gmail first.")
            return []

        status, data = mail.search(None, "UNSEEN")
        if status != "OK" or not data[0]:
            return []

        msg_ids = data[0].split()[-MAX_EMAILS_PER_RUN:]
        for msg_id in msg_ids:
            res, msg_data = mail.fetch(msg_id, "(BODY.PEEK[])")
            if res != "OK" or not msg_data or not isinstance(msg_data[0], tuple):
                continue

            msg = email.message_from_bytes(msg_data[0][1])
            sender = decode_mime_header(msg.get("From"))
            subject = decode_mime_header(msg.get("Subject"))
            source_label = detect_portal_source(sender)

            html_body, plain_body = "", ""
            if msg.is_multipart():
                for part in msg.walk():
                    ctype = part.get_content_type()
                    if ctype == "text/html" and not html_body:
                        payload = part.get_payload(decode=True)
                        if payload:
                            html_body = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
                    elif ctype == "text/plain" and not plain_body:
                        payload = part.get_payload(decode=True)
                        if payload:
                            plain_body = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
            else:
                payload = msg.get_payload(decode=True)
                if payload:
                    raw = payload.decode(msg.get_content_charset() or "utf-8", errors="replace")
                    if msg.get_content_type() == "text/html":
                        html_body = raw
                    else:
                        plain_body = raw

            body_text = html_to_text_with_links(html_body) if html_body else plain_body
            if not body_text.strip():
                mail.store(msg_id, "+FLAGS", "\\Seen")
                continue

            extracted = extract_jobs_from_email_with_gemini(sender, subject, body_text)
            for item in extracted:
                if matches_title(item.title) and matches_experience_3_to_5(item.snippet):
                    dedupe_key = f"{item.company.lower()}|{item.title.lower()}|{item.location.lower()}"
                    short_hash = hashlib.md5(dedupe_key.encode()).hexdigest()[:12]
                    jobs.append({
                        "id": f"em_{short_hash}",
                        "source": source_label,
                        "board_key": "gmail_alerts",
                        "company": item.company or "Unknown",
                        "title": item.title,
                        "location": item.location or "India",
                        "url": item.url,
                        "description": item.snippet,
                    })

            mail.store(msg_id, "+FLAGS", "\\Seen")

        return jobs
    except Exception as exc:
        print(f"Gmail IMAP error: {exc}")
        return jobs
    finally:
        if mail is not None:
            try:
                mail.logout()
            except Exception:
                pass


# --- LLM SCORING & TAILORING ---

def evaluate_job_with_gemini(job: dict) -> dict:
    if not gemini_client:
        return {
            "score": 8,
            "matching_skills": [],
            "missing_skills": [],
            "summary": "GEMINI_API_KEY not set; bypassed LLM scoring.",
            "tailored_bullets": [],
            "outreach_note": "",
        }

    prompt = (
        f"Score this job against the candidate profile for a 3-5 YoE Data Engineer in India.\n"
        f"Note: If the description is a short snippet (e.g., from an email alert), "
        f"score based on available signals without penalizing missing details.\n\n"
        f"CANDIDATE PROFILE:\n{CANDIDATE_PROFILE}\n\n"
        f"SOURCE: {job['source']}\n"
        f"COMPANY: {job['company']}\n"
        f"TITLE: {job['title']}\n"
        f"LOCATION: {job['location']}\n"
        f"DESCRIPTION:\n{job['description'][:8000]}"
    )

    try:
        response = gemini_client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=JobEvaluation,
                temperature=0.2,
            ),
        )
        return JobEvaluation.model_validate_json(response.text).model_dump()
    except Exception as exc:
        print(f"Gemini error for {job['id']}: {exc}")
        return {
            "score": 0,
            "matching_skills": [],
            "missing_skills": [],
            "summary": f"Scoring failed: {exc}",
            "tailored_bullets": [],
            "outreach_note": "",
        }


# --- EMAIL ALERT ---

def send_digest_email(top_matches: list[tuple[dict, dict]]) -> None:
    if not top_matches:
        return

    partner_count = sum(1 for job, _ in top_matches if job.get("is_databricks_partner"))
    partner_tag = f" ({partner_count} Databricks Partner)" if partner_count else ""
    subject = f"[Job Agent] {len(top_matches)} New High-Fit Data Engineer Match(es){partner_tag}"

    sections = []
    for job, ev in top_matches:
        bullets = "\n".join(f"  - {b}" for b in ev.get("tailored_bullets", []))
        badge = ""
        if job.get("is_databricks_partner"):
            tier = job.get("partner_tier") or "Official"
            badge = f"★ PRIORITY: OFFICIAL DATABRICKS PARTNER ({tier}) [+1 Boost Applied]\n"

        sections.append(
            f"========================================\n"
            f"{badge}"
            f"[{ev['score']}/10] {job['title']} — {job['company']}\n"
            f"Location: {job['location']} | Source: {job['source']}\n"
            f"Apply: {job['url'] or 'See original alert email'}\n\n"
            f"Why it fits: {ev['summary']}\n"
            f"Matching Stack: {', '.join(ev['matching_skills']) or 'N/A'}\n"
            f"Gaps: {', '.join(ev['missing_skills']) or 'None'}\n\n"
            f"Resume Angles to Highlight:\n{bullets or '  - N/A'}\n\n"
            f"Recruiter Note:\n{ev.get('outreach_note', 'N/A')}\n"
        )

    body = "\n".join(sections)
    print(f"\n{subject}\n{body}")

    if GMAIL_ADDRESS and GMAIL_APP_PASSWORD:
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = GMAIL_ADDRESS
        msg["To"] = GMAIL_ADDRESS
        msg.set_content(body)
        try:
            with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
                smtp.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
                smtp.send_message(msg)
            print("Email digest sent successfully.")
        except Exception as exc:
            print(f"Email send failed: {exc}")


# --- MAIN AGENT LOOP ---

def main() -> None:
    tracker = load_tracker()
    partners_map = load_databricks_partners()
    current_ts = now_iso()

    fetched_jobs = []
    successful_ats_boards = set()
    live_ats_ids = set()

    # 1. Poll Greenhouse, Ashby & Lever
    for token in GREENHOUSE_BOARDS:
        jobs, ok = fetch_greenhouse(token)
        if ok:
            successful_ats_boards.add(f"gh_{token}")
            fetched_jobs.extend(jobs)
            live_ats_ids.update(j["id"] for j in jobs)

    for slug in ASHBY_BOARDS:
        jobs, ok = fetch_ashby(slug)
        if ok:
            successful_ats_boards.add(f"ab_{slug}")
            fetched_jobs.extend(jobs)
            live_ats_ids.update(j["id"] for j in jobs)

    for company in LEVER_BOARDS:
        jobs, ok = fetch_lever(company)
        if ok:
            successful_ats_boards.add(f"lv_{company}")
            fetched_jobs.extend(jobs)
            live_ats_ids.update(j["id"] for j in jobs)

    # 2. Poll Gmail JobAlerts (Naukri, Instahyre, LinkedIn, Hirist, Wellfound)
    fetched_jobs.extend(fetch_gmail_job_alerts())

    top_matches = []
    new_count = 0

    # 3. Score only unseen jobs & apply Databricks Partner +1 boost
    for job in fetched_jobs:
        jid = job["id"]
        if jid not in tracker:
            is_partner, partner_tier = match_databricks_partner(job["company"], partners_map)
            job["is_databricks_partner"] = is_partner
            job["partner_tier"] = partner_tier

            ev = evaluate_job_with_gemini(job)
            raw_score = ev["score"]
            if is_partner and raw_score > 0:
                ev["score"] = min(10, raw_score + 1)

            job_meta = {k: v for k, v in job.items() if k != "description"}
            tracker[jid] = {
                **job_meta,
                "status": "open",
                "first_seen": current_ts,
                "last_seen": current_ts,
                "closed_at": None,
                "fit_score": ev["score"],
                "raw_fit_score": raw_score,
                "fit_summary": ev["summary"],
            }
            new_count += 1
            if ev["score"] >= MIN_FIT_SCORE:
                top_matches.append((job, ev))
            else:
                print(f"[SKIPPED {ev['score']}/10] {job['company']} - {job['title']}")
        else:
            tracker[jid]["last_seen"] = current_ts

    # 4. Mark closed ATS roles for velocity tracking
    closed_count = 0
    for jid, rec in tracker.items():
        if (
            rec.get("status") == "open"
            and rec.get("board_key") in successful_ats_boards
            and jid not in live_ats_ids
        ):
            rec["status"] = "closed"
            rec["closed_at"] = current_ts
            closed_count += 1

    # Sort by boosted score descending, with Databricks Partners prioritized on ties
    top_matches.sort(
        key=lambda pair: (pair[1]["score"], pair[0].get("is_databricks_partner", False)),
        reverse=True,
    )
    send_digest_email(top_matches)

    save_tracker(tracker)
    print(f"\nRun complete: {new_count} new evaluated, {len(top_matches)} emailed, {closed_count} ATS roles closed.")


if __name__ == "__main__":
    main()