import hashlib
import json
import os
import smtplib
import time
from datetime import datetime, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import openpyxl
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GMAIL_ADDRESS = os.getenv("GMAIL_ADDRESS", "")
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")

GEMINI_MODEL = "gemini-3.5-flash-lite"
EXCEL_FILE = Path("Databricks Partners.xlsx")
TRACKER_FILE = Path("job_tracker.json")
RESUME_FILE = Path("resume.txt")

BATCH_SIZE = 10          # Partners per grounded search call
MIN_FIT_SCORE = 8        # Only email 8+/10 matches
MAX_PARTNERS_PER_RUN = 150  # Cap daily search calls (~15 grounded calls/day)

CANDIDATE_PROFILE = (
    RESUME_FILE.read_text(encoding="utf-8")
    if RESUME_FILE.exists()
    else (
        "3.5 YoE Azure Data Engineer in India (Bengaluru preferred / Remote India). "
        "Core stack: Python, PySpark, SQL, Apache Kafka, Databricks, Azure Data Factory, "
        "ADLS, Delta Lake. Target roles: Data Engineer, Azure Data Engineer, Databricks Engineer, "
        "Data Platform Engineer, AI Data Engineer (2–5 YoE). Exclude Analytics Engineer / pure BI."
    )
)


class PartnerJob(BaseModel):
    company: str = Field(description="Exact partner company name.")
    title: str = Field(description="Exact job title.")
    location: str = Field(description="Job location in India (e.g., Bengaluru, Hyderabad, Remote India).")
    url: str = Field(description="Direct official career page or job posting URL.")
    experience: str = Field(description="Required years of experience if mentioned, else 'Unspecified'.")
    fit_score: int = Field(description="1-10 match score against the candidate profile.")
    reason: str = Field(description="1-sentence explanation of why this role matches.")


class PartnerJobBatch(BaseModel):
    jobs: list[PartnerJob] = Field(
        description="Currently open, verified India Data/Azure/Databricks Engineer roles found via Search."
    )


def load_partners(path: Path) -> list[tuple[str, str]]:
    """Returns list of (company_name, tier) from Databricks Partners.xlsx."""
    if not path.exists():
        print(f"ERROR: {path} not found.")
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    seen = {}
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                name = str(row[0]).strip()
                tier = str(row[1]).strip() if len(row) > 1 and row[1] else sheet.title
                if name and name.lower() not in seen:
                    seen[name.lower()] = (name, tier)
    return list(seen.values())[:MAX_PARTNERS_PER_RUN]


def load_tracker() -> dict:
    if TRACKER_FILE.exists():
        try:
            return json.loads(TRACKER_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_tracker(tracker: dict) -> None:
    TRACKER_FILE.write_text(json.dumps(tracker, indent=2), encoding="utf-8")


def make_job_id(company: str, title: str, url: str) -> str:
    key = url.strip().lower() if url.startswith("http") else f"{company.lower()}|{title.lower()}"
    return "partner_" + hashlib.sha256(key.encode("utf-8")).hexdigest()[:16]


def search_partner_batch(client: genai.Client, batch: list[tuple[str, str]]) -> list[PartnerJob]:
    company_list = ", ".join(name for name, _ in batch)
    prompt = (
        f"Search the official career websites and active job boards for these Databricks Partner companies: "
        f"{company_list}.\n\n"
        f"Find ONLY currently open job postings in India (Bengaluru, Hyderabad, Pune, Chennai, NCR, or Remote India) "
        f"matching this candidate:\n{CANDIDATE_PROFILE}\n\n"
        f"Rules:\n"
        f"1. Only include roles with a real, direct job posting URL found in search results.\n"
        f"2. Skip Analytics Engineer, pure BI, Intern, or Senior/Staff/Principal roles requiring 7+ YoE.\n"
        f"3. Do NOT invent or guess URLs. If no matching open roles are found for a company, omit it."
    )

    try:
        resp = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=types.GenerateContentConfig(
                tools=[types.Tool(google_search=types.GoogleSearch())],
                response_mime_type="application/json",
                response_schema=PartnerJobBatch,
                temperature=0.1,
            ),
        )
        return PartnerJobBatch.model_validate_json(resp.text).jobs
    except Exception as e:
        print(f"Batch search failed for [{company_list[:60]}...]: {e}")
        return []


def send_email_digest(matches: list[dict]) -> None:
    if not (GMAIL_ADDRESS and GMAIL_APP_PASSWORD and matches):
        return

    rows = []
    for m in sorted(matches, key=lambda x: x["fit_score"], reverse=True):
        tier_badge = f" [{m['partner_tier']}]" if m.get("partner_tier") else ""
        rows.append(
            f"<li style='margin-bottom:14px;'>"
            f"<b>{m['fit_score']}/10</b> — <a href='{m['url']}'><b>{m['title']}</b></a> "
            f"@ <b>{m['company']}</b>{tier_badge} ({m['location']})<br>"
            f"<span style='color:#444;'>{m['reason']}</span>"
            f"</li>"
        )

    html_body = (
        f"<h3>Daily Databricks Partner Career Search ({len(matches)} New Match(es))</h3>"
        f"<ol>{''.join(rows)}</ol>"
    )

    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"[Job Agent - Partners] {len(matches)} New Databricks Partner Role(s)"
    msg["From"] = GMAIL_ADDRESS
    msg["To"] = GMAIL_ADDRESS
    msg.attach(MIMEText(html_body, "html"))

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
            server.sendmail(GMAIL_ADDRESS, GMAIL_ADDRESS, msg.as_string())
        print("Partner email digest sent successfully.")
    except Exception as e:
        print(f"Email send failed: {e}")


def main() -> None:
    if not GEMINI_API_KEY:
        print("ERROR: GEMINI_API_KEY not set.")
        return

    partners = load_partners(EXCEL_FILE)
    if not partners:
        return

    tier_lookup = {name.lower(): tier for name, tier in partners}
    tracker = load_tracker()
    client = genai.Client(api_key=GEMINI_API_KEY)
    now_iso = datetime.now(timezone.utc).isoformat()

    new_matches = []
    total_found = 0

    print(f"Starting daily search across {len(partners)} Databricks partners in batches of {BATCH_SIZE}...")

    for i in range(0, len(partners), BATCH_SIZE):
        batch = partners[i : i + BATCH_SIZE]
        jobs = search_partner_batch(client, batch)
        total_found += len(jobs)

        for job in jobs:
            if not job.url.startswith("http"):
                continue

            jid = make_job_id(job.company, job.title, job.url)
            if jid in tracker:
                tracker[jid]["last_seen"] = now_iso
                continue

            tier = tier_lookup.get(job.company.lower(), "Databricks Partner")
            boosted_score = min(10, job.fit_score + 1)

            record = {
                "company": job.company,
                "title": job.title,
                "location": job.location,
                "url": job.url,
                "source": "partner_google_search",
                "partner_tier": tier,
                "status": "open",
                "first_seen": now_iso,
                "last_seen": now_iso,
                "closed_at": None,
                "fit_score": boosted_score,
                "raw_fit_score": job.fit_score,
                "reason": job.reason,
            }
            tracker[jid] = record

            if boosted_score >= MIN_FIT_SCORE:
                new_matches.append(record)
                print(f"  [MATCH {boosted_score}/10] {job.title} @ {job.company} ({job.location})")
            else:
                print(f"  [SKIPPED {boosted_score}/10] {job.title} @ {job.company}")

        time.sleep(2)

    save_tracker(tracker)
    send_email_digest(new_matches)
    print(f"Partner search complete: {total_found} found, {len(new_matches)} new 8+/10 emailed.")


if __name__ == "__main__":
    main()