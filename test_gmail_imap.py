import email
import html
import imaplib
import os
import re
from email.header import decode_header

from bs4 import BeautifulSoup
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

GMAIL_ADDRESS = os.getenv("GMAIL_ADDRESS", "")
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GMAIL_ALERT_LABEL = "JobAlerts"
GEMINI_MODEL = "gemini-3.5-flash-lite"


class ExtractedJob(BaseModel):
    company: str = Field(description="Company name.")
    title: str = Field(description="Job title.")
    location: str = Field(description="Job location, or 'India' if unspecified.")
    url: str = Field(description="Direct apply or job posting URL, or empty string.")
    snippet: str = Field(description="Brief description, skills, or experience range.")


class ExtractedEmailJobs(BaseModel):
    jobs: list[ExtractedJob] = Field(description="All distinct job postings found in the email.")


def decode_mime_header(value: str | None) -> str:
    if not value:
        return ""
    parts = decode_header(value)
    return "".join(
        text.decode(charset or "utf-8", errors="replace") if isinstance(text, bytes) else text
        for text, charset in parts
    )


def html_to_text_with_links(raw_html: str) -> str:
    soup = BeautifulSoup(html.unescape(raw_html), "html.parser")
    for tag in soup(["script", "style", "img"]):
        tag.decompose()
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        label = a.get_text(" ", strip=True)
        if href.startswith("http") and label:
            a.replace_with(f"{label} ({href})")
    return re.sub(r"\s+", " ", soup.get_text(" ", strip=True))


def main() -> None:
    if not (GMAIL_ADDRESS and GMAIL_APP_PASSWORD):
        print("ERROR: Set GMAIL_ADDRESS and GMAIL_APP_PASSWORD environment variables first.")
        return

    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    try:
        mail.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
        print(f"Login successful for {GMAIL_ADDRESS}\n")

        # 1. Verify JobAlerts label exists
        status, _ = mail.select(f'"{GMAIL_ALERT_LABEL}"', readonly=True)
        if status != "OK":
            print(f"Label '{GMAIL_ALERT_LABEL}' not found. Available labels:")
            _, labels = mail.list()
            for lbl in labels or []:
                print(" -", lbl.decode(errors="replace"))
            return

        # 2. Check unread emails first; fall back to all emails in JobAlerts
        _, unseen_data = mail.search(None, "UNSEEN")
        unseen_ids = unseen_data[0].split() if unseen_data and unseen_data[0] else []
        print(f"Found {len(unseen_ids)} UNSEEN email(s) in '{GMAIL_ALERT_LABEL}'.")

        target_ids = unseen_ids
        if not target_ids:
            _, all_data = mail.search(None, "ALL")
            target_ids = all_data[0].split() if all_data and all_data[0] else []
            print(f"No unread emails; falling back to latest of {len(target_ids)} total email(s).")

        if not target_ids:
            print("No emails found in JobAlerts yet. Forward a job alert there and re-run.")
            return

        # 3. Peek at the latest email without marking it read
        latest_id = target_ids[-1]
        _, msg_data = mail.fetch(latest_id, "(BODY.PEEK[])")
        msg = email.message_from_bytes(msg_data[0][1])

        sender = decode_mime_header(msg.get("From"))
        subject = decode_mime_header(msg.get("Subject"))
        print(f"\nLatest Email:\n  From: {sender}\n  Subject: {subject}")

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
        print(f"\nCleaned Preview (first 400 chars):\n{body_text[:400]}...\n")

        # 4. Optional Gemini extraction test
        if GEMINI_API_KEY and body_text.strip():
            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = (
                f"Extract all individual job listings from this job alert email.\n"
                f"FROM: {sender}\nSUBJECT: {subject}\nCONTENT:\n{body_text[:12000]}"
            )
            resp = client.models.generate_content(
                model=GEMINI_MODEL,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=ExtractedEmailJobs,
                    temperature=0.1,
                ),
            )
            extracted = ExtractedEmailJobs.model_validate_json(resp.text).jobs
            print(f"Gemini extracted {len(extracted)} job(s):")
            for j in extracted:
                print(f" - {j.title} @ {j.company} ({j.location}) -> {j.url}")
        else:
            print("GEMINI_API_KEY not set; skipped Gemini extraction test.")
    finally:
        try:
            mail.logout()
        except Exception:
            pass


if __name__ == "__main__":
    main()