"""Extract selected fields from resume attachments in a local Outlook folder.

This script processes files locally. Review the exported workbook because
resume field extraction is heuristic and can be incorrect.
"""
import os
import re
import sys
from pathlib import Path

import win32com.client
import pdfplumber
from docx import Document
import pandas as pd
import spacy


try:
    nlp = spacy.load("en_core_web_sm")
except OSError as exc:
    raise SystemExit(
        "Missing spaCy model. Install it with: "
        "python -m spacy download en_core_web_sm"
    ) from exc


DESKTOP = Path.home() / "Desktop"
DOWNLOAD_FOLDER = Path(os.getenv("RESUME_DOWNLOAD_FOLDER", DESKTOP / "ResumeDownloads"))
EXCEL_OUTPUT_PATH = Path(os.getenv("RESUME_EXCEL_OUTPUT", DESKTOP / "extracted_resumes.xlsx"))
OUTLOOK_FOLDER_NAME = os.getenv("RESUME_OUTLOOK_FOLDER", "Test")

NAME_JUNK = ("@", "http", "www.", "curriculum vitae", "resume", "phone",
             "email", "address", "linkedin", "github")
BULLETS = ("•", "-", "*", "●", "▪", "◦", "‣")
EXPERIENCE_HEADERS = ("experience", "employment history", "work history",
                      "professional experience", "career history")
COMPANY_SKIP = ("university", "college", "school", "institute", "btech",
                "b.tech", "curriculum", "resume", "objective", "summary",
                "skills", "education", "certification", "project")
KNOWN_CITIES = {
    "chennai", "bangalore", "bengaluru", "mumbai", "delhi", "new delhi",
    "hyderabad", "pune", "kolkata", "ahmedabad", "coimbatore", "kochi",
    "trivandrum", "thiruvananthapuram", "madurai", "noida", "gurgaon",
    "gurugram", "jaipur", "lucknow", "chandigarh", "nagpur", "indore",
    "surat", "vadodara", "mysore", "mangalore", "salem", "trichy",
    "tiruchirappalli", "vizag", "visakhapatnam", "bhopal", "patna",
    "raipur", "ranchi", "bhubaneswar", "guwahati", "dehradun",
    "new york", "london", "singapore", "dubai", "san francisco", "toronto"
}
CITY_PATTERN = re.compile(
    r"\b(" + "|".join(
        re.escape(city) for city in sorted(KNOWN_CITIES, key=len, reverse=True)
    ) + r")\b",
    re.IGNORECASE
)
LOCATION_LABEL = re.compile(
    r"(?:Location|Current Location|Address|City|Based in)\s*[:\-]\s*([A-Za-z][A-Za-z .,]{1,50})",
    re.IGNORECASE
)


def extract_text_from_pdf(path: str) -> str:
    parts = []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    parts.append(page_text)
    except Exception as exc:
        print(f"Could not read PDF {Path(path).name}: {exc}")
    return "\n".join(parts)


def extract_text_from_docx(path: str) -> str:
    try:
        doc = Document(path)
        parts = [p.text for p in doc.paragraphs if p.text]
        for table in doc.tables:
            for row in table.rows:
                parts.extend(cell.text for cell in row.cells if cell.text)
        return "\n".join(parts)
    except Exception as exc:
        print(f"Could not read DOCX {Path(path).name}: {exc}")
        return ""


_word_app = None


def get_word_app():
    global _word_app
    if _word_app is None:
        _word_app = win32com.client.Dispatch("Word.Application")
        _word_app.Visible = False
    return _word_app


def close_word_app() -> None:
    global _word_app
    if _word_app is not None:
        try:
            _word_app.Quit()
        except Exception:
            pass
        _word_app = None


def extract_text_from_doc(path: str) -> str:
    try:
        word = get_word_app()
        document = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        try:
            return document.Content.Text
        finally:
            document.Close(False)
    except Exception as exc:
        print(f"Could not read DOC {Path(path).name}: {exc}")
        return ""


def extract_text(path: str) -> str:
    extension = Path(path).suffix.lower()
    if extension == ".pdf":
        return extract_text_from_pdf(path)
    if extension == ".docx":
        return extract_text_from_docx(path)
    if extension == ".doc":
        return extract_text_from_doc(path)
    print(f"Unsupported file type, skipping: {Path(path).name}")
    return ""


def extract_phone(text: str) -> str:
    candidates = re.findall(r"(\+?\d[\d\-.\s()]{7,}\d)", text)
    for candidate in candidates:
        digits = re.sub(r"\D", "", candidate)
        if 10 <= len(digits) <= 13:
            return candidate.strip()
    return "Not Found"


def extract_name(text: str) -> str:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    for line in lines[:6]:
        lowered = line.lower()
        if any(marker in lowered for marker in NAME_JUNK):
            continue
        if line.startswith(BULLETS) or re.search(r"\d", line):
            continue
        words = line.split()
        if 2 <= len(words) <= 4 and all(
            re.fullmatch(r"[A-Za-z.'-]+", word) for word in words
        ):
            if line.isupper():
                return line.title()
            if all(word[0].isupper() for word in words):
                return line

    for entity in nlp(text[:400]).ents:
        if entity.label_ == "PERSON":
            candidate = re.sub(r"[^A-Za-z .'-]", "", entity.text.strip())
            if 2 <= len(candidate.split()) <= 4:
                return candidate
    return "Not Found"


def extract_company(text: str) -> str:
    lines = text.splitlines()
    start = next(
        (i for i, line in enumerate(lines)
         if len(line.strip()) < 40
         and any(header in line.lower().strip() for header in EXPERIENCE_HEADERS)),
        None
    )
    search_lines = lines[start:start + 15] if start is not None else lines
    for entity in nlp("\n".join(search_lines)).ents:
        if entity.label_ != "ORG":
            continue
        organisation = entity.text.strip().replace("\n", " ")
        lowered = organisation.lower()
        if "@" in organisation or not 3 <= len(organisation) <= 50:
            continue
        if any(word in lowered for word in COMPANY_SKIP):
            continue
        if re.search(r"\d{2,}", organisation):
            continue
        return organisation
    return "Not Found"


def extract_location(text: str) -> str:
    match = LOCATION_LABEL.search(text)
    if match:
        location = match.group(1).splitlines()[0].strip().rstrip(".,")
        if location:
            return location

    for line in text.splitlines():
        match = CITY_PATTERN.search(line)
        if match:
            return match.group(1).title()

    for entity in nlp(text).ents:
        if entity.label_ in ("GPE", "LOC"):
            location = entity.text.strip()
            if (2 <= len(location) <= 40
                    and re.search(r"[aeiou]", location, re.IGNORECASE)
                    and not re.fullmatch(r"(?:[A-Za-z]\.){2,}", location)):
                return location
    return "Not Found"


def parse_resume(text: str) -> dict:
    return {
        "Name": extract_name(text),
        "Mobile No": extract_phone(text),
        "Current ORG": extract_company(text),
        "Location": extract_location(text),
    }


def download_attachments_from_outlook() -> list[str]:
    print("Connecting to local Outlook application...")
    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6)
        target_folder = inbox.Parent.Folders[OUTLOOK_FOLDER_NAME]
    except Exception as exc:
        print(f"Could not connect to Outlook or find top-level folder "
              f"'{OUTLOOK_FOLDER_NAME}': {exc}")
        return []

    DOWNLOAD_FOLDER.mkdir(parents=True, exist_ok=True)
    messages = target_folder.Items
    total = messages.Count
    print(f"Scanning {total} items in Outlook folder '{OUTLOOK_FOLDER_NAME}'...")
    downloaded = []

    for index, message in enumerate(messages, start=1):
        try:
            if index % 50 == 0 or index == total:
                print(f"Scanned {index}/{total} messages...")
            attachments = getattr(message, "Attachments", None)
            if not attachments:
                continue
            for attachment in attachments:
                filename = os.path.basename(str(attachment.FileName))
                if Path(filename).suffix.lower() not in {".pdf", ".doc", ".docx"}:
                    continue
                destination = DOWNLOAD_FOLDER / filename
                if not destination.exists():
                    attachment.SaveAsFile(str(destination))
                downloaded.append(str(destination))
        except Exception:
            # Skip malformed or inaccessible Outlook items and continue.
            continue

    return sorted(set(downloaded))


def main() -> None:
    if EXCEL_OUTPUT_PATH.exists():
        try:
            with EXCEL_OUTPUT_PATH.open("ab"):
                pass
        except PermissionError:
            raise SystemExit(
                f"Close the Excel workbook before running: {EXCEL_OUTPUT_PATH}"
            )

    files = download_attachments_from_outlook()
    if not files:
        print("No PDF/DOC/DOCX attachments found. Nothing to process.")
        return

    print(f"Found {len(files)} resume files. Starting local extraction...")
    rows = []
    try:
        for index, file_path in enumerate(files, start=1):
            filename = Path(file_path).name
            print(f"[{index}/{len(files)}] Processing: {filename}")
            raw_text = extract_text(file_path)
            if raw_text.strip():
                row = parse_resume(raw_text)
            else:
                row = {
                    "Name": "Unreadable File",
                    "Mobile No": "N/A",
                    "Current ORG": "N/A",
                    "Location": "N/A",
                }
            row["Source File"] = filename
            rows.append(row)
            frame = pd.DataFrame(rows)[
                ["Name", "Mobile No", "Current ORG", "Location", "Source File"]
            ]
            try:
                EXCEL_OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
                frame.to_excel(EXCEL_OUTPUT_PATH, index=False)
            except PermissionError:
                print("Warning: Excel output is open; progress could not be saved.")
    finally:
        close_word_app()

    print(f"Extraction finished. Workbook: {EXCEL_OUTPUT_PATH}")


if __name__ == "__main__":
    main()
