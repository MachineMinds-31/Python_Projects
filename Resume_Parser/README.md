# Resume Parser & Document Tools

A local Python automation project for extracting selected fields from resume attachments in Microsoft Outlook, plus a separate utility for merging Word documents.

## Features

### Outlook resume parser — `parse_outlook_resumes.py`

- Connects to the locally installed Microsoft Outlook desktop application.
- Scans a configurable top-level Outlook folder for PDF, DOC and DOCX attachments.
- Extracts text locally with `pdfplumber`, `python-docx`, and Microsoft Word COM automation for legacy DOC files.
- Uses regular expressions, resume-header heuristics and spaCy named-entity recognition to infer candidate name, phone number, current organisation and location.
- Saves results incrementally to an Excel workbook.

### Word document merger — `merge_docx_files.py`

- Combines DOCX files from a selected folder in alphabetical order.
- Inserts a page break between source documents.
- Saves a single merged Word document.

## Requirements

- Python 3.10–3.12 recommended.
- Windows and classic Outlook desktop for the Outlook integration.
- Microsoft Word desktop is needed only for legacy `.doc` files.
- The Word merger works with DOCX files and does not require Outlook.

## Setup (Windows / PowerShell)

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
python -m spacy download en_core_web_sm
```

The spaCy model is installed separately; the script will show the install command if it is missing.

## Run the Outlook parser

1. Open and sign in to Outlook desktop.
2. Put the relevant resume emails in a top-level folder in the default mailbox (default folder name: `Test`).
3. Run:

```powershell
python parse_outlook_resumes.py
```

Default output locations:

- Downloaded attachments: `~/Desktop/ResumeDownloads`
- Excel workbook: `~/Desktop/extracted_resumes.xlsx`

Optional environment variables:

```powershell
$env:RESUME_OUTLOOK_FOLDER = "Test"
$env:RESUME_DOWNLOAD_FOLDER = "C:\Users\YourUser\Desktop\ResumeDownloads"
$env:RESUME_EXCEL_OUTPUT = "C:\Users\YourUser\Desktop\extracted_resumes.xlsx"
python parse_outlook_resumes.py
```

The configured Outlook folder is looked up at the top level of the default mailbox store. For a nested folder, adjust the folder lookup in the script.

## Run the Word merger

```powershell
python merge_docx_files.py "C:\Path\To\Input"
python merge_docx_files.py "C:\Path\To\Input" --output "C:\Path\To\Merged.docx"
```

The default output is `Merged_Master_Document.docx` inside the input folder.

## Excel output fields

| Column | Meaning |
|---|---|
| Name | Candidate name inferred from the resume header |
| Mobile No | First phone-like number matching the digit-count rule |
| Current ORG | Organisation inferred near the experience section |
| Location | Location inferred from labels, known-city matches or spaCy |
| Source File | Attachment filename |

Extraction is heuristic. Review the workbook before using it for recruitment or other decisions. Resume layouts and text quality can cause missed or incorrect fields.

## Privacy and responsible use

- Process resumes only when you have appropriate permission and a legitimate purpose.
- Keep downloaded resumes and generated spreadsheets out of public Git commits.
- Do not commit real resumes, candidate spreadsheets, mailbox exports, credentials or company data.
- Text extraction is performed locally; resume text is not sent to an external AI service.
- Raw resume text is not printed to the console by default.

## Limitations

- Outlook automation uses the classic Windows desktop COM interface; Outlook on the web and macOS are not supported.
- Scanned/image-only PDFs need OCR, which is not included.
- Name, organisation and location detection are heuristic and may need tuning for different resume formats.
- The DOCX merger may not preserve every advanced Word feature, such as all section formatting, headers/footers or embedded objects.

## Future improvements

- OCR support for scanned resumes.
- Unit tests with synthetic resumes and a labelled evaluation set.
- Confidence indicators and a review step before export.
- More configurable extraction patterns.
