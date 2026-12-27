# Bulk Word Document Merger

A small Python command-line utility that combines multiple Microsoft Word `.docx` files from a folder into one document.

## Features

- Finds `.docx` files in the selected folder (non-recursive).
- Processes files in alphabetical order.
- Adds a page break between source documents.
- Skips Word temporary lock files (`~$...`).
- Lets you choose the output path.
- Leaves the original documents unchanged.

## Requirements

- Python 3.9 or newer
- `python-docx`

## Setup

```bash
python -m venv .venv
```

Activate the environment, then install the dependency:

**Windows PowerShell**
```powershell
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

**macOS / Linux**
```bash
source .venv/bin/activate
python -m pip install -r requirements.txt
```

## Usage

Merge all DOCX files in a folder:

```bash
python merge_docx_files.py "./Input"
```

Choose a custom output file:

```bash
python merge_docx_files.py "./Input" --output "./Output/Combined.docx"
```

By default, the merged file is saved as `Merged_Master_Document.docx` inside the input folder.

## Notes and limitations

- Only `.docx` files directly inside the selected folder are included; subfolders are not scanned.
- Files are sorted alphabetically by filename, not by creation date.
- The first document supplies the base document structure. Appending document body elements does not guarantee perfect preservation of every advanced Word feature (for example, section-specific headers/footers, complex numbering, or embedded objects).
- Review the merged document in Microsoft Word before using or distributing it.
- The tool does not include source documents in this repository. Use your own files locally.

## Project structure

```text
Bulk_Document_Merger/
├── merge_docx_files.py
├── requirements.txt
├── .gitignore
└── README.md
```
