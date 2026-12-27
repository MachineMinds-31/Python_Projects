"""Merge multiple Word DOCX files into one document.

The source documents are processed in alphabetical order. A page break is
inserted between documents. The source files are never modified.
"""
from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document


def merge_documents(input_dir: Path, output_path: Path) -> int:
    input_dir = input_dir.expanduser().resolve()
    output_path = output_path.expanduser().resolve()

    if not input_dir.is_dir():
        raise NotADirectoryError(f"Input directory does not exist: {input_dir}")

    docx_files = sorted(
        path for path in input_dir.glob("*.docx")
        if not path.name.startswith("~$")
        and path.resolve() != output_path
    )

    if not docx_files:
        print(f"No .docx files found in: {input_dir}")
        return 0

    merged = Document(docx_files[0])
    print(f"[1/{len(docx_files)}] Added {docx_files[0].name}")

    for index, file_path in enumerate(docx_files[1:], start=2):
        merged.add_page_break()
        source = Document(file_path)
        for element in source.element.body:
            merged.element.body.append(element)
        print(f"[{index}/{len(docx_files)}] Added {file_path.name}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    merged.save(output_path)
    print(f"\nMerged {len(docx_files)} document(s) into: {output_path}")
    return len(docx_files)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Merge all DOCX files in a folder into one Word document."
    )
    parser.add_argument(
        "input_folder",
        type=Path,
        help="Folder containing the source .docx files (top-level only)",
    )
    parser.add_argument(
        "-o", "--output",
        type=Path,
        help="Output .docx path (default: Merged_Master_Document.docx "
             "inside the input folder's parent directory)",
    )
    args = parser.parse_args()

    default_output = args.input_folder.expanduser() / "Merged_Master_Document.docx"
    output_path = args.output if args.output else default_output
    merge_documents(args.input_folder, output_path)


if __name__ == "__main__":
    main()
