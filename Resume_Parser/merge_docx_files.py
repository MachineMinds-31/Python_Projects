"""Merge DOCX files from a folder into one document."""
from pathlib import Path
import argparse

from docx import Document


def merge_docx_files(input_folder: Path, output_file: Path) -> int:
    input_folder = input_folder.expanduser().resolve()
    output_file = output_file.expanduser().resolve()

    if not input_folder.is_dir():
        raise NotADirectoryError(f"Input folder does not exist: {input_folder}")

    files = sorted(
        file for file in input_folder.glob("*.docx")
        if not file.name.startswith("~$") and file.resolve() != output_file
    )
    if not files:
        print(f"No .docx files found in: {input_folder}")
        return 0

    master = Document(files[0])
    print(f"Processed (1/{len(files)}): {files[0].name}")

    for index, file in enumerate(files[1:], start=2):
        master.add_page_break()
        sub_document = Document(file)
        for element in sub_document.element.body:
            master.element.body.append(element)
        print(f"Processed ({index}/{len(files)}): {file.name}")

    output_file.parent.mkdir(parents=True, exist_ok=True)
    master.save(output_file)
    print(f"\nCompleted. Combined {len(files)} files into: {output_file}")
    return len(files)


def main() -> None:
    parser = argparse.ArgumentParser(description="Merge Word .docx files.")
    parser.add_argument("input_folder", type=Path, help="Folder containing .docx files")
    parser.add_argument(
        "-o", "--output", type=Path,
        help="Output path (default: <input_folder>/Merged_Master_Document.docx)"
    )
    args = parser.parse_args()
    output = args.output or args.input_folder / "Merged_Master_Document.docx"
    merge_docx_files(args.input_folder, output)


if __name__ == "__main__":
    main()
