"""
Convert survey responses from Excel into a GitHub-friendly Markdown table.

Install dependency:
    python -m pip install openpyxl

Run:
    python excel_to_markdown.py
"""
from pathlib import Path
import openpyxl

INPUT_FILE = "Analisis Pengaruh Pengguna Instagram Terhadap Konsentrasi Belajar Mahasiswa (Jawaban).xlsx"
OUTPUT_FILE = "tabel_jawaban.md"


def markdown_escape(value):
    if value is None:
        return ""
    # Escape pipe characters and replace actual line breaks inside cells.
    return str(value).replace("|", r"\|").replace("\r\n", " ").replace("\n", " ").replace("\r", " ")


def main():
    folder = Path(__file__).parent
    input_path = folder / INPUT_FILE
    output_path = folder / OUTPUT_FILE

    if not input_path.exists():
        print(f"File Excel tidak ditemukan: {input_path}")
        print("Pastikan file Excel berada di folder yang sama dengan script.")
        return

    workbook = openpyxl.load_workbook(input_path, data_only=True)
    worksheet = workbook.active
    rows = list(worksheet.iter_rows(values_only=True))

    if not rows:
        print("File Excel kosong.")
        return

    # Determine column count from the header.
    headers = [markdown_escape(cell) for cell in rows[0]]
    width = len(headers)

    markdown_lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * width) + " |",
    ]

    for row in rows[1:]:
        values = [markdown_escape(cell) for cell in row[:width]]
        values += [""] * (width - len(values))
        markdown_lines.append("| " + " | ".join(values) + " |")

    # Actual newline characters are required for Markdown table rows.
    output_path.write_text("\n".join(markdown_lines) + "\n", encoding="utf-8")
    print(f"Tabel berhasil dibuat: {output_path.name}")


if __name__ == "__main__":
    main()
