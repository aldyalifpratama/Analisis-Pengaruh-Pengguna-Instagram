"""
Convert the Instagram study survey responses Excel file into a Markdown table
that can be displayed in a GitHub repository.

Usage:
    pip install openpyxl
    python excel_to_markdown.py

Place the Excel file in the same folder as this script.
"""
from pathlib import Path
import openpyxl

INPUT_FILE = "Analisis Pengaruh Pengguna Instagram Terhadap Konsentrasi Belajar Mahasiswa (Jawaban).xlsx"
OUTPUT_FILE = "tabel_jawaban.md"


def markdown_escape(value):
    """Escape characters that can break a Markdown table."""
    if value is None:
        return ""
    return str(value).replace("|", "\\|").replace("\\n", " ")


def main():
    input_path = Path(__file__).parent / INPUT_FILE
    output_path = Path(__file__).parent / OUTPUT_FILE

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

    headers = [markdown_escape(cell) for cell in rows[0]]
    markdown_lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]

    for row in rows[1:]:
        values = [markdown_escape(cell) for cell in row]
        # Fill any missing cells so each row matches the header width.
        values += [""] * (len(headers) - len(values))
        markdown_lines.append("| " + " | ".join(values[:len(headers)]) + " |")

    output_path.write_text("\\n".join(markdown_lines) + "\\n", encoding="utf-8")
    print(f"Tabel berhasil dibuat: {output_path.name}")


if __name__ == "__main__":
    main()
