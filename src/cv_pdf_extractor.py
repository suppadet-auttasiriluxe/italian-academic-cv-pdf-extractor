"""Italian Academic CV PDF Extraction Pipeline.

Interactive 17-option CLI for auditing archive completeness, fixing Mojibake
encoding issues, classifying Italian/English CV section availability,
extracting clean block-level plain text from PDFs, and parsing structured
academic experience tables into Excel (.xlsx).

Core requirements: pymupdf, pandas, openpyxl, ftfy, tqdm.
Optional diagnostic requirements (options 3A, 3E): pymupdf4llm, camelot-py[base].
"""

from datetime import datetime
import os
import re
import time

import fitz  # PyMuPDF
import ftfy
from openpyxl import Workbook
import pandas as pd
from tqdm import tqdm


MOJIBAKE_CORRECTIONS = {"├▓": "ò", "├®": "é", "├¡": "í", "├¿": "è"}

# 184 Italian academic sector codes (settori concorsuali)
AVAILABLE_FIELDS_INDEX = [
    "01_A1", "01_A2", "01_A3", "01_A4", "01_A5", "01_A6", "01_B1",
    "02_A1", "02_A2", "02_B1", "02_B2", "02_B3", "02_C1", "03_A1",
    "03_A2", "03_B1", "03_B2", "03_C1", "03_C2", "03_D1", "03_D2",
    "04_A1", "04_A2", "04_A3", "04_A4", "05_A1", "05_A2", "05_B1",
    "05_B2", "05_C1", "05_D1", "05_E1", "05_E2", "05_F1", "05_G1",
    "05_H1", "05_H2", "05_I1", "06_A1", "06_A2", "06_A3", "06_A4",
    "06_B1", "06_C1", "06_D1", "06_D2", "06_D3", "06_D4", "06_D5",
    "06_D6", "06_E1", "06_E2", "06_E3", "06_F1", "06_F3", "06_F4",
    "06_G1", "06_H1", "06_I1", "06_L1", "06_M1", "06_M2", "06_N1",
    "07_A1", "07_B1", "07_B2", "07_C1", "07_D1", "07_E1", "07_F1",
    "07_F2", "07_G1", "07_H1", "07_H2", "07_H3", "07_H4", "07_H5",
    "08_A1", "08_A2", "08_A3", "08_A4", "08_B1", "08_B2", "08_B3",
    "08_C1", "08_D1", "08_E1", "08_E2", "08_F1", "09_A1", "09_A2",
    "09_A3", "09_B1", "09_B2", "09_B3", "09_C1", "09_C2", "09_D1",
    "09_D2", "09_D3", "09_E1", "09_E2", "09_E3", "09_E4", "09_F1",
    "09_F2", "09_G1", "09_G2", "09_H1", "10_A1", "10_B1", "10_C1",
    "10_D1", "10_D2", "10_D3", "10_D4", "10_E1", "10_F1", "10_F2",
    "10_F3", "10_G1", "10_H1", "10_I1", "10_L1", "10_M1", "10_M2",
    "10_N1", "10_N3", "11_A1", "11_A2", "11_A3", "11_A4", "11_A5",
    "11_B1", "11_C1", "11_C2", "11_C3", "11_C4", "11_C5", "11_D1",
    "11_D2", "11_E1", "11_E2", "11_E3", "11_E4", "12_A1", "12_B1",
    "12_B2", "12_C1", "12_C2", "12_D1", "12_D2", "12_E1", "12_E2",
    "12_E3", "12_F1", "12_G1", "12_G2", "12_H1", "12_H2", "12_H3",
    "13_A1", "13_A2", "13_A3", "13_A4", "13_A5", "13_B1", "13_B2",
    "13_B3", "13_B4", "13_B5", "13_C1", "13_D1", "13_D2", "13_D3",
    "13_D4", "14_A1", "14_A2", "14_B1", "14_B2", "14_C1", "14_C2",
    "14_D1",
]

STOP_KEYWORDS = [
    "altri titoli",
    "partecipazione a comitati editoriali di riviste",
    "partecipazione al comitato scientifico",
    "conseguimento di premi e riconoscimenti",
    "partecipazione scientifica a progetti di ricerca internazionali",
    "attribuzione di incarichi di insegnamento o di ricerca",
    "partecipazione a enti o istituti di ricerca",
    "direzione di enti o istituti di ricerca",
    "ELENCO DELLE PUBBLICAZIONI E DEI TITOLI",
    "partecipazione ad accademie aventi prestigio",
    "risultati ottenuti nel trasferimento tecnologico in termini",
    "other titles",
    "partecipation in editorial boards of journals",
    "scientific partecipation in international and national research projects",
    "assignment of teaching duties or research",
    "partecipation in high quality organisations and research institutes",
    "achievement of awards for scientific activity",
]

STOP_REGEX = re.compile(
    r"^(" + "|".join(re.escape(keyword) for keyword in STOP_KEYWORDS) + r")\b",
    re.IGNORECASE,
)


def _fix_mojibake_text(value):
    """Apply manual Mojibake replacements followed by ftfy normalization."""
    if not isinstance(value, str):
        return value
    for bad, good in MOJIBAKE_CORRECTIONS.items():
        value = value.replace(bad, good)
    return ftfy.fix_text(value)


def _prompt_existing_pdf():
    """Prompt for a PDF path and verify it exists."""
    pdf_file = input("Specify PDF file path (e.g., ./data/cv_pdfs/sample_cv.pdf): ").strip()
    if not os.path.isfile(pdf_file):
        print(f"Error: PDF file not found: {pdf_file}")
        return None
    return pdf_file


def _summarize_unicode(unicode_char_count, label="text"):
    """Print non-ASCII character frequency summary."""
    if unicode_char_count:
        print(f"\nSummary of unique Unicode characters and their occurrences in {label}:")
        for char, count in unicode_char_count.items():
            print(f"Character: {char} (Unicode: {ord(char)}) - Occurrences: {count}")
    else:
        print(f"\nNo Unicode characters were found in {label}.")


def main_menu():
    """Display the interactive CLI menu."""
    print("")
    print("===== Main Menu (Recommended pipeline: 2 -> 4 -> 5, 6, 7, 8) =====")
    print("00   (Optional) Fix Mojibake characters in extracted .pdf filenames")
    print("   00A   Inspect non-ASCII characters in a UTF-8 log .txt file")
    print("   00B   Inspect non-ASCII characters in .pdf filenames within a folder")
    print("01   (Optional) Fix Mojibake characters inside an Excel (.xlsx) file")
    print("   01A   Inspect non-ASCII characters inside an Excel (.xlsx) file")
    print("1    Compare extracted PDF count against UTF-8 archive compression log")
    print("2    Scan PDFs to detect target section headings and language (~1 hour)")
    print("   3A    (Diagnostic) Extract single PDF text as Markdown via pymupdf4llm")
    print("   3B    (Diagnostic) Inspect block/dict layout of a single PDF")
    print("   3C    (Diagnostic) Extract cleaned text from a single PDF")
    print("   3D    (Diagnostic) Extract filtered text blocks from a single PDF")
    print("   3E    (Diagnostic) Extract stream tables from a single PDF via camelot-py")
    print("4    Extract cleaned block-level plain text from all PDFs to .xlsx (~1 hour)")
    print("5    Parse Italian Attribuzione... records -> Tipo, Ente, Dal, Al (~2 mins)")
    print("6    Parse Italian Partecipazione... records -> Ente, Dal, Al (~1 min)")
    print("7    Parse English Assignment... records -> Tipo, Ente, Dal, Al (~1 min)")
    print("8    Parse English Partecipation... records -> Ente, Dal, Al (~1 min)")


def function_00():
    """Repair Mojibake encodings in extracted PDF filenames."""
    folder_path = input(
        "Specify the directory containing extracted PDF files (e.g., ./data/cv_pdfs): "
    ).strip()

    if not os.path.isdir(folder_path):
        print(f"Error: The specified directory does not exist: {folder_path}")
        return

    print(f"Checking folder: {folder_path}")

    for file_name in os.listdir(folder_path):
        file_path = os.path.join(folder_path, file_name)
        if not os.path.isfile(file_path):
            continue

        fixed_file_name = _fix_mojibake_text(file_name)
        if fixed_file_name == file_name:
            continue

        print(f"Renaming {file_name} -> {fixed_file_name}")
        new_file_path = os.path.join(folder_path, fixed_file_name)
        try:
            if not os.path.exists(new_file_path):
                os.rename(file_path, new_file_path)
                print(f"Successfully renamed: {file_name} -> {fixed_file_name}")
            else:
                print(f"Skipped: {file_name} (target filename already exists)")
        except PermissionError:
            print(f"PermissionError: Unable to rename {file_name}. Close open handles and retry.")
        except FileExistsError:
            print(f"FileExistsError: {fixed_file_name} already exists.")


def function_00A():
    """Report non-ASCII characters found in a UTF-8 text log file."""
    file_path = input(
        "Specify path to UTF-8 text log file (e.g., ./data/archive_log_utf8.txt): "
    ).strip()
    if not os.path.isfile(file_path):
        print(f"Error: File not found: {file_path}")
        return

    unicode_char_count = {}
    with open(file_path, "r", encoding="utf-8", errors="ignore") as file:
        for line_number, line in enumerate(file, start=1):
            if any(ord(char) > 127 for char in line):
                print(f"Unicode line detected at line {line_number}: {line.strip()}")
                for char in line:
                    if ord(char) > 127:
                        unicode_char_count[char] = unicode_char_count.get(char, 0) + 1

    _summarize_unicode(unicode_char_count, label="log file")


def function_00B():
    """Report non-ASCII characters found in PDF filenames inside a directory."""
    folder_path = input(
        "Specify directory containing extracted PDF files (e.g., ./data/cv_pdfs): "
    ).strip()
    if not os.path.isdir(folder_path):
        print(f"Error: Directory not found: {folder_path}")
        return

    unicode_char_count = {}
    for filename in os.listdir(folder_path):
        if any(ord(char) > 127 for char in filename):
            print(f"Unicode filename detected: {filename}")
            for char in filename:
                if ord(char) > 127:
                    unicode_char_count[char] = unicode_char_count.get(char, 0) + 1

    _summarize_unicode(unicode_char_count, label="filenames")


def function_01():
    """Repair Mojibake encodings across all string cells in an Excel workbook."""
    file_path = input(
        "Specify Excel file path (e.g., ./data/metadata.xlsx): "
    ).strip()
    if not os.path.isfile(file_path):
        print(f"Error: The specified file does not exist: {file_path}")
        return

    print(f"Processing file: {file_path}")
    try:
        df = pd.read_excel(file_path, dtype=str)
        df = df.apply(lambda col: col.map(_fix_mojibake_text))
        corrected_file_path = os.path.join(
            os.path.dirname(file_path), f"fixed_{os.path.basename(file_path)}"
        )
        df.to_excel(corrected_file_path, index=False)
        print(f"Fixed and saved: {corrected_file_path}")
    except Exception as e:
        print(f"Error processing {file_path}: {e}")


def function_01A():
    """Inspect non-ASCII characters across all cells in an Excel workbook."""
    file_path = input(
        "Specify Excel file path (e.g., ./data/metadata.xlsx): "
    ).strip()
    if not os.path.isfile(file_path):
        print(f"Error: The specified file does not exist: {file_path}")
        return

    try:
        df = pd.read_excel(file_path, dtype=str)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    if df.empty:
        print("The Excel file is empty. No data to process.")
        return

    unicode_char_count = {}
    for row_idx, row in df.iterrows():
        for col_idx, value in row.items():
            if isinstance(value, str) and any(ord(char) > 127 for char in value):
                print(
                    f"Unicode text found at Row {row_idx + 1}, Column '{col_idx}': {value.strip()}"
                )
                for char in value:
                    if ord(char) > 127:
                        unicode_char_count[char] = unicode_char_count.get(char, 0) + 1

    _summarize_unicode(unicode_char_count, label="Excel cells")


def function_1():
    """Compare extracted PDFs against archive compression log and optionally export report."""
    input_text_file = input(
        "Specify path to UTF-8 archive log file (e.g., ./data/archive_log_utf8.txt): "
    ).strip()
    if not os.path.isfile(input_text_file):
        print(f"Error: The specified file does not exist: {input_text_file}")
        return

    start_time = time.time()
    extracted_pdf_directory = input(
        "Specify directory containing extracted PDF files (e.g., ./data/cv_pdfs): "
    ).strip()
    if not os.path.isdir(extracted_pdf_directory):
        print(f"Error: The specified directory does not exist: {extracted_pdf_directory}")
        return

    try:
        with open(input_text_file, "r", encoding="utf-8") as file:
            lines = file.readlines()
    except UnicodeDecodeError as e:
        print(f"Error reading log file (ensure UTF-8 encoding): {e}")
        return

    pattern = re.compile(r"\b\w{2}_\w{2}_-_.*\.pdf\b")
    matched_files = {match.group() for line in lines if (match := pattern.search(line))}
    print(f"Number of valid filenames found in log: {len(matched_files)}")

    extracted_files = {
        f for f in os.listdir(extracted_pdf_directory) if f.lower().endswith(".pdf")
    }
    print(f"Number of PDF files found in extracted folder: {len(extracted_files)}")

    report_data = []
    for filename in sorted(matched_files):
        if filename in extracted_files:
            report_data.append([filename, filename, "No_problem"])
        else:
            report_data.append([filename, "Missing", "Missing"])

    for filename in sorted(extracted_files - matched_files):
        report_data.append(["Missing", filename, "Missing_from_log"])

    save_excel = input("Save comparison report to Excel? (yes/no): ").strip().lower()
    if save_excel in {"yes", "y"}:
        output_directory = input(
            "Specify directory to save Excel report (e.g., ./output): "
        ).strip() or "./output"
        os.makedirs(output_directory, exist_ok=True)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        excel_file_path = os.path.join(
            output_directory, f"comparison_report_{timestamp}.xlsx"
        )
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Comparison Report"
            ws.append(["Filename_original", "Filename_extracted", "Status"])
            for row in report_data:
                ws.append(row)
            wb.save(excel_file_path)
            print(f"Results saved to {excel_file_path}")
        except Exception as e:
            print(f"Error saving Excel report: {e}")

    minutes, seconds = divmod(int(time.time() - start_time), 60)
    print(f"Processing time: {minutes} min {seconds} sec")


def function_2():
    """Classify PDFs by target Italian/English section availability and export report."""
    extracted_pdf_directory = input(
        "Specify directory containing extracted PDF files (e.g., ./data/cv_pdfs): "
    ).strip()
    if not os.path.isdir(extracted_pdf_directory):
        print(f"Error: The specified directory does not exist: {extracted_pdf_directory}")
        return

    field_index = input(
        "Specify field index filter (e.g., '11_A3') or press Enter to analyze all files: "
    ).strip()

    italian_keywords = {
        "attribuzione": "attribuzione di incarichi di insegnamento o di ricerca",
        "partecipazione": "partecipazione a enti o istituti di ricerca",
    }
    fallback_keywords = {
        "attribuzione": "Assignment of teaching duties or research",
        "partecipazione": "partecipation in high quality organisations",
    }

    output_directory = input(
        "Specify output directory for keyword analysis report (e.g., ./output): "
    ).strip() or "./output"
    os.makedirs(output_directory, exist_ok=True)

    def has_keyword(full_text, keyword):
        return full_text.lower().find(keyword.lower()) != -1

    pdf_files = sorted(
        file_name
        for file_name in os.listdir(extracted_pdf_directory)
        if file_name.lower().endswith(".pdf")
        and (file_name.lower().startswith(field_index.lower()) if field_index else True)
    )

    results = []
    for file_name in tqdm(pdf_files, desc="Processing PDFs", unit="file"):
        if field_index and field_index not in file_name:
            continue

        file_path = os.path.join(extracted_pdf_directory, file_name)
        try:
            with fitz.open(file_path) as doc:
                full_text = "".join(
                    doc.load_page(page_num).get_text()
                    for page_num in range(doc.page_count)
                )

            attribuzione_flag = int(has_keyword(full_text, italian_keywords["attribuzione"]))
            partecipazione_flag = int(
                has_keyword(full_text, italian_keywords["partecipazione"])
            )
            english_flag = 0
            assignment_flag = 0
            participation_flag = 0

            if attribuzione_flag == 0 and partecipazione_flag == 0:
                if has_keyword(full_text, fallback_keywords["attribuzione"]):
                    english_flag = 1
                    assignment_flag = 1
                if has_keyword(full_text, fallback_keywords["partecipazione"]):
                    english_flag = 1
                    participation_flag = 1

            results.append(
                [
                    file_name,
                    attribuzione_flag,
                    partecipazione_flag,
                    english_flag,
                    assignment_flag,
                    participation_flag,
                ]
            )
        except Exception as e:
            print(f"Error processing {file_name}: {e}")

    save_excel = input("Save keyword analysis report to Excel? (yes/no): ").strip().lower()
    if save_excel in {"yes", "y"}:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        excel_file_path = os.path.join(
            output_directory, f"keyword_analysis_report_{timestamp}.xlsx"
        )
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Keyword Analysis Report"
            ws.append(
                [
                    "Filename",
                    "attribuzione di incarichi di insegnamento o di ricerca",
                    "partecipazione a enti o istituti di ricerca",
                    "English Flag",
                    "Assignment of teaching duties or research",
                    "partecipation in high quality organisations",
                ]
            )
            for row in results:
                ws.append(row)
            wb.save(excel_file_path)
            print(f"Results saved to {excel_file_path}")
        except Exception as e:
            print(f"Error saving Excel report: {e}")


def function_3A():
    """Diagnostic: extract Markdown from a single PDF using pymupdf4llm."""
    try:
        import pymupdf4llm
    except ImportError:
        print("Optional dependency 'pymupdf4llm' is required (pip install pymupdf4llm).")
        return

    pdf_file = _prompt_existing_pdf()
    if not pdf_file:
        return
    print(pymupdf4llm.to_markdown(pdf_file))


def function_3B():
    """Diagnostic: inspect raw PyMuPDF text block dictionaries for a single PDF."""
    pdf_document = _prompt_existing_pdf()
    if not pdf_document:
        return

    with fitz.open(pdf_document) as document:
        for page_number in range(len(document)):
            text_blocks = document.load_page(page_number).get_text("dict")["blocks"]
            print(text_blocks)


def function_3C():
    """Diagnostic: extract plain text from one PDF while stripping header/footer regexes."""
    pdf_document = _prompt_existing_pdf()
    if not pdf_document:
        return

    regex_patterns = [
        r"N\. Progr\. \d+",
        r"\d{2}/\d{2}/\d{4} \d{2}:\d{2}",
        r"Pag\. \d+ di \d+",
    ]

    with fitz.open(pdf_document) as document:
        for page_number in range(len(document)):
            text = document.load_page(page_number).get_text("text")
            for pattern in regex_patterns:
                text = re.sub(pattern, "", text)
            print(text)


def function_3D():
    """Diagnostic: extract filtered block text from one PDF."""
    pdf_document = _prompt_existing_pdf()
    if not pdf_document:
        return

    unwanted_patterns = [
        r"N\. Progr\. \d+",
        r"[\w\s]*Pag\. \d{1,2} di \d{1,2}",
    ]

    with fitz.open(pdf_document) as document:
        for page_number in range(len(document)):
            blocks = document.load_page(page_number).get_text("blocks")
            filtered_blocks = [
                block
                for block in blocks
                if not any(re.search(pattern, block[4]) for pattern in unwanted_patterns)
            ]
            print(filtered_blocks)
            print("\n".join(block[4].strip() for block in filtered_blocks))


def function_3E():
    """Diagnostic: extract stream tables from a single PDF via camelot-py."""
    try:
        import camelot
    except ImportError:
        print("Optional dependency 'camelot-py' is required (pip install camelot-py[base]).")
        return

    pdf_document = _prompt_existing_pdf()
    if not pdf_document:
        return

    try:
        tables = camelot.read_pdf(pdf_document, pages="all", flavor="stream")
        if tables.n == 0:
            print("No tables found in the document.")
            return
        for i, table in enumerate(tables):
            df = table.df
            print(f"\nTable {i + 1}:\n", df)
            df.to_csv(f"table_{i + 1}.csv", index=False)
            print(f"Table {i + 1} saved as 'table_{i + 1}.csv'.")
    except Exception as e:
        print(f"Error processing PDF: {e}")


def function_4():
    """Extract cleaned block-level plain text from all PDFs to chunked Excel rows."""
    folder_path = input(
        "Specify folder containing PDFs (e.g., ./data/cv_pdfs): "
    ).strip()
    if not os.path.isdir(folder_path):
        print("Error: The specified folder does not exist.")
        return

    save_dir = input(
        "Enter directory to save extracted Excel file (e.g., ./output/raw_text): "
    ).strip() or "./output/raw_text"
    os.makedirs(save_dir, exist_ok=True)

    selected_fields = [
        field.strip()
        for field in input(
            "Enter field codes separated by commas (or press Enter to process all): "
        ).split(",")
        if field.strip()
    ]
    process_all = not selected_fields

    pdf_files = sorted(
        file
        for file in os.listdir(folder_path)
        if file.lower().endswith(".pdf")
        and (process_all or any(file.startswith(field) for field in selected_fields))
    )
    if not pdf_files:
        print("No matching PDF files found in the specified folder.")
        return

    unwanted_patterns = [
        r"N\. Progr\. \d+",
        r"[\w\s]*Pag\. \d{1,2} di \d{1,2}",
    ]
    extracted_data = []
    max_cell_size = 32767  # Excel per-cell character limit

    for pdf_file in tqdm(pdf_files, desc="Processing PDFs", unit="file"):
        try:
            with fitz.open(os.path.join(folder_path, pdf_file)) as document:
                pdf_text = []
                for page_number in range(len(document)):
                    blocks = document.load_page(page_number).get_text("blocks")
                    filtered_blocks = [
                        block
                        for block in blocks
                        if not any(
                            re.search(pattern, block[4]) for pattern in unwanted_patterns
                        )
                    ]
                    pdf_text.extend(block[4].strip() for block in filtered_blocks)

            full_pdf_text = "\n".join(pdf_text)
            for i in range(0, len(full_pdf_text), max_cell_size):
                extracted_data.append([pdf_file, full_pdf_text[i : i + max_cell_size]])
        except Exception as e:
            print(f"Error processing {pdf_file}: {e}")

    df = pd.DataFrame(extracted_data, columns=["PDF Filename", "Extracted Text"])
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = os.path.join(save_dir, f"extracted_data_{timestamp}.xlsx")
    df.to_excel(output_file, index=False)
    print(f"\nData saved successfully as {output_file}.")


def preprocess_text(text):
    """Standardize 'Insegnamento e Ricerca' so it appears on a single line."""
    return re.sub(
        r"Insegnamento\s*e\s*Ricerca",
        "Insegnamento e Ricerca",
        text,
        flags=re.IGNORECASE,
    )


def extract_relevant_text(text, marker_regex, stop_regex):
    """Parse Tipo, Ente, Dal, Al entries after marker_regex until stop_regex."""
    match = re.search(marker_regex, text, re.IGNORECASE)
    if not match:
        return None

    extracted_text = text[match.end() :].strip()
    lines = extracted_text.split("\n")
    extracted_entries = []
    i = 0

    valid_date_regex = re.compile(
        r"\b(0?[1-9]|1[0-2])[/.\-\\](19\d{2}|20\d{2})\b"
        r"|\b(0?[1-9]|1[0-2])[/.\-\\]\d{2}\b"
        r"|\b(19\d{2}|20\d{2})\b"
        r"|\b(19\d{2}|20\d{2})[/.\-\\](0?[1-9]|1[0-2])\b"
    )

    skip_patterns = [
        re.compile(r"Pag\. \d+ di \d+"),
        re.compile(r"\d{2}/\d{2}/\d{4} \d{2}:\d{2}"),
    ]

    tipo = None
    ente = []
    dal = None
    al = None
    consecutive_numbered_lines = 0

    while i < len(lines):
        line = lines[i].strip()

        if line in {"1.", "2.", "3."}:
            consecutive_numbered_lines += 1
        else:
            consecutive_numbered_lines = 0

        if consecutive_numbered_lines >= 3 or stop_regex.search(line):
            break

        if line == "Insegnamento e":
            if tipo or ente or dal or al:
                extracted_entries.append(
                    [tipo if tipo else "", " ".join(ente) if ente else None, dal, al]
                )

            tipo = "Insegnamento e Ricerca"
            ente = []
            dal, al = None, None
            expected_ricerca = True

            while i + 1 < len(lines):
                next_line = lines[i + 1].strip()
                if valid_date_regex.fullmatch(next_line):
                    if dal is None:
                        dal = next_line
                    elif al is None:
                        al = next_line
                    i += 1
                    continue
                if expected_ricerca and next_line == "Ricerca":
                    i += 1
                    if i + 1 < len(lines):
                        next_next_line = lines[i + 1].strip()
                        if not valid_date_regex.fullmatch(
                            next_next_line
                        ) and next_next_line not in {
                            "Ricerca",
                            "Insegnamento",
                            "Insegnamento e Ricerca",
                        }:
                            ente.append(next_next_line)
                            i += 1
                        else:
                            expected_ricerca = False
                            break
                elif next_line in {
                    "Ricerca",
                    "Insegnamento",
                    "Insegnamento e Ricerca",
                }:
                    expected_ricerca = False
                    break
                else:
                    ente.append(next_line)
                    i += 1

        elif line in {"Ricerca", "Insegnamento", "Insegnamento e Ricerca"}:
            if tipo or ente or dal or al:
                extracted_entries.append(
                    [tipo if tipo else "", " ".join(ente) if ente else None, dal, al]
                )
            tipo = line
            ente = []
            dal, al = None, None

        elif not tipo and not dal and not al:
            if line and not any(pattern.fullmatch(line) for pattern in skip_patterns):
                ente.append(line)
                if i + 1 < len(lines) and valid_date_regex.fullmatch(
                    lines[i + 1].strip()
                ):
                    dal = lines[i + 1].strip()
                    i += 1
                if i + 1 < len(lines) and valid_date_regex.fullmatch(
                    lines[i + 1].strip()
                ):
                    al = lines[i + 1].strip()
                    i += 1
                extracted_entries.append(
                    ["", " ".join(ente) if ente else None, dal, al]
                )
                ente = []
                dal, al = None, None

        elif tipo and not dal:
            if not valid_date_regex.fullmatch(line):
                ente.append(line)
            elif dal is None:
                dal = line
            elif al is None:
                al = line

        elif valid_date_regex.fullmatch(line):
            if dal is None:
                dal = line
            elif al is None:
                al = line

        if i == len(lines) - 1:
            if tipo or ente or dal or al:
                extracted_entries.append(
                    [tipo if tipo else "", " ".join(ente) if ente else None, dal, al]
                )
            break

        i += 1

    if tipo or ente or dal or al:
        extracted_entries.append(
            [tipo if tipo else "", " ".join(ente) if ente else None, dal, al]
        )

    return extracted_entries if extracted_entries else None


def preprocess_text_enti(text):
    """Strip timestamps/pagination and rejoin wrapped 'ad oggi' / 'a oggi' tokens."""
    text = re.sub(r"\b\d{2}/\d{2}/\d{4} \d{2}:\d{2}\b", "", text)
    text = re.sub(r"Pag\. \d+ di \d+", "", text)
    text = re.sub(r"\bad\s*\n\s*oggi\b", "ad oggi", text, flags=re.IGNORECASE)
    text = re.sub(r"\ba\s*\n\s*oggi\b", "a oggi", text, flags=re.IGNORECASE)
    return re.sub(r"\n\s*\n", "\n", text).strip()


def extract_relevant_text_for_enti_istituti(text, marker_regex, stop_regex):
    """Parse Ente, Dal, Al entries after marker_regex until stop_regex."""
    preprocessed_text = preprocess_text_enti(text)
    match = re.search(marker_regex, preprocessed_text, re.IGNORECASE)
    if not match:
        return None

    lines = preprocessed_text[match.end() :].strip().split("\n")
    extracted_entries = []
    i = 0

    valid_date_regex = re.compile(
        r"^\b(0?[1-9]|1[0-2])[/.\-\\](19\d{2}|20\d{2})\b$"
        r"|^\b(0?[1-9]|1[0-2])[/.\-\\]\d{2}\b$"
        r"|^\b(19\d{2}|20\d{2})\b$"
        r"|^\b(19\d{2}|20\d{2})[/.\-\\](0?[1-9]|1[0-2])\b$"
        r"|^\b(oggi|today|a oggi|nulla|--/----)\b$"
    )

    skip_patterns = [
        re.compile(r"Pag\. \d+ di \d+"),
        re.compile(r"\d{2}/\d{2}/\d{4} \d{2}:\d{2}"),
    ]

    consecutive_numbered_lines = 0
    while i < len(lines):
        line = lines[i].strip()

        if line in {"1.", "2.", "3."}:
            consecutive_numbered_lines += 1
        else:
            consecutive_numbered_lines = 0

        if consecutive_numbered_lines >= 3 or stop_regex.search(line):
            break

        if any(pattern.fullmatch(line) for pattern in skip_patterns):
            i += 1
            continue

        ente = [line]
        while i + 1 < len(lines):
            next_line = lines[i + 1].strip()
            if stop_regex.search(next_line):
                extracted_entries.append([" ".join(ente), None, None])
                return extracted_entries
            if valid_date_regex.fullmatch(next_line):
                break
            ente.append(next_line)
            i += 1

        if i + 1 < len(lines) and stop_regex.search(lines[i + 1].strip()):
            extracted_entries.append([" ".join(ente), None, None])
            return extracted_entries

        dal = None
        if i + 1 < len(lines) and valid_date_regex.fullmatch(lines[i + 1].strip()):
            dal = lines[i + 1].strip()
            i += 1

        al = None
        if i + 1 < len(lines) and valid_date_regex.fullmatch(lines[i + 1].strip()):
            al = lines[i + 1].strip()
            i += 1

        extracted_entries.append([" ".join(ente), dal, al])
        i += 1

    return extracted_entries if extracted_entries else None


def _load_merged_cv_corpus(flag_column):
    """Load chunked extracted_data*.xlsx files and join with keyword analysis flags."""
    folder_path = input(
        "Specify folder containing extracted_data*.xlsx files (e.g., ./output/raw_text): "
    ).strip()
    if not os.path.isdir(folder_path):
        print("Error: The specified folder does not exist.")
        return None, None

    extracted_text_files = sorted(
        os.path.join(folder_path, f)
        for f in os.listdir(folder_path)
        if f.startswith("extracted_data") and f.endswith(".xlsx")
    )
    if not extracted_text_files:
        print("No 'extracted_data*.xlsx' files found in the specified folder.")
        return None, None

    keyword_analysis_file = input(
        "Specify path to keyword analysis report .xlsx (e.g., ./output/keyword_analysis_report.xlsx): "
    ).strip()
    if not os.path.exists(keyword_analysis_file):
        print(f"Error: The specified file does not exist: {keyword_analysis_file}")
        return None, None

    print("Loading keyword analysis report...")
    keyword_analysis_df = pd.read_excel(keyword_analysis_file, engine="openpyxl")
    for col in ["Filename", flag_column]:
        if col not in keyword_analysis_df.columns:
            print(f"Error: Missing column '{col}' in keyword analysis report.")
            return None, None

    extracted_text_df_list = []
    for file in extracted_text_files:
        print(f"Loading extracted text file: {file}...")
        df = pd.read_excel(file, engine="openpyxl")
        missing = [c for c in ["PDF Filename", "Extracted Text"] if c not in df.columns]
        if missing:
            print(f"Error: Missing columns {missing} in {file}. Skipping.")
            continue
        extracted_text_df_list.append(df)

    if not extracted_text_df_list:
        print("No valid extracted text files found. Exiting.")
        return None, None

    extracted_text_df = (
        pd.concat(extracted_text_df_list, ignore_index=True)
        .groupby("PDF Filename", as_index=False)
        .agg({"Extracted Text": lambda x: "".join(map(str, x))})
    )

    filtered_analysis_df = keyword_analysis_df[keyword_analysis_df[flag_column] == 1]
    print("Merging extracted text with keyword analysis results...")
    merged_df = filtered_analysis_df.merge(
        extracted_text_df, left_on="Filename", right_on="PDF Filename", how="left"
    )
    return folder_path, merged_df


def _run_structured_extraction(
    flag_column,
    search_marker,
    parser_fn,
    output_columns,
    output_prefix,
    preprocess_fn=None,
):
    """Execute one structured CV section extraction workflow and export to Excel."""
    folder_path, merged_df = _load_merged_cv_corpus(flag_column)
    if merged_df is None:
        return

    extracted_data = []
    print("Processing files for relevant text extraction...")
    for _, row in tqdm(merged_df.iterrows(), total=merged_df.shape[0], desc="Extracting Data"):
        filename = row["Filename"]
        text = str(row["Extracted Text"]) if pd.notna(row["Extracted Text"]) else ""
        if preprocess_fn is not None:
            text = preprocess_fn(text)
        entries = parser_fn(text, search_marker, STOP_REGEX)
        if entries:
            for entry in entries:
                extracted_data.append([filename] + entry)

    output_df = pd.DataFrame(extracted_data, columns=output_columns)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = os.path.join(folder_path, f"{output_prefix}_{timestamp}.xlsx")
    output_df.to_excel(output_file, index=False, engine="openpyxl")
    print(f"Extraction completed. Data saved to {output_file}")


def function_5():
    """Extract Italian Attribuzione (teaching/research fellowships) -> Tipo, Ente, Dal, Al."""
    _run_structured_extraction(
        flag_column="attribuzione di incarichi di insegnamento o di ricerca",
        search_marker=r"Tipo\s*\nEnte\s*\nDal\s*\nAl",
        parser_fn=extract_relevant_text,
        output_columns=["Filename", "Tipo", "Ente", "Dal", "Al"],
        output_prefix="filtered_extracted_data_attribuzione_ita",
        preprocess_fn=preprocess_text,
    )


def function_6():
    """Extract Italian Partecipazione (research institutes) -> Ente, Dal, Al."""
    _run_structured_extraction(
        flag_column="partecipazione a enti o istituti di ricerca",
        search_marker=(
            r"partecipazione a enti o istituti di ricerca, esteri e internazionali, "
            r"di alta qualificazione\s*\nEnte\s*\nDal\s*\nAl"
        ),
        parser_fn=extract_relevant_text_for_enti_istituti,
        output_columns=["Filename", "Ente", "Dal", "Al"],
        output_prefix="filtered_extracted_data_partecipazione_ita",
    )


def function_7():
    """Extract English Assignment (teaching/research duties) -> Tipo, Ente, Dal, Al."""
    _run_structured_extraction(
        flag_column="Assignment of teaching duties or research",
        search_marker=r"Type\s*\nInstitution\s*\nFrom\s*\nTo",
        parser_fn=extract_relevant_text,
        output_columns=["Filename", "Tipo", "Ente", "Dal", "Al"],
        output_prefix="filtered_extracted_data_assignment_eng",
        preprocess_fn=preprocess_text,
    )


def function_8():
    """Extract English Participation (high quality organisations) -> Ente, Dal, Al."""
    _run_structured_extraction(
        flag_column="partecipation in high quality organisations",
        search_marker=(
            r"partecipation in high quality organisations and research institutes, "
            r"foreign and international\s*\nInstitution\s*\nFrom\s*\nTo"
        ),
        parser_fn=extract_relevant_text_for_enti_istituti,
        output_columns=["Filename", "Ente", "Dal", "Al"],
        output_prefix="filtered_extracted_data_partecipation_eng",
    )


def main():
    """Run the interactive CV extraction CLI."""
    print("===== Assistant Program for Extraction of CV Details from PDF Files =====")
    actions = {
        "00": function_00,
        "00A": function_00A,
        "00B": function_00B,
        "01": function_01,
        "01A": function_01A,
        "1": function_1,
        "2": function_2,
        "3A": function_3A,
        "3B": function_3B,
        "3C": function_3C,
        "3D": function_3D,
        "3E": function_3E,
        "4": function_4,
        "5": function_5,
        "6": function_6,
        "7": function_7,
        "8": function_8,
    }

    while True:
        main_menu()
        selection = input('Select an option (or type "exit" to quit): ').strip()

        if selection.lower() == "exit":
            print("Exiting the program. Goodbye!")
            break
        action = actions.get(selection)
        if action:
            action()
        else:
            print("Invalid selection. Enter a valid menu code or type 'exit' to quit.")


if __name__ == "__main__":
    main()
