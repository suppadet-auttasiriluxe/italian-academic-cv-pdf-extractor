# Italian Academic CV PDF Extraction Pipeline

![Python](https://img.shields.io/badge/Python-3.11%2B-blue)
![PyMuPDF](https://img.shields.io/badge/Parser-PyMuPDF-orange)
![Scale](https://img.shields.io/badge/Corpus-72%2C009%20CVs-teal)
![License](https://img.shields.io/badge/License-MIT-brightgreen)

A Python data-engineering pipeline built with **PyMuPDF (`fitz`)**, **pandas**, **openpyxl**, **ftfy**, and regular expressions to audit, clean, extract, and parse structured teaching, research fellowship, and foreign research-institute histories from **72,009** Italian academic CVs (in both Italian and English formats).

---

## Overview & Research Context

Developed between February and March 2025 during a **Research Assistantship at the University of Turin** under **Prof. Massimiliano Coda Zabetta** and **Prof. Aldo Geuna**. The pipeline converts heterogeneous multi-page PDF curricula from Italian National Scientific Qualification (ASN) archives across **184 academic sector codes** (`01_A1`–`14_D1`) into structured Excel (`.xlsx`) datasets suitable for econometric analysis and institutional mobility matching.

### Data Privacy Notice
- **Code & Anonymized Documentation Only**: This repository contains **no raw CV PDFs, extracted `.xlsx` datasets, email logs, or individual researcher names**.
- All hardcoded local paths and sample candidate file paths from development have been sanitized into generic interactive prompts.

---

## Pipeline Architecture (Replication Workflow)

```mermaid
flowchart TD
    A["Raw CV Archive (72,010 PDFs) & UTF-8 Log"] --> B["00 / 00A / 00B: Repair Mojibake in Filenames via ftfy"]
    B --> C["1: Reconcile Extracted PDFs vs Archive Log"]
    C --> D["2: Scan Full Text & Classify Section Headings + Language (ITA / ENG)"]
    D --> E["4: Extract Clean Plain Text Blocks (Strip Headers/Footers, 32,767-char Chunking)"]
    E --> F1["5: Parse Italian Attribuzione (36,174 CVs -> Tipo, Ente, Dal, Al)"]
    E --> F2["6: Parse Italian Partecipazione (12,491 CVs -> Ente, Dal, Al)"]
    E --> F3["7: Parse English Assignment (735 CVs -> Tipo, Ente, Dal, Al)"]
    E --> F4["8: Parse English Participation (215 CVs -> Ente, Dal, Al)"]
```

### Full Replication Flowchart (Anonymized)

The complete operational replication diagram below documents every validation check, fallback rule, date pattern, and post-extraction QA gate across the 72,009-CV corpus *(individual CV filenames and personal contact details redacted for privacy)*:

![Detailed CV Extraction Replication Flowchart (Anonymized)](docs/images/replication_flowchart_redacted.png)

---

## Extraction Summary

Across **72,009** readable CVs (`1` corrupted PDF skipped out of `72,010`), the pipeline produced four structured datasets:

| Function | Target CV Section | Language | Headings Detected | CVs Extracted | Output Schema |
|---|---|---|---:|---:|---|
| **`5`** | *Attribuzione di incarichi di insegnamento o di ricerca* | Italian | `36,229` | `36,174` | `Filename, Tipo, Ente, Dal, Al` |
| **`6`** | *Partecipazione a enti o istituti di ricerca, esteri e internazionali, di alta qualificazione* | Italian | `12,554` | `12,491` | `Filename, Ente, Dal, Al` |
| **`7`** | *Assignment of teaching duties or research* | English | `735` | `735` | `Filename, Tipo, Ente, Dal, Al` |
| **`8`** | *Partecipation in high quality organisations and research institutes...* | English | `215` | `215` | `Filename, Ente, Dal, Al` |

For detailed coverage breakdowns, the 7 record-completeness patterns, date regex rules, and downstream econometric filtering guidelines, see **[docs/DATA_QUALITY_AND_EDGE_CASES.md](docs/DATA_QUALITY_AND_EDGE_CASES.md)**.

---

## Key Technical Highlights

- **Unicode / Mojibake Repair (`00`–`01A`)**: Fixes corrupted Latin-1/UTF-8 encodings in filenames and Excel metadata (`ftfy` + targeted Mojibake mapping) to prevent broken matching keys on accented Italian sector/author names.
- **Archive Completeness Verification (`1`)**: Cross-checks extracted PDFs against the archive compression log (`\w{2}_\w{2}_-_.*\.pdf`) to detect missing field batches (`513` missing `01_A1`/`01_A2` files) and duplicate extractions (`27` `(1)` duplicates).
- **Excel Cell Overflow Handling (`4`)**: Automatically strips running `N. Progr.` headers, timestamps, and `Pag. x di y` footers at block level, and splits CVs exceeding Excel's **32,767-character cell limit** across rows before seamlessly rejoining them per filename in functions `5`–`8`.
- **Multi-Line Stitching & Stop-Boundary Guards (`5`–`8`)**: Rejoins split role headers (e.g., `Insegnamento\ne\nRicerca`), merges multi-line `Ente` descriptions up to the next valid date (`MM/YYYY`, `M/YYYY`, `MM/YY`, `YYYY/MM`, `YYYY`, plus `oggi`/`ad oggi`/`today` in `function_6`), and halts cleanly on 17 Italian/English next-section stop headers or consecutive numbered `1.`/`2.`/`3.` lists.

---

## Setup & Usage

### Prerequisites
- **Python 3.11+**

### Installation

```bash
git clone https://github.com/suppadet-auttasiriluxe/italian-academic-cv-pdf-extractor.git
cd italian-academic-cv-pdf-extractor
pip install -r requirements.txt
```

### Running the Pipeline

```bash
python src/cv_pdf_extractor.py
```

#### Recommended Execution Sequence
1. **`00` / `01`** *(optional)*: Repair Mojibake encoding issues in filenames or Excel priority lists.
2. **`1`**: Verify folder completeness against the UTF-8 archive log.
3. **`2`**: Scan all PDFs and export `keyword_analysis_report_<timestamp>.xlsx` flagging Italian/English section presence.
4. **`4`**: Extract cleaned block-level plain text from PDFs into `extracted_data_<timestamp>.xlsx`.
5. **`5` / `6` / `7` / `8`**: Parse structured `Tipo`, `Ente`, `Dal`, `Al` tables for each language and section type.
6. **`3A`–`3E`** *(diagnostics)*: Inspect individual PDFs via Markdown (`pymupdf4llm`), text blocks, regex cleaning, or `camelot-py` stream tables.

---

## Repository Structure

```text
├── src/
│   └── cv_pdf_extractor.py                  # Full 17-option CLI extraction & QA pipeline
├── docs/
│   ├── DATA_QUALITY_AND_EDGE_CASES.md       # Corpus audit, 7 record patterns & robustness filters
│   └── images/
│       └── replication_flowchart_redacted.png # Anonymized end-to-end replication flowchart
├── .gitignore                               # Excludes PDFs, XLSX/CSV/TXT data & Python caches
├── LICENSE                                  # MIT License
├── requirements.txt                         # Core Python dependencies
└── README.md
```

---

## Attribution & License

- **Author**: Suppadet Auttasiriluxe
- **Research Context**: Research Assistantship, University of Turin — Supervised by **Prof. Massimiliano Coda Zabetta** and **Prof. Aldo Geuna**
- **License**: MIT License — see [`LICENSE`](LICENSE) for details.
