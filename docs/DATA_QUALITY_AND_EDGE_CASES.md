# Data Quality Audit, Edge Cases & Robustness Guidelines

This technical note documents the corpus reconciliation statistics, structural record taxonomy, parsing edge cases, and downstream filtering recommendations observed across **72,009** Italian National Scientific Qualification (ASN) academic CVs processed with [`src/cv_pdf_extractor.py`](../src/cv_pdf_extractor.py).

*(All candidate identifiers and individual CV filenames have been omitted for privacy.)*

---

## 1. Corpus Reconciliation & Coverage

| Stage / Metric | Count | Notes |
|---|---:|---|
| Archive log entries (`curricula.txt`) | `72,012` | Expected files in original ZIP distribution |
| Extracted PDF files | `72,010` | Audited via `function_1()` against UTF-8 archive log |
| Missing sector ranges identified | `513` | `01_A1` and early `01_A2` files requested & supplemented separately |
| Duplicate filenames detected | `27` | Files suffixed with `(1)` |
| Corrupted / unreadable PDFs | `1` | Skipped during extraction (`72,009` readable PDFs processed) |

### Section Coverage Across All Four Extracted Datasets

| Dataset | Section Keyword Detected | CVs With Extracted Records | Unextracted / Missing | Extraction Notes |
|---|---:|---:|---:|---|
| **1. Italian Teaching & Research** (`attribuzione di incarichi di insegnamento o di ricerca`) | `36,229` | `36,174` | `55` | `48` files flagged for manual QA (`41` section-end bleed + `7` list-prefix artifacts) |
| **2. Italian Research Institutes** (`partecipazione a enti o istituti di ricerca, esteri e internazionali, di alta qualificazione`) | `12,554` | `12,491` | `63` | `79` files flagged for manual QA (`63` numbered-list artifacts + `16` cross-page `Ente` splits) |
| **3. English Teaching & Research** (`Assignment of teaching duties or research`) | `735` | `735` | `0` | Clean tabular extraction (`0` missing, `0` structural bugs) |
| **4. English Research Institutes** (`partecipation in high quality organisations...`) | `215` | `215` | `0` | Clean tabular extraction (`0` missing, `0` structural bugs) |

### Causes of Unextracted Headings (`55` ITA *Attribuzione*, `63` ITA *Partecipazione*)
1. **Empty section**: Heading is present, but no rows appear beneath `Tipo / Ente / Dal / Al` (`Attribuzione` & `Partecipazione`).
2. **Misplaced heading inside `"altri titoli"`**: The phrase appears inside unstructured free text rather than its dedicated tabular section (`Attribuzione` & `Partecipazione`).
3. **Non-tabular formatting**: Narrative CV entries without the standard `Tipo / Ente / Dal / Al` column header (`Attribuzione`).
4. **Clipped page text**: PDF text overflows the printable page boundary and is not extractable from the PDF text layer (`Attribuzione`).

---

## 2. Structural Record Taxonomy (7 Patterns)

In `Attribuzione` sections (`Tipo`, `Ente`, `Dal`, `Al`), seven combinations appear in practice:

1. **Complete**: `Tipo`, `Ente`, `Dal`, and `Al`
2. **Missing one date**: `Tipo`, `Ente`, and a single date (`Dal` only in most cases, or `Al` only in `< 0.1%` of CVs)
3. **Missing role type**: `Ente`, `Dal`, and `Al` (no `Tipo`)
4. **Missing institution**: `Tipo`, `Dal`, and `Al` (no `Ente`)
5. **Only `Tipo`**
6. **Only `Ente`**
7. **Only a single date (`Dal` or `Al`)**

> **Single-Date Ambiguity**: When only one date token appears after an institution string in plain extracted text, positional table boundaries are absent. The parser always populates `Dal` first and leaves `Al` blank. Distinguishing true start-only vs. end-only dates requires layout/OCR inspection or manual verification.

---

## 3. Date Pattern Handling & Edge Cases

### Supported Date Expressions
The parsers accept years in `1900–2099` across delimiters `/`, `.`, `-`, and `\`:
- `MM/YYYY` and `M/YYYY` (months `1–12` or `01–12`)
- `MM/YY` and `M/YY`
- `YYYY/MM`
- Standalone `YYYY`
- In `function_6()` (*Partecipazione*) only: ongoing markers `oggi`, `a oggi`, `ad oggi`, `today`, `nulla`, and `--/----` (with line-break normalization joining `ad\noggi` and `a\noggi`).

### Known Non-Standard & Rare Edge Cases
- **Non-standard month tokens** (e.g., `00/2002`, `--/2009`, `AA/2008`, Roman numerals `IX/1994`, text months `Nov/12`, typos `ot/2006`): intentionally excluded from `Dal`/`Al` so invalid dates remain attached to `Ente` rather than corrupting date columns (~`30` CVs observed).
- **Malformed years & non-matching formats**: 3-digit typos (`04/202`), out-of-range years (`2989`), `DD/MM/YY`, and undelimited `MMYYYY` remain inside `Ente`.
- **Standalone 4-digit year inside institution name (`< 0.1%` of CVs)**: If an institution description contains a standalone line consisting purely of a year between `1900` and `2099` (e.g., a multi-line program title ending with a bare year on its own line), that year can be captured as `Dal` before the actual start date is placed into `Al`.
- **Entries with `Ente` only (`Partecipazione`)**: When neither `Dal` nor `Al` is present to mark row boundaries, consecutive `Ente`-only entries on adjacent lines concatenate into one record.
- **Cross-page row splits (`16` CVs in `Partecipazione`)**: When an institution entry spans a page break after removal of `Pag. x di x` footers, the bottom fragment and top fragment can split or merge across records.
- **Numbered list prefixes (`1.`, `2.`, `3.`)**: The parser halts when three consecutive `1.`, `2.`, `3.` lines occur; isolated numbered prefixes inside `Ente` were cleaned manually across `7` *Attribuzione* and `63` *Partecipazione* files during QA.
- **Section-end bleed (`41` CVs in *Attribuzione*)**: Rare layouts missing standard stop headings caused trailing sections to be captured; these were isolated and cleaned manually in the final dataset.

---

## 4. Downstream Research Robustness Guidelines

For econometric or empirical analysis requiring high precision, apply these three filters to exported tables:

1. **Prefer Complete Rows with Consistent Date Formats**: Filter for rows where `Tipo` *(if applicable)*, `Ente`, `Dal`, and `Al` are all populated **and** `Dal` and `Al` share the same date format (e.g., both `MM/YYYY`). Mixed formats such as `Dal = YYYY` paired with `Al = MM/YYYY` indicate a likely standalone year pulled from an institution description.
2. **Exclude Single-Date Rows (`Dal` present, `Al` empty) for Duration Analysis**: Because single dates always default into `Dal`, a small fraction (`< 0.1%`) represent end dates without start dates.
3. **Screen Malformed Date Tokens in `Ente`**: Inspect rows whose `Ente` string begins or ends with `--/`, `AA/`, or `00/` (~`30` edge-case records across `36,174` CVs) before running string matching against institution dictionaries.
