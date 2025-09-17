"""
README
======

Purpose
-------
This script consolidates Statement of Activities and Statement of Financial Position
tables from three annual nonprofit financial statement PDFs into a unified Excel
workbook with year-over-year comparisons.

Setup
-----
1. Install system packages required for PDF processing and OCR.
   - Debian/Ubuntu: ``sudo apt-get update && sudo apt-get install -y poppler-utils tesseract-ocr``
   - macOS (Homebrew): ``brew install poppler tesseract``
2. Install Java (required for ``tabula-py``). On macOS you can use ``brew install --cask temurin``;
   on Debian/Ubuntu install ``default-jre``.
3. Install Python dependencies (Python 3.10+ recommended):
   ``pip install pandas openpyxl pdfplumber camelot-py[cv] tabula-py pdf2image pytesseract rapidfuzz numpy python-dateutil``

Usage
-----
``python financial_consolidator.py /path/to/folder``

The folder must contain three PDF files named with the fiscal year such as
``FY2022.pdf``. Output files ``Consolidated_Financials.xlsx`` and matching CSVs are
written beside the script, and detailed logs are written into ``logs/``.

Notes
-----
* OCR requires Tesseract to be installed and accessible on the PATH.
* ``pdf2image`` relies on Poppler utilities; ensure ``pdftoppm`` is available.
* When OCR is invoked, the script rasterizes only the necessary pages at 300 DPI to
  balance fidelity and performance.
"""

from __future__ import annotations

import argparse
import logging
import math
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple
import pandas as pd

try:  # pdfplumber is the most reliable starting point for text-native PDFs
    import pdfplumber  # type: ignore
except ImportError:  # pragma: no cover - handled at runtime with logging
    pdfplumber = None  # type: ignore

try:  # Camelot can parse ruled tables exceptionally well
    import camelot  # type: ignore
except ImportError:  # pragma: no cover - handled at runtime with logging
    camelot = None  # type: ignore

try:  # tabula-py serves as an additional fallback for dense tables
    import tabula  # type: ignore
except ImportError:  # pragma: no cover - handled at runtime with logging
    tabula = None  # type: ignore

try:  # for OCR conversion from PDF to image
    from pdf2image import convert_from_path  # type: ignore
except ImportError:  # pragma: no cover - handled at runtime with logging
    convert_from_path = None  # type: ignore

try:  # OCR engine for image-only PDFs
    import pytesseract  # type: ignore
except ImportError:  # pragma: no cover - handled at runtime with logging
    pytesseract = None  # type: ignore

from rapidfuzz import fuzz, process


@dataclass(frozen=True)
class StatementDefinition:
    """Configuration for a financial statement we want to extract."""

    name: str
    keywords: Sequence[str]
    sheet_name: str
    csv_name: str


CONFIG = {
    "fuzzy_title_threshold": 72,
    "dedup_threshold": 88,
    "total_drop_keywords": ["total", "subtotal", "net change", "net increase", "net decrease"],
    "total_keep_labels": {
        "Total Revenue",
        "Total Expenses",
        "Change In Net Assets",
        "Change In Net Assets Without Donor Restrictions",
        "Change In Net Assets With Donor Restrictions",
    },
    "ocr_dpi": 300,
    "statement_keywords": {
        "activities": StatementDefinition(
            name="Statement of Activities",
            keywords=(
                "statement of activities",
                "activities",
                "statement of revenues and expenses",
                "statement of revenues & expenses",
            ),
            sheet_name="Activities_YoY",
            csv_name="Activities_YoY.csv",
        ),
        "financial_position": StatementDefinition(
            name="Statement of Financial Position",
            keywords=(
                "statement of financial position",
                "balance sheet",
                "financial position",
            ),
            sheet_name="Financial_Position_YoY",
            csv_name="Financial_Position_YoY.csv",
        ),
    },
    "pdfplumber_table_settings": {
        "vertical_strategy": "lines",
        "horizontal_strategy": "lines",
    },
}


def setup_logging(log_dir: Path, level: str = "INFO") -> logging.Logger:
    """Configure logging to stream to stdout and a timestamped file."""

    log_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = log_dir / f"run_{timestamp}.log"
    logger = logging.getLogger("financial_consolidator")
    logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    formatter = logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")

    # Clear existing handlers to avoid duplicate logs
    for handler in list(logger.handlers):
        logger.removeHandler(handler)

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(formatter)

    logger.addHandler(file_handler)
    logger.addHandler(stream_handler)
    logger.info("Logging initialized. Writing detailed output to %s", log_path)
    return logger


def parse_year_from_filename(path: Path) -> Optional[int]:
    """Extract an integer fiscal year from filenames like FY2024.pdf."""

    match = re.search(r"fy(\d{4})", path.stem, flags=re.IGNORECASE)
    if not match:
        return None
    try:
        return int(match.group(1))
    except ValueError:
        return None


def find_statement_pages(
    pdf_path: Path,
    statement: StatementDefinition,
    logger: logging.Logger,
    threshold: int = CONFIG["fuzzy_title_threshold"],
) -> List[int]:
    """Identify pages likely containing the requested statement."""

    pages: List[int] = []
    if pdfplumber is None:
        logger.error("pdfplumber is not installed; cannot scan %s", pdf_path)
        return pages

    try:
        with pdfplumber.open(str(pdf_path)) as pdf:
            for index, page in enumerate(pdf.pages):
                text = page.extract_text() or ""
                best_score = 0
                for keyword in statement.keywords:
                    score = fuzz.partial_ratio(keyword.lower(), text.lower()) if text else 0
                    best_score = max(best_score, score)
                if best_score >= threshold:
                    pages.append(index)
                    logger.info(
                        "Matched '%s' on %s page %s with score %s",
                        statement.name,
                        pdf_path.name,
                        index + 1,
                        best_score,
                    )
    except Exception as exc:  # pragma: no cover - runtime failure reporting
        logger.exception("Failed to scan %s for %s: %s", pdf_path, statement.name, exc)

    return pages


def extract_tables_from_page(
    pdf_path: Path,
    page_number: int,
    logger: logging.Logger,
    use_ocr: bool = True,
) -> List[pd.DataFrame]:
    """Attempt multiple extraction strategies to pull tables from a page."""

    tables: List[pd.DataFrame] = []
    page_index_for_pdf = page_number + 1  # convert zero-based to PDF notation

    if pdfplumber is not None:
        try:
            with pdfplumber.open(str(pdf_path)) as pdf:
                page = pdf.pages[page_number]
                image_only = len(page.chars) == 0
                extracted = page.extract_tables(CONFIG["pdfplumber_table_settings"])
                if not extracted:
                    extracted = page.extract_tables()
                for table in extracted or []:
                    if table and any(any(cell for cell in row) for row in table):
                        df = pd.DataFrame(table)
                        if not df.empty:
                            tables.append(df)
                            logger.info(
                                "Extracted table via pdfplumber from %s page %s",
                                pdf_path.name,
                                page_index_for_pdf,
                            )
                if image_only and use_ocr:
                    logger.info(
                        "Page %s of %s appears image-only; scheduling OCR fallback",
                        page_index_for_pdf,
                        pdf_path.name,
                    )
        except Exception as exc:  # pragma: no cover - runtime failure reporting
            logger.warning(
                "pdfplumber failed on %s page %s: %s",
                pdf_path.name,
                page_index_for_pdf,
                exc,
            )

    if not tables and camelot is not None:
        try:
            camelot_tables = camelot.read_pdf(
                str(pdf_path),
                pages=str(page_index_for_pdf),
                flavor="lattice",
                strip_text="\n",
            )
            for table in camelot_tables:
                df = table.df
                if not df.empty:
                    tables.append(df)
                    logger.info(
                        "Extracted table via Camelot-lattice from %s page %s",
                        pdf_path.name,
                        page_index_for_pdf,
                    )
        except Exception as exc:  # pragma: no cover - runtime failure reporting
            logger.debug(
                "Camelot lattice failed on %s page %s: %s",
                pdf_path.name,
                page_index_for_pdf,
                exc,
            )

    if not tables and camelot is not None:
        try:
            camelot_tables = camelot.read_pdf(
                str(pdf_path),
                pages=str(page_index_for_pdf),
                flavor="stream",
                table_areas=None,
                strip_text="\n",
            )
            for table in camelot_tables:
                df = table.df
                if not df.empty:
                    tables.append(df)
                    logger.info(
                        "Extracted table via Camelot-stream from %s page %s",
                        pdf_path.name,
                        page_index_for_pdf,
                    )
        except Exception as exc:  # pragma: no cover - runtime failure reporting
            logger.debug(
                "Camelot stream failed on %s page %s: %s",
                pdf_path.name,
                page_index_for_pdf,
                exc,
            )

    if not tables and tabula is not None:
        try:
            tabula_tables = tabula.read_pdf(
                str(pdf_path),
                pages=str(page_index_for_pdf),
                multiple_tables=True,
                lattice=True,
            )
            for table in tabula_tables:
                if isinstance(table, pd.DataFrame) and not table.empty:
                    tables.append(table)
                    logger.info(
                        "Extracted table via tabula-py from %s page %s",
                        pdf_path.name,
                        page_index_for_pdf,
                    )
        except Exception as exc:  # pragma: no cover - runtime failure reporting
            logger.debug(
                "tabula-py failed on %s page %s: %s",
                pdf_path.name,
                page_index_for_pdf,
                exc,
            )

    # If we still do not have tables, attempt OCR + heuristic parsing
    if not tables and use_ocr:
        ocr_tables = ocr_page_if_needed(pdf_path, page_number, logger)
        if ocr_tables:
            tables.extend(ocr_tables)

    return tables


def ocr_page_if_needed(
    pdf_path: Path,
    page_number: int,
    logger: logging.Logger,
) -> List[pd.DataFrame]:
    """Perform OCR on an image-only page and parse heuristic tables."""

    if convert_from_path is None or pytesseract is None:
        logger.warning(
            "OCR requested for %s page %s but prerequisites are missing",
            pdf_path.name,
            page_number + 1,
        )
        return []

    try:
        images = convert_from_path(
            str(pdf_path),
            first_page=page_number + 1,
            last_page=page_number + 1,
            dpi=CONFIG["ocr_dpi"],
        )
    except Exception as exc:  # pragma: no cover - runtime failure reporting
        logger.warning("Failed to rasterize %s page %s: %s", pdf_path.name, page_number + 1, exc)
        return []

    tables: List[pd.DataFrame] = []
    for image in images:
        try:
            text = pytesseract.image_to_string(image)
        except Exception as exc:  # pragma: no cover - runtime failure reporting
            logger.warning("Tesseract failed on %s page %s: %s", pdf_path.name, page_number + 1, exc)
            continue
        logger.info("OCR invoked for %s page %s", pdf_path.name, page_number + 1)
        df = parse_lines_to_dataframe(text.splitlines(), logger)
        if df is not None and not df.empty:
            tables.append(df)
            logger.info(
                "Parsed OCR text into table for %s page %s",
                pdf_path.name,
                page_number + 1,
            )
    return tables


def parse_lines_to_dataframe(lines: Iterable[str], logger: logging.Logger) -> Optional[pd.DataFrame]:
    """Convert raw text lines into a two-column dataframe."""

    data: List[Tuple[str, str]] = []
    value_pattern = re.compile(r"([-−–—]?)\$?\(?[\d,]+(?:\.\d+)?\)?$")
    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            continue
        parts = line.split()
        if not parts:
            continue
        # Find the rightmost segment that looks numeric
        for i in range(len(parts) - 1, -1, -1):
            candidate = parts[i]
            if value_pattern.search(candidate):
                label = " ".join(parts[:i]).strip()
                amount = " ".join(parts[i:]).strip()
                if label:
                    data.append((label, amount))
                break

    if not data:
        logger.debug("Heuristic parsing failed to find numeric pairs in OCR text")
        return None

    df = pd.DataFrame(data, columns=["line_item", "amount"])
    return df


def clean_table(
    df: pd.DataFrame,
    statement: StatementDefinition,
    logger: logging.Logger,
) -> pd.DataFrame:
    """Normalize the structure and clean text and numeric fields."""

    if df is None or df.empty:
        return pd.DataFrame(columns=["line_item", "amount"])

    # Ensure at least two columns exist. If not, bail out gracefully.
    if df.shape[1] == 1:
        df["amount"] = df.iloc[:, 0]
        df.insert(0, "line_item", "")
    elif df.shape[1] >= 2:
        df = df.copy()
    else:
        return pd.DataFrame(columns=["line_item", "amount"])

    df.columns = [f"col_{i}" for i in range(len(df.columns))]
    df.rename(columns={"col_0": "line_item"}, inplace=True)

    numeric_cols = [col for col in df.columns if col != "line_item"]
    for col in numeric_cols:
        df[col] = df[col].apply(parse_numeric_value)

    if len(numeric_cols) > 1:
        df["amount"] = df[numeric_cols].apply(
            lambda row: sum(value for value in row if value is not None and not math.isnan(value)),
            axis=1,
        )
    else:
        df["amount"] = df[numeric_cols[0]]

    df = df[["line_item", "amount"]]

    df["line_item"] = df["line_item"].astype(str).apply(clean_line_item_text)
    df.dropna(subset=["line_item"], inplace=True)
    df = df[df["line_item"] != ""]

    # Remove rows where amount could not be parsed and is NaN
    df.dropna(subset=["amount"], inplace=True)

    dropped_totals: List[str] = []
    total_keywords = CONFIG["total_drop_keywords"]
    keep_labels = {label.lower() for label in CONFIG["total_keep_labels"]}
    filtered_rows: List[pd.Series] = []
    for _, row in df.iterrows():
        label_lower = row["line_item"].lower()
        if any(keyword in label_lower for keyword in total_keywords) and label_lower not in keep_labels:
            dropped_totals.append(row["line_item"])
            continue
        filtered_rows.append(row)

    if filtered_rows:
        df = pd.DataFrame(filtered_rows)
    else:
        df = pd.DataFrame(columns=["line_item", "amount"])

    if dropped_totals:
        logger.info(
            "Dropped subtotal/total rows from %s: %s",
            statement.name,
            "; ".join(dropped_totals),
        )

    return df


def clean_line_item_text(value: str) -> str:
    """Standardize whitespace, capitalization, and remove footnote markers."""

    text = value.strip()
    text = re.sub(r"[\*†‡]+", "", text)
    text = re.sub(r"\(\s*(note\s*)?\d+[a-zA-Z]?\s*\)", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text)
    text = text.strip()
    if not text:
        return ""
    # Preserve uppercase acronyms by converting only the first character of words
    words = [word if word.isupper() else word.capitalize() for word in text.split(" ")]
    return " ".join(words)


def parse_numeric_value(value: object) -> Optional[float]:
    """Parse financial string representations into floats."""

    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    text = text.replace("−", "-").replace("–", "-").replace("—", "-")
    text = re.sub(r"[\$€£]", "", text)
    text = text.replace(",", "")

    is_negative = False
    if text.startswith("(") and text.endswith(")"):
        is_negative = True
        text = text[1:-1]

    if text.startswith("-"):
        is_negative = not is_negative
        text = text[1:]

    text = text.strip()
    if text in {"", "-", "--"}:
        return None

    try:
        value = float(text)
    except ValueError:
        return None

    return -value if is_negative else value


def canonicalize_labels(
    df: pd.DataFrame,
    canonical_map: Dict[str, str],
    logger: logging.Logger,
    threshold: int = CONFIG["dedup_threshold"],
) -> pd.DataFrame:
    """Merge near-duplicate labels using fuzzy matching and maintain canonical map."""

    existing_labels = list(canonical_map.values())
    canonicalized: List[str] = []

    for label in df["line_item"].tolist():
        if label in canonical_map:
            canonicalized.append(canonical_map[label])
            continue
        if existing_labels:
            match = process.extractOne(label, existing_labels, scorer=fuzz.token_sort_ratio)
        else:
            match = None
        if match and match[1] >= threshold:
            canonical_label = match[0]
            canonical_map[label] = canonical_label
        else:
            canonical_label = label
            canonical_map[label] = canonical_label
            existing_labels.append(canonical_label)
            logger.debug("Added new canonical label: %s", canonical_label)
        canonicalized.append(canonical_label)

    df = df.copy()
    df["line_item"] = canonicalized
    df = df.groupby("line_item", as_index=False)["amount"].sum()
    return df


def union_years(
    statement_data: Dict[int, pd.DataFrame],
    logger: logging.Logger,
) -> pd.DataFrame:
    """Outer-join year-specific dataframes into a year-over-year table."""

    if not statement_data:
        return pd.DataFrame(columns=["line_item", "Change_vs_Prior"])

    all_labels = sorted({label for df in statement_data.values() for label in df["line_item"].tolist()})
    years_sorted = sorted(statement_data.keys())

    consolidated = pd.DataFrame({"line_item": all_labels})
    for year in years_sorted:
        year_df = statement_data[year]
        series = year_df.set_index("line_item")["amount"]
        consolidated[str(year)] = consolidated["line_item"].map(series).fillna(0.0)

    if len(years_sorted) >= 2:
        latest_year = str(years_sorted[-1])
        prior_year = str(years_sorted[-2])
        consolidated["Change_vs_Prior"] = consolidated[latest_year] - consolidated[prior_year]
    else:
        consolidated["Change_vs_Prior"] = 0.0

    return consolidated


def export_excel(
    activities_df: pd.DataFrame,
    financial_df: pd.DataFrame,
    output_dir: Path,
    logger: logging.Logger,
) -> None:
    """Export consolidated tables to Excel and CSV with formatting."""

    output_dir.mkdir(parents=True, exist_ok=True)
    excel_path = output_dir / "Consolidated_Financials.xlsx"
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        activities_df.to_excel(writer, sheet_name=CONFIG["statement_keywords"]["activities"].sheet_name, index=False)
        financial_df.to_excel(
            writer,
            sheet_name=CONFIG["statement_keywords"]["financial_position"].sheet_name,
            index=False,
        )

        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            for column_cells in worksheet.columns:
                column = column_cells[0].column_letter
                max_length = 0
                for cell in column_cells:
                    if cell.value is not None:
                        max_length = max(max_length, len(str(cell.value)))
                worksheet.column_dimensions[column].width = max_length + 2

    activities_csv = output_dir / CONFIG["statement_keywords"]["activities"].csv_name
    financial_csv = output_dir / CONFIG["statement_keywords"]["financial_position"].csv_name
    activities_df.to_csv(activities_csv, index=False)
    financial_df.to_csv(financial_csv, index=False)

    logger.info("Exported Excel workbook to %s", excel_path)
    logger.info("Exported CSV files to %s and %s", activities_csv, financial_csv)


def process_pdf_folder(folder: Path, logger: logging.Logger) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Process a folder of PDFs and return consolidated dataframes."""

    pdf_files = sorted(folder.glob("*.pdf"))
    if not pdf_files:
        raise FileNotFoundError(f"No PDF files found in {folder}")

    pdfs_by_year: Dict[int, Path] = {}
    for path in pdf_files:
        year = parse_year_from_filename(path)
        if year is None:
            logger.warning("Skipping %s because fiscal year could not be parsed", path.name)
            continue
        pdfs_by_year[year] = path

    if len(pdfs_by_year) != 3:
        logger.warning(
            "Expected three fiscal year PDFs but found %s. Proceeding with available files.",
            len(pdfs_by_year),
        )

    activities_data: Dict[int, pd.DataFrame] = {}
    financial_data: Dict[int, pd.DataFrame] = {}
    canonical_maps: Dict[str, Dict[str, str]] = {
        key: {} for key in CONFIG["statement_keywords"].keys()
    }

    for year, pdf_path in sorted(pdfs_by_year.items()):
        for key, statement_def in CONFIG["statement_keywords"].items():
            pages = find_statement_pages(pdf_path, statement_def, logger)
            if not pages:
                logger.warning("No pages found for %s in %s", statement_def.name, pdf_path.name)
                continue

            canonical_map = canonical_maps[key]
            year_tables: List[pd.DataFrame] = []
            for page_number in pages:
                tables = extract_tables_from_page(pdf_path, page_number, logger)
                for table in tables:
                    cleaned = clean_table(table, statement_def, logger)
                    if cleaned.empty:
                        continue
                    cleaned = canonicalize_labels(cleaned, canonical_map, logger)
                    cleaned["year"] = year
                    year_tables.append(cleaned)

            if not year_tables:
                logger.warning(
                    "No usable tables parsed for %s in %s",
                    statement_def.name,
                    pdf_path.name,
                )
                continue

            combined = pd.concat(year_tables, ignore_index=True)
            combined = combined.groupby("line_item", as_index=False)["amount"].sum()
            combined["year"] = year

            if key == "activities":
                activities_data[year] = combined[["line_item", "amount"]]
            else:
                financial_data[year] = combined[["line_item", "amount"]]

    activities_df = union_years(activities_data, logger)
    financial_df = union_years(financial_data, logger)
    return activities_df, financial_df


def run_smoke_tests(output_dir: Path, logger: logging.Logger) -> None:
    """Execute lightweight smoke tests to verify consolidation logic."""

    logger.info("Running smoke tests with synthetic data")

    activities_samples = {
        2022: pd.DataFrame(
            {
                "line_item": ["Contributions", "Program Revenue", "Total Revenue"],
                "amount": [100000.0, 25000.0, 125000.0],
            }
        ),
        2023: pd.DataFrame(
            {
                "line_item": ["Contributions", "Program Revenue", "Total Expenses"],
                "amount": [120000.0, 30000.0, 90000.0],
            }
        ),
        2024: pd.DataFrame(
            {
                "line_item": ["Contributions", "Change In Net Assets"],
                "amount": [150000.0, 20000.0],
            }
        ),
    }

    financial_samples = {
        2022: pd.DataFrame(
            {
                "line_item": ["Cash", "Investments", "Total Assets"],
                "amount": [50000.0, 150000.0, 200000.0],
            }
        ),
        2023: pd.DataFrame(
            {
                "line_item": ["Cash", "Investments", "Accounts Payable"],
                "amount": [60000.0, 155000.0, 25000.0],
            }
        ),
        2024: pd.DataFrame(
            {
                "line_item": ["Cash", "Accounts Payable", "Total Liabilities"],
                "amount": [70000.0, 30000.0, 30000.0],
            }
        ),
    }

    activities_df = union_years(activities_samples, logger)
    financial_df = union_years(financial_samples, logger)
    export_excel(activities_df, financial_df, output_dir, logger)
    logger.info("Smoke tests completed; sample output written to %s", output_dir)


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    """Parse command-line arguments."""

    parser = argparse.ArgumentParser(description="Consolidate nonprofit financial PDFs into Excel")
    parser.add_argument(
        "pdf_folder",
        nargs="?",
        type=Path,
        help="Folder containing three fiscal-year PDF files",
    )
    parser.add_argument(
        "--log-level",
        default="INFO",
        help="Logging level (default: INFO)",
    )
    parser.add_argument(
        "--smoke-test",
        action="store_true",
        help="Run smoke tests without reading PDFs",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> None:
    args = parse_args(argv)
    logger = setup_logging(Path("logs"), level=args.log_level)

    if args.smoke_test or args.pdf_folder is None:
        run_smoke_tests(Path("."), logger)
        return

    pdf_folder: Path = args.pdf_folder
    if not pdf_folder.exists():
        raise FileNotFoundError(f"Input folder {pdf_folder} does not exist")

    activities_df, financial_df = process_pdf_folder(pdf_folder, logger)
    export_excel(activities_df, financial_df, Path("."), logger)


if __name__ == "__main__":
    main()

