"""
pipeline.py — Config-driven NL-31 Investment extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import hashlib
import json
import logging
import os
import re
import sys
import tempfile
import yaml
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import nl31_extractor as _nl31

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")

QUARTER_INFO = "Upto the Quarter"
YEAR_INFO    = "Current Year"


# ─────────────────────────────────────────────────────────────────────────────
# LOCAL HELPERS  (pipeline-level — not in nl31_extractor)
# ─────────────────────────────────────────────────────────────────────────────

def _load_processed_log(log_path: str) -> dict:
    """Load incremental processing log from JSON. Returns empty dict if absent."""
    if os.path.exists(log_path):
        try:
            with open(log_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def _save_processed_log(log_path: str, log: dict) -> None:
    """Persist incremental processing log to JSON."""
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, indent=2, ensure_ascii=False)


def _processed_log_key(result_or_company, fiscal_year: Optional[str] = None, quarter: Optional[str] = None) -> str:
    """
    Build a stable processed-log key.

    Older versions keyed only by company, which caused Q1/Q2/Q3 entries to
    overwrite each other. This helper keeps every fiscal-year + quarter +
    company extraction independent while remaining easy to read in JSON.
    """
    if hasattr(result_or_company, "company_key"):
        return f"{result_or_company.fiscal_year}_{result_or_company.quarter}_{result_or_company.company_key}"
    return f"{fiscal_year}_{quarter}_{result_or_company}"


def _canonical_company_key(raw: str) -> Optional[str]:
    """Normalise a raw company string to a COMPANY_MAP key, or None."""
    if not raw:
        return None
    normalised = raw.strip().lower().replace(" ", "").replace("-", "").replace("_", "")
    # Try direct lookup
    if normalised in _nl31.COMPANY_MAP:
        return normalised
    # Alias lookup via detect_company_from_filename (pass as pseudo-filename)
    detected = _nl31.detect_company_from_filename(normalised + ".pdf")
    return detected if detected else None


def _count_investments(data: dict) -> int:
    """Count non-empty investment rows extracted by the NL-31 extractor."""
    if not data:
        return 0

    investments = data.get("investments", [])
    count = 0

    for inv in investments:
        if isinstance(inv, dict):
            numeric_fields = [
                # NL-31 actual numeric fields
                "cq_investment",
                "cq_income",
                "cq_gross_yield",
                "cq_net_yield",

                "ytd_cy_investment",
                "ytd_cy_income",
                "ytd_cy_gross_yield",
                "ytd_cy_net_yield",

                "ytd_py_investment",
                "ytd_py_income",
                "ytd_py_gross_yield",
                "ytd_py_net_yield",

                # Backward-compatible fallback fields
                "cost",
                "book_value",
                "market_value",
                "gross_yield",
                "net_yield",
                "income",
            ]

            if any(inv.get(f) not in (None, "") for f in numeric_fields):
                count += 1

    return count


def _get_company_meta(key: str) -> tuple:
    """Return (display_name, company_code, sector, industry_competitors, gi_type)."""
    if not key:
        return ("", "99-UNKNOWN", "", "", "")
    return _nl31.COMPANY_MAP.get(key, (key.upper(), f"99-{key.upper()}", "", "", "GI Company"))


def _results_from_log(log: dict, quarter: str, year: int,
                      quarter_info: str, year_info: str) -> list:
    """Reconstruct result list from the processed log for workbook writes."""
    results = []
    for company_key, entry in log.items():
        if entry.get("status") not in ("success", "partial"):
            continue
        if entry.get("quarter") != quarter or entry.get("year") != year:
            continue
        results.append({
            "filename":             entry.get("filename", ""),
            "data":                 entry.get("data", {}),
            "company_name":         entry.get("company_name", ""),
            "company_code":         entry.get("company_code", ""),
            "quarter":              quarter,
            "quarter_info":         quarter_info,
            "year":                 year,
            "year_info":            year_info,
            "sector":               entry.get("sector", ""),
            "industry_competitors": entry.get("industry_competitors", ""),
            "gi_companies_type":    entry.get("gi_companies_type", ""),
        })
    return results


def _write_master_excel(master_path: str, all_results: list,
                        quarter: str, year: int, stats: dict = None) -> None:
    """
    Write (or overwrite) the master consolidated NL-31 workbook.

    Delegates to nl31_extractor.build_consolidated_nl31_excel, then appends
    validation sheets.
    """
    from openpyxl import load_workbook as _lw
    import io

    year_info = YEAR_INFO
    year_str  = str(year)

    # Reconstruct the `results` list expected by build_consolidated_nl31_excel
    formatted_results = []
    for r in all_results:
        data = r.get("data", {})
        meta = {
            "company_key":  _canonical_company_key(r.get("company_name", "").lower()) or "",
            "source_file":  r.get("filename", ""),
        }
        if isinstance(data, dict) and "meta" not in data:
            data["meta"] = meta
        elif not isinstance(data, dict):
            data = {"meta": meta, "investments": [], "total": {}}
        formatted_results.append(data)

    buf = _nl31.build_consolidated_nl31_excel(
        formatted_results, quarter, year_str, year_info
    )

    # Append validation sheets
    issues = _nl31.run_nl31_validations(formatted_results)
    wb = _lw(buf)
    _nl31.append_nl31_validation_sheets(wb, issues)

    final_buf = io.BytesIO()
    wb.save(final_buf)
    final_buf.seek(0)

    Path(master_path).parent.mkdir(parents=True, exist_ok=True)
    with open(master_path, "wb") as f:
        f.write(final_buf.read())


def _slice_pdf_to_tempfile(pdf_path: str, start_page: int, end_page: int) -> str:
    """
    Extract a page range from a large consolidated PDF and write it to a temp file.

    Important:
    - Use PyMuPDF first because pypdf can throw MemoryError on large PDFs.
    - Fall back to pypdf only if PyMuPDF is unavailable/fails.
    - If both fail, return the original PDF path instead of crashing the pipeline.

    Pages are 0-indexed; start_page and end_page are inclusive.
    """
    start_page = max(0, int(start_page))
    end_page = max(start_page, int(end_page))

    # ------------------------------------------------------------------
    # 1. Preferred method: PyMuPDF
    # ------------------------------------------------------------------
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz

        doc = fitz.open(pdf_path)
        page_count = len(doc)

        if page_count == 0:
            logger.warning(f"  Empty PDF detected, using full file instead: {pdf_path}")
            doc.close()
            return pdf_path

        safe_start = min(start_page, page_count - 1)
        safe_end = min(end_page, page_count - 1)

        sub_doc = fitz.open()
        sub_doc.insert_pdf(doc, from_page=safe_start, to_page=safe_end)

        tmp = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
        tmp_path = tmp.name
        tmp.close()

        sub_doc.save(tmp_path)
        sub_doc.close()
        doc.close()

        return tmp_path

    except Exception as fitz_error:
        logger.warning(
            f"  PyMuPDF slicing failed for {os.path.basename(pdf_path)} "
            f"pages {start_page + 1}-{end_page + 1}: "
            f"{type(fitz_error).__name__}: {repr(fitz_error)}. "
            f"Trying pypdf fallback."
        )

    # ------------------------------------------------------------------
    # 2. Fallback method: pypdf
    # ------------------------------------------------------------------
    try:
        import pypdf

        reader = pypdf.PdfReader(pdf_path)
        writer = pypdf.PdfWriter()

        page_count = len(reader.pages)

        if page_count == 0:
            logger.warning(f"  Empty PDF detected, using full file instead: {pdf_path}")
            return pdf_path

        safe_start = min(start_page, page_count - 1)
        safe_end = min(end_page, page_count - 1)

        for i in range(safe_start, safe_end + 1):
            writer.add_page(reader.pages[i])

        tmp = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
        tmp_path = tmp.name
        tmp.close()

        with open(tmp_path, "wb") as f:
            writer.write(f)

        return tmp_path

    except MemoryError as memory_error:
        logger.warning(
            f"  pypdf MemoryError while slicing large PDF "
            f"{os.path.basename(pdf_path)}. Using full PDF instead. "
            f"Error: {type(memory_error).__name__}: {repr(memory_error)}"
        )
        return pdf_path

    except Exception as pypdf_error:
        logger.warning(
            f"  pypdf slicing failed for {os.path.basename(pdf_path)} "
            f"pages {start_page + 1}-{end_page + 1}: "
            f"{type(pypdf_error).__name__}: {repr(pypdf_error)}. "
            f"Using full PDF instead."
        )
        return pdf_path


def _find_nl31_section_pages(pdf_path: str, keywords: list, min_matches: int) -> Optional[Tuple[int, int]]:
    """
    Scan a consolidated PDF for the actual NL-31 section.

    Why this is stricter than simple keyword matching:
    consolidated PDFs often contain index/cover/summary pages that mention
    generic words such as Statement of Investment, Book Value, Market Value,
    Income on Investment, etc. The old detector treated those pages as NL-31,
    sliced page 1, and the extractor then returned 0/1 rows.

    Returns:
        (start_page, end_page), 0-indexed and inclusive, or None when no
        reliable NL-31 page is found.
    """
    try:
        import pdfplumber

        def norm(value: str) -> str:
            return re.sub(r"\s+", " ", (value or "").upper()).strip()

        def has_any(text: str, phrases: List[str]) -> bool:
            return any(p in text for p in phrases)

        def is_probable_toc_or_cover(text: str) -> bool:
            toc_markers = [
                "TABLE OF CONTENTS",
                "CONTENTS",
                "INDEX",
                "PAGE NO",
                "PAGE NUMBER",
                "DISCLOSURES",
                "FORWARD LOOKING",
            ]
            return has_any(text, toc_markers)

        def is_actual_nl31_page(text: str) -> bool:
            has_nl31_code = has_any(text, [
                "NL-31",
                "NL 31",
                "NL31",
                "FORM NL-31",
                "FORM NL 31",
                "FORM NL31",
            ])

            has_nl31_title = has_any(text, [
                "STATEMENT OF INVESTMENT",
                "STATEMENT OF INVESTMENTS",
                "INCOME ON INVESTMENT",
                "INCOME ON INVESTMENTS",
            ])

            has_table_columns = (
                has_any(text, ["CURRENT QUARTER", "CURRENT QTR", "CURRENT PERIOD"])
                and has_any(text, ["YEAR TO DATE", "YTD"])
                and has_any(text, ["GROSS YIELD", "GROSS YIELD %"])
                and has_any(text, ["NET YIELD", "NET YIELD %"])
            )

            has_investment_category = has_any(text, [
                "CATEGORY OF INVESTMENT",
                "CATEGORY OF INVESTMENTS",
                "INVESTMENT CATEGORY",
                "TYPE OF INVESTMENT",
            ])

            has_amount_headers = has_any(text, [
                "BOOK VALUE",
                "MARKET VALUE",
                "FAIR VALUE",
                "INVESTMENT INCOME",
            ])

            # Strong positive checks. The page should either explicitly identify
            # NL-31 or have the real NL-31 title plus its table structure.
            return (
                has_nl31_code and (has_nl31_title or has_investment_category or has_amount_headers)
            ) or (
                has_nl31_title and has_table_columns
            ) or (
                has_nl31_title and has_investment_category and has_amount_headers
            )

        def is_continuation_page(text: str) -> bool:
            return (
                has_any(text, ["CATEGORY OF INVESTMENT", "CATEGORY OF INVESTMENTS"])
                or has_any(text, ["CURRENT QUARTER", "YEAR TO DATE", "GROSS YIELD", "NET YIELD"])
                or has_any(text, ["TOTAL", "GOVERNMENT SECURITIES", "APPROVED INVESTMENTS", "OTHER INVESTMENTS"])
            )

        with pdfplumber.open(pdf_path) as pdf:
            start = None
            end = None

            for i, page in enumerate(pdf.pages):
                text = norm(page.extract_text() or "")
                if not text:
                    continue

                # Keep the legacy keyword score as a weak signal only. It is
                # never enough by itself, because that caused the page-1 issue.
                hits = sum(1 for kw in (keywords or []) if norm(str(kw)) in text)
                strong_page = is_actual_nl31_page(text)

                if is_probable_toc_or_cover(text) and not strong_page:
                    continue

                if strong_page or (hits >= max(min_matches + 2, 5) and is_continuation_page(text)):
                    if start is None:
                        start = i
                    end = i
                    continue

                if start is not None:
                    if is_continuation_page(text):
                        end = i
                    else:
                        break

            if start is not None:
                return (start, end if end is not None else start)

    except Exception as exc:
        logger.warning(
            f"  NL-31 dynamic page detection failed for {os.path.basename(pdf_path)}: "
            f"{type(exc).__name__}: {repr(exc)}"
        )

    return None

def _file_hash(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_quarters(quarters_config) -> List[str]:
    if quarters_config in ("all", ["all"]):
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, list):
        return [str(q).strip() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


# ─────────────────────────────────────────────────────────────────────────────
# DATA CLASSES
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class ScanResult:
    pdf_path: str
    fname: str
    company_key: str
    quarter: str
    fiscal_year: str
    year: int
    source_type: str  # "direct" or "consolidated"
    file_hash: str


# ─────────────────────────────────────────────────────────────────────────────
# SCAN
# ─────────────────────────────────────────────────────────────────────────────

def scan(config: Dict[str, Any]) -> Tuple[List[ScanResult], List[str], List[str]]:
    base_path   = config.get("base_path", "").strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters     = _resolve_quarters(config.get("quarters", "all"))

    if not base_path:
        raise ValueError("base_path is not set in extraction_config.yaml")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")

    results: List[ScanResult] = []
    unrecognized: List[str]   = []
    redundant: List[str]      = []

    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue

        try:
            year = int(str(fy).replace("FY", ""))
        except ValueError:
            year = 2025

        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue

            direct_companies: set = set()

            # --- Scan NL31/ subfolder (individual files) ---
            direct_path = os.path.join(q_path, "NL31")
            if os.path.isdir(direct_path):
                for fname in sorted(os.listdir(direct_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl31.detect_company_from_filename(fname) or None
                    if company_key:
                        pdf_path = os.path.abspath(os.path.join(direct_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="direct",
                            file_hash=_file_hash(pdf_path),
                        ))
                        direct_companies.add(company_key)
                    else:
                        unrecognized.append(
                            os.path.abspath(os.path.join(direct_path, fname))
                        )

            # --- Scan Consolidated/ subfolder ---
            consol_path = os.path.join(q_path, "Consolidated")
            if config.get("consolidated_mode", "dynamic") != "skip" and os.path.isdir(consol_path):
                for fname in sorted(os.listdir(consol_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl31.detect_company_from_filename(fname) or None
                    if company_key is None:
                        unrecognized.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    if company_key in direct_companies:
                        redundant.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    pdf_path = os.path.abspath(os.path.join(consol_path, fname))
                    results.append(ScanResult(
                        pdf_path=pdf_path,
                        fname=fname,
                        company_key=company_key,
                        quarter=quarter,
                        fiscal_year=str(fy),
                        year=year,
                        source_type="consolidated",
                        file_hash=_file_hash(pdf_path),
                    ))

    logger.info(
        f"Scan complete: {len(results)} detected, "
        f"{len(unrecognized)} unrecognized, {len(redundant)} redundant"
    )
    return results, unrecognized, redundant


# ─────────────────────────────────────────────────────────────────────────────
# FILTER
# ─────────────────────────────────────────────────────────────────────────────

def filter_unprocessed(
    scan_results: List[ScanResult],
    log: dict,
    force: bool = False,
    force_company: Optional[List[str]] = None,
) -> List[ScanResult]:
    if force:
        return list(scan_results)

    out = []
    for r in scan_results:
        if force_company:
            if r.company_key in force_company:
                out.append(r)
            continue
        entry = log.get(_processed_log_key(r))
        already_done = (
            entry and
            entry.get("status") in ("success", "partial") and
            entry.get("quarter") == r.quarter and
            entry.get("year") == r.year
        )
        if not already_done:
            out.append(r)

    return out


# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def validate_config(config: dict) -> None:
    if not config.get("base_path", "").strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not config.get("master_sheet_path", "").strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not config.get("processed_log_path", "").strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="NL-31 Config-Driven Extraction Pipeline")
    parser.add_argument("--force", action="store_true",
                        help="Re-extract all files regardless of processed log")
    parser.add_argument("--force-company", nargs="+", default=None,
                        help="Re-extract only these company keys across all quarters")
    parser.add_argument("--quarter", nargs="+", default=None,
                        help="Override config quarters e.g. --quarter Q1 Q3")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would be extracted without running")
    parser.add_argument("--skip-consolidated", action="store_true",
                        help="Ignore consolidated PDFs this run")
    parser.add_argument("--config", type=str, default=CONFIG_PATH,
                        help="Path to config file (default: extraction_config.yaml)")
    args = parser.parse_args()

    # --- Load and validate config ---
    try:
        config = load_config(args.config)
        print(f"DEBUG: Using config from {args.config}")
        print(f"DEBUG: base_path is {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    if args.force_company:
        args.force_company = [_canonical_company_key(k) for k in args.force_company
                              if _canonical_company_key(k)]

    # --- Scan for PDFs ---
    logger.info("Scanning folder structure...")
    try:
        scan_results, unrecognized, redundant = scan(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    if not scan_results:
        logger.info("No PDFs found matching the config. Check base_path and fiscal_years.")
        sys.exit(0)

    # --- Filter to unprocessed ---
    log_path = config["processed_log_path"]
    log = _load_processed_log(log_path)
    to_process = filter_unprocessed(
        scan_results, log,
        force=args.force,
        force_company=args.force_company,
    )

    if not to_process:
        logger.info("All files are up-to-date. Nothing to extract.")
        logger.info("Use --force to re-extract everything.")
        sys.exit(0)

    # --- Dry run ---
    if args.dry_run:
        ind_map = defaultdict(set)
        con_map = defaultdict(set)

        for r in to_process:
            meta = _get_company_meta(r.company_key)
            display_name = (meta[0] or r.company_key.replace("_", " ").title())
            if r.source_type == "direct":
                ind_map[display_name].add(r.quarter)
            else:
                con_map[display_name].add(r.quarter)

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        print(f"\nINDIVIDUAL ({len(ind_map)} companies):")
        for name in sorted(ind_map.keys()):
            qs = ", ".join(sorted(list(ind_map[name])))
            print(f"  - {name:25s} ({qs})")

        print(f"\nCONSOLIDATED ({len(con_map)} companies):")
        for name in sorted(con_map.keys()):
            qs = ", ".join(sorted(list(con_map[name])))
            print(f"  - {name:25s} ({qs})")

        if unrecognized:
            print(f"\nUNDETECTED FILES ({len(unrecognized)}):")
            for path in sorted(unrecognized):
                print(f"  [!] {os.path.basename(path)}  ({path})")

        if redundant:
            print(f"\nREDUNDANT CONSOLIDATED FILES (SKIPPED) ({len(redundant)}):")
            for path in sorted(redundant):
                print(f"  [-] {os.path.basename(path)}  (Direct file already exists)")

        print("\n" + "=" * 60)
        sys.exit(0)

    # --- Extract ---
    master_path  = config["master_sheet_path"]
    nl31_kws     = config.get("nl31_keywords", ["NL-31", "STATEMENT OF INVESTMENT",
                                                  "BOOK VALUE", "MARKET VALUE"])
    nl31_min     = int(config.get("nl31_keyword_min_matches", 3))
    nl31_overrides = config.get("nl31_page_overrides") or {}
    consol_mode  = config.get("consolidated_mode", "dynamic")

    succeeded  = 0
    failed     = 0
    failed_files = []
    new_results  = []

    for result in to_process:
        logger.info(
            f"Extracting [{result.source_type}] {result.company_key} "
            f"{result.fiscal_year} {result.quarter}"
        )

        tmp_path = None
        try:
            pdf_path_to_use = result.pdf_path

            if result.source_type == "direct":
                logger.info("  Processing full file (direct)")

            elif result.source_type == "consolidated":
                if consol_mode == "skip":
                    logger.info("  Skipped (consolidated_mode=skip)")
                    continue

                override = nl31_overrides.get(result.company_key) or {}
                if "start" in override:
                    s = int(override["start"]) - 1
                    e = int(override.get("end", override["start"])) - 1
                    tmp_path = _slice_pdf_to_tempfile(result.pdf_path, s, e)
                    pdf_path_to_use = tmp_path
                    logger.info(f"  Using hard page override: pages {s+1} to {e+1}")
                else:
                    min_m = int(override.get("min_matches", nl31_min))
                    section_range = _find_nl31_section_pages(result.pdf_path, nl31_kws, min_m)
                    if section_range:
                        tmp_path = _slice_pdf_to_tempfile(result.pdf_path, *section_range)
                        pdf_path_to_use = tmp_path
                        logger.info(
                            f"  Detected NL-31 section: pages "
                            f"{section_range[0]+1} to {section_range[1]+1}"
                        )
                    else:
                        logger.warning(
                            f"  Could not find NL-31 section in consolidated PDF, "
                            f"using full file: {result.pdf_path}"
                        )

            data = _nl31.extract_nl31_from_pdf(pdf_path_to_use)
            filled = _count_investments(data) if data else 0
            used_full_pdf_fallback = False

            # Safety fallback for consolidated PDFs:
            # If the detected NL-31 slice produces too few rows, the detected page
            # was probably an index/cover/summary page. Retry the full PDF and keep
            # whichever result has more extracted investment rows.
            if result.source_type == "consolidated" and filled < 3 and pdf_path_to_use != result.pdf_path:
                logger.warning(
                    f"  Low extraction from detected NL-31 slice ({filled} rows). "
                    f"Retrying full consolidated PDF."
                )

                full_data = _nl31.extract_nl31_from_pdf(result.pdf_path)
                full_filled = _count_investments(full_data) if full_data else 0

                if full_filled > filled:
                    logger.info(
                        f"  Full PDF retry improved extraction: {filled} -> {full_filled} rows"
                    )
                    data = full_data
                    filled = full_filled
                    used_full_pdf_fallback = True
                else:
                    logger.info(
                        f"  Full PDF retry did not improve extraction: {filled} -> {full_filled} rows"
                    )

            status = "success" if filled >= 3 else "partial" if filled > 0 else "failed"

            meta = _get_company_meta(result.company_key)
            extraction = {
                "filename":             result.fname,
                "data":                 data or {},
                "company_name":         meta[0],
                "company_code":         meta[1],
                "quarter":              result.quarter,
                "quarter_info":         QUARTER_INFO,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "sector":               meta[2],
                "industry_competitors": meta[3],
                "gi_companies_type":    meta[4],
            }
            new_results.append(extraction)

            log_key = _processed_log_key(result)
            log[log_key] = {
                "filename":             result.fname,
                "status":               status,
                "extracted_at":         datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "values_extracted":     filled,
                "source_type":          (
                    "consolidated_full_pdf_fallback"
                    if used_full_pdf_fallback
                    else "consolidated_slice"
                    if result.source_type == "consolidated"
                    else "individual"
                ),
                "fiscal_year":          result.fiscal_year,
                "quarter":              result.quarter,
                "quarter_info":         QUARTER_INFO,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "company_name":         meta[0],
                "company_code":         meta[1],
                "sector":               meta[2],
                "industry_competitors": meta[3],
                "gi_companies_type":    meta[4],
                "data":                 data or {},
            }
            _save_processed_log(log_path, log)

            succeeded += 1
            logger.info(f"  Done: {result.company_key} ({filled} investments found, {status})")

        except Exception as e:
            error_text = f"{type(e).__name__}: {repr(e)}"
            logger.error(f"  Failed: {result.company_key} — {error_text}", exc_info=True)
            failed += 1
            failed_files.append((result.pdf_path, error_text))

        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass

    # --- Write output workbook ---
    if new_results:
        Path(master_path).parent.mkdir(parents=True, exist_ok=True)
        last = to_process[-1]
        all_results = _results_from_log(
            log, last.quarter, last.year, QUARTER_INFO, YEAR_INFO
        )
        fresh_codes = {r["company_code"] for r in new_results}
        all_results = [r for r in all_results if r["company_code"] not in fresh_codes]
        all_results.extend(new_results)

        stats = {
            "files_processed": succeeded + failed,
            "files_succeeded": succeeded,
            "files_failed":    failed,
        }
        logger.info(f"Writing master workbook to {master_path}")
        _write_master_excel(master_path, all_results, last.quarter, last.year, stats=stats)
        logger.info(f"Saved: {master_path}")

    # --- Summary ---
    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Succeeded: {succeeded}")
    logger.info(f"  Failed:    {failed}")
    if failed_files:
        logger.info("  Failed files:")
        for path, reason in failed_files:
            logger.info(f"    {path} — {reason}")


if __name__ == "__main__":
    main()
