#!/usr/bin/env python3
"""Deterministic PDF datasheet ingestion -> Excel catalog. No LLM/API calls."""
from __future__ import annotations

import argparse
import logging
import re
import sys
from pathlib import Path
from typing import Any

import pandas as pd
import pdfplumber
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

LOG = logging.getLogger("rapidflare_ingest")

KNOWN_SPEC_TYPES = {
    "I/O", "Power", "Memory", "Storage", "Thermal", "Identity", "Software",
    "Ecosystem", "Compliance", "Mechanical", "Performance", "Connectivity",
    "Compatibility", "Environmental", "Compute", "Application",
}
# Attributes whose values are labels, not number+unit ("802.3af", "5G", "4G/LTE").
# Parsing them as number+unit corrupts them (802.3af -> 802.3 + "af").
TEXT_ATTRIBUTES = {"PoE Standard", "Cellular", "WiFi/Bluetooth"}
TABLE_HEADER = ("spec type", "attribute", "value")


def clean(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def canonical_product_name(pdf_path: Path, page_text: str) -> str:
    """Prefer the first non-empty line after an optional 'Page N' marker."""
    lines = [clean(x) for x in page_text.splitlines() if clean(x)]
    lines = [x for x in lines if not re.fullmatch(r"Page\s+\d+", x, re.I)]
    # First title-like line is the PDF's product name; filename is fallback.
    return lines[0] if lines else pdf_path.stem.replace("_", " ")


def normalise(raw: str, attribute: str = "", source_kind: str = "table"
              ) -> tuple[Any, str | None, float | None, float | None]:
    """Return (normalised value, unit, range_min, range_max); retain raw separately."""
    value = clean(raw)
    if not value:
        return None, None, None, None

    # Label-type attributes and free-text description facts are kept verbatim.
    if attribute in TEXT_ATTRIBUTES or source_kind == "description":
        return value, None, None, None

    # Preserve Yes/No and descriptive strings.
    if value.lower() in {"yes", "no", "true", "false"}:
        return value, None, None, None

    # Ranges, including en/em dash and hyphen. Avoid treating model names as ranges.
    m = re.fullmatch(
        r"\s*(-?\d[\d,]*(?:\.\d+)?)\s*[–—-]\s*(-?\d[\d,]*(?:\.\d+)?)\s*([A-Za-z%°][A-Za-z0-9/%°²³._-]*)?\s*",
        value,
    )
    if m:
        lo, hi = float(m.group(1).replace(",", "")), float(m.group(2).replace(",", ""))
        unit = m.group(3)
        lo_out = int(lo) if lo.is_integer() else lo
        hi_out = int(hi) if hi.is_integer() else hi
        return f"{lo_out}–{hi_out}", unit, lo, hi

    # Scalar number plus optional unit.
    m = re.fullmatch(
        r"\s*(-?\d[\d,]*(?:\.\d+)?)\s*([A-Za-z%°][A-Za-z0-9/%°²³._-]*)?\s*",
        value,
    )
    if m:
        number = float(m.group(1).replace(",", ""))
        number = int(number) if number.is_integer() else number
        return number, m.group(2), None, None

    return value, None, None, None


def _table_rows_from_pdf(page) -> list[list[str]]:
    """Try pdfplumber table extraction with conservative grid/line strategies."""
    settings = {
        "vertical_strategy": "lines",
        "horizontal_strategy": "lines",
        "intersection_tolerance": 5,
        "snap_tolerance": 3,
        "join_tolerance": 3,
        "edge_min_length": 15,
    }
    try:
        tables = page.extract_tables(table_settings=settings) or []
    except Exception as exc:
        LOG.warning("Table extraction error on page %s: %s", page.page_number, exc)
        tables = []
    rows = []
    for table in tables:
        for row in table or []:
            rows.append([clean(c) for c in (row or [])])
    return rows


def _parse_rows(rows: list[list[str]], source_file: str, page_num: int,
                warnings: list[dict]) -> list[dict]:
    records: list[dict] = []
    current = None
    header_seen = False
    for row in rows:
        cells = [clean(c) for c in row]
        if not any(cells):
            continue
        joined = " ".join(cells).lower()
        if all(h in joined for h in TABLE_HEADER):
            header_seen = True
            continue
        if len(cells) >= 3 and cells[0] in KNOWN_SPEC_TYPES:
            spec_type, attribute, value = cells[0], cells[1], cells[2]
            if not attribute and current:
                current["attribute"] += " " + value
                warnings.append({"source_file": source_file, "page": page_num,
                                 "warning": "Wrapped table row appended to prior attribute"})
                continue
            if not attribute or not value:
                if current:
                    # A continuation row may put text in only the attribute or value cell.
                    if attribute and not value:
                        current["attribute"] += " " + attribute
                    elif value and not attribute:
                        current["raw_value"] += " " + value
                    warnings.append({"source_file": source_file, "page": page_num,
                                     "warning": "Possible wrapped table row"})
                    continue
            current = {
                "spec_type": spec_type, "attribute": attribute, "raw_value": value,
                "source_file": source_file, "page": page_num, "source_kind": "table"
            }
            records.append(current)
        elif current and len(cells) >= 2:
            # Continuation text from a wrapped cell; table geometry can vary by PDF.
            nonempty = [c for c in cells if c]
            if nonempty:
                current["raw_value"] += " " + " ".join(nonempty)
                warnings.append({"source_file": source_file, "page": page_num,
                                 "warning": "Unclassified continuation row appended to prior value"})
    return records


def _parse_text_fallback(text: str, source_file: str, page_num: int,
                         warnings: list[dict]) -> list[dict]:
    """Parse text lines when table extraction yields no usable rows."""
    lines = [clean(line) for line in text.splitlines() if clean(line)]
    records = []
    current = None
    for line in lines:
        low = line.lower()
        if all(h in low for h in TABLE_HEADER):
            continue
        # Match known type followed by attribute and value. Tabs/multiple spaces
        # are normally retained by pdfplumber's layout extraction.
        match = re.match(
            r"^(" + "|".join(re.escape(x) for x in sorted(KNOWN_SPEC_TYPES, key=len, reverse=True)) +
            r")\s{1,}(.+?)\s{2,}(.+)$", line
        )
        if match:
            current = {
                "spec_type": match.group(1),
                "attribute": clean(match.group(2)),
                "raw_value": clean(match.group(3)),
                "source_file": source_file, "page": page_num, "source_kind": "table"
            }
            records.append(current)
        elif current and not re.match(r"^Page\s+\d+", line, re.I):
            # A continuation line is attached to the value, not guessed as a new row.
            current["raw_value"] += " " + line
            warnings.append({"source_file": source_file, "page": page_num,
                             "warning": "Text fallback appended continuation line; verify manually"})
    if records:
        warnings.append({"source_file": source_file, "page": page_num,
                         "warning": "Used text fallback instead of table extraction"})
    return records


def parse_description(page1_text: str, source_file: str, warnings: list[dict]) -> list[dict]:
    """Extract only explicitly labelled/common description facts; uncertain matches omitted."""
    # Only the description paragraph: stop at the "Specifications" heading so the
    # table text is never regexed as if it were description text.
    head = re.split(r"\bSpecifications\b", page1_text, maxsplit=1)[0]
    text = clean(head)
    # Explicit negation is recorded as "No", never as a positive fact.
    negations = [("dGPU Support", r"\bno\s+dGPU\s+support\b|\bwithout\s+dGPU\s+support\b")]
    patterns = [
        ("Price", r"\$\s?\d[\d,]*(?:\.\d{2})?"),
        ("Part Number", r"\bP/N\s*[:#]?\s*[A-Z0-9-]+"),
        ("Power (description)", r"\bup to\s+\d[\d,]*(?:\.\d+)?\s*W\b"),
        ("Lifecycle Year", r"\b(?:lifecycle|available)\b[^.;,]{0,60}?\b(20\d{2})\b"),
        ("Ethernet Ports/Speed", r"\b\d+\s*x\s*\d+(?:\.\d+)?\s*GbE\b"),
        ("Wi-Fi", r"\bWi-?Fi\s+[0-9A-Za-z.]+\b"),
        ("Safety MCU", r"\bsafety MCU\b"),
        ("dGPU Support", r"\bwith\s+dGPU\s+support\b"),
        ("Ethernet RJ45", r"\b\d+(?:\.\d+)?\s*GbE\s+RJ-?45\b"),
        ("ConnectX", r"\b(?:dual\s+)?100\s*Gb/s\s+ConnectX-7\b"),
    ]
    found = []
    for attribute, pattern in negations:
        for match in re.findall(pattern, text, flags=re.I):
            found.append({"spec_type": "Ecosystem", "attribute": attribute,
                          "raw_value": "No", "source_file": source_file, "page": 1,
                          "source_kind": "description"})
            warnings.append({"source_file": source_file, "page": 1,
                             "warning": f'Description negation recorded as No: "{clean(match)}"'})
    for attribute, pattern in patterns:
        matches = re.findall(pattern, text, flags=re.I)
        if len(matches) > 1:
            warnings.append({"source_file": source_file, "page": 1,
                             "warning": f"Description has {len(matches)} matches for {attribute}; review"})
        for match in matches:
            raw = clean(match)
            if attribute == "dGPU Support":
                raw = "Yes"
            found.append({
                "spec_type": "Identity" if attribute in {"Price", "Part Number", "Lifecycle Year"} else "Ecosystem",
                "attribute": attribute, "raw_value": raw,
                "source_file": source_file, "page": 1, "source_kind": "description"
            })
    return found


def product_type(records: list[dict]) -> str:
    """Rule: explicit Device Type wins; else System if I/O or Mechanical specs exist."""
    for record in records:
        if record["attribute"].strip().lower() == "device type":
            return record["raw_value"]
    if any(r["spec_type"] in {"I/O", "Mechanical"} for r in records):
        return "System"
    return "Module / Dev Kit"


def parse_pdf(pdf_path: Path, warnings: list[dict]) -> tuple[str, list[dict]]:
    all_records: list[dict] = []
    first_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text(layout=True) or page.extract_text() or ""
            if page_num == 1:
                first_text = text
            rows = _table_rows_from_pdf(page)
            page_records = _parse_rows(rows, pdf_path.name, page_num, warnings)
            if not page_records:
                page_records = _parse_text_fallback(text, pdf_path.name, page_num, warnings)
            all_records.extend(page_records)
    all_records.extend(parse_description(first_text, pdf_path.name, warnings))
    name = canonical_product_name(pdf_path, first_text)
    if not all_records:
        warnings.append({"source_file": pdf_path.name, "page": None,
                         "warning": "No specification rows extracted"})
    return name, all_records


def build_catalog(input_dir: Path, output_path: Path) -> dict:
    pdfs = sorted(input_dir.glob("*.pdf"))
    if not pdfs:
        raise FileNotFoundError(f"No PDF files found in {input_dir}")

    warnings: list[dict] = []
    product_records: list[dict] = []
    long_rows: list[dict] = []
    seen_names = set()

    for pdf in pdfs:
        LOG.info("Processing %s", pdf.name)
        name, records = parse_pdf(pdf, warnings)
        if name in seen_names:
            warnings.append({"source_file": pdf.name, "page": 1,
                             "warning": f"Duplicate product title detected: {name}"})
        seen_names.add(name)
        for r in records:
            norm, unit, range_min, range_max = normalise(r["raw_value"], r["attribute"], r["source_kind"])
            long_rows.append({
                "product": name, **r, "normalised_value": norm, "unit": unit,
                "range_min": range_min, "range_max": range_max
            })
            r["normalised_value"] = norm
            r["unit"] = unit
            r["range_min"] = range_min
            r["range_max"] = range_max
        product_records.append({"name": name, "records": records})

    # Wide catalog: one row per product; preserve raw values and provenance in comments.
    wide_rows = []
    provenance: dict[tuple[str, str], str] = {}
    all_attributes = []
    for item in product_records:
        recs = item["records"]
        row = {
            "name": item["name"],
            "product_type": product_type(recs),
            "manufacturer": None,
        }
        for r in recs:
            attr = r["attribute"]
            if attr not in all_attributes:
                all_attributes.append(attr)
            note = f'{r["source_file"]}, page {r["page"]} ({r["source_kind"]}); raw: {r["raw_value"]}'
            # "Manufacturer" feeds the single core `manufacturer` column (no duplicate).
            if attr == "Manufacturer":
                if row["manufacturer"] is None:
                    row["manufacturer"] = r["normalised_value"]
                    provenance[(item["name"], "manufacturer")] = note
                continue
            key = (item["name"], attr)
            # Keep first occurrence in wide sheet; all occurrences remain in Specs_Long.
            if attr not in row or pd.isna(row.get(attr)):
                row[attr] = r["normalised_value"]
                provenance[key] = note
                # Numeric min/max for ranges so the wide sheet can be filtered (e.g. <= 25 W).
                if r.get("range_min") is not None:
                    for suffix, val in (("min", r["range_min"]), ("max", r["range_max"])):
                        col = f"{attr} {suffix}"
                        row[col] = int(val) if float(val).is_integer() else val
                        provenance[(item["name"], col)] = note
        wide_rows.append(row)

    # Keep requested core fields first when present, then remaining attributes.
    preferred = [
        "name", "product_type", "manufacturer", "Memory", "Power Input",
        "Power Envelope", "Power Envelope min", "Power Envelope max",
        "Power Envelope, Super mode", "Power Envelope, Super mode min",
        "Power Envelope, Super mode max", "Max Power Consumption",
        "Max AI Performance (TOPS)", "AI Performance Basis",
        "Max AI Performance, Super mode (TOPS)", "Max FP4 AI Performance (TFLOPS)",
        "GPU CUDA Cores", "GPU Architecture", "Form Factor", "Lifecycle Status"
    ]
    wide_df = pd.DataFrame(wide_rows)
    ordered = [c for c in preferred if c in wide_df.columns]
    ordered += [c for c in wide_df.columns if c not in ordered]
    wide_df = wide_df.reindex(columns=ordered)

    # Put the unit in the column header when an attribute has exactly one unit
    # (e.g. "Memory [GB]", "Weight [g]"). Derived min/max columns inherit the base unit.
    unit_by_attr: dict[str, set] = {}
    for r in long_rows:
        if r["source_kind"] == "table" and r["unit"]:
            unit_by_attr.setdefault(r["attribute"], set()).add(r["unit"])
    display: dict[str, str] = {}
    for col in wide_df.columns:
        base = col[:-4] if col.endswith((" min", " max")) and col[:-4] in unit_by_attr else col
        units = unit_by_attr.get(base, set())
        if len(units) == 1 and not re.search(r"[(\[]" + re.escape(next(iter(units))) + r"[)\]]", col):
            display[col] = f"{col} [{next(iter(units))}]"
        else:
            display[col] = col
    orig_of = {v: k for k, v in display.items()}
    wide_df = wide_df.rename(columns=display)

    long_df = pd.DataFrame(long_rows, columns=[
        "product", "spec_type", "attribute", "raw_value", "normalised_value",
        "unit", "source_file", "page", "source_kind", "range_min", "range_max"
    ])

    dictionary_rows = []
    for disp_col in wide_df.columns:
        col = orig_of.get(disp_col, disp_col)
        if col == "name":
            meaning, unit, applies = "Product title as printed on page 1", "", "All products"
        elif col == "product_type":
            meaning, unit, applies = "Rule-derived: explicit Device Type; else System if I/O or Mechanical specs exist; otherwise Module / Dev Kit", "", "All products"
        elif col == "manufacturer":
            meaning, unit, applies = "Manufacturer, only when explicitly stated", "", "Products listing manufacturer"
        else:
            is_derived = col.endswith((" min", " max")) and not any(r["attribute"] == col for r in long_rows)
            base = col[:-4] if is_derived else col
            matching = [r for r in long_rows if r["attribute"] == base]
            meaning = (f"Numeric {col[-3:]}imum parsed from range attribute: {base}" if is_derived
                       else f"Raw datasheet attribute: {col}")
            units = sorted({str(r["unit"]) for r in matching if r["unit"]})
            unit = ", ".join(units)
            applies = ", ".join(dict.fromkeys(r["product"] for r in matching)) or "Not listed"
        dictionary_rows.append({"column": disp_col, "meaning": meaning, "unit": unit, "applies_to": applies})

    # QA: missing core fields and unrecognised spec types.
    for item in product_records:
        attrs = {r["attribute"].lower() for r in item["records"]}
        missing = []
        if "memory" not in attrs:
            missing.append("memory")
        if not attrs & {"power envelope", "power input"}:
            missing.append("power (envelope or input)")
        if not attrs & {"max ai performance (tops)", "max fp4 ai performance (tflops)"}:
            missing.append("AI performance (TOPS/FP4)")
        if "lifecycle status" not in attrs:
            missing.append("lifecycle (blank = not listed, NOT assumed Active)")
        if missing:
            warnings.append({"source_file": "", "page": None,
                             "warning": f'{item["name"]}: not listed in datasheet: {", ".join(missing)}'})
    for r in long_rows:
        if r["spec_type"] not in KNOWN_SPEC_TYPES:
            warnings.append({"source_file": r["source_file"], "page": r["page"],
                             "warning": f'Unrecognised spec type: {r["spec_type"]}'})
    for r in long_rows:
        if r["source_kind"] == "description":
            warnings.append({"source_file": r["source_file"], "page": 1,
                             "warning": f'Description fact extracted by regex (review): {r["attribute"]} = {r["raw_value"]}'})
    qa_df = pd.DataFrame(warnings, columns=["source_file", "page", "warning"])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        wide_df.to_excel(writer, sheet_name="Catalog", index=False)
        long_df.to_excel(writer, sheet_name="Specs_Long", index=False)
        pd.DataFrame(dictionary_rows).to_excel(writer, sheet_name="Data_Dictionary", index=False)
        qa_df.to_excel(writer, sheet_name="QA_Report", index=False)

        ws = writer.book["Catalog"]
        for col_idx, col in enumerate(wide_df.columns, start=1):
            for row_idx, product in enumerate(wide_df["name"], start=2):
                if pd.isna(wide_df.iloc[row_idx - 2][col]) or col in {"name", "product_type"}:
                    continue
                note = provenance.get((product, orig_of.get(col, col)))
                if note:
                    ws.cell(row=row_idx, column=col_idx).comment = Comment(note, "Rapidflare ingestion")
        for sheet in writer.book.worksheets:
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for cells in sheet.columns:
                letter = get_column_letter(cells[0].column)
                max_len = max((len(str(c.value or "")) for c in cells[:200]), default=10)
                sheet.column_dimensions[letter].width = min(max(max_len + 2, 12), 48)

    return {
        "pdf_count": len(pdfs),
        "product_count": len(product_records),
        "spec_rows": len(long_rows),
        "warning_count": len(warnings),
        "output": str(output_path),
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="input_pdfs", help="Folder containing datasheet PDFs")
    parser.add_argument("--output", default="output/catalog.xlsx", help="Output Excel path")
    parser.add_argument("--expected-count", type=int, default=20,
                        help="Expected number of PDFs/products; use 0 to disable count check")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    try:
        result = build_catalog(Path(args.input), Path(args.output))
    except Exception as exc:
        LOG.error("%s", exc)
        return 1

    print("\nIngestion summary")
    print(f"PDFs processed: {result['pdf_count']}")
    print(f"Products created: {result['product_count']}")
    print(f"Specification rows: {result['spec_rows']}")
    print(f"QA warnings: {result['warning_count']}")
    print(f"Workbook: {result['output']}")
    if args.expected_count and result["product_count"] != args.expected_count:
        print(f"WARNING: expected {args.expected_count} products, got {result['product_count']}")
        return 2
    if result["warnings"]:
        print("\nWarnings:")
        for item in result["warnings"]:
            print(f"- {item.get('source_file') or '(catalog)'} p{item.get('page')}: {item['warning']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
