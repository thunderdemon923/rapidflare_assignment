# NVIDIA Marketplace Datasheet Ingestion

## What this is and how to run it

This repository contains a deterministic Python pipeline that reads NVIDIA and partner-product datasheet PDFs and produces a multi-sheet Excel catalog. It extracts specification tables plus selected facts from the first-page description paragraph; **the ingestion pipeline makes no LLM or external API calls**.

The supplied dataset contains 20 PDF datasheets. From the repository root, with Python 3.10 or newer:

```bash
python --version
python -m pip install pandas pdfplumber openpyxl
python ingest.py --input input_pdfs --output output/catalog.xlsx --expected-count 20
```

Place the source PDFs in `input_pdfs/`. The output directory is created if it does not exist. To disable the expected product-count check, pass `--expected-count 0`.

## Workflow

```mermaid
flowchart TD
    A[Datasheet PDFs] --> B[Read PDF pages]
    B --> C[Find Specifications table]
    C --> D[Parse Spec type / Attribute / Value rows]
    B --> E[Read first-page description paragraph]
    E --> F[Extract selected description facts with regex]
    D --> G[Combine table and description records]
    F --> G
    G --> H[Normalise values, units and numeric ranges]
    H --> I[Build wide and long catalog views]
    I --> J[Write Excel workbook]
    J --> K[Catalog]
    J --> L[Specs_Long]
    J --> M[Data_Dictionary]
    J --> N[QA_Report]
```

## Catalog format

The workbook has four sheets:

- **`Catalog`** — one row per product, with commonly queried attributes arranged as columns. This wide view supports quick filtering, comparison and product-fit questions.
- **`Specs_Long`** — one row per extracted specification, with `product`, `spec_type`, `attribute`, `raw_value`, `normalised_value`, `unit`, `source_file`, `page`, `source_kind`, `range_min` and `range_max`. This preserves sparse attributes without forcing every product into the same set of populated columns.
- **`Data_Dictionary`** — describes each wide-catalog column, its unit and the products to which it applies.
- **`QA_Report`** — lists missing core attributes, unrecognised specification types, and description-derived facts that should receive human review.

The wide and long views serve different purposes: `Catalog` is convenient for browsing and comparison, while `Specs_Long` retains the original attribute/value structure and provenance. Blank cells mean **not listed in the source**, not zero. Explicit zeros remain numeric zeros.

Source provenance is retained in `Specs_Long` through `source_file` and `page`. The `Catalog` sheet also adds cell comments containing the source note for populated extracted cells where provenance is available. Description-derived records are marked with `source_kind = description`; table records use `source_kind = table`.

Base and Super-mode attributes are separate fields (for example, `Max AI Performance (TOPS)` and `Max AI Performance, Super mode (TOPS)`, and separate power/bandwidth/FP32 fields where listed). They must not be merged. `AI Performance Basis` is retained separately when the datasheet states it. TOPS figures should not be compared as if they share a common benchmark: some sources specify INT8 dense or sparse, some provide Super-mode values, and some do not state a basis. If the basis is absent, the catalog leaves it blank rather than inferring one.

## Extraction limitations and where an LLM could help

The current PDFs share a relatively consistent layout: a first-page title and description, followed by a `Specifications` heading and a `Spec type | Attribute | Value` table. The parser handles repeated table headers, wrapped text, multi-page tables, common numeric formats and ranges, and a small set of description-only facts. It is still layout-dependent.

Potential failure modes on other documents include:

- **Other vendors or templates:** headings, table labels and attribute names may differ from the patterns currently recognised.
- **Scanned PDFs:** text extraction may return no usable text; OCR would be required.
- **Multi-column tables:** reading order can be ambiguous and may join values from adjacent columns.
- **Units in other languages or unfamiliar notation:** current normalisation rules may not recognise them or may split a label into a number and unit incorrectly.
- **Merged cells and complex tables:** row/column relationships may be lost when extracting text or table cells.
- **Ambiguous description wording:** regexes can capture a phrase without understanding the scope of its qualifier, or capture only part of a sentence.

An LLM could help classify unfamiliar layouts, interpret messy description text, resolve ambiguous `Yes` values (for example, built-in versus slot/option support), and reconcile units or performance bases. It could also propose mappings for new vendor-specific attributes. Those outputs should be grounded in quoted source spans and reviewed before entering the catalog. **No LLM is used in this ingestion pipeline**; deterministic parsing keeps the current extraction reproducible and auditable.

## Review findings and structural improvements

The corrected 20-PDF run produced 20 products and 479 long-form specification rows. The row count is one lower than the earlier 480-row output because the duplicate, contradictory dGPU description match for IGX Orin 700 was removed. This run was generated from the supplied PDFs using the corrected `ingest.py`; it is a reproducibility check, not a guarantee that every extracted value is semantically correct.

The IGX Orin 700 description parsing has been corrected: `dGPU Support` is now `Yes` based on “with dGPU support”; “without dGPU” is treated only as the qualifier on the 125 W power statement, not as a capability negation. `Lifecycle Year` is stored as the clean year `2033`, rather than a partial phrase. The power description remains `up to 125 W` so its “without dGPU” qualification is visible in the source wording (NVIDIA IGX Orin 700 datasheet, p. 1).

The IGX T5000 description mentions both the IGX module part number and a separate Jetson T5000 SKU part number. The parser retains the first part number (`900-23834-0080-000`) for the IGX T5000 row and emits one multiple-match warning for human review; the second identifier is not silently substituted (NVIDIA IGX T5000 datasheet, p. 1).

The `QA_Report` also correctly exposes absent core fields rather than silently filling them. For example, the Blox datasheet does not list a memory capacity, and the IGX Orin 700 datasheet does not list a power-envelope or power-input value in its specification table. Missing lifecycle status on products whose datasheets do not state it must likewise remain blank (AI Blox Blox MX1010-1 datasheet, p. 1; NVIDIA IGX Orin 700 datasheet, p. 1).

The parser also retains the IGX Thor Developer Kit Mini description facts `4x25GbE`, `5GbE RJ45`, `Wi-Fi 6E` and `safety MCU` as separate fields. The IGX T5000 explicit `no dGPU support` remains `No`. Multiple part-number matches are still surfaced as a QA warning.

Suggested structural improvements:

1. Store description facts as source text spans plus a separately normalised value and confidence/review status, rather than treating every regex match as a definitive attribute value.
2. Represent conflicting or qualified statements explicitly (for example, dGPU capability versus a power figure specified without dGPU) instead of collapsing them into one Boolean.
3. Store lifecycle year as a typed year field, with the matched phrase retained separately for audit.
4. Model part numbers as a one-to-many identifier table with a role or product association, so a related SKU mentioned for comparison is not mistaken for the current product's identifier.
5. Add explicit `performance_precision` / `benchmark_basis` metadata and a comparability flag for AI performance values.
6. Keep a machine-readable extraction status per field (`table`, `description_regex`, `manual_review`, `not_listed`) so downstream agents can distinguish direct table facts from weaker inferred mappings.
