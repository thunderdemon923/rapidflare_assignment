# Rapidflare datasheet ingestion pipeline (Agent 1)

## Status and scope

This repository contains a deterministic PDF-to-Excel ingestion pipeline. It does **not** call an LLM or external API. The user supplies the datasheet PDFs locally; no product catalog is manually populated in the code.

The pipeline is designed around the supplied brief's stated PDF layout: a product title and description on page 1, followed by a `Spec type | Attribute | Value` table that may continue across pages.

## Repository layout

```text
rapidflare_agent1/
├── ingest.py
├── requirements.txt
├── input_pdfs/          # Put the datasheet PDFs here
├── output/              # catalog.xlsx is generated here
└── tests/
    └── test_ingest.py
```

## How to run

Python 3.10+ is recommended.

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
```

Copy all datasheet PDFs into `input_pdfs/`, then run:

```bash
python ingest.py --input input_pdfs --output output/catalog.xlsx --expected-count 19
```

If the supplied set has a different count, use the actual expected count, or `--expected-count 0` to disable the count check.

Run unit tests:

```bash
pytest -q
```

Run integration checks after generating the workbook:

```bash
pytest -q -m integration
```

## Workflow

```text
PDF files
   │
   ▼
Enumerate PDFs and read page-by-page
   │
   ├──► Try table extraction (pdfplumber)
   │         │
   │         └── If no rows found: text-layout fallback
   │
   ├──► Extract page-1 description facts using conservative patterns
   │
   ▼
Retain raw values + normalise numbers, units and ranges
   │
   ▼
Build product-level Catalog and row-level Specs_Long
   │
   ├──► Data_Dictionary
   └──► QA_Report
   │
   ▼
output/catalog.xlsx
```

## Workbook design

- **Catalog:** one row per product; core identity/type fields first, then extracted attributes. This is convenient for filtering and comparing products.
- **Specs_Long:** one row per source specification, retaining spec type, attribute, raw and normalised values, unit, source file, page, and whether the fact came from the table or description. This is the auditable source of truth and supports attributes that apply only to some products.
- **Data_Dictionary:** explains each wide catalog column, its unit where determinable, and the products for which it appears.
- **QA_Report:** records parser warnings and missing core fields. Blank values mean not listed or not extracted; they are not zero.

Cell comments in `Catalog` show the source filename, page, extraction source, and raw value for populated specification cells.

## Product type rule

1. If an explicit `Device Type` attribute exists, use its value.
2. Otherwise, if any I/O or Mechanical specification exists, label the product `System`.
3. Otherwise, label it `Module / Dev Kit`.

This is a deterministic heuristic, not a claim about a product's marketing category.

## Extraction limitations / what may break

- PDF table geometry differs. The parser first uses pdfplumber's line-based table extraction, then falls back to layout text when no rows are found.
- Wrapped table cells may be represented as continuation rows. The parser attempts to append continuation text and emits QA warnings; these cases require manual review.
- The text fallback depends on spacing preserved by PDF text extraction. PDFs with flattened text, unusual column alignment, scanned pages, or image-only tables may not parse reliably.
- The description parser intentionally uses a small set of conservative patterns (price, P/N, stated power ceiling, lifecycle year, Ethernet notation, Wi-Fi, safety MCU, dGPU and ConnectX references). It will miss differently worded facts rather than guess.
- Product title detection uses the first non-empty extracted line on page 1. Headers or logos that extract as text ahead of the title can cause a wrong title.
- Manufacturer is populated only when a `Manufacturer` attribute is present in the extracted data.
- AI performance values and their bases remain separate attributes; this pipeline does not infer comparability between different TOPS bases.
- This pipeline does not validate JetPack compatibility, inventory, pricing, lifecycle status, weights, or benchmarks beyond text explicitly present in a datasheet.

A future LLM-assisted review step could help classify ambiguous wrapped rows, map synonymous attribute labels, and flag likely extraction anomalies. It should be a separate, human-reviewed stage and must not silently invent missing values.

## QA and verification

The command prints counts and warnings. The `QA_Report` worksheet retains warnings in the workbook. The default count check expects 20 PDFs/products, based on the supplied project brief; change it only if the actual input set differs.

The integration tests check the expected product count, duplicate titles, and selected reference values where the corresponding product/column exists. They are checks against the supplied project context, not a substitute for reviewing every extracted row against its source PDF.

## Important

Do not treat blank as zero. Do not assume an absent lifecycle or JetPack value means Active or supported. Review `QA_Report` and spot-check the workbook against the PDFs before using it in a customer-facing demo.
