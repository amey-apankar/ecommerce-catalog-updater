# E-Commerce Product Catalogue Updater

Automated Python pipeline that reconciles a daily Farmer Extract workbook against an existing e-commerce Product Details catalogue, updates matched SKUs in place, flags ambiguous or variant-conflicting matches for manual review, and reports unmatched items for onboarding.

## Problem Summary & Design Decisions

Inspecting the provided workbooks surfaced several real-world data issues that shaped the pipeline:

1. **Misnamed OOXML files:** Both `Farmer Extract XL.xls` and `Product Details XL.xls` use a `.xls` extension but begin with `PK\x03\x04` (OOXML zip archives). The loader inspects magic bytes (`PK\x03\x04` for `openpyxl`, `\xD0\xCF\x11\xE0` for `xlrd`) and opens OOXML workbooks via binary streams so `openpyxl` does not reject the `.xls` suffix.
2. **Formula-based pack counts:** In `Farmer Extract XL.xls`, `Count of Pack` is stored as Excel formulas (`=D2/G2` through `=D10/G10`). The reader loads cached values via `data_only=True` and falls back to `Delivered Qnty / Pack Size` if cached values are missing.
3. **Stock increment mode (`count_of_pack` vs `delivered_qnty`):** Catalogue stock is tracked per child SKU (for example, `Yellow Capsicum - Natural` at `250 gm`), whereas the Farmer Extract reports both total weight (`Delivered Qnty = 2 kg`) and pack count (`Count of Pack = 8` packs of `0.25 kg`). The pipeline defaults to `--stock-mode count_of_pack` (adding `8` packs) while allowing `--stock-mode delivered_qnty` via CLI or `config.yaml`, and records both quantities in the reconciliation report.
4. **Duplicate IDs in the catalogue:** Ten non-empty `product_id` values and one `item_code` (`SUDH1750253007448`) appear across multiple catalogue rows, and rows `816–818` are blank. Updates always target the exact 1-based Excel row index rather than keying by `product_id`.
5. **Bilingual names & pack variants:** Catalogue entries mix English, Devanagari (`ढाई सौ ग्राम`, `आधा किलो`, `एक`), descriptors (`- Natural`, `(From Ooty)`), embedded units (`unit = "250gm"` on row 795), and weight ranges (`950 - 1050 gm` for `Papaya`, stored with `quantity = 1, unit = "Piece"`).
6. **Inactive categories:** Roughly 46% of populated catalogue rows (`374 / 814`) carry `Status = Enabled` with `Category = "Not Used"`. Active categories such as `Veggies & Fruits` receive a priority boost over `Not Used`, while incompatible categories (`Ready to Eat`, `Personal Care`, `Dairy Products`) are penalized.

## Architecture

```text
data/input/
  ├── Farmer Extract XL.xls
  └── Product Details XL.xls
        │
        ▼
[1. ingestion.py]      Magic-byte detection, header & numeric validation, blank-row filtering
        │
        ▼
[2. normalization.py]  Noise/Devanagari stripping, Hindi-English synonyms, kg/gm & ltr/ml conversion
        │
        ▼
[3. matcher.py]        Stage 1: rapidfuzz scoring + category priority + strict pack compatibility
                       Stage 2: optional OpenAI structured-output tie-breaker (--use-llm)
        │
        ├── AUTO_MATCH ──────────► [4. updater.py]   In-place openpyxl update (price, mrp_price, stock)
        │                                            + cell-by-cell diff verification
        └── ALL DECISIONS ───────► [5. reporting.py] 4-tab output/Reconciliation_Report.xlsx
```

## Project Structure

- `config.yaml` — Matching thresholds, category boosts/penalties, stock mode, bilingual synonym groups, and noise phrases.
- `src/catalog_updater/ingestion.py` — Magic-byte Excel reader and schema/numeric validator.
- `src/catalog_updater/normalization.py` — Text cleaner, unit canonicalizer, and Hindi/weight-range parser.
- `src/catalog_updater/matcher.py` — Two-stage matcher (`AUTO_MATCH`, `AMBIGUOUS_REVIEW`, `UNMATCHED`).
- `src/catalog_updater/updater.py` — In-place `openpyxl` writer preserving untouched columns, rows, types, and `AutoFilter`, followed by a full cell-diff check.
- `src/catalog_updater/reporting.py` — Exports `output/Reconciliation_Report.xlsx` (`Summary`, `Auto_Updated`, `Ambiguous_Manual_Review`, `Unmatched_Products`).
- `src/catalog_updater/cli.py` — Command-line entrypoint.
- `tests/` — Unit and end-to-end tests (`pytest`).

## Setup & Usage

### 1. Install Dependencies

Requires Python 3.11+.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Run the Pipeline

Using PowerShell from the repository root:

```powershell
$env:PYTHONPATH = "src"
python -m catalog_updater --config config.yaml
```

Common options:

- `--stock-mode delivered_qnty` — Add raw `Delivered Qnty` instead of `Count of Pack`.
- `--dry-run` — Generate `output/Reconciliation_Report.xlsx` without writing `output/Updated_Product_Details.xlsx`.
- `--use-llm` — Enable the optional OpenAI tie-breaker for close/medium-confidence candidates (requires `OPENAI_API_KEY`; falls back cleanly to deterministic matching when unset).
- `--farmer <path>` / `--product <path>` — Process new daily files without editing `config.yaml`.

### 3. Run Tests

```powershell
pytest -v
```

## Results on Provided Input Files

Running `python -m catalog_updater --config config.yaml` against the 9 rows in `Farmer Extract XL.xls` and 814 populated rows in `Product Details XL.xls` produces:

- **Auto-Updated (`4`):**
  - `Palak` (`1 Bundle`) -> Row 89 (`Palak / Spinach - Natural`, `1 Bundle`): stock `990 -> 1035`, price `29`, MRP `30`.
  - `Yellow Capsicum` (`0.25 kg`) -> Row 517 (`Yellow Capsicum - Natural `, `250 gm`): stock `0 -> 8`, price `69 -> 55`, MRP `70 -> 55`.
  - `Raw Banana` (`1 Piece`) -> Row 527 (`Raw Banana (For Curry) - Natural`, `1 Piece`): stock `1 -> 5`, price `25 -> 21`, MRP `25`.
  - `Papaya` (`1 kg`) -> Row 522 (`Papaya`, `950 - 1050 gm` child weight range): stock `3 -> 8`, price `55`, MRP `55`.
- **Flagged for Manual Review (`1`):**
  - `Rose Apple` (`0.25 kg`): matches `Rose Apple/Panneer - Natural` by name, but the catalogue only carries `500 gm` (Row 68) and `1 kg` (Row 69) variants. Left unmodified.
- **Unmatched (`4`):**
  - `Cauliflower, 1 pc`, `Lettuce Green`, `Mint Leaves`, and `Beetroot Ooty` (correctly avoids false-matching `Kanji Traditional Drink (Beetroot)` in `Ready to Eat / Drinks` or `Snack Cucumber - Natural (From Ooty)`).

Generated deliverables:
- `output/Updated_Product_Details.xlsx`
- `output/Reconciliation_Report.xlsx`
