<div align="center">

# E-Commerce Product Catalogue Updater

**Automated daily reconciliation between Farmer Extract deliveries and the live Product Details catalogue.**

`Python 3.11+` · `openpyxl` · `rapidfuzz` · `Pydantic` · `xlrd` · `Optional OpenAI Tie-Breaker`

</div>

---

## Overview

In daily fresh-produce operations, farmer delivery sheets arrive with informal product names, pack-size formulas, and bulk weights, while the storefront catalogue tracks bilingual parent/child SKUs (`English + Hindi`), multiple pack variants (`250 gm`, `500 gm`, `1 kg`), and legacy `"Not Used"` categories.

This pipeline automates catalogue updates without touching unrelated columns, formulas, filters, or non-matching variants:

- **Overwrites** `price` (Sale Price) and `mrp_price` (MRP) for high-confidence matches.
- **Increments** `stock` using either `Count of Pack` (default) or `Delivered Qnty`.
- **Flags** ambiguous or pack-size conflicting matches for manual review instead of guessing.
- **Reports** unmatched items separately for new-SKU onboarding.
- **Verifies** every output workbook cell-by-cell against the original file.

<p align="center">
  <img src="docs/assets/pipeline-walkthrough.gif" alt="Pipeline walkthrough animation across all five stages" width="900" />
</p>

---

## Why Naive Matching Fails (Real Data Findings)

Inspecting `Farmer Extract XL.xls` (9 rows) and `Product Details XL.xls` (814 populated rows + 3 blank trailing rows) uncovered six data pitfalls handled explicitly by the code:

| Pitfall Found in Input Files | Impact if Ignored | How This Pipeline Handles It |
|---|---|---|
| **Misnamed `.xls` files** (`PK\x03\x04`) | `openpyxl` refuses `.xls` paths; `xlrd` cannot open OOXML archives | Reads leading magic bytes (`PK\x03\x04` vs `\xD0\xCF\x11\xE0`) and opens OOXML via binary stream |
| **Formula-driven `Count of Pack`** (`=D2/G2`) | Reads as `None` if a spreadsheet is saved without cached values | Reads cached values via `data_only=True` and falls back to `Delivered Qnty / Pack Size` |
| **Unit vs pack stock mismatch** | `Yellow Capsicum` (`2 kg` delivered, `0.25 kg` pack = `8` packs) would add `2` instead of `8` to the `250 gm` SKU | Defaults to `--stock-mode count_of_pack`, allows `delivered_qnty`, and logs both in the audit report |
| **Duplicate `product_id` & `item_code`** | 10 `product_id`s and 1 `item_code` repeat across unrelated rows; updating by ID corrupts rows | Indexes every catalogue SKU by its exact 1-based Excel row number |
| **Bilingual & noisy names** | Mixes Hindi (`ढाई सौ ग्राम`, `आधा किलो`), embedded units (`250gm` on row 795), and weight ranges (`950 - 1050 gm`) | Normalizes text, strips descriptors, expands synonyms, and extracts child weight ranges |
| **Inactive `"Not Used"` rows** | 374 of 814 rows have `Status = Enabled` with `Category = "Not Used"` | Boosts active categories (`Veggies & Fruits`) and penalizes `"Not Used"` and incompatible categories (`Ready to Eat`) |

---

## How the Matching Logic Works

<p align="center">
  <img src="docs/assets/matching-decision-flow.gif" alt="Step-by-step matching and guardrail animation" width="900" />
</p>

### Architecture Flow

```mermaid
flowchart LR
    A["Farmer Extract XL.xls"] --> C["1. Ingestion & Validation<br/>(Magic Bytes + Formula Check)"]
    B["Product Details XL.xls"] --> C
    C --> D["2. Normalization<br/>(Noise Strip, Hindi Units, Synonyms)"]
    D --> E["3. Two-Stage Matcher<br/>(rapidfuzz + Category + Pack Check)"]
    E -->|AUTO_MATCH| F["4. In-Place Updater<br/>(openpyxl + Cell Diff Assert)"]
    E -->|AMBIGUOUS_REVIEW / UNMATCHED| G["5. 4-Tab Audit Report<br/>(Reconciliation_Report.xlsx)"]
    F --> H["Updated_Product_Details.xlsx"]
    F --> G
```

### Decision Tree (Inside `matcher.py`)

Every Farmer Extract item is evaluated against every catalogue SKU in three steps:

1. **Name Scoring (`rapidfuzz`):**
   - Computes a weighted blend of `token_sort_ratio` (45%), `token_set_ratio` (35%), and `WRatio` (20%) on cleaned names.
   - Evaluates a secondary synonym-mapped pass (`0.85` weight) so direct lexical matches (e.g., `Palak` -> `Palak / Spinach`) always outrank indirect synonym matches (`Malbar Spinach`).
   - Enforces a `min_name_score` gate (`65.0`) so category bonuses can never rescue unrelated products.
2. **Category Weighting:**
   - `+10.0` for matching active `Category` (`Veggies & Fruits`), `+6.0` for matching `Sub-category`.
   - `-12.0` for `Not Used` rows; `-30.0` for incompatible categories (`Ready to Eat`, `Personal Care`, `Dairy Products`).
3. **Strict Pack-Size Check:**
   - Converts `kg` to `gm`, `ltr` to `ml`, and normalizes `Piece`, `Bundle`, `Punnet`, plus embedded strings like `250gm`.
   - If the primary `quantity + unit` differs (for example, `Papaya` is `1 Piece` in `unit` but `950 - 1050 gm` in `child_product_name`), checks `child_weight_pack` within a `±6%` tolerance when `allow_child_weight_range_fallback` is enabled.

```mermaid
flowchart TD
    S["Farmer Item + Candidate SKUs"] --> N{"name_score >= 65.0?"}
    N -- No --> LLM1{"--use-llm enabled<br/>with API key?"}
    LLM1 -- "Yes & confident" --> AUTO["AUTO_MATCH"]
    LLM1 -- "No / fallback" --> UNM["UNMATCHED<br/>(Report for onboarding)"]

    N -- Yes --> P{"Pack size & unit<br/>compatible?"}
    P -- No --> VAR["AMBIGUOUS_REVIEW<br/>(VARIANT_PACK_MISMATCH)"]
    P -- Yes --> T{"total_score >= 82.0<br/>and lead >= 8.0?"}
    T -- Yes --> AUTO
    T -- No --> LLM2{"--use-llm tie-breaker<br/>resolves safely?"}
    LLM2 -- Yes --> AUTO
    LLM2 -- No --> AMB["AMBIGUOUS_REVIEW<br/>(MULTIPLE_CLOSE_CANDIDATES)"]
```

---

## Verified Results on Provided Input Files

Running `python -m catalog_updater --config config.yaml` against the 9 rows in `Farmer Extract XL.xls` and 814 populated rows in `Product Details XL.xls` produces:

| Farmer Row | Farmer Product | Pack (`Count`) | Outcome | Target Row / Candidate | Price / MRP / Stock Change |
|---|---|---|---|---|---|
| 2 | `Cauliflower, 1 pc` | `1 Piece` (`4`) | `UNMATCHED` | — | Untouched (new SKU) |
| 3 | `Palak` | `1 Bundle` (`45`) | `AUTO_MATCH` | Row 89 (`Palak / Spinach - Natural`) | Price `29`, MRP `30`, Stock `990 -> 1035` |
| 4 | `Yellow Capsicum` | `0.25 kg` (`8`) | `AUTO_MATCH` | Row 517 (`Yellow Capsicum - Natural`, `250 gm`) | Price `69 -> 55`, MRP `70 -> 55`, Stock `0 -> 8` |
| 5 | `Lettuce Green` | `1 Bundle` (`2`) | `UNMATCHED` | — | Untouched (new SKU) |
| 6 | `Mint Leaves` | `1 Bundle` (`2`) | `UNMATCHED` | — | Untouched (new SKU) |
| 7 | `Raw Banana` | `1 Piece` (`4`) | `AUTO_MATCH` | Row 527 (`Raw Banana (For Curry) - Natural`) | Price `25 -> 21`, MRP `25`, Stock `1 -> 5` |
| 8 | `Papaya` | `1 kg` (`5`) | `AUTO_MATCH` | Row 522 (`Papaya`, `950 - 1050 gm`) | Price `55`, MRP `55`, Stock `3 -> 8` |
| 9 | `Beetroot Ooty` | `0.5 kg` (`3`) | `UNMATCHED` | — | Untouched (rejected `Kanji Drink` & `Ooty Cucumber`) |
| 10 | `Rose Apple` | `0.25 kg` (`8`) | `AMBIGUOUS_REVIEW` | Rows 68–69 (`500 gm`, `1 kg`) | Untouched (`VARIANT_PACK_MISMATCH`) |

Generated workbooks in `output/`:
- `output/Updated_Product_Details.xlsx` — exact copy of `Product Details XL.xls` with only the 12 target cells (`price`, `mrp_price`, `stock` across rows 89, 517, 522, 527) modified.
- `output/Reconciliation_Report.xlsx` — 4-tab workbook (`Summary`, `Auto_Updated`, `Ambiguous_Manual_Review`, `Unmatched_Products`).

---

## Project Structure

```text
.
├── config.yaml                          # Thresholds, stock mode, category rules, synonyms
├── pyproject.toml                       # Package metadata and pytest configuration
├── requirements.txt                     # Pinned dependencies
├── .env.example                         # Optional OPENAI_API_KEY template
├── data/input/                          # Farmer Extract XL.xls & Product Details XL.xls
├── docs/assets/                         # Animated GIFs used in README
├── output/
│   ├── Updated_Product_Details.xlsx     # In-place updated catalogue
│   └── Reconciliation_Report.xlsx       # 4-tab audit workbook
├── src/catalog_updater/
│   ├── __main__.py                      # python -m catalog_updater entrypoint
│   ├── cli.py                           # CLI flags and pipeline orchestration
│   ├── config.py                        # YAML + Pydantic config loader
│   ├── ingestion.py                     # Magic-byte reader, schema check, formula fallback
│   ├── matcher.py                       # Stage 1 fuzzy/pack scorer + Stage 2 LLM tie-breaker
│   ├── models.py                        # Typed Pydantic domain models
│   ├── normalization.py                 # Bilingual cleaner, unit & weight-range parser
│   ├── reporting.py                     # 4-tab Excel audit generator
│   └── updater.py                       # Safe openpyxl updater + verify_cell_diffs
└── tests/                               # 15 unit and end-to-end pytest cases
```

---

## Quick Start

### 1. Setup

Requires Python 3.11+.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Run the Updater

```powershell
$env:PYTHONPATH = "src"
python -m catalog_updater --config config.yaml
```

Useful CLI flags:

| Flag | Description |
|---|---|
| `--stock-mode count_of_pack \| delivered_qnty` | Choose whether stock increments by pack count (default) or raw delivered quantity |
| `--dry-run` | Run matching and export `Reconciliation_Report.xlsx` without modifying the catalogue |
| `--use-llm` | Enable optional OpenAI structured-output tie-breaker (`OPENAI_API_KEY` required; falls back offline if unset) |
| `--farmer <path>` / `--product <path>` | Override input workbooks on the command line |
| `--output-product <path>` / `--report <path>` | Override output workbook paths |

### 3. Run the Test Suite

```powershell
pytest -v
```

All **15 tests** pass across ingestion (magic-byte dispatch, `Count of Pack` formula fallback, blank/negative rows), normalization (`250gm`, Hindi numerals, `950 - 1050 gm`), matching (`Not Used` demotion, `Rose Apple` pack conflict, `Beetroot Ooty` false-friend guard, LLM offline fallback), updater diff checks, and full end-to-end execution.
