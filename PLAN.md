# Implementation Plan: Automated E-Commerce Catalogue Updater

> **Status:** Awaiting approval (Plan-only phase — no implementation code written yet)  
> **Workspace:** `c:\internshala assignment`  
> **Submission Deadline:** 08 December, 2026

---

## 1. Data Audit & Assumption Validation

Inspection was performed directly on `XL Zip.zip` (note: `data/input/` does not exist yet; `XL Zip.zip` contains `Farmer Extract XL.xls` and `Product Details XL.xls`).

### 1.1 File & Schema Verification
| Property | `Farmer Extract XL.xls` | `Product Details XL.xls` |
|---|---|---|
| **Size** | 11,684 bytes | 86,155 bytes |
| **Magic Bytes** | `PK\x03\x04` (OOXML `.xlsx` inside `.xls` extension) | `PK\x03\x04` (OOXML `.xlsx` inside `.xls` extension) |
| **Sheet Name** | `Product Orders` | `Products` |
| **Dimensions** | 10 rows × 10 cols (9 data rows: 2–10) | 818 rows × 14 cols (814 populated rows: 2–815 + 3 trailing blank rows: 816–818) |
| **Merged Cells / AutoFilter** | None / None | None / `AutoFilter: K1:K818`, `Freeze panes: None` |
| **Formulas** | Col H (`Count of Pack`) uses `=D2/G2` … `=D10/G10` (cached values readable via `data_only=True`) | 0 formulas |

**Confirmed Schema — `Farmer Extract XL.xls` (`Product Orders`):**
`Product name`, `Product Category`, `Ordered Quantity`, `Delivered Qnty`, `Unit`, `Cost Price`, `Pack Size`, `Count of Pack`, `Sale Price`, `MRP`

**Confirmed Schema — `Product Details XL.xls` (`Products`):**
`product_id`, `parent_product_name`, `child_product_name`, `item_code`, `price`, `mrp_price`, `stock`, `quantity`, `unit`, `type`, `Category`, `Sub-category`, `Brand`, `Status`

### 1.2 Verified Data Quirks & Anomalies
1. **Misnamed OOXML Files:** Both `.xls` files are `PK\x03\x04` OOXML archives. Loading with `openpyxl` triggers a harmless `UserWarning: Unknown extension is not supported and will be removed` due to `xl/metadata`. Magic-byte sniffing (`PK\x03\x04` → `openpyxl`, `\xD0\xCF\x11\xE0` → `xlrd`) is mandatory.
2. **Formula-Driven `Count of Pack`:** In `Farmer Extract XL.xls`, `Count of Pack` is an Excel formula (`=D{r}/G{r}`). The ingestion layer must read cached values (`data_only=True`) **and** validate/fallback to `Delivered Qnty / Pack Size` if cached values are missing (e.g., files saved without Excel recalculation).
3. **Trailing Blank Rows:** Rows `816–818` in `Product Details XL.xls` are completely `None` across all 14 columns and must be skipped cleanly without crashing or altering row indices.
4. **Embedded Quantity in `unit` & Placeholder `child_product_name`:**
   - Distinct `unit` values: `gm` (439), `kg` (247), `Piece` (49), `ml` (32), `ltr` (26), `Bundle` (15), `Punnet` (5), `None` (3), and **`250gm` (1)** (Row 795: `Buffalo Milk Paneer -Traditional ` has `quantity=250`, `unit='250gm'`).
   - `child_product_name` is `None` in 87 rows and uses whitespace or `'-'` in `simple_product` / single-variant rows, or Hindi numerals/words (`एक`, `आधा किलो`, `ढाई सौ ग्राम`) and weight ranges (`950 - 1050 gm`, `450-550 gm`) in others.
5. **Duplicate IDs (`product_id` and `item_code`):**
   - **10 non-null `product_id` values appear twice** on completely unrelated products (e.g., `MTg=` on Row 25 *Millet Flours* and Row 35 *Fig (Natural)*).
   - **`item_code` `'SUDH1750253007448'`** appears twice on Rows 616 & 617 (*Desi Mango Candy*).
   - **Implication:** In-place updates MUST target the exact **1-based Excel row number**, never key solely by `product_id` or `item_code`.
6. **Inactive Categories (`Not Used`):** 374 of 814 populated rows (~46%) have `Status = 'Enabled'` but `Category = 'Not Used'`. All 25 rows with produce `Sub-category` values (`Vegetables`, `Fruits`, `Salads`, `Leafy Vegetables`) live under `Category = 'Veggies & Fruits'`.
7. **Numeric Integrity:** Currently 0 non-numeric or negative values in `price`, `mrp_price`, `stock`, `quantity` in the sample files, though defensive validation must still guard future extracts.

### 1.3 Audit of All 9 Farmer Extract Rows
| Row | Farmer Product | Category | Delivered / Pack (`Count of Pack`) | Sale / MRP | Best Catalogue Candidate(s) | Expected Status | Rationale & Notes |
|---|---|---|---|---|---|---|---|
| **2** | `Cauliflower, 1 pc` | Vegetables | `4` `Piece` / `1` (`4`) | 55 / 55 | None | **`UNMATCHED`** | Not in catalogue (closest lexical match: Row 94 `Banana Flower`). |
| **3** | `Palak` | Leafy Vegetables | `45` `Bundle` / `1` (`45`) | 29 / 30 | **Row 89**: `Palak / Spinach - Natural` (`1 Bundle`, `simple_product`, `Veggies & Fruits`, price 29/30, stock 990) | **`AUTO_MATCH`** | Exact token + `1 Bundle` + active category. (Secondary candidates: `Baby Spinach` in `Not Used`, `Malbar Spinach`). |
| **4** | `Yellow Capsicum` | Vegetables | `2` `kg` / `0.25` (`8`) | 55 / 55 | **Row 517**: `Yellow Capsicum - Natural ` / `ढाई सौ ग्राम ` (`250 gm`, `Veggies & Fruits / Salads`, price 69/70, stock 0) | **`AUTO_MATCH`** | Exact name + `0.25 kg == 250 gm` + active category. Proves why `Count of Pack` (`8`) vs `Delivered Qnty` (`2`) matters. |
| **5** | `Lettuce Green` | Salads | `2` `Bundle` / `1` (`2`) | 45 / 45 | None | **`UNMATCHED`** | Not in catalogue. |
| **6** | `Mint Leaves` | Leafy Vegetables | `2` `Bundle` / `1` (`2`) | 35 / 35 | None | **`UNMATCHED`** | Not in catalogue. |
| **7** | `Raw Banana` | Vegetables | `4` `Piece` / `1` (`4`) | 21 / 25 | **Row 527**: `Raw Banana (For Curry) - Natural` / `एक` (`1 Piece`, `Veggies & Fruits / Vegetables`, price 25/25, stock 1) | **`AUTO_MATCH`** | Exact name + `1 Piece` + active category. |
| **8** | `Papaya` | Fruits | `5` `kg` / `1` (`5`) | 55 / 55 | **Row 522**: `Papaya` / `950 - 1050 gm` (`1 Piece`, `Veggies & Fruits / Fruits`, price 55/55, stock 3) | **`AUTO_MATCH` or `AMBIGUOUS_REVIEW`** *(design decision)* | Name & price (`55/55`) match, **but** catalogue `quantity/unit` is `1 Piece` while `child_product_name` specifies `950 - 1050 gm` (~`1 kg`) vs Farmer `1 kg`. Parsing weight range in `child_product_name` enables auto-match; strict `unit` equality flags for review. |
| **9** | `Beetroot Ooty` | Vegetables | `1.5` `kg` / `0.5` (`3`) | 59 / 60 | None (false-friend: Row 673/678 `Kanji Traditional Drink (Beetroot)` `250 ml`; Row 282/283 `Snack Cucumber - Natural (From Ooty)`) | **`UNMATCHED`** | Fresh beetroot not in catalogue. Unit/type & token guards prevent false match to Beetroot Kanji (`ml` drink) or Ooty Cucumber. |
| **10** | `Rose Apple` | Fruits | `2` `kg` / `0.25` (`8`) | 45 / 50 | **Rows 68–69**: `Rose Apple/Panneer - Natural` (`500 gm`, `1 kg` in `Veggies & Fruits / Fruits`) | **`AMBIGUOUS_REVIEW`** | Product matches, **but** Farmer `Pack Size = 0.25 kg` (`250 gm`) has no `250 gm` SKU in catalogue (only `500 gm` & `1 kg`). Flagged as `VARIANT_PACK_MISMATCH`. |

---

## 2. Proposed Folder Structure & Module Responsibilities

```text
c:\internshala assignment\
├── XL Zip.zip                          # Original deliverable archive (kept intact)
├── PLAN.md                             # Approved architecture & implementation plan
├── README.md                           # Setup, approach, stock-mode rationale, CLI usage & samples
├── config.yaml                         # Matching thresholds, category priorities, synonyms, column mappings
├── requirements.txt                    # Pinned dependencies (openpyxl, rapidfuzz, pydantic, pyyaml, xlrd, openai, pytest)
├── .env.example                        # Optional OPENAI_API_KEY template
├── data/
│   └── input/                          # Extracted input files (Farmer Extract XL.xls, Product Details XL.xls)
├── output/
│   ├── Updated_Product_Details.xlsx    # In-place updated catalogue preserving all formatting/untouched cells
│   └── Reconciliation_Report.xlsx      # 4-tab audit workbook
├── src/
│   └── catalog_updater/
│       ├── __init__.py
│       ├── cli.py                      # Argparse CLI (--farmer, --product, --output-dir, --stock-mode, --use-llm, --dry-run)
│       ├── config.py                   # Pydantic config loader & validation from config.yaml
│       ├── models.py                   # Typed dataclasses / Pydantic models (FarmerItem, CatalogSKU, MatchResult, AuditRow)
│       ├── ingestion.py                # Magic-byte Excel reader (.xlsx, misnamed .xls, legacy BIFF .xls), schema & formula check
│       ├── normalization.py            # Bilingual text cleaning, Hindi-English synonym expansion, unit & pack-size canonicalizer
│       ├── matcher.py                  # Stage 1 deterministic/fuzzy scorer (rapidfuzz) + Stage 2 optional OpenAI tie-breaker
│       ├── updater.py                  # Safe openpyxl in-place cell updater + post-write diff verifier
│       └── reporting.py                # Generates output/Reconciliation_Report.xlsx (Summary, Auto_Updated, Ambiguous_Manual_Review, Unmatched_Products)
└── tests/
    ├── test_ingestion.py               # Magic-byte detection, formula Count of Pack fallback, blank rows, malformed inputs
    ├── test_normalization.py           # Hindi/English cleaning, 250gm unit parsing, 0.25kg<->250gm, weight range parsing
    ├── test_matcher.py                 # Exact/fuzzy match, category priority, Rose Apple variant mismatch, Beetroot false-friend guard, LLM fallback
    ├── test_updater.py                 # In-place cell preservation, both stock modes, zero unintended cell diffs
    └── test_end_to_end.py              # Full pipeline run against the actual extracted input workbooks
```

### Module Responsibilities
- **`ingestion.py`**:
  - Sniffs file header magic bytes (`PK\x03\x04` → `openpyxl`; `\xD0\xCF\x11\xE0` → `xlrd`). Supports loading directly from `.xls`/`.xlsx` paths (and optional `.zip` helper if needed).
  - Validates required headers, coerces/flags missing or non-numeric numeric fields, computes `Count of Pack = Delivered Qnty / Pack Size` if cached formula value is `None`, skips trailing empty rows (`all(v is None)`), and warns on duplicate `product_id`/`item_code` while indexing catalogue rows by exact 1-based Excel row index.
- **`normalization.py`**:
  - Strips noise descriptors (`- Natural`, `(From Ooty)`, `(Weekly)`, `(DISCOUNTED)`, trailing punctuation/whitespace) while preserving core product tokens and keeping descriptors as secondary tie-breaker context.
  - Bilingual support: normalizes Unicode, extracts/maps Hindi pack descriptions (`आधा किलो` → `500 gm`, `ढाई सौ ग्राम` → `250 gm`, `एक` → `1 Piece`) and Hindi/English synonyms (`Palak` ↔ `Spinach`, `Gobhi` ↔ `Cauliflower`, `Pudina` ↔ `Mint`, `Chukandar` ↔ `Beetroot`).
  - Canonicalizes pack sizes to base units: mass → `gm` (`0.25 kg` → `250 gm`, `250gm` → `250 gm`), volume → `ml` (`1 ltr` → `1000 ml`), count → `piece`, `bundle`, `punnet`. Also extracts optional weight-range metadata from `child_product_name` (e.g., `950 - 1050 gm` → `1000 gm`).
- **`matcher.py`**:
  - **Stage 1 (Deterministic + Fuzzy via `rapidfuzz`):**
    1. Computes token-set / WRatio similarity on cleaned product names + synonym-expanded tokens.
    2. Applies category compatibility & priority boost: active produce categories (`Veggies & Fruits` + matching `Sub-category`) outrank `Not Used`, while incompatible categories (`Ready to Eat / Drinks`, `Personal Care`) are penalized.
    3. Evaluates strict pack-size & unit compatibility (`base_unit` + tolerance e.g. ±5% for weight ranges, exact for `Piece`/`Bundle`).
  - **Stage 2 (Optional OpenAI Structured-Output Tie-Breaker):**
    - Invoked **only** when `--use-llm` is enabled, `OPENAI_API_KEY` is present, and Stage 1 lands in medium confidence or zero lexical match with plausible candidates (e.g., pure Hindi↔English alias). Uses Pydantic structured output (`response_format`) over top-K candidates. Gracefully falls back to deterministic offline mode if API key is missing or call fails.
  - **Decision Outcomes:**
    - `AUTO_MATCH`: High name score (`>= auto_match_threshold`), compatible pack size/unit, clear margin over runner-up.
    - `AMBIGUOUS_REVIEW`: Multiple close SKU candidates within margin, OR strong product-name match whose pack size/unit conflicts (`VARIANT_PACK_MISMATCH`, e.g., `Rose Apple` `0.25 kg` vs `500 gm` / `1 kg`).
    - `UNMATCHED`: Below candidate threshold (e.g., `Cauliflower`, `Lettuce Green`, `Mint Leaves`, `Beetroot Ooty`).
- **`updater.py`**:
  - Opens `Product Details XL.xls` via `openpyxl.load_workbook(...)` (preserving styles, column widths, AutoFilter, untouched columns, and untouched rows).
  - For `AUTO_MATCH` rows, updates **only** `price`, `mrp_price`, and `stock` (`existing_stock + increment`, where `increment` uses `count_of_pack` or `delivered_qnty` per `--stock-mode`).
  - Saves `output/Updated_Product_Details.xlsx` and runs a **cell-by-cell diff assertion** verifying that 0 non-target cells changed.
- **`reporting.py`**:
  - Writes formatted `output/Reconciliation_Report.xlsx` with 4 tabs:
    1. `Summary`: Run timestamp, input paths, `--stock-mode`, counts (`Total Farmer Rows`, `Auto_Updated`, `Ambiguous_Manual_Review`, `Unmatched_Products`), financial/stock deltas, data-quality warnings (blank rows, duplicate IDs).
    2. `Auto_Updated`: Farmer row details, matched Excel row, `product_id`, `item_code`, `parent_product_name`, `child_product_name`, old vs. new `price`, `mrp_price`, `stock`, both `Delivered Qnty` and `Count of Pack`, stock increment applied, match score, match method (`deterministic` / `fuzzy` / `llm`).
    3. `Ambiguous_Manual_Review`: Farmer row + top-K candidate SKUs + explicit flag reason (`VARIANT_PACK_MISMATCH`, `MULTIPLE_CLOSE_CANDIDATES`, `UNIT_MISMATCH`).
    4. `Unmatched_Products`: Farmer rows with no valid catalogue match (ready for new-SKU onboarding).

---

## 3. Step-by-Step Implementation & Verification Plan

1. **Workspace & Dependency Setup**
   - Extract `XL Zip.zip` into `data/input/` (`Farmer Extract XL.xls`, `Product Details XL.xls`).
   - Create `requirements.txt`, `config.yaml`, `.env.example`, and `src/catalog_updater/` package skeleton. Install missing packages (`rapidfuzz`, `xlrd` if needed for legacy `.xls` support).
2. **Core Models & Configuration (`models.py`, `config.py`)**
   - Define strict Pydantic schemas for config, normalized records, match candidates, and audit outputs.
3. **Ingestion & Validation Layer (`ingestion.py`)**
   - Implement magic-byte format detection (OOXML `.xlsx`, legacy BIFF `.xls`), schema validation, formula/cached-value handling for `Count of Pack`, empty-row skipping, and duplicate key warnings.
4. **Normalization Layer (`normalization.py`)**
   - Implement text cleaner, Hindi-English synonym dictionary, unit parser (`250gm` edge case), weight-range parser (`950 - 1050 gm`), and pack-size canonicalizer.
5. **Two-Stage Matcher (`matcher.py`)**
   - Implement Stage 1 fuzzy/token scorer + category priority + strict pack-size compatibility, plus Stage 2 optional OpenAI structured-output tie-breaker with deterministic offline fallback.
6. **Safe In-Place Updater & Audit Reporter (`updater.py`, `reporting.py`)**
   - Implement `openpyxl` in-place update with `--stock-mode` (`count_of_pack` vs `delivered_qnty`), post-write cell-diff verifier, and 4-tab `Reconciliation_Report.xlsx`.
7. **CLI Entrypoint & Documentation (`cli.py`, `README.md`)**
   - Wire end-to-end CLI with `--dry-run`, `--stock-mode`, `--use-llm`, and structured logging; author `README.md`.
8. **Unit & Integration Tests (`tests/` via `pytest`)**
   - **Edge-case tests:**
     - Misnamed `.xls` (OOXML magic bytes) and mocked legacy BIFF `.xls` error/read paths.
     - Missing cached formula value on `Count of Pack` falling back to `Delivered Qnty / Pack Size`.
     - Negative/non-numeric/null `price`, `mrp_price`, `stock`, `quantity`, and trailing empty rows.
     - Embedded unit (`quantity=250, unit='250gm'`), Hindi numerals (`ढाई सौ ग्राम`), weight ranges (`950 - 1050 gm`).
     - Duplicate `product_id` / `item_code` rows ensuring row-index precision.
     - `Not Used` vs `Veggies & Fruits` category disambiguation.
     - `Rose Apple` (`0.25 kg` vs `500 gm`/`1 kg`) flagged as `AMBIGUOUS_REVIEW`, never overwritten.
     - `Beetroot Ooty` rejected against `Kanji Traditional Drink (Beetroot)` (`ml`) and `Snack Cucumber (From Ooty)`.
     - Post-write diff test asserting zero changes to untouched columns, untouched rows, and sheet metadata.
   - Run `pytest -v` and full CLI verification on `data/input/`, inspecting both generated output workbooks.

---

## 4. Clarifying Questions & Trade-offs for Confirmation

1. **Stock Increment Mode (`--stock-mode` default):**
   - Look at `Yellow Capsicum`: `Delivered Qnty = 2 kg`, `Pack Size = 0.25 kg`, `Count of Pack = 8` packs; Catalogue Row 517 is a `250 gm` SKU (`stock = 0`). Similarly, `Palak` has `45` bundles (`Count of Pack = 45`, `Delivered Qnty = 45`), and `Raw Banana` has `4` pieces (`Count of Pack = 4`, `Delivered Qnty = 4`).
   - **Recommendation:** Default to **`count_of_pack`** (adds `8` packs to the `250 gm` SKU), while supporting `--stock-mode delivered_qnty` via CLI/config and logging both values in `Reconciliation_Report.xlsx`. Confirm if `count_of_pack` should be the default.
2. **Papaya (`1 kg` vs `1 Piece` / `950 - 1050 gm`):**
   - Farmer Extract lists `Papaya` as `Unit = kg`, `Pack Size = 1`, `Sale Price = 55`, `MRP = 55`. Catalogue Row 522 lists `parent_product_name = 'Papaya'`, `child_product_name = '950 - 1050 gm'`, `quantity = 1`, `unit = 'Piece'`, `price = 55`, `mrp_price = 55`.
   - **Trade-off:**
     - *Option A (Recommended):* Parse weight ranges in `child_product_name` (`950 - 1050 gm` → midpoint `1000 gm = 1 kg`) as a secondary pack-size signal so `Papaya` **`AUTO_MATCH`es** Row 522 (logging `pack_match_source = child_weight_range`).
     - *Option B (Strict):* Require `unit` compatibility (`kg` vs `Piece`) and flag `Papaya` under `AMBIGUOUS_REVIEW` for manual confirmation.
3. **LLM Tie-Breaker (`--use-llm`) Default:**
   - All 9 current Farmer Extract rows resolve deterministically without an API call, and `openai` (`1.109.1`) is installed. Should `--use-llm` default to **off (`false`)** unless enabled (or `OPENAI_API_KEY` is provided), keeping default execution 100% deterministic, fast, and zero-cost?
4. **Input File Location:**
   - Currently the workspace only has `XL Zip.zip` containing both `.xls` files (`data/input/` does not exist yet). Confirm whether I should extract `XL Zip.zip` into `data/input/` when implementation begins (and optionally support `--zip` input directly as well).
