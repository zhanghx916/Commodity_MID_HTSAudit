---
name: batch-hts-audit
version: 1.0.0
last_updated: 2026-05-29
---

# Batch HTS Compliance Audit

Audit cargo descriptions against HTSUS codes in batch. Uses a Python script (`scripts/batch_audit.py`) for Excel I/O, persistent caching, and concurrent processing. Classification logic follows GRI/USRI framework with USITC/CBP CROSS verification.

## Quick Start

### GUI Panel (recommended)

```bash
python skill/scripts/panel.py
```

- **?? Excel ??** ? pick individual .xlsx files
- **?????** ? auto-scans for `Commodity_MID_*.xlsx` (prefix configurable)
- Checkbox list with select-all, double-click toggle
- Sequential batch processing with live progress log

### CLI (single file)

```bash
python skill/scripts/batch_audit.py <input.xlsx>
```

Options: `--base-url`, `--model`, `--api-key`, `--workers`, `--timeout`, `--dry-run`, `--cache-dir`

Requires: `openpyxl`, `requests`. Set `OPENAI_API_KEY` environment variable for LLM classification.

## Input

Excel file (first sheet only). Must contain these columns (any position):
- **Hawb#** — waybill number
- **Part Description** — cargo description
- **HTS Number** — 8- or 10-digit HTSUS code

## Output

New file `<input>_审核结果.xlsx`. All original columns preserved, plus 3 appended columns:
- **Result** — block containing: Original Description, Original HTS, Judgment, Recommended HTS, Compliant Description, Rationale
- **Compliance Judgment** — extracted from Result (for filtering/sorting)
- **Recommended HTS** — extracted from Result

## Classification Logic

### Workflow (internal, not output)
1. **Parse Input** — extract attributes: material composition (fiber %), construction (knit/woven), gender/age, function/use, dimensions, etc.
2. **USITC Verification** — query `https://hts.usitc.gov/search` to confirm the HTS code is valid and its legal text matches the description.
3. **Apply Legal Framework** — GRI 1 (heading terms + notes) → GRI 2(b)/3 (mixtures/sets, essential character) → GRI 6 (subheading comparison) → USRI 1(b)/(c)/(d).
4. **Domain Heuristics** — Apparel: knit=Ch.61, woven=Ch.62, requires gender+garment type. Footwear: requires upper+outer sole materials. Textiles: fiber-specific subheadings. Jewelry: finished vs. "for jewelry manufacturing".
5. **Decide** — compare description against verified HTS, produce judgment and recommendations.

### Judgment Tiers
| Judgment | Criteria |
|----------|----------|
| Compliant | Description is sufficiently specific; HTS verified valid and consistent with description. No changes needed. |
| Basically Compliant | HTS is correct, but description has minor gaps (e.g., missing gender, vague material). Supply a concise compliant description. |
| Non-Compliant | HTS is incorrect, or description is too vague to classify. Provide corrected HTS and compliant description. |

### Error Guards (mandatory checks)
- Knit apparel under Ch.62 → **classification error**
- Footwear missing upper/outer sole material → **description error**
- Jewelry HTS with "for jewelry manufacturing" but description lacks that phrase → **description error**
- Model number only, no product name → **description error**
- Vague material terms (metal/base metal/synthetic/man-made) without specifics → **description error**
- Fiber 100% claimed but HTS is a blend subheading → **description error**
- Wool → 6110.11; Cotton → 6110.20; MMF → 6110.30; Other (e.g., linen) → 6110.90 — do not misroute

### Quality Requirements
- At least 1 authoritative citation (USITC link or CROSS ruling ID/date)
- Textiles: confirm fiber %, knit/woven, gender/age
- Footwear: confirm upper + outer sole materials
- When multiple candidates exist, identify GRI 3(a)/3(b)/3(c) path

### Compliant Description Rules
- Use specific materials (e.g., "100% cotton" not "textile")
- Include construction: "knitted" or "woven"
- Include gender + garment type for apparel
- Keep concise but complete (e.g., "Men's 100% cotton knitted T-shirt")

## Script Behavior

- **Caching**: Results cached by `hash(normalize(description), HTS)` in `.hts_cache.json` (working directory). Cross-batch persistent. Descriptions are normalized for matching (SAMPLE/NCV markers and dimension specs stripped), while LLM always receives original text. Cache-hit rows include a `(Cache match from: ...)` trace in the rationale.
- **Concurrency**: 8 threads (ThreadPoolExecutor). USITC timeout: 30s. Retry: 3 times.
- **Network failure**: Mark as "Pending Review" in judgment.
- **Dedup**: Only unique (description, HTS) pairs trigger LLM calls; duplicates reuse cached result.
