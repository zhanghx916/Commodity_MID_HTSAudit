# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Batch HTSUS (Harmonized Tariff Schedule of the United States) compliance audit tool. Audits cargo descriptions against declared HTS codes in Excel files using USITC verification + LLM classification with GRI/USRI framework. GUI panel (`skill/scripts/panel.py`) for interactive use, CLI (`skill/scripts/batch_audit.py`) for automation.

## Commands

```bash
# GUI (recommended for interactive use)
pythonw skill/scripts/panel.py       # no console window
python skill/scripts/panel.py        # with console output

# CLI — single file audit
python skill/scripts/batch_audit.py <input.xlsx>

# CLI options
python skill/scripts/batch_audit.py <input.xlsx> --dry-run          # skip LLM, USITC only
python skill/scripts/batch_audit.py <input.xlsx> --workers 4        # concurrency (default 8)
python skill/scripts/batch_audit.py <input.xlsx> --model deepseek-chat --base-url https://api.deepseek.com/v1

# Merge multiple Commodity_MID_*.xlsx → Commodity_MID_merged.xlsx (dedup by Part Description + HTS Number)
python merge_commodity.py
python merge_commodity.py --dir /path/to/folder
```

## Architecture

### Input/Output Contract

- **Input Excel**: first sheet only. Must have columns (case-insensitive): `Hawb#`, `Part Description`, `HTS Number`
- **Output Excel**: `<input>_audited.xlsx` with original columns + `Result`, `Compliance Judgment`, `Recommended HTS`, `Compliant Description`
- **Merge script** (`merge_commodity.py`): targets `Commodity_MID_*.xlsx` (skips `_merged` and `test`), reads `Sheet2`, deduplicates by `(Part Description, HTS Number)` pair, preserves all cell formatting

### Audit Pipeline (`batch_audit.py`)

1. Read Excel → locate required column indices
2. Deduplicate rows by `(description, HTS)` — only unique pairs trigger API calls
3. Per unique pair: check cache → USITC verification (`hts.usitc.gov/search`) → LLM classify
4. Format `Result` block (vertical text: Original Description / HTS / Judgment / Recommended HTS / Compliant Description / Rationale)
5. Write output Excel with frozen header row

### Cache System

- File: `.hts_cache.json` (working directory root)
- Key: `sha256(normalize(description) ||| HTS)` — descriptions normalized by stripping SAMPLE/NCV/noise markers and dimension patterns before hashing; LLM always receives original text
- Cross-batch persistent. Thread-safe writes via atomic temp-file + `os.replace()`
- Cache-hit rows include `(Cache match from: ...)` trace in rationale

### Classification Logic (in LLM system prompt)

GRI 1 → GRI 2(b)/3 → GRI 6 → USRI 1(b)/(c)/(d) framework with domain heuristics:
- Apparel: knit=Ch.61, woven=Ch.62 (gender+garment type required)
- Footwear: upper+outer sole material required
- Textiles: fiber-specific subheadings (Wool→6110.11, Cotton→6110.20, MMF→6110.30, Other→6110.90)
- Jewelry: "for jewelry manufacturing" phrasing check

### API Key Resolution Order

1. `--api-key` CLI argument
2. Codex config (`~/.codex/config.toml`) — checks providers DeepSeek, OpenRouter, CodexPlusPlus for `env_key` or `experimental_bearer_token`
3. `OPENAI_API_KEY` environment variable

### GUI Panel (`panel.py`)

Tkinter app with file list (checkbox per file, double-click toggle), folder scanner (prefix-filtered glob), sequential batch processing with live log. Each file audited on a background thread with stdout captured. Window geometry 780×560.

## Dependencies

```
openpyxl   — Excel read/write
requests   — USITC HTTP queries
openai     — LLM API client (OpenAI-compatible)
```

No pip requirements file; install manually if missing.
