#!/usr/bin/env python3
"""Batch HTS Compliance Audit Engine.

Reads an Excel file, audits each (Part Description, HTS Number) pair against
USITC and via LLM classification, appends results as 3 new columns, and writes
a new output file.

Usage:
    python batch_audit.py <input.xlsx> [--workers 8] [--timeout 30] [--dry-run]
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import threading
import time
import traceback
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any

import openpyxl
import requests

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

USITC_SEARCH_URL = "https://hts.usitc.gov/search"
USITC_TIMEOUT = 30  # seconds per request
USITC_RETRIES = 3
MAX_WORKERS = 8
CACHE_FILENAME = ".hts_cache.json"

# Column names we look for (case-insensitive)
COL_HAWB = "hawb#"
COL_DESC = "part description"
COL_HTS = "hts number"

# Output column names
COL_RESULT = "Result"
COL_JUDGMENT = "Compliance Judgment"
COL_RECOMMENDED_HTS = "Recommended HTS"
COL_COMPLIANT_DESC = "Compliant Description"

# ---------------------------------------------------------------------------
# Cache
# ---------------------------------------------------------------------------


def normalize_desc(description: str) -> str:
    """Normalize description for cache key matching.

    Strips noise (dimensions, sample/NCV markers, extra whitespace)
    while preserving core semantics. LLM always receives the original.
    """
    desc = description.strip()
    # Remove SAMPLE / NCV markers
    desc = re.sub(r"\bSAMPLE[S]?\b", "", desc, flags=re.IGNORECASE)
    desc = re.sub(r"\bNCV\b", "", desc, flags=re.IGNORECASE)
    desc = re.sub(r"\bOF\b", "", desc, flags=re.IGNORECASE)
    # Normalize dimension patterns -> [DIM]
    desc = re.sub(r'\d+\s*[*xX]\s*\d+\s*(?:CM|cm|MM|mm|IN|in|")?', "[DIM]", desc)
    desc = re.sub(r'\d+\s*/\s*\d+\s*(?:CM|cm|MM|mm|IN|in|")?', "[DIM]", desc)
    # Drop SIZE:/WIDTH: labels
    desc = re.sub(r"(?:SIZE|WIDTH)\s*:\s*", "", desc, flags=re.IGNORECASE)
    # Collapse whitespace
    desc = re.sub(r"\s+", " ", desc).strip()
    desc = desc.strip('"\' ,.\\/')
    return desc.upper()


def _cache_key(description: str, hts_code: str) -> str:
    """Deterministic cache key from (description, HTS).

    Descriptions are normalized for matching; LLM always receives original.
    """
    raw = f"{normalize_desc(description)}|||{hts_code.strip()}"
    return hashlib.sha256(raw.encode()).hexdigest()


class Cache:
    """Persistent JSON cache for audit results."""

    def __init__(self, path: Path) -> None:
        self._path = path
        self._lock = threading.Lock()
        self._data: dict[str, dict] = {}
        self._load()

    def _load(self) -> None:
        if self._path.exists():
            try:
                with open(self._path, encoding="utf-8") as fh:
                    self._data = json.load(fh)
            except (json.JSONDecodeError, OSError):
                self._data = {}

    def _save(self) -> None:
        import uuid
        # Use unique temp file per write to avoid race between threads
        tmp = self._path.with_suffix(f".{uuid.uuid4().hex[:8]}.tmp")
        try:
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(self._data, fh, ensure_ascii=False, indent=2)
            os.replace(tmp, self._path)
        except OSError:
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass

    def get(self, desc: str, hts: str) -> dict | None:
        key = _cache_key(desc, hts)
        return self._data.get(key)

    def put(self, desc: str, hts: str, result: dict) -> None:
        key = _cache_key(desc, hts)
        with self._lock:
            self._data[key] = result
            self._save()

    def __len__(self) -> int:
        return len(self._data)


# ---------------------------------------------------------------------------
# USITC Verification
# ---------------------------------------------------------------------------


def usitc_verify(hts_code: str) -> dict:
    """Check whether an HTS code exists and return its legal text snippet.

    Returns dict with keys: valid (bool), text (str|None), error (str|None).
    """
    # Strip dots and pad to at least 4 digits for the search
    clean = re.sub(r"[^\d]", "", hts_code)
    if len(clean) < 4:
        return {"valid": False, "text": None, "error": "Code too short"}

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "text/html,application/xhtml+xml",
    })

    last_error = None
    for attempt in range(1, USITC_RETRIES + 1):
        try:
            # USITC search returns a page; we check if the code appears in results
            resp = session.get(
                USITC_SEARCH_URL,
                params={"query": clean},
                timeout=USITC_TIMEOUT,
            )
            if resp.status_code == 200:
                text = resp.text
                # Simple heuristic: the code (or dotted version) appears in results
                dotted = f"{clean[:4]}.{clean[4:6]}.{clean[6:8]}.{clean[8:10]}".rstrip(".")
                if clean in text or dotted[:8] in text:
                    # Extract a snippet around the code
                    idx = text.find(clean) if clean in text else text.find(dotted[:8])
                    snippet = text[max(0, idx - 100):idx + 300] if idx >= 0 else ""
                    # Clean HTML tags from snippet
                    snippet = re.sub(r"<[^>]+>", " ", snippet)
                    snippet = re.sub(r"\s+", " ", snippet).strip()
                    return {"valid": True, "text": snippet[:500], "error": None}
                else:
                    return {"valid": False, "text": None, "error": "Not found in USITC search"}
            elif resp.status_code == 429:
                time.sleep(2 ** attempt)
                continue
            else:
                last_error = f"HTTP {resp.status_code}"
        except requests.RequestException as exc:
            last_error = str(exc)
            time.sleep(1 * attempt)

    return {"valid": False, "text": None, "error": f"USITC unreachable: {last_error}"}


# ---------------------------------------------------------------------------
# LLM Classification
# ---------------------------------------------------------------------------


SYSTEM_PROMPT = """You are an expert in US Harmonized Tariff Schedule (HTSUS) classification.
You audit cargo descriptions against their declared HTS codes and produce structured results.

## Classification Framework
Apply in order: GRI 1 → GRI 2(b)/3 (mixtures/sets, essential character) → GRI 6 (subheading comparison) → USRI 1(b)/(c)/(d).
Always check Section/Chapter Notes before deciding.

## Domain Heuristics
- **Apparel**: knit = Ch.61, woven = Ch.62. Requires gender + garment type.
- **Footwear**: requires upper material + outer sole material.
- **Textiles**: fiber-specific subheadings. E.g., 6110: Wool→.11, Cotton→.20, MMF→.30, Other→.90.
- **Jewelry**: "for jewelry manufacturing" must appear in description if HTS requires it.

## Error Guards
- Knit items under Ch.62 → CLASSIFICATION ERROR
- Footwear without upper/sole material → DESCRIPTION ERROR
- Vague terms ("metal", "synthetic", "man-made", "textile") without specifics → DESCRIPTION ERROR
- Model number only, no product name → DESCRIPTION ERROR
- 100% fiber claim but HTS is a blend subheading → DESCRIPTION ERROR

## Judgment Tiers
- **Compliant**: Description is specific enough; HTS verified valid and consistent. No changes.
- **Basically Compliant**: HTS is correct but description has minor gaps. Provide a concise compliant description.
- **Non-Compliant**: HTS is wrong, or description too vague. Provide corrected HTS + compliant description.
- **Pending Review**: Cannot verify (network issue, insufficient info).

## Compliant Description Rules
- Use specific materials: "100% cotton", "stainless steel", not "textile" or "metal"
- Include construction for textiles: "knitted" or "woven"
- Include gender + garment type for apparel: "Men's 100% cotton knitted T-shirt"
- Keep concise but complete — add missing key attributes only

## Output Format
Return ONLY a JSON object (no markdown, no explanation):

{
  "judgment": "Compliant|Basically Compliant|Non-Compliant|Pending Review",
  "recommended_hts": "10-digit HTS code or original if correct",
  "compliant_description": "Corrected description or original if compliant",
  "rationale": "1-2 sentences citing GRI/Notes and key reasoning"
}
"""


def _build_user_prompt(description: str, hts_code: str) -> str:
    return f"""Audit this item:

Part Description: {description}
HTS Number: {hts_code}

Return JSON only."""


def llm_classify(
    description: str,
    hts_code: str,
    api_key: str | None = None,
    model: str = "deepseek-chat",
    base_url: str = "https://api.deepseek.com/v1",
) -> dict:
    """Classify a single (description, HTS) pair. Retries once on JSON failure."""
    import openai

    client = openai.OpenAI(api_key=api_key, base_url=base_url)
    user_prompt = _build_user_prompt(description, hts_code)

    for attempt in (1, 2):
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.1,
            max_tokens=800,
        )
        raw = resp.choices[0].message.content.strip()
        if raw.startswith("```"):
            raw = re.sub(r"^```(?:json)?\s*", "", raw)
            raw = re.sub(r"\s*```$", "", raw)
        try:
            result = json.loads(raw)
        except json.JSONDecodeError:
            if attempt == 1:
                continue
            raise
        for key in ("judgment", "recommended_hts", "compliant_description", "rationale"):
            if key not in result:
                result[key] = ""
        return result

# ---------------------------------------------------------------------------
# Result formatting
# ---------------------------------------------------------------------------


def format_result_block(
    original_desc: str,
    original_hts: str,
    judgment: str,
    recommended_hts: str,
    compliant_desc: str,
    rationale: str,
) -> str:
    """Build the Result text block (vertical layout)."""
    return (
        f"Original Description: {original_desc}\n"
        f"Original HTS: {original_hts}\n"
        f"Judgment: {judgment}\n"
        f"Recommended HTS: {recommended_hts}\n"
        f"Compliant Description: {compliant_desc}\n"
        f"Rationale: {rationale}"
    )


# ---------------------------------------------------------------------------
# Audit Pipeline
# ---------------------------------------------------------------------------


def _find_column_indices(headers: list[str]) -> tuple[int, int, int]:
    """Locate the required columns (case-insensitive). Raises ValueError if missing."""
    header_lower = [str(h).strip().lower() if h else "" for h in headers]
    try:
        idx_hawb = header_lower.index(COL_HAWB)
        idx_desc = header_lower.index(COL_DESC)
        idx_hts = header_lower.index(COL_HTS)
    except ValueError as e:
        missing = str(e).strip("'")
        raise ValueError(
            f"Required column '{missing}' not found. "
            f"Available columns: {headers}"
        ) from None
    return idx_hawb, idx_desc, idx_hts


def _dedup_rows(rows: list[dict]) -> list[dict]:
    """Return list of unique (description, HTS) items, preserving first occurrence order."""
    seen: set[str] = set()
    unique: list[dict] = []
    for row in rows:
        key = _cache_key(row["description"], row["hts"])
        if key not in seen:
            seen.add(key)
            unique.append(row)
    return unique


def audit_file(
    input_path: str | Path,
    cache_dir: str | Path | None = None,
    max_workers: int = MAX_WORKERS,
    timeout: int = USITC_TIMEOUT,
    api_key: str | None = None,
    dry_run: bool = False,
    base_url: str = "https://api.deepseek.com/v1",
    model: str = "deepseek-chat",
) -> Path:
    """Main audit pipeline. Returns path to output file."""
    input_path = Path(input_path).resolve()
    if cache_dir is None:
        cache_dir = input_path.parent
    cache_path = Path(cache_dir) / CACHE_FILENAME

    # Auto-resolve API key: Codex config first, then env vars
    if not api_key and not dry_run:
        try:
            import tomllib
            codex_config = Path.home() / ".codex" / "config.toml"
            if codex_config.exists():
                cfg = tomllib.loads(codex_config.read_text())
                providers = cfg.get("model_providers", {})
                for name in ("DeepSeek", "OpenRouter", "CodexPlusPlus"):
                    p = providers.get(name, {})
                    env_var = p.get("env_key", "")
                    if env_var:
                        token = os.getenv(env_var, "")
                        if token:
                            api_key = token
                            break
                    token = p.get("experimental_bearer_token", "")
                    if token:
                        api_key = token
                        break
        except Exception:
            pass


    # -- 1. Read Excel -------------------------------------------------------
    print(f"[1/5] Reading {input_path.name} ...")
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active  # first sheet only
    print(f"      Sheet: {ws.title}")

    # Read all rows into memory
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    idx_hawb, idx_desc, idx_hts = _find_column_indices(headers)

    rows: list[dict] = []
    for row_cells in ws.iter_rows(min_row=2, values_only=True):
        desc = str(row_cells[idx_desc]).strip() if row_cells[idx_desc] else ""
        hts = str(row_cells[idx_hts]).strip() if row_cells[idx_hts] else ""
        hawb = str(row_cells[idx_hawb]).strip() if row_cells[idx_hawb] else ""
        if not desc or not hts:
            continue
        rows.append({
            "row_data": list(row_cells),  # all columns, for output
            "hawb": hawb,
            "description": desc,
            "hts": hts,
        })

    total = len(rows)
    print(f"      {total} rows with description + HTS")

    # -- 2. Deduplicate for LLM calls ---------------------------------------
    unique_items = _dedup_rows(rows)
    dedup_saved = total - len(unique_items)
    print(f"[2/5] Unique (desc, HTS) pairs: {len(unique_items)} "
          f"(saved {dedup_saved} LLM calls via dedup)")

    # -- 3. Load cache & classify --------------------------------------------
    cache = Cache(cache_path)
    cache_hits = 0
    results_map: dict[str, dict] = {}  # key → result

    def process_item(item: dict) -> tuple[str, dict]:
        """Process one unique item: check cache → LLM classify."""
        desc = item["description"]
        hts = item["hts"]

        # Check cache
        cached = cache.get(desc, hts)
        if cached:
            return _cache_key(desc, hts), cached

        # Verify USITC first (informational; LLM still does final classification)
        usitc_result = usitc_verify(hts)

        # Classify via LLM
        if dry_run:
            result = {
                "judgment": "Pending Review",
                "recommended_hts": hts,
                "compliant_description": desc,
                "rationale": f"DRY RUN — USITC: {'valid' if usitc_result['valid'] else usitc_result.get('error', 'unknown')}",
            }
        else:
            try:
                result = llm_classify(desc, hts, api_key=api_key, base_url=base_url, model=model)
            except Exception as exc:
                result = {
                    "judgment": "Pending Review",
                    "recommended_hts": hts,
                    "compliant_description": desc,
                    "rationale": f"LLM error: {exc}",
                }

        # Enrich with USITC info
        result["_usitc_valid"] = usitc_result["valid"]
        result["_usitc_text"] = usitc_result.get("text", "")

        # Store original description for cache-match traceability
        result["_original_desc"] = desc
        # Store in cache
        cache.put(desc, hts, result)
        return _cache_key(desc, hts), result

    print(f"[3/5] Auditing with {max_workers} workers "
          f"(cache has {len(cache)} entries) ...")

    pending: list[str] = []  # keys that need LLM
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {}
        for item in unique_items:
            key = _cache_key(item["description"], item["hts"])
            if cache.get(item["description"], item["hts"]):
                results_map[key] = cache.get(item["description"], item["hts"])
                cache_hits += 1
            else:
                pending.append(key)
                futures[executor.submit(process_item, item)] = key

        done = cache_hits
        for future in as_completed(futures):
            key, result = future.result()
            results_map[key] = result
            done += 1
            if done % 50 == 0 or done == len(unique_items):
                print(f"      Progress: {done}/{len(unique_items)} "
                      f"(cache hits: {cache_hits}, API calls: {done - cache_hits})")

    print(f"      Done. Cache hits: {cache_hits}, LLM calls: {len(pending)}")

    # -- 4. Build output rows ------------------------------------------------
    print("[4/5] Building output ...")
    output_rows: list[list] = [headers + [COL_RESULT, COL_JUDGMENT, COL_RECOMMENDED_HTS, COL_COMPLIANT_DESC]]
    stats = {"Compliant": 0, "Basically Compliant": 0, "Non-Compliant": 0, "Pending Review": 0}

    for row in rows:
        key = _cache_key(row["description"], row["hts"])
        r = results_map.get(key, {})
        judgment = r.get("judgment", "Pending Review")
        recommended = r.get("recommended_hts", row["hts"])
        compliant = r.get("compliant_description", row["description"])
        rationale = r.get("rationale", "")
        cached_orig = r.get("_original_desc", "")
        if cached_orig and cached_orig.strip().upper() != row["description"].strip().upper():
            rationale = f"{rationale}\n(Cache match from: {cached_orig})"

        result_block = format_result_block(
            row["description"], row["hts"],
            judgment, recommended, compliant, rationale,
        )

        output_rows.append(
            list(row["row_data"]) + [result_block, judgment, recommended, compliant]
        )
        stats[judgment] = stats.get(judgment, 0) + 1

    # -- 5. Write output Excel -----------------------------------------------
    output_path = input_path.parent / f"{input_path.stem}_audited.xlsx"
    print(f"[5/5] Writing {output_path.name} ...")

    # Write with fallback if file locked
    write_path = output_path
    counter = 1
    while True:
        try:
            out_wb = openpyxl.Workbook()
            out_ws = out_wb.active
            out_ws.title = ws.title
            for row_data in output_rows:
                out_ws.append(row_data)
            out_ws.freeze_panes = "A2"
            out_wb.save(write_path)
            if write_path != output_path:
                print(f"      (original locked, saved as {write_path.name})")
            break
        except PermissionError:
            write_path = input_path.parent / f"{input_path.stem}_audited_{counter}.xlsx"
            counter += 1

    # -- Summary -------------------------------------------------------------
    print()
    print("=" * 60)
    print(f"  AUDIT COMPLETE — {output_path}")
    print(f"  Total rows:          {total}")
    print(f"  Unique pairs:        {len(unique_items)}")
    print(f"  Cache hits:          {cache_hits}")
    print(f"  LLM API calls:       {len(pending)}")
    print(f"  Cache entries now:   {len(cache)}")
    print("-" * 60)
    for tier in ("Compliant", "Basically Compliant", "Non-Compliant", "Pending Review"):
        count = stats.get(tier, 0)
        pct = count / total * 100 if total else 0
        print(f"  {tier:<22s} {count:>5d}  ({pct:5.1f}%)")
    print("=" * 60)

    wb.close()
    return output_path


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(
        description="Batch HTS Compliance Audit"
    )
    parser.add_argument("input", help="Path to input Excel file")
    parser.add_argument("--workers", type=int, default=MAX_WORKERS,
                        help=f"Concurrent threads (default: {MAX_WORKERS})")
    parser.add_argument("--timeout", type=int, default=USITC_TIMEOUT,
                        help=f"USITC request timeout in seconds (default: {USITC_TIMEOUT})")
    parser.add_argument("--dry-run", action="store_true",
                        help="USITC verification only, skip LLM calls")
    parser.add_argument("--api-key", help="API key for LLM (or set OPENAI_API_KEY)")
    parser.add_argument("--base-url", default="https://api.deepseek.com/v1",
                        help="LLM API base URL (default: OpenRouter)")
    parser.add_argument("--model", default="deepseek-chat",
                        help="LLM model name (default: openai/gpt-4.1-nano)")
    parser.add_argument("--cache-dir", help="Cache file directory (default: input file dir)")

    args = parser.parse_args()

    # Try CLI arg > Codex config > env vars
    api_key = args.api_key
    if not api_key:
        # Read from Codex config.toml first (matches base_url intent)
        try:
            import tomllib
            codex_config = Path.home() / ".codex" / "config.toml"
            if codex_config.exists():
                cfg = tomllib.loads(codex_config.read_text())
                providers = cfg.get("model_providers", {})
                for name in ("DeepSeek", "OpenRouter", "CodexPlusPlus"):
                    p = providers.get(name, {})
                    env_var = p.get("env_key", "")
                    if env_var:
                        token = os.getenv(env_var, "")
                        if token:
                            api_key = token
                            break
                    token = p.get("experimental_bearer_token", "")
                    if token:
                        api_key = token
                        break
        except Exception:
            pass
    if not args.dry_run and not api_key:
        print("ERROR: No API key found. Use --api-key or configure Codex.")
        sys.exit(1)

    audit_file(
        input_path=args.input,
        cache_dir=args.cache_dir,
        max_workers=args.workers,
        timeout=args.timeout,
        api_key=api_key,
        dry_run=args.dry_run,
        base_url=args.base_url,
        model=args.model,
    )


if __name__ == "__main__":
    main()
