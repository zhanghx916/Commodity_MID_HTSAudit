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
import random
import traceback
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import PatternFill
import requests

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

USITC_SEARCH_URL = "https://hts.usitc.gov/search"
USITC_SEARCH_JSON_URL = "https://hts.usitc.gov/reststop/search"
USITC_TIMEOUT = 5  # seconds per request
USITC_RETRIES = 3
MAX_WORKERS = 8
DEFAULT_API_KEY = "sk-f4deccf9fc62408ba348a1ada9143032"
DEFAULT_LLM_MODEL = "deepseek-v4-flash"
DEFAULT_LLM_BASE_URL = "https://api.deepseek.com/v1"
CACHE_FILENAME = ".hts_cache.json"

# LLM retry/backoff configuration
LLM_MAX_RETRIES = 6
LLM_BACKOFF_BASE = 1.0  # base seconds for exponential backoff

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


def normalize_hts_code(hts_code: str) -> str:
    return re.sub(r"\D", "", str(hts_code or ""))


def validate_recommended_hts(candidate: str, timeout: int = USITC_TIMEOUT) -> str:
    normalized = normalize_hts_code(candidate)
    if len(normalized) != 10:
        return ""
    try:
        if usitc_verify(normalized, timeout=timeout).get("valid", False):
            return normalized
    except Exception:
        pass
    return ""


def _cache_key(description: str, hts_code: str) -> str:
    """Deterministic cache key from (description, HTS).

    Descriptions are normalized for matching; LLM always receives original.
    """
    raw = f"{normalize_desc(description)}|||{normalize_hts_code(hts_code)}"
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
        hit = key in self._data
        try:
            print(f"[CACHE] get key={key[:8]}... -> {'HIT' if hit else 'MISS'}")
        except Exception:
            pass
        return self._data.get(key)

    def put(self, desc: str, hts: str, result: dict) -> None:
        key = _cache_key(desc, hts)
        with self._lock:
            self._data[key] = result
            try:
                print(f"[CACHE] put key={key[:8]}... size={len(self._data)}")
            except Exception:
                pass
            self._save()

    def __len__(self) -> int:
        return len(self._data)


# ---------------------------------------------------------------------------
# USITC Verification
# ---------------------------------------------------------------------------


def usitc_verify(hts_code: str, timeout: int = USITC_TIMEOUT) -> dict:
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
    })

    def _normalize_code(s: str) -> str:
        return re.sub(r"\D", "", s)

    def _payload_contains_code(data: Any) -> bool:
        if isinstance(data, dict):
            return any(_payload_contains_code(v) for v in data.values())
        if isinstance(data, list):
            return any(_payload_contains_code(v) for v in data)
        if isinstance(data, str):
            return _normalize_code(data) == clean
        return False

    def _parse_json_snippet(data: Any) -> str:
        try:
            raw = json.dumps(data, ensure_ascii=False)
            return raw[:500]
        except Exception:
            return ""

    last_error = None
    for attempt in range(1, USITC_RETRIES + 1):
        try:
            # Prefer the JSON REST endpoint, which is more reliable for exact HTS lookups.
            resp = session.get(
                USITC_SEARCH_JSON_URL,
                params={"keyword": clean},
                headers={"Accept": "application/json, text/plain, */*"},
                timeout=timeout,
            )
            if resp.status_code == 200:
                try:
                    payload = resp.json()
                except ValueError:
                    payload = None
                if payload is not None and _payload_contains_code(payload):
                    return {"valid": True, "text": _parse_json_snippet(payload), "error": None}
                if payload is not None:
                    return {"valid": False, "text": None, "error": "Not found in USITC JSON search"}
            elif resp.status_code == 429:
                time.sleep(2 ** attempt)
                continue
            else:
                last_error = f"HTTP {resp.status_code}"
        except requests.RequestException as exc:
            last_error = str(exc)
            time.sleep(1 * attempt)

        try:
            # Fallback to HTML search if JSON search fails or returns unexpected content.
            resp = session.get(
                USITC_SEARCH_URL,
                params={"query": clean},
                headers={"Accept": "text/html,application/xhtml+xml"},
                timeout=timeout,
            )
            if resp.status_code == 200:
                text = resp.text
                dotted = f"{clean[:4]}.{clean[4:6]}.{clean[6:8]}.{clean[8:10]}".rstrip(".")
                if clean in text or dotted[:8] in text:
                    idx = text.find(clean) if clean in text else text.find(dotted[:8])
                    snippet = text[max(0, idx - 100):idx + 300] if idx >= 0 else ""
                    snippet = re.sub(r"<[^>]+>", " ", snippet)
                    snippet = re.sub(r"\s+", " ", snippet).strip()
                    return {"valid": True, "text": snippet[:500], "error": None}
                else:
                    print(f"[USITC] HTS {hts_code} not found in HTML search")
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


def _parse_json_response(raw: str) -> dict | None:
    """Attempt to parse JSON from the raw LLM response."""
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        pass

    if raw.startswith("```"):
        raw = re.sub(r"^```(?:json)?\s*", "", raw)
        raw = re.sub(r"\s*```$", "", raw)
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            pass

    start = raw.find("{")
    end = raw.rfind("}")
    if start != -1 and end != -1 and end > start:
        candidate = raw[start:end + 1]
        try:
            return json.loads(candidate)
        except json.JSONDecodeError:
            pass

    return None


def llm_classify(
    description: str,
    hts_code: str,
    api_key: str | None = None,
    model: str = DEFAULT_LLM_MODEL,
    base_url: str = DEFAULT_LLM_BASE_URL,
) -> dict:
    """Classify a single (description, HTS) pair. Retries once on JSON failure."""
    import openai
    try:
        print(f"[LLM] call model={model} base_url={base_url}")
    except Exception:
        pass

    client = openai.OpenAI(api_key=api_key, base_url=base_url)
    user_prompt = _build_user_prompt(description, hts_code)

    for attempt in range(1, LLM_MAX_RETRIES + 1):
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.1,
            max_tokens=1500,
        )
        try:
            choices_len = len(resp.choices)
            msg = resp.choices[0].message
            content = getattr(msg, 'content', None)
            print(f"[LLM] resp choices={choices_len} content_type={type(content).__name__}")
            if content is not None:
                print(f"[LLM] resp content length={len(content)}")
        except Exception:
            pass
        raw = getattr(resp.choices[0].message, 'content', "")
        raw = raw.strip() if raw else ""
        try:
            raw_snip = raw[:200].replace("\n", " ")
            print(f"[LLM] raw response (truncated): {raw_snip}")
            print(f"[LLM] raw length={len(raw)} repr={repr(raw)}")
        except Exception:
            pass
        if raw.startswith("```"):
            raw = re.sub(r"^```(?:json)?\s*", "", raw)
            raw = re.sub(r"\s*```$", "", raw)
        result = _parse_json_response(raw)
        if result is None:
            print(f"[LLM] failed to parse JSON on attempt {attempt} (len={len(raw)})")
            if attempt < LLM_MAX_RETRIES:
                # aggressive exponential backoff with jitter
                jitter = random.uniform(0, 0.5 * LLM_BACKOFF_BASE)
                sleep_time = LLM_BACKOFF_BASE * (2 ** (attempt - 1)) + jitter
                print(f"[LLM] retrying after {sleep_time:.1f}s (attempt {attempt}/{LLM_MAX_RETRIES})")
                time.sleep(sleep_time)
                continue
            raise ValueError(f"Invalid LLM JSON response: {repr(raw)[:200]}")
        for key in ("judgment", "recommended_hts", "compliant_description", "rationale"):
            if key not in result:
                result[key] = ""

        # Preserve the raw LLM-recommended HTS before validation so we can write it back
        raw_rec = result.get("recommended_hts", "") or ""
        result["_recommended_hts_raw"] = raw_rec
        # Validate and store normalized value (may become empty if invalid)
        validated = validate_recommended_hts(raw_rec)
        result["recommended_hts"] = validated
        result["_recommended_hts_valid"] = bool(validated)
        return result


def llm_recommend_hts(
    description: str,
    original_hts: str | None = None,
    api_key: str | None = None,
    model: str = DEFAULT_LLM_MODEL,
    base_url: str = DEFAULT_LLM_BASE_URL,
    timeout: int = USITC_TIMEOUT,
) -> str:
    """Ask the LLM to return a 10-digit HTS recommendation (digits only) or empty string.

    This helper will verify any candidate using `usitc_verify()` and only return
    a candidate that passes USITC verification.
    """
    import openai
    client = openai.OpenAI(api_key=api_key, base_url=base_url)
    prompt = (
        "Provide the most appropriate 10-digit HTS code for the following part description. "
        "Reply with only the numeric HTS (digits only), no extra text.\n\n"
        f"Description: {description}"
    )

    # First pass: single HTS recommendation
    for attempt in range(1, LLM_MAX_RETRIES + 1):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": "You are an expert HTS classifier. Reply only with a 10-digit HTS numeric code."},
                    {"role": "user", "content": prompt},
                ],
                temperature=0,
                max_tokens=64,
            )
            raw = getattr(resp.choices[0].message, "content", "") or ""
            raw = raw.strip()
            digits = re.sub(r"\D", "", raw)
            if len(digits) >= 10:
                candidate = digits[:10]
                # If candidate equals original, try alternative strategy below
                if original_hts:
                    orig_digits = re.sub(r"\D", "", original_hts)
                    if candidate == orig_digits:
                        # attempt another try (don't immediately accept original)
                        continue
                # Verify candidate via USITC before accepting
                try:
                    usitc_res = usitc_verify(candidate, timeout=timeout)
                    if usitc_res.get("valid"):
                        return candidate
                    else:
                        print(f"[LLM_RECOMMEND] candidate {candidate} failed USITC verification")
                        # continue trying
                except Exception as exc:
                    print(f"[LLM_RECOMMEND] USITC verify failed for {candidate}: {exc}")
        except Exception as exc:
            print(f"[LLM_RECOMMEND] attempt {attempt} error: {exc}")

        if attempt < LLM_MAX_RETRIES:
            jitter = random.uniform(0, 0.5 * LLM_BACKOFF_BASE)
            sleep_time = LLM_BACKOFF_BASE * (2 ** (attempt - 1)) + jitter
            time.sleep(sleep_time)

    # Alternative pass: ask for up to 3 alternatives, pick the first different one that passes USITC
    alt_prompt = (
        "Provide up to three alternative 10-digit HTS codes (digits only), different from the original HTS. "
        "Reply with comma-separated numeric HTS codes only, no extra text.\n\n"
        f"Original HTS: {original_hts or ''}\nDescription: {description}"
    )
    for attempt in range(1, LLM_MAX_RETRIES + 1):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": "You are an expert HTS classifier. Reply only with comma-separated 10-digit HTS numeric codes."},
                    {"role": "user", "content": alt_prompt},
                ],
                temperature=0,
                max_tokens=128,
            )
            raw = getattr(resp.choices[0].message, "content", "") or ""
            raw = raw.strip()
            # extract all digit-groups
            all_digits = re.findall(r"\d+", raw)
            for d in all_digits:
                dnorm = d[:10]
                if original_hts:
                    orig_digits = re.sub(r"\D", "", original_hts)
                    if dnorm == orig_digits:
                        continue
                if len(dnorm) == 10:
                    # verify with USITC
                    try:
                        usitc_res = usitc_verify(dnorm, timeout=timeout)
                        if usitc_res.get("valid"):
                            return dnorm
                        else:
                            print(f"[LLM_RECOMMEND_ALT] candidate {dnorm} failed USITC verification")
                    except Exception as exc:
                        print(f"[LLM_RECOMMEND_ALT] USITC verify failed for {dnorm}: {exc}")
        except Exception as exc:
            print(f"[LLM_RECOMMEND_ALT] attempt {attempt} error: {exc}")

        if attempt < LLM_MAX_RETRIES:
            jitter = random.uniform(0, 0.5 * LLM_BACKOFF_BASE)
            sleep_time = LLM_BACKOFF_BASE * (2 ** (attempt - 1)) + jitter
            time.sleep(sleep_time)

    return ""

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
    base_url: str = DEFAULT_LLM_BASE_URL,
    model: str = DEFAULT_LLM_MODEL,
) -> Path:
    """Main audit pipeline. Returns path to output file."""
    input_path = Path(input_path).resolve()
    if cache_dir is None:
        cache_dir = input_path.parent
    cache_path = Path(cache_dir) / CACHE_FILENAME

    # Fallback to DEFAULT_API_KEY
    if not api_key:
        api_key = DEFAULT_API_KEY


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

        try:
            print(f"[PROCESS] start hawb={item.get('hawb','-')} desc={desc[:60]} hts={hts}")
        except Exception:
            pass

        # Check cache
        cached = cache.get(desc, hts)
        if cached:
            return _cache_key(desc, hts), cached

        # Verify USITC first (informational; LLM still does final classification)
        usitc_result = usitc_verify(hts, timeout=timeout)
        try:
            print(f"[PROCESS] USITC valid={usitc_result.get('valid')} error={usitc_result.get('error')}")
        except Exception:
            pass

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
                print("[PROCESS] calling LLM...")
                result = llm_classify(desc, hts, api_key=api_key, base_url=base_url, model=model)
            except Exception as exc:
                print(f"[PROCESS] LLM call exception: {exc}")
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

        # If USITC says the HTS is invalid, force Non-Compliant and obtain a recommended HTS
        if not usitc_result.get("valid"):
            try:
                if result.get("judgment") != "Non-Compliant":
                    print("[PROCESS] USITC invalid — forcing judgment=Non-Compliant")
                    result["judgment"] = "Non-Compliant"

                rec = normalize_hts_code(result.get("recommended_hts", "") or "")
                orig_digits = normalize_hts_code(hts or "")
                rec_valid = False
                if len(rec) == 10:
                    try:
                        rec_valid = usitc_verify(rec, timeout=timeout).get("valid", False)
                    except Exception:
                        rec_valid = False

                if not rec or rec == orig_digits or not rec_valid:
                    print("[PROCESS] requesting recommended HTS from LLM...")
                    try:
                        recommended = llm_recommend_hts(desc, original_hts=hts, api_key=api_key, base_url=base_url, model=model, timeout=timeout)
                        if recommended:
                            # preserve the original candidate for output if validation fails
                            result["_recommended_hts_raw"] = recommended
                            validated_recommended = validate_recommended_hts(recommended, timeout=timeout)
                            result["recommended_hts"] = validated_recommended
                            result["_recommended_hts_valid"] = bool(validated_recommended)
                            result["rationale"] = (result.get("rationale", "") + f" Recommended HTS: {validated_recommended}.").strip() if validated_recommended else result.get("rationale", "")
                            if validated_recommended:
                                print(f"[PROCESS] recommended HTS -> {validated_recommended}")
                            else:
                                print("[PROCESS] recommended HTS candidate failed validation")
                        else:
                            # no candidate returned; keep any existing raw recommendation (llm_classify may have set it)
                            result["recommended_hts"] = ""
                            result["_recommended_hts_valid"] = False
                    except Exception as e:
                        print(f"[PROCESS] recommend HTS failed: {e}")
                        result["recommended_hts"] = ""
                else:
                    result["recommended_hts"] = rec
            except Exception:
                pass
        # Only cache non-Pending Review results
        if result.get("judgment") != "Pending Review":
            cache.put(desc, hts, result)
        else:
            print(f"[CACHE] skip caching Pending Review for HTS {hts}")

        hawb_id = item.get("hawb", "-")
        desc_short = desc[:50]
        jdg = result.get("judgment", "?")
        print(f"      [{hawb_id}] {desc_short:50s}  HTS {hts:12s} -> {jdg}")
        return _cache_key(desc, hts), result

    print(f"[3/5] Auditing with {max_workers} workers "
          f"(cache has {len(cache)} entries) ...")

    pending: list[str] = []  # keys that need LLM
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {}
        for item in unique_items:
            key = _cache_key(item["description"], item["hts"])
            cached = cache.get(item["description"], item["hts"])
            if cached:
                results_map[key] = cached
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

    # Keep track of which rows need highlighting for Recommended HTS column
    highlight_flags: list[bool] = []  # aligns with data rows (not including header)

    for row in rows:
        key = _cache_key(row["description"], row["hts"])
        r = results_map.get(key, {})
        judgment = r.get("judgment", "Pending Review")

        # Preserve original LLM raw recommendation if available
        raw_rec = r.get("_recommended_hts_raw", r.get("recommended_hts", "") or "")
        # If results_map has a normalized 10-digit recommended_hts, prefer that
        normalized_rec = normalize_hts_code(r.get("recommended_hts", ""))
        if len(normalized_rec) == 10:
            recommended = normalized_rec
            highlight = False
        else:
            # Do NOT clear the original recommendation — write it back for manual review and highlight
            recommended = raw_rec
            highlight = bool(recommended)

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
        highlight_flags.append(highlight)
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
            # Apply highlights for Recommended HTS column
            try:
                rec_col_idx = len(headers) + 3  # 1-based index for Recommended HTS
                # data rows start at Excel row 2
                for i, highlight in enumerate(highlight_flags, start=2):
                    if highlight:
                        try:
                            cell = out_ws.cell(row=i, column=rec_col_idx)
                            cell.fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
                        except Exception:
                            pass
            except Exception:
                pass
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
    parser.add_argument("--base-url", default=DEFAULT_LLM_BASE_URL,
                        help=f"LLM API base URL (default: {DEFAULT_LLM_BASE_URL})")
    parser.add_argument("--model", default=DEFAULT_LLM_MODEL,
                        help=f"LLM model name (default: {DEFAULT_LLM_MODEL})")
    parser.add_argument("--cache-dir", help="Cache file directory (default: input file dir)")

    args = parser.parse_args()

    # Try CLI arg > Codex config > env vars
    api_key = args.api_key
    if not api_key:
        api_key = DEFAULT_API_KEY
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
