"""
sync_rules.py
─────────────
1. Fetches ALL ruleIds from the paginated rules-profile API (master list).
2. Filters Excel files in 5 target subfolders — keeps only rows matching API.
3. Deletes ALL other subfolders in Rules dir.
4. Removes any leftover backup files. Clean folder output.

Run:
    pip install requests pandas openpyxl
    python sync_rules.py
"""

import os
import sys
import json
import shutil
import time
import logging
import requests
import pandas as pd
from datetime import datetime
from typing import Set, Dict, List, Optional, Tuple

# ═══════════════════════════════════════════════════════════════
# CONFIG — EDIT THESE
# ═══════════════════════════════════════════════════════════════

API_BASE_URL = "https://qe.cmodernize.com/modernize-rules-management/api/v1/rules-profile/rules/RP0054"
PAGE_SIZE = 100
MAX_PAGES = 200

# ── AUTH — paste a FRESH token before each run ──
ACCESS_TOKEN = "eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiJTYXVyYXZMMiIsInRlbmFudElkIjoiVE5UMTAwMSIsInVzZXJJZCI6IlVTUjAwNTAiLCJyb2xlIjoiQURNSU4iLCJyb2xlcyI6WyJTdXBlcmFkbWluIl0sInBlcm1pc3Npb25zIjpbIlBPUlRGT0xJT19WSUVXIiwiUkVQT19FRElUIiwiVHJhbnNmb3JtYXRpb25QbGFuX1ZpZXciLCJEQl9DUkVBVEUiLCJDb25maWd1cmF0aW9uX1ZpZXciLCJQT1JURk9MSU9fQ1JFQVRFIiwiUE9SVEZPTElPX0RFTEVURSIsIlJPTEVfVklFVyIsIkRCX0RFTEVURSIsIlVTRVJfQ1JFQVRFIiwiVVNFUl9ERUxFVEUiLCJUcmFuc2Zvcm1hdGlvbkFydGlmYWN0c19WaWV3IiwiVEVOQU5UX1ZJRVciLCJQTEFURk9STV9DT05GSUciLCJVU0VSX0FDQ09VTlQiLCJUcmFuc2Zvcm1lZENvZGVfVmlldyIsIkFwcHJvdmVkQXBwX1ZpZXciLCJEQl9BU1NFU1NNRU5UX1ZJRVciLCJSRUNPTU1FTkRBVElPTl9BUFBST1ZBTCIsIkdpdEh1Yl9WaWV3IiwiVVNFUl9WSUVXIiwiQ09NUE9ORU5UX0VESVQiLCJUcmFuc2Zvcm1hdGlvbl9WaWV3IiwiQVNTRVNTTUVOVF9ET1dOTE9BRCIsIlJPTEVfQ1JFQVRFIiwiUE9SVEZPTElPX0VESVQiLCJEQl9BU1NFU1NNRU5UX0xBVU5DSCIsIkFTU0VTU01FTlRfVklFVyIsIkxMTV9DT05GSUdfVklFVyIsIlBPUlRGT0xJT19EQVNIQk9BUkRfVklFVyIsIlJPTEVfRURJVCIsIkNvbmZpZ3VyYXRpb25fRWRpdCIsIlJFUE9fQ1JFQVRFIiwiUkVQT19ERUxFVEUiLCJMTE1fQ09ORklHX0NSRUFURSIsIkRCX1ZJRVciLCJTQ0FOX0VYRUNVVEUiLCJBUFBfQ1JFQVRFIiwiQVBQX0RFTEVURSIsIkNPTVBPTkVOVF9DUkVBVEUiLCJDT01QT05FTlRfREVMRVRFIiwiVEVOQU5UX0VESVQiLCJSRUNPTU1FTkRBVElPTl9DVVNUT01JWkFUSU9OIiwiQVNTRVNTTUVOVF9WSUVXX1JFQ09NTUVOREFUSU9OIiwiQVBQX1ZJRVciLCJSRVNPVVJDRV9WSUVXX0FDVElWSVRZIiwiU0NBTl9SRVNDQU4iLCJSRVBPX1ZJRVciLCJTQ0FOX1ZJRVdfUkVTVUxUUyIsIkFTU0VTU01FTlRfTEFVTkNIIiwiVVNFUl9FRElUIiwiVHJhbnNmb3JtYXRpb25fRWRpdCIsIklERV9WaWV3IiwiVVNFUl9BQ0NPVU5UX0ZPUkdPVCIsIlVTRVJfQUNUSVZBVEUiLCJUcmFuc2Zvcm1hdGlvbl9MYXVuY2giLCJUcmFuc2Zvcm1hdGlvbkFydGlmYWN0c19Eb3dubG9hZCIsIlNDQU5fVklFV19ISVNUT1JZIiwiUkVBTE1fQ1JFQVRFIiwiVHJhbnNmb3JtYXRpb25fQ3JlYXRlIiwiU0NBTl9WSUVXX0xPR1MiLCJDb21wb25lbnRfVmlldyIsIkNPTVBPTkVOVF9WSUVXIiwiU0NBTl9WSUVXIiwiREJfRURJVCIsIkxMTV9DT05GSUdfVVBEQVRFIiwiQVBQX0VESVQiXSwiZnVsbE5hbWUiOiJTYXVyYXYgU2hhcm1hIiwidG9rZW5WZXJzaW9uIjo2NiwiaWF0IjoxNzc1NzYwNDg1LCJleHAiOjE3NzU3NjQwODV9.QOY2gyuz-DKi3LKI-CZkasjDhMBrw7-gC7B_-YER7Xw"
REFRESH_TOKEN = "1b09046e-e1f6-4a3b-be7a-8a974ad38469"

RULES_DIR = r"C:\Users\saurav.sharma\OneDrive - Trianz\Documents\ScoringScript\AssessmentScoreScripts\SRVRLS"

# ── ONLY these 5 subfolders survive. Everything else gets deleted. ──
# These are the EXACT folder names on disk. Script will also try
# case-insensitive match if exact name isn't found.
TARGET_SUBFOLDERS = ["Dotnet", "java", "javascript", "typescript", "python"]

DRY_RUN = False           # True = print what would happen, don't modify ANY files
DUMP_MASTER_IDS = True    # True = save master_rule_ids.json for reference

# ── Retry config ──
MAX_RETRIES = 3
RETRY_DELAY_SECS = 2

# ── Log file — same directory as the script ──
LOG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sync_rules.log")


# ═══════════════════════════════════════════════════════════════
# LOGGING SETUP — console (INFO) + file (DEBUG)
# ═══════════════════════════════════════════════════════════════

def setup_logging():
    logger = logging.getLogger("sync_rules")
    logger.setLevel(logging.DEBUG)
    fmt = logging.Formatter("%(asctime)s [%(levelname)-5s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    fh = logging.FileHandler(LOG_FILE, mode="w", encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    return logger


log = setup_logging()


# ═══════════════════════════════════════════════════════════════
# FOLDER RESOLUTION — case-insensitive matching
# ═══════════════════════════════════════════════════════════════

def resolve_target_folders() -> Dict[str, str]:
    """
    For each name in TARGET_SUBFOLDERS, find the actual folder on disk.
    Tries exact match first, then case-insensitive.
    Returns {target_name: actual_full_path} for folders that exist.
    """
    resolved = {}
    all_entries = os.listdir(RULES_DIR)
    all_dirs = [e for e in all_entries if os.path.isdir(os.path.join(RULES_DIR, e))]

    log.debug(f"All directories in RULES_DIR: {all_dirs}")

    # Build a lowercase lookup
    lower_map = {}
    for d in all_dirs:
        lower_map.setdefault(d.lower(), []).append(d)

    for target in TARGET_SUBFOLDERS:
        full_exact = os.path.join(RULES_DIR, target)
        if os.path.isdir(full_exact):
            resolved[target] = full_exact
            log.info(f"  Target '{target}' -> exact match: {full_exact}")
        else:
            # Case-insensitive fallback
            matches = lower_map.get(target.lower(), [])
            if len(matches) == 1:
                actual = matches[0]
                full_path = os.path.join(RULES_DIR, actual)
                resolved[target] = full_path
                log.info(f"  Target '{target}' -> case-insensitive match: '{actual}' ({full_path})")
            elif len(matches) > 1:
                log.warning(f"  Target '{target}' has multiple case matches: {matches} — using first: '{matches[0]}'")
                resolved[target] = os.path.join(RULES_DIR, matches[0])
            else:
                log.warning(f"  Target '{target}' -> NOT FOUND in {RULES_DIR}")

    return resolved


# ═══════════════════════════════════════════════════════════════
# API FETCHER
# ═══════════════════════════════════════════════════════════════

def _api_get_with_retry(session: requests.Session, url: str, params: dict) -> requests.Response:
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            log.debug(f"API GET attempt {attempt}: params={params}")
            resp = session.get(url, params=params, verify=True, timeout=30)
            log.debug(f"API response: status={resp.status_code}, length={len(resp.text)} chars")
            if resp.status_code in (502, 503, 504) and attempt < MAX_RETRIES:
                log.warning(f"Got {resp.status_code}, retrying in {RETRY_DELAY_SECS}s ({attempt}/{MAX_RETRIES})...")
                time.sleep(RETRY_DELAY_SECS)
                continue
            return resp
        except requests.exceptions.RequestException as e:
            log.warning(f"Request failed: {e}")
            if attempt < MAX_RETRIES:
                log.info(f"Retrying in {RETRY_DELAY_SECS}s ({attempt}/{MAX_RETRIES})...")
                time.sleep(RETRY_DELAY_SECS)
            else:
                raise
    raise RuntimeError("Exhausted retries")


def fetch_all_rule_ids() -> Tuple[Set[str], int]:
    master_ids: Set[str] = set()
    page = 0
    expected_total: Optional[int] = None

    session = requests.Session()
    session.headers.update({
        "accept": "application/json",
        "authorization": f"Bearer {ACCESS_TOKEN}",
        "cache-control": "no-cache",
        "pragma": "no-cache",
    })
    session.cookies.set("accessToken", ACCESS_TOKEN, domain="qe.cmodernize.com")
    session.cookies.set("refreshToken", REFRESH_TOKEN, domain="qe.cmodernize.com")

    log.info(f"API: {API_BASE_URL}")
    log.info(f"Page size: {PAGE_SIZE}")

    while page < MAX_PAGES:
        params = {"page": page, "size": PAGE_SIZE, "sortBy": "ruleId", "sortDir": "ASC"}
        resp = _api_get_with_retry(session, API_BASE_URL, params)

        if resp.status_code in (401, 403):
            log.error(f"AUTH FAILED ({resp.status_code}). Token expired — paste a fresh one.")
            log.debug(f"Response: {resp.text[:1000]}")
            sys.exit(1)
        if resp.status_code != 200:
            log.error(f"API returned {resp.status_code}")
            log.debug(f"Response: {resp.text[:1000]}")
            sys.exit(1)

        try:
            body = resp.json()
        except ValueError:
            log.error(f"200 response is not valid JSON")
            log.debug(f"Raw: {resp.text[:1000]}")
            sys.exit(1)

        data = body.get("data", {})
        content = data.get("content", [])

        page_meta = {k: data.get(k) for k in ("pageNumber", "totalElements", "totalPages", "hasNext", "last")}
        log.debug(f"Page {page} meta: {json.dumps(page_meta)}")

        if expected_total is None:
            expected_total = data.get("totalElements")
            log.info(f"API says totalElements={expected_total}, totalPages={data.get('totalPages')}")

        before = len(master_ids)
        page_ids = []
        for item in content:
            rid = (item.get("ruleId") or "").strip()
            if rid:
                master_ids.add(rid)
                page_ids.append(rid)
        new_ids = len(master_ids) - before

        log.info(f"Page {page}: {len(content)} items, {new_ids} new (total: {len(master_ids)})")
        if page_ids:
            log.debug(f"  First: {page_ids[0]}, Last: {page_ids[-1]}")

        if len(content) == 0:
            log.warning("Empty content — stopping pagination.")
            break
        if data.get("last", True) or not data.get("hasNext", False):
            break
        page += 1
    else:
        log.warning(f"Hit MAX_PAGES limit ({MAX_PAGES})!")

    if expected_total is not None and len(master_ids) != expected_total:
        log.warning(f"MISMATCH: expected {expected_total}, got {len(master_ids)}")
    elif expected_total is not None:
        log.info(f"Count OK: {len(master_ids)} == totalElements {expected_total}")

    log.info(f"Fetched {len(master_ids)} unique rule IDs from API.")
    return master_ids, expected_total or 0


# ═══════════════════════════════════════════════════════════════
# EXCEL DISCOVERY
# ═══════════════════════════════════════════════════════════════

def discover_excel_files(target_dirs: Dict[str, str]) -> List[Dict]:
    files = []
    for target_name, full_dir in target_dirs.items():
        lang_files = []
        for root, _, filenames in os.walk(full_dir):
            for fn in filenames:
                if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
                    fpath = os.path.join(root, fn)
                    fsize = os.path.getsize(fpath)
                    lang_files.append({"target": target_name, "path": fpath, "filename": fn})
                    log.debug(f"  Found: {fpath} ({fsize:,} bytes)")

        log.info(f"  {target_name}: {len(lang_files)} Excel file(s)")
        files.extend(lang_files)

    log.info(f"Total Excel files: {len(files)}")
    return files


# ═══════════════════════════════════════════════════════════════
# EXCEL FILTER
# ═══════════════════════════════════════════════════════════════

def _find_ruleid_column(df: pd.DataFrame) -> Optional[str]:
    for col in df.columns:
        normalized = col.strip().lower().replace(" ", "").replace("_", "")
        if normalized == "ruleid":
            return col
    return None


def filter_excel(xlsx_path: str, master_ids_lower: Set[str]) -> Dict:
    log.debug(f"Reading: {xlsx_path}")
    df = pd.read_excel(xlsx_path, engine="openpyxl")
    original_count = len(df)
    log.debug(f"  {original_count} rows, columns: {list(df.columns)}")

    ruleid_col = _find_ruleid_column(df)
    if ruleid_col is None:
        log.warning(f"  No 'ruleId' column! Columns: {list(df.columns)}")
        return {
            "original": original_count, "kept": original_count,
            "removed": 0, "removed_ids": [], "all_file_ids": set(),
            "skipped": True, "reason": f"no ruleId column (columns: {list(df.columns[:8])})",
        }

    log.debug(f"  ruleId column found as: '{ruleid_col}'")

    clean_ids = df[ruleid_col].fillna("").astype(str).str.strip().str.lower()
    mask_valid = (clean_ids != "") & (clean_ids != "nan")
    log.debug(f"  Valid ruleId rows: {mask_valid.sum()}, blank/NaN: {(~mask_valid).sum()}")

    sample = clean_ids[mask_valid].head(5).tolist()
    log.debug(f"  Sample IDs: {sample}")

    mask_keep = clean_ids.isin(master_ids_lower) & mask_valid
    df_filtered = df[mask_keep].copy()
    df_removed = df[~mask_keep].copy()

    kept = len(df_filtered)
    removed = original_count - kept
    log.info(f"  {original_count} -> {kept} kept, {removed} removed")

    removed_ids_raw = df_removed[ruleid_col].fillna("").astype(str).str.strip().tolist()
    removed_ids = [r for r in removed_ids_raw if r and r.lower() != "nan"]
    all_file_ids = set(clean_ids[mask_valid].tolist())

    if removed_ids:
        log.debug(f"  ALL removed IDs ({len(removed_ids)}): {removed_ids}")
        preview = removed_ids[:10]
        log.info(f"  Removed (first 10): {preview}")
        if len(removed_ids) > 10:
            log.info(f"  ... +{len(removed_ids) - 10} more (see sync_rules.log)")

    not_in_master = all_file_ids - master_ids_lower
    if not_in_master:
        log.debug(f"  IDs NOT in API ({len(not_in_master)}): {sorted(not_in_master)[:30]}")

    if not DRY_RUN:
        log.info(f"  Writing {kept} rows back to: {xlsx_path}")
        df_filtered.to_excel(xlsx_path, index=False, engine="openpyxl")
        log.debug(f"  Write complete.")
    else:
        log.info(f"  DRY RUN — file NOT modified")

    return {
        "original": original_count, "kept": kept, "removed": removed,
        "removed_ids": removed_ids, "all_file_ids": all_file_ids, "skipped": False,
    }


# ═══════════════════════════════════════════════════════════════
# CLEANUP — delete non-target subfolders + backup files
# ═══════════════════════════════════════════════════════════════

def cleanup_rules_dir(target_dirs: Dict[str, str]):
    """
    1. Delete ALL subdirectories in RULES_DIR that are NOT one of the target folders.
    2. Delete any backup files (*_BACKUP.xlsx, *.bak, *.bak.xlsx) in target folders.
    3. Leave top-level files in RULES_DIR alone (e.g. master_rule_ids.json).
    """
    # Collect the actual directory names that are targets (just the basename)
    target_basenames_lower = set()
    for full_path in target_dirs.values():
        target_basenames_lower.add(os.path.basename(full_path).lower())

    log.info(f"Target folder basenames (kept): {sorted(target_basenames_lower)}")

    all_entries = os.listdir(RULES_DIR)
    deleted_dirs = []
    kept_dirs = []

    for entry in all_entries:
        full_path = os.path.join(RULES_DIR, entry)
        if not os.path.isdir(full_path):
            log.debug(f"  Skipping file (not a dir): {entry}")
            continue

        if entry.lower() in target_basenames_lower:
            kept_dirs.append(entry)
            log.debug(f"  KEEPING target dir: {entry}")
        else:
            if DRY_RUN:
                log.info(f"  DRY RUN — would DELETE dir: {entry}")
            else:
                log.info(f"  DELETING non-target dir: {entry}")
                try:
                    shutil.rmtree(full_path)
                    log.info(f"    Deleted: {full_path}")
                except Exception as e:
                    log.error(f"    FAILED to delete {full_path}: {e}")
            deleted_dirs.append(entry)

    log.info(f"Directories kept: {kept_dirs}")
    log.info(f"Directories deleted: {deleted_dirs}")

    # Clean backup files from target folders
    log.info("Cleaning backup files from target folders...")
    backup_count = 0
    for full_dir in target_dirs.values():
        for root, _, files in os.walk(full_dir):
            for fn in files:
                is_backup = (
                    fn.endswith(".bak")
                    or fn.endswith(".bak.xlsx")
                    or "_BACKUP" in fn
                    or fn.startswith("~$")
                )
                if is_backup:
                    fpath = os.path.join(root, fn)
                    if DRY_RUN:
                        log.info(f"  DRY RUN — would delete backup: {fpath}")
                    else:
                        log.info(f"  Deleting backup: {fpath}")
                        try:
                            os.remove(fpath)
                        except Exception as e:
                            log.error(f"  Failed to delete {fpath}: {e}")
                    backup_count += 1

    log.info(f"Backup files cleaned: {backup_count}")


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def main():
    start_time = time.time()

    log.info("=" * 60)
    log.info("  RULES SYNC + CLEANUP")
    log.info(f"  Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log.info(f"  Log file: {LOG_FILE}")
    if DRY_RUN:
        log.info("  *** DRY RUN — NOTHING WILL BE MODIFIED ***")
    log.info("=" * 60)

    log.debug(f"CONFIG: API_BASE_URL = {API_BASE_URL}")
    log.debug(f"CONFIG: RULES_DIR = {RULES_DIR}")
    log.debug(f"CONFIG: TARGET_SUBFOLDERS = {TARGET_SUBFOLDERS}")
    log.debug(f"CONFIG: DRY_RUN = {DRY_RUN}")

    # ── Sanity checks ─────────────────────────────────────────
    if "PASTE_YOUR" in ACCESS_TOKEN or len(ACCESS_TOKEN) < 50:
        log.error("ACCESS_TOKEN is placeholder. Paste a fresh token and rerun.")
        sys.exit(1)
    log.debug(f"ACCESS_TOKEN: {len(ACCESS_TOKEN)} chars, starts: {ACCESS_TOKEN[:20]}...")

    if not os.path.isdir(RULES_DIR):
        log.error(f"RULES_DIR does not exist: {RULES_DIR}")
        sys.exit(1)
    log.info(f"RULES_DIR exists: {RULES_DIR}")
    log.debug(f"RULES_DIR contents: {os.listdir(RULES_DIR)}")

    # ── Step 1: Resolve target folders ────────────────────────
    log.info("")
    log.info("─── STEP 1: Resolve target folders ───")
    target_dirs = resolve_target_folders()

    if not target_dirs:
        log.error("None of the target subfolders were found! Check TARGET_SUBFOLDERS and RULES_DIR.")
        sys.exit(1)

    log.info(f"Resolved {len(target_dirs)} of {len(TARGET_SUBFOLDERS)} target folders")
    missing = set(TARGET_SUBFOLDERS) - set(target_dirs.keys())
    if missing:
        log.warning(f"MISSING target folders (not found): {missing}")

    # ── Step 2: Fetch all rule IDs from API ───────────────────
    log.info("")
    log.info("─── STEP 2: Fetch master rule IDs from API ───")
    t1 = time.time()
    master_ids, expected_total = fetch_all_rule_ids()
    master_ids_lower = {rid.lower() for rid in master_ids}
    log.info(f"Step 2 took {time.time() - t1:.1f}s")

    if len(master_ids) == 0:
        log.error("Got 0 rule IDs from API. Aborting to prevent wiping all Excels.")
        sys.exit(1)

    if DUMP_MASTER_IDS and not DRY_RUN:
        dump_path = os.path.join(RULES_DIR, "master_rule_ids.json")
        log.info(f"Saving master IDs to: {dump_path}")
        with open(dump_path, "w", encoding="utf-8") as f:
            json.dump(sorted(master_ids), f, indent=2)
    elif DUMP_MASTER_IDS and DRY_RUN:
        log.info("DRY RUN — skipping master_rule_ids.json dump")

    log.debug(f"Sample master IDs (first 10): {sorted(master_ids)[:10]}")

    # ── Step 3: Discover Excel files ──────────────────────────
    log.info("")
    log.info("─── STEP 3: Discover Excel files in target folders ───")
    t2 = time.time()
    excel_files = discover_excel_files(target_dirs)
    log.info(f"Step 3 took {time.time() - t2:.1f}s")

    if not excel_files:
        log.warning("No Excel files found in target folders.")
    else:
        log.info("Files to process:")
        for ef in excel_files:
            log.info(f"  [{ef['target']:12s}] {ef['filename']}")

    # ── Step 4: Filter each Excel ─────────────────────────────
    log.info("")
    log.info("─── STEP 4: Filter Excel files ───")
    t3 = time.time()
    total_original = 0
    total_kept = 0
    total_removed = 0
    files_processed = 0
    files_skipped = 0
    files_errored = 0
    all_ids_in_excels: Set[str] = set()
    per_folder_stats: Dict[str, Dict] = {}
    per_file_results: List[Dict] = []   # tracks every file for final table

    for i, entry in enumerate(excel_files, 1):
        target = entry["target"]
        path = entry["path"]
        fn = entry["filename"]

        log.info("")
        log.info(f"[{i}/{len(excel_files)}] {target} / {fn}")
        log.debug(f"  Path: {path}")

        try:
            stats = filter_excel(path, master_ids_lower)
        except PermissionError:
            log.error(f"  PERMISSION DENIED — is {fn} open in Excel? Close it and retry.")
            files_errored += 1
            continue
        except Exception as e:
            log.error(f"  EXCEPTION: {type(e).__name__}: {e}", exc_info=True)
            files_errored += 1
            continue

        if stats.get("skipped"):
            log.warning(f"  SKIPPED: {stats['reason']}")
            files_skipped += 1
            continue

        all_ids_in_excels.update(stats.get("all_file_ids", set()))
        total_original += stats["original"]
        total_kept += stats["kept"]
        total_removed += stats["removed"]
        files_processed += 1

        if target not in per_folder_stats:
            per_folder_stats[target] = {"original": 0, "kept": 0, "removed": 0, "files": 0}
        per_folder_stats[target]["original"] += stats["original"]
        per_folder_stats[target]["kept"] += stats["kept"]
        per_folder_stats[target]["removed"] += stats["removed"]
        per_folder_stats[target]["files"] += 1

        # Track per-file for final table
        per_file_results.append({
            "folder": target,
            "filename": fn,
            "original": stats["original"],
            "kept": stats["kept"],
            "removed": stats["removed"],
        })

    log.info(f"\nStep 4 took {time.time() - t3:.1f}s")

    # ── Step 5: Delete non-target subfolders + cleanup ────────
    log.info("")
    log.info("─── STEP 5: Cleanup — delete non-target folders + backup files ───")
    t4 = time.time()
    cleanup_rules_dir(target_dirs)
    log.info(f"Step 5 took {time.time() - t4:.1f}s")

    # ── Step 6: Final verification ────────────────────────────
    log.info("")
    log.info("─── STEP 6: Post-cleanup verification ───")
    remaining = os.listdir(RULES_DIR)
    remaining_dirs = [e for e in remaining if os.path.isdir(os.path.join(RULES_DIR, e))]
    remaining_files = [e for e in remaining if os.path.isfile(os.path.join(RULES_DIR, e))]
    log.info(f"Remaining directories: {remaining_dirs}")
    log.info(f"Remaining top-level files: {remaining_files}")

    for d in remaining_dirs:
        dpath = os.path.join(RULES_DIR, d)
        xlsx_in_dir = [f for f in os.listdir(dpath) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
        log.info(f"  {d}/: {len(xlsx_in_dir)} xlsx files -> {xlsx_in_dir}")

    # ── Summary ───────────────────────────────────────────────
    api_ids_not_in_any_excel = master_ids_lower - all_ids_in_excels
    excel_ids_not_in_api = all_ids_in_excels - master_ids_lower
    total_time = time.time() - start_time

    log.info("")
    log.info("=" * 60)
    log.info("  FINAL SUMMARY")
    log.info("=" * 60)
    log.info(f"  Target folders resolved  : {len(target_dirs)} / {len(TARGET_SUBFOLDERS)}")
    log.info(f"  Files processed          : {files_processed}")
    log.info(f"  Files skipped (no col)   : {files_skipped}")
    log.info(f"  Files errored            : {files_errored}")
    log.info(f"  Total original rows      : {total_original}")
    log.info(f"  Total rows kept          : {total_kept}")
    log.info(f"  Total rows removed       : {total_removed}")
    log.info(f"  API master rule IDs      : {len(master_ids)}")
    if expected_total and len(master_ids) != expected_total:
        log.warning(f"  !! API totalElements     : {expected_total}  (MISMATCH)")
    log.info(f"  Unique IDs across Excels : {len(all_ids_in_excels)}")
    log.info(f"  API IDs not in any Excel : {len(api_ids_not_in_any_excel)}")
    log.info(f"  Excel IDs not in API     : {len(excel_ids_not_in_api)}  (rows removed)")

    if api_ids_not_in_any_excel:
        log.debug(f"  API-only IDs ({len(api_ids_not_in_any_excel)}): {sorted(api_ids_not_in_any_excel)[:50]}")
    if excel_ids_not_in_api:
        log.debug(f"  Excel-only IDs ({len(excel_ids_not_in_api)}): {sorted(excel_ids_not_in_api)[:50]}")

    if per_folder_stats:
        log.info("")
        log.info(f"  {'Folder':12s}  {'Files':>5s}  {'Original':>8s}  {'Kept':>6s}  {'Removed':>7s}")
        log.info(f"  {'-'*12}  {'-'*5}  {'-'*8}  {'-'*6}  {'-'*7}")
        for folder, s in per_folder_stats.items():
            log.info(f"  {folder:12s}  {s['files']:5d}  {s['original']:8d}  {s['kept']:6d}  {s['removed']:7d}")

    # ── Per-file breakdown: lines remaining in each Excel ─────
    if per_file_results:
        log.info("")
        log.info("  LINES REMAINING PER EXCEL FILE:")
        log.info(f"  {'#':>3s}  {'Folder':12s}  {'Filename':40s}  {'Before':>7s}  {'After':>7s}")
        log.info(f"  {'-'*3}  {'-'*12}  {'-'*40}  {'-'*7}  {'-'*7}")
        grand_total_kept = 0
        grand_total_original = 0
        for idx, fr in enumerate(per_file_results, 1):
            log.info(f"  {idx:3d}  {fr['folder']:12s}  {fr['filename']:40s}  {fr['original']:7d}  {fr['kept']:7d}")
            grand_total_kept += fr["kept"]
            grand_total_original += fr["original"]
        log.info(f"  {'-'*3}  {'-'*12}  {'-'*40}  {'-'*7}  {'-'*7}")
        log.info(f"  {'':3s}  {'':12s}  {'GRAND TOTAL':40s}  {grand_total_original:7d}  {grand_total_kept:7d}")
        log.info("")
        log.info(f"  >>> TOTAL LINES REMAINING ACROSS ALL EXCELS: {grand_total_kept} <<<")

    if DRY_RUN:
        log.info("")
        log.info("  *** DRY RUN — NOTHING WAS MODIFIED ***")

    log.info("")
    log.info(f"  Total time: {total_time:.1f}s")
    log.info(f"  Full debug log: {LOG_FILE}")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
