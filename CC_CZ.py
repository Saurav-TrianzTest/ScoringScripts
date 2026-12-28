import json
from pathlib import Path
import os
import pandas as pd
import yaml
from typing import Dict, List, Any, Optional

# ─────────────────────────────────────────────
# CONFIG — Edit only these two paths
# ─────────────────────────────────────────────
PROJECT_DIR = r"C:\Users\saurav.sharma\Downloads\APP702368-AssessmentScoringTest-AssessmentScoringTest-CModernize Scan Results"
RULES_DIR = r"C:\Users\saurav.sharma\OneDrive - Trianz\Documents\ScoringScript\AssessmentScoreScripts\Rules Final Copy"
SCAN_DIRS = {
    "CR": os.path.join(PROJECT_DIR, "cloud-readiness"),
    "CZ": os.path.join(PROJECT_DIR, "containerization"),
}

rules_registry_path = os.path.join(RULES_DIR, "rules-registry.yaml")
CR_ONLY_LANGS = {}

LANGUAGE_TO_REGISTRY = {
    "csharp":     "dotnet",
    "vbdotnet":   "vbn",
    "javascript": "javascript",
    "typescript": "typescript",
    "python":     "python",
    "java":       "java",
    "cpp":        "cpp",
    "jsp":        "jsp",
    "css":        "css",
    "html":       "html",
}

SEVERITY_WEIGHTS = {
    "CRITICAL": 10,
    "HIGH":     6,
    "MEDIUM":   3,
    "LOW":      1,
    "INFO":     0,
}

K_CALIBRATION  = 10
ALPHA_SCALING  = 1
BETA           = 0.5


# ─────────────────────────────────────────────
# TECH-STACK
# ─────────────────────────────────────────────
def generate_language_loc() -> dict:
    tech_stack_path = Path(PROJECT_DIR) / "tech-stack" / "tech-stack.json"
    if not tech_stack_path.exists():
        raise FileNotFoundError(f"tech-stack.json not found at: {tech_stack_path}")
    with tech_stack_path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    language_loc = {}
    for lang in (data.get("repo-metadata", {}) or {}).get("languages", []) or []:
        name = (lang.get("name") or "").strip()
        loc  = lang.get("linesOfCode", 0)
        if name:
            language_loc[name] = int(loc or 0)
    return language_loc

LANGUAGE_LOC = generate_language_loc()
LANGUAGES    = list(LANGUAGE_LOC.keys())


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def _is_abs_path(p: str) -> bool:
    if not p:
        return False
    return (len(p) > 2 and p[1] == ":" and (p[2] == "\\" or p[2] == "/")) or p.startswith("\\\\")


def load_rules_registry(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def find_rule_file(file_or_path: str, rules_root: str) -> str:
    if not file_or_path:
        raise FileNotFoundError("Empty rule file entry in rules registry.")
    if _is_abs_path(file_or_path):
        if os.path.exists(file_or_path):
            return file_or_path
        raise FileNotFoundError(f"Rules file path not found: {file_or_path}")
    direct = os.path.join(rules_root, file_or_path)
    if os.path.exists(direct):
        return direct
    for root, _, files in os.walk(rules_root):
        if file_or_path in files:
            return os.path.join(root, file_or_path)
    raise FileNotFoundError(f"Could not locate rules file '{file_or_path}' under '{rules_root}'.")


def extract_rule_ids_with_violations(scan_data: Dict[str, Any]) -> Dict[str, int]:
    rule_violations: Dict[str, int] = {}
    for result in scan_data.get("scan_results", {}).get("Results", []):
        for rule in result.get("rulesSummary", {}).get("ruleWiseCount", []):
            rid   = rule.get("ruleId")
            count = rule.get("violationCount", 0)
            if rid:
                rule_violations[str(rid)] = int(count or 0)
    return rule_violations


def load_rules_from_excel(
    xlsx_path: str,
    fallback_issue_type: Optional[str] = None,
) -> List[Dict[str, Any]]:
    df = pd.read_excel(xlsx_path, engine="openpyxl")
    col_map = {c.strip(): c for c in df.columns}
    for r in ["ruleId", "severity"]:
        if r not in col_map:
            raise ValueError(f"Missing required column '{r}' in {xlsx_path}. Found: {list(df.columns)}")

    ruleid_col   = col_map["ruleId"]
    severity_col = col_map["severity"]
    issuetype_col = col_map.get("issueType")
    status_col    = col_map.get("status")

    rules: List[Dict[str, Any]] = []
    for _, row in df.iterrows():
        if status_col:
            sv = row.get(status_col)
            if isinstance(sv, str) and sv.strip().upper() == "INACTIVE":
                continue
        rid = row.get(ruleid_col)
        sev = row.get(severity_col)
        if pd.isna(rid) or pd.isna(sev):
            continue
        issue_type_val = None
        if issuetype_col:
            issue_type_val = row.get(issuetype_col)
            if pd.isna(issue_type_val):
                issue_type_val = None
        if not issue_type_val and fallback_issue_type:
            issue_type_val = fallback_issue_type
        issue_type_val = str(issue_type_val).strip().upper() if issue_type_val else "BLOCKER"
        rules.append({
            "ruleId":       str(rid).strip(),
            "ruleSeverity": str(sev).strip().upper(),
            "ruleDetails":  {"issueType": issue_type_val},
        })
    return rules


def load_registry_rules_for_language(
    registry: Dict[str, Any],
    scan_language: str,
    assessment: str,
    rules_root: str,
) -> List[Dict[str, Any]]:
    reg_key    = LANGUAGE_TO_REGISTRY.get(scan_language.lower(), scan_language.lower())
    lang_entry = registry.get("languages", {}).get(reg_key)
    if not lang_entry:
        raise KeyError(f"No entry for language '{reg_key}' in rules registry.")
    assess_entry = lang_entry.get(assessment)
    if not assess_entry:
        raise KeyError(f"No '{assessment}' section for language '{reg_key}' in rules registry.")

    seen, final_files = set(), []
    for key in ("blocker", "booster", "rules"):
        fp = assess_entry.get(key)
        if not fp:
            continue
        fp_list = [fp] if isinstance(fp, str) else list(fp)
        fallback_type = key.upper() if key != "rules" else None
        for single_fp in fp_list:
            if single_fp not in seen:
                seen.add(single_fp)
                final_files.append((single_fp, fallback_type))

    all_rules: List[Dict[str, Any]] = []
    for file_or_path, fallback_type in final_files:
        resolved = find_rule_file(str(file_or_path), rules_root)
        all_rules.extend(load_rules_from_excel(resolved, fallback_issue_type=fallback_type))
    return all_rules


def filter_rules(
    rule_list: List[Dict[str, Any]],
    rule_violations: Dict[str, int],
) -> List[Dict[str, Any]]:
    filtered = []
    for rule in rule_list:
        rid = str(rule.get("ruleId", "")).strip()
        if rid in rule_violations:
            rule["violation_count"] = rule_violations[rid]
            filtered.append(rule)
    return filtered


def calculate_weighted_violations(filtered_rules: List[Dict[str, Any]]) -> tuple:
    blocker_counts     = {s: 0 for s in SEVERITY_WEIGHTS}
    blocker_violations = {s: 0 for s in SEVERITY_WEIGHTS}
    booster_counts     = {s: 0 for s in SEVERITY_WEIGHTS}
    booster_violations = {s: 0 for s in SEVERITY_WEIGHTS}

    for rule in filtered_rules:
        vcount     = int(rule.get("violation_count", 0) or 0)
        rule_sev   = str(rule.get("ruleSeverity", "INFO")).strip().upper()
        if rule_sev not in SEVERITY_WEIGHTS:
            rule_sev = "INFO"
        issue_type = str((rule.get("ruleDetails") or {}).get("issueType", "BLOCKER")).strip().upper()

        if issue_type == "BOOSTER":
            booster_counts[rule_sev]     += 1
            booster_violations[rule_sev] += vcount
        else:
            blocker_counts[rule_sev]     += 1
            blocker_violations[rule_sev] += vcount

    weighted_boosters = sum(SEVERITY_WEIGHTS[s] * c for s, c in booster_violations.items())
    weighted_blockers = sum(SEVERITY_WEIGHTS[s] * c for s, c in blocker_violations.items())
    return weighted_boosters, weighted_blockers, booster_counts, blocker_counts, booster_violations, blocker_violations


def calculate_readiness_score(
    filtered_rules: List[Dict[str, Any]],
    language: str,
) -> Dict[str, Any]:
    loc          = LANGUAGE_LOC.get(language)
    adjusted_loc = max(1000, int(loc))
    kloc         = adjusted_loc / 1000.0

    (weighted_boosters, weighted_blockers,
     booster_counts, blocker_counts,
     booster_violations, blocker_violations) = calculate_weighted_violations(filtered_rules)

    blocker_density = weighted_blockers / kloc
    booster_density = weighted_boosters / kloc
    penalty_score   = blocker_density / (blocker_density + K_CALIBRATION)
    readiness_score = 100 * (1 - penalty_score)
    max_booster_lift    = BETA * (100 - readiness_score)
    actual_booster_lift = min(max_booster_lift, ALPHA_SCALING * booster_density)
    final_score         = min(100, readiness_score + actual_booster_lift)
    total_violations    = sum(int(rule.get("violation_count", 0) or 0) for rule in filtered_rules)

    return {
        "language":            language,
        "final_score":         round(final_score, 2),
        "base_readiness_score": round(readiness_score, 2),
        "booster_adjustment":  round(actual_booster_lift, 2),
        "booster_breakdown":   booster_counts,
        "booster_violations":  booster_violations,
        "blocker_breakdown":   blocker_counts,
        "blocker_violations":  blocker_violations,
        "total_violations":    total_violations,
        "metrics": {
            "lines_of_code":       int(loc),
            "weighted_boosters":   weighted_boosters,
            "weighted_blockers":   weighted_blockers,
            "blocker_density":     round(blocker_density, 2),
            "booster_density":     round(booster_density, 2),
            "penalty_score":       round(penalty_score, 4),
            "total_rules_matched": len(filtered_rules),
        },
    }


def find_scan_file_for_language(base_path: str, language: str) -> Optional[str]:
    prefix     = f"{language}-"
    candidates = [
        os.path.join(base_path, fn)
        for fn in os.listdir(base_path)
        if fn.lower().startswith(prefix) and fn.lower().endswith(".json")
    ]
    return sorted(candidates)[0] if candidates else None


def process_language(
    language: str,
    base_path: str,
    assessment: str,
    registry: Dict[str, Any],
) -> Dict[str, Any]:
    scan_file_path = find_scan_file_for_language(base_path, language)
    LOC = LANGUAGE_LOC.get(language)

    try:
        with open(scan_file_path, "r", encoding="utf-8") as f:
            scan_data = json.load(f)
        rule_violations = extract_rule_ids_with_violations(scan_data)
        rules_list      = load_registry_rules_for_language(
            registry=registry, scan_language=language,
            assessment=assessment, rules_root=RULES_DIR,
        )
        filtered_rules  = filter_rules(rules_list, rule_violations)
        score_result    = calculate_readiness_score(filtered_rules, language)
        score_result["processing_info"] = {
            "assessment":          assessment,
            "scan_file_path":      scan_file_path,
            "total_rules_loaded":  len(rules_list),
            "extracted_rule_ids":  len(rule_violations),
            "matched_rules":       len(filtered_rules),
        }
        return score_result

    except Exception as e:
        return {
            "language":    language,
            "assessment":  assessment,
            "error":       str(e),
            "final_score": 0,
            "processing_info": {"scan_file_path": scan_file_path},
        }


def calculate_overall_metrics(language_results: List[Dict[str, Any]]) -> Dict[str, Any]:
    successful = [r for r in language_results if "error" not in r]
    failed     = [r for r in language_results if "error" in r]
    if not successful:
        return {"error": "No successful language processing", "failed_languages": [r.get("language") for r in failed]}

    total_loc        = sum(r["metrics"]["lines_of_code"] for r in successful)
    total_violations = sum(r["total_violations"] for r in successful)
    weighted_score   = (
        sum(r["final_score"] * r["metrics"]["lines_of_code"] for r in successful) / total_loc
        if total_loc > 0 else 0
    )
    return {
        "project_summary": {
            "total_languages_succeeded": len(successful),
            "total_languages_failed":    len(failed),
            "failed_languages":          [r.get("language") for r in failed],
            "total_lines_of_code":       total_loc,
            "total_violations":          total_violations,
            "weighted_average_score":    round(weighted_score, 2),
        }
    }


# ─────────────────────────────────────────────
# REPORTING
# ─────────────────────────────────────────────
def print_language_result(res: Dict[str, Any]) -> None:
    sep  = "=" * 55
    lang = res["language"].capitalize()

    print(f"\n{sep}")
    print(f"  LANGUAGE : {lang}")
    print(sep)

    if "error" in res:
        print(f"  ERROR: {res['error']}")
        return

    m  = res.get("metrics", {})
    pi = res.get("processing_info", {})

    print(f"  LOC                  : {m.get('lines_of_code', 'N/A')}")
    print(f"  Rules Loaded         : {pi.get('total_rules_loaded', 'N/A')}")
    print(f"  Rules Matched        : {pi.get('matched_rules', 'N/A')}")
    print(f"  Total Violations     : {res.get('total_violations', 'N/A')}")

    print(f"\n  ── Scores ───────────────────────────────────")
    print(f"    Base Readiness Score   : {res.get('base_readiness_score', 'N/A'):.2f}")
    print(f"    Booster Adjustment     : +{res.get('booster_adjustment', 0):.2f}")
    print(f"    Final Score            : {res.get('final_score', 'N/A'):.2f} / 100")

    # print(f"\n  ── Density Metrics ──────────────────────────")
    # print(f"    Blocker Density        : {m.get('blocker_density', 'N/A'):.2f}")
    # print(f"    Booster Density        : {m.get('booster_density', 'N/A'):.2f}")
    # print(f"    Penalty Score          : {m.get('penalty_score', 'N/A'):.4f}")
    # print(f"    Weighted Blockers      : {m.get('weighted_blockers', 'N/A')}")
    # print(f"    Weighted Boosters      : {m.get('weighted_boosters', 'N/A')}")

    print(f"\n  ── Blocker Breakdown ────────────────────────")
    for sev, count in res.get("blocker_breakdown", {}).items():
        viols = res.get("blocker_violations", {}).get(sev, 0)
        if count > 0 or viols > 0:
            print(f"    {sev:<10}  Rules: {count:>4}   Violations: {viols:>6}")

    print(f"\n  ── Booster Breakdown ────────────────────────")
    has_boosters = any(v > 0 for v in res.get("booster_breakdown", {}).values())
    if has_boosters:
        for sev, count in res.get("booster_breakdown", {}).items():
            viols = res.get("booster_violations", {}).get(sev, 0)
            if count > 0 or viols > 0:
                print(f"    {sev:<10}  Rules: {count:>4}   Violations: {viols:>6}")
    else:
        print(f"    (no booster violations)")


def print_assessment_report(
    assessment: str,
    results: List[Dict[str, Any]],
    overall: Dict[str, Any],
) -> None:
    sep   = "=" * 55
    label = "CLOUD READINESS" if assessment == "CR" else "CONTAINERIZATION"

    print(f"\n\n{'#' * 55}")
    print(f"  {label} ({assessment}) — RESULTS")
    print(f"{'#' * 55}")

    for res in results:
        print_language_result(res)

    # ── Per-language summary table ────────────────────────────────────────
    print(f"\n{sep}")
    print(f"  {assessment} LANGUAGE SUMMARY")
    print(sep)
    print(f"  {'Language':<15}  {'LOC':>8}  {'Violations':>10}  {'Final Score':>11}")
    print(f"  {'-'*15}  {'-'*8}  {'-'*10}  {'-'*11}")
    for res in results:
        lang  = res["language"].capitalize()
        if "error" in res:
            print(f"  {lang:<15}  {'ERROR':>8}  {'—':>10}  {'—':>11}")
        else:
            loc   = res["metrics"]["lines_of_code"]
            viols = res["total_violations"]
            score = res["final_score"]
            print(f"  {lang:<15}  {loc:>8,}  {viols:>10,}  {score:>10.2f}%")

    # ── Domain final score ────────────────────────────────────────────────
    summary = overall.get("project_summary", {})
    print(f"\n{sep}")
    print(f"  {assessment} DOMAIN FINAL SCORE  (LOC-weighted average)")
    print(sep)
    if "error" in overall:
        print(f"  N/A — {overall['error']}")
    else:
        print(f"  Total LOC          : {summary['total_lines_of_code']:,}")
        print(f"  Total Violations   : {summary['total_violations']:,}")
        print(f"  Languages OK / Fail: {summary['total_languages_succeeded']} / {summary['total_languages_failed']}")
        if summary.get("failed_languages"):
            print(f"  Failed             : {', '.join(summary['failed_languages'])}")
        print(f"\n  ★  {assessment} DOMAIN FINAL SCORE : {summary['weighted_average_score']} / 100")
    print(sep)


# ─────────────────────────────────────────────
# ASSESSMENT RUNNER
# ─────────────────────────────────────────────
def run_assessment(
    assessment: str,
    base_path: str,
    registry: Dict[str, Any],
    output_file: str,
) -> Dict[str, Any]:
    langs_to_process = [l.lower() for l in LANGUAGES]
    if assessment.upper() == "CZ":
        langs_to_process = [l for l in langs_to_process if l not in CR_ONLY_LANGS]

    skipped = [l for l in LANGUAGES if l.lower() in CR_ONLY_LANGS and assessment.upper() == "CZ"]
    if skipped:
        print(f"\nSkipping languages for {assessment} (not applicable): {', '.join(skipped)}")

    results = [
        process_language(lang, base_path, assessment, registry)
        for lang in langs_to_process
    ]
    overall       = calculate_overall_metrics(results)
    final_metrics = {"assessment": assessment, "language_results": results, "overall_metrics": overall}

    print_assessment_report(assessment, results, overall)
    return final_metrics


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def main():
    registry = load_rules_registry(rules_registry_path)
    cr_out   = os.path.join(PROJECT_DIR, "final_metrics_CR.json")
    cz_out   = os.path.join(PROJECT_DIR, "final_metrics_CZ.json")

    run_assessment("CR", SCAN_DIRS["CR"], registry, output_file=cr_out)
    run_assessment("CZ", SCAN_DIRS["CZ"], registry, output_file=cz_out)


if __name__ == "__main__":
    main()