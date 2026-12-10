"""
Workflow & Collaboration Helpers for QTO Reviewer:
  1. Re-review Diff Engine (1st review vs 2nd revised submission comparison)
  2. Persistent Project/Global Ignore Pattern Store (.qto_cache/ignore_patterns.json)
  3. Export Scope Filtering (accepted / requested_only / open_only / diff_active / all)
  4. Issue Grouping & Core/Detail Classification for Summary Reports
"""
import json
import os
import re
import time
import uuid
from collections import OrderedDict
from typing import Any, Dict, List, Optional, Tuple

from .models import AuditIssue, ReviewReport

# Categories treated as low-priority / fine-grained detail in "핵심 검토(기본)" mode
DETAIL_ONLY_CATEGORIES = {
    "정수단위소수표기",
    "중간반올림오차",
    "반올림수식불일치",
    "CAD표단위혼용",
    "연계공종누락확인",
}

# 5 human-friendly workflow domains for non-developer users
CATEGORY_DOMAIN_MAP = {
    "수식에러": "수식·집계",
    "숨김행·열합산": "수식·집계",
    "숨김행참조": "수식·집계",
    "숨김시트참조": "수식·집계",
    "SUM범위누락": "수식·집계",
    "수식열하드코딩": "수식·집계",
    "타공종셀오참조": "수식·집계",
    "집계표미반영의심": "수식·집계",
    "산출식불일치": "수식·집계",
    "중복규격행": "수식·집계",
    "외부링크불일치": "수식·집계",
    "CAD단위중량오기": "규격·단위·중량",
    "CAD표총길이계산오류": "규격·단위·중량",
    "CAD할증계산오류": "규격·단위·중량",
    "품셈등급불일치": "규격·단위·중량",
    "집계표규격불일치": "규격·단위·중량",
    "레미콘규격불일치": "규격·단위·중량",
    "중량정수반올림오기": "규격·단위·중량",
    "단위혼용의심": "규격·단위·중량",
    "CAD→엑셀이기오류": "도면↔엑셀",
    "도면↔수량공법불일치": "도면↔엑셀",
    "지층심도불일치": "도면↔엑셀",
    "공종물량이상치": "물량·총괄표",
    "자재↔시공물량불일치": "물량·총괄표",
    "총괄표물량불일치": "물량·총괄표",
    "정수단위소수표기": "반올림·참고",
    "중간반올림오차": "반올림·참고",
    "반올림수식불일치": "반올림·참고",
    "CAD표단위혼용": "반올림·참고",
    "연계공종누락확인": "반올림·참고",
}

import threading

_IGNORE_LOCK = threading.Lock()
_VERSION_TOKEN_RE = re.compile(
    r"(?:[\s_\-\.\(\[]+(?:v\d+(?:\.\d+)?|rev\.?\s*\d+|r\d+|수정\d*|최종\d*|검토\d*|보완\d*|final|fix\d*|20\d{6}|\d{6})[\)\]]*)+$",
    re.IGNORECASE,
)
_BRACKET_VER_RE = re.compile(
    r"[\(\[](?:수정\d*|최종\d*|검토\d*|보완\d*|v\d+(?:\.\d+)?|rev\.?\s*\d+|20\d{6}|\d{6})[\)\]]",
    re.IGNORECASE,
)
_SPEC_RE = re.compile(r"\b(?:[HD]\d{2}|SHD\d{2}|SD\d{3}|25-\d{2}-\d{2,3}|H-\d+x\d+(?:x\d+x\d+)?|LS-\d+x\d+x\d+|#[A-Z0-9/!]+)\b", re.IGNORECASE)
_KNOWN_FILE_EXTS = {".xlsx", ".xls", ".xlsm", ".dwg", ".dxf", ".zip", ".json", ".pdf", ".csv"}


def get_issue_domain(category: str, severity: str = "") -> str:
    if category in CATEGORY_DOMAIN_MAP:
        return CATEGORY_DOMAIN_MAP[category]
    if severity == "참고알림":
        return "반올림·참고"
    return "수식·집계"


def is_core_issue(issue: Any) -> bool:
    sev = issue.severity if isinstance(issue, AuditIssue) else str(issue.get("severity", ""))
    cat = issue.category if isinstance(issue, AuditIssue) else str(issue.get("category", ""))
    if sev == "확정오류":
        return True
    if sev == "참고알림":
        return False
    return cat not in DETAIL_ONLY_CATEGORIES


def normalize_filename_for_match(name: str, strip_ext: bool = True) -> str:
    """Normalize a file name so v1/v2/_수정/date-tagged revisions match the same source file."""
    base = os.path.basename(str(name or "").strip())
    if strip_ext:
        stem, ext = os.path.splitext(base)
        if ext.lower() not in _KNOWN_FILE_EXTS and len(ext) > 6:
            stem = base
    else:
        stem = base
    s = _BRACKET_VER_RE.sub("", stem)
    # Strip trailing version/date/revision suffixes iteratively
    for _ in range(3):
        ns = _VERSION_TOKEN_RE.sub("", s).strip(" _-.")
        if ns == s:
            break
        s = ns
    s = re.sub(r"\s+", "", s).lower()
    return s or base.lower()


def normalize_project_key(project_name: str) -> str:
    """Normalize project/folder names WITHOUT stripping dots like '01.교량공'."""
    raw = str(project_name or "").strip()
    if not raw:
        return ""
    stem, ext = os.path.splitext(raw)
    base = stem if ext.lower() in _KNOWN_FILE_EXTS else raw
    return normalize_filename_for_match(base, strip_ext=False)


def normalize_text_key(text: str) -> str:
    s = re.sub(r"\s+", " ", str(text or "").strip()).lower()
    return s[:80]


def _clean_spec_token(val: Any) -> str:
    """Strip embedded quantities like '(12.345)' and prefixes like '집계표:'/'산출근거:'."""
    s = str(val or "").strip()
    s = re.sub(r"\s*\([\d.,+\-\s]+[a-zA-Z㎥㎡%]*\)\s*", " ", s)
    s = re.sub(r"^(?:집계표|산출근거|원천|도면|엑셀|수량)\s*[:：]\s*", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _extract_cause_signature(issue: AuditIssue) -> Tuple[str, str]:
    """
    Build a concise human-readable grouping key + label for '동일 수정사항 모아보기'.
    Groups issues that share the same category and underlying root cause without splitting
    on per-row numeric quantities or cell positions.
    """
    cat = issue.category or "기타"
    blob = f"{issue.item_name} {issue.current_value} {issue.expected_value} {issue.formula_or_expr}"
    m_spec = _SPEC_RE.search(blob)
    if cat in ("CAD단위중량오기", "CAD표총길이계산오류", "CAD할증계산오류", "CAD→엑셀이기오류"):
        spec = m_spec.group(0).upper() if m_spec else normalize_text_key(issue.item_name) or "재료표"
        return (f"{cat}::{spec}", f"{cat} ({spec})")
    if cat == "수식에러":
        err_tok = str(issue.current_value or "").strip() or "수식에러"
        return (f"{cat}::{err_tok}", f"{cat} ({err_tok})")
    if cat in ("품셈등급불일치", "집계표규격불일치", "레미콘규격불일치"):
        c_tok = _clean_spec_token(issue.current_value)
        e_tok = _clean_spec_token(issue.expected_value)
        if c_tok and e_tok:
            pair = f"{c_tok} → {e_tok}"
            return (f"{cat}::{pair}", f"{cat} ({pair})")
        return (f"{cat}::all", cat)
    # All other structural/formula/unit/rounding/quantity categories group cleanly by category itself
    return (f"{cat}::all", cat)


def summarize_issue_groups(issues: List[AuditIssue]) -> List[Dict[str, Any]]:
    """Aggregate issues into grouped buckets for summary exports and overview tables."""
    sev_rank = {"확정오류": 0, "검토필요": 1, "참고알림": 2}
    groups: "OrderedDict[str, Dict[str, Any]]" = OrderedDict()
    for it in issues:
        gkey, glabel = _extract_cause_signature(it)
        if gkey not in groups:
            groups[gkey] = {
                "group_key": gkey,
                "label": glabel,
                "category": it.category,
                "domain": get_issue_domain(it.category, it.severity),
                "severity": it.severity,
                "count": 0,
                "files": [],
                "locations": [],
                "sample_instruction": it.instruction,
                "status_counts": {"검토중": 0, "수정요청": 0, "반영완료": 0, "제외": 0},
                "diff_sum": 0.0,
                "has_num_diff": False,
                "units": set(),
            }
        g = groups[gkey]
        g["count"] += 1
        if sev_rank.get(it.severity, 9) < sev_rank.get(g["severity"], 9):
            g["severity"] = it.severity
        if it.file_name and it.file_name not in g["files"]:
            g["files"].append(it.file_name)
        loc_txt = f"{it.sheet_or_drawing}!{it.location}" if it.sheet_or_drawing else str(it.location)
        if len(g["locations"]) < 5 and loc_txt not in g["locations"]:
            g["locations"].append(loc_txt)
        st = it.status or "검토중"
        g["status_counts"][st] = g["status_counts"].get(st, 0) + 1
        if isinstance(it.diff_value, (int, float)) and not isinstance(it.diff_value, bool):
            g["diff_sum"] += float(it.diff_value)
            g["has_num_diff"] = True
            if it.unit:
                g["units"].add(it.unit)

    out = []
    for g in groups.values():
        g["units"] = sorted(g["units"])
        norm_units = {
            u.strip().lower().replace("㎥", "m3").replace("m³", "m3").replace("㎡", "m2").replace("m²", "m2").replace("tonf", "ton").replace("톤", "ton")
            for u in g["units"] if u.strip()
        }
        # Never sum incompatible physical units (e.g. m3 + ton + EA) into a single scalar
        if g["has_num_diff"] and len(norm_units) <= 1:
            g["diff_sum"] = round(g["diff_sum"], 3)
        else:
            g["diff_sum"] = ""
        out.append(g)
    out.sort(key=lambda x: (sev_rank.get(x["severity"], 9), -x["count"], x["label"]))
    return out


# ---------------------------------------------------------------------------
# 1. Export Scope Filtering
# ---------------------------------------------------------------------------

def filter_issues_by_scope(issues: List[AuditIssue], scope: str = "accepted") -> List[AuditIssue]:
    """Filter issues according to user-selected export scope."""
    sc = (scope or "accepted").strip().lower()
    if sc == "all":
        return list(issues)
    if sc == "requested_only":
        return [i for i in issues if i.status == "수정요청"]
    if sc == "open_only":
        return [i for i in issues if i.accepted and (i.status or "검토중") in ("검토중", "수정요청")]
    if sc == "diff_active":
        return [
            i for i in issues
            if i.accepted and isinstance(i.meta, dict) and i.meta.get("diff_status") in ("미반영", "값변경", "신규")
        ]
    # Default: "accepted"
    return [i for i in issues if i.accepted]


# ---------------------------------------------------------------------------
# 2. Re-review Diff Engine (Baseline vs Current Revision)
# ---------------------------------------------------------------------------

def _issue_exact_sig(d: Dict[str, Any]) -> Tuple[str, str, str, str]:
    return (
        normalize_filename_for_match(d.get("file_name", "")),
        normalize_text_key(d.get("sheet_or_drawing", "")),
        normalize_text_key(d.get("location", "")),
        str(d.get("category", "")).strip(),
    )


def _issue_fuzzy_sig(d: Dict[str, Any]) -> Tuple[str, str, str, str]:
    return (
        normalize_filename_for_match(d.get("file_name", "")),
        normalize_text_key(d.get("sheet_or_drawing", "")),
        str(d.get("category", "")).strip(),
        normalize_text_key(d.get("item_name", "")),
    )


def _norm_val_str(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.4f}".rstrip("0").rstrip(".")
    return str(v).strip()


def compare_reports(
    current: ReviewReport,
    baseline_dict: Dict[str, Any],
    inherit_decisions: bool = True,
) -> Dict[str, Any]:
    """
    Compare current ReviewReport against a baseline report dict (from SQLite history or .qto.json).
    Performs 2-stage matching (exact normalized file/sheet/loc/category, then row-shift tolerant item match).
    Mutates `current.issues[i].meta` with diff_status/prev info and optionally inherits teammate
    decisions (assignee, comment, and '제외' status for previously dismissed false positives).
    """
    base_issues: List[Dict[str, Any]] = list(baseline_dict.get("issues") or [])
    base_used: Dict[int, bool] = {}

    # Build lookup queues for baseline issues
    exact_map: Dict[Tuple[str, str, str, str], List[int]] = {}
    fuzzy_map: Dict[Tuple[str, str, str, str], List[int]] = {}
    for idx, b in enumerate(base_issues):
        ek = _issue_exact_sig(b)
        exact_map.setdefault(ek, []).append(idx)
        fk = _issue_fuzzy_sig(b)
        if fk[3]:  # only index fuzzy key if item_name is non-empty
            fuzzy_map.setdefault(fk, []).append(idx)

    counts = {"해결됨": 0, "미반영": 0, "값변경": 0, "제외승계": 0, "신규": 0}
    inherited_excl = 0
    inherited_notes = 0

    # Stage 1: Exact normalized match first
    matched_curr: Dict[int, int] = {}
    for c_idx, it in enumerate(current.issues):
        cd = it.to_dict()
        ek = _issue_exact_sig(cd)
        cands = [bi for bi in exact_map.get(ek, []) if not base_used.get(bi)]
        if cands:
            bi = cands[0]
            base_used[bi] = True
            matched_curr[c_idx] = bi

    # Stage 2: Row-shift tolerant fuzzy match for remaining issues
    for c_idx, it in enumerate(current.issues):
        if c_idx in matched_curr:
            continue
        cd = it.to_dict()
        fk = _issue_fuzzy_sig(cd)
        if not fk[3]:
            continue
        cands = [bi for bi in fuzzy_map.get(fk, []) if not base_used.get(bi)]
        if cands:
            bi = cands[0]
            base_used[bi] = True
            matched_curr[c_idx] = bi

    # Annotate current issues
    for c_idx, it in enumerate(current.issues):
        if not isinstance(it.meta, dict):
            it.meta = {}
        if c_idx in matched_curr:
            b = base_issues[matched_curr[c_idx]]
            b_status = str(b.get("status") or "검토중")
            b_val = _norm_val_str(b.get("current_value"))
            c_val = _norm_val_str(it.current_value)
            if b_status == "제외":
                d_stat = "제외승계"
            elif b_val and c_val and b_val != c_val:
                d_stat = "값변경"
            else:
                d_stat = "미반영"

            it.meta["diff_status"] = d_stat
            it.meta["prev_status"] = b_status
            it.meta["prev_value"] = b.get("current_value", "")
            it.meta["prev_location"] = b.get("location", "")
            counts[d_stat] += 1

            if inherit_decisions:
                if b_status == "제외" and (it.status or "검토중") == "검토중":
                    it.status = "제외"
                    it.accepted = False
                    inherited_excl += 1
                if b.get("assignee") and not it.assignee:
                    it.assignee = str(b["assignee"])
                b_cmt = str(b.get("comment") or "").strip()
                if b_cmt and b_cmt not in (it.comment or ""):
                    tag = f"[1차메모] {b_cmt}" if not b_cmt.startswith("[1차메모]") else b_cmt
                    it.comment = f"{it.comment}\n{tag}".strip() if it.comment else tag
                    inherited_notes += 1
        else:
            it.meta["diff_status"] = "신규"
            it.meta.pop("prev_status", None)
            it.meta.pop("prev_value", None)
            counts["신규"] += 1

    # Unmatched baseline issues -> Resolved (skip previously dismissed '제외' items!)
    resolved_issues: List[Dict[str, Any]] = []
    base_requested_total = 0
    base_requested_resolved = 0
    for bi, b in enumerate(base_issues):
        b_status = str(b.get("status") or "검토중")
        is_req = b_status == "수정요청"
        if is_req:
            base_requested_total += 1
        if not base_used.get(bi):
            if b_status == "제외":
                continue
            counts["해결됨"] += 1
            if is_req:
                base_requested_resolved += 1
            resolved_issues.append({
                "issue_id": b.get("issue_id", ""),
                "severity": b.get("severity", ""),
                "source": b.get("source", ""),
                "category": b.get("category", ""),
                "file_name": b.get("file_name", ""),
                "sheet_or_drawing": b.get("sheet_or_drawing", ""),
                "location": b.get("location", ""),
                "item_name": b.get("item_name", ""),
                "current_value": b.get("current_value", ""),
                "expected_value": b.get("expected_value", ""),
                "unit": b.get("unit", ""),
                "prev_status": b_status,
                "assignee": b.get("assignee", ""),
                "comment": b.get("comment", ""),
            })

    # Quantity totals comparison (supports current QuantityAnalyzer keys + legacy 'earthwork_m3')
    qty_deltas: List[Dict[str, Any]] = []
    b_tots = (baseline_dict.get("quantity_analysis") or {}).get("totals") or {}
    c_tots = (current.quantity_analysis or {}).get("totals") or {}
    qty_specs = [
        ("concrete_m3", None, "콘크리트", "㎥"),
        ("rebar_ton", None, "철근", "ton"),
        ("formwork_m2", None, "거푸집", "㎡"),
        ("excavation_m3", "earthwork_m3", "토공(터파기)", "㎥"),
        ("backfill_m3", None, "되메우기", "㎥"),
        ("spoil_m3", None, "잔토처리", "㎥"),
        ("steel_ton", None, "강재", "ton"),
    ]
    for key, legacy_key, label, unit in qty_specs:
        bv_raw = b_tots.get(key)
        if bv_raw is None and legacy_key:
            bv_raw = b_tots.get(legacy_key)
        cv_raw = c_tots.get(key)
        if cv_raw is None and legacy_key:
            cv_raw = c_tots.get(legacy_key)
        bv = float(bv_raw or 0.0)
        cv = float(cv_raw or 0.0)
        if bv > 0 or cv > 0:
            delta = round(cv - bv, 2)
            pct = round((delta / bv) * 100.0, 1) if bv > 0 else None
            qty_deltas.append({
                "key": key,
                "label": label,
                "unit": unit,
                "before": round(bv, 2),
                "after": round(cv, 2),
                "delta": delta,
                "pct": pct,
            })

    base_active_total = sum(1 for b in base_issues if str(b.get("status") or "검토중") != "제외")
    resolved_rate = round((counts["해결됨"] / max(1, base_active_total)) * 100.0, 1) if base_active_total > 0 else 0.0
    req_resolved_rate = (
        round((base_requested_resolved / base_requested_total) * 100.0, 1)
        if base_requested_total > 0 else None
    )

    summary = {
        "baseline_project": baseline_dict.get("project_name", "이전 검토"),
        "baseline_run_id": (baseline_dict.get("stats") or {}).get("run_id"),
        "baseline_issue_count": len(base_issues),
        "baseline_active_count": base_active_total,
        "current_issue_count": len(current.issues),
        "counts": counts,
        "resolved_rate_pct": resolved_rate,
        "requested_total": base_requested_total,
        "requested_resolved": base_requested_resolved,
        "requested_resolved_rate_pct": req_resolved_rate,
        "inherited_excluded": inherited_excl,
        "inherited_notes": inherited_notes,
        "resolved_issues": resolved_issues,
        "quantity_deltas": qty_deltas,
        "compared_at": time.strftime("%Y-%m-%d %H:%M"),
    }
    if isinstance(current.stats, dict):
        saved_diff = dict(summary)
        saved_diff["resolved_issues"] = resolved_issues[:200]
        current.stats["diff_summary"] = saved_diff
    return summary


def clear_diff_from_report(current: ReviewReport) -> None:
    for it in current.issues:
        if isinstance(it.meta, dict):
            for k in ("diff_status", "prev_status", "prev_value", "prev_location"):
                it.meta.pop(k, None)
    if isinstance(current.stats, dict):
        current.stats.pop("diff_summary", None)


# ---------------------------------------------------------------------------
# 3. Persistent Project/Global Ignore Patterns (.qto_cache/ignore_patterns.json)
# ---------------------------------------------------------------------------

def _ignore_store_path(cache_root: str) -> str:
    return os.path.join(cache_root, "ignore_patterns.json")


def load_ignore_patterns(cache_root: str) -> List[Dict[str, Any]]:
    path = _ignore_store_path(cache_root)
    if not os.path.exists(path):
        return []
    with _IGNORE_LOCK:
        try:
            with open(path, "r", encoding="utf-8") as fp:
                data = json.load(fp)
                if isinstance(data, list):
                    return data
                if isinstance(data, dict) and isinstance(data.get("patterns"), list):
                    return data["patterns"]
        except Exception:
            pass
    return []


def _write_ignore_patterns_locked(cache_root: str, patterns: List[Dict[str, Any]]) -> None:
    os.makedirs(cache_root, exist_ok=True)
    path = _ignore_store_path(cache_root)
    tmp_path = f"{path}.tmp_{os.getpid()}_{threading.get_ident()}"
    with open(tmp_path, "w", encoding="utf-8") as fp:
        json.dump({"patterns": patterns}, fp, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def save_ignore_patterns(cache_root: str, patterns: List[Dict[str, Any]]) -> None:
    with _IGNORE_LOCK:
        _write_ignore_patterns_locked(cache_root, patterns)


def add_ignore_pattern(
    cache_root: str,
    issue_dict: Dict[str, Any],
    project_name: str = "",
    scope: str = "project",
    reason: str = "",
    created_by: str = "",
) -> Dict[str, Any]:
    """Save an ignore (false-positive) pattern derived from an issue so future reviews auto-dismiss it."""
    cat = str(issue_dict.get("category") or "").strip()
    if not cat:
        raise ValueError("예외 패턴을 등록할 오류 유형(category)이 비어 있습니다.")
    proj_key = "" if scope == "global" else normalize_project_key(project_name)
    norm_file = normalize_filename_for_match(issue_dict.get("file_name", ""))
    norm_sheet = normalize_text_key(issue_dict.get("sheet_or_drawing", ""))
    norm_item = normalize_text_key(issue_dict.get("item_name", ""))
    disp_file = str(issue_dict.get("file_name") or "")
    disp_sheet = str(issue_dict.get("sheet_or_drawing") or "")
    # For global scope with a specific item name, match by (category + item) across projects
    if scope == "global" and norm_item:
        norm_file = ""
        norm_sheet = ""
        disp_file = ""
        disp_sheet = ""
    if not (norm_item or norm_file or norm_sheet):
        raise ValueError("예외 패턴 식별 조건(항목명·파일·시트)이 부족해 등록할 수 없습니다.")

    with _IGNORE_LOCK:
        path = _ignore_store_path(cache_root)
        patterns: List[Dict[str, Any]] = []
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, list):
                        patterns = data
                    elif isinstance(data, dict) and isinstance(data.get("patterns"), list):
                        patterns = data["patterns"]
            except Exception:
                patterns = []

        # Deduplicate existing identical rule
        for p in patterns:
            if (
                p.get("project_key", "") == proj_key
                and p.get("category", "") == cat
                and p.get("norm_file", "") == norm_file
                and p.get("norm_sheet", "") == norm_sheet
                and p.get("norm_item", "") == norm_item
            ):
                if reason:
                    p["reason"] = reason
                _write_ignore_patterns_locked(cache_root, patterns)
                return p

        rule = {
            "id": f"IGN-{uuid.uuid4().hex[:8].upper()}",
            "scope": "global" if scope == "global" else "project",
            "project_name": "" if scope == "global" else (project_name or ""),
            "project_key": proj_key,
            "category": cat,
            "file_name": disp_file,
            "norm_file": norm_file,
            "sheet_or_drawing": disp_sheet,
            "norm_sheet": norm_sheet,
            "item_name": str(issue_dict.get("item_name") or ""),
            "norm_item": norm_item,
            "reason": reason.strip() or "사용자 반복 예외 등록",
            "created_by": created_by.strip(),
            "created_at": time.strftime("%Y-%m-%d %H:%M"),
        }
        patterns.insert(0, rule)
        _write_ignore_patterns_locked(cache_root, patterns)
        return rule


def delete_ignore_pattern(cache_root: str, pattern_id: str) -> bool:
    with _IGNORE_LOCK:
        path = _ignore_store_path(cache_root)
        patterns: List[Dict[str, Any]] = []
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, list):
                        patterns = data
                    elif isinstance(data, dict) and isinstance(data.get("patterns"), list):
                        patterns = data["patterns"]
            except Exception:
                return False
        new_list = [p for p in patterns if p.get("id") != pattern_id]
        if len(new_list) == len(patterns):
            return False
        _write_ignore_patterns_locked(cache_root, new_list)
        return True


def match_ignore_pattern(issue: Any, pat: Dict[str, Any], project_name: str = "") -> bool:
    """Return True if an issue matches a saved ignore pattern (rejects empty wildcard patterns)."""
    if not isinstance(pat, dict) or not pat.get("category"):
        return False
    if not (pat.get("norm_item") or pat.get("norm_file") or pat.get("norm_sheet")):
        return False
    if pat.get("scope") == "project" and not pat.get("project_key"):
        return False
    d = issue.to_dict() if isinstance(issue, AuditIssue) else dict(issue)
    if str(d.get("category") or "").strip() != pat["category"]:
        return False
    if pat.get("project_key"):
        if normalize_project_key(project_name) != pat["project_key"]:
            return False
    if pat.get("norm_file"):
        if normalize_filename_for_match(d.get("file_name", "")) != pat["norm_file"]:
            return False
    if pat.get("norm_sheet"):
        if normalize_text_key(d.get("sheet_or_drawing", "")) != pat["norm_sheet"]:
            return False
    if pat.get("norm_item"):
        if normalize_text_key(d.get("item_name", "")) != pat["norm_item"]:
            return False
    return True


def apply_ignore_patterns_to_report(report: ReviewReport, cache_root: str) -> int:
    """Apply saved ignore rules to a ReviewReport, auto-marking matched issues as '제외'."""
    patterns = load_ignore_patterns(cache_root)
    if not patterns:
        return 0
    matched_cnt = 0
    for it in report.issues:
        for pat in patterns:
            if match_ignore_pattern(it, pat, report.project_name):
                it.status = "제외"
                it.accepted = False
                if not isinstance(it.meta, dict):
                    it.meta = {}
                it.meta["auto_ignored"] = True
                it.meta["ignore_pattern_id"] = pat.get("id", "")
                tag = f"[자동제외] {pat.get('reason') or '저장된 예외 패턴'}"
                if tag not in (it.comment or ""):
                    it.comment = f"{it.comment}\n{tag}".strip() if it.comment else tag
                matched_cnt += 1
                break
    if isinstance(report.stats, dict):
        report.stats["auto_ignored_count"] = matched_cnt
    return matched_cnt
