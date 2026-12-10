"""
Standards PDF Rule Extractor & Custom Rule Pack Manager.
Deterministically mines quantitative engineering specifications (concrete strength, cover depth,
rebar surcharge, shotcrete thickness, waterproofing, standard market unit specs) WITH exact
PDF filename & page citations using PyMuPDF (fitz), and lets teams save/manage JSON Rule Packs.
"""
import glob
import json
import os
import re
from typing import Any, Dict, List, Optional

RULES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rules")

RULE_PROBES = [
    ("concrete_strength", "콘크리트 설계기준강도", re.compile(r"(?:fck|설계기준강도)[^\n]{0,25}?(21|24|27|30|35|40)\s*MPa", re.I)),
    ("cover_depth", "철근 최소 피복두께", re.compile(r"피복두께[^\n]{0,30}?(\d{2,3})\s*mm")),
    ("rebar_surcharge", "철근 할증률 기준", re.compile(r"철근[^\n]{0,25}?할증[^\n]{0,15}?(\d(?:\.\d)?)\s*%")),
    ("shotcrete_spec", "숏크리트 두께·강도 기준", re.compile(r"(?:숏크리트|Shotcrete)[^\n]{0,35}?(\d{2,3})\s*mm", re.I)),
    ("waterproof_spec", "방수시트·지수재 기준", re.compile(r"(?:방수시트|방수재|지수판|수팽창)[^\n]{0,40}")),
    ("rebar_work_grade", "철근가공조립 복잡도 등급", re.compile(r"(?:매우\s*복잡|복잡|보통|간단)[^\n]{0,35}?(?:철근|톤|ton)")),
    ("market_unit_conc", "표준시장단가 콘크리트·철근·거푸집", re.compile(r"(?:철근가공|합판거푸집|레미콘|콘크리트\s*타설)[^\n]{0,45}")),
]


def scan_standards_pdfs(pdf_paths: List[str], max_hits_per_probe: int = 8) -> List[Dict[str, Any]]:
    """
    Scan engineering standard PDFs and extract verifiable page-cited rule snippets.
    """
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return []

    findings: Dict[str, List[Dict[str, Any]]] = {key: [] for key, _, _ in RULE_PROBES}

    for ppath in pdf_paths:
        if not os.path.exists(ppath):
            continue
        fname = os.path.basename(ppath)
        try:
            doc = fitz.open(ppath)
        except Exception:
            continue
        try:
            for pno in range(len(doc)):
                if all(len(v) >= max_hits_per_probe for v in findings.values()):
                    break
                text = doc[pno].get_text("text") or ""
                if not text.strip():
                    continue
                for key, label, pat in RULE_PROBES:
                    if len(findings[key]) >= max_hits_per_probe:
                        continue
                    m = pat.search(text)
                    if m:
                        snippet = re.sub(r"\s+", " ", m.group(0)).strip()[:110]
                        # Avoid near-duplicate snippets from same file
                        if not any(h["snippet"][:40] == snippet[:40] for h in findings[key]):
                            findings[key].append({
                                "rule_key": key,
                                "label": label,
                                "pdf_file": fname,
                                "page": pno + 1,
                                "citation": f"{fname} p.{pno + 1}",
                                "snippet": snippet,
                            })
        finally:
            doc.close()

    flat: List[Dict[str, Any]] = []
    for key, _, _ in RULE_PROBES:
        flat.extend(findings[key])
    return flat


def enrich_power_tunnel_pack_from_workspace(workspace_dir: str) -> Dict[str, Any]:
    """
    Scan workspace reference PDFs (편람 + 표준시장단가) and attach verified page citations
    to rules/pack_power_tunnel.json without erasing manually curated checks.
    """
    esc_dir = glob.escape(workspace_dir)
    pdf_paths = sorted(
        glob.glob(os.path.join(esc_dir, "*전력구*편람*.pdf"))
        + glob.glob(os.path.join(esc_dir, "*표준시장단가*.pdf"))
    )
    citations = scan_standards_pdfs(pdf_paths, max_hits_per_probe=6)

    pack_path = os.path.join(RULES_DIR, "pack_power_tunnel.json")
    with open(pack_path, "r", encoding="utf-8") as fp:
        pack = json.load(fp)

    pack["verified_pdf_citations"] = citations
    # Ensure rich domain companion checks with citations
    existing_msgs = {c.get("message", "") for c in pack.get("companion_checks", [])}
    extra_checks = [
        {
            "trigger_keywords": ["지하연속벽", "SLURRY WALL", "슬러리월"],
            "expected_keywords": ["안정액", "벤토나이트", "가이드월", "GUIDE WALL", "트레미", "슬라임"],
            "message": "지하연속벽 공종 반영 시 가이드월·안정액(벤토나이트)·슬라임처리·콘크리트 할증 연계 확인",
            "source_ref": next((c["citation"] for c in citations if c["rule_key"] == "concrete_strength"), "전력구 설계·시공 편람"),
        },
        {
            "trigger_keywords": ["PC전력구", "프리캐스트", "PC 세그먼트", "PC세그먼트"],
            "expected_keywords": ["가스켓", "지수가스켓", "긴장", "PS강봉", "강연선", "접합", "몰탈", "모르타르"],
            "message": "PC 전력구/세그먼트 공종 반영 시 지수가스켓·접합부 충전모르타르·긴장재 연계 수량 확인",
            "source_ref": next((c["citation"] for c in citations if c["rule_key"] == "waterproof_spec"), "전력구 설계·시공 편람"),
        },
    ]
    for chk in extra_checks:
        if chk["message"] not in existing_msgs:
            pack.setdefault("companion_checks", []).append(chk)

    with open(pack_path, "w", encoding="utf-8") as fp:
        json.dump(pack, fp, ensure_ascii=False, indent=2)
    return pack


BUILTIN_PACK_IDS = {"common_ks", "pack_power_tunnel", "pack_bridge"}


def _validate_and_sanitize_pack(pack_data: Dict[str, Any]) -> Dict[str, Any]:
    if not isinstance(pack_data, dict):
        raise ValueError("룰팩 데이터 형식이 올바르지 않습니다.")
    pack_name = str(pack_data.get("pack_name") or "").strip()
    if not pack_name:
        raise ValueError("기준 이름(pack_name)을 입력해 주세요.")
    raw_checks = pack_data.get("companion_checks", [])
    if not isinstance(raw_checks, list):
        raise ValueError("companion_checks는 리스트 형식이어야 합니다.")
    clean_checks: List[Dict[str, Any]] = []
    for chk in raw_checks:
        if not isinstance(chk, dict):
            raise ValueError("각 체크 항목은 객체 형식이어야 합니다.")
        triggers = [str(x).strip() for x in (chk.get("trigger_keywords") or []) if str(x).strip()]
        expected = [str(x).strip() for x in (chk.get("expected_keywords") or []) if str(x).strip()]
        if not triggers or not expected:
            raise ValueError("각 체크 항목에 기준 공종 키워드와 필수 연계 키워드를 1개 이상 입력해 주세요.")
        msg = str(chk.get("message") or "").strip() or f"{triggers[0]} 공종 반영 시 {', '.join(expected[:3])} 연계 수량 확인"
        entry: Dict[str, Any] = {
            "trigger_keywords": triggers,
            "expected_keywords": expected,
            "message": msg,
        }
        if chk.get("source_ref"):
            entry["source_ref"] = str(chk["source_ref"]).strip()
        clean_checks.append(entry)
    data = dict(pack_data)
    data["pack_name"] = pack_name
    data["companion_checks"] = clean_checks
    return data


def save_custom_rule_pack(pack_id: str, pack_data: Dict[str, Any]) -> str:
    """
    Save a user/team-defined check rule pack safely under qto_reviewer/rules/.
    Users do NOT need to enter an English ID: if pack_id is empty or Korean-only,
    a clean unique ID (pack_custom_<hex>) is generated automatically.
    """
    import uuid

    data = _validate_and_sanitize_pack(pack_data)

    raw_id = (pack_id or "").strip()
    safe_id = re.sub(r"[^a-zA-Z0-9_\-]", "", raw_id)
    if not safe_id:
        safe_id = f"pack_custom_{uuid.uuid4().hex[:8]}"
    elif not safe_id.lower().startswith("pack_"):
        safe_id = "pack_" + safe_id
    # Case-insensitive check prevents overwriting built-in packs on Windows NTFS
    if safe_id.lower() in BUILTIN_PACK_IDS:
        safe_id = f"{safe_id.lower()}_custom_{uuid.uuid4().hex[:4]}"

    data["pack_id"] = safe_id
    data["is_custom"] = True
    os.makedirs(RULES_DIR, exist_ok=True)
    out_path = os.path.join(RULES_DIR, f"{safe_id}.json")
    with open(out_path, "w", encoding="utf-8") as fp:
        json.dump(data, fp, ensure_ascii=False, indent=2)
    return out_path


def delete_custom_rule_pack(pack_id: str) -> bool:
    """Delete a user-created custom rule pack. Built-in packs are protected (case-insensitive)."""
    safe_id = re.sub(r"[^a-zA-Z0-9_\-]", "", (pack_id or "").strip())
    if not safe_id or safe_id.lower() in BUILTIN_PACK_IDS:
        raise ValueError("기본 내장 기준은 삭제할 수 없습니다.")
    target = os.path.join(RULES_DIR, f"{safe_id}.json")
    if not os.path.isfile(target):
        raise FileNotFoundError("삭제할 맞춤 규칙을 찾을 수 없습니다.")
    os.remove(target)
    return True
