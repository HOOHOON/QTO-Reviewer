import json
import os
import re
from collections import defaultdict
from typing import Any, Dict, List

from .models import AuditIssue, RebarRowSummary


def load_rule_pack(pack_id: str) -> Dict[str, Any]:
    path = os.path.join(os.path.dirname(__file__), "rules", f"{pack_id}.json")
    if not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8") as fp:
        return json.load(fp)


BUILTIN_PACK_IDS = {"common_ks", "pack_power_tunnel", "pack_bridge"}


def list_available_rule_packs() -> List[Dict[str, Any]]:
    rdir = os.path.join(os.path.dirname(__file__), "rules")
    packs: List[Dict[str, Any]] = []
    for fn in sorted(os.listdir(rdir)):
        if fn.endswith(".json"):
            with open(os.path.join(rdir, fn), "r", encoding="utf-8") as fp:
                d = json.load(fp)
            pid = d.get("pack_id", fn[:-5])
            checks = [
                {
                    "triggers": c.get("trigger_keywords", []),
                    "expected": c.get("expected_keywords", []),
                    "message": c.get("message", ""),
                }
                for c in d.get("companion_checks", [])
            ]
            packs.append({
                "pack_id": pid,
                "pack_name": d.get("pack_name", fn[:-5]),
                "is_custom": bool(d.get("is_custom")) or (pid not in BUILTIN_PACK_IDS),
                "checks": checks,
            })
    return packs


class CrossAuditor:
    """
    Universal CAD<->Excel and Domain Rule-Pack Auditor (power tunnel, bridge, etc.).
    Zero hardcoded filenames or cell coordinates.
    """

    def __init__(self, rule_pack_ids: List[str]):
        self.rule_pack_ids = rule_pack_ids
        self.packs = [load_rule_pack(pid) for pid in rule_pack_ids]
        self.common = load_rule_pack("common_ks")
        self._seq = 0

    def _next_id(self) -> str:
        self._seq += 1
        return f"CR-{self._seq:04d}"

    def audit(
        self,
        excel_meta: Dict[str, Any],
        cad_tables: List[RebarRowSummary],
    ) -> List[AuditIssue]:
        issues: List[AuditIssue] = []

        # ------------------------------------------------------------------
        # 1. Universal CAD <-> Excel Rebar Copy-Paste Unit-Weight Detector (with Cascading Grouping!)
        #    If an Excel rebar NET cell equals the CAD/KS unit weight (e.g., 3.980 or 1.560)
        #    while the matching CAD table for that diameter has cad_unit_weight == excel_val
        #    and cad_weight != excel_val -> group cascading downstream cells under the root cell!
        # ------------------------------------------------------------------
        ks_uw_vals = set(self.common.get("ks_rebar_unit_weight_kg_per_m", {}).values())
        cad_rebar = [t for t in cad_tables if t.material_type == "REBAR" and t.cad_weight is not None]

        # Collect raw hits grouped by (cad_file, spec, cad_unit_weight) to de-noise cascading chains
        cad_copy_groups: Dict[Any, List[Any]] = defaultdict(list)
        for ex in excel_meta.get("rebar_totals", []):
            dia = ex["dia"]
            for col_l, val in ex["values"]:
                if not any(abs(val - uw) < 1e-4 for uw in ks_uw_vals):
                    continue
                matching_cad = [
                    ct for ct in cad_rebar
                    if ct.spec == dia
                    and ct.cad_unit_weight is not None
                    and abs(ct.cad_unit_weight - val) < 1e-3
                    and abs(ct.cad_weight - val) > 0.05
                ]
                if matching_cad:
                    ct = matching_cad[0]
                    cad_copy_groups[(ct.drawing_file, ct.spec, ct.cad_unit_weight)].append((ex, col_l, val, ct))

        for (_, _, _), hits in cad_copy_groups.items():
            # Prefer non-summary detail sheet as primary root cell (summary sheets usually link from detail sheets)
            hits.sort(key=lambda h: (1 if any(k in h[0]["sheet"] for k in ("집계", "총괄", "총집")) else 0, h[0]["file"], h[0]["sheet"], h[0]["row"]))
            ex0, col0, val0, ct0 = hits[0]
            exp_w = ct0.ks_expected_weight if ct0.ks_expected_weight is not None else ct0.cad_weight
            extra_refs = [f"{e['file']}[{e['sheet']}!{cl}{e['row']}]" for e, cl, _, _ in hits[1:]]
            extra_note = f" (연쇄 영향 셀 {len(extra_refs)}곳: {', '.join(extra_refs[:4])}{' 등' if len(extra_refs) > 4 else ''})" if extra_refs else ""
            issues.append(AuditIssue(
                issue_id=self._next_id(),
                severity="확정오류", source="CAD-EXCEL", category="CAD→엑셀이기오류",
                file_name=ex0["file"], file_path="",
                sheet_or_drawing=ex0["sheet"], location=f"{col0}{ex0['row']}",
                item_name=f"{ex0['label'] or ct0.spec} ({ct0.drawing_title})",
                current_value=val0, expected_value=exp_w,
                diff_value=round(exp_w - val0, 3), unit="ton",
                formula_or_expr=f"도면({ct0.drawing_file}) 단위중량={ct0.cad_unit_weight}, 총중량={ct0.cad_weight}, KS적정={exp_w}",
                detail=f"엑셀 철근 중량({val0}t)이 도면({ct0.drawing_file})의 총중량({ct0.cad_weight}t, KS적정 {exp_w}t)이 아니라 '단위중량({ct0.cad_unit_weight} kg/m)' 숫자와 일치함(옆 칸 오기입).{extra_note}",
                instruction=f"도면({ct0.drawing_file}) 철근재료표 확인 후 원천 셀({ex0['sheet']}!{col0}{ex0['row']}) 수량을 적정 총중량({exp_w}t)으로 정정하면 연쇄 집계 셀도 함께 보정됨.",
                rule_ref="CAD 재료표 ↔ 엑셀 이기 대조",
            ))

        # ------------------------------------------------------------------
        # 1B. Cross-File Strata Depth Consistency Check (토사/풍화암/연암/경암 심도 교차검증)
        # ------------------------------------------------------------------
        strata_by_key: Dict[Any, List[Dict[str, Any]]] = defaultdict(list)
        for st in excel_meta.get("strata_depths", []):
            strata_by_key[(st["struct_tag"], st["stratum"])].append(st)

        for (stag, sname_st), recs in strata_by_key.items():
            # Require at least 2 distinct workbooks reporting the same structure + stratum
            by_file: Dict[str, List[float]] = defaultdict(list)
            for r in recs:
                by_file[r["file"]].append(r["depth_m"])
            if len(by_file) < 2:
                continue
            file_avgs = [(fn, round(sum(vs) / len(vs), 3)) for fn, vs in sorted(by_file.items())]
            vals = [v for _, v in file_avgs]
            if max(vals) - min(vals) > 0.35:
                comp_str = " vs ".join(f"{fn}:{v}m" for fn, v in file_avgs[:4])
                issues.append(AuditIssue(
                    issue_id=self._next_id(),
                    severity="검토필요", source="CROSS-FILE", category="지층심도불일치",
                    file_name=file_avgs[0][0], file_path="",
                    sheet_or_drawing=f"구조물 {stag}", location=sname_st,
                    item_name=f"{stag} {sname_st} 층후(심도) 파일간 불일치",
                    current_value=f"{min(vals)}~{max(vals)}m", expected_value="지반조사서 일치화",
                    diff_value=round(max(vals) - min(vals), 3), unit="m",
                    formula_or_expr=comp_str,
                    detail=f"동일 구조물({stag})의 '{sname_st}' 심도/층후가 공종별 산출서 파일 간 최대 {round(max(vals)-min(vals),3)}m 차이남 ({comp_str}).",
                    instruction=f"지반조사보고서 주상도 기준으로 {stag} {sname_st} 층후를 각 공종 산출서에 동일하게 통일할 것.",
                    rule_ref="공종간 지층심도(지반조건) 일관성 검증",
                ))

        # ------------------------------------------------------------------
        # 2. Detect Major CAD Rebar Group Missing/Zero in Excel (e.g. #4 RC 360t in CAD vs PC 0t in Excel)
        # ------------------------------------------------------------------
        # Group CAD rebar sums by structure tag like '#1', '#2', '#4', 'A1', 'P1'
        tag_re = re.compile(r"(#\d+|A\d+|P\d+)")
        cad_by_tag: Dict[str, float] = defaultdict(float)
        cad_files_by_tag: Dict[str, str] = {}
        for ct in cad_rebar:
            m = tag_re.search(ct.drawing_title)
            if m:
                tag = m.group(1)
                cad_by_tag[tag] += ct.cad_weight or 0.0
                cad_files_by_tag[tag] = ct.drawing_file

        # Compare against Excel rebar totals mentioning the same tag (if CAD has >100t but Excel has 0 for that tag in structural sheet)
        excel_rebar_by_tag: Dict[str, float] = defaultdict(float)
        excel_seen_tags = set()
        for ex in excel_meta.get("rebar_totals", []):
            txt = f"{ex['sheet']} {ex['label']}"
            for m in tag_re.finditer(txt):
                excel_seen_tags.add(m.group(1))
                for _, v in ex["values"]:
                    excel_rebar_by_tag[m.group(1)] = max(excel_rebar_by_tag[m.group(1)], v)

        # Check if any large CAD rebar group (>100t) has PC/0 mismatch
        all_sheet_text = " ".join(tb for _, _, tb in excel_meta.get("sheet_texts", []))
        for tag, cad_tot in cad_by_tag.items():
            if cad_tot >= 100.0:
                # If Excel has a PC sheet/item for this tag (e.g. '#4-PC' or 'PC 수직구') while CAD has massive RC rebar
                if re.search(rf"{re.escape(tag)}\s*[-_]?\s*PC|PC\s*수직구", all_sheet_text, re.I):
                    issues.append(AuditIssue(
                        issue_id=self._next_id(),
                        severity="확정오류", source="CAD-EXCEL", category="도면↔수량공법불일치",
                        file_name=cad_files_by_tag[tag], file_path="",
                        sheet_or_drawing=f"구조물 {tag}", location=f"도면 철근 합계 {round(cad_tot,1)}t",
                        item_name=f"구조물 {tag} 공법 (RC 도면 vs PC 수량)",
                        current_value=f"도면 RC {round(cad_tot,3)}t", expected_value="도면-수량 공법 일치화",
                        diff_value=round(-cad_tot, 3), unit="ton",
                        formula_or_expr=f"CAD({cad_files_by_tag[tag]}) {tag} 철근합계={round(cad_tot,3)}t",
                        detail=f"CAD 도면({cad_files_by_tag[tag]})에는 {tag}가 현장타설 RC 철근({round(cad_tot,3)}t)으로 작성되어 있으나, 수량산출서에는 PC 공법으로 변경 반영됨.",
                        instruction=f"{tag} 최종 확정 공법 확인 후 PC 공법이면 도면 교체, RC 공법이면 수량산출서를 RC로 일치시킬 것.",
                        rule_ref="도면-수량산출서 버전 및 공법 정합성",
                    ))

        # ------------------------------------------------------------------
        # 3. Domain Rule-Pack Companion Item Checks (Power Tunnel / Bridge)
        # ------------------------------------------------------------------
        full_blob = all_sheet_text.upper()
        for pack in self.packs:
            if not pack:
                continue
            pname = pack.get("pack_name", "")
            for comp in pack.get("companion_checks", []):
                triggers = [t.upper() for t in comp.get("trigger_keywords", [])]
                expected = [e.upper() for e in comp.get("expected_keywords", [])]
                if any(t in full_blob for t in triggers):
                    missing = [e for e in expected if e not in full_blob]
                    if len(missing) == len(expected):  # Only flag if ALL companion items are completely absent
                        issues.append(AuditIssue(
                            issue_id=self._next_id(),
                            severity="참고알림", source="RULE-PACK", category="연계공종누락확인",
                            file_name=pname, file_path="",
                            sheet_or_drawing="프로젝트 전체", location="-",
                            item_name=f"{comp['trigger_keywords'][0]} 연계항목",
                            current_value="미발견", expected_value=", ".join(comp["expected_keywords"][:3]),
                            diff_value="", unit="", formula_or_expr="",
                            detail=comp["message"],
                            instruction=f"수량산출서에 {', '.join(comp['expected_keywords'])} 항목이 누락되지 않았는지 확인할 것.",
                            rule_ref=pname,
                        ))

        return issues
