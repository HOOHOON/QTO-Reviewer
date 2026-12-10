from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional


@dataclass
class ScopeConfig:
    """Strict review scope rules: visible sheets, non-hidden/collapsed rows & cols, Print_Area."""
    exclude_hidden_sheets: bool = True
    exclude_hidden_rows: bool = True
    exclude_hidden_cols: bool = True
    restrict_to_print_area: bool = True
    exclude_non_print_sheets: bool = True
    non_print_sheet_keywords: List[str] = field(
        default_factory=lambda: ["간지", "표지", "목차", "출력 xxx", "출력xxx", "출력제외", "참고용"]
    )
    exclude_folder_keywords: List[str] = field(
        default_factory=lambda: ["00_보관", "보관", "백업", "backup", "이전", "old", "폐기"]
    )
    exclude_file_keywords: List[str] = field(
        default_factory=lambda: ["도면목차", "도곽번호", "목차", "표준화내역서", "표준화수량내역서", "~$"]
    )


@dataclass
class AuditIssue:
    """Standardized issue record across Excel, CAD, Cross-file, and Rule-pack checks."""
    issue_id: str
    severity: str          # "확정오류" | "검토필요" | "참고알림"
    source: str            # "EXCEL" | "CAD" | "CAD-EXCEL" | "CROSS-FILE" | "RULE-PACK" | "QUANTITY" | "BOQ" | "BOQ-QTO"
    category: str          # e.g., "숨김행·열합산", "규격/등급불일치", "CAD단위중량오기"
    file_name: str
    file_path: str
    sheet_or_drawing: str
    location: str          # e.g., "I186" or "H13 소계행"
    item_name: str
    current_value: Any
    expected_value: Any
    diff_value: Any
    unit: str
    formula_or_expr: str
    detail: str
    instruction: str
    rule_ref: str = ""
    accepted: bool = True  # For Human-in-the-Loop workbench approval
    meta: Dict[str, Any] = field(default_factory=dict)  # Optional CAD coords (dxf_path, cx, cy, half_w, row_y) or AI metadata
    status: str = "검토중"       # "검토중" | "수정요청" | "반영완료" | "제외"
    assignee: str = ""          # 검토/조치 담당자
    comment: str = ""           # 팀원 협의 메모
    updated_by: str = ""        # 마지막 수정자
    updated_at: str = ""        # 마지막 수정시각

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class RebarRowSummary:
    """Normalized subtotal row extracted from a CAD rebar or steel material table."""
    drawing_file: str
    drawing_path: str
    table_id: str
    drawing_title: str
    material_type: str     # "REBAR" | "STEEL"
    spec: str              # e.g., "H13", "H25", "LS-90x90x10", "H-300x305x15x15"
    total_length: Optional[float]
    cad_unit_weight: Optional[float]
    ks_unit_weight: Optional[float]
    cad_weight: Optional[float]      # ton (for rebar) or kgf/ton (for steel)
    ks_expected_weight: Optional[float]
    cad_add_weight: Optional[float]
    unit: str              # "ton" | "kgf"
    y_coord: float
    x_coord: float

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class ReviewReport:
    """Complete review result for a project folder."""
    project_dir: str
    project_name: str
    rule_packs: List[str]
    audited_excel_files: List[str] = field(default_factory=list)
    audited_cad_files: List[str] = field(default_factory=list)
    skipped_files: List[str] = field(default_factory=list)
    stats: Dict[str, Any] = field(default_factory=dict)
    issues: List[AuditIssue] = field(default_factory=list)
    cad_material_tables: List[RebarRowSummary] = field(default_factory=list)
    ratio_checks: List[Dict[str, Any]] = field(default_factory=list)
    quantity_analysis: Dict[str, Any] = field(default_factory=dict)
    review_mode: str = "qto_cad"  # "qto_cad" | "boq_qto"
    boq_analysis: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "project_dir": self.project_dir,
            "project_name": self.project_name,
            "rule_packs": self.rule_packs,
            "review_mode": self.review_mode,
            "audited_excel_files": self.audited_excel_files,
            "audited_cad_files": self.audited_cad_files,
            "skipped_files": self.skipped_files,
            "stats": self.stats,
            "issues": [i.to_dict() for i in self.issues],
            "cad_material_tables": [t.to_dict() for t in self.cad_material_tables],
            "ratio_checks": self.ratio_checks,
            "quantity_analysis": self.quantity_analysis,
            "boq_analysis": self.boq_analysis,
        }
