"""
Ultra-fast single-pass lxml .xlsx/.xlsm reader for QTO auditing.
Reads BOTH formulas and cached values, hidden/collapsed rows & cols,
sheet visibility, Print_Area, and external link targets in ONE pass (~30-60x faster than openpyxl).
Exposes an openpyxl-compatible read-only interface so ExcelAuditor works seamlessly.
"""
import os
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple
from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter

CELL_COORD_RE = re.compile(r"^([A-Z]+)(\d+)$")
_ARRAY_REF_RE = re.compile(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$")
_FORMULA_TOKEN_RE = re.compile(
    r'"(?:""|[^"])*"'
    r"|'(?:''|[^'])*'!"
    r"|(?:\[[^\]]+\])?[A-Za-z0-9가-힣_\.]+!"
    r"|(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])"
)


@dataclass
class _FastCell:
    value: Any


@dataclass
class _FastRowDim:
    hidden: bool = False
    outline_level: int = 0


@dataclass
class _FastColDim:
    min: Optional[int] = None
    max: Optional[int] = None
    hidden: bool = False
    outline_level: int = 0


@dataclass
class _FastFileLink:
    Target: str


@dataclass
class _FastExtLink:
    file_link: _FastFileLink


class FastWorksheet:
    def __init__(self, title: str, sheet_state: str, print_area: str):
        self.title = title
        self.sheet_state = sheet_state
        self.print_area = print_area
        self.row_dimensions: Dict[int, _FastRowDim] = {}
        self.column_dimensions: Dict[str, _FastColDim] = {}
        self._cells: Dict[Tuple[int, int], _FastCell] = {}
        self.max_row: int = 1
        self.max_column: int = 1

    def cell(self, row: int, column: int) -> _FastCell:
        return self._cells.get((row, column), _FastCell(None))


class FastWorkbook:
    def __init__(self, sheetnames: List[str], sheets: Dict[str, FastWorksheet], ext_links: List[_FastExtLink]):
        self.sheetnames = sheetnames
        self._sheets = sheets
        self._external_links = ext_links

    def __getitem__(self, name: str) -> FastWorksheet:
        return self._sheets[name]

    def close(self):
        pass


def _shift_formula(formula: str, d_row: int, d_col: int) -> str:
    if d_row == 0 and d_col == 0:
        return formula

    def _repl(m):
        col_s = m.group(2)
        if col_s is None:
            # Matched string literal or sheet name prefix — preserve verbatim
            return m.group(0)
        c_abs, r_abs, row_s = m.group(1), m.group(3), m.group(4)
        # Skip invalid cols > XFD (16384) or row 0
        try:
            c_idx = column_index_from_string(col_s)
            if c_idx > 16384:
                return m.group(0)
        except Exception:
            return m.group(0)
        r_idx = int(row_s)
        if r_idx < 1:
            return m.group(0)
        if not c_abs:
            c_idx = max(1, min(16384, c_idx + d_col))
        if not r_abs:
            r_idx = max(1, min(1048576, r_idx + d_row))
        return f"{c_abs}{get_column_letter(c_idx)}{r_abs}{r_idx}"

    return _FORMULA_TOKEN_RE.sub(_repl, formula)


def _extract_non_phonetic_text(parent) -> str:
    """Collect <t> text under <si>/<is>, excluding <rPh> phonetic guide runs."""
    parts: List[str] = []
    for child in parent:
        ctag = _strip_ns(child.tag)
        if ctag == "t":
            parts.append(child.text or "")
        elif ctag == "r":
            for sub in child:
                if _strip_ns(sub.tag) == "t":
                    parts.append(sub.text or "")
    return "".join(parts)


def _normalize_zip_target(base_dir: str, tgt: str) -> str:
    t = (tgt or "").replace("\\", "/").strip()
    if not t:
        return ""
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    return posixpath.normpath(posixpath.join(base_dir, t))


def _clear_elem_and_prev(elem) -> None:
    elem.clear()
    parent = elem.getparent()
    if parent is not None:
        while elem.getprevious() is not None:
            del parent[0]


def _strip_ns(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def load_fast_workbook_pair(xlsx_path: str) -> Tuple[FastWorkbook, FastWorkbook]:
    """
    Parse an .xlsx/.xlsm archive once with lxml and return (wb_formula, wb_value).
    """
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names_list = zf.namelist()
        lower_to_name: Dict[str, str] = {n.lower(): n for n in names_list}

        def _find_member(path: str) -> Optional[str]:
            if not path:
                return None
            return lower_to_name.get(path.replace("\\", "/").lstrip("/").lower())

        # 1. Workbook relationships (rId -> normalized target path, plus sharedStrings target)
        wb_rels: Dict[str, str] = {}
        ss_member: Optional[str] = None
        wb_rels_member = _find_member("xl/_rels/workbook.xml.rels")
        if wb_rels_member:
            root_rels = etree.fromstring(zf.read(wb_rels_member))
            for rel in root_rels:
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "")
                rtype = rel.attrib.get("Type", "")
                norm_tgt = _normalize_zip_target("xl", tgt)
                wb_rels[rid] = norm_tgt
                if rtype.endswith("/sharedStrings") and not ss_member:
                    ss_member = _find_member(norm_tgt)

        if not ss_member:
            ss_member = _find_member("xl/sharedStrings.xml")

        # 2. Shared strings (excluding <rPh> phonetic guide text)
        shared_strings: List[str] = []
        if ss_member:
            with zf.open(ss_member) as fp:
                for _, elem in etree.iterparse(fp, events=("end",), tag="{*}si"):
                    shared_strings.append(_extract_non_phonetic_text(elem))
                    _clear_elem_and_prev(elem)

        # 3. Workbook metadata: sheets, Print_Area, externalReferences
        wb_xml_member = _find_member("xl/workbook.xml")
        if not wb_xml_member:
            raise ValueError("Missing xl/workbook.xml")
        wb_root = etree.fromstring(zf.read(wb_xml_member))
        sheet_infos: List[Tuple[str, str, Optional[str]]] = []  # (name, state, actual_zip_member)
        for sh in wb_root.iter("{*}sheet"):
            sname = sh.attrib.get("name", "")
            state = sh.attrib.get("state", "visible")
            rid = ""
            for k, v in sh.attrib.items():
                if k.endswith("}id") or k == "id":
                    rid = v
                    break
            tgt = wb_rels.get(rid, "")
            sheet_infos.append((sname, state, _find_member(tgt)))

        # Print_Area defined names keyed by localSheetId
        print_areas_by_idx: Dict[int, str] = {}
        for dn in wb_root.iter("{*}definedName"):
            if dn.attrib.get("name") == "_xlnm.Print_Area" and "localSheetId" in dn.attrib:
                try:
                    lsid = int(dn.attrib["localSheetId"])
                    pa_txt = (dn.text or "").strip()
                    if pa_txt:
                        prev_pa = print_areas_by_idx.get(lsid, "")
                        print_areas_by_idx[lsid] = f"{prev_pa},{pa_txt}" if prev_pa else pa_txt
                except Exception:
                    pass

        # External links in exact order of <externalReferences>
        ext_links: List[_FastExtLink] = []
        for er in wb_root.iter("{*}externalReference"):
            rid = ""
            for k, v in er.attrib.items():
                if k.endswith("}id") or k == "id":
                    rid = v
                    break
            ext_xml = wb_rels.get(rid, "")
            ext_dir = posixpath.dirname(ext_xml) or "xl/externalLinks"
            ext_base = posixpath.basename(ext_xml)
            ext_rel_member = _find_member(f"{ext_dir}/_rels/{ext_base}.rels")
            target_str = ""
            if ext_rel_member:
                try:
                    eroot = etree.fromstring(zf.read(ext_rel_member))
                    for rnode in eroot:
                        t = rnode.attrib.get("Target", "")
                        if t:
                            target_str = t
                            break
                except Exception:
                    pass
            ext_links.append(_FastExtLink(file_link=_FastFileLink(Target=target_str)))

        # 4. Parse each worksheet in a single streaming pass!
        sheets_f: Dict[str, FastWorksheet] = {}
        sheets_v: Dict[str, FastWorksheet] = {}
        sheetnames: List[str] = []

        for s_idx, (sname, state, xml_member) in enumerate(sheet_infos):
            sheetnames.append(sname)
            pa = print_areas_by_idx.get(s_idx, "")
            ws_f = FastWorksheet(sname, state, pa)
            ws_v = FastWorksheet(sname, state, pa)

            if not xml_member:
                sheets_f[sname] = ws_f
                sheets_v[sname] = ws_v
                continue

            # Track shared formulas: si -> (master_r, master_c, master_formula_without_eq)
            shared_masters: Dict[str, Tuple[int, int, str]] = {}
            # Track CSE array formulas: (r1, c1, r2, c2, formula_with_eq)
            array_formulas: List[Tuple[int, int, int, int, str]] = []
            max_r = 1
            max_c = 1
            prev_r = 0

            with zf.open(xml_member) as fp:
                for _, elem in etree.iterparse(fp, events=("end",), tag=("{*}col", "{*}row")):
                    tag = _strip_ns(elem.tag)

                    if tag == "col":
                        if elem.attrib.get("hidden") in ("1", "true", "True"):
                            cmin = int(elem.attrib.get("min", "1"))
                            cmax = int(elem.attrib.get("max", str(cmin)))
                            ol = int(elem.attrib.get("outlineLevel", "0"))
                            key = get_column_letter(cmin)
                            dim = _FastColDim(min=cmin, max=cmax, hidden=True, outline_level=ol)
                            ws_f.column_dimensions[key] = dim
                            ws_v.column_dimensions[key] = dim
                        _clear_elem_and_prev(elem)

                    elif tag == "row":
                        r_str = elem.attrib.get("r")
                        if r_str:
                            r_num = int(r_str)
                        else:
                            r_num = prev_r + 1
                        prev_r = r_num
                        if r_num > max_r:
                            max_r = r_num
                        if elem.attrib.get("hidden") in ("1", "true", "True"):
                            ol = int(elem.attrib.get("outlineLevel", "0"))
                            rdim = _FastRowDim(hidden=True, outline_level=ol)
                            ws_f.row_dimensions[r_num] = rdim
                            ws_v.row_dimensions[r_num] = rdim

                        # Process children <c> cells of this row
                        col_cursor = 0
                        for c_el in elem:
                            if _strip_ns(c_el.tag) != "c":
                                continue
                            coord = c_el.attrib.get("r", "")
                            if coord:
                                m = CELL_COORD_RE.match(coord)
                                if not m:
                                    continue
                                col_idx = column_index_from_string(m.group(1))
                                row_idx = int(m.group(2))
                            else:
                                col_cursor += 1
                                col_idx = col_cursor
                                row_idx = r_num
                            col_cursor = col_idx

                            c_type = c_el.attrib.get("t", "")
                            f_text: Optional[str] = None
                            v_raw: Optional[str] = None
                            is_text: Optional[str] = None

                            for sub in c_el:
                                stag = _strip_ns(sub.tag)
                                if stag == "f":
                                    ft = sub.attrib.get("t", "")
                                    si = sub.attrib.get("si", "")
                                    txt = sub.text or ""
                                    if ft == "shared" and si:
                                        if txt:
                                            shared_masters[si] = (row_idx, col_idx, txt)
                                            f_text = "=" + txt
                                        elif si in shared_masters:
                                            mr, mc, mform = shared_masters[si]
                                            f_text = "=" + _shift_formula(mform, row_idx - mr, col_idx - mc)
                                    elif ft == "array" and txt:
                                        f_text = "=" + txt
                                        aref = sub.attrib.get("ref", "")
                                        ma = _ARRAY_REF_RE.match(aref)
                                        if ma:
                                            ac1 = column_index_from_string(ma.group(1))
                                            ar1 = int(ma.group(2))
                                            ac2 = column_index_from_string(ma.group(3))
                                            ar2 = int(ma.group(4))
                                            array_formulas.append((min(ar1, ar2), min(ac1, ac2), max(ar1, ar2), max(ac1, ac2), f_text))
                                    elif txt:
                                        f_text = "=" + txt
                                elif stag == "v":
                                    v_raw = sub.text
                                elif stag == "is":
                                    is_text = _extract_non_phonetic_text(sub)

                            # Decode cached value
                            val: Any = None
                            if c_type == "s" and v_raw is not None:
                                try:
                                    val = shared_strings[int(v_raw)]
                                except Exception:
                                    val = v_raw
                            elif c_type == "inlineStr":
                                val = is_text
                            elif c_type in ("str", "e"):
                                val = v_raw
                            elif c_type == "b":
                                val = (v_raw == "1")
                            elif v_raw is not None:
                                try:
                                    fv = float(v_raw)
                                    val = int(fv) if fv.is_integer() and abs(fv) < 1e15 else fv
                                except Exception:
                                    val = v_raw

                            if f_text is not None or val is not None:
                                if row_idx > max_r:
                                    max_r = row_idx
                                if col_idx > max_c:
                                    max_c = col_idx
                                ws_f._cells[(row_idx, col_idx)] = _FastCell(f_text if f_text is not None else val)
                                ws_v._cells[(row_idx, col_idx)] = _FastCell(val)

                        _clear_elem_and_prev(elem)

            # Propagate CSE array formulas to slave cells within each ref range so they are not treated as hardcoded
            for ar1, ac1, ar2, ac2, af in array_formulas:
                if (ar2 - ar1 + 1) * (ac2 - ac1 + 1) > 10000:
                    continue
                for rr in range(ar1, ar2 + 1):
                    for cc in range(ac1, ac2 + 1):
                        if (rr, cc) in ws_v._cells:
                            cur_f = ws_f._cells.get((rr, cc))
                            if cur_f is None or not (isinstance(cur_f.value, str) and cur_f.value.startswith("=")):
                                ws_f._cells[(rr, cc)] = _FastCell(af)

            ws_f.max_row = ws_v.max_row = max_r
            ws_f.max_column = ws_v.max_column = max_c
            sheets_f[sname] = ws_f
            sheets_v[sname] = ws_v

    return FastWorkbook(sheetnames, sheets_f, ext_links), FastWorkbook(sheetnames, sheets_v, ext_links)
