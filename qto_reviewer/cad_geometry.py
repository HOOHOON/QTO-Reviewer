"""
CAD Geometry/Dimension Extractor & Fast Streaming SVG Highlight Viewer.
Works on large multi-sheet ASCII DXFs (up to 150MB+) without loading full DOM into memory.
"""
import html
import math
import os
import re
from collections import Counter
from typing import Any, Dict, List, Optional, Tuple

from .cad_engine import _clean_dxf_text as _clean_text, detect_dxf_encoding

AREA_ANNO_RE = re.compile(
    r"(?<![A-Za-z])(?:A|면적|단면적)\s*=\s*(\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?)\s*(?:㎡|m2|m²)",
    re.IGNORECASE,
)
TITLE_BLK_KEYS = ("도각", "도곽", "TITLE", "BORDER", "FRAME", "ARROW", "DIM", "_OBLIQUE", "_ARCHTICK", "_DOT")


def extract_dxf_geometry_summary(dxf_path: str, max_file_mb: float = 40.0) -> Dict[str, Any]:
    """
    Extract true displayed DIMENSION values, area annotations (A=xx.xx㎡),
    and meaningful block INSERT counts from a DXF file.
    Uses ezdxf for files <= max_file_mb, and falls back to fast streaming for huge multi-sheet DXFs.
    """
    result: Dict[str, Any] = {
        "file": os.path.basename(dxf_path),
        "dimensions_top": [],
        "area_annotations": [],
        "block_counts": [],
        "closed_poly_count": 0,
    }
    if not os.path.exists(dxf_path):
        return result

    size_mb = os.path.getsize(dxf_path) / (1024 * 1024)
    dim_counter: Counter = Counter()
    exploded_dim_counter: Counter = Counter()
    blk_counter: Counter = Counter()
    area_hits: List[Dict[str, Any]] = []
    closed_polys = 0
    exploded_dim_re = re.compile(
        r"^(?:[LHBTDtØΦR]\s*=\s*)?(?:\d{1,3}(?:,\d{3})+|\d{2,6}|\d+(?:\.\d+))(?:\s*mm)?$"
    )

    used_ezdxf = False
    if size_mb <= max_file_mb:
        try:
            import ezdxf

            doc = ezdxf.readfile(dxf_path)
            msp = doc.modelspace()
            for e in msp:
                etype = e.dxftype()
                if etype == "DIMENSION":
                    txt = ""
                    try:
                        gb = e.get_geometry_block()
                        if gb:
                            for ge in gb:
                                if ge.dxftype() in ("MTEXT", "TEXT"):
                                    raw = ge.dxf.text if ge.dxftype() == "TEXT" else ge.text
                                    txt = _clean_text(raw)
                                    if txt:
                                        break
                    except Exception:
                        pass
                    if not txt:
                        raw_t = getattr(e.dxf, "text", "") or ""
                        if raw_t and raw_t != "<>":
                            txt = _clean_text(raw_t)
                        else:
                            try:
                                mval = e.get_measurement()
                                if isinstance(mval, (int, float)) and mval > 0:
                                    txt = f"{mval:,.0f}" if mval >= 100 else f"{mval:.3f}"
                            except Exception:
                                pass
                    if txt and len(txt) <= 24:
                        dim_counter[txt] += 1
                elif etype in ("TEXT", "MTEXT"):
                    raw = e.dxf.text if etype == "TEXT" else e.text
                    ct = _clean_text(raw)
                    m_a = AREA_ANNO_RE.search(ct)
                    if m_a:
                        area_hits.append({"text": ct[:40], "area_m2": float(m_a.group(1).replace(",", ""))})
                    elif exploded_dim_re.fullmatch(ct):
                        exploded_dim_counter[ct] += 1
                elif etype == "INSERT":
                    bname = str(getattr(e.dxf, "name", "") or "").strip()
                    if bname and not bname.startswith("*") and not any(k in bname.upper() for k in TITLE_BLK_KEYS):
                        blk_counter[bname] += 1
                elif etype == "LWPOLYLINE":
                    if getattr(e, "closed", False):
                        closed_polys += 1
            used_ezdxf = True
        except Exception:
            used_ezdxf = False

    if not used_ezdxf:
        # Fast streaming fallback for giant multi-sheet DXFs (>40MB) or ezdxf failure
        from .cad_engine import fast_stream_dxf_texts_and_inserts

        inserts, texts = fast_stream_dxf_texts_and_inserts(dxf_path)
        for bname, _, _ in inserts:
            if bname and not bname.startswith("*") and not any(k in bname.upper() for k in TITLE_BLK_KEYS):
                blk_counter[bname] += 1
        for _, _, ct, _ in texts:
            m_a = AREA_ANNO_RE.search(ct)
            if m_a:
                area_hits.append({"text": ct[:40], "area_m2": float(m_a.group(1).replace(",", ""))})
            elif exploded_dim_re.fullmatch(ct):
                exploded_dim_counter[ct] += 1

    use_dims = dim_counter if dim_counter else exploded_dim_counter
    result["dimensions_top"] = [{"value": k, "count": v} for k, v in use_dims.most_common(25)]
    result["dimension_source"] = "DIMENSION" if dim_counter else "EXPLODED_TEXT"
    result["area_annotations"] = area_hits[:30]
    result["block_counts"] = [{"block": k, "count": v} for k, v in blk_counter.most_common(20)]
    result["closed_poly_count"] = closed_polys
    return result


def render_dxf_region_svg(
    dxf_path: str,
    center_x: float,
    center_y: float,
    half_w: float = 9000.0,
    half_h: float = 5500.0,
    highlight_y: Optional[float] = None,
    highlight_label: str = "",
    svg_w: int = 720,
    svg_h: int = 440,
) -> str:
    """
    Ultra-fast streaming DXF -> Inline SVG renderer for a zoomed region around (center_x, center_y).
    Draws LINE, LWPOLYLINE, CIRCLE, TEXT, MTEXT within the viewport and overlays a red highlight band
    at highlight_y (the exact CAD error row/table). Works on 150MB DXF in ~1s!
    """
    if not os.path.exists(dxf_path):
        return f'<svg width="{svg_w}" height="120" xmlns="http://www.w3.org/2000/svg"><text x="20" y="60" fill="#c0392b">DXF 캐시 파일을 찾을 수 없습니다.</text></svg>'

    x_min, x_max = center_x - half_w, center_x + half_w
    y_min, y_max = center_y - half_h, center_y + half_h

    lines: List[Tuple[float, float, float, float]] = []
    polys: List[List[Tuple[float, float]]] = []
    circles: List[Tuple[float, float, float]] = []
    texts: List[Tuple[float, float, str, float]] = []

    in_entities = False
    cur_type: Optional[str] = None
    cur: Dict[str, Any] = {}
    poly_pts: List[Tuple[float, float]] = []
    poly_x_pending: Optional[float] = None

    def flush():
        nonlocal cur_type, cur, poly_pts, poly_x_pending
        if cur_type == "LINE":
            try:
                x1, y1 = float(cur.get("10", 0)), float(cur.get("20", 0))
                x2, y2 = float(cur.get("11", 0)), float(cur.get("21", 0))
                if not (max(x1, x2) < x_min or min(x1, x2) > x_max or max(y1, y2) < y_min or min(y1, y2) > y_max):
                    if len(lines) < 3500:
                        lines.append((x1, y1, x2, y2))
            except Exception:
                pass
        elif cur_type == "LWPOLYLINE" and len(poly_pts) >= 2:
            # Check bounding-box intersection so table/frame polylines crossing the viewport are kept
            pxs = [p[0] for p in poly_pts]
            pys = [p[1] for p in poly_pts]
            if not (max(pxs) < x_min or min(pxs) > x_max or max(pys) < y_min or min(pys) > y_max):
                if len(polys) < 1200:
                    try:
                        flag70 = int(float(cur.get("70", 0)))
                    except Exception:
                        flag70 = 0
                    if flag70 & 1:
                        poly_pts.append(poly_pts[0])
                    polys.append(poly_pts)
        elif cur_type == "CIRCLE":
            try:
                cx, cy, rr = float(cur.get("10", 0)), float(cur.get("20", 0)), float(cur.get("40", 0))
                if x_min - rr <= cx <= x_max + rr and y_min - rr <= cy <= y_max + rr:
                    if len(circles) < 800:
                        circles.append((cx, cy, rr))
            except Exception:
                pass
        elif cur_type in ("TEXT", "MTEXT"):
            try:
                use_align = (
                    cur_type == "TEXT"
                    and "11" in cur and "21" in cur
                    and (int(float(cur.get("72", "0") or 0)) != 0 or int(float(cur.get("73", "0") or 0)) != 0)
                )
                tx = float(cur["11"]) if use_align else float(cur.get("10", 0))
                ty = float(cur["21"]) if use_align else float(cur.get("20", 0))
                if x_min <= tx <= x_max and y_min <= ty <= y_max:
                    raw = (cur.get("3", "") + cur.get("1", "")).strip()
                    ct = _clean_text(raw)
                    if ct and len(texts) < 600:
                        texts.append((tx, ty, ct, float(cur.get("40", half_h * 0.03))))
            except Exception:
                pass
        cur_type = None
        cur = {}
        poly_pts = []
        poly_x_pending = None

    dxf_enc = detect_dxf_encoding(dxf_path)
    with open(dxf_path, "r", encoding=dxf_enc, errors="replace") as fp:
        while True:
            cl = fp.readline()
            if not cl:
                break
            vl = fp.readline()
            if not vl:
                break
            code = cl.strip()
            val = vl.rstrip("\r\n")
            if code == "0":
                flush()
                if val == "SECTION":
                    c2 = fp.readline().strip()
                    v2 = fp.readline().strip()
                    if c2 == "2" and v2 == "ENTITIES":
                        in_entities = True
                elif val == "ENDSEC" and in_entities:
                    break
                elif in_entities and val in ("LINE", "LWPOLYLINE", "CIRCLE", "TEXT", "MTEXT"):
                    cur_type = val
            elif cur_type is not None:
                if cur_type == "LWPOLYLINE":
                    if code == "10":
                        try:
                            poly_x_pending = float(val)
                        except Exception:
                            poly_x_pending = None
                    elif code == "20" and poly_x_pending is not None:
                        try:
                            poly_pts.append((poly_x_pending, float(val)))
                        except Exception:
                            pass
                        poly_x_pending = None
                    elif code == "70":
                        cur["70"] = val
                elif code == "3" and cur_type == "MTEXT":
                    cur["3"] = cur.get("3", "") + val
                elif code in ("1", "10", "20", "11", "21", "40", "72", "73"):
                    cur[code] = val

    # Coordinate transform CAD (x_min..x_max, y_min..y_max) -> SVG (0..svg_w, svg_h..0)
    span_x = max(x_max - x_min, 1e-3)
    span_y = max(y_max - y_min, 1e-3)
    scale = min((svg_w - 24) / span_x, (svg_h - 24) / span_y)
    off_x = (svg_w - span_x * scale) / 2.0
    off_y = (svg_h - span_y * scale) / 2.0

    def sx(x: float) -> float:
        return off_x + (x - x_min) * scale

    def sy(y: float) -> float:
        return svg_h - (off_y + (y - y_min) * scale)

    parts = [
        f'<svg viewBox="0 0 {svg_w} {svg_h}" width="100%" height="{svg_h}" xmlns="http://www.w3.org/2000/svg" '
        f'style="background:#0f172a;border-radius:8px;border:1px solid #334155;">'
    ]
    # Draw lines
    for x1, y1, x2, y2 in lines:
        parts.append(
            f'<line x1="{sx(x1):.1f}" y1="{sy(y1):.1f}" x2="{sx(x2):.1f}" y2="{sy(y2):.1f}" '
            f'stroke="#475569" stroke-width="0.9" />'
        )
    # Draw polylines
    for pts in polys:
        pstr = " ".join(f"{sx(px):.1f},{sy(py):.1f}" for px, py in pts)
        parts.append(f'<polyline points="{pstr}" fill="none" stroke="#64748b" stroke-width="1.0" />')
    # Draw circles
    for cx, cy, rr in circles:
        parts.append(
            f'<circle cx="{sx(cx):.1f}" cy="{sy(cy):.1f}" r="{max(rr * scale, 1.0):.1f}" '
            f'fill="none" stroke="#38bdf8" stroke-width="1.0" />'
        )
    # Highlight error row band BEFORE text so text stays crisp on top
    if highlight_y is not None:
        hy_svg = sy(highlight_y)
        band_h = max(16.0, min(28.0, half_h * 0.08 * scale))
        parts.append(
            f'<rect x="8" y="{hy_svg - band_h * 0.65:.1f}" width="{svg_w - 16}" height="{band_h:.1f}" '
            f'fill="rgba(239,68,68,0.28)" stroke="#ef4444" stroke-width="1.8" stroke-dasharray="5,3" rx="3" />'
        )
    # Draw texts
    for tx, ty, ct, th in texts:
        fsize = max(8.5, min(14.0, th * scale * 0.95))
        is_hl = highlight_y is not None and abs(ty - highlight_y) <= max(th * 1.4, half_h * 0.04)
        fill = "#fde047" if is_hl else "#e2e8f0"
        fw = "700" if is_hl else "400"
        parts.append(
            f'<text x="{sx(tx):.1f}" y="{sy(ty):.1f}" fill="{fill}" font-size="{fsize:.1f}" '
            f'font-weight="{fw}" font-family="Malgun Gothic, sans-serif">{html.escape(ct[:42])}</text>'
        )
    # Corner HUD badge (account for prefix + CJK character width)
    badge_raw = highlight_label or os.path.basename(dxf_path)
    badge_txt = html.escape(badge_raw)
    est_w = 148 + sum(11 if ord(ch) > 127 else 7 for ch in badge_raw)
    parts.append(
        f'<rect x="10" y="10" width="{min(svg_w - 20, max(200, est_w))}" height="24" rx="5" fill="rgba(15,23,42,0.85)" stroke="#ef4444" stroke-width="1" />'
        f'<text x="18" y="26" fill="#fca5a5" font-size="11" font-weight="700" font-family="Malgun Gothic, sans-serif">CAD 위치 하이라이트: {badge_txt}</text>'
    )
    parts.append("</svg>")
    return "".join(parts)
