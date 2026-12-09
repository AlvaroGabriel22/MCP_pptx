"""Deck auditor: objective, renderer-independent validation of every slide.

Checks (all geometric, using real font metrics in ROBUST mode — see design/fit.py):
  text_overflow     text needs more height/width than its box
  overlap           text over text / chart / table / picture / line, or text crossing a panel edge
  out_of_safe_area  content outside the slide margins
  table_growth      table rows will grow (text taller than the row) and push content down
  low_contrast      text vs background below WCAG AA (4.5:1 normal, 3:1 large)
  small_font        text below 8 pt
  integrity         duplicate shape ids, broken relationships
"""
from __future__ import annotations

from dataclasses import dataclass

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

from .design import fit

EMU_CM = 360000.0
TOL = 0.04  # cm


@dataclass
class Box:
    x: float
    y: float
    w: float
    h: float

    @property
    def r(self):
        return self.x + self.w

    @property
    def b(self):
        return self.y + self.h

    def inter(self, o: "Box") -> float:
        ix = min(self.r, o.r) - max(self.x, o.x)
        iy = min(self.b, o.b) - max(self.y, o.y)
        return ix * iy if ix > TOL and iy > TOL else 0.0

    def inside(self, o: "Box", tol=TOL) -> bool:
        return self.x >= o.x - tol and self.y >= o.y - tol and self.r <= o.r + tol and self.b <= o.b + tol

    def fmt(self):
        return f"({self.x:.2f},{self.y:.2f})–({self.r:.2f},{self.b:.2f}) cm"


def _box(sh) -> Box:
    return Box(sh.left / EMU_CM, sh.top / EMU_CM, sh.width / EMU_CM, sh.height / EMU_CM)


# --------------------------------------------------------------------------- #
# colors / contrast
# --------------------------------------------------------------------------- #
def _hex_of_fill(fill) -> str | None:
    from pptx.enum.dml import MSO_FILL
    try:
        if fill.type == MSO_FILL.SOLID:
            return str(fill.fore_color.rgb)
    except Exception:  # noqa: BLE001
        return None
    return None


def _alpha(sh) -> float:
    try:
        solid = sh._element.spPr.find(qn("a:solidFill"))
        a = solid[0].find(qn("a:alpha")) if solid is not None and len(solid) else None
        return int(a.get("val")) / 100000 if a is not None else 1.0
    except Exception:  # noqa: BLE001
        return 1.0


def _lum(hexc: str) -> float:
    def ch(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexc[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a: str, b: str) -> float:
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def _blend(fg: str, bg: str, alpha: float) -> str:
    f = [int(fg[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(bg[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x * alpha + y * (1 - alpha)):02X}" for x, y in zip(f, b))


# --------------------------------------------------------------------------- #
# text measurement of an existing shape
# --------------------------------------------------------------------------- #
def _paragraph_metrics(p, default_family: str):
    runs = [r for r in p.runs]
    text = "".join(r.text for r in runs)
    sizes = [r.font.size.pt for r in runs if r.font.size is not None] or [18.0]
    size = max(sizes)
    bold = any(r.font.bold for r in runs)
    family = next((r.font.name for r in runs if r.font.name), default_family)
    spc = 0.0
    for r in runs:
        rpr = r._r.find(qn("a:rPr"))
        if rpr is not None and rpr.get("spc"):
            spc = max(spc, int(rpr.get("spc")) / 100)
    ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
    return text, size, bold, family, spc, ls


def text_ink(sh, default_family="Calibri"):
    """Return (ink Box, needed_h_cm, box_h_cm, widest_word_ok, min_size, color, size) for a text shape."""
    tf = sh.text_frame
    box = _box(sh)
    ml, mr = tf.margin_left / EMU_CM, tf.margin_right / EMU_CM
    mt, mb = tf.margin_top / EMU_CM, tf.margin_bottom / EMU_CM
    avail_w = max(0.01, box.w - ml - mr)
    total_pt, max_line_w, min_size, color, big = 0.0, 0.0, 99.0, None, 0.0
    word_ok = True
    for p in tf.paragraphs:
        text, size, bold, family, spc, ls = _paragraph_metrics(p, default_family)
        min_size = min(min_size, size) if text.strip() else min_size
        big = max(big, size)
        lines = fit.wrap(text, size, avail_w * 28.3465, family, bold, spc) if tf.word_wrap is not False else text.split("\n")
        total_pt += len(lines) * size * fit.line_height(family, bold) * ls
        for ln in lines:
            max_line_w = max(max_line_w, fit.text_width_pt(ln, size, family, bold, spc) / 28.3465)
        if text.strip() and not fit.longest_word_fits(text, size, avail_w * 28.3465 / fit.WIDTH_SAFETY, family, bold, spc):
            word_ok = False
        if color is None:
            for r in p.runs:
                try:
                    color = str(r.font.color.rgb)
                    break
                except Exception:  # noqa: BLE001
                    pass
    need_h = total_pt / 28.3465
    anchor = tf.vertical_anchor
    inner_h = box.h - mt - mb
    if anchor == MSO_ANCHOR.MIDDLE:
        y = box.y + mt + (inner_h - need_h) / 2
    elif anchor == MSO_ANCHOR.BOTTOM:
        y = box.y + mt + inner_h - need_h
    else:
        y = box.y + mt
    align = tf.paragraphs[0].alignment if tf.paragraphs else None
    w = min(max_line_w, avail_w) if word_ok else max_line_w
    if align == PP_ALIGN.CENTER:
        x = box.x + ml + (avail_w - w) / 2
    elif align == PP_ALIGN.RIGHT:
        x = box.x + ml + avail_w - w
    else:
        x = box.x + ml
    return Box(x, y, w, need_h), need_h, inner_h, word_ok, min_size, color, big


# --------------------------------------------------------------------------- #
# audit
# --------------------------------------------------------------------------- #
def _is_deco(sh) -> bool:
    n = sh.name or ""
    return n.startswith("tpl_deco") or n == "Background Image" or n == "tpl_quote_mark"


def audit_slide(slide, slide_w, slide_h, n, margin_x=1.5, margin_top=0.8, margin_bottom=0.5,
                default_family="Calibri") -> list[dict]:
    issues = []
    els = []  # (kind, box, shape, extra)
    bg = "FFFFFF"
    try:
        if slide.background.fill.type is not None:
            bg = str(slide.background.fill.fore_color.rgb)
    except Exception:  # noqa: BLE001
        pass

    ids = [sh.shape_id for sh in slide.shapes]
    if len(ids) != len(set(ids)):
        issues.append({"slide": n, "issue": "integrity", "detail": "duplicate shape ids"})

    for z, sh in enumerate(slide.shapes):
        if sh.width is None or sh.height is None:
            continue
        box = _box(sh)
        if _is_deco(sh):
            continue
        st = sh.shape_type
        if getattr(sh, "has_chart", False) and sh.has_chart:
            els.append(("chart", box, sh, z))
        elif getattr(sh, "has_table", False) and sh.has_table:
            els.append(("table", box, sh, z))
            issues += _table_growth(sh, box, n, default_family)
        elif st == MSO_SHAPE_TYPE.PICTURE:
            els.append(("picture", box, sh, z))
        elif sh._element.tag == qn("p:cxnSp"):
            els.append(("line", box, sh, z))
        elif sh.has_text_frame and sh.text_frame.text.strip():
            ink, need, have, word_ok, min_size, color, big = text_ink(sh, default_family)
            els.append(("text", ink, sh, z))
            if need > have + TOL or not word_ok:
                issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "text_overflow",
                               "detail": f"'{sh.text_frame.text[:40]}' needs {need:.2f} cm, box has {have:.2f} cm"
                                         + ("" if word_ok else " (a word is wider than the box)")})
            if min_size < 8:
                issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "small_font", "detail": f"{min_size} pt"})
            # contrast against the topmost filled shape under the text
            under = bg
            cx, cy = ink.x + ink.w / 2, ink.y + ink.h / 2
            for other in list(slide.shapes)[:z]:
                if other.width is None:
                    continue
                ob = _box(other)
                if ob.x <= cx <= ob.r and ob.y <= cy <= ob.b:
                    try:
                        hx = _hex_of_fill(other.fill)
                    except Exception:  # noqa: BLE001
                        hx = None
                    if hx:
                        under = _blend(hx, under, _alpha(other))
            if color:
                ratio = contrast(color, under)
                large = big >= 18 or (big >= 14 and any(r.font.bold for p in sh.text_frame.paragraphs for r in p.runs))
                need_r = 3.0 if large else 4.5
                if ratio < need_r:
                    issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "low_contrast",
                                   "detail": f"#{color} on #{under} = {ratio:.2f}:1 (min {need_r}:1) '{sh.text_frame.text[:30]}'"})
        else:
            try:
                filled = _hex_of_fill(sh.fill) is not None
            except Exception:  # noqa: BLE001
                filled = False
            els.append(("panel" if filled else "shape", box, sh, z))

        # safe area (full-bleed panels are allowed only if they touch the edge on purpose: name tpl_bleed)
        target = els[-1][1] if els and els[-1][2] is sh else box
        if not (sh.name or "").startswith("tpl_bleed"):
            if (target.x < margin_x - TOL or target.r > slide_w - margin_x + TOL or target.y < margin_top - TOL
                    or target.b > slide_h - margin_bottom + TOL):
                issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "out_of_safe_area",
                               "detail": f"{els[-1][0] if els else 'shape'} at {target.fmt()}; safe area is "
                                         f"x {margin_x}–{slide_w - margin_x:.2f}, y {margin_top}–{slide_h - margin_bottom:.2f}"})

    # pairwise overlap rules
    PANEL, CONTENT = ("panel", "shape"), ("chart", "table", "picture")
    for i, (ka, a, sa, za) in enumerate(els):
        for kb, b, sb, zb in els[i + 1:]:
            if a.inter(b) <= 0:
                continue
            if ka in PANEL and kb in PANEL:
                continue
            if ka in PANEL or kb in PANEL:
                (kp, panel, sp), (ko, other, so) = ((ka, a, sa), (kb, b, sb)) if ka in PANEL else ((kb, b, sb), (ka, a, sa))
                if ko == "line" or other.inside(panel):
                    continue
                issues.append({"slide": n, "shape_id": so.shape_id, "other_shape_id": sp.shape_id, "issue": "overlap",
                               "detail": f"{ko} {other.fmt()} crosses the edge of a panel {panel.fmt()}"})
                continue
            if "line" in (ka, kb):
                ko = kb if ka == "line" else ka
                if ko != "text":
                    continue
            issues.append({"slide": n, "shape_id": sa.shape_id, "other_shape_id": sb.shape_id, "issue": "overlap",
                           "detail": f"{ka} {a.fmt()} overlaps {kb} {b.fmt()}"})
    return issues


def _table_growth(sh, box, n, family):
    issues = []
    tbl = sh.table
    total = 0.0
    for r, row in enumerate(tbl.rows):
        need_row = row.height / EMU_CM
        for c, cell in enumerate(row.cells):
            if cell.is_spanned:
                continue
            w = tbl.columns[c].width / EMU_CM - (cell.margin_left + cell.margin_right) / EMU_CM
            h = 0.0
            for p in cell.text_frame.paragraphs:
                text, size, bold, fam, spc, ls = _paragraph_metrics(p, family)
                h += len(fit.wrap(text, size, w * 28.3465, fam, bold, spc)) * size * fit.line_height(fam, bold) / 28.3465
            h += (cell.margin_top + cell.margin_bottom) / EMU_CM
            need_row = max(need_row, h)
        total += need_row
    if total > box.h + TOL:
        issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "table_growth",
                       "detail": f"table will grow from {box.h:.2f} to {total:.2f} cm (cell text taller than rows)"})
    return issues


def audit_presentation(prs, margin_x=1.5, margin_top=0.8, margin_bottom=0.5, default_family="Calibri") -> list[dict]:
    W, H = prs.slide_width / EMU_CM, prs.slide_height / EMU_CM
    issues = []
    for n, sl in enumerate(prs.slides, 1):
        issues += audit_slide(sl, W, H, n, margin_x, margin_top, margin_bottom, default_family)
    issues += integrity(prs)
    return issues


def integrity(prs) -> list[dict]:
    """Every r:id / r:embed in every slide resolves to an existing relationship and part."""
    issues = []
    for n, sl in enumerate(prs.slides, 1):
        rels = sl.part.rels
        for el in sl._element.iter():
            for attr in (qn("r:id"), qn("r:embed"), qn("r:link")):
                rid = el.get(attr)
                if rid and rid not in rels:
                    issues.append({"slide": n, "issue": "integrity", "detail": f"broken relationship {rid}"})
        for rid, rel in rels.items():
            if not rel.is_external:
                try:
                    _ = rel.target_part
                except Exception:  # noqa: BLE001
                    issues.append({"slide": n, "issue": "integrity", "detail": f"relationship {rid} has no target"})
    return issues
