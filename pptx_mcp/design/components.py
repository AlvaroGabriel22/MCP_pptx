"""Slide layouts. Each function receives a Canvas and CONTENT ONLY; all positions, sizes, colors and
typography come from the theme and the fixed grid below."""
from __future__ import annotations

import re

from ..core import PptxToolError
from .canvas import Canvas, ContentError, tint
from .theme import SLIDE_H, SLIDE_W, TYPE

PAGE_NUMBER_NAME = "tpl_page_number"
DECO = "tpl_deco"


# --------------------------------------------------------------------------- #
# validation helpers
# --------------------------------------------------------------------------- #
def _count(items, lo, hi, field, label):
    if not isinstance(items, list) or not lo <= len(items) <= hi:
        n = len(items) if isinstance(items, list) else 0
        raise ContentError(f"[{label}] '{field}' needs {lo}–{hi} items (got {n}). "
                           + ("Split the content into two slides." if n > hi else ""))


def _maxlen(text, n, field, label):
    if text and len(str(text)) > n:
        raise ContentError(f"[{label}] '{field}' must have at most {n} characters (has {len(str(text))}). "
                           f"Rewrite it shorter: \"{str(text)[:50]}…\"")


def _item(x, keys=("title", "text")):
    """Accept 'string' or {'title','text'} → (title, text)."""
    if isinstance(x, str):
        return None, x
    if isinstance(x, dict):
        return x.get(keys[0]), x.get(keys[1])
    raise PptxToolError(f"Invalid item {x!r}: use a string or an object with {keys}")


_NUM_RE = re.compile(r"^[\s\-+−▲▼(]*[R$€£US\s]*[\d.,]+\s*(%|x|mi|mil|k|M|bi|pp|p\.p\.)?\)?\s*$", re.I)


def _is_numeric(v) -> bool:
    return isinstance(v, (int, float)) or bool(_NUM_RE.match(str(v or "")))


# --------------------------------------------------------------------------- #
# chrome: header / footer
# --------------------------------------------------------------------------- #
def header(cv: Canvas, title, eyebrow=None, subtitle=None):
    t, M = cv.t, cv.t.margin_x
    _maxlen(title, 110, "title", cv.label)
    if eyebrow:
        _maxlen(eyebrow, 50, "eyebrow", cv.label)
        cv.rect(M, 1.22, 0.55, 0.09, fill=t.accent)
        cv.text(M + 0.8, 0.98, t.content_w - 3, 0.55, eyebrow, TYPE["eyebrow"], t.accent, bold=True, caps=True,
                spacing=180, field="eyebrow")
    title_y = 1.55 if eyebrow else 1.2
    title_h = 1.95 if subtitle else 2.4
    cv.text(M, title_y, t.content_w - (3.2 if t.logo_path else 0), title_h, title, TYPE["h1"], t.primary,
            bold=True, font="heading", min_size=20, max_lines=2, anchor="top", field="title", line_spacing=0.95)
    if subtitle:
        _maxlen(subtitle, 160, "subtitle", cv.label)
        cv.text(M, 3.6, t.content_w, 0.8, subtitle, 14, t.muted, min_size=11, max_lines=1, field="subtitle")
    if t.logo_path:
        from ..core import resolve_path
        cv.image_contain(resolve_path(t.logo_path, must_exist=True), SLIDE_W - M - 2.8, 1.0, 2.8, 1.0)


def footer(cv: Canvas, source=None, footer_text=None, dark=False):
    t, M = cv.t, cv.t.margin_x
    muted = t.on_primary_muted if dark else t.muted
    if source:
        _maxlen(source, 160, "source", cv.label)
        cv.text(M, 17.45, t.content_w * 0.8, 0.45, f"Fonte: {source}", 9, muted, field="source", min_size=8,
                max_lines=1)
    ft = footer_text or t.footer_text
    if ft:
        cv.text(M, 18.1, t.content_w * 0.7, 0.4, ft, 8.5, muted, max_lines=1, min_size=8, field="footer")
    cv.text(SLIDE_W - M - 2, 18.1, 2, 0.4, "", 9, t.on_primary if dark else t.primary, bold=True, align="right",
            name=PAGE_NUMBER_NAME)


def background(cv: Canvas, color):
    cv.slide.background.fill.solid()
    from ..core import to_rgb
    cv.slide.background.fill.fore_color.rgb = to_rgb(color)


# --------------------------------------------------------------------------- #
# Layouts
# --------------------------------------------------------------------------- #
def cover(cv: Canvas, title, subtitle=None, eyebrow=None, date=None, author=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(22.0, -5.5, 19.0, fill=t.secondary, transparency=80, name=DECO + "_1")
    cv.oval(27.5, 10.0, 11.0, fill=t.secondary, transparency=88, name=DECO + "_2")
    cv.oval(25.2, 13.6, 2.4, line=t.accent, line_w=1.25, name=DECO + "_3")
    if t.logo_path:
        from ..core import resolve_path
        cv.image_contain(resolve_path(t.logo_path, must_exist=True), M, 1.3, 4.0, 1.4)
    if eyebrow:
        cv.text(M, 4.7, 18, 0.6, eyebrow, 12, t.accent, bold=True, caps=True, spacing=220, field="eyebrow",
                min_size=10, max_lines=1)
    cv.rect(M, 5.7, 1.4, 0.14, fill=t.accent)
    cv.text(M, 6.2, 19.5, 5.2, title, TYPE["display"], t.on_primary, bold=True, font="heading", min_size=30,
            max_lines=3, field="title", line_spacing=0.92)
    if subtitle:
        cv.text(M, 11.7, 18.5, 2.4, subtitle, 18, t.on_primary_muted, min_size=13, max_lines=3, field="subtitle")
    meta = "   ·   ".join(x for x in (date, author) if x)
    if meta:
        cv.line(M, 16.25, M + 18, 16.25, t.on_primary_muted, 0.5)
        cv.text(M, 16.6, 18, 0.6, meta, 12, t.on_primary_muted, field="date/author", min_size=10, max_lines=1)


def section(cv: Canvas, title, number=None, subtitle=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(SLIDE_W - 9, -3, 14, fill=t.secondary, transparency=82, name=DECO + "_1")
    if number is not None:
        cv.text(M, 3.2, 14, 5.2, f"{int(number):02d}" if str(number).isdigit() else str(number), TYPE["big"],
                t.accent, bold=True, font="heading", field="number")
    cv.rect(M, 9.4, 1.4, 0.14, fill=t.accent)
    cv.text(M, 9.9, 24, 3.4, title, 38, t.on_primary, bold=True, font="heading", min_size=26, max_lines=2,
            field="title")
    if subtitle:
        cv.text(M, 13.5, 22, 2, subtitle, 18, t.on_primary_muted, min_size=13, max_lines=2, field="subtitle")
    footer(cv, dark=True)


def agenda(cv: Canvas, items, title="Agenda", eyebrow=None, **_):
    t, M = cv.t, cv.t.margin_x
    _count(items, 2, 8, "items", cv.label)
    header(cv, title, eyebrow)
    cols = 1 if len(items) <= 5 else 2
    per_col = -(-len(items) // cols)
    col_w = (t.content_w - (1.2 if cols == 2 else 0)) / cols
    row_h = min(2.45, t.content_h / per_col)
    for i, it in enumerate(items):
        ttl, desc = _item(it)
        ttl, desc = (ttl or desc, desc if ttl else None)
        c, r = divmod(i, per_col)
        x, y = M + c * (col_w + 1.2), t.content_top + r * row_h
        cv.text(x, y + 0.15, 1.8, 1.0, f"{i + 1:02d}", 22, t.accent, bold=True, font="heading")
        if desc:
            cv.text(x + 2.1, y + 0.12, col_w - 2.1, 0.85, ttl, 18, t.primary, bold=True, min_size=13, max_lines=1,
                    field=f"items[{i}].title")
            cv.text(x + 2.1, y + 0.95, col_w - 2.1, row_h - 1.25, desc, 12, t.muted, min_size=10, max_lines=2,
                    field=f"items[{i}].text")
        else:
            cv.text(x + 2.1, y + 0.1, col_w - 2.1, row_h - 0.4, ttl, 18, t.primary, bold=True, min_size=13,
                    max_lines=2, anchor="top", field=f"items[{i}]")
        cv.line(x, y + row_h - 0.12, x + col_w, y + row_h - 0.12, t.border, 0.75)
    footer(cv)


def kpis(cv: Canvas, title, kpis, eyebrow=None, subtitle=None, insight=None, source=None, **_):
    """kpis: [{"value": "R$ 482 mil", "label": "Receita", "delta": "+18% vs Q3", "good": "up", "note": "..."}]"""
    t, M = cv.t, cv.t.margin_x
    _count(kpis, 2, 4, "kpis", cv.label)
    header(cv, title, eyebrow, subtitle)
    n, gap = len(kpis), 0.6
    w = (t.content_w - gap * (n - 1)) / n
    top = t.content_top
    card_h = 7.0 if insight else 8.6
    for k in kpis:
        if not isinstance(k, dict) or "value" not in k or "label" not in k:
            raise PptxToolError("each kpi needs 'value' and 'label'")
    vsize = cv.common_size([k["value"] for k in kpis], w - 1.4, 2.2, TYPE["kpi"] + 4, 20, bold=True,
                           font="heading", max_lines=1, field="kpis.value")
    lsize = cv.common_size([k["label"] for k in kpis], w - 1.4, 0.9, 13, 10, max_lines=2, field="kpis.label")
    for i, k in enumerate(kpis):
        x = M + i * (w + gap)
        cv.rect(x, top, w, card_h, fill=t.surface)
        cv.rect(x, top, w, 0.12, fill=t.accent if i == 0 else t.primary)
        pad = 0.7
        cv.text(x + pad, top + 0.65, w - 2 * pad, 0.9, k["label"], lsize, t.muted, field=f"kpis[{i}].label")
        vy = top + 1.75
        cv.text(x + pad, vy, w - 2 * pad, 2.2, k["value"], vsize, t.primary, bold=True,
                font="heading", field=f"kpis[{i}].value", anchor="middle")
        cv.line(x + pad, vy + 2.55, x + pad + 1.2, vy + 2.55, t.accent if i == 0 else t.border, 1.5)
        yb = vy + 3.0
        if k.get("delta"):
            d = str(k["delta"]).strip()
            up = not d.startswith(("-", "−", "▼"))
            good = (k.get("good", "up") == "up") == up
            color = t.positive if good else t.negative
            txt = ("▲ " if up else "▼ ") + d.lstrip("+-−▲▼ ")
            pw = min(w - 2 * pad, 0.62 + len(txt) * 0.21)
            cv.rect(x + pad, yb, pw, 0.72, fill=tint(t, color, 0.86), radius=0.5)
            cv.text(x + pad, yb + 0.05, pw, 0.62, txt, 11, color, bold=True, align="center", anchor="middle",
                    min_size=9, max_lines=1, field=f"kpis[{i}].delta")
            yb += 1.0
        if k.get("note"):
            cv.text(x + pad, yb, w - 2 * pad, card_h - (yb - top) - 0.4, k["note"], 11, t.muted, min_size=9,
                    field=f"kpis[{i}].note")
    if insight:
        y = top + card_h + 0.8
        h = 2.6
        cv.rect(M, y, 0.16, h, fill=t.accent)
        cv.text(M + 0.6, y, 6, 0.5, "Insight", 10.5, t.accent, bold=True, caps=True, spacing=180)
        cv.text(M + 0.6, y + 0.6, t.content_w - 0.6, h - 0.6, insight, 18, t.primary, bold=True, min_size=13,
                max_lines=2, field="insight")
    footer(cv, source)


def bullets(cv: Canvas, title, points, eyebrow=None, subtitle=None, callout=None, source=None, **_):
    """points: strings or {"title","text"}. callout: {"value": "3,8x", "label": "ROAS médio"} or {"text": "..."}"""
    t, M = cv.t, cv.t.margin_x
    _count(points, 1, 6, "points", cv.label)
    header(cv, title, eyebrow, subtitle)
    left_w = t.content_w * (0.6 if callout else 1.0)
    cols = 2 if (not callout and len(points) >= 4) else 1
    per_col = -(-len(points) // cols)
    col_w = (left_w - (1.2 if cols == 2 else 0)) / cols
    slot = min(3.6, t.content_h / per_col)
    size = 20 if per_col <= 3 else 17
    for i, pnt in enumerate(points):
        ttl, txt = _item(pnt)
        c, r = divmod(i, per_col)
        x, y = M + c * (col_w + 1.2), t.content_top + r * slot
        cv.rect(x, y + 0.22, 0.3, 0.3, fill=t.accent)
        if ttl:
            cv.text(x + 0.8, y, col_w - 0.8, 0.95, ttl, size, t.primary, bold=True, font="heading", min_size=13,
                    max_lines=1, field=f"points[{i}].title")
            cv.text(x + 0.8, y + 1.0, col_w - 0.8, slot - 1.35, txt or "", size - 4, t.text, min_size=11,
                    field=f"points[{i}].text", line_spacing=1.05)
        else:
            cv.text(x + 0.8, y, col_w - 0.8, slot - 0.35, txt or "", size - 1, t.text, min_size=12,
                    field=f"points[{i}]", line_spacing=1.05)
        if r < per_col - 1:
            cv.line(x + 0.8, y + slot - 0.3, x + col_w, y + slot - 0.3, t.border, 0.75)
    if callout:
        x = M + left_w + 1.0
        w = t.content_w - left_w - 1.0
        cv.rect(x, t.content_top, w, t.content_h, fill=t.primary)
        cv.rect(x, t.content_top, w, 0.12, fill=t.accent)
        if callout.get("value"):
            mid = t.content_top + t.content_h / 2
            cv.text(x + 0.9, mid - 4.0, w - 1.8, 3.8, callout["value"], 72, t.accent, bold=True,
                    font="heading", min_size=30, max_lines=1, field="callout.value", anchor="bottom")
            cv.line(x + 0.9, mid + 0.2, x + 2.4, mid + 0.2, t.accent, 1.5)
            cv.text(x + 0.9, mid + 0.6, w - 1.8, 3.6, callout.get("label", ""), 18,
                    t.on_primary, min_size=12, field="callout.label")
        else:
            cv.text(x + 0.9, t.content_top + 1.2, w - 1.8, t.content_h - 2.4, callout.get("text", ""), 22,
                    t.on_primary, bold=True, font="heading", min_size=14, field="callout.text", anchor="middle")
    footer(cv, source)


def cards(cv: Canvas, title, cards, eyebrow=None, subtitle=None, source=None, **_):
    """cards: [{"title": "...", "text": "...", "tag": "opcional"}] 2–4 items"""
    t, M = cv.t, cv.t.margin_x
    _count(cards, 2, 4, "cards", cv.label)
    header(cv, title, eyebrow, subtitle)
    n, gap = len(cards), 0.6
    w = (t.content_w - gap * (n - 1)) / n
    h = t.content_h
    items = [_item(c) for c in cards]
    has_tag = any(isinstance(c, dict) and c.get("tag") for c in cards)
    tsize = cv.common_size([it[0] for it in items], w - 1.5, 2.0, 19, 14, bold=True, font="heading", max_lines=2,
                           field="cards.title")
    bsize = cv.common_size([it[1] for it in items], w - 1.5, h - 5.2 - (1.3 if has_tag else 0.4), 14, 10.5,
                           field="cards.text")
    for i, c in enumerate(cards):
        ttl, txt = _item(c)
        x, y = M + i * (w + gap), t.content_top
        cv.rect(x, y, w, h, fill=t.surface)
        cv.rect(x, y, w, 0.12, fill=t.primary)
        pad = 0.75
        cv.oval(x + pad, y + 0.8, 1.35, fill=t.accent if i == 0 else t.primary)
        cv.text(x + pad, y + 0.8, 1.35, 1.35, f"{i + 1:02d}", 13, "#FFFFFF", bold=True, align="center",
                anchor="middle")
        cv.text(x + pad, y + 2.7, w - 2 * pad, 2.0, ttl or "", tsize, t.primary, bold=True, font="heading",
                field=f"cards[{i}].title")
        tag = c.get("tag") if isinstance(c, dict) else None
        body_h = h - 5.2 - (1.3 if tag else 0.4)
        cv.text(x + pad, y + 4.9, w - 2 * pad, body_h, txt or "", bsize, t.text,
                field=f"cards[{i}].text")
        if tag:
            tw = min(w - 2 * pad, 0.7 + len(tag) * 0.2)
            cv.rect(x + pad, y + h - 1.3, tw, 0.7, fill=tint(t, t.accent, 0.8), radius=0.5)
            cv.text(x + pad, y + h - 1.3, tw, 0.7, tag, 10.5, t.primary, bold=True, align="center",
                    anchor="middle", min_size=9, max_lines=1, field=f"cards[{i}].tag")
    footer(cv, source)


def comparison(cv: Canvas, title, left, right, eyebrow=None, subtitle=None, verdict=None, source=None, **_):
    """left/right: {"title": "Hoje", "items": ["..."], "tag": "ANTES"}; right is highlighted."""
    t, M = cv.t, cv.t.margin_x
    header(cv, title, eyebrow, subtitle)
    gap = 0.8
    w = (t.content_w - gap) / 2
    h = t.content_h - (2.3 if verdict else 0)
    for side, data in enumerate((left, right)):
        if not isinstance(data, dict) or "items" not in data:
            raise PptxToolError("left/right need {'title', 'items': [...]} ")
        _count(data["items"], 1, 6, f"{'left' if side == 0 else 'right'}.items", cv.label)
        dark = side == 1
        x, y = M + side * (w + gap), t.content_top
        cv.rect(x, y, w, h, fill=t.primary if dark else t.surface)
        fg, sub = (t.on_primary, t.on_primary_muted) if dark else (t.primary, t.muted)
        pad = 0.9
        if data.get("tag"):
            cv.text(x + pad, y + 0.7, w - 2 * pad, 0.5, data["tag"], 10.5, t.accent, bold=True, caps=True,
                    spacing=180, max_lines=1, min_size=9, field="tag")
        cv.text(x + pad, y + 1.25, w - 2 * pad, 1.3, data.get("title", ""), 22, fg, bold=True, font="heading",
                min_size=15, max_lines=1, field="title")
        cv.line(x + pad, y + 2.75, x + w - pad, y + 2.75, t.accent if dark else t.border, 1)
        items = data["items"]
        slot = min(1.75, (h - 3.4) / len(items))
        for i, it in enumerate(items):
            yy = y + 3.2 + i * slot
            cv.text(x + pad, yy - 0.05, 0.6, 0.7, "✓" if dark else "–", 15, t.accent if dark else t.muted, bold=True)
            cv.text(x + pad + 0.7, yy, w - 2 * pad - 0.7, slot - 0.2, it, 15, fg if dark else t.text, min_size=11,
                    max_lines=2, field=f"items[{i}]")
    if verdict:
        y = t.content_top + h + 0.6
        cv.rect(M, y, 0.16, 1.7, fill=t.accent)
        cv.text(M + 0.6, y, t.content_w - 0.6, 1.7, verdict, 18, t.primary, bold=True, min_size=13, max_lines=2,
                anchor="middle", field="verdict")
    footer(cv, source)


def chart(cv: Canvas, title, chart_type, categories, series, eyebrow=None, subtitle=None, insights=None,
          number_format=None, highlight=None, source=None, **_):
    """insights: strings or {"value": "+18%", "text": "..."} (max 3). highlight: index of the bar to accent (-1 = last)."""
    t, M = cv.t, cv.t.margin_x
    header(cv, title, eyebrow, subtitle)
    chart_w = t.content_w * (0.64 if insights else 1.0)
    cv.chart(M - 0.2, t.content_top, chart_w, t.content_h, chart_type, categories, series, number_format, highlight)
    if insights:
        _count(insights, 1, 3, "insights", cv.label)
        x = M + chart_w + 0.8
        w = t.content_w - chart_w - 0.8
        cv.rect(x, t.content_top, w, t.content_h, fill=t.surface)
        cv.text(x + 0.8, t.content_top + 0.7, w - 1.6, 0.5, "Principais leituras", 10.5, t.accent, bold=True,
                caps=True, spacing=160)
        slot = (t.content_h - 1.8) / len(insights)
        for i, ins in enumerate(insights):
            val, txt = _item(ins, ("value", "text"))
            y = t.content_top + 1.6 + i * slot
            if i:
                cv.line(x + 0.8, y - 0.25, x + w - 0.8, y - 0.25, t.border, 0.75)
            if val:
                cv.text(x + 0.8, y, w - 1.6, 1.3, val, 26, t.primary, bold=True, font="heading", min_size=16,
                        max_lines=1, field=f"insights[{i}].value")
                cv.text(x + 0.8, y + 1.35, w - 1.6, slot - 1.7, txt or "", 12.5, t.text, min_size=10,
                        field=f"insights[{i}].text")
            else:
                cv.text(x + 0.8, y, w - 1.6, slot - 0.5, txt, 15, t.text, min_size=11, field=f"insights[{i}]")
    footer(cv, source)


def table(cv: Canvas, title, columns, rows, eyebrow=None, subtitle=None, highlight_rows=None, total_row=False,
          takeaway=None, source=None, **_):
    """rows: list of lists (no header). highlight_rows: 0-based data rows to tint. total_row: style last row as total."""
    t, M = cv.t, cv.t.margin_x
    if not columns or not rows:
        raise PptxToolError("table needs columns and rows")
    if len(columns) > 7:
        raise ContentError(f"[{cv.label}] max 7 columns (got {len(columns)}). Remove or merge columns.")
    if len(rows) > 12:
        raise ContentError(f"[{cv.label}] max 12 rows per slide (got {len(rows)}). Split into two slides or group rows.")
    for r in rows:
        if len(r) != len(columns):
            raise PptxToolError(f"row {r} has {len(r)} values; expected {len(columns)}")
    header(cv, title, eyebrow, subtitle)
    data = [list(columns)] + [list(r) for r in rows]
    n = len(data)
    font = 15 if n <= 6 else 13.5 if n <= 9 else 12
    band = 2.6 if takeaway else 0
    row_h = min(1.45 if n <= 6 else 1.2, (t.content_h - band) / n)
    align = ["left"] + ["right" if all(_is_numeric(r[c]) for r in rows) else "left" for c in range(1, len(columns))]
    # widths proportional to content length, first column favoured
    lens = [max(len(str(r[c])) for r in data) for c in range(len(columns))]
    weights = [max(6, min(l, 40)) * (1.25 if c == 0 else 1) for c, l in enumerate(lens)]
    widths = [t.content_w * w / sum(weights) for w in weights]
    # make sure every cell fits on one/two lines at this font
    from . import fit
    for c, w in enumerate(widths):
        for r, row in enumerate(data):
            if len(fit.wrap(str(row[c]), font, (w - 0.5) * 28.35, t.body_font, r == 0)) > 2:
                raise ContentError(f"[{cv.label}] cell '{str(row[c])[:40]}' is too long; keep cells short "
                                   f"(numbers, labels, ≤ ~{int(w * 4)} chars in this column).")
    cv.table(M, t.content_top, t.content_w, data, widths, font, row_h, align,
             highlight_rows=set(highlight_rows or []), total_row=total_row)
    if takeaway:
        y = t.content_top + row_h * n + 0.9
        cv.rect(M, y, 0.16, 1.7, fill=t.accent)
        cv.text(M + 0.6, y, t.content_w - 0.6, 1.7, takeaway, 17, t.primary, bold=True, min_size=12, max_lines=2,
                anchor="middle", field="takeaway")
    footer(cv, source)


def timeline(cv: Canvas, title, steps, eyebrow=None, subtitle=None, source=None, **_):
    """steps: [{"date": "Jan", "title": "...", "text": "...", "status": "done|current|next"}] 3–6"""
    t, M = cv.t, cv.t.margin_x
    _count(steps, 3, 6, "steps", cv.label)
    header(cv, title, eyebrow, subtitle)
    n = len(steps)
    col = t.content_w / n
    ly = t.content_top + 4.0
    cv.line(M, ly, M + t.content_w, ly, t.border, 2.5)
    for i, s in enumerate(steps):
        if not isinstance(s, dict) or "title" not in s:
            raise PptxToolError("each step needs at least 'title' (and usually 'date', 'text')")
        st = s.get("status", "next")
        cx = M + col * i + col / 2
        if st == "done" or st == "current":
            cv.line(M + col * i + (0 if i == 0 else 0), ly, min(cx + (col / 2 if st == "done" else 0), M + t.content_w),
                    ly, t.accent, 2.5)
        d = 0.75 if st == "current" else 0.55
        if st == "current":
            cv.oval(cx - 0.65, ly - 0.65, 1.3, fill=tint(t, t.accent, 0.75))
        cv.oval(cx - d / 2, ly - d / 2, d, fill=t.accent if st in ("done", "current") else "#FFFFFF",
                line=None if st in ("done", "current") else t.muted, line_w=1.75)
        tx, tw = M + col * i + 0.25, col - 0.5
        if s.get("date"):
            cv.text(tx, ly - 1.9, tw, 0.8, s["date"], 15, t.accent if st != "next" else t.muted, bold=True,
                    align="center", caps=True, spacing=100, max_lines=1, min_size=10, field=f"steps[{i}].date")
        cv.text(tx, ly + 1.0, tw, 1.6, s["title"], 18, t.primary, bold=True, font="heading", align="center",
                min_size=12, max_lines=2, field=f"steps[{i}].title")
        if s.get("text"):
            cv.text(tx, ly + 2.75, tw, t.content_bottom - ly - 2.9, s["text"], 14, t.muted, align="center",
                    min_size=10, field=f"steps[{i}].text")
    footer(cv, source)


def process(cv: Canvas, title, steps, eyebrow=None, subtitle=None, source=None, **_):
    """steps: [{"title": "...", "value": "12.430 (optional metric)", "text": "..."}] 3–5 — chevron flow"""
    t, M = cv.t, cv.t.margin_x
    _count(steps, 3, 5, "steps", cv.label)
    header(cv, title, eyebrow, subtitle)
    n = len(steps)
    overlap = 0.35
    w = (t.content_w + overlap * (n - 1)) / n
    y, h = t.content_top + 0.6, 3.0
    has_values = any(isinstance(s, dict) and s.get("value") for s in steps)
    for i, s in enumerate(steps):
        ttl, txt = _item(s)
        val = s.get("value") if isinstance(s, dict) else None
        x = M + i * (w - overlap)
        color = [t.primary, t.secondary, t.accent, t.primary, t.secondary][i] if n > 3 else [t.primary, t.secondary, t.accent][i]
        cv.rect(x, y, w, h, fill=color, shape="pentagon" if i == 0 else "chevron")
        tx = x + (0.5 if i == 0 else 1.0)
        cv.text(tx, y + 0.5, w - 1.9, 0.5, f"Etapa {i + 1}", 10, "#FFFFFF", bold=True, caps=True, spacing=120)
        cv.text(tx, y + 1.05, w - 1.9, 1.6, ttl or "", 18, "#FFFFFF", bold=True, font="heading", min_size=11,
                max_lines=2, field=f"steps[{i}].title")
        ty = y + h + 0.8
        if has_values:
            if val:
                cv.text(x + 0.3, ty, w - 1.2, 1.5, val, 30, t.primary, bold=True, font="heading", min_size=16,
                        max_lines=1, field=f"steps[{i}].value")
            cv.line(x + 0.3, ty + 1.75, x + 1.5, ty + 1.75, color, 1.5)
            ty += 2.2
        if txt:
            cv.text(x + 0.3, ty, w - 1.2, t.content_bottom - ty, txt, 14.5, t.text, min_size=10,
                    field=f"steps[{i}].text", line_spacing=1.08)
    footer(cv, source)


def matrix(cv: Canvas, title, quadrants, eyebrow=None, subtitle=None, source=None, **_):
    """quadrants: 4 × {"title": "Forças", "items": ["..."]} (order: top-left, top-right, bottom-left, bottom-right)"""
    t, M = cv.t, cv.t.margin_x
    _count(quadrants, 4, 4, "quadrants", cv.label)
    header(cv, title, eyebrow, subtitle)
    gap = 0.5
    w, h = (t.content_w - gap) / 2, (t.content_h - gap) / 2
    colors = [t.primary, t.secondary, t.accent, t.muted]
    for i, q in enumerate(quadrants):
        c, r = i % 2, i // 2
        x, y = M + c * (w + gap), t.content_top + r * (h + gap)
        cv.rect(x, y, w, h, fill=t.surface)
        cv.rect(x, y, 0.16, h, fill=colors[i])
        cv.text(x + 0.7, y + 0.45, w - 1.2, 0.9, q.get("title", ""), 18, colors[i] if i != 3 else t.primary,
                bold=True, font="heading", min_size=13, max_lines=1, field=f"quadrants[{i}].title")
        items = q.get("items", [])
        _count(items, 1, 4, f"quadrants[{i}].items", cv.label)
        slot = min(1.25, (h - 1.6) / len(items))
        for j, it in enumerate(items):
            yy = y + 1.6 + j * slot
            cv.rect(x + 0.75, yy + 0.2, 0.18, 0.18, fill=colors[i])
            cv.text(x + 1.15, yy, w - 1.7, slot - 0.1, it, 14, t.text, min_size=10, max_lines=2,
                    field=f"quadrants[{i}].items[{j}]")
    footer(cv, source)


def quote(cv: Canvas, quote, author=None, role=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.surface)
    qw = t.content_w - 6
    _, qs = cv.text(M + 3.4, 6.2, qw, 7.2, quote, 32, t.primary, italic=True, font="heading", min_size=18,
                    anchor="top", field="quote")
    qh = cv.measure_h(quote, qs, qw, font="heading")
    block_top = (SLIDE_H - (qh + 3.3)) / 2 + 0.3
    q = cv.slide.shapes[-1]
    from .canvas import cm as _cm
    q.top = _cm(block_top)
    mark, _ = cv.text(M + 0.9, block_top - 3.0, 3, 4, "“", 180, t.accent, font="heading", name="tpl_quote_mark")
    mark.text_frame.paragraphs[0].runs[0].font.name = "Georgia"
    ay = block_top + qh + 0.8
    if author:
        cv.rect(M + 3.4, ay, 1.4, 0.1, fill=t.accent)
        cv.text(M + 3.4, ay + 0.4, 20, 0.8, author, 16, t.primary, bold=True, max_lines=1, min_size=12, field="author")
    if role:
        cv.text(M + 3.4, ay + 1.2, 20, 0.7, role, 13, t.muted, max_lines=1, min_size=10, field="role")
    footer(cv)


def big_number(cv: Canvas, value, statement, title=None, eyebrow=None, context=None, source=None, **_):
    t, M = cv.t, cv.t.margin_x
    if title:
        header(cv, title, eyebrow)
    top = t.content_top if title else 3.0
    h = t.content_bottom - top
    cv.text(M, top, t.content_w * 0.5, h, value, 170, t.accent, bold=True, font="heading", min_size=54,
            max_lines=1, anchor="middle", field="value")
    x = M + t.content_w * 0.52
    w = t.content_w * 0.48
    cv.rect(x, top + h / 2 - 3.2, 0.16, 6.4, fill=t.primary)
    cv.text(x + 0.8, top + h / 2 - 3.2, w - 0.8, 3.6 if context else 6.4, statement, 28, t.primary, bold=True,
            font="heading", min_size=17, anchor="bottom" if context else "middle", field="statement")
    if context:
        cv.text(x + 0.8, top + h / 2 + 0.7, w - 0.8, 2.5, context, 15, t.muted, min_size=11, field="context")
    footer(cv, source)


def image(cv: Canvas, title, image_path, points=None, caption=None, eyebrow=None, subtitle=None, source=None, **_):
    """Image on the left (keeps aspect ratio), text points on the right."""
    from ..core import resolve_path
    t, M = cv.t, cv.t.margin_x
    header(cv, title, eyebrow, subtitle)
    p = resolve_path(image_path, must_exist=True)
    iw = t.content_w * 0.56
    cv.rect(M, t.content_top, iw, t.content_h - (0.9 if caption else 0), fill=t.surface)
    cv.image_contain(p, M + 0.3, t.content_top + 0.3, iw - 0.6, t.content_h - 0.6 - (0.9 if caption else 0))
    if caption:
        cv.text(M, t.content_bottom - 0.6, iw, 0.6, caption, 10, t.muted, italic=True, max_lines=1, min_size=8,
                field="caption")
    if points:
        _count(points, 1, 5, "points", cv.label)
        x, w = M + iw + 1.0, t.content_w - iw - 1.0
        slot = min(2.8, t.content_h / len(points))
        for i, pnt in enumerate(points):
            ttl, txt = _item(pnt)
            y = t.content_top + i * slot
            cv.rect(x, y + 0.2, 0.26, 0.26, fill=t.accent)
            runs = ([(ttl + "  ", True, t.primary)] if ttl else []) + [(txt or "", False, t.text)]
            cv.text(x + 0.7, y, w - 0.7, slot - 0.3, None, 16, runs=runs, min_size=11, field=f"points[{i}]")
    footer(cv, source)


def closing(cv: Canvas, title="Obrigado", subtitle=None, contacts=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(-4, 8, 14, fill=t.secondary, transparency=82, name=DECO + "_1")
    cv.oval(SLIDE_W - 10, -4, 15, fill=t.secondary, transparency=86, name=DECO + "_2")
    cv.oval(SLIDE_W - 6.5, 14.2, 2.2, line=t.accent, line_w=1.25, name=DECO + "_3")
    cv.rect(M + 6, 6.0, 1.4, 0.14, fill=t.accent)
    cv.text(M + 6, 6.5, 20, 3.0, title, 48, t.on_primary, bold=True, font="heading", min_size=30, max_lines=2,
            field="title")
    if subtitle:
        cv.text(M + 6, 9.7, 20, 1.6, subtitle, 18, t.on_primary_muted, min_size=13, max_lines=2, field="subtitle")
    if contacts:
        _count(contacts, 1, 4, "contacts", cv.label)
        for i, c in enumerate(contacts):
            cv.text(M + 6, 12.4 + i * 0.85, 20, 0.75, c, 14, t.on_primary, max_lines=1, min_size=11,
                    field=f"contacts[{i}]")


LAYOUTS = {
    "cover": cover, "section": section, "agenda": agenda, "kpis": kpis, "bullets": bullets, "cards": cards,
    "comparison": comparison, "chart": chart, "table": table, "timeline": timeline, "process": process,
    "matrix": matrix, "quote": quote, "big_number": big_number, "image": image, "closing": closing,
}
