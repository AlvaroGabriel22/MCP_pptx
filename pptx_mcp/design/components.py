"""Slide layouts. Each function receives a Canvas and CONTENT ONLY; positions, sizes, colors and typography
come from the theme. Vertical positions FLOW from the measured height of the previous block, so nothing can
overlap; anything that cannot fit raises a ContentError that tells the agent what to shorten."""
from __future__ import annotations

import re

from ..core import PptxToolError, resolve_path, to_rgb
from . import fit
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


_NUM_RE = re.compile(r"^[\s\-+−▲▼(]*[R$€£US\s ]*[\d.,]+\s*(%|x|mi|mil|k|M|bi|pp|p\.p\.)?\)?\s*$", re.I)


def _is_numeric(v) -> bool:
    return isinstance(v, (int, float)) or bool(_NUM_RE.match(str(v or "")))


def _lines_h(cv: Canvas, size_pt: float, lines: int, bold=False, font="body", ls: float = 1.0) -> float:
    fam = cv.t.heading_font if font == "heading" else cv.t.body_font
    return lines * size_pt * fit.line_height(fam, bold) * ls / 28.3465


def _nlines(cv: Canvas, text, size, w, bold=False, font="body") -> int:
    fam = cv.t.heading_font if font == "heading" else cv.t.body_font
    return len(fit.wrap(str(text or ""), size, w * 28.3465, fam, bold))


def _pill(cv: Canvas, x, y, text, fg, bg, max_w, field):
    t = cv.t
    w = min(max_w, fit.text_width_pt(text, 11, t.body_font, True) / 28.3465 / fit.WIDTH_SAFETY + 0.9)
    cv.rect(x, y, w, 0.72, fill=bg, radius=0.5)
    cv.text(x + 0.1, y, w - 0.2, 0.72, text, 11, fg, bold=True, align="center", anchor="middle", min_size=9,
            max_lines=1, field=field)
    return w


# --------------------------------------------------------------------------- #
# chrome: header / footer / background
# --------------------------------------------------------------------------- #
def header(cv: Canvas, title, eyebrow=None, subtitle=None):
    t, M = cv.t, cv.t.margin_x
    _maxlen(title, 110, "title", cv.label)
    logo_w = 3.2 if t.logo_path else 0
    y = 1.2
    if eyebrow:
        _maxlen(eyebrow, 50, "eyebrow", cv.label)
        cv.rect(M, y + 0.2, 0.55, 0.09, fill=t.accent)
        cv.text(M + 0.8, y, t.content_w - 0.8 - logo_w, 0.55, eyebrow, TYPE["eyebrow"], t.accent, bold=True,
                caps=True, spacing=180, max_lines=1, min_size=9, field="eyebrow")
        y += 0.65
    r = cv.text(M, y, t.content_w - logo_w, 2.6, title, TYPE["h1"], t.primary, bold=True, font="heading",
                min_size=20, max_lines=2, field="title", line_spacing=0.95)
    r.shape.height = int((r.h + 0.1) * 360000)
    y += r.h
    if subtitle:
        _maxlen(subtitle, 160, "subtitle", cv.label)
        y += 0.2
        r = cv.text(M, y, t.content_w, 0.75, subtitle, 14, t.muted, min_size=11, max_lines=1, field="subtitle")
        y += r.h
    cv.ct = max(t.content_top, y + 0.85)
    if t.logo_path:
        cv.image_contain(resolve_path(t.logo_path, must_exist=True), SLIDE_W - M - 2.8, 1.0, 2.8, 1.0)


def footer(cv: Canvas, source=None, footer_text=None, dark=False):
    t, M = cv.t, cv.t.margin_x
    muted = t.on_primary_muted if dark else t.muted
    if source:
        _maxlen(source, 160, "source", cv.label)
        cv.text(M, t.source_y, t.content_w * 0.8, 0.45, f"Fonte: {source}", 9, muted, field="source", min_size=8,
                max_lines=1)
    ft = footer_text or t.footer_text
    if ft:
        cv.text(M, t.footer_y, t.content_w * 0.7, 0.42, ft, 9, muted, max_lines=1, min_size=8, field="footer")
    cv.text(SLIDE_W - M - 2, t.footer_y, 2, 0.42, "", 9, t.on_primary if dark else t.primary, bold=True,
            align="right", name=PAGE_NUMBER_NAME)


def background(cv: Canvas, color):
    cv.slide.background.fill.solid()
    cv.slide.background.fill.fore_color.rgb = to_rgb(color)
    cv.bg = color


# --------------------------------------------------------------------------- #
# Layouts
# --------------------------------------------------------------------------- #
def cover(cv: Canvas, title, subtitle=None, eyebrow=None, date=None, author=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(22.5, -5.5, 19.0, fill=t.secondary, transparency=80, name=DECO + "_1")
    cv.oval(28.0, 10.5, 10.5, fill=t.secondary, transparency=88, name=DECO + "_2")
    cv.oval(25.6, 14.3, 2.2, line=t.accent, line_w=1.25, name=DECO + "_3")
    TW = 19.5
    if t.logo_path:
        cv.image_contain(resolve_path(t.logo_path, must_exist=True), M, 1.3, 4.0, 1.4)
    y = 4.0
    if eyebrow:
        cv.text(M, y, TW, 0.6, eyebrow, 12, t.accent, bold=True, caps=True, spacing=220, field="eyebrow",
                min_size=10, max_lines=1)
        y += 0.95
    cv.rect(M, y, 1.4, 0.14, fill=t.accent)
    y += 0.5
    r = cv.text(M, y, TW, 5.6, title, TYPE["display"], t.on_primary, bold=True, font="heading", min_size=28,
                max_lines=3, field="title", line_spacing=0.92)
    r.shape.height = int((r.h + 0.1) * 360000)
    y += r.h + 0.6
    if subtitle:
        avail = 15.7 - y
        if avail < 0.8:
            raise ContentError(f"[{cv.label}] title is too long to also fit the subtitle. Shorten the title.")
        cv.text(M, y, TW - 1, min(avail, 2.6), subtitle, 18, t.on_primary_muted, min_size=13, max_lines=3,
                field="subtitle")
    meta = "   ·   ".join(x for x in (date, author) if x)
    if meta:
        cv.line(M, 16.25, M + TW - 1, 16.25, t.on_primary_muted, 0.5)
        cv.text(M, 16.55, TW - 1, 0.6, meta, 12, t.on_primary_muted, field="date/author", min_size=10, max_lines=1)


def section(cv: Canvas, title, number=None, subtitle=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(SLIDE_W - 9, -3, 14, fill=t.secondary, transparency=82, name=DECO + "_1")
    if number is not None:
        cv.text(M, 3.0, 14, 5.0, f"{int(number):02d}" if str(number).isdigit() else str(number), TYPE["big"],
                t.accent, bold=True, font="heading", field="number", min_size=60, max_lines=1)
    cv.rect(M, 8.6, 1.4, 0.14, fill=t.accent)
    r = cv.text(M, 9.1, 22, 3.4, title, 38, t.on_primary, bold=True, font="heading", min_size=26, max_lines=2,
                field="title")
    if subtitle:
        y = 9.1 + r.h + 0.5
        cv.text(M, y, 22, min(2.3, 16.6 - y), subtitle, 18, t.on_primary_muted, min_size=13, max_lines=2,
                field="subtitle")
    footer(cv, dark=True)


def agenda(cv: Canvas, items, title="Agenda", eyebrow=None, **_):
    t, M = cv.t, cv.t.margin_x
    _count(items, 2, 8, "items", cv.label)
    header(cv, title, eyebrow)
    cols = 1 if len(items) <= 5 else 2
    per_col = -(-len(items) // cols)
    gap = 1.2
    col_w = (t.content_w - (gap if cols == 2 else 0)) / cols
    row_h = min(2.45, cv.ch / per_col)
    parsed = [_item(it) for it in items]
    parsed = [((a or b), (b if a else None)) for a, b in parsed]
    tsize = cv.common_size([p[0] for p in parsed], col_w - 2.1, 0.9, 18, 13, bold=True, max_lines=1,
                           field="items.title")
    for i, (ttl, desc) in enumerate(parsed):
        c, r = divmod(i, per_col)
        x, y = M + c * (col_w + gap), cv.ct + r * row_h
        cv.text(x, y + 0.08, 1.9, 1.0, f"{i + 1:02d}", 22, t.accent, bold=True, font="heading", max_lines=1)
        tr = cv.text(x + 2.1, y + 0.1, col_w - 2.1, 0.9, ttl, tsize, t.primary, bold=True, max_lines=1,
                     field=f"items[{i}].title")
        if desc:
            dy = y + 0.1 + tr.h + 0.08
            cv.text(x + 2.1, dy, col_w - 2.1, y + row_h - 0.3 - dy, desc, 12, t.muted, min_size=10, max_lines=2,
                    field=f"items[{i}].text")
        cv.line(x, y + row_h - 0.15, x + col_w, y + row_h - 0.15, t.border, 0.75)
    footer(cv)


def kpis(cv: Canvas, title, kpis, eyebrow=None, subtitle=None, insight=None, source=None, **_):
    """kpis: [{"value": "R$ 482 mil", "label": "Receita", "delta": "+18% vs Q3", "good": "up", "note": "..."}]"""
    t, M = cv.t, cv.t.margin_x
    _count(kpis, 2, 4, "kpis", cv.label)
    for k in kpis:
        if not isinstance(k, dict) or "value" not in k or "label" not in k:
            raise PptxToolError("each kpi needs 'value' and 'label'")
    header(cv, title, eyebrow, subtitle)
    n, gap, pad = len(kpis), 0.6, 0.7
    w = (t.content_w - gap * (n - 1)) / n
    iw = w - 2 * pad
    top = cv.ct
    card_h = 7.0 if insight else min(8.6, cv.ch)
    lsize = cv.common_size([k["label"] for k in kpis], iw, 1.0, 13, 10, max_lines=2, field="kpis.label")
    vsize = cv.common_size([k["value"] for k in kpis], iw, 2.0, 44, 20, bold=True, font="heading",
                           max_lines=1, field="kpis.value")
    for i, k in enumerate(kpis):
        x = M + i * (w + gap)
        cv.rect(x, top, w, card_h, fill=t.surface)
        cv.rect(x, top, w, 0.12, fill=t.accent if i == 0 else t.primary)
        cv.text(x + pad, top + 0.6, iw, 1.0, k["label"], lsize, t.muted, max_lines=2, field=f"kpis[{i}].label")
        cv.text(x + pad, top + 1.75, iw, 2.0, k["value"], vsize, t.primary, bold=True, font="heading",
                max_lines=1, anchor="middle", field=f"kpis[{i}].value")
        cv.line(x + pad, top + 4.05, x + pad + 1.2, top + 4.05, t.accent if i == 0 else t.border, 1.5)
        yb = top + 4.45
        if k.get("delta"):
            d = str(k["delta"]).strip()
            up = not d.startswith(("-", "−", "▼"))
            good = (k.get("good", "up") == "up") == up
            color = t.positive if good else t.negative
            _pill(cv, x + pad, yb, ("▲ " if up else "▼ ") + d.lstrip("+-−▲▼ "), color, tint(t, color, 0.88),
                  iw, f"kpis[{i}].delta")
            yb += 1.0
        if k.get("note"):
            avail = top + card_h - 0.35 - yb
            if avail < 0.45:
                raise ContentError(f"[{cv.label}] no room for kpis[{i}].note: remove 'note' or the insight.")
            cv.text(x + pad, yb, iw, avail, k["note"], 11, t.muted, min_size=9, field=f"kpis[{i}].note")
    if insight:
        y = top + card_h + 0.7
        cv.rect(M, y, 0.16, 2.3, fill=t.accent)
        cv.text(M + 0.6, y, 6, 0.5, "Insight", 10.5, t.accent, bold=True, caps=True, spacing=180, max_lines=1)
        cv.text(M + 0.6, y + 0.6, t.content_w - 0.6, min(1.7, cv.cb - y - 0.6), insight, 18, t.primary, bold=True,
                min_size=13, max_lines=2, field="insight")
    footer(cv, source)


def bullets(cv: Canvas, title, points, eyebrow=None, subtitle=None, callout=None, source=None, **_):
    """points: strings or {"title","text"}. callout: {"value": "3,8x", "label": "ROAS médio"} or {"text": "..."}"""
    t, M = cv.t, cv.t.margin_x
    _count(points, 1, 6, "points", cv.label)
    header(cv, title, eyebrow, subtitle)
    left_w = t.content_w * (0.6 if callout else 1.0)
    cols = 2 if (not callout and len(points) >= 4) else 1
    per_col = -(-len(points) // cols)
    gap = 1.2
    col_w = (left_w - (gap if cols == 2 else 0)) / cols
    slot = min(3.4, cv.ch / per_col)
    size = 20 if per_col <= 3 else 17
    parsed = [_item(p) for p in points]
    tw = col_w - 0.8
    has_t = any(p[0] for p in parsed)
    tsize = cv.common_size([p[0] for p in parsed], tw, 1.0, size, 13, bold=True, font="heading", max_lines=1,
                           field="points.title") if has_t else size
    th = _lines_h(cv, tsize, 1, True, "heading") if has_t else 0
    body_h = slot - (th + 0.15 if has_t else 0) - 0.5
    bsize = cv.common_size([p[1] for p in parsed], tw, body_h, (size - 4) if has_t else size - 1, 11,
                           field="points.text")
    for i, (ttl, txt) in enumerate(parsed):
        c, r = divmod(i, per_col)
        x, y = M + c * (col_w + gap), cv.ct + r * slot
        cv.rect(x, y + 0.22, 0.3, 0.3, fill=t.accent)
        by = y
        if ttl:
            cv.text(x + 0.8, y, tw, th + 0.05, ttl, tsize, t.primary, bold=True, font="heading", max_lines=1,
                    field=f"points[{i}].title")
            by = y + th + 0.15
        cv.text(x + 0.8, by, tw, body_h, txt or "", bsize, t.text, field=f"points[{i}].text")
        if r < per_col - 1 and i < len(parsed) - 1:
            cv.line(x + 0.8, y + slot - 0.25, x + col_w, y + slot - 0.25, t.border, 0.75)
    if callout:
        x = M + left_w + 1.0
        w = t.content_w - left_w - 1.0
        cv.rect(x, cv.ct, w, cv.ch, fill=t.primary)
        cv.rect(x, cv.ct, w, 0.12, fill=t.accent)
        if callout.get("value"):
            mid = cv.ct + cv.ch / 2
            cv.text(x + 0.9, mid - 3.9, w - 1.8, 3.6, callout["value"], 72, t.accent, bold=True, font="heading",
                    min_size=30, max_lines=1, field="callout.value", anchor="bottom")
            cv.line(x + 0.9, mid + 0.15, x + 2.4, mid + 0.15, t.accent, 1.5)
            cv.text(x + 0.9, mid + 0.55, w - 1.8, cv.cb - mid - 1.3, callout.get("label", ""), 18, t.on_primary,
                    min_size=12, field="callout.label")
        else:
            cv.text(x + 0.9, cv.ct + 0.9, w - 1.8, cv.ch - 1.8, callout.get("text", ""), 22, t.on_primary,
                    bold=True, font="heading", min_size=14, field="callout.text", anchor="middle")
    footer(cv, source)


def cards(cv: Canvas, title, cards, eyebrow=None, subtitle=None, source=None, **_):
    """cards: [{"title": "...", "text": "...", "tag": "opcional"}] 2–4 items"""
    t, M = cv.t, cv.t.margin_x
    _count(cards, 2, 4, "cards", cv.label)
    header(cv, title, eyebrow, subtitle)
    n, gap, pad = len(cards), 0.6, 0.75
    w = (t.content_w - gap * (n - 1)) / n
    h = cv.ch
    items = [_item(c) for c in cards]
    has_tag = any(isinstance(c, dict) and c.get("tag") for c in cards)
    iw = w - 2 * pad
    tsize = cv.common_size([it[0] for it in items], iw, 2.0, 19, 14, bold=True, font="heading", max_lines=2,
                           field="cards.title")
    tlines = max(_nlines(cv, it[0], tsize, iw, True, "heading") for it in items)
    title_h = _lines_h(cv, tsize, tlines, True, "heading")
    body_y = 2.55 + title_h + 0.4
    body_h = h - body_y - (1.5 if has_tag else 0.5)
    bsize = cv.common_size([it[1] for it in items], iw, body_h, 14, 10.5, field="cards.text")
    for i, c in enumerate(cards):
        ttl, txt = items[i]
        x, y = M + i * (w + gap), cv.ct
        cv.rect(x, y, w, h, fill=t.surface)
        cv.rect(x, y, w, 0.12, fill=t.primary)
        fill = t.accent if i == 0 else t.primary
        cv.oval(x + pad, y + 0.75, 1.35, fill=fill)
        cv.text(x + pad, y + 0.75, 1.35, 1.35, f"{i + 1:02d}", 13, cv.on(fill), bold=True, align="center",
                anchor="middle", max_lines=1)
        cv.text(x + pad, y + 2.55, iw, title_h + 0.05, ttl or "", tsize, t.primary, bold=True, font="heading",
                max_lines=2, field=f"cards[{i}].title")
        cv.text(x + pad, y + body_y, iw, body_h, txt or "", bsize, t.text, field=f"cards[{i}].text")
        tag = c.get("tag") if isinstance(c, dict) else None
        if tag:
            _pill(cv, x + pad, y + h - 1.2, tag, t.primary, tint(t, t.accent, 0.8), iw, f"cards[{i}].tag")
    footer(cv, source)


def comparison(cv: Canvas, title, left, right, eyebrow=None, subtitle=None, verdict=None, source=None, **_):
    """left/right: {"title": "Hoje", "items": ["..."], "tag": "ANTES"}; right is highlighted."""
    t, M = cv.t, cv.t.margin_x
    for side in (left, right):
        if not isinstance(side, dict) or "items" not in side:
            raise PptxToolError("left/right need {'title', 'items': [...]} ")
    _count(left["items"], 1, 6, "left.items", cv.label)
    _count(right["items"], 1, 6, "right.items", cv.label)
    header(cv, title, eyebrow, subtitle)
    gap, pad = 0.8, 0.9
    w = (t.content_w - gap) / 2
    h = cv.ch - (2.4 if verdict else 0)
    has_tag = bool(left.get("tag") or right.get("tag"))
    ty = 0.7 + (0.6 if has_tag else 0)
    list_top = ty + 1.05 + 0.75
    n = max(len(left["items"]), len(right["items"]))
    slot = min(1.6, (h - list_top - 0.45) / n)
    iw = w - 2 * pad - 0.7
    isize = cv.common_size(left["items"] + right["items"], iw, slot - 0.2, 15, 11, max_lines=2, field="items")
    for side, data in enumerate((left, right)):
        dark = side == 1
        x, y = M + side * (w + gap), cv.ct
        cv.rect(x, y, w, h, fill=t.primary if dark else t.surface)
        fg = t.on_primary if dark else t.primary
        if data.get("tag"):
            cv.text(x + pad, y + 0.7, w - 2 * pad, 0.5, data["tag"], 10.5, t.accent, bold=True, caps=True,
                    spacing=180, max_lines=1, min_size=9, field="tag")
        cv.text(x + pad, y + ty, w - 2 * pad, 1.0, data.get("title", ""), 22, fg, bold=True, font="heading",
                min_size=15, max_lines=1, field="title")
        cv.line(x + pad, y + ty + 1.2, x + w - pad, y + ty + 1.2, t.accent if dark else t.border, 1)
        for i, it in enumerate(data["items"]):
            yy = y + list_top + i * slot
            cv.text(x + pad, yy, 0.6, 0.7, "✓" if dark else "–", isize, t.accent if dark else t.muted, bold=True,
                    max_lines=1)
            cv.text(x + pad + 0.7, yy, iw, slot - 0.2, it, isize, fg if dark else t.text, max_lines=2,
                    field=f"items[{i}]")
    if verdict:
        y = cv.ct + h + 0.6
        cv.rect(M, y, 0.16, 1.8, fill=t.accent)
        cv.text(M + 0.6, y, t.content_w - 0.6, 1.8, verdict, 18, t.primary, bold=True, min_size=13, max_lines=2,
                anchor="middle", field="verdict")
    footer(cv, source)


def chart(cv: Canvas, title, chart_type, categories, series, eyebrow=None, subtitle=None, insights=None,
          number_format=None, highlight=None, source=None, **_):
    """insights: strings or {"value": "+18%", "text": "..."} (max 3). highlight: index of the bar to accent (-1 = last)."""
    t, M = cv.t, cv.t.margin_x
    if insights:
        _count(insights, 1, 3, "insights", cv.label)
    header(cv, title, eyebrow, subtitle)
    chart_w = t.content_w * (0.64 if insights else 1.0)
    cv.chart(M, cv.ct, chart_w, cv.ch, chart_type, categories, series, number_format, highlight)
    if insights:
        x = M + chart_w + 0.8
        w = t.content_w - chart_w - 0.8
        iw = w - 1.6
        cv.rect(x, cv.ct, w, cv.ch, fill=t.surface)
        cv.text(x + 0.8, cv.ct + 0.7, iw, 0.5, "Principais leituras", 10.5, t.accent, bold=True, caps=True,
                spacing=160, max_lines=1, min_size=9)
        slot = (cv.ch - 1.7) / len(insights)
        for i, ins in enumerate(insights):
            val, txt = _item(ins, ("value", "text"))
            y = cv.ct + 1.6 + i * slot
            if i:
                cv.line(x + 0.8, y - 0.25, x + w - 0.8, y - 0.25, t.border, 0.75)
            if val:
                vr = cv.text(x + 0.8, y, iw, 1.25, val, 26, t.primary, bold=True, font="heading", min_size=16,
                             max_lines=1, field=f"insights[{i}].value")
                ty = y + vr.h + 0.15
                cv.text(x + 0.8, ty, iw, y + slot - 0.5 - ty, txt or "", 12.5, t.text, min_size=10,
                        field=f"insights[{i}].text")
            else:
                cv.text(x + 0.8, y, iw, slot - 0.55, txt, 15, t.text, min_size=11, field=f"insights[{i}]")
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
    base_h = min(1.45 if n <= 6 else 1.2, (cv.ch - band) / n)
    align = ["left"] + ["right" if all(_is_numeric(r[c]) for r in rows) else "left" for c in range(1, len(columns))]
    lens = [max(len(str(r[c])) for r in data) for c in range(len(columns))]
    weights = [max(6, min(l, 40)) * (1.25 if c == 0 else 1) for c, l in enumerate(lens)]
    widths = [t.content_w * wt / sum(weights) for wt in weights]
    def layout_rows(font):
        hs = []
        for ri, row in enumerate(data):
            size = max(font - 1, 9.5) if ri == 0 else font
            bold = ri == 0 or (total_row and ri == n - 1)
            lines = 1
            for c, wc in enumerate(widths):
                txt = str(row[c]).upper() if ri == 0 else str(row[c])
                avail = (wc - 0.5) * 28.3465
                nl = len(fit.wrap(txt, size, avail, t.body_font, bold, 0.6 if ri == 0 else 0))
                if nl > 2 or not fit.longest_word_fits(txt, size, avail, t.body_font, bold, 0.6 if ri == 0 else 0):
                    return None, (row[c], wc)
                lines = max(lines, nl)
            hs.append(max(base_h, _lines_h(cv, size, lines, bold) + 0.3))
        return hs, None

    for f in (font, font - 1.5, font - 3, 10.5):
        row_hs, bad = layout_rows(f)
        if row_hs and sum(row_hs) + band <= cv.ch + 0.01:
            font = f
            break
    else:
        if bad:
            raise ContentError(f"[{cv.label}] cell '{str(bad[0])[:40]}' is too long; keep cells short "
                               f"(≤ ~{int(bad[1] * 3.5)} chars in this column) or use fewer columns.")
        raise ContentError(f"[{cv.label}] table is too tall for the slide. Use fewer rows or shorter cells, "
                           "or split the table.")
    total_h = sum(row_hs)
    cv.table(M, cv.ct, t.content_w, data, widths, font, row_hs, align,
             highlight_rows=set(highlight_rows or []), total_row=total_row)
    if takeaway:
        y = cv.ct + total_h + 0.8
        cv.rect(M, y, 0.16, 1.7, fill=t.accent)
        cv.text(M + 0.6, y, t.content_w - 0.6, 1.7, takeaway, 17, t.primary, bold=True, min_size=12, max_lines=2,
                anchor="middle", field="takeaway")
    footer(cv, source)


def timeline(cv: Canvas, title, steps, eyebrow=None, subtitle=None, source=None, **_):
    """steps: [{"date": "Jan", "title": "...", "text": "...", "status": "done|current|next"}] 3–6"""
    t, M = cv.t, cv.t.margin_x
    _count(steps, 3, 6, "steps", cv.label)
    for s in steps:
        if not isinstance(s, dict) or "title" not in s:
            raise PptxToolError("each step needs at least 'title' (and usually 'date', 'text')")
    header(cv, title, eyebrow, subtitle)
    n = len(steps)
    col = t.content_w / n
    tw = col - 0.5
    tsize = cv.common_size([s["title"] for s in steps], tw, 1.7, 18, 12, bold=True, font="heading", max_lines=2,
                           field="steps.title")
    tl = max(_nlines(cv, s["title"], tsize, tw, True, "heading") for s in steps)
    title_h = _lines_h(cv, tsize, tl, True, "heading")
    texts = [s.get("text") for s in steps]
    ly_min = cv.ct + 2.0
    max_text_h = cv.cb - (ly_min + 0.9 + title_h + 0.3)
    xsize = cv.common_size(texts, tw, max_text_h, 14, 10, field="steps.text") if any(texts) else 14
    need_text = max((cv.measure_h(x, xsize, tw) for x in texts if x), default=0)
    block = 2.0 + 0.9 + title_h + 0.3 + need_text
    ly = ly_min + max(0.0, (cv.ch - block) / 2.5)
    text_y = ly + 0.9 + title_h + 0.3
    text_h = cv.cb - text_y
    cv.line(M, ly, M + t.content_w, ly, t.border, 2.5)
    for i, s in enumerate(steps):
        st = s.get("status", "next")
        cx = M + col * i + col / 2
        if st in ("done", "current"):
            cv.line(M + col * i, ly, cx + (col / 2 if st == "done" else 0), ly, t.accent, 2.5)
    for i, s in enumerate(steps):
        st = s.get("status", "next")
        cx = M + col * i + col / 2
        d = 0.75 if st == "current" else 0.55
        if st == "current":
            cv.oval(cx - 0.65, ly - 0.65, 1.3, fill=tint(t, t.accent, 0.75), name=DECO + "_halo")
        cv.oval(cx - d / 2, ly - d / 2, d, fill=t.accent if st in ("done", "current") else "#FFFFFF",
                line=None if st in ("done", "current") else t.muted, line_w=1.75, name=DECO + "_dot")
        tx = M + col * i + 0.25
        if s.get("date"):
            cv.text(tx, ly - 1.75, tw, 0.75, s["date"], 15, t.accent if st != "next" else t.muted, bold=True,
                    align="center", caps=True, spacing=100, max_lines=1, min_size=10, field=f"steps[{i}].date")
        cv.text(tx, ly + 0.9, tw, title_h + 0.05, s["title"], tsize, t.primary, bold=True, font="heading",
                align="center", max_lines=2, field=f"steps[{i}].title")
        if s.get("text"):
            cv.text(tx, text_y, tw, text_h, s["text"], xsize, t.muted, align="center", field=f"steps[{i}].text")
    footer(cv, source)


def process(cv: Canvas, title, steps, eyebrow=None, subtitle=None, source=None, **_):
    """steps: [{"title": "...", "value": "12.430 (optional metric)", "text": "..."}] 3–5 — chevron flow"""
    t, M = cv.t, cv.t.margin_x
    _count(steps, 3, 5, "steps", cv.label)
    header(cv, title, eyebrow, subtitle)
    n = len(steps)
    overlap = 0.35
    w = (t.content_w + overlap * (n - 1)) / n
    y, h = cv.ct + 0.3, 3.0
    notch = 0.28 * h
    parsed = [_item(s) for s in steps]
    vals = [s.get("value") if isinstance(s, dict) else None for s in steps]
    palette = [t.primary, t.secondary, t.accent, t.primary, t.secondary]
    inner_w = w - notch * 2 - 0.5
    tsize = cv.common_size([p[0] for p in parsed], inner_w, 1.75, 18, 11, bold=True, font="heading",
                           max_lines=2, field="steps.title")
    bw = w - overlap - 0.6
    vsize = cv.common_size(vals, bw, 1.4, 30, 16, bold=True, font="heading", max_lines=1,
                           field="steps.value") if any(vals) else 30
    ty0 = y + h + 0.8 + (2.15 if any(vals) else 0)
    xsize = cv.common_size([p[1] for p in parsed], bw, cv.cb - ty0, 14.5, 10, field="steps.text") \
        if any(p[1] for p in parsed) else 14.5
    for i, (ttl, txt) in enumerate(parsed):
        x = M + i * (w - overlap)
        fill = palette[i]
        cv.rect(x, y, w, h, fill=fill, shape="pentagon" if i == 0 else "chevron")
        tx = x + (0.5 if i == 0 else notch + 0.3)
        fg = cv.on(fill)
        cv.text(tx, y + 0.45, inner_w, 0.5, f"Etapa {i + 1}", 10, fg, bold=True, caps=True, spacing=120,
                max_lines=1, min_size=9)
        cv.text(tx, y + 1.0, inner_w, 1.75, ttl or "", tsize, fg, bold=True, font="heading", max_lines=2,
                field=f"steps[{i}].title")
        ty = y + h + 0.8
        if any(vals):
            if vals[i]:
                cv.text(x + 0.3, ty, bw, 1.4, vals[i], vsize, t.primary, bold=True, font="heading", max_lines=1,
                        field=f"steps[{i}].value")
            cv.line(x + 0.3, ty + 1.65, x + 1.5, ty + 1.65, fill, 1.5)
            ty = ty0
        if txt:
            cv.text(x + 0.3, ty, bw, cv.cb - ty, txt, xsize, t.text, field=f"steps[{i}].text")
    footer(cv, source)


def matrix(cv: Canvas, title, quadrants, eyebrow=None, subtitle=None, source=None, **_):
    """quadrants: 4 × {"title": "Forças", "items": ["..."]} (order: top-left, top-right, bottom-left, bottom-right)"""
    t, M = cv.t, cv.t.margin_x
    _count(quadrants, 4, 4, "quadrants", cv.label)
    for i, q in enumerate(quadrants):
        _count(q.get("items", []), 1, 4, f"quadrants[{i}].items", cv.label)
    header(cv, title, eyebrow, subtitle)
    gap = 0.5
    w, h = (t.content_w - gap) / 2, (cv.ch - gap) / 2
    colors = [t.primary, t.secondary, t.accent, t.muted]
    nmax = max(len(q["items"]) for q in quadrants)
    slot = min(1.25, (h - 1.75) / nmax)
    iw = w - 1.75
    isize = cv.common_size([it for q in quadrants for it in q["items"]], iw, slot - 0.12, 14, 10, max_lines=2,
                           field="quadrants.items")
    for i, q in enumerate(quadrants):
        c, r = i % 2, i // 2
        x, y = M + c * (w + gap), cv.ct + r * (h + gap)
        cv.rect(x, y, w, h, fill=t.surface)
        cv.rect(x, y, 0.16, h, fill=colors[i])
        cv.text(x + 0.7, y + 0.45, w - 1.2, 0.9, q.get("title", ""), 18, colors[i] if i != 3 else t.primary,
                bold=True, font="heading", min_size=13, max_lines=1, field=f"quadrants[{i}].title")
        for j, it in enumerate(q["items"]):
            yy = y + 1.6 + j * slot
            cv.rect(x + 0.75, yy + 0.18, 0.18, 0.18, fill=colors[i])
            cv.text(x + 1.15, yy, iw, slot - 0.12, it, isize, t.text, max_lines=2,
                    field=f"quadrants[{i}].items[{j}]")
    footer(cv, source)


def quote(cv: Canvas, quote, author=None, role=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.surface)
    qx, qw = M + 3.4, t.content_w - 6
    r = cv.text(qx, 5.0, qw, 7.2, quote, 32, t.primary, italic=True, font="heading", min_size=18, field="quote")
    block_h = r.h + (2.2 if author else 0) + (0.8 if role else 0)
    block_top = max(3.6, (SLIDE_H - block_h) / 2 - 0.2)
    r.shape.top = int(block_top * 360000)
    r.shape.height = int((r.h + 0.1) * 360000)
    mark = cv.text(M + 0.9, block_top - 2.9, 3, 7.2, "“", 160, t.accent, font="heading", name="tpl_quote_mark",
                   keep_color=True)
    mark.shape.text_frame.paragraphs[0].runs[0].font.name = "Georgia"
    ay = block_top + r.h + 0.8
    if author:
        cv.rect(qx, ay, 1.4, 0.1, fill=t.accent)
        cv.text(qx, ay + 0.4, 20, 0.8, author, 16, t.primary, bold=True, max_lines=1, min_size=12, field="author")
    if role:
        cv.text(qx, ay + 1.25, 20, 0.7, role, 13, t.muted, max_lines=1, min_size=10, field="role")
    footer(cv)


def big_number(cv: Canvas, value, statement, title=None, eyebrow=None, context=None, source=None, **_):
    t, M = cv.t, cv.t.margin_x
    if title:
        header(cv, title, eyebrow)
    top = cv.ct if title else 3.0
    h = cv.cb - top
    cv.text(M, top, t.content_w * 0.48, h, value, 170, t.primary, bold=True, font="heading", min_size=54,
            max_lines=1, anchor="middle", field="value")
    x = M + t.content_w * 0.52
    w = t.content_w * 0.48
    mid = top + h / 2
    cv.rect(x, mid - 3.2, 0.16, 6.4, fill=t.accent)
    if context:
        cv.text(x + 0.8, mid - 3.2, w - 0.8, 3.5, statement, 28, t.primary, bold=True, font="heading",
                min_size=17, max_lines=3, anchor="bottom", field="statement")
        cv.text(x + 0.8, mid + 0.65, w - 0.8, 2.5, context, 15, t.muted, min_size=11, max_lines=3, field="context")
    else:
        cv.text(x + 0.8, mid - 3.2, w - 0.8, 6.4, statement, 28, t.primary, bold=True, font="heading",
                min_size=17, anchor="middle", field="statement")
    footer(cv, source)


def image(cv: Canvas, title, image_path, points=None, caption=None, eyebrow=None, subtitle=None, source=None, **_):
    """Image on the left (keeps aspect ratio), text points on the right."""
    t, M = cv.t, cv.t.margin_x
    if points:
        _count(points, 1, 5, "points", cv.label)
    header(cv, title, eyebrow, subtitle)
    p = resolve_path(image_path, must_exist=True)
    iw = t.content_w * 0.56
    cap = 0.85 if caption else 0
    cv.rect(M, cv.ct, iw, cv.ch - cap, fill=t.surface)
    cv.image_contain(p, M + 0.3, cv.ct + 0.3, iw - 0.6, cv.ch - 0.6 - cap)
    if caption:
        cv.text(M, cv.cb - 0.55, iw, 0.55, caption, 10, t.muted, italic=True, max_lines=1, min_size=8,
                field="caption")
    if points:
        x, w = M + iw + 1.0, t.content_w - iw - 1.0
        slot = min(2.8, cv.ch / len(points))
        parsed = [_item(p) for p in points]
        joined = [((a + " — ") if a else "") + (b or "") for a, b in parsed]
        psize = cv.common_size(joined, w - 0.7, slot - 0.35, 16, 11, bold=True, field="points")
        for i, (ttl, txt) in enumerate(parsed):
            y = cv.ct + i * slot
            cv.rect(x, y + 0.2, 0.26, 0.26, fill=t.accent)
            runs = ([(ttl + " — ", True, t.primary)] if ttl else []) + [(txt or "", False, t.text)]
            cv.text(x + 0.7, y, w - 0.7, slot - 0.35, None, psize, runs=runs, field=f"points[{i}]")
    footer(cv, source)


def closing(cv: Canvas, title="Obrigado", subtitle=None, contacts=None, **_):
    t, M = cv.t, cv.t.margin_x
    background(cv, t.primary)
    cv.oval(-4, 8, 14, fill=t.secondary, transparency=82, name=DECO + "_1")
    cv.oval(SLIDE_W - 10, -4, 15, fill=t.secondary, transparency=86, name=DECO + "_2")
    cv.oval(SLIDE_W - 6.5, 14.2, 2.2, line=t.accent, line_w=1.25, name=DECO + "_3")
    if contacts:
        _count(contacts, 1, 4, "contacts", cv.label)
    x, w = M + 9.0, 18.0
    cv.rect(x, 5.4, 1.4, 0.14, fill=t.accent)
    r = cv.text(x, 5.9, w, 3.2, title, 48, t.on_primary, bold=True, font="heading", min_size=30, max_lines=2,
                field="title")
    y = 5.9 + r.h + 0.5
    if subtitle:
        s = cv.text(x, y, w, 2.0, subtitle, 18, t.on_primary_muted, min_size=13, max_lines=2, field="subtitle")
        y += s.h + 0.7
    for i, c in enumerate(contacts or []):
        cv.text(x, y + i * 0.8, w, 0.75, c, 14, t.on_primary, max_lines=1, min_size=11, field=f"contacts[{i}]")


LAYOUTS = {
    "cover": cover, "section": section, "agenda": agenda, "kpis": kpis, "bullets": bullets, "cards": cards,
    "comparison": comparison, "chart": chart, "table": table, "timeline": timeline, "process": process,
    "matrix": matrix, "quote": quote, "big_number": big_number, "image": image, "closing": closing,
}
