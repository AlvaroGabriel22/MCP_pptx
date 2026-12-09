"""Designed slides: the agent supplies CONTENT, the design system decides layout, colors and typography."""
from __future__ import annotations

from typing import Literal

from .core import PptxToolError, close_session, get_session, new_session, open_pptx, resolve_path, tool
from .design import components as C
from .design.canvas import Canvas, ContentError
from .design.fit import metrics_source
from .design.theme import PRESETS, SLIDE_H, SLIDE_W, load_theme
from .ops_presentation import _delete_slide, _move
from .core import to_emu
from .audit import audit_presentation


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def _theme_of(s):
    th = s.meta.get("theme")
    if th is None:
        th = s.meta["theme"] = load_theme(None)
    return th


def _blank_layout(prs):
    layouts = [l for m in prs.slide_masters for l in m.slide_layouts]
    for l in layouts:
        if l.name.strip().lower() in ("blank", "em branco", "branco", "vazio"):
            return l
    return min(layouts, key=lambda l: len(l.placeholders))


def render(layout: str, content: dict, position: int | None = None, pres_id: str | None = None,
           label: str | None = None) -> dict:
    s = get_session(pres_id)
    if layout not in C.LAYOUTS:
        raise PptxToolError(f"Unknown layout '{layout}'. Available: {list(C.LAYOUTS)}")
    theme = _theme_of(s)
    if abs(s.prs.slide_width - to_emu(SLIDE_W)) > 20000 or abs(s.prs.slide_height - to_emu(SLIDE_H)) > 20000:
        raise PptxToolError("Designed slides require 16:9 (33.87 x 19.05 cm). Use create_presentation(slide_size='16:9').")
    slide = s.prs.slides.add_slide(_blank_layout(s.prs))
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)
    n = len(s.prs.slides)
    cv = Canvas(slide, theme, label or f"slide {position or n} ({layout})")
    try:
        C.LAYOUTS[layout](cv, **{k: v for k, v in content.items() if v is not None})
    except TypeError as e:
        _delete_slide(s.prs, n - 1)
        raise PptxToolError(f"[{layout}] invalid fields: {e}")
    except Exception:
        _delete_slide(s.prs, n - 1)
        raise
    if position is not None and position != n:
        _move(s.prs, n, position)
        n = position
    slide.name = f"tpl:{layout}"
    renumber(s.prs)
    return {"slide_number": n, "layout": layout, "warnings": cv.warnings}


def renumber(prs):
    for i, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            if sh.name == C.PAGE_NUMBER_NAME and sh.has_text_frame:
                p = sh.text_frame.paragraphs[0]
                if p.runs:
                    p.runs[0].text = f"{i:02d}"


# --------------------------------------------------------------------------- #
# theme tools
# --------------------------------------------------------------------------- #
@tool(batchable=False)
def list_themes() -> dict:
    """List built-in visual themes (colors/fonts). Use set_theme or create_presentation(theme=...)."""
    return {"themes": {k: {"primary": v.primary, "accent": v.accent, "secondary": v.secondary,
                           "fonts": [v.heading_font, v.body_font]} for k, v in PRESETS.items()},
            "custom": "Pass a JSON path or an object like {'base': 'executivo', 'primary': '#123456', "
                      "'accent': '#FF9900', 'logo_path': 'C:/logo.png', 'footer_text': 'Empresa · Confidencial'}"}


@tool(batchable=False)
def set_theme(theme: str | dict = "executivo", footer_text: str | None = None, logo_path: str | None = None,
              pres_id: str | None = None) -> dict:
    """Choose the visual identity for the designed slides of this presentation (apply BEFORE adding slides).
    theme: preset name ('executivo', 'moderno', 'vibrante', 'verde'), JSON file path, or an override object.
    footer_text: e.g. 'ACME · Confidencial'. logo_path: PNG shown on cover and slide headers."""
    s = get_session(pres_id)
    th = load_theme(theme)
    if footer_text is not None or logo_path is not None:
        from dataclasses import replace
        th = replace(th, footer_text=footer_text or th.footer_text,
                     logo_path=str(resolve_path(logo_path, must_exist=True)) if logo_path else th.logo_path)
    s.meta["theme"] = th
    return {"theme": th.name, "primary": th.primary, "accent": th.accent, "fonts": [th.heading_font, th.body_font],
            "text_metrics": metrics_source(th.body_font)}


# --------------------------------------------------------------------------- #
# one tool per layout (typed, so the agent sees exactly which content is needed)
# --------------------------------------------------------------------------- #
@tool()
def slide_cover(title: str, subtitle: str | None = None, eyebrow: str | None = None, date: str | None = None,
                author: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """Cover slide (dark background, large title). title ≤ ~70 chars; eyebrow = small label above (e.g. 'Relatório Q4')."""
    return render("cover", dict(title=title, subtitle=subtitle, eyebrow=eyebrow, date=date, author=author), position, pres_id)


@tool()
def slide_section(title: str, number: int | None = None, subtitle: str | None = None, position: int | None = None,
                  pres_id: str | None = None) -> dict:
    """Section divider (dark, big number 01/02...)."""
    return render("section", dict(title=title, number=number, subtitle=subtitle), position, pres_id)


@tool()
def slide_agenda(items: list, title: str = "Agenda", eyebrow: str | None = None, position: int | None = None,
                 pres_id: str | None = None) -> dict:
    """Agenda with numbered items (2–8). items: strings or {"title": "...", "text": "short description"}."""
    return render("agenda", dict(items=items, title=title, eyebrow=eyebrow), position, pres_id)


@tool()
def slide_kpis(title: str, kpis: list[dict], eyebrow: str | None = None, subtitle: str | None = None,
               insight: str | None = None, source: str | None = None, position: int | None = None,
               pres_id: str | None = None) -> dict:
    """KPI cards (2–4) + optional insight. Each kpi: {"value": "R$ 482 mil", "label": "Receita atribuída",
    "delta": "+18% vs Q3", "good": "up"|"down" (is going up good? CPL → 'down'), "note": "optional"}.
    title should be the conclusion ('Receita cresceu 18% com ROAS estável'), not a topic ('Resultados')."""
    return render("kpis", dict(title=title, kpis=kpis, eyebrow=eyebrow, subtitle=subtitle, insight=insight,
                               source=source), position, pres_id)


@tool()
def slide_bullets(title: str, points: list, eyebrow: str | None = None, subtitle: str | None = None,
                  callout: dict | None = None, source: str | None = None, position: int | None = None,
                  pres_id: str | None = None) -> dict:
    """Key points (1–6) with optional highlight panel. points: strings or {"title": "Bold lead", "text": "detail"}.
    callout: {"value": "3,8x", "label": "ROAS médio no trimestre"} or {"text": "short strong statement"}."""
    return render("bullets", dict(title=title, points=points, eyebrow=eyebrow, subtitle=subtitle, callout=callout,
                                  source=source), position, pres_id)


@tool()
def slide_cards(title: str, cards: list, eyebrow: str | None = None, subtitle: str | None = None,
                source: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """2–4 numbered cards side by side (pillars, options, initiatives). cards: {"title", "text", "tag" (optional)}."""
    return render("cards", dict(title=title, cards=cards, eyebrow=eyebrow, subtitle=subtitle, source=source),
                  position, pres_id)


@tool()
def slide_comparison(title: str, left: dict, right: dict, eyebrow: str | None = None, subtitle: str | None = None,
                     verdict: str | None = None, source: str | None = None, position: int | None = None,
                     pres_id: str | None = None) -> dict:
    """Two-column comparison; RIGHT side is highlighted (use it for the recommended option / 'depois').
    left/right: {"title": "Hoje", "tag": "ANTES", "items": ["≤6 short items"]}. verdict: one-line conclusion."""
    return render("comparison", dict(title=title, left=left, right=right, eyebrow=eyebrow, subtitle=subtitle,
                                     verdict=verdict, source=source), position, pres_id)


@tool()
def slide_chart(title: str, chart_type: Literal["column", "column_stacked", "bar", "bar_stacked", "line", "area",
                                                "pie", "doughnut"],
                categories: list, series: list[dict], eyebrow: str | None = None, subtitle: str | None = None,
                insights: list | None = None, number_format: str | None = None, highlight: int | None = None,
                source: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """Native chart styled by the theme + optional insights panel (1–3; strings or {"value": "+18%", "text": "..."}).
    series: [{"name": "Receita", "values": [..]}] (≤5). highlight: bar index to accent (-1 = last).
    number_format (Excel): '0', '#,##0', '0.0%', '"R$" #,##0'."""
    return render("chart", dict(title=title, chart_type=chart_type, categories=categories, series=series,
                                eyebrow=eyebrow, subtitle=subtitle, insights=insights, number_format=number_format,
                                highlight=highlight, source=source), position, pres_id)


@tool()
def slide_table(title: str, columns: list[str], rows: list[list], eyebrow: str | None = None,
                subtitle: str | None = None, highlight_rows: list[int] | None = None, total_row: bool = False,
                takeaway: str | None = None, source: str | None = None, position: int | None = None,
                pres_id: str | None = None) -> dict:
    """Clean consulting-style table (≤7 columns, ≤12 rows). Numeric columns are right-aligned automatically.
    highlight_rows: 0-based data rows to tint. total_row: last row styled as total. takeaway: conclusion line."""
    return render("table", dict(title=title, columns=columns, rows=rows, eyebrow=eyebrow, subtitle=subtitle,
                                highlight_rows=highlight_rows, total_row=total_row, takeaway=takeaway, source=source),
                  position, pres_id)


@tool()
def slide_timeline(title: str, steps: list[dict], eyebrow: str | None = None, subtitle: str | None = None,
                   source: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """Horizontal timeline (3–6 steps): {"date": "Jan/27", "title": "...", "text": "...", "status": "done|current|next"}."""
    return render("timeline", dict(title=title, steps=steps, eyebrow=eyebrow, subtitle=subtitle, source=source),
                  position, pres_id)


@tool()
def slide_process(title: str, steps: list, eyebrow: str | None = None, subtitle: str | None = None,
                  source: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """Process / funnel in chevrons (3–5 steps): {"title": "short", "value": "12.430" (optional metric), "text": "description"}."""
    return render("process", dict(title=title, steps=steps, eyebrow=eyebrow, subtitle=subtitle, source=source),
                  position, pres_id)


@tool()
def slide_matrix(title: str, quadrants: list[dict], eyebrow: str | None = None, subtitle: str | None = None,
                 source: str | None = None, position: int | None = None, pres_id: str | None = None) -> dict:
    """2x2 matrix / SWOT: 4 × {"title": "Forças", "items": ["≤4 short items"]} (TL, TR, BL, BR)."""
    return render("matrix", dict(title=title, quadrants=quadrants, eyebrow=eyebrow, subtitle=subtitle,
                                 source=source), position, pres_id)


@tool()
def slide_quote(quote: str, author: str | None = None, role: str | None = None, position: int | None = None,
                pres_id: str | None = None) -> dict:
    """Testimonial / quote slide."""
    return render("quote", dict(quote=quote, author=author, role=role), position, pres_id)


@tool()
def slide_big_number(value: str, statement: str, title: str | None = None, eyebrow: str | None = None,
                     context: str | None = None, source: str | None = None, position: int | None = None,
                     pres_id: str | None = None) -> dict:
    """One huge number + what it means. value ≤ ~8 chars ('3,8x', '+42%', 'R$ 2,4 mi')."""
    return render("big_number", dict(value=value, statement=statement, title=title, eyebrow=eyebrow,
                                     context=context, source=source), position, pres_id)


@tool()
def slide_image(title: str, image_path: str, points: list | None = None, caption: str | None = None,
                eyebrow: str | None = None, subtitle: str | None = None, source: str | None = None,
                position: int | None = None, pres_id: str | None = None) -> dict:
    """Image/screenshot (left, aspect kept) + up to 5 points on the right."""
    return render("image", dict(title=title, image_path=image_path, points=points, caption=caption,
                                eyebrow=eyebrow, subtitle=subtitle, source=source), position, pres_id)


@tool()
def slide_closing(title: str = "Obrigado", subtitle: str | None = None, contacts: list[str] | None = None,
                  position: int | None = None, pres_id: str | None = None) -> dict:
    """Closing slide (dark). contacts: up to 4 lines (e-mail, phone, site)."""
    return render("closing", dict(title=title, subtitle=subtitle, contacts=contacts), position, pres_id)


# --------------------------------------------------------------------------- #
# whole deck in one call
# --------------------------------------------------------------------------- #
@tool(batchable=False)
def build_deck(slides: list[dict], output_path: str, theme: str | dict = "executivo",
               footer_text: str | None = None, logo_path: str | None = None,
               template_path: str | None = None) -> dict:
    """Build and save a complete designed deck in ONE call. Best option for quality and speed.

    slides: [{"layout": "<name>", ...content fields of that layout...}], layouts:
      cover, section, agenda, kpis, bullets, cards, comparison, chart, table, timeline, process, matrix,
      quote, big_number, image, closing  (fields = the parameters of the matching slide_<layout> tool).
    All slides are validated; if any content does not fit, NOTHING is saved and every problem is returned
    so you can shorten/split the content and call again. template_path: optional corporate .pptx/.potx
    (its masters/backgrounds are kept; slides are drawn on its blank layout)."""
    prs = open_pptx(template_path)
    if template_path is None:
        prs.slide_width, prs.slide_height = to_emu(SLIDE_W), to_emu(SLIDE_H)
    else:
        for _ in range(len(prs.slides)):
            _delete_slide(prs, 0)
    s = new_session(prs, None)
    set_theme(theme, footer_text, logo_path, pres_id=s.pres_id)
    errors, warnings = [], []
    for i, spec in enumerate(slides, 1):
        spec = dict(spec)
        layout = spec.pop("layout", None)
        try:
            res = render(layout, spec, None, s.pres_id, label=f"slide {i} ({layout})")
            warnings += res["warnings"]
        except Exception as e:  # noqa: BLE001
            msg = str(e)
            errors.append(msg if msg.startswith("[slide") else f"[slide {i} ({layout})] {msg}")
    if errors:
        close_session(s.pres_id)
        return {"saved": False, "errors": errors,
                "hint": "Fix the listed slides (shorten text, split lists/tables) and call build_deck again."}
    audit = audit_presentation(s.prs, default_family=_theme_of(s).body_font)
    if audit:
        close_session(s.pres_id)
        return {"saved": False, "errors": [f"[slide {i['slide']}] {i['issue']}: {i['detail']}" for i in audit],
                "hint": "Layout audit failed (text overflow/overlap/margins/contrast). Shorten the content of the "
                        "listed slides and call build_deck again."}
    out = resolve_path(output_path)
    if out.suffix.lower() != ".pptx":
        raise PptxToolError("output_path must end with .pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    renumber(s.prs)
    s.prs.save(str(out))
    s.path = out
    return {"saved": str(out), "pres_id": s.pres_id, "slides": len(s.prs.slides), "warnings": warnings,
            "next": "Optionally call render_slide_preview(slide_number) to look at slides; the deck stays open "
                    "for edits (save_presentation to save again)."}


@tool(batchable=False)
def audit_deck(pres_id: str | None = None) -> dict:
    """Objective quality gate for the whole deck: text overflow, overlapping elements, content outside the
    margins, table rows that will grow, low contrast, tiny fonts and broken relationships. Uses real font
    metrics with a wide-font fallback so results hold in PowerPoint, Google Slides, Keynote and mobile viewers.
    Run before delivering; ok=true means zero issues."""
    s = get_session(pres_id)
    issues = audit_presentation(s.prs, default_family=_theme_of(s).body_font)
    return {"ok": not issues, "issues": issues}
