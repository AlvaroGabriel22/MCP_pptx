"""Builds a sample deck calling the same functions the MCP exposes (no MCP client needed).

    python examples/demo_deck.py out/demo.pptx
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from pptx_mcp.core import TOOLS as T  # noqa: E402
from pptx_mcp import server  # noqa: E402,F401  (registers all tools)

NAVY, ACCENT, GREY, LIGHT = "#0B1F3A", "#F2A900", "#5F6B7A", "#F4F6F9"
out = sys.argv[1] if len(sys.argv) > 1 else "out/demo.pptx"

pid = T["create_presentation"]()["pres_id"]

# ---- 1. Cover -------------------------------------------------------------
T["add_slide"](layout="Blank")
T["set_slide_background"](1, gradient=[NAVY, "#16365F"], gradient_angle=45)
T["add_shape"](1, "rectangle", left=1.5, top=7.2, width=0.35, height=4.2, fill_color=ACCENT, no_line=True)
T["add_textbox"](1, "Resultados de Marketing 2026", left=2.4, top=6.8, width=28, height=2.6,
                 font_size=40, bold=True, color="#FFFFFF", font_name="Calibri")
T["add_textbox"](1, "Tráfego pago, funil e projeção para 2027", left=2.4, top=9.4, width=28, height=1.4,
                 font_size=20, color="#C9D3E0")
T["add_textbox"](1, "Dezembro · 2026", left=2.4, top=16.5, width=10, height=1, font_size=12, color="#C9D3E0")

# ---- 2. KPI cards + table + chart in ONE batch call ------------------------
T["add_slide"](layout="Blank")
ops = [
    {"op": "set_slide_background", "args": {"slide_number": 2, "color": LIGHT}},
    {"op": "add_textbox", "args": {"slide_number": 2, "text": "Visão geral do trimestre", "left": 1.5, "top": 0.9,
                                   "width": 30, "height": 1.6, "font_size": 28, "bold": True, "color": NAVY}},
]
kpis = [("R$ 482 mil", "Receita atribuída"), ("3,8x", "ROAS médio"), ("R$ 27,40", "CPL"), ("12.430", "Leads")]
for i, (val, lab) in enumerate(kpis):
    x = 1.5 + i * 7.75
    ops += [
        {"op": "add_shape", "args": {"slide_number": 2, "shape_type": "rounded_rectangle", "left": x, "top": 3.0,
                                     "width": 7.1, "height": 3.4, "fill_color": "#FFFFFF", "line_color": "#E1E6EE",
                                     "corner_radius": 0.08, "text": None}},
        {"op": "add_textbox", "args": {"slide_number": 2, "text": val, "left": x + 0.5, "top": 3.4, "width": 6.2,
                                       "height": 1.6, "font_size": 28, "bold": True, "color": NAVY}},
        {"op": "add_textbox", "args": {"slide_number": 2, "text": lab, "left": x + 0.5, "top": 5.0, "width": 6.2,
                                       "height": 1.0, "font_size": 13, "color": GREY}},
    ]
ops += [
    {"op": "add_table", "args": {"slide_number": 2, "left": 1.5, "top": 7.3, "width": 14.5,
                                 "col_widths": [5.5, 3, 3, 3], "font_size": 12,
                                 "data": [["Canal", "Invest.", "Receita", "ROAS"],
                                          ["Meta Ads", "R$ 62 mil", "R$ 251 mil", "4,0x"],
                                          ["Google Ads", "R$ 48 mil", "R$ 176 mil", "3,7x"],
                                          ["TikTok Ads", "R$ 16 mil", "R$ 55 mil", "3,4x"],
                                          ["Total", "R$ 126 mil", "R$ 482 mil", "3,8x"]]}},
    {"op": "add_chart", "args": {"slide_number": 2, "chart_type": "column", "left": 17.0, "top": 7.3,
                                 "width": 15.3, "height": 10.4, "title": "Receita por mês (R$ mil)",
                                 "categories": ["Jul", "Ago", "Set", "Out", "Nov", "Dez"],
                                 "series": [{"name": "Receita", "values": [58, 66, 71, 84, 97, 106]}],
                                 "colors": [NAVY], "data_labels": True, "legend": "none",
                                 "major_gridlines": False, "gap_width": 60}},
]
res = T["apply_operations"](ops)
assert res["ok"], res
table_id = [r["result"]["shape_id"] for r in res["results"] if r["op"] == "add_table"][0]
chart_id = [r["result"]["shape_id"] for r in res["results"] if r["op"] == "add_chart"][0]

# fine-tune the table: right-align numbers, bold total row, thick line above total, no vertical lines
T["format_table_cells"](2, table_id, cols=[1, -1], align="right")
T["format_table_cells"](2, table_id, rows=[0, 0], cols=[1, -1], align="right")
T["format_table_cells"](2, table_id, rows=[-1, -1], bold=True, fill_color="#DCE3EC")
T["set_table_borders"](2, table_id, sides=["inner_vertical", "left", "right"], remove=True)
T["set_table_borders"](2, table_id, rows=[-1, -1], sides=["top"], color=NAVY, width=2)
T["format_chart"](2, chart_id, point_colors=[{"series": 0, "point": 5, "color": ACCENT}], label_font_size=11)

# ---- 3. Rich text + bullets + highlight -----------------------------------
T["add_slide"](layout="Blank")
T["add_textbox"](3, "Próximos passos", left=1.5, top=0.9, width=30, height=1.6, font_size=28, bold=True, color=NAVY)
box = T["add_textbox"](3, left=1.5, top=3.0, width=17, height=12, font_size=18, color="#222222", paragraphs=[
    {"runs": [{"text": "Escalar Meta Ads ", "bold": True}, {"text": "nas campanhas com ROAS acima de 4x"}]},
    {"text": "Testar criativos UGC com orçamento de R$ 8 mil"},
    {"text": "Automatizar relatório semanal com IA (n8n + MCP)"},
    {"text": "Revisar funil: CPL alvo de R$ 22,00", "level": 0},
])["shape_id"]
T["set_bullets"](3, box, style="number")
T["format_text"](3, box, paragraph_indices=None, space_after=10)
T["format_text"](3, box, match="R$ 22,00", bold=True, color="#C00000")
card = T["add_shape"](3, "rounded_rectangle", left=20, top=3.0, width=12.3, height=7, fill_color=NAVY, no_line=True,
                      corner_radius=0.06, text="Meta 2027\nR$ 2,4 mi em receita atribuída", font_color="#FFFFFF",
                      font_size=20, bold=True)["shape_id"]
T["format_text"](3, card, paragraph_indices=[1], font_size=16, bold=False)
T["set_text_frame"](3, card, margin_all=0.8)
T["add_line"](3, 20, 11.5, 32.3, 11.5, color=ACCENT, width=3)
T["set_notes"](3, "Reforçar que a meta depende do aumento de verba em Meta Ads.")

# ---- 4. duplicate slide 2 and update its data ------------------------------
T["duplicate_slide"](2, position=4)
T["update_chart_data"](4, chart_id, categories=["Jan", "Fev", "Mar"],
                       series=[{"name": "Projeção", "values": [112, 120, 131]}])
T["replace_text"]("Visão geral do trimestre", "Projeção Q1 2027", slide_number=4)

report = T["check_layout"]()
print("check_layout:", report["issues"] or "ok")
print(T["save_presentation"](out))
