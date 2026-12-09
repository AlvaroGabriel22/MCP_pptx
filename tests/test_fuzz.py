"""Stress test: random content (short → at the limit, min → max item counts) for EVERY layout × EVERY theme.

For each generated slide the outcome must be one of:
  * saved, and the independent auditor reports ZERO issues (no overflow / overlap / margin / contrast problem), or
  * a clean, actionable ContentError (the agent is told what to shorten/split).
Any audit failure on a saved slide, or any unexpected exception, is a bug.

    python tests/test_fuzz.py [n_per_layout]      (default 40 → 16 layouts × 4 themes × 40 = 2.560 slides)
"""
import random
import sys
import tempfile
import traceback
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from pptx_mcp import server  # noqa: E402,F401
from pptx_mcp.audit import audit_presentation  # noqa: E402
from pptx_mcp.core import TOOLS as T, close_session, get_session  # noqa: E402
from pptx_mcp.design.canvas import ContentError  # noqa: E402
from pptx_mcp.design.theme import PRESETS  # noqa: E402

WORDS = ("receita crescimento campanha conversão funil aquisição orçamento análise mídia criativos leads clientes "
         "performance resultado trimestre investimento automação estratégia mercado canal retenção margem "
         "operação equipe processo dados painel relatório meta plano prioridade execução escala eficiência").split()
NUMS = ["R$ 482 mil", "3,8x", "12.430", "R$ 27,40", "+18%", "-11%", "96%", "R$ 1,2 mi", "7h", "4.310", "0,9 p.p."]


def words(r, lo, hi):
    return " ".join(r.choice(WORDS) for _ in range(r.randint(lo, hi))).capitalize()


def gen(layout, r, img):
    if layout == "cover":
        return dict(title=words(r, 2, 12), subtitle=r.choice([None, words(r, 4, 26)]), eyebrow=r.choice([None, words(r, 1, 5)]),
                    date=r.choice([None, "Dezembro de 2026"]), author=r.choice([None, words(r, 1, 4)]))
    if layout == "section":
        return dict(title=words(r, 1, 8), number=r.choice([None, r.randint(1, 12)]), subtitle=r.choice([None, words(r, 3, 14)]))
    if layout == "agenda":
        n = r.randint(2, 8)
        return dict(items=[r.choice([words(r, 1, 6), {"title": words(r, 1, 5), "text": words(r, 2, 12)}]) for _ in range(n)],
                    eyebrow=r.choice([None, words(r, 1, 3)]))
    if layout == "kpis":
        n = r.randint(2, 4)
        ins = r.choice([None, words(r, 5, 24)])
        return dict(title=words(r, 3, 14), eyebrow=r.choice([None, words(r, 1, 3)]), subtitle=r.choice([None, words(r, 3, 12)]),
                    insight=ins, source=r.choice([None, words(r, 2, 10)]),
                    kpis=[dict(value=r.choice(NUMS), label=words(r, 1, 5), delta=r.choice([None, "+12% vs Q3", "-4%", "+0,3x"]),
                               good=r.choice(["up", "down"]), note=r.choice([None] * 3 + [words(r, 2, 8)])) for _ in range(n)])
    if layout == "bullets":
        n = r.randint(1, 6)
        pts = [r.choice([words(r, 3, 22), {"title": words(r, 1, 4), "text": words(r, 4, 20)}]) for _ in range(n)]
        co = r.choice([None, {"value": r.choice(NUMS), "label": words(r, 3, 12)}, {"text": words(r, 4, 16)}])
        return dict(title=words(r, 3, 14), points=pts, callout=co, eyebrow=r.choice([None, words(r, 1, 3)]))
    if layout == "cards":
        n = r.randint(2, 4)
        return dict(title=words(r, 3, 12), cards=[dict(title=words(r, 1, 5), text=words(r, 4, 30),
                                                       tag=r.choice([None, "Q1", "Contínuo", "Alta prioridade"])) for _ in range(n)])
    if layout == "comparison":
        side = lambda: dict(title=words(r, 1, 5), tag=r.choice([None, "Hoje", "Proposta"]),  # noqa: E731
                            items=[words(r, 2, 12) for _ in range(r.randint(1, 6))])
        return dict(title=words(r, 3, 14), left=side(), right=side(), verdict=r.choice([None, words(r, 4, 20)]))
    if layout == "chart":
        ct = r.choice(["column", "column_stacked", "bar", "bar_stacked", "line", "area", "pie", "doughnut"])
        k = r.randint(2, 8)
        cats = [f"C{i}" for i in range(k)]
        ns = 1 if ct in ("pie", "doughnut") else r.randint(1, 4)
        ser = [{"name": words(r, 1, 2), "values": [r.randint(1, 200) for _ in cats]} for _ in range(ns)]
        ins = r.choice([None, [r.choice([words(r, 3, 14), {"value": r.choice(NUMS), "text": words(r, 3, 12)}])
                               for _ in range(r.randint(1, 3))]])
        return dict(title=words(r, 3, 14), chart_type=ct, categories=cats, series=ser, insights=ins,
                    highlight=r.choice([None, -1, 0]) if ns == 1 else None)
    if layout == "table":
        nc, nr = r.randint(2, 7), r.randint(1, 12)
        cols = [words(r, 1, 2) for _ in range(nc)]
        rows = [[words(r, 1, 3)] + [r.choice(NUMS) for _ in range(nc - 1)] for _ in range(nr)]
        return dict(title=words(r, 3, 12), columns=cols, rows=rows, total_row=r.random() < .4,
                    highlight_rows=r.choice([None, [0]]), takeaway=r.choice([None, words(r, 4, 18)]))
    if layout == "timeline":
        n = r.randint(3, 6)
        return dict(title=words(r, 3, 12), steps=[dict(date=r.choice(["Jan", "Mar/27", "Q2", "2028"]), title=words(r, 1, 5),
                                                       text=r.choice([None, words(r, 2, 14)]),
                                                       status=r.choice(["done", "current", "next"])) for _ in range(n)])
    if layout == "process":
        n = r.randint(3, 5)
        v = r.random() < .5
        return dict(title=words(r, 3, 12), steps=[dict(title=words(r, 1, 3), value=r.choice(NUMS) if v else None,
                                                       text=words(r, 2, 16)) for _ in range(n)])
    if layout == "matrix":
        return dict(title=words(r, 3, 10), quadrants=[dict(title=words(r, 1, 2), items=[words(r, 2, 9) for _ in range(r.randint(1, 4))])
                                                      for _ in range(4)])
    if layout == "quote":
        return dict(quote=words(r, 6, 40), author=r.choice([None, words(r, 1, 3)]), role=r.choice([None, words(r, 2, 6)]))
    if layout == "big_number":
        return dict(value=r.choice(NUMS + ["2x", "+42%"]), statement=words(r, 3, 16), title=r.choice([None, words(r, 2, 8)]),
                    context=r.choice([None, words(r, 4, 18)]))
    if layout == "image":
        return dict(title=words(r, 3, 12), image_path=img, caption=r.choice([None, words(r, 2, 8)]),
                    points=r.choice([None, [r.choice([words(r, 3, 16), {"title": words(r, 1, 3), "text": words(r, 3, 12)}])
                                            for _ in range(r.randint(1, 5))]]))
    if layout == "closing":
        return dict(title=r.choice(["Obrigado", words(r, 1, 6)]), subtitle=r.choice([None, words(r, 3, 16)]),
                    contacts=r.choice([None, ["contato@empresa.com.br", "(92) 99999-0000"]]))
    raise ValueError(layout)


def run(n_per_layout=40, seed=7):
    from PIL import Image
    img = Path(tempfile.mkdtemp()) / "img.png"
    Image.new("RGB", (1600, 900), "#3C77AA").save(img)
    r = random.Random(seed)
    from pptx_mcp.design.components import LAYOUTS
    stats, bugs = Counter(), []
    for layout in LAYOUTS:
        for theme in PRESETS:
            for _ in range(n_per_layout):
                content = gen(layout, r, str(img))
                pid = T["create_presentation"](theme=theme)["pres_id"]
                try:
                    T["slide_" + layout](**content, pres_id=pid)
                    issues = audit_presentation(get_session(pid).prs)
                    if issues:
                        bugs.append((layout, theme, content, issues))
                        stats["AUDIT_FAIL"] += 1
                    else:
                        stats["ok"] += 1
                except ContentError:
                    stats["rejected_with_guidance"] += 1
                except Exception as e:  # noqa: BLE001
                    bugs.append((layout, theme, content, f"{type(e).__name__}: {e}\n{traceback.format_exc()[-600:]}"))
                    stats["EXCEPTION"] += 1
                finally:
                    close_session(pid)
    return stats, bugs


def test_fuzz_all_layouts_all_themes():
    stats, bugs = run(8)
    assert not bugs, bugs[:3]
    assert stats["ok"] > stats["rejected_with_guidance"]


if __name__ == "__main__":
    n = int(sys.argv[1]) if len(sys.argv) > 1 else 40
    stats, bugs = run(n)
    print(dict(stats))
    for b in bugs[:12]:
        print("\n---", b[0], b[1])
        print(b[3] if isinstance(b[3], str) else b[3][:4])
    sys.exit(1 if bugs else 0)
