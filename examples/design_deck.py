"""Builds a full designed deck (all 16 layouts) with ONE call to build_deck — exactly what the agent does.

    python examples/design_deck.py out/design_demo.pptx [theme]
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from pptx_mcp import server  # noqa: E402,F401
from pptx_mcp.core import TOOLS as T  # noqa: E402

# sample screenshot for the image layout (generated next to this script)
img = Path(__file__).resolve().parent / "sample_dashboard.png"
from PIL import Image, ImageDraw  # noqa: E402

im = Image.new("RGB", (1600, 1000), "#FFFFFF")
d = ImageDraw.Draw(im)
d.rectangle([0, 0, 1600, 90], fill="#0B1F3A")
for i, h in enumerate([380, 450, 520, 600, 690, 760]):
    d.rectangle([140 + i * 220, 900 - h, 280 + i * 220, 900], fill="#3E7CB1" if i < 5 else "#E8A33D")
d.line([100, 900, 1500, 900], fill="#C9D3DE", width=4)
if not img.exists():
    im.save(img)

slides = [
    {"layout": "cover", "eyebrow": "Relatório trimestral · Q4 2026",
     "title": "Performance de Marketing e Plano de Crescimento 2027",
     "subtitle": "Tráfego pago, funil comercial e alocação de verba para dobrar a receita atribuída",
     "date": "Dezembro de 2026", "author": "Equipe de Growth"},
    {"layout": "agenda", "items": [
        {"title": "Resultados do trimestre", "text": "Receita, ROAS, CPL e volume de leads"},
        {"title": "Performance por canal", "text": "Meta, Google e TikTok lado a lado"},
        {"title": "Diagnóstico do funil", "text": "Onde estamos perdendo conversão"},
        {"title": "Plano 2027", "text": "Iniciativas, cronograma e metas"}]},
    {"layout": "section", "number": 1, "title": "Resultados do trimestre",
     "subtitle": "Crescimento consistente com eficiência de mídia"},
    {"layout": "kpis", "eyebrow": "Visão geral",
     "title": "Receita atribuída cresceu 18% com ROAS estável acima de 3,5x",
     "kpis": [
         {"value": "R$ 482 mil", "label": "Receita atribuída", "delta": "+18% vs Q3", "good": "up"},
         {"value": "3,8x", "label": "ROAS médio", "delta": "+0,3x vs Q3", "good": "up"},
         {"value": "R$ 27,40", "label": "Custo por lead (CPL)", "delta": "-11% vs Q3", "good": "down"},
         {"value": "12.430", "label": "Leads gerados", "delta": "+24% vs Q3", "good": "up"}],
     "insight": "O ganho veio de escala em Meta Ads com criativos UGC — sem aumento proporcional de custo.",
     "source": "Meta Ads Manager, Google Ads e CRM interno (out–dez/2026)"},
    {"layout": "chart", "eyebrow": "Evolução mensal", "chart_type": "column",
     "title": "Dezembro foi o melhor mês do ano, com R$ 106 mil em receita",
     "categories": ["Jul", "Ago", "Set", "Out", "Nov", "Dez"],
     "series": [{"name": "Receita (R$ mil)", "values": [58, 66, 71, 84, 97, 106]}], "highlight": -1,
     "insights": [{"value": "+83%", "text": "de crescimento entre julho e dezembro"},
                  {"value": "R$ 17,7 mil", "text": "de receita média adicional por mês"},
                  {"value": "6 meses", "text": "seguidos de alta, sem sazonalidade negativa"}],
     "source": "CRM interno"},
    {"layout": "table", "eyebrow": "Canais", "title": "Meta Ads entrega 52% da receita com o melhor ROAS",
     "columns": ["Canal", "Investimento", "Receita", "ROAS", "CPL", "Leads"],
     "rows": [["Meta Ads", "R$ 62 mil", "R$ 251 mil", "4,0x", "R$ 22,10", "6.820"],
              ["Google Ads", "R$ 48 mil", "R$ 176 mil", "3,7x", "R$ 31,90", "4.310"],
              ["TikTok Ads", "R$ 16 mil", "R$ 55 mil", "3,4x", "R$ 38,50", "1.300"],
              ["Total", "R$ 126 mil", "R$ 482 mil", "3,8x", "R$ 27,40", "12.430"]],
     "highlight_rows": [0], "total_row": True,
     "takeaway": "Realocar 15% da verba de TikTok para Meta pode render ~R$ 9 mil a mais por mês.",
     "source": "Plataformas de mídia, consolidado out–dez/2026"},
    {"layout": "chart", "eyebrow": "Mix de investimento", "chart_type": "doughnut",
     "title": "Metade da verba já está concentrada no canal mais eficiente",
     "categories": ["Meta Ads", "Google Ads", "TikTok Ads"],
     "series": [{"name": "Investimento", "values": [62, 48, 16]}],
     "insights": ["Meta e Google somam 87% do investimento", "TikTok segue em fase de teste com verba limitada"]},
    {"layout": "section", "number": 2, "title": "Diagnóstico do funil"},
    {"layout": "process", "eyebrow": "Funil comercial", "title": "A maior perda está entre lead e reunião agendada",
     "steps": [{"title": "Tráfego", "value": "412 mil", "text": "visitas qualificadas a partir de mídia paga"},
               {"title": "Lead", "value": "12.430", "text": "cadastros — conversão de 3,0% do tráfego"},
               {"title": "Reunião", "value": "1.120", "text": "reuniões — apenas 9% dos leads avançam"},
               {"title": "Venda", "value": "286", "text": "contratos — 25,5% das reuniões fecham"}],
     "source": "CRM interno, out–dez/2026"},
    {"layout": "bullets", "eyebrow": "Causas", "title": "Três fatores explicam a baixa taxa de agendamento",
     "points": [{"title": "Tempo de resposta.", "text": "Leads esperam em média 7 horas pelo primeiro contato."},
                {"title": "Qualificação fraca.", "text": "Formulário não filtra porte da empresa nem orçamento."},
                {"title": "Sem nutrição.", "text": "Quem não agenda na primeira ligação não recebe follow-up."}],
     "callout": {"value": "7h", "label": "de espera média até o primeiro contato com o lead"}},
    {"layout": "matrix", "title": "Análise SWOT do canal de aquisição",
     "quadrants": [{"title": "Forças", "items": ["ROAS acima do mercado", "Criativos UGC validados"]},
                   {"title": "Fraquezas", "items": ["Resposta lenta ao lead", "Funil sem automação"]},
                   {"title": "Oportunidades", "items": ["WhatsApp com IA para triagem", "Escalar Meta Ads"]},
                   {"title": "Ameaças", "items": ["Alta do CPM no Q1", "Concorrentes copiando ofertas"]}]},
    {"layout": "section", "number": 3, "title": "Plano 2027"},
    {"layout": "comparison", "title": "Automação com IA reduz o tempo de resposta de horas para segundos",
     "left": {"tag": "Hoje", "title": "Atendimento manual",
              "items": ["Primeiro contato em ~7 horas", "Qualificação feita pelo SDR", "Sem follow-up estruturado",
                        "Dados soltos em planilhas"]},
     "right": {"tag": "Proposta", "title": "Agente de IA no WhatsApp",
               "items": ["Resposta em menos de 1 minuto", "Triagem automática por porte e orçamento",
                         "Nutrição em 5 toques ao longo de 14 dias", "Tudo registrado no CRM"]},
     "verdict": "Meta: dobrar a taxa lead → reunião de 9% para 18% até junho."},
    {"layout": "cards", "eyebrow": "Iniciativas", "title": "Quatro frentes para dobrar a receita atribuída",
     "cards": [{"title": "Escalar Meta Ads", "text": "Aumentar verba em 40% nas campanhas com ROAS acima de 4x.",
                "tag": "Q1"},
               {"title": "Agente de IA", "text": "Triagem e agendamento automáticos via WhatsApp integrados ao CRM.",
                "tag": "Q1–Q2"},
               {"title": "Criativos UGC", "text": "Produção contínua de 12 criativos por mês com testes A/B.",
                "tag": "Contínuo"},
               {"title": "Dashboards", "text": "Relatório semanal automático com insights gerados por IA.",
                "tag": "Q2"}]},
    {"layout": "timeline", "title": "Implantação em quatro trimestres",
     "steps": [{"date": "Jan", "title": "Setup e integrações", "text": "CRM, WhatsApp e pixel", "status": "done"},
               {"date": "Mar", "title": "Agente de IA no ar", "text": "Triagem e agendamento", "status": "current"},
               {"date": "Jun", "title": "Escala de mídia", "text": "+40% de verba em Meta"},
               {"date": "Set", "title": "Otimização", "text": "Modelos de lead scoring"},
               {"date": "Dez", "title": "Meta anual", "text": "R$ 2,4 mi atribuídos"}]},
    {"layout": "image", "title": "Dashboard semanal entrega a leitura pronta para a diretoria",
     "image_path": str(img), "caption": "Protótipo do painel automatizado",
     "points": [{"title": "Atualização automática", "text": "dados puxados das APIs toda segunda às 7h"},
                {"title": "Insights por IA", "text": "três leituras principais escritas em linguagem simples"},
                {"title": "Alertas", "text": "aviso quando CPL ou ROAS saem da faixa esperada"}]},
    {"layout": "big_number", "eyebrow": "Meta 2027", "title": "O objetivo do próximo ano",
     "value": "2x", "statement": "Dobrar a receita atribuída para R$ 2,4 milhões",
     "context": "Mantendo ROAS acima de 3,5x e CPL abaixo de R$ 25.", "source": "Planejamento comercial 2027"},
    {"layout": "quote", "quote": "Pela primeira vez conseguimos enxergar exatamente quanto cada real investido em mídia retorna.",
     "author": "Diretoria Comercial", "role": "Feedback sobre o novo relatório"},
    {"layout": "closing", "title": "Obrigado", "subtitle": "Próximo passo: aprovar o orçamento do Q1 até 20/12.",
     "contacts": ["growth@empresa.com.br", "(92) 99999-0000"]},
]

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "out/design_demo.pptx"
    theme = sys.argv[2] if len(sys.argv) > 2 else "executivo"
    res = T["build_deck"](slides, out, theme=theme, footer_text="Empresa · Uso interno")
    print(json.dumps(res, ensure_ascii=False, indent=2))
