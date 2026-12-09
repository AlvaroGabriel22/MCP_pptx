# MCP_pptx

Servidor **MCP 100% local** para que um agente de IA gere apresentações PowerPoint de **nível consultoria**, usando **python-pptx**.

- **Design system embutido:** o agente entrega só o **conteúdo**. Layout, cores, tipografia, espaçamento e hierarquia ficam fixos em código, e todo deck sai consistente.
- **16 layouts profissionais**, 4 temas prontos e tema customizável (cores da marca, logo, rodapé)
- **Texto medido com métricas reais da fonte**, em modo *robusto*: mede com a fonte do tema E com uma fonte larga de fallback (Arial) e usa a pior. O slide cabe no PowerPoint, Google Slides, Keynote, LibreOffice e visualizadores de celular, mesmo sem a fonte instalada.
- **Posições em cascata**: cada bloco é posicionado pela altura medida do anterior, então nada se sobrepõe.
- **Auditor independente** (`audit_deck`) roda antes de salvar: estouro de texto, sobreposição, margens, crescimento de tabela, contraste WCAG AA, fonte mínima e integridade do arquivo. Se algo falhar, **nada é salvo**.
- **Contraste automático:** a cor do texto é ajustada até atingir 4,5:1 (3:1 em títulos grandes).
- Sem Docker, sem internet, sem portas abertas (`stdio`), com instalação offline no Windows corporativo
- `.pptx` nativo e editável: gráficos e tabelas reais, não imagens

| | |
|---|---|
| ![](docs/design-1.png) | ![](docs/design-2.png) |
| ![](docs/design-3.png) | ![](docs/design-4.png) |
| ![](docs/design-5.png) | ![](docs/design-6.png) |
| ![](docs/design-7.png) | ![](docs/design-8.png) |
| ![](docs/design-9.png) | ![](docs/design-10.png) |

*Deck de 19 slides gerado com UMA chamada (`build_deck`) em `examples/design_deck.py`. O agente não tomou nenhuma decisão visual.*

---

## Validação

| Suíte | O que prova |
|---|---|
| `tests/test_fuzz.py` | **2.560 slides aleatórios** (16 layouts × 4 temas × 40 variações, do conteúdo curto ao limite): todo slide aceito passa no auditor com **zero problemas**; o que não cabe é recusado com instrução clara |
| `tests/test_audit.py` | O auditor detecta defeitos plantados (estouro, texto sobre texto, texto cruzando card, fora da margem, contraste baixo, tabela que cresce); o deck demo abre num renderizador independente com 1 página por slide |
| `tests/test_design.py` | Todos os layouts e temas, erros acionáveis, rollback de slide inválido |
| `tests/test_mcp_e2e.py` | Fluxo real pelo protocolo MCP (stdio), modos `design` e `full` |
| `tests/test_tools.py` | Ferramentas de baixo nível (tabelas, bordas, gráficos, lote) |

Rode tudo com `python tests/run_all.py`.

Renderização lado a lado: fonte normal (esquerda) × fonte larga substituta (direita), mesmo arquivo:

![](docs/robust-check.png)

## Modos

| Modo | Para quê | Ferramentas |
|---|---|---|
| **`design`** (padrão) | Qualidade máxima e consistente. O agente só escreve conteúdo. | 32 |
| `full` | Também expõe as 49 ferramentas de baixo nível (posicionar, formatar, bordas...) | 68 |

Escolha com `PPTX_MCP_MODE=design|full` ou `python -m pptx_mcp --mode full`.

## Layouts (modo design)

| Layout | Uso | Conteúdo |
|---|---|---|
| `cover` | Capa | title, subtitle, eyebrow, date, author |
| `section` | Divisória de seção | number, title, subtitle |
| `agenda` | Agenda numerada | items (2–8) |
| `kpis` | Cards de indicadores com variação ▲▼ colorida | kpis (2–4: value, label, delta, good), insight |
| `bullets` | Pontos-chave + painel de destaque | points (1–6), callout {value, label} |
| `cards` | Pilares / iniciativas | cards (2–4: title, text, tag) |
| `comparison` | Antes × depois / opção A × B | left, right {title, tag, items}, verdict |
| `chart` | Gráfico nativo + painel de leituras | chart_type, categories, series, insights, highlight |
| `table` | Tabela estilo consultoria (números alinhados, total, destaque) | columns, rows, highlight_rows, total_row, takeaway |
| `timeline` | Cronograma com status | steps (3–6: date, title, text, status) |
| `process` | Funil / processo em chevrons com métricas | steps (3–5: title, value, text) |
| `matrix` | 2×2 / SWOT | quadrants (4) |
| `big_number` | Um número gigante + mensagem | value, statement, context |
| `quote` | Depoimento | quote, author, role |
| `image` | Print/imagem + pontos | image_path, points, caption |
| `closing` | Encerramento | title, subtitle, contacts |

Todo slide de conteúdo recebe automaticamente: *eyebrow*, título-conclusão, fonte dos dados, rodapé, logo e numeração de página (renumerada ao salvar).

### Uma chamada = deck completo

```json
build_deck({
  "output_path": "C:/Apresentacoes/q4.pptx",
  "theme": "executivo",
  "footer_text": "ACME · Uso interno",
  "logo_path": "C:/Apresentacoes/logo.png",
  "slides": [
    {"layout": "cover", "eyebrow": "Relatório Q4", "title": "Performance de Marketing 2026"},
    {"layout": "kpis", "title": "Receita cresceu 18% com ROAS estável",
     "kpis": [{"value": "R$ 482 mil", "label": "Receita", "delta": "+18%"},
              {"value": "R$ 27,40", "label": "CPL", "delta": "-11%", "good": "down"}]},
    {"layout": "chart", "title": "Dezembro foi o melhor mês", "chart_type": "column",
     "categories": ["Out", "Nov", "Dez"], "series": [{"name": "Receita", "values": [84, 97, 106]}],
     "highlight": -1, "insights": [{"value": "+26%", "text": "de outubro a dezembro"}]},
    {"layout": "closing"}
  ]
})
```

Se algum slide não couber, **nada é salvo** e a resposta lista todos os problemas, por exemplo:
`[slide 2 (cards)] 'cards.text[0]' is too long for this layout ... Shorten it.` O agente corrige e chama de novo.

### Temas

`executivo` (navy + âmbar), `moderno` (grafite + teal), `vibrante` (roxo + coral), `verde` (verde-escuro + amarelo).
Para usar a identidade da sua empresa:

```json
{"base": "executivo", "primary": "#003366", "accent": "#FF8800", "secondary": "#4A90C2",
 "heading_font": "Segoe UI Semibold", "body_font": "Segoe UI",
 "logo_path": "C:/marca/logo.png", "footer_text": "ACME · Confidencial"}
```

Passe esse objeto (ou o caminho de um `.json` com ele) em `theme`. Também dá para usar um `.pptx`/`.potx` corporativo em `template_path`: os masters e fundos dele são preservados.

> **Fontes:** a medição de texto usa os arquivos de fonte do Windows (`C:\Windows\Fonts`). Calibri, Segoe UI, Arial e Aptos já estão mapeadas. Para outra fonte, adicione o arquivo em `PPTX_MCP_FONT_DIR`.

---

## Ferramentas de baixo nível (modo `full`)

![](docs/demo-2.png)


| Grupo | Ferramentas |
|---|---|
| **Apresentação** | `create_presentation` (em branco ou template .pptx/.potx), `open_presentation`, `save_presentation`, `close_presentation`, `set_slide_size`, `list_layouts` |
| **Slides** | `add_slide`, `duplicate_slide` (copia imagens e gráficos), `delete_slide`, `move_slide`, `set_slide_background` (cor, gradiente, imagem), `set_notes` |
| **Formas** | `add_textbox`, `add_shape` (180+ autoformas), `add_image`, `add_line` (com setas), `update_shape` (posição, tamanho, rotação, preenchimento, transparência, gradiente, borda, sombra), `delete_shape`, `duplicate_shape`, `set_z_order`, `align_shapes`, `distribute_shapes`, `group_shapes` |
| **Texto** | `set_text` (rich text: runs, níveis, marcadores), `format_text` (fonte, tamanho, **aumentar/diminuir com `size_delta`**, cor, negrito, itálico, sublinhado, link, alinhamento, espaçamento; pode formatar só uma palavra com `match`), `set_text_frame` (**margens internas**, alinhamento vertical, quebra, autoajuste, colunas), `set_bullets`, `replace_text` (templates com `{{CLIENTE}}`), `shrink_text_to_fit` |
| **Tabelas** | `add_table` (já estilizada numa chamada), `set_table_data`, `format_table_cells` (preenchimento, fonte, alinhamento, **margens da célula**), `set_table_borders` (**bordas** por lado/interna/externa, cor, espessura, tracejado, remover), `set_table_dimensions`, `merge_table_cells`, `insert_table_row`, `delete_table_row`, `insert_table_column`, `delete_table_column`, `set_table_style` |
| **Gráficos** | `add_chart` (colunas, barras, empilhados, linhas, pizza, rosca, área, radar, dispersão), `update_chart_data`, `format_chart` (cores, rótulos, eixos, legenda, destacar um ponto) |
| **Inspeção / qualidade** | `get_presentation_outline`, `inspect_slide`, `get_shape_details`, `check_layout` (fora do slide, sobreposição, texto estourando, fonte pequena, placeholder vazio), `render_slide_preview` (opcional) |
| **Lote** | `apply_operations`: executa dezenas de ações numa única chamada |

### Convenções (o agente recebe isso nas instruções do servidor)

- **Medidas** em cm (`2.5`) ou com unidade (`"36pt"`, `"1in"`, `"20mm"`). **Fontes e linhas** em pt. **Cores** em `#RRGGBB`.
- `slide_number` começa em **1**. Linhas/colunas de tabela e parágrafos começam em **0** (aceita `-1` = último).
- Formas são referenciadas por `shape_id` (vem no retorno de `add_*` ou de `inspect_slide`).
- `pres_id` é opcional: sem ele, a ferramenta usa a apresentação ativa.
- Erros voltam explicativos (ex.: `shape_id 99 not found. Available: ['2:TextBox 1', '3:Table 2']`), então o agente se corrige sozinho.

---

## Instalação no Windows corporativo (offline)

Requisitos: **Python 3.10+** na máquina corporativa.

**1. Numa máquina COM internet** (mesma versão do Python):

```powershell
git clone https://github.com/AlvaroGabriel22/MCP_pptx.git
cd MCP_pptx
powershell -ExecutionPolicy Bypass -File scripts\download_wheels.ps1 -PythonVersion 3.12
```

Isso cria a pasta `wheels\` com todas as dependências.

**2. Copie a pasta do projeto (com `wheels\`) para a máquina corporativa** e rode:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install_offline.ps1
```

O script cria um `.venv`, instala tudo sem acessar a rede, roda os testes e gera `out\design_demo.pptx` (19 slides com todos os layouts).

> Se a empresa tiver um mirror interno de pip (Artifactory/Nexus), basta `python -m venv .venv` e `.venv\Scripts\pip install -e .`.

**3. Configure o cliente MCP** (Claude Desktop, Cursor, VS Code, seu próprio agente...). Veja `examples/mcp_config.json`:

```json
{
  "mcpServers": {
    "pptx-local": {
      "command": "C:\\caminho\\MCP_pptx\\.venv\\Scripts\\python.exe",
      "args": ["-m", "pptx_mcp"],
      "env": { "PPTX_MCP_WORKDIR": "C:\\Users\\voce\\Documents\\Apresentacoes" }
    }
  }
}
```

### Variáveis de ambiente

| Variável | Efeito |
|---|---|
| `PPTX_MCP_WORKDIR` | Restringe leitura/escrita a esta pasta (recomendado em ambiente corporativo). Caminhos relativos passam a ser relativos a ela. |
| `PPTX_MCP_MODE` | `design` (padrão) ou `full`. |
| `PPTX_MCP_FONT_DIR` | Pasta extra com arquivos .ttf para medição de texto. |
| `PPTX_MCP_ROBUST_FIT` | `1` (padrão) mede também com fonte larga de fallback; `0` mede só com a fonte do tema (encaixe mais justo). |
| `PPTX_MCP_RENDERER` | `auto` (padrão), `powerpoint`, `libreoffice` ou `none`, para o `render_slide_preview`. |

---

## Preview visual (opcional, mas recomendado)

O python-pptx não renderiza slides. Sem preview, o agente "enxerga" pelo `inspect_slide` e pelo `check_layout`. Para ele **ver** o slide:

- **PowerPoint instalado (Windows):** o `render_slide_preview` usa automação COM (o `pywin32` já vem com o `mcp` no Windows). A renderização é exata e local. O servidor nunca fecha apresentações que você tenha abertas.
- **Ou LibreOffice instalado:** converte localmente para PDF e depois para PNG (precisa de `pdftoppm` ou `PyMuPDF`).

A ferramenta devolve a imagem diretamente para o agente (modelos multimodais).

---

## Fluxo recomendado para o agente

**Modo design (recomendado):** `build_deck` com todos os slides → (opcional) `render_slide_preview` → ajustar conteúdo se preciso → `build_deck` de novo.
Também dá para montar slide a slide com `create_presentation(theme=...)`, `slide_kpis`, `slide_chart`... e `save_presentation`.

**Modo full:**

1. `create_presentation` (ou `open_presentation` + `get_presentation_outline`)
2. `add_slide`, depois `apply_operations` com os `add_*` do slide
3. Ajustes finos: `format_text`, `format_table_cells`, `set_table_borders`, `format_chart`
4. `check_layout`, corrigir o que aparecer, e (se houver) `render_slide_preview`
5. `save_presentation`

Exemplo de lote:

```json
{"operations": [
  {"op": "add_slide", "args": {"layout": "Blank"}},
  {"op": "add_textbox", "args": {"slide_number": 2, "text": "Resultados Q4", "left": 1.5, "top": 1, "width": 30, "height": 1.6, "font_size": 28, "bold": true, "color": "#0B1F3A"}},
  {"op": "add_table", "args": {"slide_number": 2, "top": 3.5, "data": [["Canal","ROAS"],["Meta","4,0x"],["Google","3,7x"]]}},
  {"op": "set_table_borders", "args": {"slide_number": 2, "shape_id": 3, "sides": ["inner_vertical"], "remove": true}}
]}
```

---

## Testes

```powershell
.venv\Scripts\python tests\run_all.py
.venv\Scripts\python examples\design_deck.py out\design_demo.pptx executivo
```

## Limitações conhecidas (python-pptx)

- SmartArt, animações e transições não são suportados.
- `check_layout` e `shrink_text_to_fit` estimam o tamanho do texto por heurística (sem métricas de fonte). Para ter certeza, use o preview.
- Gráficos não podem ser copiados entre slides com `duplicate_shape` (use `duplicate_slide`).
- `autofit="shrink_text_on_overflow"` só é recalculado quando o PowerPoint edita o texto. Prefira `shrink_text_to_fit`.

## Arquitetura

```
pptx_mcp/
  design/
    theme.py         tokens: cores, fontes, escala tipográfica, grid, temas
    fit.py           medição de texto com métricas reais (Pillow + TTF locais)
    canvas.py        primitivas (texto com auto-fit, cards, gráfico e tabela estilizados)
    components.py    os 16 layouts
  ops_templates.py   ferramentas slide_*, build_deck, set_theme, audit_deck
  audit.py           auditor geométrico (overflow, sobreposição, margens, contraste, integridade)
  core.py            registro de ferramentas, sessões, unidades, cores, sandbox de caminhos
  ops_presentation.py apresentação e slides
  ops_shapes.py      formas, imagens, linhas, alinhamento, z-order
  ops_text.py        texto, formatação, marcadores, substituição
  ops_tables.py      tabelas (bordas/margens via XML)
  ops_charts.py      gráficos nativos
  ops_inspect.py     inspeção, check_layout, apply_operations
  ops_preview.py     preview PNG (PowerPoint COM / LibreOffice)
  server.py          servidor MCP (SDK mcp v1 e v2)
```

Para criar um layout novo, escreva uma função em `design/components.py` usando o `Canvas` (só grid e tokens do tema), registre-a em `LAYOUTS` e crie o `slide_<nome>` em `ops_templates.py`.

Para adicionar uma ferramenta, crie uma função com type hints e docstring e decore com `@tool()`. Ela aparece automaticamente no MCP e no `apply_operations`.
