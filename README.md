# pptx-mcp-local

Servidor **MCP 100% local** para que um agente de IA crie e edite apresentações PowerPoint complexas usando **python-pptx**.

- Sem Docker, sem internet, sem portas abertas (transporte `stdio`)
- Roda em Windows corporativo (instalação offline via wheels)
- **49 ferramentas**: o agente escolhe o que usar e quando usar
- Gera `.pptx` nativo e editável (tabelas e gráficos reais, não imagens)

| | |
|---|---|
| ![](docs/demo-1.png) | ![](docs/demo-2.png) |
| ![](docs/demo-3.png) | ![](docs/demo-4.png) |

*Deck gerado por `examples/demo_deck.py` usando apenas as ferramentas do MCP.*

---

## Ferramentas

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

O script cria um `.venv`, instala tudo sem acessar a rede, roda os testes e gera `out\demo.pptx`.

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
| `PPTX_MCP_RENDERER` | `auto` (padrão), `powerpoint`, `libreoffice` ou `none`, para o `render_slide_preview`. |

---

## Preview visual (opcional, mas recomendado)

O python-pptx não renderiza slides. Sem preview, o agente "enxerga" pelo `inspect_slide` e pelo `check_layout`. Para ele **ver** o slide:

- **PowerPoint instalado (Windows):** o `render_slide_preview` usa automação COM (o `pywin32` já vem com o `mcp` no Windows). A renderização é exata e local. O servidor nunca fecha apresentações que você tenha abertas.
- **Ou LibreOffice instalado:** converte localmente para PDF e depois para PNG (precisa de `pdftoppm` ou `PyMuPDF`).

A ferramenta devolve a imagem diretamente para o agente (modelos multimodais).

---

## Fluxo recomendado para o agente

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
.venv\Scripts\python tests\test_tools.py
.venv\Scripts\python examples\demo_deck.py out\demo.pptx
```

## Limitações conhecidas (python-pptx)

- SmartArt, animações e transições não são suportados.
- `check_layout` e `shrink_text_to_fit` estimam o tamanho do texto por heurística (sem métricas de fonte). Para ter certeza, use o preview.
- Gráficos não podem ser copiados entre slides com `duplicate_shape` (use `duplicate_slide`).
- `autofit="shrink_text_on_overflow"` só é recalculado quando o PowerPoint edita o texto. Prefira `shrink_text_to_fit`.

## Arquitetura

```
pptx_mcp/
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

Para adicionar uma ferramenta, crie uma função com type hints e docstring e decore com `@tool()`. Ela aparece automaticamente no MCP e no `apply_operations`.
