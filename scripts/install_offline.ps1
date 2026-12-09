# Rode na máquina corporativa (SEM internet), na raiz do projeto, com a pasta .\wheels já copiada.
#
#   powershell -ExecutionPolicy Bypass -File scripts\install_offline.ps1

param([string]$Wheels = "wheels")

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

if (-not (Test-Path $Wheels)) { throw "Pasta '$Wheels' não encontrada. Rode download_wheels.ps1 numa máquina com internet." }

python -m venv .venv
$py = Join-Path $root ".venv\Scripts\python.exe"

& $py -m pip install --no-index --find-links $Wheels setuptools wheel
& $py -m pip install --no-index --find-links $Wheels -r requirements.txt
& $py -m pip install --no-index --find-links $Wheels --no-build-isolation --no-deps -e .

Write-Host "`nTestando..." -ForegroundColor Cyan
& $py tests\test_design.py
& $py tests\test_tools.py
& $py examples\design_deck.py out\design_demo.pptx

Write-Host "`nInstalado. Comando do servidor MCP:" -ForegroundColor Green
Write-Host "  $py -m pptx_mcp"
