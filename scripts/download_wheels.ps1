# Rode numa máquina COM internet (Windows, mesma versão de Python da máquina corporativa).
# Gera a pasta .\wheels com tudo o que o servidor precisa, para instalar offline.
#
#   powershell -ExecutionPolicy Bypass -File scripts\download_wheels.ps1
#   powershell -ExecutionPolicy Bypass -File scripts\download_wheels.ps1 -PythonVersion 3.12

param(
    [string]$PythonVersion = "",   # ex.: 3.11, 3.12 — vazio = versão do python atual
    [string]$Dest = "wheels"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

New-Item -ItemType Directory -Force -Path $Dest | Out-Null

$pipArgs = @("-m", "pip", "download", "-r", "requirements.txt", "-d", $Dest,
          "--only-binary=:all:", "--platform", "win_amd64")
if ($PythonVersion -ne "") {
    $pipArgs += @("--python-version", $PythonVersion)
} else {
    $v = (python -c "import sys;print(f'{sys.version_info[0]}.{sys.version_info[1]}')")
    $pipArgs += @("--python-version", $v)
}
python @pipArgs

# ferramentas de build para instalar o próprio pacote offline
python -m pip download setuptools wheel -d $Dest --only-binary=:all:

Write-Host ""
Write-Host "OK. Copie a pasta '$Dest' junto com o projeto para a máquina corporativa" -ForegroundColor Green
Write-Host "e rode scripts\install_offline.ps1 lá."
