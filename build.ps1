param([string]$Python = 'python')

$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$compiler = (Get-Command ISCC.exe -ErrorAction SilentlyContinue).Source
if (-not $compiler) {
    $compiler = Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe'
}
if (-not (Test-Path -LiteralPath $compiler)) {
    throw 'Instale o Inno Setup 6 para gerar o instalador.'
}

$version = & $Python -c 'from version import VERSION; print(VERSION)'
if ($LASTEXITCODE -ne 0 -or $version -notmatch '^[0-9]+\.[0-9]+\.[0-9]+$') {
    throw 'Falha ao ler a versao em version.py.'
}

& $Python -m pip install -r requirements-build.txt
if ($LASTEXITCODE -ne 0) { throw 'Falha ao instalar dependencias.' }
& $Python -m unittest discover -s tests
if ($LASTEXITCODE -ne 0) { throw 'Falha nos testes.' }
& $Python -m PyInstaller --onefile --windowed --noconfirm --clean --name AjustadorExcel main.py
if ($LASTEXITCODE -ne 0) { throw 'Falha no build do aplicativo.' }
& $compiler "/DAppVersion=$version" 'installer\AjustadorExcel.iss'
if ($LASTEXITCODE -ne 0) { throw 'Falha ao compilar o instalador.' }

$installer = 'installer\output\AjustadorExcel-Setup.exe'
$hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $installer).Hash.ToLowerInvariant()
Set-Content -Encoding Ascii -LiteralPath "$installer.sha256" -Value "$hash  AjustadorExcel-Setup.exe"
Write-Host "Instalador e SHA-256 gerados para v$version em installer\output."
