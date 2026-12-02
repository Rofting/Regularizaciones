param([switch]$SinDependencias)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$python = if (Test-Path '.venv\Scripts\python.exe') { '.venv\Scripts\python.exe' } else { 'python' }

if (-not $SinDependencias) {
    & $python -m pip install -r requirements-build.txt
    if ($LASTEXITCODE -ne 0) { throw 'No se pudieron instalar las dependencias de build' }
}

$poppler = Get-Command pdftoppm.exe -ErrorAction SilentlyContinue
if ($poppler -and $env:ChocolateyInstall -and
    ((Split-Path -Parent $poppler.Source) -eq (Join-Path $env:ChocolateyInstall 'bin'))) {
    $tools = Join-Path $env:ChocolateyInstall 'lib\poppler\tools'
    $poppler = Get-ChildItem -LiteralPath $tools -Recurse -File -Filter pdftoppm.exe -ErrorAction SilentlyContinue |
        Where-Object {
            (Test-Path -LiteralPath (Join-Path $_.DirectoryName 'pdfinfo.exe') -PathType Leaf) -and
            (Test-Path -LiteralPath (Join-Path $_.DirectoryName 'poppler.dll') -PathType Leaf)
        } |
        Select-Object -First 1
}
if (-not $poppler) {
    $packages = Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Packages'
    if (Test-Path $packages) {
        $poppler = Get-ChildItem $packages -Recurse -Filter pdftoppm.exe -ErrorAction SilentlyContinue |
            Select-Object -First 1
    }
}
if ($poppler) {
    $popplerPath = if ($poppler.Source) { $poppler.Source } else { $poppler.FullName }
    $env:POPPLER_BIN_DIR = Split-Path -Parent $popplerPath
} else {
    throw 'Falta Poppler para incluir el lector de PDF escaneados en el paquete'
}

& $python -m PyInstaller --noconfirm --clean Regularizaciones.spec
if ($LASTEXITCODE -ne 0) { throw 'Falló el build de PyInstaller' }
$exe = Join-Path $root 'dist\Regularizaciones\Regularizaciones.exe'
if (-not (Test-Path $exe)) { throw "No se generó $exe" }

$forbidden = @('gestion.db', 'ui_prefs.json', 'proveedores_despacho.json', 'letter_identities.json')
foreach ($name in $forbidden) {
    if (Get-ChildItem (Join-Path $root 'dist\Regularizaciones') -Recurse -File -Filter $name) {
        throw "El paquete contiene un archivo privado: $name"
    }
}
Write-Host "Distribución lista: $exe"
