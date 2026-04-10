$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonExe = Join-Path $projectRoot ".venv\Scripts\python.exe"
$specFile = Join-Path $projectRoot "MergeMasterSheets.spec"
$mainScript = Join-Path $projectRoot "MergeMasterSheets.py"
$buildDir = Join-Path $projectRoot "build"
$distDir = Join-Path $projectRoot "dist"
$appDir = Join-Path $distDir "MergeMasterSheets"

if (-not (Test-Path $pythonExe)) {
    throw "No se encontro la .venv del proyecto en $pythonExe"
}

if (-not (Test-Path $specFile)) {
    throw "No se encontro el archivo spec en $specFile"
}

if (-not (Test-Path $mainScript)) {
    throw "No se encontro el archivo principal en $mainScript"
}

Push-Location $projectRoot
try {
    $sourceText = Get-Content -LiteralPath $mainScript -Raw
    $versionMatch = [regex]::Match($sourceText, 'APP_VERSION\s*=\s*"([^"]+)"')
    if (-not $versionMatch.Success) {
        throw "No se pudo leer APP_VERSION desde $mainScript"
    }

    $appVersion = $versionMatch.Groups[1].Value
    $archiveFile = Join-Path $distDir "MergeMasterSheets-v$appVersion-windows-x64.zip"
    $distExePath = Join-Path $appDir "MergeMasterSheets.exe"
    $runningBuildProcess = Get-CimInstance Win32_Process -Filter "Name = 'MergeMasterSheets.exe'" |
        Where-Object { $_.ExecutablePath -eq $distExePath }

    if ($runningBuildProcess) {
        throw "Cierra el ejecutable en dist antes de volver a compilar: $distExePath"
    }

    foreach ($targetDir in @($buildDir, $distDir)) {
        if (Test-Path $targetDir) {
            Remove-Item -LiteralPath $targetDir -Recurse -Force
        }
    }

    & $pythonExe -m PyInstaller --noconfirm --clean $specFile
    if ($LASTEXITCODE -ne 0) {
        exit $LASTEXITCODE
    }

    Compress-Archive -LiteralPath $appDir -DestinationPath $archiveFile -Force

    Write-Host ""
    Write-Host "Build completado."
    Write-Host "Carpeta: $appDir"
    Write-Host "ZIP: $archiveFile"
} finally {
    Pop-Location
}
