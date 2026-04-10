$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonExe = Join-Path $projectRoot ".venv\Scripts\python.exe"
$specFile = Join-Path $projectRoot "MergeMasterSheets.spec"
$installerScript = Join-Path $projectRoot "MergeMasterSheetsInstaller.iss"
$mainScript = Join-Path $projectRoot "MergeMasterSheets.py"
$iconFile = Join-Path $projectRoot "assets\app-icon.ico"
$buildDir = Join-Path $projectRoot "build"
$distDir = Join-Path $projectRoot "dist"
$appDir = Join-Path $distDir "MergeMasterSheets"
$isccPath = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not (Test-Path $pythonExe)) {
    throw "No se encontro la .venv del proyecto en $pythonExe"
}

if (-not (Test-Path $specFile)) {
    throw "No se encontro el archivo spec en $specFile"
}

if (-not (Test-Path $mainScript)) {
    throw "No se encontro el archivo principal en $mainScript"
}

if (-not (Test-Path $iconFile)) {
    throw "No se encontro el icono de la aplicacion en $iconFile"
}

if (-not (Test-Path $installerScript)) {
    throw "No se encontro el script del instalador en $installerScript"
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
    $setupFile = Join-Path $distDir "MergeMasterSheets-Setup-v$appVersion.exe"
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

    $bundledConfig = Join-Path $appDir "config.json"
    if (Test-Path $bundledConfig) {
        Remove-Item -LiteralPath $bundledConfig -Force
    }

    Compress-Archive -LiteralPath $appDir -DestinationPath $archiveFile -Force

    if ($isccPath) {
        & $isccPath `
            "/DMyAppVersion=$appVersion" `
            "/DMySourceDir=$appDir" `
            "/DMyOutputDir=$distDir" `
            $installerScript
        if ($LASTEXITCODE -ne 0) {
            exit $LASTEXITCODE
        }
    }

    Write-Host ""
    Write-Host "Build completado."
    Write-Host "Carpeta: $appDir"
    Write-Host "ZIP: $archiveFile"
    if ($isccPath) {
        Write-Host "SETUP: $setupFile"
    } else {
        Write-Host "SETUP: Inno Setup no encontrado, se omitio el instalador."
    }
} finally {
    Pop-Location
}
