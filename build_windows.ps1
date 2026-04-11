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
$buildInstaller = $env:MMS_BUILD_INSTALLER -eq "1"
$signToolPath = @(
    "C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64\signtool.exe",
    "C:\Program Files (x86)\Windows Kits\10\bin\10.0.22621.0\x64\signtool.exe",
    "C:\Program Files (x86)\Windows Kits\10\bin\x64\signtool.exe",
    "C:\Program Files (x86)\Windows Kits\10\App Certification Kit\signtool.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
$isccPath = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

function Invoke-CodeSigning {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$FilesToSign
    )

    $certificatePath = $env:MMS_SIGN_PFX_PATH
    $certificatePassword = $env:MMS_SIGN_PFX_PASSWORD
    $timestampUrl = $env:MMS_SIGN_TIMESTAMP_URL

    if (-not $certificatePath) {
        Write-Host "Firma: omitida (define MMS_SIGN_PFX_PATH para activar code signing)."
        return
    }

    if (-not (Test-Path $certificatePath)) {
        throw "No se encontro el certificado PFX en MMS_SIGN_PFX_PATH: $certificatePath"
    }

    if (-not $signToolPath) {
        throw "No se encontro signtool.exe. Instala Windows SDK para firmar binarios."
    }

    if (-not $certificatePassword) {
        throw "Falta MMS_SIGN_PFX_PASSWORD para firmar el build."
    }

    if (-not $timestampUrl) {
        $timestampUrl = "http://timestamp.digicert.com"
    }

    foreach ($filePath in $FilesToSign) {
        if (-not (Test-Path $filePath)) {
            throw "No se encontro el archivo para firmar: $filePath"
        }

        & $signToolPath sign `
            /fd SHA256 `
            /f $certificatePath `
            /p $certificatePassword `
            /tr $timestampUrl `
            /td SHA256 `
            $filePath

        if ($LASTEXITCODE -ne 0) {
            exit $LASTEXITCODE
        }
    }

    Write-Host "Firma: completada."
}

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

    Invoke-CodeSigning -FilesToSign @($distExePath)
    Compress-Archive -LiteralPath $appDir -DestinationPath $archiveFile -Force

    if ($buildInstaller -and $isccPath) {
        & $isccPath `
            "/DMyAppVersion=$appVersion" `
            "/DMySourceDir=$appDir" `
            "/DMyOutputDir=$distDir" `
            $installerScript
        if ($LASTEXITCODE -ne 0) {
            exit $LASTEXITCODE
        }

        Invoke-CodeSigning -FilesToSign @($setupFile)
    }

    Write-Host ""
    Write-Host "Build completado."
    Write-Host "Carpeta: $appDir"
    Write-Host "ZIP: $archiveFile"
    if ($buildInstaller -and $isccPath) {
        Write-Host "SETUP: $setupFile"
    } elseif ($buildInstaller) {
        Write-Host "SETUP: Inno Setup no encontrado, se omitio el instalador."
    } else {
        Write-Host "SETUP: omitido (define MMS_BUILD_INSTALLER=1 para generarlo)."
    }
    if ($env:MMS_SIGN_PFX_PATH) {
        Write-Host "SIGN: firmado con certificado configurado."
    } else {
        Write-Host "SIGN: build sin firma digital."
    }
} finally {
    Pop-Location
}
