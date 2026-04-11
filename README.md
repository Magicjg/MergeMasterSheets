# MergeMasterSheets

[<img src="assets/app-icon.png" alt="MergeMasterSheets icon" width="128">](https://github.com/Magicjg/MergeMasterSheets/releases/latest)

[![Release](https://img.shields.io/github/v/release/Magicjg/MergeMasterSheets?display_name=tag)](https://github.com/Magicjg/MergeMasterSheets/releases/latest)
[![License](https://img.shields.io/github/license/Magicjg/MergeMasterSheets)](LICENSE)

Aplicacion de escritorio en Python para unir, revisar y transformar archivos `CSV` y `XLSX`.

[Descargar ultimo build para Windows](https://github.com/Magicjg/MergeMasterSheets/releases/latest)

![Vista principal de MergeMasterSheets](assets/app-screenshot.png)

## Descarga recomendada

La forma recomendada de usar MergeMasterSheets es el build portable:

1. Descarga el archivo `MergeMasterSheets-v1.0.3-windows-x64.zip`
2. Extrae la carpeta
3. Ejecuta `MergeMasterSheets.exe`

Asi evitas la friccion del instalador y normalmente hay menos bloqueos de confianza en Windows.

## Funciones

- Unir varios archivos por encabezados
- Combinar archivos por nombre base
- Separar un `XLSX` por hojas
- Separar un `CSV` por bloques de filas
- Deduplicar una hoja por columnas clave
- Exportar columnas seleccionadas
- Vista previa tabular con scroll vertical y horizontal
- Tema claro y oscuro
- Arrastrar y soltar archivos o carpetas

## Requisitos

- Python 3.14 o compatible
- Dependencias de `requirements.txt`

## Instalacion

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Ejecutar

```powershell
.\.venv\Scripts\python.exe .\MergeMasterSheets.py
```

## Generar ejecutable para Windows

```powershell
.\build_windows.ps1
```

El script genera:

- `dist\MergeMasterSheets\MergeMasterSheets.exe`
- `dist\MergeMasterSheets-v1.0.3-windows-x64.zip`

## Firmar el instalador y el ejecutable

Si tienes un certificado `.pfx`, el mismo script puede firmar automaticamente `MergeMasterSheets.exe` y `MergeMasterSheets-Setup-*.exe`.

```powershell
$env:MMS_SIGN_PFX_PATH="C:\ruta\tu-certificado.pfx"
$env:MMS_SIGN_PFX_PASSWORD="tu-password"
$env:MMS_SIGN_TIMESTAMP_URL="http://timestamp.digicert.com"
.\build_windows.ps1
```

Notas:

- `MMS_SIGN_TIMESTAMP_URL` es opcional; si no la defines, el script usa `http://timestamp.digicert.com`.
- Sin certificado, Windows seguira mostrando `editor desconocido` y SmartScreen puede bloquear el instalador.
- La firma ayuda con la confianza del sistema, pero la reputacion de SmartScreen mejora con el tiempo y con descargas validas.

## Instalar como app en Windows

El instalador sigue disponible como opcion secundaria, pero ya no es la ruta recomendada.

Si aun quieres generarlo localmente:

```powershell
$env:MMS_BUILD_INSTALLER="1"
.\build_windows.ps1
```

La instalacion crea acceso directo, entrada en el menu Inicio y desinstalador.

La version instalada guarda sus preferencias en `%APPDATA%\MergeMasterSheets\config.json`.

## Archivos del proyecto

- `MergeMasterSheets.py`: aplicacion principal
- `MergeMasterSheets.spec`: configuracion de `PyInstaller` para el build de Windows
- `MergeMasterSheetsInstaller.iss`: script de `Inno Setup` para generar el instalador
- `build_windows.ps1`: script para generar el ejecutable portable, el ZIP y el instalador
- `requirements.txt`: dependencias del proyecto
- `LICENSE`: licencia MIT del proyecto
- `.vscode/settings.json`: configura VS Code para usar la `.venv` local

## Notas

- `config.json` se guarda junto al proyecto al ejecutar desde codigo fuente y en `%APPDATA%\MergeMasterSheets` al usar el build instalado.
- Los archivos de prueba y temporales tambien quedan fuera del repo por `.gitignore`.
