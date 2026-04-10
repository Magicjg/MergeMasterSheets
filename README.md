# MergeMasterSheets

[![Release](https://img.shields.io/github/v/release/Magicjg/MergeMasterSheets?display_name=tag)](https://github.com/Magicjg/MergeMasterSheets/releases/latest)
[![License](https://img.shields.io/github/license/Magicjg/MergeMasterSheets)](LICENSE)

Aplicacion de escritorio en Python para unir, revisar y transformar archivos `CSV` y `XLSX`.

[Descargar ultimo build para Windows](https://github.com/Magicjg/MergeMasterSheets/releases/latest)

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
- `dist\MergeMasterSheets-v1.0-windows-x64.zip`

## Archivos del proyecto

- `MergeMasterSheets.py`: aplicacion principal
- `MergeMasterSheets.spec`: configuracion de `PyInstaller` para el build de Windows
- `build_windows.ps1`: script para generar el ejecutable
- `requirements.txt`: dependencias del proyecto
- `LICENSE`: licencia MIT del proyecto
- `.vscode/settings.json`: configura VS Code para usar la `.venv` local

## Notas

- `config.json` se genera localmente para guardar preferencias y no se sube al repo.
- Los archivos de prueba y temporales tambien quedan fuera del repo por `.gitignore`.
