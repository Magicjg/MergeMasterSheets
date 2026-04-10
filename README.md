# MergeMasterSheets

Aplicacion de escritorio en Python para unir, revisar y transformar archivos `CSV` y `XLSX`.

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

## Archivos del proyecto

- `MergeMasterSheets.py`: aplicacion principal
- `requirements.txt`: dependencias del proyecto
- `LICENSE`: licencia MIT del proyecto
- `.vscode/settings.json`: configura VS Code para usar la `.venv` local

## Notas

- `config.json` se genera localmente para guardar preferencias y no se sube al repo.
- Los archivos de prueba y temporales tambien quedan fuera del repo por `.gitignore`.
