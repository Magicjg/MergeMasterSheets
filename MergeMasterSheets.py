APP_NAME = "MergeMasterSheets"
APP_VERSION = "1.0.3"

from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
import csv
import json
import os
import posixpath
import re
import subprocess
import sys
import unicodedata
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False
    DND_FILES = None
    TkinterDnD = None

try:
    import openpyxl

    OPENPYXL_AVAILABLE = True
except Exception:
    OPENPYXL_AVAILABLE = False

def get_config_file():
    if getattr(sys, "frozen", False):
        appdata_root = Path(os.getenv("APPDATA") or str(Path.home()))
        return appdata_root / APP_NAME / "config.json"
    return Path(__file__).resolve().parent / "config.json"


def get_resource_path(relative_path):
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path / relative_path


CONFIG_FILE = get_config_file()
APP_ICON_ICO = get_resource_path("assets/app-icon.ico")
APP_ICON_PNG = get_resource_path("assets/app-icon.png")
PROJECT_EXTENSION = ".mms.json"
PREVIEW_LIMIT = 150
SUPPORTED_EXTENSIONS = {".csv", ".xlsx"}
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


@dataclass
class SheetTable:
    source_path: str
    sheet_name: str
    headers: list[str]
    rows: list[dict[str, str]]
    file_type: str
    warnings: list[str] = field(default_factory=list)

    @property
    def row_count(self):
        return len(self.rows)

    @property
    def column_count(self):
        return len(self.headers)


@dataclass
class WorkbookData:
    source_path: str
    file_type: str
    sheets: list[SheetTable]
    warnings: list[str] = field(default_factory=list)

    @property
    def sheet_count(self):
        return len(self.sheets)


def normalize_path(path_str):
    return str(Path(path_str).expanduser().resolve())


def sanitize_filename(name):
    clean = (name or "").strip()
    clean = re.sub(r'[<>:"/\\|?*]+', "_", clean)
    clean = re.sub(r"\s+", " ", clean).strip(" .")
    return clean or "archivo"


def safe_sheet_name(name, used_names=None):
    clean = re.sub(r'[:\\/*?\[\]]+', "_", (name or "").strip())
    clean = clean[:31].strip()
    clean = clean or "Sheet"
    if used_names is None:
        return clean
    base = clean
    counter = 2
    existing = {item.lower() for item in used_names}
    while clean.lower() in existing:
        suffix = f"_{counter}"
        clean = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.append(clean)
    return clean


def format_file_size(size_bytes):
    units = ["B", "KB", "MB", "GB", "TB"]
    value = float(size_bytes)
    for unit in units:
        if value < 1024 or unit == units[-1]:
            if unit == "B":
                return f"{int(value)} {unit}"
            return f"{value:.2f} {unit}"
        value /= 1024
    return f"{int(size_bytes)} B"


def ascii_slug(text):
    normalized = unicodedata.normalize("NFKD", (text or ""))
    ascii_text = normalized.encode("ascii", "ignore").decode("ascii")
    ascii_text = re.sub(r"[^0-9A-Za-z]+", "_", ascii_text).strip("_").lower()
    return ascii_text


def normalize_header_name(header, index):
    base = ascii_slug(header)
    return base or f"columna_{index}"


def uniquify_names(names, fallback_prefix="columna"):
    result = []
    seen = set()
    for index, name in enumerate(names, start=1):
        base = (str(name) if name is not None else "").strip()
        if not base:
            base = f"{fallback_prefix}_{index}"
        candidate = base
        counter = 2
        while candidate.lower() in seen:
            candidate = f"{base}_{counter}"
            counter += 1
        seen.add(candidate.lower())
        result.append(candidate)
    return result


def build_group_key(file_path):
    stem = Path(file_path).stem.strip()
    patterns = [
        r"[\s_-]+\d+$",
        r"\(\d+\)$",
        r"[\s_-]+parte[\s_-]*\d+$",
        r"[\s_-]+part[\s_-]*\d+$",
        r"[\s_-]+sheet[\s_-]*\d+$",
        r"[\s_-]+copia$",
        r"[\s_-]+copy$",
    ]
    base = stem
    for pattern in patterns:
        base = re.sub(pattern, "", base, flags=re.IGNORECASE).strip()
    return sanitize_filename(base or stem)


def is_blank_record(record):
    return all(not str(value or "").strip() for value in record.values())


def format_cell_value(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ", timespec="seconds")
    if isinstance(value, (date, time)):
        return value.isoformat()
    return str(value)


def sanitize_xml_text(text):
    allowed = []
    for char in str(text):
        code = ord(char)
        if char in ("\t", "\n", "\r") or code >= 32:
            allowed.append(char)
    return "".join(allowed)


def column_letters(index):
    result = ""
    current = index
    while current > 0:
        current, remainder = divmod(current - 1, 26)
        result = chr(65 + remainder) + result
    return result or "A"


def column_index_from_reference(cell_reference):
    letters = "".join(char for char in cell_reference if char.isalpha())
    if not letters:
        return 0
    value = 0
    for char in letters.upper():
        value = value * 26 + (ord(char) - 64)
    return value


def open_path_in_os(path_str):
    try:
        if os.name == "nt":
            os.startfile(path_str)
        elif os.name == "posix":
            subprocess.Popen(["xdg-open", path_str])
        else:
            subprocess.Popen(["open", path_str])
    except Exception:
        pass


def detect_text_encoding(path_obj):
    with open(path_obj, "rb") as handle:
        sample = handle.read(32768)
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            sample.decode(encoding)
            return encoding
        except Exception:
            continue
    return "utf-8"


def detect_csv_format(sample_text):
    try:
        dialect = csv.Sniffer().sniff(sample_text, delimiters=",;\t|")
        return dialect.delimiter, dialect.quotechar
    except Exception:
        candidates = [",", ";", "\t", "|"]
        delimiter = max(candidates, key=lambda item: sample_text.count(item))
        if sample_text.count(delimiter) == 0:
            delimiter = ","
        return delimiter, '"'


def matrix_to_table(matrix):
    if not matrix:
        return [], []

    max_len = max((len(row) for row in matrix), default=0)
    if max_len == 0:
        return [], []

    normalized_rows = []
    for row in matrix:
        padded = list(row) + [""] * (max_len - len(row))
        normalized_rows.append([format_cell_value(cell) for cell in padded])

    header_index = None
    for index, row in enumerate(normalized_rows):
        if any(str(value).strip() for value in row):
            header_index = index
            break

    if header_index is None:
        return [], []

    header_values = normalized_rows[header_index]
    headers = uniquify_names(header_values, "columna")
    rows = []
    for raw_row in normalized_rows[header_index + 1 :]:
        record = {headers[i]: raw_row[i] for i in range(len(headers))}
        if not is_blank_record(record):
            rows.append(record)
    return headers, rows


def read_csv_workbook(path_obj):
    encoding = detect_text_encoding(path_obj)
    with open(path_obj, "r", encoding=encoding, newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        delimiter, quotechar = detect_csv_format(sample)
        reader = csv.reader(handle, delimiter=delimiter, quotechar=quotechar)
        matrix = [row for row in reader]

    headers, rows = matrix_to_table(matrix)
    sheet_name = sanitize_filename(path_obj.stem)
    table = SheetTable(
        source_path=str(path_obj),
        sheet_name=sheet_name or "CSV",
        headers=headers,
        rows=rows,
        file_type="csv",
    )
    return WorkbookData(source_path=str(path_obj), file_type="csv", sheets=[table])


def get_inline_string(element):
    if element is None:
        return ""
    parts = []
    for node in element.iter():
        if node.tag.endswith("}t") and node.text is not None:
            parts.append(node.text)
    return "".join(parts)


def load_shared_strings(archive):
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings = []
    for item in root.findall(f"{{{NS_MAIN}}}si"):
        strings.append(get_inline_string(item))
    return strings


def extract_xlsx_cell_value(cell, shared_strings):
    formula = cell.find(f"{{{NS_MAIN}}}f")
    if formula is not None and formula.text:
        return f"={formula.text}"

    cell_type = cell.attrib.get("t", "")
    value_node = cell.find(f"{{{NS_MAIN}}}v")
    inline_node = cell.find(f"{{{NS_MAIN}}}is")
    raw_value = value_node.text if value_node is not None and value_node.text is not None else ""

    if cell_type == "s":
        try:
            return shared_strings[int(raw_value)]
        except Exception:
            return raw_value
    if cell_type == "inlineStr":
        return get_inline_string(inline_node)
    if cell_type == "b":
        return "TRUE" if raw_value == "1" else "FALSE"
    return raw_value


def parse_sheet_matrix(sheet_xml_bytes, shared_strings):
    root = ET.fromstring(sheet_xml_bytes)
    sheet_data = root.find(f"{{{NS_MAIN}}}sheetData")
    if sheet_data is None:
        return []

    raw_rows = []
    max_col = 0
    for row in sheet_data.findall(f"{{{NS_MAIN}}}row"):
        row_map = {}
        next_col = 1
        for cell in row.findall(f"{{{NS_MAIN}}}c"):
            reference = cell.attrib.get("r", "")
            col_index = column_index_from_reference(reference) or next_col
            next_col = col_index + 1
            row_map[col_index] = extract_xlsx_cell_value(cell, shared_strings)
            if col_index > max_col:
                max_col = col_index
        raw_rows.append(row_map)

    matrix = []
    for row_map in raw_rows:
        matrix.append([row_map.get(index, "") for index in range(1, max_col + 1)])
    return matrix


def resolve_zip_target(base_file, target):
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_file)
    return posixpath.normpath(posixpath.join(base_dir, target))


def parse_relationships(xml_bytes):
    root = ET.fromstring(xml_bytes)
    mapping = {}
    for rel in root.findall(f"{{{NS_PKG_REL}}}Relationship"):
        mapping[rel.attrib.get("Id", "")] = rel.attrib.get("Target", "")
    return mapping


def read_xlsx_with_openpyxl(path_obj):
    workbook = openpyxl.load_workbook(path_obj, read_only=True, data_only=False)
    tables = []
    for worksheet in workbook.worksheets:
        matrix = []
        for row in worksheet.iter_rows(values_only=True):
            matrix.append([format_cell_value(cell) for cell in row])
        headers, rows = matrix_to_table(matrix)
        tables.append(
            SheetTable(
                source_path=str(path_obj),
                sheet_name=worksheet.title,
                headers=headers,
                rows=rows,
                file_type="xlsx",
            )
        )
    workbook.close()
    return WorkbookData(source_path=str(path_obj), file_type="xlsx", sheets=tables)


def read_xlsx_lite(path_obj):
    with zipfile.ZipFile(path_obj, "r") as archive:
        shared_strings = load_shared_strings(archive)
        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = parse_relationships(archive.read("xl/_rels/workbook.xml.rels"))
        tables = []
        warnings = []
        for sheet in workbook_root.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sheet.attrib.get("name", "Sheet")
            rel_id = sheet.attrib.get(f"{{{NS_DOC_REL}}}id", "")
            target = relationships.get(rel_id)
            if not target:
                warnings.append(f"No se encontro la hoja '{name}'.")
                continue
            sheet_path = resolve_zip_target("xl/workbook.xml", target)
            matrix = parse_sheet_matrix(archive.read(sheet_path), shared_strings)
            headers, rows = matrix_to_table(matrix)
            tables.append(
                SheetTable(
                    source_path=str(path_obj),
                    sheet_name=name,
                    headers=headers,
                    rows=rows,
                    file_type="xlsx",
                )
            )
    return WorkbookData(source_path=str(path_obj), file_type="xlsx", sheets=tables, warnings=warnings)


def read_workbook(path_obj):
    suffix = path_obj.suffix.lower()
    if suffix == ".csv":
        return read_csv_workbook(path_obj)
    if suffix == ".xlsx":
        if OPENPYXL_AVAILABLE:
            return read_xlsx_with_openpyxl(path_obj)
        return read_xlsx_lite(path_obj)
    raise ValueError(f"Formato no soportado: {suffix}")


def write_csv_file(path_obj, headers, rows):
    with open(path_obj, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=headers)
        writer.writeheader()
        for row in rows:
            writer.writerow({header: row.get(header, "") for header in headers})


def build_worksheet_xml(headers, rows):
    all_rows = [headers] + [[row.get(header, "") for header in headers] for row in rows]
    if not all_rows:
        all_rows = [[""]]

    max_col = max(1, max((len(row) for row in all_rows), default=1))
    max_row = max(1, len(all_rows))
    last_ref = f"{column_letters(max_col)}{max_row}"
    xml_parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<worksheet xmlns="{NS_MAIN}">',
        f'<dimension ref="A1:{last_ref}"/>',
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
        "<sheetData>",
    ]

    for row_index, values in enumerate(all_rows, start=1):
        xml_parts.append(f'<row r="{row_index}">')
        for col_index, value in enumerate(values, start=1):
            text = format_cell_value(value)
            if text == "":
                continue
            reference = f"{column_letters(col_index)}{row_index}"
            safe_text = escape(sanitize_xml_text(text))
            xml_parts.append(
                f'<c r="{reference}" t="inlineStr"><is><t xml:space="preserve">{safe_text}</t></is></c>'
            )
        xml_parts.append("</row>")

    xml_parts.extend(["</sheetData>", "</worksheet>"])
    return "".join(xml_parts).encode("utf-8")


def build_content_types_xml(sheet_count):
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    ]
    for index in range(1, sheet_count + 1):
        parts.append(
            f'<Override PartName="/xl/worksheets/sheet{index}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    parts.append("</Types>")
    return "".join(parts).encode("utf-8")


def build_root_relationships_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_PKG_REL}">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    ).encode("utf-8")


def build_workbook_xml(sheet_names):
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_DOC_REL}"><sheets>',
    ]
    for index, sheet_name in enumerate(sheet_names, start=1):
        parts.append(f'<sheet name="{escape(sheet_name)}" sheetId="{index}" r:id="rId{index}"/>')
    parts.append("</sheets></workbook>")
    return "".join(parts).encode("utf-8")


def build_workbook_relationships_xml(sheet_count):
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{NS_PKG_REL}">',
    ]
    for index in range(1, sheet_count + 1):
        parts.append(
            f'<Relationship Id="rId{index}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{index}.xml"/>'
        )
    parts.append("</Relationships>")
    return "".join(parts).encode("utf-8")


def write_xlsx_lite(path_obj, sheet_payloads):
    used_names = []
    normalized_payloads = []
    for payload in sheet_payloads:
        headers = payload["headers"]
        rows = payload["rows"]
        if not headers and not rows:
            headers = ["columna_1"]
        name = safe_sheet_name(payload.get("name", "Sheet"), used_names)
        normalized_payloads.append({"name": name, "headers": headers, "rows": rows})

    with zipfile.ZipFile(path_obj, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", build_content_types_xml(len(normalized_payloads)))
        archive.writestr("_rels/.rels", build_root_relationships_xml())
        archive.writestr("xl/workbook.xml", build_workbook_xml([item["name"] for item in normalized_payloads]))
        archive.writestr("xl/_rels/workbook.xml.rels", build_workbook_relationships_xml(len(normalized_payloads)))
        for index, payload in enumerate(normalized_payloads, start=1):
            archive.writestr(
                f"xl/worksheets/sheet{index}.xml",
                build_worksheet_xml(payload["headers"], payload["rows"]),
            )


def write_xlsx_with_openpyxl(path_obj, sheet_payloads):
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    used_names = []
    for payload in sheet_payloads:
        name = safe_sheet_name(payload.get("name", "Sheet"), used_names)
        worksheet = workbook.create_sheet(title=name)
        headers = payload["headers"]
        rows = payload["rows"]
        if headers:
            worksheet.append(headers)
            for row in rows:
                worksheet.append([row.get(header, "") for header in headers])
        else:
            worksheet.append(["columna_1"])
    workbook.save(path_obj)
    workbook.close()


def write_xlsx_file(path_obj, sheet_payloads):
    if OPENPYXL_AVAILABLE:
        write_xlsx_with_openpyxl(path_obj, sheet_payloads)
    else:
        write_xlsx_lite(path_obj, sheet_payloads)


def write_tabular_output(path_obj, headers, rows, sheet_name="Master"):
    if path_obj.suffix.lower() == ".csv":
        write_csv_file(path_obj, headers, rows)
    elif path_obj.suffix.lower() == ".xlsx":
        write_xlsx_file(path_obj, [{"name": sheet_name, "headers": headers, "rows": rows}])
    else:
        raise ValueError("La extension de salida debe ser .csv o .xlsx")


def build_header_mapping(headers, normalize_headers=False):
    mapping = {}
    used = set()
    ordered = []
    for index, header in enumerate(headers, start=1):
        if normalize_headers:
            base = normalize_header_name(header, index)
        else:
            base = (str(header) if header is not None else "").strip() or f"columna_{index}"
        candidate = base
        counter = 2
        while candidate.lower() in used:
            candidate = f"{base}_{counter}"
            counter += 1
        used.add(candidate.lower())
        mapping[header] = candidate
        ordered.append(candidate)
    return mapping, ordered


def dedupe_records(rows, keys):
    seen = set()
    unique = []
    for row in rows:
        marker = tuple(row.get(key, "") for key in keys)
        if marker in seen:
            continue
        seen.add(marker)
        unique.append(row)
    return unique


def merge_tables(
    tables,
    include_source_columns=True,
    normalize_headers=False,
    common_columns_only=False,
    dedupe_merged_rows=False,
):
    valid_tables = [table for table in tables if table.headers]
    if not valid_tables:
        return [], []

    merged_tables = []
    all_headers = []
    seen_headers = set()
    common_headers = None

    for table in valid_tables:
        header_mapping, normalized_headers = build_header_mapping(table.headers, normalize_headers)
        transformed_rows = []
        for row in table.rows:
            transformed = {}
            for source_header, target_header in header_mapping.items():
                transformed[target_header] = format_cell_value(row.get(source_header, ""))
            if include_source_columns:
                transformed["__archivo_origen"] = Path(table.source_path).name
                transformed["__hoja_origen"] = table.sheet_name
            transformed_rows.append(transformed)

        merged_tables.append((table, normalized_headers, transformed_rows))

        for header in normalized_headers:
            if header not in seen_headers:
                seen_headers.add(header)
                all_headers.append(header)

        header_set = set(normalized_headers)
        common_headers = header_set if common_headers is None else common_headers & header_set

    data_headers = [header for header in all_headers if not common_columns_only or header in common_headers]
    if not data_headers:
        raise ValueError("No hay columnas compatibles para unir con la opcion actual.")

    final_headers = list(data_headers)
    if include_source_columns:
        final_headers.extend(["__archivo_origen", "__hoja_origen"])

    final_rows = []
    for _, _, transformed_rows in merged_tables:
        for row in transformed_rows:
            final_rows.append({header: row.get(header, "") for header in final_headers})

    if dedupe_merged_rows:
        keys = data_headers or [header for header in final_headers if not header.startswith("__")]
        final_rows = dedupe_records(final_rows, keys)

    return final_headers, final_rows


class MultiSelectDialog(simpledialog.Dialog):
    def __init__(self, parent, title, prompt, items, preselected=None, allow_empty=False):
        self.prompt = prompt
        self.items = items
        self.preselected = list(preselected or [])
        self.allow_empty = allow_empty
        self.result = None
        super().__init__(parent, title)

    def body(self, master):
        tk.Label(master, text=self.prompt, justify="left", wraplength=420).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(10, 8)
        )

        list_frame = tk.Frame(master)
        list_frame.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=10)
        master.grid_rowconfigure(1, weight=1)
        master.grid_columnconfigure(0, weight=1)

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            width=52,
            height=min(16, max(8, len(self.items))),
            exportselection=False,
        )
        self.listbox.pack(side="left", fill="both", expand=True)

        scrollbar = tk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=scrollbar.set)

        for item in self.items:
            self.listbox.insert("end", item)

        preselected_set = {item for item in self.preselected}
        for index, item in enumerate(self.items):
            if item in preselected_set:
                self.listbox.selection_set(index)

        controls = tk.Frame(master)
        controls.grid(row=2, column=0, columnspan=2, sticky="ew", padx=10, pady=(8, 0))
        tk.Button(controls, text="Seleccionar todo", command=self.select_all).pack(side="left")
        tk.Button(controls, text="Limpiar", command=self.clear_selection).pack(side="left", padx=(6, 0))
        return self.listbox

    def select_all(self):
        self.listbox.selection_set(0, "end")

    def clear_selection(self):
        self.listbox.selection_clear(0, "end")

    def validate(self):
        selected = [self.items[index] for index in self.listbox.curselection()]
        if not selected and not self.allow_empty:
            messagebox.showwarning("Atencion", "Selecciona al menos una opcion.", parent=self)
            return False
        self.result = selected
        return True


class MergeMasterSheetsApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("1380x860")
        self.root.minsize(1120, 700)
        self._window_icon = None
        self.apply_window_icon()

        self.files = []
        self.data_cache = {}
        self.current_preview_path = None

        self.config_data = self.load_config()
        self.current_theme = self.config_data.get("theme", "light")
        self.apply_theme_palette()
        self.output_name_var = tk.StringVar(value=self.config_data.get("default_output_name", "SHEETS_UNIDAS"))
        self.output_format_var = tk.StringVar(value=self.config_data.get("default_output_format", ".xlsx"))
        self.include_source_var = tk.BooleanVar(value=self.config_data.get("include_source_columns", True))
        self.normalize_headers_var = tk.BooleanVar(value=self.config_data.get("normalize_headers", False))
        self.common_columns_var = tk.BooleanVar(value=self.config_data.get("common_columns_only", False))
        self.dedupe_var = tk.BooleanVar(value=self.config_data.get("dedupe_rows", False))
        self.open_result_var = tk.BooleanVar(value=self.config_data.get("open_result_after_save", True))
        self.open_folder_var = tk.BooleanVar(value=self.config_data.get("open_folder_after_save", False))
        self.preview_sheet_var = tk.StringVar(value="")

        self.configure_styles()
        self.create_menubar()
        self.create_widgets()
        self.update_summary()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def apply_window_icon(self):
        try:
            if APP_ICON_ICO.exists():
                self.root.iconbitmap(default=str(APP_ICON_ICO))
            if APP_ICON_PNG.exists():
                self._window_icon = tk.PhotoImage(file=str(APP_ICON_PNG))
                self.root.iconphoto(True, self._window_icon)
        except Exception:
            self._window_icon = None

    def get_theme_colors(self):
        if self.current_theme == "dark":
            return {
                "bg_main": "#111827",
                "bg_card": "#1f2937",
                "bg_list": "#0f172a",
                "border": "#334155",
                "fg_text": "#e5e7eb",
                "fg_muted": "#94a3b8",
                "fg_title": "#f8fafc",
                "accent": "#60a5fa",
                "accent_soft": "#1d4ed8",
                "success": "#22c55e",
                "warning": "#f59e0b",
                "danger": "#ef4444",
                "secondary": "#8b5cf6",
                "button_text": "#ffffff",
            }
        return {
            "bg_main": "#eef2f7",
            "bg_card": "#ffffff",
            "bg_list": "#f8fafc",
            "border": "#dbe2ea",
            "fg_text": "#0f172a",
            "fg_muted": "#64748b",
            "fg_title": "#0b1220",
            "accent": "#2563eb",
            "accent_soft": "#dbeafe",
            "success": "#16a34a",
            "warning": "#d97706",
            "danger": "#dc2626",
            "secondary": "#7c3aed",
            "button_text": "#ffffff",
        }

    def apply_theme_palette(self):
        colors = self.get_theme_colors()
        self.bg_main = colors["bg_main"]
        self.bg_card = colors["bg_card"]
        self.bg_list = colors["bg_list"]
        self.border = colors["border"]
        self.fg_text = colors["fg_text"]
        self.fg_muted = colors["fg_muted"]
        self.fg_title = colors["fg_title"]
        self.accent = colors["accent"]
        self.accent_soft = colors["accent_soft"]
        self.success = colors["success"]
        self.warning = colors["warning"]
        self.danger = colors["danger"]
        self.secondary = colors["secondary"]
        self.button_text = colors["button_text"]

    def load_config(self):
        defaults = {
            "last_open_folder": str(Path.home()),
            "last_save_folder": str(Path.home()),
            "default_output_name": "SHEETS_UNIDAS",
            "default_output_format": ".xlsx",
            "include_source_columns": True,
            "normalize_headers": False,
            "common_columns_only": False,
            "dedupe_rows": False,
            "open_result_after_save": True,
            "open_folder_after_save": False,
            "theme": "light",
        }
        if CONFIG_FILE.exists():
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as handle:
                    data = json.load(handle)
                defaults.update(data)
            except Exception:
                pass
        return defaults

    def save_config(self):
        self.config_data["default_output_name"] = self.output_name_var.get().strip() or "SHEETS_UNIDAS"
        self.config_data["default_output_format"] = self.output_format_var.get()
        self.config_data["include_source_columns"] = self.include_source_var.get()
        self.config_data["normalize_headers"] = self.normalize_headers_var.get()
        self.config_data["common_columns_only"] = self.common_columns_var.get()
        self.config_data["dedupe_rows"] = self.dedupe_var.get()
        self.config_data["open_result_after_save"] = self.open_result_var.get()
        self.config_data["open_folder_after_save"] = self.open_folder_var.get()
        self.config_data["theme"] = self.current_theme
        CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
        with open(CONFIG_FILE, "w", encoding="utf-8") as handle:
            json.dump(self.config_data, handle, indent=4, ensure_ascii=False)

    def configure_styles(self):
        self.root.configure(bg=self.bg_main)
        self.style = ttk.Style()
        self.style.theme_use("default")
        self.root.option_add("*TCombobox*Listbox.background", self.bg_card)
        self.root.option_add("*TCombobox*Listbox.foreground", self.fg_text)
        self.root.option_add("*TCombobox*Listbox.selectBackground", self.accent)
        self.root.option_add("*TCombobox*Listbox.selectForeground", self.button_text)
        self.style.configure(
            "Preview.Treeview",
            background=self.bg_card,
            fieldbackground=self.bg_card,
            foreground=self.fg_text,
            bordercolor=self.border,
            rowheight=28,
        )
        self.style.configure(
            "Preview.Treeview.Heading",
            background=self.bg_list,
            foreground=self.fg_title,
            relief="flat",
            borderwidth=1,
        )
        self.style.configure(
            "Files.Treeview",
            background=self.bg_list,
            fieldbackground=self.bg_list,
            foreground=self.fg_text,
            bordercolor=self.border,
            rowheight=30,
        )
        self.style.configure(
            "Files.Treeview.Heading",
            background=self.bg_card,
            foreground=self.fg_title,
            relief="flat",
            borderwidth=1,
        )
        self.style.map("Preview.Treeview", background=[("selected", self.accent_soft)], foreground=[("selected", self.fg_text)])
        self.style.map("Files.Treeview", background=[("selected", self.accent_soft)], foreground=[("selected", self.fg_text)])
        self.style.configure(
            "App.TCombobox",
            fieldbackground=self.bg_list,
            background=self.bg_card,
            foreground=self.fg_text,
            arrowcolor=self.fg_text,
            bordercolor=self.border,
            lightcolor=self.border,
            darkcolor=self.border,
            insertcolor=self.fg_text,
        )
        self.style.map(
            "App.TCombobox",
            fieldbackground=[("readonly", self.bg_list)],
            background=[("readonly", self.bg_card)],
            foreground=[("readonly", self.fg_text)],
        )
        self.style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor=self.bg_list,
            background=self.accent,
            bordercolor=self.border,
            lightcolor=self.accent,
            darkcolor=self.accent,
        )

    def make_card(self, parent):
        return tk.Frame(parent, bg=self.bg_card, highlightbackground=self.border, highlightthickness=1, bd=0)

    def create_scrollbar(self, parent, orient, command):
        return tk.Scrollbar(
            parent,
            orient=orient,
            command=command,
            bg=self.bg_list,
            activebackground=self.accent,
            troughcolor=self.bg_main,
            relief="flat",
            bd=0,
            highlightthickness=0,
            width=12,
        )

    def create_button(self, parent, text, command, color):
        return tk.Button(
            parent,
            text=text,
            command=command,
            font=("Segoe UI", 10, "bold"),
            bg=color,
            fg=self.button_text,
            activebackground=color,
            activeforeground=self.button_text,
            relief="flat",
            bd=0,
            padx=12,
            pady=9,
            cursor="hand2",
        )

    def create_menubar(self):
        menu_kwargs = {
            "bg": self.bg_card,
            "fg": self.fg_text,
            "activebackground": self.accent_soft,
            "activeforeground": self.fg_text,
        }
        menubar = tk.Menu(self.root, **menu_kwargs)

        file_menu = tk.Menu(menubar, tearoff=0, **menu_kwargs)
        file_menu.add_command(label="Agregar archivos", command=self.add_files)
        file_menu.add_command(label="Agregar carpeta", command=self.add_folder)
        file_menu.add_separator()
        file_menu.add_command(label="Salir", command=self.on_close)
        menubar.add_cascade(label="Archivo", menu=file_menu)

        project_menu = tk.Menu(menubar, tearoff=0, **menu_kwargs)
        project_menu.add_command(label="Guardar proyecto", command=self.save_project)
        project_menu.add_command(label="Cargar proyecto", command=self.load_project)
        project_menu.add_separator()
        project_menu.add_command(label="Limpiar lista", command=self.clear_list)
        menubar.add_cascade(label="Proyecto", menu=project_menu)

        tools_menu = tk.Menu(menubar, tearoff=0, **menu_kwargs)
        tools_menu.add_command(label="Unir y guardar", command=self.merge_files)
        tools_menu.add_command(label="Combinar por nombre", command=self.combine_by_name)
        tools_menu.add_separator()
        tools_menu.add_command(label="Separar archivo", command=self.split_selected_file)
        tools_menu.add_command(label="Deduplicar hoja actual", command=self.deduplicate_current_sheet)
        tools_menu.add_command(label="Exportar columnas", command=self.export_selected_columns)
        menubar.add_cascade(label="Herramientas", menu=tools_menu)

        settings_menu = tk.Menu(menubar, tearoff=0, **menu_kwargs)
        settings_menu.add_command(label="Cambiar tema", command=self.toggle_theme)
        menubar.add_cascade(label="Configuracion", menu=settings_menu)

        help_menu = tk.Menu(menubar, tearoff=0, **menu_kwargs)
        help_menu.add_command(label="Resumen de funciones", command=self.show_features)
        help_menu.add_command(label="Acerca de / Version", command=self.show_about)
        menubar.add_cascade(label="Ayuda", menu=help_menu)

        self.root.config(menu=menubar)

    def create_widgets(self):
        header = tk.Frame(self.root, bg=self.bg_main)
        header.pack(fill="x", padx=16, pady=(16, 8))

        tk.Label(
            header,
            text=APP_NAME,
            font=("Segoe UI", 22, "bold"),
            bg=self.bg_main,
            fg=self.fg_title,
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Navaja suiza para unir, separar, depurar y exportar CSV y XLSX desde una sola app.",
            font=("Segoe UI", 10),
            bg=self.bg_main,
            fg=self.fg_muted,
            anchor="w",
        ).pack(anchor="w", pady=(4, 0))

        topbar = tk.Frame(self.root, bg=self.bg_main)
        topbar.pack(fill="x", padx=16, pady=(0, 8))
        self.create_button(topbar, "Archivo", self.add_files, self.accent).pack(side="left", padx=(0, 8))
        self.create_button(topbar, "Carpeta", self.add_folder, self.accent).pack(side="left")

        main = tk.Frame(self.root, bg=self.bg_main)
        main.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        main.grid_columnconfigure(0, weight=0, minsize=390)
        main.grid_columnconfigure(1, weight=1)
        main.grid_columnconfigure(2, weight=0, minsize=270)
        main.grid_rowconfigure(0, weight=1)

        self.left_frame = tk.Frame(main, bg=self.bg_main, width=390)
        self.left_frame.grid(row=0, column=0, sticky="ns", padx=(0, 10))
        self.left_frame.pack_propagate(False)

        self.center_frame = tk.Frame(main, bg=self.bg_main)
        self.center_frame.grid(row=0, column=1, sticky="nsew", padx=(0, 10))
        self.center_frame.pack_propagate(False)

        self.right_frame = tk.Frame(main, bg=self.bg_main, width=270)
        self.right_frame.grid(row=0, column=2, sticky="ns")
        self.right_frame.pack_propagate(False)
        self.right_canvas = tk.Canvas(self.right_frame, bg=self.bg_main, bd=0, highlightthickness=0)
        self.right_scrollbar = self.create_scrollbar(self.right_frame, "vertical", self.right_canvas.yview)
        self.right_scrollbar.pack(side="right", fill="y")
        self.right_canvas.pack(side="left", fill="both", expand=True)
        self.right_canvas.configure(yscrollcommand=self.right_scrollbar.set)
        self.right_scrollable = tk.Frame(self.right_canvas, bg=self.bg_main)
        self.right_window = self.right_canvas.create_window((0, 0), window=self.right_scrollable, anchor="nw")
        self.right_scrollable.bind("<Configure>", self.on_right_scrollable_configure)
        self.right_canvas.bind("<Configure>", self.on_right_canvas_configure)

        self.drop_card = self.make_card(self.left_frame)
        self.drop_card.pack(fill="x", pady=(0, 10))

        drop_text = (
            "Arrastra aqui tus CSV o XLSX\n\nTambien puedes usar los botones superiores"
            if DND_AVAILABLE
            else "Carga CSV o XLSX con los botones superiores\n\nTip: si instalas tkinterdnd2 puedes usar arrastrar y soltar"
        )
        self.drop_area = tk.Label(
            self.drop_card,
            text=drop_text,
            justify="center",
            font=("Segoe UI", 11, "bold"),
            bg=self.bg_card,
            fg=self.fg_text,
            height=5,
        )
        self.drop_area.pack(fill="x", padx=10, pady=10)
        if DND_AVAILABLE:
            self.drop_area.drop_target_register(DND_FILES)
            self.drop_area.dnd_bind("<<Drop>>", self.on_drop)

        self.output_card = self.make_card(self.left_frame)
        self.output_card.pack(fill="x", pady=(0, 10))

        tk.Label(
            self.output_card,
            text="Nombre base de salida",
            font=("Segoe UI", 10, "bold"),
            bg=self.bg_card,
            fg=self.fg_title,
            anchor="w",
        ).pack(fill="x", padx=10, pady=(10, 6))

        self.output_entry = tk.Entry(
            self.output_card,
            textvariable=self.output_name_var,
            font=("Segoe UI", 11),
            relief="flat",
            bd=8,
            bg=self.bg_list,
            fg=self.fg_text,
            insertbackground=self.fg_text,
        )
        self.output_entry.pack(fill="x", padx=10, pady=(0, 10))

        format_row = tk.Frame(self.output_card, bg=self.bg_card)
        format_row.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(
            format_row,
            text="Formato final",
            font=("Segoe UI", 9, "bold"),
            bg=self.bg_card,
            fg=self.fg_text,
        ).pack(side="left")
        self.output_format_combo = ttk.Combobox(
            format_row,
            textvariable=self.output_format_var,
            values=[".xlsx", ".csv"],
            width=10,
            state="readonly",
            style="App.TCombobox",
        )
        self.output_format_combo.pack(side="right")

        self.options_card = self.make_card(self.left_frame)
        self.options_card.pack(fill="x", pady=(0, 10))
        tk.Label(
            self.options_card,
            text="Opciones de merge",
            font=("Segoe UI", 10, "bold"),
            bg=self.bg_card,
            fg=self.fg_title,
            anchor="w",
        ).pack(fill="x", padx=10, pady=(10, 4))

        option_specs = [
            ("Agregar columnas de origen", self.include_source_var),
            ("Normalizar encabezados", self.normalize_headers_var),
            ("Solo columnas comunes", self.common_columns_var),
            ("Eliminar duplicados al unir", self.dedupe_var),
            ("Abrir archivo al terminar", self.open_result_var),
            ("Abrir carpeta al terminar", self.open_folder_var),
        ]
        for text, variable in option_specs:
            tk.Checkbutton(
                self.options_card,
                text=text,
                variable=variable,
                font=("Segoe UI", 9),
                bg=self.bg_card,
                fg=self.fg_text,
                activebackground=self.bg_card,
                activeforeground=self.fg_text,
                selectcolor=self.bg_list,
            ).pack(anchor="w", padx=10, pady=2)

        self.list_card = self.make_card(self.left_frame)
        self.list_card.pack(fill="both", expand=True, pady=(0, 10))
        list_header = tk.Frame(self.list_card, bg=self.bg_card)
        list_header.pack(fill="x", padx=10, pady=(10, 8))
        tk.Label(
            list_header,
            text="Archivos cargados",
            font=("Segoe UI", 10, "bold"),
            bg=self.bg_card,
            fg=self.fg_title,
            anchor="w",
        ).pack(side="left")
        self.list_count_badge = tk.Label(
            list_header,
            text="0",
            font=("Segoe UI", 8, "bold"),
            bg=self.accent_soft,
            fg=self.accent,
            padx=8,
            pady=3,
        )
        self.list_count_badge.pack(side="right")

        list_container = tk.Frame(self.list_card, bg=self.bg_card)
        list_container.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.file_tree = ttk.Treeview(
            list_container,
            columns=("type", "name"),
            show="headings",
            selectmode="extended",
            style="Files.Treeview",
        )
        self.file_tree.heading("type", text="Tipo")
        self.file_tree.heading("name", text="Archivo")
        self.file_tree.column("type", width=72, minwidth=66, stretch=False, anchor="center")
        self.file_tree.column("name", width=270, minwidth=180, stretch=True, anchor="w")
        self.file_tree.pack(side="left", fill="both", expand=True)
        list_scroll = self.create_scrollbar(list_container, "vertical", self.file_tree.yview)
        list_scroll.pack(side="right", fill="y")
        self.file_tree.configure(yscrollcommand=list_scroll.set)
        self.file_tree.bind("<<TreeviewSelect>>", self.on_listbox_select)
        self.file_tree.bind("<Double-Button-1>", lambda event: self.open_current_selection())
        self.bind_file_list_mousewheel()
        self.file_tree.tag_configure("even", background=self.bg_list, foreground=self.fg_text)
        self.file_tree.tag_configure("odd", background=self.bg_card, foreground=self.fg_text)
        self.file_tree.tag_configure("selected_hint", foreground=self.fg_text)

        self.list_detail_label = tk.Label(
            self.list_card,
            text="Selecciona uno o varios archivos. Doble clic para abrir.",
            font=("Segoe UI", 8),
            bg=self.bg_card,
            fg=self.fg_muted,
            anchor="w",
            justify="left",
            wraplength=340,
        )
        self.list_detail_label.pack(fill="x", padx=10, pady=(0, 10))

        self.info_card = self.make_card(self.left_frame)
        self.info_card.pack(fill="x")
        self.status_label = tk.Label(
            self.info_card,
            text="0 archivos cargados",
            font=("Segoe UI", 9, "bold"),
            bg=self.bg_card,
            fg=self.fg_title,
            anchor="w",
        )
        self.status_label.pack(fill="x", padx=10, pady=(10, 2))
        self.summary_label = tk.Label(
            self.info_card,
            text="Total archivos: 0 | Tamano total: 0 B",
            font=("Segoe UI", 9),
            bg=self.bg_card,
            fg=self.fg_muted,
            anchor="w",
        )
        self.summary_label.pack(fill="x", padx=10, pady=(0, 4))
        self.progress_label = tk.Label(
            self.info_card,
            text="",
            font=("Segoe UI", 9),
            bg=self.bg_card,
            fg=self.fg_muted,
            anchor="w",
        )
        self.progress_label.pack(fill="x", padx=10, pady=(0, 4))
        self.progress = ttk.Progressbar(
            self.info_card,
            style="Custom.Horizontal.TProgressbar",
            orient="horizontal",
            mode="determinate",
        )
        self.progress.pack(fill="x", padx=10, pady=(0, 10))

        preview_header = tk.Frame(self.center_frame, bg=self.bg_main)
        preview_header.pack(fill="x", pady=(0, 8))
        tk.Label(
            preview_header,
            text="Vista previa tabular",
            font=("Segoe UI", 12, "bold"),
            bg=self.bg_main,
            fg=self.fg_title,
        ).pack(side="left")

        self.sheet_selector = ttk.Combobox(
            preview_header,
            textvariable=self.preview_sheet_var,
            values=[],
            state="disabled",
            width=30,
            style="App.TCombobox",
        )
        self.sheet_selector.pack(side="right")
        self.sheet_selector.bind("<<ComboboxSelected>>", self.on_sheet_change)

        self.preview_info_label = tk.Label(
            self.center_frame,
            text="Selecciona un archivo para ver hojas, columnas y filas.",
            font=("Segoe UI", 9),
            bg=self.bg_main,
            fg=self.fg_muted,
            justify="left",
            anchor="w",
        )
        self.preview_info_label.pack(fill="x", pady=(0, 8))

        self.preview_card = self.make_card(self.center_frame)
        self.preview_card.pack(fill="both", expand=True)
        self.preview_card.pack_propagate(False)
        self.preview_tree_frame = tk.Frame(self.preview_card, bg=self.bg_card)
        self.preview_tree_frame.pack(fill="both", expand=True, padx=10, pady=10)

        self.preview_tree = ttk.Treeview(self.preview_tree_frame, style="Preview.Treeview", show="headings")
        self.preview_tree.pack(side="left", fill="both", expand=True)
        preview_y = self.create_scrollbar(self.preview_tree_frame, "vertical", self.preview_tree.yview)
        preview_y.pack(side="right", fill="y")
        preview_x = self.create_scrollbar(self.preview_card, "horizontal", self.preview_tree.xview)
        preview_x.pack(side="bottom", fill="x", padx=10, pady=(0, 10))
        self.preview_tree.configure(yscrollcommand=preview_y.set, xscrollcommand=preview_x.set)

        file_tools = self.make_card(self.right_scrollable)
        file_tools.pack(fill="x", pady=(0, 10))
        tk.Label(file_tools, text="Gestion de archivos", font=("Segoe UI", 10, "bold"), bg=self.bg_card, fg=self.fg_title).pack(
            fill="x", padx=10, pady=(10, 8)
        )
        self.create_button(file_tools, "Abrir seleccionado", self.open_current_selection, self.accent).pack(fill="x", padx=10, pady=4)
        self.create_button(file_tools, "Quitar seleccion", self.remove_selected, self.warning).pack(fill="x", padx=10, pady=4)
        self.create_button(file_tools, "Limpiar lista", self.clear_list, self.danger).pack(fill="x", padx=10, pady=(4, 10))

        order_tools = self.make_card(self.right_scrollable)
        order_tools.pack(fill="x", pady=(0, 10))
        tk.Label(order_tools, text="Orden", font=("Segoe UI", 10, "bold"), bg=self.bg_card, fg=self.fg_title).pack(
            fill="x", padx=10, pady=(10, 8)
        )
        self.create_button(order_tools, "Subir", self.move_up, self.accent).pack(fill="x", padx=10, pady=4)
        self.create_button(order_tools, "Bajar", self.move_down, self.accent).pack(fill="x", padx=10, pady=4)
        self.create_button(order_tools, "Ordenar A-Z", self.sort_files, self.accent).pack(fill="x", padx=10, pady=(4, 10))

        sheet_tools = self.make_card(self.right_scrollable)
        sheet_tools.pack(fill="x", pady=(0, 10))
        tk.Label(sheet_tools, text="Herramientas", font=("Segoe UI", 10, "bold"), bg=self.bg_card, fg=self.fg_title).pack(
            fill="x", padx=10, pady=(10, 8)
        )
        self.create_button(sheet_tools, "Unir y guardar", self.merge_files, self.success).pack(fill="x", padx=10, pady=4)
        self.create_button(sheet_tools, "Combinar por nombre", self.combine_by_name, self.secondary).pack(fill="x", padx=10, pady=4)
        self.create_button(sheet_tools, "Separar archivo", self.split_selected_file, self.warning).pack(fill="x", padx=10, pady=4)
        self.create_button(sheet_tools, "Deduplicar hoja", self.deduplicate_current_sheet, self.warning).pack(fill="x", padx=10, pady=4)
        self.create_button(sheet_tools, "Exportar columnas", self.export_selected_columns, self.warning).pack(
            fill="x", padx=10, pady=(4, 10)
        )

        project_tools = self.make_card(self.right_scrollable)
        project_tools.pack(fill="x")
        tk.Label(project_tools, text="Proyecto", font=("Segoe UI", 10, "bold"), bg=self.bg_card, fg=self.fg_title).pack(
            fill="x", padx=10, pady=(10, 8)
        )
        self.create_button(project_tools, "Guardar proyecto", self.save_project, self.accent).pack(fill="x", padx=10, pady=4)
        self.create_button(project_tools, "Cargar proyecto", self.load_project, self.accent).pack(fill="x", padx=10, pady=(4, 10))

        statusbar = tk.Frame(self.root, bg=self.bg_card, height=28, highlightbackground=self.border, highlightthickness=1)
        statusbar.pack(fill="x", side="bottom")
        self.statusbar_label = tk.Label(statusbar, text="Listo", font=("Segoe UI", 9), bg=self.bg_card, fg=self.fg_text, anchor="w")
        self.statusbar_label.pack(side="left", padx=10)
        self.statusbar_info = tk.Label(statusbar, text="0 archivos", font=("Segoe UI", 9), bg=self.bg_card, fg=self.fg_muted, anchor="e")
        self.statusbar_info.pack(side="right", padx=10)
        self.bind_right_panel_mousewheel()
        self.bind_preview_mousewheel()

    def on_right_scrollable_configure(self, event=None):
        self.right_canvas.configure(scrollregion=self.right_canvas.bbox("all"))

    def on_right_canvas_configure(self, event):
        self.right_canvas.itemconfigure(self.right_window, width=event.width)

    def bind_right_panel_mousewheel(self):
        self._bind_mousewheel_recursive(self.right_canvas)
        self._bind_mousewheel_recursive(self.right_scrollable)

    def bind_preview_mousewheel(self):
        self._bind_preview_mousewheel_recursive(self.preview_card)

    def bind_file_list_mousewheel(self):
        self.file_tree.bind("<MouseWheel>", self.on_file_list_mousewheel, add="+")
        self.file_tree.bind("<Button-4>", self.on_file_list_mousewheel, add="+")
        self.file_tree.bind("<Button-5>", self.on_file_list_mousewheel, add="+")

    def _bind_mousewheel_recursive(self, widget):
        widget.bind("<MouseWheel>", self.on_right_mousewheel, add="+")
        widget.bind("<Button-4>", self.on_right_mousewheel, add="+")
        widget.bind("<Button-5>", self.on_right_mousewheel, add="+")
        for child in widget.winfo_children():
            self._bind_mousewheel_recursive(child)

    def _bind_preview_mousewheel_recursive(self, widget):
        widget.bind("<MouseWheel>", self.on_preview_mousewheel, add="+")
        widget.bind("<Button-4>", self.on_preview_mousewheel, add="+")
        widget.bind("<Button-5>", self.on_preview_mousewheel, add="+")
        widget.bind("<Shift-MouseWheel>", self.on_preview_shift_mousewheel, add="+")
        widget.bind("<Shift-Button-4>", self.on_preview_shift_mousewheel, add="+")
        widget.bind("<Shift-Button-5>", self.on_preview_shift_mousewheel, add="+")
        for child in widget.winfo_children():
            self._bind_preview_mousewheel_recursive(child)

    def get_mousewheel_delta(self, event):
        if getattr(event, "num", None) == 4:
            return -1
        if getattr(event, "num", None) == 5:
            return 1
        delta = -int(event.delta / 120) if getattr(event, "delta", 0) else 0
        if delta == 0 and getattr(event, "delta", 0):
            return -1 if event.delta > 0 else 1
        return delta

    def on_right_mousewheel(self, event):
        delta = self.get_mousewheel_delta(event)
        if delta:
            self.right_canvas.yview_scroll(delta, "units")
            return "break"
        return None

    def on_preview_mousewheel(self, event):
        delta = self.get_mousewheel_delta(event)
        if delta:
            self.preview_tree.yview_scroll(delta, "units")
            return "break"
        return None

    def on_preview_shift_mousewheel(self, event):
        delta = self.get_mousewheel_delta(event)
        if delta:
            self.preview_tree.xview_scroll(delta, "units")
            return "break"
        return None

    def on_file_list_mousewheel(self, event):
        delta = self.get_mousewheel_delta(event)
        if delta:
            self.file_tree.yview_scroll(delta, "units")
            return "break"
        return None

    def toggle_theme(self):
        self.current_theme = "dark" if self.current_theme == "light" else "light"
        self.apply_theme_palette()
        self.rebuild_ui()
        self.save_config()

    def rebuild_ui(self):
        selected_files = []
        preview_path = self.current_preview_path
        preview_sheet = self.preview_sheet_var.get()
        progress_text = self.progress_label.cget("text") if hasattr(self, "progress_label") else ""

        if hasattr(self, "file_tree"):
            selected_files = [self.files[index] for index in self.get_selected_indices() if index < len(self.files)]

        self.root.config(menu="")
        for widget in self.root.winfo_children():
            widget.destroy()

        self.configure_styles()
        self.create_menubar()
        self.create_widgets()
        self.refresh_listbox()
        self.update_summary()
        self.progress_label.config(text=progress_text)

        selected_indices = [self.files.index(file_path) for file_path in selected_files if file_path in self.files]
        if selected_indices:
            self.select_file_indices(selected_indices)

        if len(selected_files) == 1 and selected_files[0] in self.files:
            self.show_preview_for_file(selected_files[0])
            workbook = self.load_workbook_data(selected_files[0])
            sheet_names = [table.sheet_name for table in workbook.sheets]
            if preview_sheet in sheet_names:
                self.preview_sheet_var.set(preview_sheet)
                table = self.get_current_preview_table()
                if table:
                    self.populate_preview(table)
        elif preview_path in self.files:
            self.show_preview_for_file(preview_path)

    def set_statusbar_message(self, text):
        self.statusbar_label.config(text=text)

    def set_progress(self, maximum, value, text):
        self.progress["maximum"] = max(maximum, 1)
        self.progress["value"] = value
        self.progress_label.config(text=text)
        self.root.update_idletasks()

    def reset_progress(self, text=""):
        self.progress["maximum"] = 1
        self.progress["value"] = 0
        self.progress_label.config(text=text)

    def is_supported_file(self, path_str):
        return Path(path_str).suffix.lower() in SUPPORTED_EXTENSIONS

    def get_supported_files_from_folder(self, folder_path):
        path_obj = Path(folder_path)
        if not path_obj.exists():
            return []
        return [
            normalize_path(item)
            for item in sorted(path_obj.iterdir(), key=lambda value: value.name.lower())
            if item.is_file() and self.is_supported_file(item)
        ]

    def refresh_listbox(self):
        self.file_tree.delete(*self.file_tree.get_children())
        for index, file_path in enumerate(self.files):
            suffix = Path(file_path).suffix.upper().replace(".", "")
            tag = "even" if index % 2 == 0 else "odd"
            self.file_tree.insert("", "end", iid=f"file_{index}", values=(suffix, Path(file_path).name), tags=(tag,))
        self.update_summary()
        self.update_file_list_detail()

    def update_summary(self):
        total_files = len(self.files)
        total_size = 0
        for file_path in self.files:
            try:
                total_size += Path(file_path).stat().st_size
            except Exception:
                pass
        self.status_label.config(text=f"{total_files} archivo(s) cargado(s)")
        self.summary_label.config(text=f"Total archivos: {total_files} | Tamano total: {format_file_size(total_size)}")
        self.statusbar_info.config(text=f"{total_files} archivos | {format_file_size(total_size)}")
        if hasattr(self, "list_count_badge"):
            self.list_count_badge.config(text=str(total_files))

    def update_file_list_detail(self):
        if not hasattr(self, "list_detail_label"):
            return
        indices = self.get_selected_indices() if hasattr(self, "file_tree") else []
        if not self.files:
            text = "Todavia no hay archivos cargados."
        elif not indices:
            text = "Selecciona uno o varios archivos. Doble clic para abrir."
        elif len(indices) == 1:
            file_path = self.files[indices[0]]
            text = f"{Path(file_path).name}\n{file_path}"
        else:
            text = f"{len(indices)} archivos seleccionados."
        self.list_detail_label.config(text=text)

    def clear_preview(self):
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree["columns"] = ()
        self.preview_info_label.config(text="Selecciona un archivo para ver hojas, columnas y filas.")
        self.preview_sheet_var.set("")
        self.sheet_selector.configure(values=[], state="disabled")
        self.current_preview_path = None

    def clear_cache(self):
        self.data_cache.clear()

    def add_file_to_list(self, file_path):
        normalized = normalize_path(file_path)
        if normalized not in self.files and self.is_supported_file(normalized):
            self.files.append(normalized)

    def add_folder_to_list(self, folder_path):
        for file_path in self.get_supported_files_from_folder(folder_path):
            self.add_file_to_list(file_path)

    def add_files(self):
        initial_dir = self.config_data.get("last_open_folder", str(Path.home()))
        selected = filedialog.askopenfilenames(
            title="Selecciona CSV y XLSX",
            filetypes=[("Archivos tabulares", "*.csv *.xlsx"), ("CSV", "*.csv"), ("Excel", "*.xlsx")],
            initialdir=initial_dir,
        )
        if not selected:
            return
        for file_path in selected:
            self.add_file_to_list(file_path)
        self.config_data["last_open_folder"] = str(Path(selected[0]).parent)
        self.refresh_listbox()
        self.set_statusbar_message("Archivos agregados")
        if len(self.files) == 1:
            self.select_file_indices([0])
            self.on_listbox_select()

    def add_folder(self):
        initial_dir = self.config_data.get("last_open_folder", str(Path.home()))
        selected = filedialog.askdirectory(title="Selecciona la carpeta", initialdir=initial_dir)
        if not selected:
            return
        self.add_folder_to_list(selected)
        self.config_data["last_open_folder"] = selected
        self.refresh_listbox()
        self.set_statusbar_message("Carpeta agregada")
        if len(self.files) == 1:
            self.select_file_indices([0])
            self.on_listbox_select()

    def on_drop(self, event):
        try:
            dropped_items = self.root.tk.splitlist(event.data)
        except Exception:
            dropped_items = [event.data]
        for item in dropped_items:
            if os.path.isdir(item):
                self.add_folder_to_list(item)
            elif os.path.isfile(item):
                self.add_file_to_list(item)
        if dropped_items:
            self.config_data["last_open_folder"] = str(Path(dropped_items[0]).parent)
        self.refresh_listbox()
        self.set_statusbar_message("Elementos agregados")

    def get_selected_indices(self):
        items = list(self.file_tree.get_children())
        item_to_index = {item_id: index for index, item_id in enumerate(items)}
        return sorted(item_to_index[item_id] for item_id in self.file_tree.selection() if item_id in item_to_index)

    def select_file_indices(self, indices):
        items = list(self.file_tree.get_children())
        selected_items = [items[index] for index in indices if 0 <= index < len(items)]
        self.file_tree.selection_set(selected_items)
        if selected_items:
            self.file_tree.focus(selected_items[0])
            self.file_tree.see(selected_items[0])
        self.update_file_list_detail()

    def get_single_selected_file(self):
        indices = self.get_selected_indices()
        if len(indices) != 1:
            messagebox.showwarning("Atencion", "Selecciona exactamente un archivo.")
            return None
        return self.files[indices[0]]

    def remove_selected(self):
        indices = self.get_selected_indices()
        if not indices:
            messagebox.showwarning("Atencion", "Selecciona al menos un archivo.")
            return
        for index in reversed(indices):
            removed = self.files.pop(index)
            self.data_cache.pop(removed, None)
        self.refresh_listbox()
        self.clear_preview()
        self.set_statusbar_message("Archivos removidos")

    def clear_list(self):
        if self.files and not messagebox.askyesno("Confirmar", "Quieres limpiar la lista completa?"):
            return
        self.files.clear()
        self.clear_cache()
        self.refresh_listbox()
        self.clear_preview()
        self.reset_progress("")
        self.set_statusbar_message("Lista limpia")

    def move_up(self):
        indices = self.get_selected_indices()
        if not indices or indices[0] == 0:
            return
        for index in indices:
            self.files[index - 1], self.files[index] = self.files[index], self.files[index - 1]
        self.refresh_listbox()
        self.select_file_indices([item - 1 for item in indices])

    def move_down(self):
        indices = self.get_selected_indices()
        if not indices or indices[-1] >= len(self.files) - 1:
            return
        for index in reversed(indices):
            self.files[index + 1], self.files[index] = self.files[index], self.files[index + 1]
        self.refresh_listbox()
        self.select_file_indices([item + 1 for item in indices])

    def sort_files(self):
        self.files.sort(key=lambda path: Path(path).name.lower())
        self.refresh_listbox()
        self.set_statusbar_message("Archivos ordenados")

    def open_current_selection(self):
        file_path = self.get_single_selected_file()
        if not file_path:
            return
        open_path_in_os(file_path)

    def load_workbook_data(self, file_path):
        normalized = normalize_path(file_path)
        if normalized not in self.data_cache:
            self.data_cache[normalized] = read_workbook(Path(normalized))
        return self.data_cache[normalized]

    def get_current_preview_table(self):
        if not self.current_preview_path:
            return None
        workbook = self.load_workbook_data(self.current_preview_path)
        sheet_name = self.preview_sheet_var.get()
        for table in workbook.sheets:
            if table.sheet_name == sheet_name:
                return table
        return workbook.sheets[0] if workbook.sheets else None

    def on_listbox_select(self, event=None):
        indices = self.get_selected_indices()
        if len(indices) != 1:
            self.update_file_list_detail()
            self.clear_preview()
            return
        file_path = self.files[indices[0]]
        self.update_file_list_detail()
        self.show_preview_for_file(file_path)

    def on_sheet_change(self, event=None):
        table = self.get_current_preview_table()
        if table:
            self.populate_preview(table)

    def show_preview_for_file(self, file_path):
        try:
            workbook = self.load_workbook_data(file_path)
        except Exception as exc:
            self.clear_preview()
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n{exc}")
            return

        self.current_preview_path = file_path
        sheet_names = [table.sheet_name for table in workbook.sheets]
        if sheet_names:
            self.sheet_selector.configure(values=sheet_names, state="readonly")
            current = self.preview_sheet_var.get()
            if current not in sheet_names:
                self.preview_sheet_var.set(sheet_names[0])
        else:
            self.sheet_selector.configure(values=[], state="disabled")
            self.preview_sheet_var.set("")

        table = self.get_current_preview_table()
        if table:
            self.populate_preview(table)
        else:
            self.clear_preview()
            self.preview_info_label.config(text="El archivo no contiene hojas con datos utilizables.")

    def populate_preview(self, table):
        self.preview_tree.delete(*self.preview_tree.get_children())
        headers = table.headers
        self.preview_tree["columns"] = headers
        self.preview_tree["show"] = "headings"
        for header in headers:
            width = max(100, min(160, len(header) * 10))
            self.preview_tree.heading(header, text=header)
            self.preview_tree.column(header, width=width, minwidth=90, stretch=False, anchor="w")

        for row in table.rows[:PREVIEW_LIMIT]:
            values = [row.get(header, "") for header in headers]
            self.preview_tree.insert("", "end", values=values)

        preview_note = ""
        if table.row_count > PREVIEW_LIMIT:
            preview_note = f" | Vista limitada a {PREVIEW_LIMIT} filas"

        workbook = self.load_workbook_data(table.source_path)
        warning_note = ""
        if workbook.warnings:
            warning_note = f" | Avisos: {len(workbook.warnings)}"

        self.preview_info_label.config(
            text=(
                f"Archivo: {Path(table.source_path).name} | Hoja: {table.sheet_name} | "
                f"Columnas: {table.column_count} | Filas: {table.row_count} | "
                f"Hojas en archivo: {workbook.sheet_count}{preview_note}{warning_note}"
            )
        )
        self.set_statusbar_message(f"Vista previa: {Path(table.source_path).name} / {table.sheet_name}")

    def collect_all_tables(self):
        tables = []
        total_files = len(self.files)
        for index, file_path in enumerate(self.files, start=1):
            self.set_progress(total_files, index - 1, f"Leyendo {index} de {total_files}: {Path(file_path).name}")
            workbook = self.load_workbook_data(file_path)
            tables.extend([table for table in workbook.sheets if table.headers])
            self.set_progress(total_files, index, f"Leyendo {index} de {total_files}: {Path(file_path).name}")
        return tables

    def ask_output_path(self, title, initial_name):
        initial_dir = self.config_data.get("last_save_folder", str(Path.home()))
        default_extension = self.output_format_var.get()
        save_path = filedialog.asksaveasfilename(
            title=title,
            defaultextension=default_extension,
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
            initialdir=initial_dir,
            initialfile=f"{sanitize_filename(initial_name)}{default_extension}",
        )
        if save_path:
            self.config_data["last_save_folder"] = str(Path(save_path).parent)
        return save_path

    def merge_files(self):
        if not self.files:
            messagebox.showwarning("Atencion", "Agrega al menos un archivo.")
            return
        output_name = sanitize_filename(self.output_name_var.get().strip() or "SHEETS_UNIDAS")
        save_path = self.ask_output_path("Guardar archivo unido", output_name)
        if not save_path:
            return

        try:
            tables = self.collect_all_tables()
            headers, rows = merge_tables(
                tables,
                include_source_columns=self.include_source_var.get(),
                normalize_headers=self.normalize_headers_var.get(),
                common_columns_only=self.common_columns_var.get(),
                dedupe_merged_rows=self.dedupe_var.get(),
            )
            if not headers:
                messagebox.showwarning("Atencion", "No se encontraron datos para unir.")
                return

            self.set_progress(1, 0, "Escribiendo archivo final...")
            write_tabular_output(Path(save_path), headers, rows, sheet_name="Master")
            self.set_progress(1, 1, "Proceso completado.")
            self.save_config()
            self.set_statusbar_message("Merge completado")
            messagebox.showinfo("Exito", f"Archivo generado correctamente:\n{save_path}")

            if self.open_result_var.get():
                open_path_in_os(save_path)
            if self.open_folder_var.get():
                open_path_in_os(str(Path(save_path).parent))
        except Exception as exc:
            self.reset_progress("Ocurrio un error durante el merge.")
            messagebox.showerror("Error", f"No se pudieron unir los archivos:\n{exc}")

    def combine_by_name(self):
        if not self.files:
            messagebox.showwarning("Atencion", "Agrega al menos un archivo.")
            return
        output_folder = filedialog.askdirectory(
            title="Selecciona la carpeta de salida",
            initialdir=self.config_data.get("last_save_folder", str(Path.home())),
        )
        if not output_folder:
            return

        groups = {}
        for file_path in self.files:
            groups.setdefault(build_group_key(file_path), []).append(file_path)

        generated = []
        total_groups = len(groups)
        extension = self.output_format_var.get()

        try:
            for index, (group_name, group_files) in enumerate(sorted(groups.items()), start=1):
                self.set_progress(total_groups, index - 1, f"Generando grupo {index} de {total_groups}: {group_name}")
                tables = []
                for file_path in group_files:
                    workbook = self.load_workbook_data(file_path)
                    tables.extend([table for table in workbook.sheets if table.headers])
                headers, rows = merge_tables(
                    tables,
                    include_source_columns=self.include_source_var.get(),
                    normalize_headers=self.normalize_headers_var.get(),
                    common_columns_only=self.common_columns_var.get(),
                    dedupe_merged_rows=self.dedupe_var.get(),
                )
                if not headers:
                    continue
                output_path = Path(output_folder) / f"{sanitize_filename(group_name)}{extension}"
                write_tabular_output(output_path, headers, rows, sheet_name=group_name)
                generated.append(str(output_path))
                self.set_progress(total_groups, index, f"Generando grupo {index} de {total_groups}: {group_name}")

            self.config_data["last_save_folder"] = output_folder
            self.save_config()
            self.set_statusbar_message("Combinacion por nombre completada")
            messagebox.showinfo("Exito", f"Se generaron {len(generated)} archivo(s) en:\n{output_folder}")
            if self.open_folder_var.get():
                open_path_in_os(output_folder)
            elif self.open_result_var.get() and len(generated) == 1:
                open_path_in_os(generated[0])
        except Exception as exc:
            self.reset_progress("Ocurrio un error durante la combinacion.")
            messagebox.showerror("Error", f"No se pudieron generar los grupos:\n{exc}")

    def split_selected_file(self):
        file_path = self.get_single_selected_file()
        if not file_path:
            return

        path_obj = Path(file_path)
        output_folder = filedialog.askdirectory(
            title="Selecciona la carpeta donde guardar los resultados",
            initialdir=self.config_data.get("last_save_folder", str(path_obj.parent)),
        )
        if not output_folder:
            return

        try:
            workbook = self.load_workbook_data(file_path)
            extension = self.output_format_var.get()
            generated = []

            if path_obj.suffix.lower() == ".xlsx":
                total = max(workbook.sheet_count, 1)
                for index, table in enumerate(workbook.sheets, start=1):
                    self.set_progress(total, index - 1, f"Separando hoja {index} de {total}: {table.sheet_name}")
                    output_path = Path(output_folder) / (
                        f"{sanitize_filename(path_obj.stem)}__{sanitize_filename(table.sheet_name)}{extension}"
                    )
                    write_tabular_output(output_path, table.headers, table.rows, sheet_name=table.sheet_name)
                    generated.append(str(output_path))
                    self.set_progress(total, index, f"Separando hoja {index} de {total}: {table.sheet_name}")
            else:
                table = workbook.sheets[0] if workbook.sheets else None
                if not table:
                    messagebox.showwarning("Atencion", "El CSV no contiene datos utilizables.")
                    return
                chunk_size = simpledialog.askinteger(
                    "Separar CSV",
                    "Cuantas filas por archivo quieres generar?",
                    minvalue=1,
                    initialvalue=1000,
                    parent=self.root,
                )
                if not chunk_size:
                    return
                total_parts = max(1, (len(table.rows) + chunk_size - 1) // chunk_size)
                for part_index in range(total_parts):
                    self.set_progress(total_parts, part_index, f"Generando bloque {part_index + 1} de {total_parts}")
                    start = part_index * chunk_size
                    end = start + chunk_size
                    part_rows = table.rows[start:end]
                    output_path = Path(output_folder) / (
                        f"{sanitize_filename(path_obj.stem)}_parte_{part_index + 1}{extension}"
                    )
                    write_tabular_output(output_path, table.headers, part_rows, sheet_name=f"Parte_{part_index + 1}")
                    generated.append(str(output_path))
                    self.set_progress(total_parts, part_index + 1, f"Generando bloque {part_index + 1} de {total_parts}")

            self.config_data["last_save_folder"] = output_folder
            self.save_config()
            self.set_statusbar_message("Separacion completada")
            messagebox.showinfo("Exito", f"Se generaron {len(generated)} archivo(s) en:\n{output_folder}")
            if self.open_folder_var.get():
                open_path_in_os(output_folder)
        except Exception as exc:
            self.reset_progress("Ocurrio un error durante la separacion.")
            messagebox.showerror("Error", f"No se pudo separar el archivo:\n{exc}")

    def deduplicate_current_sheet(self):
        table = self.get_current_preview_table()
        if not table:
            messagebox.showwarning("Atencion", "Selecciona primero una hoja en la vista previa.")
            return

        dialog = MultiSelectDialog(
            self.root,
            "Llaves de deduplicacion",
            "Selecciona las columnas que se usaran como llave para detectar duplicados.",
            table.headers,
            preselected=table.headers,
        )
        keys = dialog.result
        if not keys:
            return

        deduped_rows = dedupe_records(table.rows, keys)
        save_path = self.ask_output_path(
            "Guardar hoja deduplicada",
            f"{Path(table.source_path).stem}_{sanitize_filename(table.sheet_name)}_dedupe",
        )
        if not save_path:
            return

        try:
            write_tabular_output(Path(save_path), table.headers, deduped_rows, sheet_name=table.sheet_name)
            self.set_statusbar_message("Hoja deduplicada")
            messagebox.showinfo(
                "Exito",
                f"Se guardo la hoja deduplicada.\nFilas originales: {len(table.rows)}\nFilas nuevas: {len(deduped_rows)}",
            )
            if self.open_result_var.get():
                open_path_in_os(save_path)
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo guardar la hoja deduplicada:\n{exc}")

    def export_selected_columns(self):
        table = self.get_current_preview_table()
        if not table:
            messagebox.showwarning("Atencion", "Selecciona primero una hoja en la vista previa.")
            return

        dialog = MultiSelectDialog(
            self.root,
            "Exportar columnas",
            "Selecciona las columnas que quieres conservar en el archivo exportado.",
            table.headers,
            preselected=table.headers,
        )
        selected_columns = dialog.result
        if not selected_columns:
            return

        filtered_rows = []
        for row in table.rows:
            filtered_rows.append({column: row.get(column, "") for column in selected_columns})

        save_path = self.ask_output_path(
            "Guardar columnas seleccionadas",
            f"{Path(table.source_path).stem}_{sanitize_filename(table.sheet_name)}_columnas",
        )
        if not save_path:
            return

        try:
            write_tabular_output(Path(save_path), selected_columns, filtered_rows, sheet_name=table.sheet_name)
            self.set_statusbar_message("Columnas exportadas")
            messagebox.showinfo("Exito", f"Archivo exportado correctamente:\n{save_path}")
            if self.open_result_var.get():
                open_path_in_os(save_path)
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo exportar el archivo:\n{exc}")

    def save_project(self):
        if not self.files:
            messagebox.showwarning("Atencion", "No hay archivos cargados para guardar el proyecto.")
            return
        initial_dir = self.config_data.get("last_save_folder", str(Path.home()))
        save_path = filedialog.asksaveasfilename(
            title="Guardar proyecto",
            defaultextension=PROJECT_EXTENSION,
            filetypes=[("Proyecto MergeMasterSheets", f"*{PROJECT_EXTENSION}")],
            initialdir=initial_dir,
            initialfile=f"{sanitize_filename(self.output_name_var.get().strip() or 'proyecto')}{PROJECT_EXTENSION}",
        )
        if not save_path:
            return
        payload = {
            "files": self.files,
            "output_name": self.output_name_var.get(),
            "output_format": self.output_format_var.get(),
            "options": {
                "include_source_columns": self.include_source_var.get(),
                "normalize_headers": self.normalize_headers_var.get(),
                "common_columns_only": self.common_columns_var.get(),
                "dedupe_rows": self.dedupe_var.get(),
                "open_result_after_save": self.open_result_var.get(),
                "open_folder_after_save": self.open_folder_var.get(),
            },
        }
        try:
            with open(save_path, "w", encoding="utf-8") as handle:
                json.dump(payload, handle, indent=4, ensure_ascii=False)
            self.config_data["last_save_folder"] = str(Path(save_path).parent)
            self.save_config()
            self.set_statusbar_message("Proyecto guardado")
            messagebox.showinfo("Exito", f"Proyecto guardado en:\n{save_path}")
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo guardar el proyecto:\n{exc}")

    def load_project(self):
        open_path = filedialog.askopenfilename(
            title="Cargar proyecto",
            filetypes=[("Proyecto MergeMasterSheets", f"*{PROJECT_EXTENSION}")],
            initialdir=self.config_data.get("last_open_folder", str(Path.home())),
        )
        if not open_path:
            return
        try:
            with open(open_path, "r", encoding="utf-8") as handle:
                payload = json.load(handle)
            self.files.clear()
            self.clear_cache()
            missing = []
            for file_path in payload.get("files", []):
                if Path(file_path).exists() and self.is_supported_file(file_path):
                    self.files.append(normalize_path(file_path))
                else:
                    missing.append(file_path)

            self.output_name_var.set(payload.get("output_name", "SHEETS_UNIDAS"))
            self.output_format_var.set(payload.get("output_format", ".xlsx"))

            options = payload.get("options", {})
            self.include_source_var.set(options.get("include_source_columns", True))
            self.normalize_headers_var.set(options.get("normalize_headers", False))
            self.common_columns_var.set(options.get("common_columns_only", False))
            self.dedupe_var.set(options.get("dedupe_rows", False))
            self.open_result_var.set(options.get("open_result_after_save", True))
            self.open_folder_var.set(options.get("open_folder_after_save", False))

            self.config_data["last_open_folder"] = str(Path(open_path).parent)
            self.refresh_listbox()
            self.clear_preview()
            self.set_statusbar_message("Proyecto cargado")
            if missing:
                messagebox.showwarning(
                    "Proyecto cargado parcialmente",
                    "Algunos archivos no se encontraron:\n\n" + "\n".join(missing[:10]),
                )
            else:
                messagebox.showinfo("Exito", "Proyecto cargado correctamente.")
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo cargar el proyecto:\n{exc}")

    def show_features(self):
        messagebox.showinfo(
            "Resumen de funciones",
            "MergeMasterSheets\n\n"
            "Funciones disponibles:\n"
            "- Agregar CSV y XLSX\n"
            "- Agregar carpetas completas\n"
            "- Vista previa por hoja\n"
            "- Unir archivos por encabezados\n"
            "- Combinar archivos por nombre\n"
            "- Separar XLSX por hoja o CSV por bloques\n"
            "- Deduplicar una hoja actual\n"
            "- Exportar columnas seleccionadas\n"
            "- Guardar y cargar proyectos\n\n"
            "Notas:\n"
            "- XLSX funciona sin pandas.\n"
            "- Si instalas tkinterdnd2, tambien puedes usar arrastrar y soltar.",
        )

    def show_about(self):
        xlsx_engine = "openpyxl" if OPENPYXL_AVAILABLE else "motor XLSX integrado"
        dnd_status = "Disponible" if DND_AVAILABLE else "No instalado"
        messagebox.showinfo(
            "Acerca de MergeMasterSheets",
            f"{APP_NAME}\n\n"
            f"Version: {APP_VERSION}\n\n"
            f"Motor XLSX: {xlsx_engine}\n"
            f"Drag and drop: {dnd_status}\n\n"
            "Aplicacion de escritorio para organizar y transformar hojas tabulares.",
        )

    def on_close(self):
        try:
            self.save_config()
        finally:
            self.root.destroy()


if __name__ == "__main__":
    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    app = MergeMasterSheetsApp(root)
    root.mainloop()
