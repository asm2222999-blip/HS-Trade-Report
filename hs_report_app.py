import os
import re
import math
import threading
import queue
import traceback
import unicodedata
from pathlib import Path
from collections import defaultdict
from datetime import datetime
from numbers import Number

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook, Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule


APP_NAME = "HS Trade Report 2.0"
MAX_HEADER_ROWS = 300

ALIASES = {
    "hs": [
        "HSCODE", "HS Code", "H.S. Code",
        "HS_Code", "Tariff Code", "Commodity Code",
        "Harmonized System Code", "HS Number",
        "Customs HS Code", "HS Code Number"
    ],
    "description": [
        "HSCODE Name", "HS Code Name",
        "HS Code Description", "HS Description",
        "Commodity Description", "Tariff Description",
        "Clients Goods Description",
        "Client Goods Description", "Goods Description"
    ],
    "importer": [
        "Importer Name", "Importer",
        "Importer Company Name", "Name of Importer",
        "Importer's Name", "Importer Business Name",
        "Importer Legal Name", "Importing Company"
    ],
    "exporter": [
        "Exporter Name", "Exporter",
        "Exporter Company Name", "Name of Exporter",
        "Exporter's Name", "Exporter Business Name",
        "Exporter Legal Name", "Exporting Company"
    ],
    "quantity": [
        "Stat Quantity", "Statistical Quantity",
        "Stat Qty", "Stat. Qty", "Statistical Qty",
        "Stat QTY", "Quantity", "Qty",
        "Statistical QTY", "Item Quantity"
    ],
    "supplement": [
        "Supplementry Quantity",
        "Supplementary Quantity",
        "Supplemental Quantity",
        "Supplementary Qty", "Supplementry Qty",
        "Supplement Qty", "Second Quantity"
    ],
    "weight": [
        "Weight", "Weight KG", "Weight KGS",
        "Net Weight", "Net Weight KG",
        "Net Weight KGS", "Weight in KG",
        "Item Weight", "Total Weight"
    ],
    "cif": [
        "CIF Value", "CIF", "CIF Amount",
        "CIF Value AED", "CIF Amount AED",
        "CIF in AED", "CIF AED",
        "Total CIF Value", "Item CIF Value",
        "CIF Value in AED"
    ]
}

LABELS = {
    "hs": "HS Code *",
    "description": "HS Description",
    "importer": "Importer Name *",
    "exporter": "Exporter Name *",
    "quantity": "Stat Quantity",
    "supplement": "Supplementary Quantity",
    "weight": "Weight",
    "cif": "CIF Value"
}

MEASURES = {
    "Stat Quantity": "quantity",
    "Supplementary Quantity": "supplement",
    "Weight": "weight"
}

NONE = "(Not selected)"


def text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize(value):
    value = unicodedata.normalize("NFKC", text(value))
    return "".join(
        char for char in value.casefold()
        if char.isalnum()
    )


def company_key(value):
    return unicodedata.normalize(
        "NFKC", text(value)
    ).casefold()


def get_value(row, index):
    if index is None or index >= len(row):
        return None
    return row[index]


def hs_text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return text(value)


def parse_number(value):
    if value is None:
        return None

    if isinstance(value, bool):
        return None

    if isinstance(value, Number):
        result = float(value)
        return result if math.isfinite(result) else None

    s = text(value)
    if not s or s in ("-", "—", "N/A", "NA"):
        return None

    s = s.replace(" ", "").replace("\u00a0", "")
    s = s.replace("−", "-")
    negative = s.startswith("(") and s.endswith(")")

    if negative:
        s = s[1:-1]

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+", s):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")

    try:
        result = float(s)
        if not math.isfinite(result):
            return None
        return -result if negative else result
    except (ValueError, OverflowError):
        return None


def safe_string(value):
    s = text(value)
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return s[:32767]


def write_text(cell, value):
    cell.value = safe_string(value)
    cell.data_type = "s"


def detect_columns(row):
    found = {}
    headers = {}

    for i, value in enumerate(row):
        key = normalize(value)
        if key:
            headers.setdefault(key, []).append(i)

    for field, variants in ALIASES.items():
        for variant in variants:
            matches = headers.get(normalize(variant), [])
            if len(matches) == 1:
                found[field] = matches[0]
                break
            if len(matches) > 1:
                break

    return found


def inspect_workbook(path):
    wb = load_workbook(
        path, read_only=True, data_only=True
    )

    results = []

    try:
        for ws in wb.worksheets:
            # Ignore incorrect Excel worksheet dimensions.
            ws.reset_dimensions()

            best = None
            fallback = None

            for n, row in enumerate(
                ws.iter_rows(
                    max_row=MAX_HEADER_ROWS,
                    values_only=True
                ), 1
            ):
                populated = sum(
                    1 for v in row if text(v)
                )

                if not populated:
                    continue

                if fallback is None or populated > fallback[0]:
                    fallback = (populated, n, tuple(row))

                mapping = detect_columns(row)

                score = sum(
                    12 if k in ("hs", "importer", "exporter")
                    else 4
                    for k in mapping
                )

                if score and (
                    best is None or score > best["score"]
                ):
                    best = {
                        "sheet": ws.title,
                        "row": n,
                        "headers": tuple(row),
                        "mapping": mapping,
                        "score": score
                    }

            if best is None:
                if fallback:
                    _, n, headers = fallback
                else:
                    n, headers = 1, ()

                best = {
                    "sheet": ws.title,
                    "row": n,
                    "headers": headers,
                    "mapping": detect_columns(headers),
                    "score": 0
                }

            results.append(best)
    finally:
        wb.close()

    if not results:
        raise ValueError("No worksheets found.")

    return sorted(
        results, key=lambda x: x["score"], reverse=True
    )


def read_header(path, sheet, number):
    wb = load_workbook(
        path, read_only=True, data_only=True
    )
    try:
        ws = wb[sheet]
        ws.reset_dimensions()

        row = next(
            ws.iter_rows(
                min_row=number,
                max_row=number,
                values_only=True
            ), ()
        )

        if not any(text(v) for v in row):
            raise ValueError("The selected header row is empty.")

        return {
            "sheet": sheet,
            "row": number,
            "headers": tuple(row),
            "mapping": detect_columns(row),
            "score": 0
        }
    finally:
        wb.close()


def collect_companies(path, sheet, header, mapping):
    wb = load_workbook(
        path, read_only=True, data_only=True
    )
    companies = {}

    try:
        ws = wb[sheet]
        ws.reset_dimensions()

        for row in ws.iter_rows(
            min_row=header + 1,
            values_only=True
        ):
            for field in ("importer", "exporter"):
                name = text(get_value(row, mapping[field]))
                if name:
                    companies.setdefault(company_key(name), name)
    finally:
        wb.close()

    if not companies:
        raise ValueError(
            "No company names found. Check the column mapping."
        )

    return sorted(companies.values(), key=str.casefold)


def empty_record():
    return {
        "description": "",
        "in_qty": 0.0,
        "out_qty": 0.0,
        "in_cif": 0.0,
        "out_cif": 0.0,
        "in_missing": 0,
        "out_missing": 0,
        "in_cif_missing": 0,
        "out_cif_missing": 0
    }


def calculate(path, sheet, header, mapping, company, measure):
    wb = load_workbook(
        path, read_only=True, data_only=True
    )
    data = defaultdict(empty_record)

    stats = {
        "Rows scanned": 0,
        "Matched transactions": 0,
        "Import rows": 0,
        "Export rows": 0,
        "Both importer and exporter": 0,
        "Matched rows without HS Code": 0,
        "Missing or invalid quantity": 0,
        "Missing or invalid CIF": 0
    }

    target = company_key(company)
    cif_enabled = mapping.get("cif") is not None

    try:
        ws = wb[sheet]
        ws.reset_dimensions()

        for row in ws.iter_rows(
            min_row=header + 1,
            values_only=True
        ):
            if not any(v is not None for v in row):
                continue

            stats["Rows scanned"] += 1

            importer = company_key(
                get_value(row, mapping["importer"])
            )
            exporter = company_key(
                get_value(row, mapping["exporter"])
            )

            is_import = importer == target
            is_export = exporter == target

            if not is_import and not is_export:
                continue

            stats["Matched transactions"] += 1

            if is_import and is_export:
                stats["Both importer and exporter"] += 1

            code = hs_text(get_value(row, mapping["hs"]))

            if not code:
                stats["Matched rows without HS Code"] += 1
                continue

            desc = text(
                get_value(row, mapping.get("description"))
            )
            qty = parse_number(
                get_value(row, mapping[measure])
            )
            cif = (
                parse_number(get_value(row, mapping["cif"]))
                if cif_enabled else None
            )

            if qty is None:
                stats["Missing or invalid quantity"] += 1

            if cif_enabled and cif is None:
                stats["Missing or invalid CIF"] += 1

            record = data[code]

            if desc and not record["description"]:
                record["description"] = desc

            for active, prefix, label in (
                (is_import, "in", "Import rows"),
                (is_export, "out", "Export rows")
            ):
                if not active:
                    continue

                stats[label] += 1

                if qty is None:
                    record[prefix + "_missing"] += 1
                else:
                    record[prefix + "_qty"] += qty

                if cif_enabled:
                    if cif is None:
                        record[prefix + "_cif_missing"] += 1
                    else:
                        record[prefix + "_cif"] += cif
    finally:
        wb.close()

    if not data:
        raise ValueError(
            "No matching HS Code transactions found.\n"
            "Check the company and selected columns."
        )

    return dict(data), stats


def save_report(
    output, source, sheet, header, mapping,
    company, measure_name, data, stats
):
    wb = Workbook()
    ws = wb.active
    ws.title = "HS Trade Report"

    navy = "17365D"
    blue = "1F4E78"
    light_blue = "DDEBF7"
    white = "FFFFFF"
    green = "C6EFCE"
    red = "FFC7CE"
    yellow = "FFF2CC"

    cif_enabled = mapping.get("cif") is not None

    column_names = [
        "HS Code", "HS Code Description",
        "Import", "Export", "Balance"
    ]

    if cif_enabled:
        column_names.extend([
            "Import CIF", "Export CIF", "CIF Difference"
        ])

    last_col = len(column_names)
    last_letter = get_column_letter(last_col)

    ws.merge_cells(f"A1:{last_letter}1")
    ws["A1"] = "HS TRADE REPORT"
    ws["A1"].font = Font(
        name="Calibri", size=18, bold=True, color=white
    )
    ws["A1"].fill = PatternFill("solid", fgColor=navy)
    ws["A1"].alignment = Alignment(
        horizontal="center", vertical="center"
    )
    ws.row_dimensions[1].height = 36

    ws.merge_cells(f"A2:{last_letter}2")
    write_text(ws["A2"], "Company: " + company)
    ws["A2"].font = Font(
        size=13, bold=True, color=navy
    )
    ws.row_dimensions[2].height = 24

    ws.merge_cells(f"A3:{last_letter}3")
    write_text(
        ws["A3"],
        "Measure: " + measure_name +
        "    |    Generated: " +
        datetime.now().strftime("%d/%m/%Y %H:%M")
    )
    ws["A3"].font = Font(italic=True, color=blue)

    ws.merge_cells(f"A4:{last_letter}4")
    warnings = (
        stats["Missing or invalid quantity"]
        + stats["Missing or invalid CIF"]
        + stats["Matched rows without HS Code"]
    )

    if warnings:
        ws["A4"] = (
            "WARNING: Missing data detected. "
            "Check Processing Info. Yellow cells are incomplete."
        )
        ws["A4"].fill = PatternFill("solid", fgColor=yellow)
        ws["A4"].font = Font(bold=True, color="9C5700")
    else:
        ws["A4"] = (
            "Balance = Import - Export | "
            "Based on selected source transactions"
        )

    for col, title in enumerate(column_names, 1):
        cell = ws.cell(6, col, title)
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=blue)
        cell.alignment = Alignment(
            horizontal="center", vertical="center",
            wrap_text=True
        )

    ws.row_dimensions[6].height = 35

    fmt = '#,##0.00####;[Red](#,##0.00####);0.00'
    thin = Side(style="thin", color="D9E2F3")
    incomplete = set()

    for r, code in enumerate(sorted(data), 7):
        rec = data[code]

        write_text(ws.cell(r, 1), code)
        ws.cell(r, 1).number_format = "@"
        write_text(ws.cell(r, 2), rec["description"])

        values = {
            3: (
                rec["in_qty"]
                if not rec["in_missing"] else None
            ),
            4: (
                rec["out_qty"]
                if not rec["out_missing"] else None
            )
        }

        if values[3] is not None and values[4] is not None:
            values[5] = f"=C{r}-D{r}"
        else:
            values[5] = None

        if cif_enabled:
            values[6] = (
                rec["in_cif"]
                if not rec["in_cif_missing"] else None
            )
            values[7] = (
                rec["out_cif"]
                if not rec["out_cif_missing"] else None
            )
            if values[6] is not None and values[7] is not None:
                values[8] = f"=F{r}-G{r}"
            else:
                values[8] = None

        for col in range(1, last_col + 1):
            cell = ws.cell(r, col)

            if r % 2 == 0:
                cell.fill = PatternFill(
                    "solid", fgColor="EDF4FA"
                )

            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(
                vertical="center",
                horizontal="left" if col <= 2 else "right"
            )

            if col >= 3:
                cell.value = values[col]
                cell.number_format = fmt

                if values[col] is None:
                    cell.fill = PatternFill(
                        "solid", fgColor=yellow
                    )
                    incomplete.add(col)

    last_row = 6 + len(data)
    total_row = last_row + 1

    ws.cell(total_row, 1, "TOTAL")

    for col in range(1, last_col + 1):
        cell = ws.cell(total_row, col)
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.font = Font(bold=True, color=white)

        if col >= 3:
            letter = get_column_letter(col)
            if col in incomplete:
                cell.value = "INCOMPLETE"
            else:
                cell.value = (
                    f"=SUM({letter}7:{letter}{last_row})"
                )
                cell.number_format = fmt

    ws.row_dimensions[total_row].height = 25

    balance_columns = ["E"]
    if cif_enabled:
        balance_columns.append("H")

    for letter in balance_columns:
        area = f"{letter}7:{letter}{last_row}"

        ws.conditional_formatting.add(
            area,
            CellIsRule(
                operator="lessThan", formula=["0"],
                fill=PatternFill("solid", fgColor=red),
                font=Font(bold=True, color="9C0006")
            )
        )
        ws.conditional_formatting.add(
            area,
            CellIsRule(
                operator="greaterThan", formula=["0"],
                fill=PatternFill("solid", fgColor=green),
                font=Font(bold=True, color="006100")
            )
        )

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 48

    for col in range(3, last_col + 1):
        ws.column_dimensions[
            get_column_letter(col)
        ].width = 22

    ws.freeze_panes = "C7"
    ws.auto_filter.ref = f"A6:{last_letter}{last_row}"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.print_title_rows = "1:6"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    info = wb.create_sheet("Processing Info")
    info.column_dimensions["A"].width = 40
    info.column_dimensions["B"].width = 90
    info.sheet_view.showGridLines = False
    info.freeze_panes = "A2"

    info_rows = [
        ("Parameter", "Value"),
        ("Program", APP_NAME),
        ("Source file", Path(source).name),
        ("Worksheet", sheet),
        ("Header row", header),
        ("Company", company),
        ("Selected measure", measure_name),
        ("Unique HS Codes", len(data)),
        ("CIF enabled", "Yes" if cif_enabled else "No"),
        ("Balance calculation", "Import minus Export"),
        (
            "Company matching",
            "Exact name; ignores case and extra spaces"
        ),
        (
            "Transaction filter",
            "All matching rows, regardless of status or regime"
        ),
        (
            "Quantity units",
            "Source units are not converted or validated"
        ),
        (
            "CIF currency",
            "Source currency; no currency conversion"
        ),
        (
            "Incomplete values",
            "Yellow cells are blank because source values are missing"
        ),
        (
            "Number format",
            "Text such as 1,234 is interpreted as 1234"
        ),
        (
            "Both roles",
            "A row matching both roles contributes to both sides"
        ),
        ("Generated", datetime.now().strftime("%d/%m/%Y %H:%M"))
    ]

    info_rows.extend(stats.items())
    info_rows.append(("Column mapping", "Excel column"))

    for key, label in LABELS.items():
        index = mapping.get(key)
        info_rows.append((
            label.replace(" *", ""),
            get_column_letter(index + 1)
            if index is not None else "Not selected"
        ))

    for n, (key, value) in enumerate(info_rows, 1):
        write_text(info.cell(n, 1), key)

        if isinstance(value, (int, float)):
            info.cell(n, 2, value)
        else:
            write_text(info.cell(n, 2), value)

        for col in (1, 2):
            cell = info.cell(n, col)
            cell.alignment = Alignment(
                vertical="center", wrap_text=True
            )

            if n == 1 or key == "Column mapping":
                cell.fill = PatternFill("solid", fgColor=navy)
                cell.font = Font(bold=True, color=white)
            elif n % 2 == 0:
                cell.fill = PatternFill(
                    "solid", fgColor=light_blue
                )

        info.row_dimensions[n].height = 30

    try:
        wb.save(output)
    finally:
        wb.close()


class Application:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("900x810")
        self.root.minsize(720, 600)
        self.root.configure(bg="#EDF2F7")

        self.path = None
        self.results = []
        self.current = None
        self.companies = []
        self.column_choices = {}
        self.busy = False
        self.events = queue.Queue()
        self.controls = []

        self.file_var = tk.StringVar(value="No file selected")
        self.sheet_var = tk.StringVar()
        self.header_var = tk.StringVar(value="1")
        self.company_var = tk.StringVar()
        self.measure_var = tk.StringVar(value="Stat Quantity")
        self.status_var = tk.StringVar(
            value="Ready. Select an Excel report."
        )

        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("TButton", padding=7)
        style.configure(
            "Accent.TButton",
            background="#176B4D", foreground="white",
            font=("Segoe UI", 11, "bold"), padding=10
        )
        style.map(
            "Accent.TButton",
            background=[("active", "#12553D")]
        )

        top = tk.Frame(root, bg="#17365D")
        top.pack(fill="x")

        tk.Label(
            top, text="HS TRADE REPORT 2.0",
            font=("Segoe UI", 19, "bold"),
            bg="#17365D", fg="white", pady=12
        ).pack()

        tk.Label(
            top,
            text="Universal Excel Import  |  Company Trade Analysis",
            font=("Segoe UI", 10),
            bg="#17365D", fg="#DDEBF7", pady=5
        ).pack()

        bottom = ttk.Frame(root, padding=10)
        bottom.pack(side="bottom", fill="x")

        self.progress = ttk.Progressbar(
            bottom, mode="indeterminate"
        )
        self.progress.pack(fill="x")

        ttk.Label(
            bottom, textvariable=self.status_var,
            wraplength=820
        ).pack(anchor="w", pady=4)

        area = ttk.Frame(root)
        area.pack(fill="both", expand=True)

        canvas = tk.Canvas(
            area, bg="#EDF2F7", highlightthickness=0
        )
        scroll = ttk.Scrollbar(
            area, orient="vertical", command=canvas.yview
        )
        canvas.configure(yscrollcommand=scroll.set)

        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        main = ttk.Frame(canvas, padding=14)
        window = canvas.create_window(
            (0, 0), window=main, anchor="nw"
        )

        main.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )
        canvas.bind(
            "<Configure>",
            lambda e: canvas.itemconfigure(
                window, width=e.width
            )
        )

        source = ttk.LabelFrame(
            main, text="1. Source Excel File", padding=10
        )
        source.pack(fill="x", pady=5)
        source.columnconfigure(1, weight=1)

        self.button(
            source, "Browse Excel File", self.browse
        ).grid(row=0, column=0, padx=5, pady=4)

        ttk.Label(
            source, textvariable=self.file_var,
            wraplength=580
        ).grid(row=0, column=1, columnspan=3, sticky="w")

        ttk.Label(source, text="Worksheet:").grid(
            row=1, column=0, sticky="w", padx=5
        )
        self.sheet_box = ttk.Combobox(
            source, textvariable=self.sheet_var,
            state="readonly"
        )
        self.sheet_box.grid(
            row=1, column=1, sticky="ew", pady=5
        )
        self.track(self.sheet_box, "readonly")
        self.sheet_box.bind(
            "<<ComboboxSelected>>", self.change_sheet
        )

        ttk.Label(source, text="Header row:").grid(
            row=1, column=2, padx=8
        )

        header_entry = ttk.Entry(
            source, textvariable=self.header_var, width=8
        )
        header_entry.grid(row=1, column=3, padx=3)
        self.track(header_entry)

        self.button(
            source, "Read Header Row", self.reload_header
        ).grid(row=2, column=0, padx=5, pady=4)

        fields = ttk.LabelFrame(
            main, text="2. Column Mapping", padding=10
        )
        fields.pack(fill="x", pady=5)
        fields.columnconfigure(1, weight=1)

        self.mapping_vars = {}
        self.mapping_boxes = {}

        for n, (key, label) in enumerate(LABELS.items()):
            ttk.Label(fields, text=label).grid(
                row=n, column=0, sticky="w",
                padx=5, pady=3
            )

            var = tk.StringVar(value=NONE)
            box = ttk.Combobox(
                fields, textvariable=var, state="readonly"
            )
            box.grid(
                row=n, column=1, sticky="ew",
                padx=5, pady=3
            )

            self.track(box, "readonly")
            self.mapping_vars[key] = var
            self.mapping_boxes[key] = box

            if key in ("importer", "exporter"):
                box.bind(
                    "<<ComboboxSelected>>",
                    lambda e: self.clear_companies()
                )

        ttk.Label(
            fields,
            text="* Required. Review automatic matches before generating.",
            foreground="#805000"
        ).grid(
            row=len(LABELS), column=0,
            columnspan=2, sticky="w", pady=5
        )

        options = ttk.LabelFrame(
            main, text="3. Company and Measurement", padding=10
        )
        options.pack(fill="x", pady=5)
        options.columnconfigure(1, weight=1)

        self.button(
            options, "Load Companies", self.load_companies
        ).grid(row=0, column=0, padx=5, pady=5)

        self.company_box = ttk.Combobox(
            options, textvariable=self.company_var
        )
        self.company_box.grid(
            row=0, column=1, sticky="ew", padx=5
        )
        self.track(self.company_box)

        self.company_box.bind(
            "<KeyRelease>", self.filter_companies
        )

        ttk.Label(
            options, text="Measurement:"
        ).grid(row=1, column=0, sticky="w", padx=5)

        measure_box = ttk.Combobox(
            options, textvariable=self.measure_var,
            values=list(MEASURES),
            state="readonly"
        )
        measure_box.grid(
            row=1, column=1, sticky="ew", padx=5, pady=5
        )
        self.track(measure_box, "readonly")

        self.button(
            main, "GENERATE EXCEL REPORT",
            self.generate, style="Accent.TButton"
        ).pack(fill="x", pady=12)

        self.root.after(100, self.poll)

    def track(self, widget, state="normal"):
        self.controls.append((widget, state))

    def button(self, parent, title, command, **kwargs):
        widget = ttk.Button(
            parent, text=title, command=command, **kwargs
        )
        self.track(widget)
        return widget

    def set_busy(self, active):
        self.busy = active
        for widget, state in self.controls:
            widget.configure(
                state="disabled" if active else state
            )

        if active:
            self.progress.start(12)
        else:
            self.progress.stop()

    def run_task(self, status, task, callback):
        if self.busy:
            return

        self.status_var.set(status)
        self.set_busy(True)

        def worker():
            try:
                result = task()
                self.events.put((True, result, callback))
            except Exception as error:
                self.events.put((
                    False,
                    (str(error), traceback.format_exc()),
                    None
                ))

        threading.Thread(
            target=worker, daemon=True
        ).start()

    def poll(self):
        try:
            while True:
                success, result, callback = self.events.get_nowait()
                self.set_busy(False)

                if success:
                    try:
                        callback(result)
                    except Exception as error:
                        self.status_var.set("Error.")
                        messagebox.showerror(
                            APP_NAME, str(error)
                        )
                else:
                    msg, details = result
                    self.status_var.set("Operation failed.")
                    messagebox.showerror(
                        APP_NAME,
                        msg or details
                    )
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self.poll)

    def browse(self):
        path = filedialog.askopenfilename(
            title="Select Excel Report",
            filetypes=[
                ("Excel Workbooks", "*.xlsx *.xlsm"),
                ("Excel XLSX", "*.xlsx"),
                ("Excel XLSM", "*.xlsm")
            ]
        )
        if not path:
            return

        def loaded(results):
            self.path = path
            self.results = results
            self.file_var.set(Path(path).name)
            self.sheet_box["values"] = [
                x["sheet"] for x in results
            ]
            self.apply_header(results[0])

        self.run_task(
            "Scanning worksheets and detecting columns...",
            lambda: inspect_workbook(path), loaded
        )

    def change_sheet(self, event=None):
        for info in self.results:
            if info["sheet"] == self.sheet_var.get():
                self.apply_header(info)
                break

    def clear_companies(self):
        self.companies = []
        self.company_var.set("")
        self.company_box["values"] = ()

    def apply_header(self, info):
        self.current = info
        self.sheet_var.set(info["sheet"])
        self.header_var.set(str(info["row"]))
        self.clear_companies()

        self.column_choices = {}

        for i, value in enumerate(info["headers"]):
            name = text(value)
            letter = get_column_letter(i + 1)
            display = f"{letter} | {name or '(Unnamed column)'}"
            self.column_choices[display] = i

        choices = [NONE] + list(self.column_choices)

        reverse = {
            index: display
            for display, index in self.column_choices.items()
        }

        for key, box in self.mapping_boxes.items():
            box["values"] = choices
            index = info["mapping"].get(key)
            self.mapping_vars[key].set(
                reverse.get(index, NONE)
            )

        for display, field in MEASURES.items():
            if field in info["mapping"]:
                self.measure_var.set(display)
                break

        count = sum(
            1 for value in info["headers"] if text(value)
        )

        self.status_var.set(
            f"Detected {count} columns. "
            f"Matched {len(info['mapping'])} report fields. "
            "Review mapping, then click Load Companies."
        )

    def reload_header(self):
        if not self.path:
            messagebox.showwarning(
                APP_NAME, "Select an Excel file first."
            )
            return

        try:
            n = int(self.header_var.get())
            if not 1 <= n <= 1048576:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                APP_NAME, "Enter a valid header row number."
            )
            return

        path = self.path
        sheet = self.sheet_var.get()

        def loaded(info):
            self.results = [
                info if x["sheet"] == sheet else x
                for x in self.results
            ]
            self.apply_header(info)

        self.run_task(
            "Reading selected header row...",
            lambda: read_header(path, sheet, n), loaded
        )

    def get_mapping(self, require_measure=False):
        if not self.current or not self.path:
            raise ValueError("Select an Excel file first.")

        if self.header_var.get().strip() != str(
            self.current["row"]
        ):
            raise ValueError(
                "Click Read Header Row to apply your changes."
            )

        mapping = {
            key: self.column_choices.get(var.get())
            for key, var in self.mapping_vars.items()
        }

        required = ["hs", "importer", "exporter"]

        if require_measure:
            required.append(
                MEASURES[self.measure_var.get()]
            )

        missing = [
            LABELS[k] for k in required
            if mapping[k] is None
        ]

        if missing:
            raise ValueError(
                "Select the following columns:\n\n"
                + "\n".join(missing)
            )

        used = [
            i for i in mapping.values()
            if i is not None
        ]

        if len(set(used)) != len(used):
            raise ValueError(
                "The same Excel column is selected for "
                "multiple fields. Please review the mapping."
            )

        return mapping

    def load_companies(self):
        try:
            mapping = self.get_mapping()
        except ValueError as error:
            messagebox.showwarning(APP_NAME, str(error))
            return

        path = self.path
        sheet = self.current["sheet"]
        header = self.current["row"]

        def loaded(names):
            self.companies = names
            self.company_box["values"] = names

            self.company_var.set(
                names[0] if len(names) == 1 else ""
            )

            self.status_var.set(
                f"Found {len(names)} companies. "
                "Select a company or type part of its name."
            )

        self.run_task(
            "Reading company names from the full worksheet...",
            lambda: collect_companies(
                path, sheet, header, mapping
            ),
            loaded
        )

    def filter_companies(self, event=None):
        if event and event.keysym in (
            "Up", "Down", "Return", "Escape", "Tab"
        ):
            return

        search = company_key(self.company_var.get())
        self.company_box["values"] = [
            name for name in self.companies
            if search in company_key(name)
        ]

    def generate(self):
        try:
            mapping = self.get_mapping(True)
        except ValueError as error:
            messagebox.showwarning(APP_NAME, str(error))
            return

        company = text(self.company_var.get())

        if not company:
            messagebox.showwarning(
                APP_NAME, "Select a company first."
            )
            return

        if not self.companies:
            messagebox.showwarning(
                APP_NAME, "Click Load Companies first."
            )
            return

        names = {
            company_key(x): x for x in self.companies
        }

        if company_key(company) not in names:
            messagebox.showwarning(
                APP_NAME,
                "Select the exact company name from the list."
            )
            return

        company = names[company_key(company)]

        filename = re.sub(
            r'[<>:"/\\|?*]', "_", company
        )[:70]

        output = filedialog.asksaveasfilename(
            title="Save Excel Report",
            defaultextension=".xlsx",
            initialfile=(
                "HS_Report_" + filename + "_" +
                datetime.now().strftime("%Y%m%d") + ".xlsx"
            ),
            filetypes=[("Excel Workbook", "*.xlsx")]
        )

        if not output:
            return

        source = self.path

        same_file = (
            os.path.normcase(os.path.realpath(output))
            == os.path.normcase(os.path.realpath(source))
        )

        if os.path.exists(output):
            try:
                same_file = same_file or os.path.samefile(
                    output, source
                )
            except OSError:
                pass

        if same_file:
            messagebox.showerror(
                APP_NAME, "Cannot overwrite the original file."
            )
            return

        sheet = self.current["sheet"]
        header = self.current["row"]
        measure_name = self.measure_var.get()
        measure = MEASURES[measure_name]

        def work():
            data, stats = calculate(
                source, sheet, header,
                mapping, company, measure
            )

            save_report(
                output, source, sheet, header,
                mapping, company, measure_name, data, stats
            )

            return len(data), stats

        def finished(result):
            count, stats = result
            self.status_var.set(
                f"Completed. {count} unique HS Codes."
            )

            warning_count = (
                stats["Matched rows without HS Code"]
                + stats["Missing or invalid quantity"]
                + stats["Missing or invalid CIF"]
            )

            message = (
                "Excel report created successfully.\n\n"
                f"Unique HS Codes: {count}\n"
                f"Import rows: {stats['Import rows']}\n"
                f"Export rows: {stats['Export rows']}\n"
                f"Data warnings: {warning_count}\n\n"
                f"Saved to:\n{output}"
            )

            if warning_count:
                message += (
                    "\n\nReview the Processing Info worksheet."
                )

            if hasattr(os, "startfile"):
                if messagebox.askyesno(
                    APP_NAME, message + "\n\nOpen report now?"
                ):
                    try:
                        os.startfile(output)
                    except OSError as error:
                        messagebox.showerror(
                            APP_NAME, str(error)
                        )
            else:
                messagebox.showinfo(APP_NAME, message)

        self.run_task(
            "Calculating balances and creating the Excel report...",
            work, finished
        )


def main():
    root = tk.Tk()
    Application(root)
    root.mainloop()


if __name__ == "__main__":
    main()
