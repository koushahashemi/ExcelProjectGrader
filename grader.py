"""Read saved Excel workbooks without launching Excel or executing formulas."""
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal
import csv
from difflib import SequenceMatcher
from io import BytesIO
import math
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import range_boundaries, get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.styles.numbers import is_date_format

VERSION = "1.9.7"
WORKBOOK_SUFFIXES = {".xlsx", ".xlsm"}
TITLE = "Excel Project Grader"
COURSE = "BSYS-1000 · Individual Project (Excel) · Fall 2026"
SETUP = ("CountryCodes import", "Hide Parameters", "Unique countries", "Adjacent dates")
FORMAT = ("Column widths", "Data types", "Excel Table Creation")
INITIAL_TYPE_COLUMNS = {"Region", "Country", "Item Type", "Sales Channel", "Order Priority",
                        "Order Date", "Order ID", "Ship Date", "Units Sold", "Unit Price", "Unit Cost", "ISO Codes"}
FORMULAS = ("Total Revenue", "Total Cost", "Total Profit", "Days to Fulfil", "Order Status", "ISO Codes")
GROUPS = ("Bar", "Line", "Combo")
RUBRIC = [(name, 1) for name in SETUP] + [(name, 2) for name in FORMAT + FORMULAS]
RUBRIC += [(f"{group} · {item}", 2) for group in GROUPS
           for item in ("Aggregation", "Chart", "Titles", "PivotTable")]
MAXIMUM = sum(points for _, points in RUBRIC)

with Path(__file__).with_name("country_codes.csv").open(encoding="utf-8", newline="") as source:
    COUNTRY_ROWS = list(csv.reader(source))[1:]


def key(value):
    return re.sub(r"[^\w]|_", "", str(value or "").casefold())


COUNTRIES = {key(row[0]): row[2] for row in COUNTRY_ROWS}
HEADERS = ("Region", "Country", "ISO Codes", "Item Type", "Sales Channel", "Order Priority",
           "Order Date", "Order ID", "Ship Date", "Units Sold", "Unit Price", "Unit Cost", *FORMULAS[:-1])
MONEY = {"Unit Price", "Unit Cost", "Total Revenue", "Total Cost", "Total Profit"}


def similar(actual, expected):
    a, b = key(actual), key(expected)
    if a == b:
        return True
    return (len(b) >= 7 and re.findall(r"\d+", a) == re.findall(r"\d+", b)
            and SequenceMatcher(None, a, b).ratio() >= .9)


def header_map(sheet):
    populated = [(cell.row, cell.value) for cell in sheet._cells.values() if cell.value is not None]
    first_rows = sorted({row for row, _ in populated})[:12]
    best = (0, 1, {})
    for row in first_rows:
        found = {}
        for cell in (cell for cell in sheet._cells.values() if cell.row == row and cell.value is not None):
            matches = [name for name in HEADERS if similar(cell.value, name)]
            if len(matches) == 1:
                found[matches[0]] = cell.column
        if len(found) > best[0]:
            best = len(found), row, found
    return best[1:]


def sheet_named(book, name):
    return next((s for s in book if similar(s.title, name)), None)


def numeric(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def equal(actual, expected):
    if numeric(expected):
        if isinstance(actual, timedelta):
            actual = actual.total_seconds() / 86400
        return numeric(actual) and math.isclose(actual, expected, rel_tol=1e-7, abs_tol=.011)
    return similar(actual, expected)


def day(value, epoch):
    if numeric(value):
        try:
            value = from_excel(value, epoch)
        except (OverflowError, ValueError):
            return None
    return value if isinstance(value, date) else None


def currency(fmt):
    # A locale-only marker such as [$-409] carries no currency symbol.
    fmt = re.sub(r"\[\$-.*?\]", "", fmt)
    return bool(re.search(r"[$€£¥₹₩₽₫₪₱₺₴₦฿¢]|\b(?:USD|CAD|AUD|EUR|GBP|JPY|CHF)\b", fmt, re.I))


def format_ok(cell, name, value=None):
    fmt = cell.number_format
    code = re.sub(r'"[^"]*"|\\.|\[[^]]*\]', "", fmt)
    if re.search(r"[0#?]E[+-][0#?]", code, re.I):
        return False
    if name in MONEY:
        return currency(fmt) and bool(re.search(r"[0#?]", code))
    if name in {"Order Date", "Ship Date"}:
        return is_date_format(fmt) and (bool(re.search(r"[dy]", code, re.I)) or ("m" in code.casefold() and not re.search(r"[hs]", code, re.I)))
    if name in {"Order ID", "Units Sold", "Days to Fulfil"} and fmt.casefold() != "general":
        sections = code.split(";")
        number = r"[+-]?\(?[0#?]+(?:,[0#?]+)*(?:\.[0#?]+)?\)?[+-]?"
        numeric_sections = [re.sub(r"_.|\*.", "", section).replace(" ", "") for section in sections[:3]]
        return (bool(numeric_sections[0]) and not currency(fmt)
                and all(re.fullmatch(number, section) for section in numeric_sections if section)
                and (name != "Order ID" or all("." not in section for section in numeric_sections)))
    if fmt.casefold() not in {"general", "@"}:
        return False
    if fmt.casefold() == "general" and numeric(value) and value != 0:
        magnitude = abs(value)
        available = width(cell, cell.parent.sheet_format.defaultColWidth or 8.43)
        digits = len(str(abs(int(value))))
        if magnitude >= 1e11 or magnitude < 1e-4 or (digits >= 7 and digits > available + 1):
            return False  # Likely General-format scientific display.
    return True


def rubric_item(index, score, location, expected, detected, feedback="", review=""):
    name, maximum = RUBRIC[index]
    return dict(name=name, maximum=maximum, score=score, location=location, expected=expected,
                detected=detected, feedback=feedback, review=review)


def bands(errors):
    return 2 if not errors else 1 if len(errors) <= 2 else 0


def dependencies(formula, row, columns):
    """Resolve common A1 and structured references for arithmetic checks."""
    def structured(match):
        token = match[1].strip("@")
        return next((f"{{{name}}}" for name in columns if key(name) == key(token)), match[0])

    table = r"(?:[A-Z_][\w.]*)?"
    row_ref = table + r"\[\[#This\s+Row\]\s*,\s*\[([^\[\]]+)\]\]"
    short_ref = table + r"\[@(?:\[([^\[\]]+)\]|([^\[\]]+))\]"
    formula = re.sub(row_ref, structured, formula, flags=re.I)
    formula = re.sub(short_ref, lambda m: next(
        (f"{{{name}}}" for name in columns if key(name) == key(m[1] or m[2])), m[0]), formula, flags=re.I)
    formula = re.sub(r"(?<![\w\[\]])\[([^\[\]]+)\](?![\]:])", structured, formula)
    by_column = {get_column_letter(col): name for name, col in columns.items()}
    qualified_range = r"(?:'(?:[^']|'')+'|[\w.]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
    formula = re.sub(qualified_range + r"|(?<![\w}])\$?([A-Z]{1,3})\$?(\d+)(?!\w)",
                     lambda m: f"{{{by_column[m[1].upper()]}}}" if m[1] and int(m[2]) == row
                     and m[1].upper() in by_column else m[0], formula, flags=re.I)
    return formula


def formula_matches(formula, name, row, columns):
    expression = dependencies(formula, row, columns).replace(" ", "").upper()
    body = expression.removeprefix("=").replace("_XLFN.", "")
    simple = re.sub(r"[()]", "", body)
    operands = {
        "Total Revenue": ("{UNITSSOLD}", "{UNITPRICE}", "*"),
        "Total Cost": ("{UNITSSOLD}", "{UNITCOST}", "*"),
        "Total Profit": ("{TOTALREVENUE}", "{TOTALCOST}", "-"),
        "Days to Fulfil": ("{SHIPDATE}", "{ORDERDATE}", "-"),
    }
    if name in operands:
        a, b, op = operands[name]
        if simple == a + op + b or (op == "*" and simple == b + op + a):
            return True
        if op == "*" and body in {f"PRODUCT({a},{b})", f"PRODUCT({b},{a})"}:
            return True
        if name == "Days to Fulfil" and body in {f"DAYS({a},{b})", f'DATEDIF({b},{a},"D")'}:
            return True
        if name == "Total Profit":
            return simple == "{UNITSSOLD}*{UNITPRICE}-{UNITSSOLD}*{UNITCOST}" or body == "{UNITSSOLD}*({UNITPRICE}-{UNITCOST})"
        return False
    if name == "Order Status":
        required = ('{ORDERPRIORITY}="C"', '"C"={ORDERPRIORITY}')
        days = ('{DAYSTOFULFIL}>14', '14<{DAYSTOFULFIL}', '{DAYSTOFULFIL}>=15', '15<={DAYSTOFULFIL}')
        return any(re.fullmatch(r'IF\(AND\(' + re.escape(a + "," + b) + r'\),"DELAYED","ONTIME"\)', body)
                   for first in required for second in days for a, b in ((first, second), (second, first)))
    table_range = r"CODESTABLE(?:\[(?:#ALL|#DATA)?\]|\[\[COUNTRY\]:\[ISOCODES\]\])?"
    sheet = r"(?:'COUNTRYCODES'|COUNTRYCODES)!"
    country_range = r"\$?A\$?\d+:\$?A\$?\d+"
    iso_range = r"\$?C\$?\d+:\$?C\$?\d+"
    lookup_range = rf"{sheet}(?:\$?A\$?\d+:\$?[C-F]\$?\d+|\$?A:\$?[C-F]|\$?1:\$?1048576)"
    vlookup = rf"VLOOKUP\(\{{COUNTRY\}},(?:{table_range}|{lookup_range}),3,(?:FALSE(?:\(\))?|0)\)"
    xlookup = (rf"XLOOKUP\(\{{COUNTRY\}},(?:CODESTABLE\[COUNTRY\]|{sheet}{country_range}),"
               rf'(?:CODESTABLE\[ISOCODES\]|{sheet}{iso_range})(?:,(?:[^,()"]|"[^"]*")*(?:,0?(?:,[+-]?[12])?)?)?\)')
    return bool(re.fullmatch(vlookup + "|" + xlookup, body))


def has_exact_iso_lookup(formula):
    if not formula:
        return False
    stack, lookups = [], []
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return False
    for token in tokens:
        if token.subtype == "OPEN":
            if stack:
                stack[-1][1][-1].append(token.value)
            stack.append((token.value.upper().removeprefix("_XLFN.").rstrip("("), [[]]))
        elif token.subtype == "CLOSE":
            if not stack:
                return False
            function, arguments = stack.pop()
            index = {"VLOOKUP": 3, "XLOOKUP": 4}.get(function)
            if index is not None:
                mode = "".join(arguments[index]).strip().upper() if index < len(arguments) else ""
                lookups.append(mode in ({"0", "FALSE", "FALSE()"} if index == 3 else {"", "0"}))
            if stack:
                stack[-1][1][-1].extend(part for argument in arguments for part in argument)
                stack[-1][1][-1].append(token.value)
        elif stack:
            if token.type == "SEP" and token.subtype == "ARG":
                stack[-1][1].append([])
            else:
                stack[-1][1][-1].append(token.value)
    return bool(lookups) and all(lookups) and not stack


STRICT_OOXML = b"http://purl.oclc.org/ooxml/"
TRANSITIONAL_OOXML = b"http://schemas.openxmlformats.org/"
XML_MARKUP = re.compile(rb'<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>|<(?:[^<>"\']|"[^"]*"|\'[^\']*\')*>', re.DOTALL)
XML_ATTRIBUTE = re.compile(rb"""([\w:.-]+)(\s*=\s*)(["'])(.*?)\3""", re.DOTALL)
DRAWING_PERCENT = re.compile(
    rb"""(<(?:[\w.-]+:)?(?:alpha|alphaMod|alphaOff|lum|lumMod|lumOff|sat|satMod|satOff|shade|tint)\s+val\s*=\s*|\sbaseline\s*=\s*)(["'])([+-]?\d+(?:\.\d+)?)%\2"""
)


def normalize_strict_xml(xml, *, relationships=False, chart=False):
    """Translate Strict namespaces while preserving cell text, formulas and other attributes."""
    def replace_attribute(match):
        name, equals, quote, value = match.groups()
        if name == b"xmlns" or name.startswith(b"xmlns:") or (relationships and name == b"Type"):
            if value.startswith(STRICT_OOXML):
                value = TRANSITIONAL_OOXML + value[len(STRICT_OOXML):]
                value = value.replace(b"/officeDocument/", b"/officeDocument/2006/", 1)
                value = value.replace(b"/spreadsheetml/", b"/spreadsheetml/2006/", 1)
                value = value.replace(b"/drawingml/", b"/drawingml/2006/", 1)
        return name + equals + quote + value + quote

    def replace_tag(match):
        tag = match[0]
        if tag.startswith((b"<!", b"<?")):
            return tag
        if chart:
            # openpyxl expects thousandths of a percent for these DrawingML attributes.
            tag = DRAWING_PERCENT.sub(
                lambda match: match[1] + match[2]
                + str(round(Decimal(match[3].decode()) * 1000)).encode() + match[2],
                tag,
            )
        return XML_ATTRIBUTE.sub(replace_attribute, tag)

    return XML_MARKUP.sub(replace_tag, xml)


def workbook_input(archive, path):
    workbook_xml = archive.read("xl/workbook.xml") if "xl/workbook.xml" in archive.namelist() else b""
    if STRICT_OOXML + b"spreadsheetml/main" not in workbook_xml:
        return path
    converted = BytesIO()
    with ZipFile(converted, "w", compression=ZIP_DEFLATED) as output:
        for entry in archive.infolist():
            data = archive.read(entry)
            if entry.filename.endswith((".xml", ".rels")) and STRICT_OOXML in data:
                data = normalize_strict_xml(
                    data,
                    relationships=entry.filename.endswith(".rels"),
                    chart=entry.filename.startswith("xl/charts/") and entry.filename.endswith(".xml"),
                )
            output.writestr(entry.filename, data)
    converted.seek(0)
    return converted


def load_pair(path):
    # Inspect the ZIP directory before decoding the workbook. No external links or macros are loaded.
    with ZipFile(path) as archive:
        if sum(entry.file_size for entry in archive.infolist()) > 150_000_000:
            raise ValueError("Workbook exceeds the grader's 150 MB expanded size limit.")
        source = workbook_input(archive, path)
    book = load_workbook(source, keep_links=False)
    try:
        values = load_workbook(source, data_only=True, keep_links=False)
    except Exception:
        book.close()
        raise
    return book, values


class Detail:
    def __init__(self, sheet, cached):
        self.sheet, self.cached = sheet, cached
        self.header, self.columns = header_map(sheet)
        region = self.columns.get("Region")
        country = self.columns.get("Country")
        order_id = self.columns.get("Order ID")
        indicators = {column for column in (region, country, order_id) if column}
        self.rows = sorted({cell.row for cell in sheet._cells.values() if cell.row > self.header
                            and cell.column in indicators and cell.value is not None})

    def cell(self, row, name):
        col = self.columns.get(name)
        return self.sheet.cell(row, col) if col else None

    def value(self, row, name):
        cell = self.cell(row, name)
        return self.cached[cell.coordinate].value if cell else None

    def location(self, name, rows):
        column = self.columns.get(name)
        if not column:
            return f"{self.sheet.title} · {name}"
        letter = get_column_letter(column)
        addresses = ", ".join(f"{letter}{row}" for row in rows[:12])
        if len(rows) > 12:
            addresses += f" (+{len(rows)-12} rows)"
        return f"{self.sheet.title}!{addresses or letter + str(self.header)}"

    def expected(self, row, name):
        def get(field):
            return self.value(row, field)

        def multiply(a, b):
            return a * b if numeric(a) and numeric(b) else None

        if name == "Total Revenue":
            return multiply(get("Units Sold"), get("Unit Price"))
        if name == "Total Cost":
            return multiply(get("Units Sold"), get("Unit Cost"))
        if name == "Total Profit":
            revenue, cost = get("Total Revenue"), get("Total Cost")
            if revenue is None and self.cell(row, "Total Revenue") and self.cell(row, "Total Revenue").data_type == "f":
                revenue = self.expected(row, "Total Revenue")
            if cost is None and self.cell(row, "Total Cost") and self.cell(row, "Total Cost").data_type == "f":
                cost = self.expected(row, "Total Cost")
            return revenue - cost if numeric(revenue) and numeric(cost) else None
        if name == "Days to Fulfil":
            start = day(get("Order Date"), self.sheet.parent.epoch)
            end = day(get("Ship Date"), self.sheet.parent.epoch)
            return (end - start).days if start and end else None
        if name == "Order Status":
            elapsed = self.expected(row, "Days to Fulfil")
            return ("Delayed" if key(get("Order Priority")) == "c" and elapsed > 14 else "On time") if numeric(elapsed) else None
        return COUNTRIES.get(key(get("Country")))


def setup_items(book, detail):
    codes = sheet_named(book, "CountryCodes")
    if codes is None:
        codes = next((s for s in book.worksheets if any(key(t) == "codestable" for t in s.tables)), None)
    provided = set()
    if codes is not None:
        for cell in list(codes._cells.values()):
            if cell.column == 1 and cell.value:
                provided.add((key(cell.value), key(codes.cell(cell.row, 3).value)))
    missing = {(country, key(iso)) for country, iso in COUNTRIES.items()} - provided
    parameters = sheet_named(book, "Parameters")
    found = defaultdict(list)
    for row in detail.rows:
        if key(detail.value(row, "Country")):
            found[key(detail.value(row, "Country"))].append(row)
    duplicate = sorted(row for rows in found.values() if len(rows) > 1 for row in rows)
    dates = [detail.columns.get(name) for name in ("Order Date", "Ship Date")]
    adjacent = all(dates) and abs(dates[0] - dates[1]) == 1
    return [
        rubric_item(0, int(not missing), codes.title if codes else "Workbook", "Imported CountryCodes worksheet",
                    f"{len(COUNTRIES) - len(missing)}/{len(COUNTRIES)} source country and ISO pairs",
                    "Import the complete CountryCodes worksheet (task 3)."),
        rubric_item(1, int(parameters is not None and parameters.sheet_state != "visible"), "Parameters",
                    "Hidden worksheet", parameters.sheet_state if parameters else "Missing",
                    "Keep the Parameters worksheet and hide it (task 10)."),
        rubric_item(2, int(bool(found) and not duplicate), detail.location("Country", duplicate),
                    "One transaction per country", f"{len(found)} distinct countries; {len(duplicate)} rows in duplicate groups",
                    "Remove duplicates by Country (task 4)."),
        rubric_item(3, int(bool(adjacent)), detail.sheet.title, "Order Date beside Ship Date", str(dates),
                    "Move Order Date and Ship Date next to each other (task 5)."),
    ]


def width(cell, default):
    for dim in cell.parent.column_dimensions.values():
        if dim.min is not None and dim.min <= cell.column <= dim.max:
            return 0 if dim.hidden else dim.width
        if dim.index == cell.column_letter:
            return 0 if dim.hidden else dim.width
    return default


def display_width(cell, value, name):
    if value is None:
        return 0
    if isinstance(value, date):
        fmt = cell.number_format.casefold()
        return 15 if "mmmm" in fmt else 11
    if numeric(value):
        if currency(cell.number_format):
            decimals = re.search(r"\.([0#]+)", cell.number_format)
            places = len(decimals[1]) if decimals else 0
            return len(f"${value:,.{places}f}")
        return len(f"{value:g}")
    text = str(value)
    return max((sum(.55 if ch in "ilI.,' " else 1.2 if ch in "MW@" else .93 for ch in line)
                for line in text.splitlines()), default=0)


def format_items(detail):
    sheet = detail.sheet
    narrow, mistyped = [], {}
    for name, column in detail.columns.items():
        header = sheet.cell(detail.header, column)
        default = sheet.sheet_format.defaultColWidth or 8.43
        available = width(header, default)
        samples = [(detail.cell(row, name), detail.value(row, name)) for row in detail.rows]
        if any(not cell.alignment.wrap_text and not cell.alignment.shrink_to_fit
               and display_width(cell, value, name) > available + 1.5 for cell, value in samples):
            narrow.append(f"{header.column_letter} ({name}, width {available:g})")
        if name not in INITIAL_TYPE_COLUMNS:
            continue
        invalid = []
        for cell, value in samples:
            valid = value is not None and format_ok(cell, name, value)
            if name == "ISO Codes":
                valid = (isinstance(value, str) or (value is None and cell.data_type == "f")) and format_ok(cell, name, value)
            if name in {"Order ID", "Units Sold", "Unit Price", "Unit Cost"}:
                valid = valid and numeric(value)
            if name in {"Order Date", "Ship Date"}:
                valid = valid and day(value, sheet.parent.epoch) is not None
            if not valid:
                invalid.append(cell.coordinate)
        if invalid:
            mistyped[name] = invalid
    tables = list(sheet.tables.values())
    table = next((t for t in tables if key(t.name) == "detailtable"), tables[0] if tables else None)
    proper = False
    table_issues = []
    if not table:
        table_issues.append("Create an Excel table covering the transaction data and name it DetailTable.")
    elif key(table.name) != "detailtable":
        table_issues.append(f"Rename {table.name} to DetailTable.")
    if table and detail.columns and detail.rows:
        left, top, right, bottom = range_boundaries(table.ref)
        covers_data = (top == detail.header and left <= min(detail.columns.values())
                       and right >= max(detail.columns.values())
                       and bottom - bool(table.totalsRowCount) == max(detail.rows))
        if not covers_data:
            table_issues.append(f"Resize the table from {table.ref} to cover all transaction headers and rows.")
        proper = covers_data and not table_issues
    return [
        rubric_item(4, bands(narrow) if detail.rows else 0, sheet.title, "Widths that display data (task 1)",
                    "; ".join(narrow) or "No narrow columns detected",
                    "Widen these columns on " + sheet.title + ": " + "; ".join(narrow) + "." if narrow else
                    "" if detail.rows else "No transaction rows were available to check column widths.",
                    "Excel rendering depends on fonts and display settings. Widths are estimated from saved column settings."),
        rubric_item(5, bands(mistyped) if detail.rows else 0, sheet.title, "Appropriate transaction data types, including ISO Codes",
                    "; ".join(f"{name}: {', '.join(cells[:6])}" for name, cells in mistyped.items())
                    or "No data type problems detected",
                    "Incorrect data types or formats: " + ", ".join(mistyped) + "." if mistyped else
                    "" if detail.rows else "No transaction rows were available to check data types."),
        rubric_item(6, 2 if proper else 1 if table else 0, sheet.title, "DetailTable covers the transaction data (task 2)",
                    ", ".join(f"{t.name} {t.ref}" for t in tables) or "No Excel table",
                    " ".join(table_issues) or ("" if proper else "Create or correct DetailTable and its data range.")),
    ]


def formula_items(detail):
    expectations = ["Units Sold × Unit Price", "Units Sold × Unit Cost", "Total Revenue − Total Cost",
                    "Ship Date − Order Date", 'IF with AND: critical (C) and more than 14 days → Delayed, otherwise On time',
                    "Exact-match VLOOKUP or XLOOKUP of Country returning the three-character ISO code"]
    for offset, (name, expected_text) in enumerate(zip(FORMULAS, expectations)):
        good, uncertain, errors, fmt, harmless, unverified = [], [], [], [], [], []
        check_result = name in {"Order Status", "ISO Codes"}
        seen_required = 0
        for row in detail.rows:
            cell = detail.cell(row, name)
            value = detail.value(row, name)
            expected = detail.expected(row, name)
            formula = str(cell.value) if cell and cell.data_type == "f" else ""
            required = (name not in {"Order Status", "ISO Codes"} or
                        bool(re.search(r"\b" + ("IF" if name == "Order Status" else "(?:VLOOKUP|XLOOKUP)") + r"\s*\(", formula, re.I)))
            if formula and required:
                seen_required += 1
            matched = formula_matches(formula, name, row, detail.columns)
            cache_correct = value is not None and expected is not None and (
                value.strip().casefold() == expected.casefold() if check_result and isinstance(value, str)
                else equal(value, expected)
            )
            iso_numeric = name == "ISO Codes" and numeric(value)
            equivalent = (not check_result or name == "Order Status" or has_exact_iso_lookup(formula))
            if formula and required and ((matched and (value is None or expected is None or cache_correct or iso_numeric))
                                         or (cache_correct and equivalent)):
                good.append(row)
                if check_result and (value is None or expected is None):
                    unverified.append(row)
                elif not check_result and (not matched or expected is None):
                    uncertain.append(row)
                if name != "ISO Codes" and not format_ok(cell, name, value):
                    # Numeric formats leave text unchanged unless they provide a
                    # custom text section that overrides its normal display.
                    if name == "Order Status" and cache_correct and isinstance(value, str) and (
                            len(cell.number_format.split(";")) < 4
                            or re.fullmatch(r"(?:\s|_.)*@(?:\s|_.)*", cell.number_format.split(";")[3])):
                        harmless.append(row)
                    else:
                        fmt.append(row)
            else:
                errors.append((row, f"{cell.coordinate if cell else 'Missing column'}: {formula or value!s} → {value!s}; expected {expected!s}"))
                if check_result and formula and required and (value is None or expected is None):
                    unverified.append(row)
                if formula and required and (value is None or cache_correct) and not matched:
                    uncertain.append(row)
        position_issue = False
        col = detail.columns.get(name)
        if col and name == "Order Status" and "Days to Fulfil" in detail.columns:
            position_issue = col != detail.columns["Days to Fulfil"] + 1
        if col and name == "ISO Codes" and {"Country", "Item Type"} <= detail.columns.keys():
            position_issue = not detail.columns["Country"] + 1 == col == detail.columns["Item Type"] - 1
        full = bool(good) and not (errors or fmt or position_issue)
        score = 2 if full else 1 if good or (name in {"Order Status", "ISO Codes"} and seen_required) else 0
        detected = f"{len(good)}/{len(detail.rows)} rows supported; {len(fmt)} format issues"
        if harmless:
            detected += f"; {len(harmless)} correctly displayed text results with a non-text format (no deduction)"
        if position_issue:
            detected += "; column is out of position"
        if errors:
            detected += "\n" + "\n".join(message for _, message in errors[:20])
        issues = []
        if errors:
            labels = (
                "Use an IF formula and check that the saved result matches the priority and dates"
                if name == "Order Status" else
                "Use exact-match VLOOKUP or XLOOKUP and check that the saved code matches the country"
                if name == "ISO Codes" else "Use the required formula and check its results"
            )
            issues.append(f"{labels} in {detail.location(name, [row for row, _ in errors])}.")
        if fmt:
            target = {
                "Days to Fulfil": "General or Number without scientific notation",
                "Order Status": "Text or General",
            }.get(name, "Accounting or Currency")
            issues.append(f"Use {target} in {detail.location(name, fmt)}.")
        if position_issue:
            target = "immediately after Days to Fulfil" if name == "Order Status" else "between Country and Item Type"
            issues.append(f"Move {name} {target}.")
        if not detail.rows:
            issues.append("No transaction rows were available to check this formula.")
        review = (f"Could not verify the saved formula result in {len(unverified)} row(s). Check the inputs and save after recalculating in Excel."
                  if unverified else
                  f"Review {len(uncertain)} row(s) whose formula equivalence or inputs could not be fully verified." if uncertain else "")
        yield rubric_item(7+offset, score, detail.location(name, [row for row, _ in errors] or fmt or unverified or uncertain),
                          expected_text, detected, " ".join(issues),
                          review)


CHARTS = {
    "Bar": ("Financial Performance by Region", "Region", ("Total Revenue", "Total Cost", "Total Profit")),
    "Line": ("Annual Sales by Channel", "Order Date", ("Sales Channel",)),
    "Combo": ("Units Sold and Fulfillment Time by Priority", "Order Priority", ("Units Sold", "Days to Fulfil")),
}


def summary(detail, group):
    _, category, fields = CHARTS[group]
    buckets = defaultdict(lambda: defaultdict(list))
    for row in detail.rows:
        label = detail.value(row, category)
        if group == "Line":
            order_date = day(label, detail.sheet.parent.epoch)
            label = order_date.year if order_date else None
        if label is None:
            continue
        label = key(label)
        for field in fields:
            value = detail.value(row, field)
            if group == "Line":
                if value:
                    buckets[label][key(value)].append(1)
                continue
            if value is None:
                value = detail.expected(row, field)
            if isinstance(value, timedelta):
                value = value.days
            if numeric(value):
                buckets[label][field].append(value)
    metrics = sorted({field for bucket in buckets.values() for field in bucket}) if group == "Line" else fields
    return {label: {field: (sum(bucket[field]) / len(bucket[field]) if group == "Combo" and
                            field == "Days to Fulfil" and bucket[field] else sum(bucket[field]))
                    for field in metrics} for label, bucket in buckets.items()}


def ref_values(reference, book, *, prefer_cache=False):
    if reference is None:
        return [], ""
    formula = getattr(reference, "f", None)
    if prefer_cache and (values := chart_cache_values(reference)):
        return values, formula or ""
    if formula and "!" in formula:
        sheet, cells = formula.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
        if sheet in book.sheetnames:
            try:
                lo, top, hi, bottom = range_boundaries(cells)
                if None not in (lo, top, hi, bottom) and (hi-lo+1)*(bottom-top+1) <= 20000:
                    matrix = book[sheet].iter_rows(min_col=lo, max_col=hi, min_row=top, max_row=bottom, values_only=True)
                    values = [value for row in matrix for value in row]
                    if any(value is not None for value in values):
                        return values, formula
            except ValueError:
                pass
    return chart_cache_values(reference), formula or ""


def chart_cache_values(reference):
    cache = getattr(reference, "numCache", None) or getattr(reference, "strCache", None) or reference
    points = getattr(cache, "pt", [])
    if not points:
        levels = getattr(getattr(reference, "multiLvlStrCache", None), "lvl", [])
        points = levels[0].pt if levels else []
    if not points:
        return []
    size = max(getattr(cache, "ptCount", None) or 0, max(p.idx for p in points) + 1)
    if size > 20000:
        return []
    result = [None] * size
    for point in points:
        result[point.idx] = point.v
    return result


def axis_values(source, book, *, prefer_cache=False):
    if source is None:
        return [], ""
    return ref_values(next((getattr(source, name) for name in ("numRef", "strRef", "multiLvlStrRef", "numLit", "strLit")
                            if getattr(source, name, None) is not None), None), book, prefer_cache=prefer_cache)


def series_data(chart, book):
    # PivotCharts can exclude totals and use series names that differ from their worksheet references.
    pivot_chart = chart.pivotSource is not None
    for layer in chart._charts:
        for series in layer.series:
            title = series.title
            label = getattr(title, "v", None)
            if not label and title:
                values, _ = ref_values(title.strRef, book, prefer_cache=pivot_chart)
                label = next((value for value in values if value is not None), None)
            categories, category_ref = axis_values(series.cat or getattr(series, "xVal", None), book, prefer_cache=pivot_chart)
            numbers, number_ref = axis_values(series.val or getattr(series, "yVal", None), book, prefer_cache=pivot_chart)
            yield type(layer).__name__, label, categories, numbers, category_ref, number_ref


def chart_title(title, book=None):
    if title is None or title.tx is None:
        return ""
    if title.tx.rich is not None:
        return " ".join(run.t for paragraph in title.tx.rich.p for run in paragraph.r if run.t).strip()
    if book is not None:
        values, _ = ref_values(title.tx.strRef, book)
        return next((str(value).strip() for value in values if value is not None and str(value).strip()), "")
    return ""


def metric_label(raw, metrics):
    text = key(raw).replace("fulfillment", "fulfil").replace("fulfilment", "fulfil").replace("fulfill", "fulfil")
    if text in {"fulfildays", "daystofulfil", "avgfulfildays", "averagefulfildays"} and "Days to Fulfil" in metrics:
        return "Days to Fulfil"
    candidates = [metric for metric in metrics if key(metric) in text]
    return max(candidates, key=len, default=None)


def category_key(value, group):
    if group == "Line" and isinstance(value, date):
        return str(value.year)
    if numeric(value) and value == int(value):
        return str(int(value))
    return key(value)


def compare_summary(rows, expected, *, labels=None):
    expected_cells = {(label, metric): value for label, metrics in expected.items() for metric, value in metrics.items()}
    if not expected_cells:
        return 0, 0, []
    mismatches = []
    matches = 0
    for position, value in expected_cells.items():
        found = rows.get(position)
        if equal(found, value):
            matches += 1
        else:
            expected_text = format(value, ",.8f").rstrip("0").rstrip(".")
            label = (labels or {}).get(position[0], position[0])
            found_text = format(found, ",.8f").rstrip("0").rstrip(".") if numeric(found) else "blank or missing"
            mismatches.append(f"{label} / {position[1]}: expected {expected_text}, found {found_text}")
    extras = set(rows) - set(expected_cells)
    mismatches.extend(f"Unexpected category / metric: {label} / {metric}" for label, metric in sorted(extras))
    return matches, len(expected_cells), mismatches


def chart_matrix(series, expected, group):
    matrix, captured, unresolved = {}, 0, 0
    metrics = {field for bucket in expected.values() for field in bucket}
    for _, label, categories, numbers, _, number_ref in series:
        metric = metric_label(label, metrics)
        if metric is None:
            unresolved += 1
            continue
        for index, category in enumerate(categories):
            number = numbers[index] if index < len(numbers) else None
            if category is None:
                continue
            category = category_key(category, group)
            if ((numbers or number_ref) and number in (None, "")
                    and expected.get(category, {}).get(metric) == 0):
                number = 0
            if number is not None:
                try:
                    number = float(number)
                except (TypeError, ValueError):
                    continue
                matrix[(category, metric)] = number
                captured += 1
    return matrix, captured, unresolved


def aggregate_tables(sheet, cached, expected, group, *, labels=None):
    metrics = {field for bucket in expected.values() for field in bucket}
    best = (0, 0, [], "", False)
    if not hasattr(sheet, "_cells") or not metrics:
        return best
    pivot_bounds = [range_boundaries(p.location.ref) for p in sheet._pivots if p.location and p.location.ref]
    table_bounds = [range_boundaries(table.ref) for table in sheet.tables.values()]
    cells = sorted((cell.row, cell.column, cell.value) for cell in sheet._cells.values() if isinstance(cell.value, str))
    for row, col, value in cells:
        if any(l <= col <= r and t <= row <= b for l, t, r, b in pivot_bounds):
            continue
        header = key(value)
        generic_year = (group == "Line" and re.fullmatch(r"column\d+", header)
                        and re.fullmatch(r"[1-9]\d{3}", category_key(cached.cell(row+1, col).value, group)))
        if not generic_year and header not in {"Bar": {"region"}, "Line": {"year", "orderyear", "orderdate", "salesyear", "years"},
                                              "Combo": {"orderpriority", "priority"}}[group]:
            continue
        bounds = next((box for box in table_bounds if box[1] == row and box[0] <= col <= box[2]), None)
        left = bounds[0] if bounds else col
        right = bounds[2] if bounds else min(col+12, sheet.max_column)
        bottom = bounds[3] if bounds else min(row + len(expected) + 4, sheet.max_row)
        headings = {}
        for column in range(left if bounds else col+1, right+1):
            if column == col:
                continue
            heading = sheet.cell(row, column).value
            if not bounds and (heading is None or any(box[:2] == (column, row) for box in table_bounds)):
                break
            metric = metric_label(heading, metrics)
            if metric and metric not in headings:
                headings[metric] = column
        if not headings:
            continue
        matrix, row_names = {}, []
        for index in range(row+1, bottom+1):
            label = category_key(cached.cell(index, col).value, group)
            if label in ("", "total", "grandtotal"):
                break
            row_names.append(label)
            for metric, column in headings.items():
                detected = cached.cell(index, column).value
                if numeric(detected):
                    matrix[(label, metric)] = detected
        # A transaction list repeats group labels instead of summarizing them.
        if len(row_names) > len(expected) and len(set(row_names)) < len(row_names):
            continue
        matches, total, differences = compare_summary(matrix, expected, labels=labels)
        if (matches, -len(differences), len(matrix)) > (best[0], -len(best[2]), best[1]) or (matrix and not best[3]):
            end = get_column_letter(max(col, *headings.values()))
            best = (matches, len(matrix), differences, f"{sheet.title}!{get_column_letter(left)}{row}:{end}{row+len(row_names)}", False)
    for pivot in sheet._pivots:
        source = pivot.cache.cacheSource.worksheetSource if pivot.cache and pivot.cache.cacheSource else None
        ref = local_pivot_ref(source, sheet)
        if not ref or any(overlaps(range_boundaries(ref), bounds) for bounds in pivot_bounds):
            continue
        matrix = summarize_pivot_source(cached, ref, group)
        if matrix:
            matches, _, differences = compare_summary(matrix, expected, labels=labels)
            if not best[3] or (matches, -len(differences)) > (best[0], -len(best[2])):
                best = (matches, len(matrix), differences, f"{sheet.title}!{ref}", True)
    return best


def local_pivot_ref(source, sheet):
    if source is None:
        return None
    if source.name:
        table = next((table for table in sheet.tables.values() if key(table.name) == key(source.name)), None)
        if table:
            return table.ref
        defined = sheet.defined_names.get(source.name) or sheet.parent.defined_names.get(source.name)
        if defined and defined.type == "RANGE":
            destinations = list(defined.destinations)
            if len(destinations) == 1 and destinations[0][0] == sheet.title:
                return destinations[0][1]
    return source.ref if similar(source.sheet, sheet.title) else None


def overlaps(first, second):
    left, top, right, bottom = first
    other_left, other_top, other_right, other_bottom = second
    return ((left or 1) <= other_right and other_left <= (right or 16384)
            and (top or 1) <= other_bottom and other_top <= (bottom or 1048576))


def summarize_pivot_source(sheet, ref, group):
    left, top, right, bottom = range_boundaries(ref)
    left, top, right, bottom = left or 1, top or 1, right or 16384, bottom or 1048576
    _, category, fields = CHARTS[group]
    category_names = {"Bar": {"region"}, "Line": {"orderdate", "year", "years", "orderyear"},
                      "Combo": {"orderpriority", "priority"}}[group]
    headers = {cell.column: key(cell.value) for cell in sheet._cells.values()
               if cell.row == top and left <= cell.column <= right and cell.value is not None}
    category_col = next((col for col, name in headers.items() if name in category_names), None)
    value_cols = {metric: col for col, name in headers.items() if (metric := metric_label(name, fields))}
    if not category_col or value_cols.keys() != set(fields):
        return {}
    buckets = defaultdict(list)
    for cell in list(sheet._cells.values()):
        if cell.column != category_col or not top < cell.row <= bottom or cell.value is None:
            continue
        label = category_key(cell.value, group)
        if label in {"", "total", "grandtotal"}:
            continue
        if group == "Line":
            order_date = day(cell.value, sheet.parent.epoch) if headers[category_col] == key(category) else None
            year = str(order_date.year) if order_date else label
            channel = key(sheet.cell(cell.row, value_cols["Sales Channel"]).value)
            if channel and re.fullmatch(r"[1-9]\d{3}", year):
                buckets[(year, channel)].append(1)
        else:
            for metric, col in value_cols.items():
                value = sheet.cell(cell.row, col).value
                buckets[(label, metric)].append(value.days if isinstance(value, timedelta) else value)
    if group == "Line":
        return {(year, channel): len(buckets.get((year, channel), ()))
                for year in {year for year, _ in buckets} for channel in {channel for _, channel in buckets}}
    return {position: (sum(values) / len(values) if group == "Combo" and position[1] == "Days to Fulfil" else sum(values))
            for position, values in buckets.items() if all(numeric(value) for value in values)}


def pivot_source_kind(source, chart_sheet, detail):
    if source is None:
        return "", "The PivotTable source could not be identified."
    name = key(source.name)
    if name and any(key(table) == name for table in detail.sheet.tables):
        return "main transaction table", ""
    if source.ref and similar(source.sheet, detail.sheet.title):
        left, top, right, bottom = range_boundaries(source.ref)
        if None not in (left, top, right, bottom) and top == detail.header and bottom > top:
            return "main transaction range", ""
    ref = local_pivot_ref(source, chart_sheet)
    if ref:
        left, top, right, bottom = range_boundaries(ref)
        left, top, right, bottom = left or 1, top or 1, right or 16384, bottom or 1048576
        for output in chart_sheet._pivots:
            if overlaps((left, top, right, bottom), range_boundaries(output.location.ref)):
                return "", f"The source range {chart_sheet.title}!{ref} includes PivotTable output and cannot reliably refresh."
        cells = [cell for cell in chart_sheet._cells.values()
                 if top <= cell.row <= bottom and left <= cell.column <= right and cell.value is not None]
        if any(cell.row == top for cell in cells) and any(cell.row > top for cell in cells):
            return "transaction copy on the chart worksheet", ""
        return "", f"The source range {chart_sheet.title}!{ref} has no usable transaction data."
    return "", "The PivotTable source could not be verified."


def pivot_checks(sheet, cached, group, expected, detail, local_summary="", *, labels=None):
    if not sheet or not getattr(sheet, "_pivots", []):
        return 0, "No PivotTable on the chart worksheet", "", "Create a PivotTable on the chart worksheet."
    best = (0, "", "", "")
    for pivot in sheet._pivots:
        cache = pivot.cache
        fields = [field.name for field in cache.cacheFields] if cache else []
        source = cache.cacheSource.worksheetSource if cache and cache.cacheSource else None
        source_text = (source.name or f"{source.sheet}!{source.ref}") if source else "Unknown"
        source_kind, source_issue = pivot_source_kind(source, sheet, detail)
        bypasses_summary = bool(local_summary and source_kind.startswith("main transaction"))
        values = [(fields[f.fld] if 0 <= f.fld < len(fields) else f.fld, f.subtotal, f.numFmtId)
                  for f in (pivot.dataFields or [])]
        location = pivot.location.ref
        metric_names = {field for bucket in expected.values() for field in bucket}
        requirements = ({"totalrevenue": "sum", "totalcost": "sum", "totalprofit": "sum"} if group == "Bar" else
                        {"unitssold": "sum", "daystofulfil": "average"} if group == "Combo" else {})
        settings = (all(any(similar(name, needed) and operation == op for name, operation, _ in values)
                        for needed, op in requirements.items()) if requirements else
                    any(op in {"count", "countNums"} for _, op, _ in values))
        rows = [fields[f.x] for f in (pivot.rowFields or []) if 0 <= f.x < len(fields)]
        columns = [fields[f.x] for f in (pivot.colFields or []) if 0 <= f.x < len(fields)]
        grouping = {"Bar": ("region",), "Combo": ("orderpriority",), "Line": ("saleschannel",)}[group]
        grouped = all(any(key(f) == name or (group == "Combo" and key(f) == "priority")
                          for f in rows + columns) for name in grouping)
        settings = settings and grouped
        if group == "Line":
            # A PivotTable over a pre-aggregated year-by-channel summary sums the saved counts.
            summed_channels = {metric_label(name, metric_names) for name, op, _ in values if op == "sum"}
            if local_summary and source_kind == "transaction copy on the chart worksheet" and metric_names:
                settings = settings or metric_names <= summed_channels
            grouped_date = any(getattr(f, "fieldGroup", None) is not None
                               and getattr(getattr(f.fieldGroup, "rangePr", None), "groupBy", None) == "years"
                               for f in cache.cacheFields) if cache else False
            settings = settings and (grouped_date or any(key(f) in {"year", "years", "orderyear"} for f in rows + columns))
        left, top, right, bottom = range_boundaries(location)
        fills_blanks = pivot.showMissing and bool(
            re.fullmatch(r"[+-]?0+(?:\.0+)?", (pivot.missingCaption or "").strip())
        )
        matrix = {}
        for column in range(left+1, min(right, left+40)+1):
            metric = next((item for row in range(top, min(top+4, bottom+1))
                           if (item := metric_label(cached.cell(row, column).value, metric_names))), None)
            if not metric:
                continue
            for row in range(top+1, min(bottom, top+len(expected)+12)+1):
                label = category_key(cached.cell(row, left).value, group)
                value = cached.cell(row, column).value
                if fills_blanks and value in (None, "", pivot.missingCaption):
                    value = 0
                if label in expected and numeric(value):
                    matrix[(label, metric)] = value
        if group == "Line" and columns and len(columns) >= 1:
            # Excel may put years across the columns and Sales Channel down the rows.
            for column in range(left+1, min(right, left+40)+1):
                year = next((label for row in range(top, min(top+4, bottom+1))
                             if (label := category_key(cached.cell(row, column).value, group)) in expected), None)
                if year:
                    for row in range(top+1, min(bottom, top+18)+1):
                        channel = metric_label(cached.cell(row, left).value, metric_names)
                        value = cached.cell(row, column).value
                        if fills_blanks and value in (None, "", pivot.missingCaption):
                            value = 0
                        if channel and numeric(value):
                            matrix[(year, channel)] = value
        matches, count, differences = compare_summary(matrix, expected, labels=labels)
        formats = True
        if group == "Bar":
            from openpyxl.styles.numbers import BUILTIN_FORMATS
            def value_format(fmt):
                if fmt is None:
                    return ""
                if fmt < 164:
                    return BUILTIN_FORMATS.get(fmt, "")
                custom = detail.sheet.parent._number_formats
                return custom[fmt-164] if 0 <= fmt-164 < len(custom) else ""
            formats = all(currency(value_format(fmt)) for name, _, fmt in values if key(name) in requirements)
            if not formats:
                displayed = [cell for cell in sheet._cells.values()
                             if top < cell.row <= bottom and left < cell.column <= right and numeric(cell.value)]
                formats = bool(displayed) and all(currency(cell.number_format) for cell in displayed)
        score = 2 if source_kind and not bypasses_summary and settings and count and matches == count and not differences and formats else 1
        evidence = f"{sheet.title}!{location} · {pivot.name}; source {source_text} ({source_kind or 'unverified source'}); rows {rows}; columns {columns}; value settings {values}; {matches}/{count} expected values matched"
        if differences:
            evidence += "\n" + "\n".join(differences[:12])
        review = "Pivot layout or displayed values could not be fully confirmed." if settings and not matrix else ""
        issues = []
        if source_issue:
            issues.append(source_issue + " Use DetailTable or a copied transaction range instead.")
        if bypasses_summary:
            issues.append(f"The PivotTable uses the {detail.sheet.title} worksheet directly. "
                          f"Use the local aggregation range ({local_summary}) as its source instead.")
        if not settings:
            issues.append("Group by year and sales channel and count orders in the PivotTable."
                          if group == "Line" else "Correct the PivotTable grouping or value-field aggregation.")
        if not count or matches != count or differences:
            issues.append(f"The PivotTable results do not match the expected values calculated from the "
                          f"{detail.sheet.title} worksheet. {matches} of {count} values match.")
            if differences:
                issues.append(differences[0] + ".")
        if not fills_blanks and any(value == 0 and (label, metric) not in matrix
                                   for label, metrics in expected.items() for metric, value in metrics.items()):
            issues.append('In PivotTable Options, set “For empty cells show” to 0 where zero counts or totals are expected.')
        if not formats:
            issues.append("Set the PivotTable value fields to Currency or Accounting.")
        if issues and count and matches == count and not differences:
            issues.insert(0, f"All {count} saved PivotTable values match the expected values calculated from the {detail.sheet.title} worksheet.")
        if score > best[0]:
            best = score, evidence, review, " ".join(issues)
    return best


def chart_type_ok(chart, group):
    layers = chart._charts
    if group == "Bar":
        return len(layers) == 1 and type(chart).__name__ == "BarChart" and getattr(chart, "grouping", None) in {"clustered", None}
    if group == "Line":
        return len(layers) == 1 and type(chart).__name__ == "LineChart"
    return (len(layers) == 2 and any(type(layer).__name__ == "LineChart" for layer in layers)
            and any(type(layer).__name__ == "BarChart" and layer.type == "col"
                    and layer.grouping in {"clustered", None} for layer in layers))


def reference_within(reference, summary_address):
    sheet, separator, cells = reference.rpartition("!")
    summary_sheet, _, summary_cells = summary_address.rpartition("!")
    if not separator or sheet.strip("'").replace("''", "'") != summary_sheet:
        return False
    try:
        left, top, right, bottom = range_boundaries(cells)
        summary_left, summary_top, summary_right, summary_bottom = range_boundaries(summary_cells)
    except ValueError:
        return False
    return (None not in (left, top, right, bottom) and summary_left <= left <= right <= summary_right
            and summary_top <= top <= bottom <= summary_bottom)


def chart_candidate_items(cached, detail, group, expected, sheet, chart):
    target = f"{group} Chart"
    expected_count = sum(len(values) for values in expected.values())
    group_index = GROUPS.index(group)
    index = 13 + group_index * 4
    location = sheet.title if sheet is not None else target
    category_names = {}
    if group == "Bar":
        category_names = {key(region): str(region).strip() for row in detail.rows
                          if (region := detail.value(row, "Region")) is not None}
    elif group == "Combo":
        category_names = {priority: priority.upper() for priority in expected}
    data = list(series_data(chart, cached)) if chart else []
    matrix, captured, unresolved = chart_matrix(data, expected, group)
    matches, count, differences = compare_summary(matrix, expected, labels=category_names)
    chart_refs = "\n".join(f"{kind}: {label!s} · categories {categories or '(embedded)'} · values {values or '(embedded)'}"
                           for kind, label, _, _, categories, values in data)
    table = (aggregate_tables(sheet, cached[sheet.title], expected, group, labels=category_names)
             if sheet is not None and hasattr(sheet, "_cells") else (0, 0, [], "", False))
    table_matches, _, table_diffs, address, source_rows = table
    full_table = bool(expected_count and table_matches == expected_count and not table_diffs)
    labels = [[category_key(value, group) for value in categories if value is not None]
              for _, _, categories, _, _, _ in data]
    line_axis_wrong = group == "Line" and any(
        not re.fullmatch(r"[1-9]\d{3}", label) for series in labels for label in series)
    line_sorted = not line_axis_wrong and (group != "Line" or all(series == sorted(series) for series in labels))
    aggregation = 2 if full_table else 1 if address or matches else 0
    issues = []
    if not address:
        issues.append(f"Could not identify a {group.lower()} summary or usable local PivotTable source on {location}.")
    elif not full_table:
        details = f" {table_diffs[0]}." if table_diffs else ""
        subject = "The totals calculated from the local PivotTable source" if source_rows else "The saved summary values"
        issues.append(f"{subject} do not match the expected values calculated from the {detail.sheet.title} worksheet. "
                      f"{table_matches} of {expected_count} values match.{details}")
    evidence_kind = "Totals calculated from the local PivotTable source" if source_rows else "Saved summary values"
    yield rubric_item(index, aggregation, address or location, f"Local {group.lower()} aggregation of DetailTable (task 11)",
                      f"{evidence_kind}: {table_matches}/{expected_count} matched\n" + "\n".join(table_diffs[:12]),
                      " ".join(issues),
                      "The workbook cannot prove whether the student used filters or copied the data as instructed.")
    correct_type = bool(chart and chart_type_ok(chart, group))
    correct_data = bool(count and matches == count and not differences and not unresolved)
    # An upstream arithmetic mistake belongs to aggregation when the chart faithfully
    # plots the complete summary range with the right categories and series.
    expected_positions = {(label, metric) for label, metrics in expected.items() for metric in metrics}
    follows_summary = bool(address and not source_rows and expected_positions == matrix.keys() and all(
        reference_within(category_ref, address) and reference_within(number_ref, address)
        for _, _, _, _, category_ref, number_ref in data))
    correct_data = (correct_data or follows_summary) and line_sorted
    chart_issues = []
    significant = line_axis_wrong
    grand_total = group == "Bar" and any(label in {"grandtotal", "total"} for label, _ in matrix)
    if not chart:
        chart_issues.append(f"Create the {group.lower()} chart on {location}.")
    else:
        if not correct_type:
            chart_issues.append(f"Use the required {group.lower()} chart type.")
        if line_axis_wrong:
            found = list(dict.fromkeys(str(value) for _, _, cats, _, _, _ in data for value in cats
                                      if value is not None and not re.fullmatch(r"[1-9]\d{3}", category_key(value, group))))
            chart_issues.append(f"Use years on the horizontal axis and separate lines for sales channels. Found {', '.join(found[:5])} on the horizontal axis.")
        elif not line_sorted:
            chart_issues.append("Sort the years in ascending order in the plotted source data.")
        if grand_total:
            correct_data = False
            chart_issues.append("Exclude the Grand Total row from the chart.")
        if group == "Combo":
            allowed = {"c", "h", "m", "l"}
            extra = sorted({label for series in labels for label in series} - allowed)
            repeated = any(len(set(series)) < len(series) for series in labels)
            correct_layers = (len(data) == 2 and
                              {(kind, metric_label(label, {"Units Sold", "Days to Fulfil"})) for kind, label, *_ in data}
                              == {("BarChart", "Units Sold"), ("LineChart", "Days to Fulfil")})
            if not correct_layers:
                chart_issues.append("Plot Units Sold as columns and Average Days to Fulfil as the only line.")
            if extra or repeated:
                message = "Use one horizontal-axis category per priority (C, H, M and L)."
                if extra:
                    message += " Extra categories: " + ", ".join(label.upper() if label else "(blank)" for label in extra) + "."
                if repeated:
                    message += " Priority labels appear more than once."
                chart_issues.append(message)
            axis_ids = {axis.axId for layer in chart._charts if (axis := getattr(layer, "y_axis", None)) is not None}
            secondary = correct_type and len(axis_ids) > 1
            if correct_type and not secondary:
                chart_issues.append("Put the Average Days to Fulfil line on a secondary vertical axis.")
            correct_data = correct_data and correct_layers and not (extra or repeated) and secondary
        extras_explained = grand_total or (group == "Combo" and bool(extra or repeated))
        if expected_positions - matrix.keys():
            chart_issues.append("Fill missing chart values in the source data. Use 0 where a zero count or total is expected.")
        if not correct_data and not line_axis_wrong and (matches != count or unresolved or
                                                        (differences and not extras_explained)):
            chart_issues.append(f"The plotted series or values differ from the required data ({matches}/{count} values match).")
        if not chart.legend:
            chart_issues.append("Add a chart legend.")
    chart_score = (0 if significant else 2 if correct_type and correct_data and chart.legend else
                   1 if chart and (correct_type or matches) else 0)
    yield rubric_item(index+1, chart_score, location, f"{group} chart with the required series, data and legend (task 11)",
                      (chart_refs or "No suitable chart") + f"\nType matches: {correct_type}; legend: {bool(chart and chart.legend)}; {captured} plotted values\n"
                      + "\n".join(differences[:12]), " ".join(chart_issues),
                      "Some chart source values could not be read from saved ranges or caches." if chart and not captured else "")
    title_issues = []
    if not sheet or not similar(sheet.title, target):
        title_issues.append(f"sheet name: expected {target}")
    if not chart or not chart_title(chart.title, cached):
        title_issues.append("chart title: missing")
    for axis, label in (("x_axis", "horizontal/category axis title"), ("y_axis", "vertical/value axis title")):
        if not chart or not chart_title(getattr(getattr(chart, axis, None), "title", None), cached):
            title_issues.append(label)
    if group == "Bar" and chart:
        axes = [getattr(chart, axis, None) for axis in ("x_axis", "y_axis")]
        units = any(getattr(axis, "dispUnits", None) or currency(str(getattr(axis, "numFmt", "")))
                    or currency(chart_title(getattr(axis, "title", None), cached)) for axis in axes)
        if not units:
            title_issues.append("currency or display units")
    yield rubric_item(index+2, bands(title_issues) if chart else 0, location, f"{target} · chart title and both axis titles (task 11)",
                      "; ".join(title_issues) or "Required labels present",
                      ("Correct the following: " + "; ".join(title_issues) + "." if title_issues else "")
                      if chart else "Add the chart and its required labels.",
                      "Visual readability may need instructor review." if chart else "")
    pivot_score, pivot_evidence, review, pivot_feedback = pivot_checks(
        sheet, cached[sheet.title] if sheet else None, group, expected, detail, address if full_table else "",
        labels=category_names,
    )
    yield rubric_item(index+3, pivot_score, location, "PivotTable mirrors the source summary with appropriate value settings (task 12)",
                      pivot_evidence, pivot_feedback, review)



def chart_items(book, cached, detail):
    used = set()
    for group in GROUPS:
        target = f"{group} Chart"
        title = CHARTS[group][0]
        other_titles = [CHARTS[other][0] for other in GROUPS if other != group]
        other_sheets = [f"{other} Chart" for other in GROUPS if other != group]
        expected = summary(detail, group)
        metrics = {field for bucket in expected.values() for field in bucket}
        candidates = []
        for sheet in book:
            named = similar(sheet.title, target)
            other_sheet = any(similar(sheet.title, name) for name in other_sheets)
            for chart in sheet._charts:
                right_title = similar(chart_title(chart.title), title)
                other_title = any(similar(chart_title(chart.title), name) for name in other_titles)
                own_chart = named and chart_type_ok(chart, group)
                belongs_to_sheet = any(similar(sheet.title, f"{other} Chart") and chart_type_ok(chart, other)
                                       for other in GROUPS if other != group)
                if id(chart) in used or belongs_to_sheet or (not own_chart and
                        (other_title or (other_sheet and not right_title))):
                    continue
                matching_series = chart_type_ok(chart, group) and any(
                    metric_label(label, metrics) for _, label, *_ in series_data(chart, cached))
                if named or right_title or matching_series:
                    candidates.append((sheet, chart))
            if named or (not other_sheet and not sheet._charts and sheet is not detail.sheet
                         and hasattr(sheet, "_cells")):
                candidates.append((sheet, None))

        best_rank = (-1,)
        for sheet, chart in candidates:
            items = list(chart_candidate_items(cached, detail, group, expected, sheet, chart))
            if chart is None and not similar(sheet.title, target) and not items[0]["score"]:
                continue
            rank = (sum(item["score"] for item in items), items[1]["score"], items[0]["score"],
                    bool(chart and similar(chart_title(chart.title), title)), similar(sheet.title, target))
            if rank > best_rank:
                best_rank, best_chart, best_items = rank, chart, items
        if best_rank == (-1,):
            yield from chart_candidate_items(cached, detail, group, expected, None, None)
        else:
            if best_chart is not None:
                used.add(id(best_chart))
            yield from best_items

def level(total):
    return "Level 4" if total >= 42 else "Level 3" if total >= 34 else "Level 2" if total >= 26 else "Poor"


def select_detail(book, cached):
    """Score each transaction-sheet candidate as a unit."""
    best = None
    for sheet in book.worksheets:
        detail = Detail(sheet, cached[sheet.title])
        if (len(detail.columns) < 4 or "Country" not in detail.columns
                or not {"Order ID", "Order Date", "Ship Date"} & detail.columns.keys()):
            continue
        items = setup_items(book, detail) + format_items(detail) + list(formula_items(detail))
        rank = (sum(item["score"] for item in items), items[6]["score"],
                sum(item["score"] for item in items[7:]), len(detail.columns),
                len(detail.rows), similar(sheet.title, "Detail"))
        if best is None or rank > best[0]:
            best = rank, detail, items
    if best is None:
        raise ValueError("Could not identify the assignment transaction headers.")
    return best[1], best[2]


def grade(path):
    path = Path(path).resolve()
    result = {"filename": path.name, "source_path": str(path), "version": VERSION}
    try:
        if path.suffix.lower() not in WORKBOOK_SUFFIXES:
            raise ValueError("Select an .xlsx or .xlsm workbook.")
        book, cached = load_pair(path)
        try:
            detail, items = select_detail(book, cached)
            sheet = detail.sheet
            result["detail_sheet"] = sheet.title
            items.extend(chart_items(book, cached, detail))
            total = sum(item["score"] for item in items)
            advisories = []
            if len(book.worksheets) < 5:
                advisories.append(f"Workbook has {len(book.worksheets)} regular worksheets; the instructions require at least five.")
            if (sheet.sheet_view.zoomScale or 100) != 100:
                advisories.append(f"{sheet.title}: worksheet zoom is {sheet.sheet_view.zoomScale}%, expected 100%.")
            markers = sorted(
                (cell for cell in cached[sheet.title]._cells.values()
                 if isinstance(cell.value, str) and cell.value.strip().casefold() == "cats"),
                key=lambda cell: (cell.row, cell.column),
            )
            if markers:
                locations = ", ".join(f"{sheet.title}!{cell.coordinate}" for cell in markers)
                result["marker"] = f"“cats” found in {locations}"
            if not re.search(r"(?:^|_)sales[\W_]*data", path.stem, re.I):
                advisories.append("The instructions ask for a Sales Data filename with the student’s last name and ID.")
            result.update(items=items, total=total, level=level(total), advisories=advisories,
                          status="Review suggested" if advisories or any(item["review"] for item in items) else "Scored")
        finally:
            book.close()
            cached.close()
    except Exception as exc:
        result.update(status="Error", error=f"{type(exc).__name__}: {exc}")
    return result
