"""Scan a spreadsheet and annotate its data quality findings."""
import csv
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from tempfile import TemporaryFile
from shutil import copyfileobj

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.styles import PatternFill

COLORS = {"High": "FFC7CE", "Moderate": "FFEB9C", "Low": "DDEBF7"}
DATE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")
NUMBER = re.compile(r"[+-]?(?:0|[1-9]\d*)(?:\.\d+)?")
AMOUNT = re.compile(r"amount|price|cost|quantity|total|revenue|balance", re.I)


@dataclass(frozen=True)
class Finding:
    severity: str
    sheet: str
    cell: str
    code: str
    message: str


@dataclass
class Report:
    findings: list[Finding]
    _book: Workbook = field(repr=False)
    _source: Path = field(repr=False)

    def __str__(self):
        counts = Counter(f.severity for f in self.findings)
        lines = [" | ".join(f"{s}: {counts[s]}" for s in COLORS)]
        lines.extend(f"[{f.severity}] {f.sheet}!{f.cell} — {f.message}" for f in self.findings)
        return "\n".join(lines)

    def save_review_copy(self, path):
        """Create a new .xlsx review workbook. Existing files are protected."""
        target = Path(path)
        if target.suffix.lower() != ".xlsx" or target.resolve() == self._source:
            raise ValueError("Choose a new .xlsx output path.")
        if target.exists():
            raise FileExistsError(target)
        grouped = defaultdict(list)
        for finding in self.findings:
            ws = self._book[finding.sheet]
            address = finding.cell
            if isinstance(ws[address], MergedCell):
                area = next(r for r in ws.merged_cells.ranges if address in r)
                address = ws.cell(area.min_row, area.min_col).coordinate
            grouped[finding.sheet, address].append(finding)
        # Clone the scan snapshot so multiple exports never accumulate comments.
        with TemporaryFile() as snapshot:
            self._book.save(snapshot)
            snapshot.seek(0)
            book = load_workbook(snapshot)
        for (sheet, address), issues in grouped.items():
            cell = book[sheet][address]
            severity = next(s for s in COLORS if any(i.severity == s for i in issues))
            cell.fill = PatternFill("solid", fgColor=COLORS[severity])
            notes = [f"[{i.severity}] {i.cell}: {i.message}" for i in issues]
            if cell.comment:
                notes.insert(0, f"{cell.comment.author}: {cell.comment.text}")
            cell.comment = Comment("\n".join(notes), "SheetReview")
        if self._source.suffix.lower() == ".xlsm" and book.worksheets:
            # A chart sheet can be the only visible tab, but it has no cells.
            first = next((ws for ws in book.worksheets if ws.sheet_state == "visible"), book.worksheets[0])
            header = first["A1"]
            notice = "Macros were omitted from this .xlsx review copy."
            if header.comment:
                notice = f"{header.comment.author}: {header.comment.text}\n{notice}"
            header.comment = Comment(notice, "SheetReview")
        with TemporaryFile() as output:
            book.save(output)
            output.seek(0)
            with target.open("xb") as dest:
                copyfileobj(output, dest)
        return target


def _open(path):
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return load_workbook(path, keep_vba=False)
    if path.suffix.lower() != ".csv":
        raise ValueError("Supported formats are .csv, .xlsx and .xlsm.")
    book = Workbook()
    ws = book.active
    ws.title = "Data"
    with path.open(encoding="utf-8-sig", newline="") as stream:
        for row_no, row in enumerate(csv.reader(stream, strict=True), 1):
            if len(row) > 16384 or row_no > 1048576:
                raise ValueError("CSV exceeds Excel worksheet limits.")
            for col, value in enumerate(row, 1):
                if len(value) > 32767:
                    raise ValueError(f"Value exceeds Excel cell limit on row {row_no}.")
                cell = ws.cell(row_no, col, value)
                cell.data_type = "s"  # Preserve IDs and literal text, including leading '='.
    return book


def _translated_formula(cell, destination):
    if cell.data_type != "f" or not isinstance(cell.value, str):
        return None
    try:
        return Translator(cell.value, origin=cell.coordinate).translate_formula(destination)
    except (TokenizerError, TranslatorError, ValueError, IndexError):
        # Some Excel syntax (such as spill references) cannot be translated.
        return None


def _check_formula(ws, below, flag):
    # Compare both neighbors as if copied into the middle cell. Leave the
    # first and last records (often totals) and empty cells to other checks.
    cell = ws.cell(below.row - 1, below.column)
    if cell.value is None or (isinstance(cell.value, str) and not cell.value.strip()):
        return
    above = ws.cell(below.row - 2, below.column)
    expected = _translated_formula(above, cell.coordinate)
    if expected is None or expected != _translated_formula(below, cell.coordinate):
        return
    if cell.data_type == "f":
        actual = _translated_formula(cell, cell.coordinate)
        if actual is None or actual == expected:
            return
    flag(cell, "Moderate", "inconsistent_formula",
         f"Check this cell against the formulas in {above.coordinate} and {below.coordinate}.")


def _names(names):
    if isinstance(names, str):
        names = [names]
    return {name.strip().casefold() for name in names}


def _unbounded_brace(text):
    """True when text starts with a {n,} style quantifier with no upper bound."""
    if not text.startswith("{"):
        return False
    end = text.find("}")
    return end > 0 and text[1:end].rstrip().endswith(",")


def _slow_pattern(pattern):
    """True for nested unbounded quantifiers such as (a+)+, which can make
    matching take exponential time on a value that nearly matches."""
    stack = []  # one entry per open group: does it contain an unbounded quantifier?
    i = 0
    while i < len(pattern):
        char = pattern[i]
        if char == "\\":
            i += 2
            continue
        if char == "[":
            i += 1
            if i < len(pattern) and pattern[i] == "^":
                i += 1
            if i < len(pattern) and pattern[i] == "]":
                i += 1
            while i < len(pattern) and pattern[i] != "]":
                i += 2 if pattern[i] == "\\" else 1
            i += 1
            continue
        if char == "(":
            stack.append(False)
        elif char == ")" and stack:
            nested = stack.pop()
            rest = pattern[i + 1:]
            quantified = rest.startswith(("+", "*")) or _unbounded_brace(rest)
            if nested and quantified:
                return True
            if stack and (nested or quantified):
                stack[-1] = True
        elif char in "+*" or (char == "?" and i and pattern[i - 1] != "(") \
                or (char == "{" and _unbounded_brace(pattern[i:])):
            if stack:
                stack[-1] = True
        i += 1
    return False


def _compile_patterns(patterns):
    """Compile column patterns up front, so a bad one fails before scanning."""
    compiled = {}
    for name, pattern in (patterns or {}).items():
        column = str(name).strip().casefold()
        if not isinstance(pattern, str) or not pattern:
            raise ValueError(f"Pattern for column '{name}' must be a non-empty string.")
        if _slow_pattern(pattern):
            raise ValueError(
                f"Pattern for column '{name}' has a nested quantifier such as (a+)+, "
                "which can make matching hang. Rewrite it without nesting quantifiers.")
        try:
            compiled[column] = re.compile(pattern)
        except re.error as error:
            raise ValueError(f"Invalid pattern for column '{name}': {error}.") from error
    return compiled


def scan(path, *, required=(), unique=(), patterns=None, sheet=None):
    """Inspect row-one headers and subsequent records, optionally on one sheet."""
    patterns = _compile_patterns(patterns)
    source = Path(path)
    book = _open(source)
    required, unique = _names(required), _names(unique)
    findings = []
    for ws in ([book[sheet]] if sheet is not None else book.worksheets):
        def flag(cell, severity, code, message):
            findings.append(Finding(severity, ws.title, cell.coordinate, code, message))

        headers = next(ws.iter_rows(min_row=1, max_row=1))
        # CSV fields, including explicit empty fields, are strings. Only the
        # padding added by iter_rows for shorter records has a value of None.
        csv_width = sum(c.value is not None for c in headers) if source.suffix.lower() == ".csv" else 0
        names = [str(c.value).strip().casefold() if c.value is not None else "" for c in headers]
        counts = Counter(names)
        for c, name in zip(headers, names):
            if not name:
                flag(c, "High", "empty_header", "Give this column a name.")
            elif counts[name] > 1:
                flag(c, "High", "duplicate_header", "Give each column a distinct name.")
        for missing in sorted((required | unique | set(patterns)) - set(names)):
            flag(headers[0], "High", "missing_column", f"Add the expected column '{missing}'.")
        seen = defaultdict(dict)
        repeated = set()
        last_record = 1
        for row_no, row in enumerate(ws.iter_rows(min_row=2), 2):
            if all(c.value is None or c.value == "" for c in row):
                continue
            # A gap is only inside the data once another record follows it.
            for gap in range(last_record + 1, row_no):
                flag(ws.cell(gap, 1), "Low", "blank_row", "Review this empty row before import.")
            last_record = row_no
            if csv_width and row[csv_width - 1].value is None:
                width = next(i for i, c in enumerate(row) if c.value is None)
                flag(row[width], "High", "short_row",
                     f"Expected {csv_width} values but found {width}. Check the CSV separators.")
            for c, name in zip(row, names):
                value = c.value
                if value is None or (isinstance(value, str) and not value.strip()):
                    if name in required:
                        flag(c, "High", "required", "Enter the required value.")
                    continue
                if name in unique:
                    key = (type(value), value)
                    previous = seen[c.column].setdefault(key, c)
                    if previous != c:
                        msg = "This value repeats in a column declared unique."
                        if previous.coordinate not in repeated:
                            flag(previous, "High", "unique", msg)
                            repeated.add(previous.coordinate)
                        flag(c, "High", "unique", msg)
                if c.data_type == "f" and row_no >= 4:
                    _check_formula(ws, c, flag)
                if c.data_type == "e":
                    flag(c, "High", "excel_error", "Resolve the Excel error before import.")
                if name in patterns and c.data_type != "f" and isinstance(value, (str, int)) \
                        and not isinstance(value, bool):
                    if not patterns[name].fullmatch(str(value).strip()):
                        flag(c, "Moderate", "pattern_mismatch",
                             f"Value does not match the expected pattern "
                             f"'{patterns[name].pattern}' for this column.")
                if not isinstance(value, str) or c.data_type == "f":
                    continue
                clean = value.strip()
                if clean != value:
                    flag(c, "Low", "whitespace", "Trim leading or trailing whitespace.")
                date = DATE.fullmatch(clean)
                if date:
                    a, b = map(int, date.groups()[:2])
                    if a != b and 1 <= a <= 12 and 1 <= b <= 12:
                        flag(c, "Moderate", "ambiguous_date", "Confirm day/month order or use YYYY-MM-DD.")
                if source.suffix.lower() in {".xlsx", ".xlsm"} and AMOUNT.search(name) and NUMBER.fullmatch(clean):
                    flag(c, "Moderate", "numeric_text", "Review this numeric text and convert to a number if appropriate.")
    return Report(findings, book, source.resolve())
