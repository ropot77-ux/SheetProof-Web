"""Inspect CSV and Excel files without changing the source data."""

from __future__ import annotations

import csv
import codecs
import hashlib
import re
from collections import Counter
from pathlib import Path

from openpyxl.cell import WriteOnlyCell
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

EMAIL_PATTERN = re.compile(
    r"^[A-Z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[A-Z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?\.)+[A-Z]{2,63}$",
    re.IGNORECASE,
)
ISSUE_HEADERS = ["Sheet", "Issue Type", "Row", "Column", "Description", "Value"]
ENCODINGS = ("utf-8-sig", "utf-16", "cp1256", "cp1252", "latin-1")
DELIMITERS = (",", ";", "\t", "|")


def get_excel_sheet_names(file_path: str | Path) -> list[str]:
    """Return worksheet names in workbook order."""
    workbook = load_workbook(file_path, data_only=True, read_only=True)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def read_excel(file_path: str | Path, sheet_names: list[str] | None = None) -> dict[str, list[tuple]]:
    """Read selected worksheets (all by default), preserving their names."""
    workbook = load_workbook(file_path, data_only=True, read_only=True)
    try:
        selected = list(dict.fromkeys(workbook.sheetnames if sheet_names is None else sheet_names))
        unknown = [name for name in selected if name not in workbook.sheetnames]
        if unknown:
            raise ValueError(f"أوراق غير موجودة في الملف: {', '.join(unknown)}")
        if not selected:
            raise ValueError("اختر ورقة واحدة على الأقل للفحص.")
        return {name: list(workbook[name].iter_rows(values_only=True)) for name in selected}
    finally:
        workbook.close()


def _detect_dialect(sample: str) -> csv.Dialect:
    try:
        return csv.Sniffer().sniff(sample, delimiters="".join(DELIMITERS))
    except csv.Error:
        lines = [line for line in sample.splitlines()[:20] if line.strip()]
        delimiter = max(DELIMITERS, key=lambda char: sum(line.count(char) for line in lines))
        if not lines or not any(delimiter in line for line in lines):
            return csv.excel
        return type("DetectedDialect", (csv.excel,), {"delimiter": delimiter})


def read_csv(file_path: str | Path) -> list[list[str]]:
    """Read CSV with common Windows/Arabic encodings and delimiter detection."""
    return list(_iter_csv(file_path))


def _detect_encoding(path: Path) -> str:
    """Validate a candidate encoding in bounded memory before streaming CSV rows."""
    last_decode_error = None
    for encoding in ENCODINGS:
        decoder = codecs.getincrementaldecoder(encoding)(errors="strict")
        try:
            with path.open("rb") as file:
                while chunk := file.read(1024 * 1024):
                    decoder.decode(chunk)
                decoder.decode(b"", final=True)
            return encoding
        except UnicodeDecodeError as error:
            last_decode_error = error
    raise ValueError("تعذر تحديد ترميز CSV. جرّب حفظه بترميز UTF-8.") from last_decode_error


def _iter_csv(file_path: str | Path):
    """Yield parsed CSV rows without retaining the whole source file in memory."""
    path = Path(file_path)
    encoding = _detect_encoding(path)
    try:
        with path.open("r", encoding=encoding, newline="") as file:
            sample = file.read(16384)
            file.seek(0)
            yield from csv.reader(file, dialect=_detect_dialect(sample), strict=True)
    except csv.Error as error:
        raise ValueError(f"تنسيق CSV غير صالح: {error}") from error


def _iter_input(file_path: Path, sheet_names: list[str] | None = None):
    """Yield one input sheet at a time while keeping Excel row access lazy."""
    suffix = file_path.suffix.casefold()
    if suffix == ".csv":
        if sheet_names is not None:
            raise ValueError("تحديد الأوراق متاح لملفات Excel فقط.")
        yield "CSV", _iter_csv(file_path)
        return
    if suffix != ".xlsx":
        raise ValueError("نوع الملف غير مدعوم. اختر ملف Excel بامتداد .xlsx أو CSV.")

    workbook = load_workbook(file_path, data_only=True, read_only=True)
    try:
        selected = list(dict.fromkeys(workbook.sheetnames if sheet_names is None else sheet_names))
        unknown = [name for name in selected if name not in workbook.sheetnames]
        if unknown:
            raise ValueError(f"أوراق غير موجودة في الملف: {', '.join(unknown)}")
        if not selected:
            raise ValueError("اختر ورقة واحدة على الأقل للفحص.")
        for name in selected:
            yield name, workbook[name].iter_rows(values_only=True)
    finally:
        workbook.close()


def normalize(value) -> str:
    """Normalize cell values for blank and duplicate checks."""
    if value is None:
        return ""
    return " ".join(str(value).replace("\u00a0", " ").split()).casefold()


def _is_sheetproof_report(file_path: Path) -> bool:
    """Recognize our report structure without rejecting ordinary workbooks."""
    if file_path.name.startswith("~$") or file_path.suffix.casefold() != ".xlsx":
        return False
    try:
        workbook = load_workbook(file_path, data_only=True, read_only=True)
        try:
            if "_SheetProof" in workbook.sheetnames:
                return True
            if not {"Inspection Report", "Summary"}.issubset(workbook.sheetnames):
                return False
            inspection = workbook["Inspection Report"]
            summary = workbook["Summary"]
            headers = {normalize(value) for value in next(inspection.iter_rows(values_only=True), ())}
            summary_values = [
                normalize(value)
                for row in summary.iter_rows(min_row=1, max_row=3, min_col=1, max_col=2, values_only=True)
                for value in row
            ]
            is_report_table = "issue type" in headers and bool({"row", "row number"} & headers)
            has_sheetproof_brand = any("sheetproof" in value for value in summary_values if value)
            return is_report_table and has_sheetproof_brand
        finally:
            workbook.close()
    except Exception:
        return False


def _read_input(file_path: Path, sheet_names: list[str] | None = None) -> dict[str, list]:
    suffix = file_path.suffix.casefold()
    if suffix == ".xlsx":
        return read_excel(file_path, sheet_names=sheet_names)
    if suffix == ".csv":
        if sheet_names is not None:
            raise ValueError("تحديد الأوراق متاح لملفات Excel فقط.")
        return {"CSV": read_csv(file_path)}
    raise ValueError("نوع الملف غير مدعوم. اختر ملف Excel بامتداد .xlsx أو CSV.")


def _build_issues(rows, sheet_name: str = "") -> tuple[int, list[list]]:
    """Validate a sheet and return its non-empty row count and issue records."""
    rows = iter(rows)
    header_row = next(rows, None)
    if header_row is None or not any(normalize(value) for value in header_row):
        raise ValueError(f"الورقة «{sheet_name}» فارغة أو لا تحتوي على صف عناوين.")

    headers = [str(value).strip() if value is not None else "" for value in header_row]
    issues: list[list] = []
    seen_headers: dict[str, int] = {}
    for index, header in enumerate(headers):
        label = header or f"Column {index + 1}"
        key = normalize(header)
        if not key:
            issues.append([sheet_name, "Missing header", 1, label, "Header cell is empty", ""])
        elif key in seen_headers:
            issues.append([sheet_name, "Duplicate header", 1, label,
                           f"Same header as column {seen_headers[key]}", header])
        else:
            seen_headers[key] = index + 1

    email_columns = [i for i, header in enumerate(headers)
                     if any(term in header.casefold() for term in ("email", "e-mail", "e_mail", "البريد الإلكتروني"))]
    seen_rows: dict[tuple, int] = {}
    seen_emails: dict[tuple[int, str], int] = {}
    total_rows = 0

    for row_number, row in enumerate(rows, start=2):
        values = tuple(row)
        if not any(normalize(value) for value in values):
            continue
        total_rows += 1
        width = max(len(headers), len(values))
        normalized_row = tuple(normalize(values[i] if i < len(values) else None) for i in range(width))
        row_fingerprint = hashlib.sha256(repr(normalized_row).encode("utf-8")).digest()
        if row_fingerprint in seen_rows:
            issues.append([sheet_name, "Duplicate row", row_number, "",
                           f"Duplicate of row {seen_rows[row_fingerprint]}", repr(values)])
        else:
            seen_rows[row_fingerprint] = row_number

        for column_index in range(width):
            value = values[column_index] if column_index < len(values) else None
            header = headers[column_index] if column_index < len(headers) else ""
            column = header or f"Column {column_index + 1}"
            if column_index >= len(headers):
                issues.append([sheet_name, "Unexpected column", row_number, column,
                               "Row has more cells than the header", str(value)])
            elif value is None or not str(value).strip():
                issues.append([sheet_name, "Missing value", row_number, column,
                               "This cell is empty", ""])

        for column_index in email_columns:
            if column_index >= len(values):
                continue
            value = values[column_index]
            if value is None or not str(value).strip():
                continue
            email = str(value).strip()
            column = headers[column_index] or f"Column {column_index + 1}"
            if not EMAIL_PATTERN.fullmatch(email):
                issues.append([sheet_name, "Invalid email", row_number, column,
                               "Email format is invalid", email])
            email_key = (column_index, email.casefold())
            if email_key in seen_emails:
                issues.append([sheet_name, "Duplicate email", row_number, column,
                               f"Duplicate of row {seen_emails[email_key]}", email])
            else:
                seen_emails[email_key] = row_number

    return total_rows, issues


def _safe_cell(value):
    """Prevent values from becoming formulas when a report is opened in Excel."""
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def _write_report(source: Path, results: list[tuple[str, int, list[list]]]) -> Path:
    report = Workbook(write_only=True)
    inspection = report.create_sheet("Inspection Report")
    header_fill = PatternFill("solid", fgColor="17365D")
    header = []
    for value in ISSUE_HEADERS:
        cell = WriteOnlyCell(inspection, value=value)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        header.append(cell)
    inspection.append(header)
    inspection.freeze_panes = "A2"
    for column, width in {"A": 22, "B": 22, "C": 12, "D": 24, "E": 38, "F": 42}.items():
        inspection.column_dimensions[column].width = width
    type_counts: Counter = Counter()
    total_issues = 0
    max_report_issues = 1_048_575
    for _sheet, _row_count, issues in results:
        for issue in issues:
            if total_issues >= max_report_issues:
                report.close()
                raise ValueError("عدد المشكلات يتجاوز سعة ورقة Excel الواحدة (1,048,575 مشكلة).")
            output_row = []
            for value in issue:
                cell = WriteOnlyCell(inspection, value=_safe_cell(value))
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                output_row.append(cell)
            inspection.append(output_row)
            type_counts[issue[1]] += 1
            total_issues += 1
    inspection.auto_filter.ref = f"A1:F{total_issues + 1}"

    summary = report.create_sheet("Summary")
    total_rows = sum(row_count for _sheet, row_count, _issues in results)

    def append_summary(values, heading: bool = False, title: bool = False):
        cells = []
        for value in values:
            cell = WriteOnlyCell(summary, value=value)
            if heading:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="4472C4")
            if title:
                cell.font = Font(bold=True, size=16, color="FFFFFF")
                cell.fill = header_fill
            cells.append(cell)
        summary.append(cells)

    append_summary(["SheetProof Report"], title=True)
    append_summary(["Source File", _safe_cell(source.name)])
    append_summary(["Total Data Rows", total_rows])
    append_summary(["Total Issues", total_issues])
    append_summary(["Sheets Inspected", len(results)])
    summary.append([])
    append_summary(["Worksheet", "Data Rows", "Issues"], heading=True)
    for sheet_name, row_count, issues in results:
        summary.append([_safe_cell(sheet_name), row_count, len(issues)])
    summary.append([])
    append_summary(["Issue Type", "Count"], heading=True)
    for issue_type, count in sorted(type_counts.items()):
        summary.append([issue_type, count])
    summary.column_dimensions["A"].width = 32
    summary.column_dimensions["B"].width = 36
    summary.column_dimensions["C"].width = 16

    base = source.parent / f"{source.stem}_{source.suffix[1:].casefold()}_report.xlsx"
    output = base
    version = 2
    while output.exists():
        output = base.with_name(f"{base.stem}_{version}{base.suffix}")
        version += 1
    try:
        report.save(output)
    finally:
        report.close()
    return output


def inspect_file(file_path: str | Path, sheet_names: list[str] | None = None) -> dict:
    """Inspect a CSV or selected/all Excel worksheets and write a separate report."""
    file_path = Path(file_path).expanduser()
    if not file_path.is_file():
        raise ValueError(f"لم يتم العثور على الملف: {file_path}")
    if file_path.name.startswith("~$"):
        raise ValueError("هذا ملف قفل مؤقت أنشأه Excel. اختر ملف البيانات نفسه.")
    if _is_sheetproof_report(file_path):
        raise ValueError("هذا تقرير سابق من SheetProof. اختر ملف البيانات الأصلي.")

    try:
        results = []
        for sheet_name, rows in _iter_input(file_path, sheet_names=sheet_names):
            row_count, issues = _build_issues(rows, sheet_name)
            results.append((sheet_name, row_count, issues))
        output = _write_report(file_path, results)
    except (PermissionError, OSError) as error:
        raise ValueError(f"تعذر فتح الملف أو حفظ التقرير. تحقق من الصلاحيات وإمكانية الكتابة. التفاصيل: {error}") from error
    except (csv.Error, UnicodeError) as error:
        raise ValueError(f"تعذر قراءة الملف. تحقق من تنسيقه وترميزه. التفاصيل: {error}") from error
    except ValueError:
        raise
    except Exception as error:
        raise ValueError(f"تعذر معالجة الملف. قد يكون تالفاً أو بتنسيق غير صالح. التفاصيل: {error}") from error

    total_rows = sum(row_count for _sheet, row_count, _issues in results)
    issues = [issue for _sheet, _row_count, sheet_issues in results for issue in sheet_issues]
    print(f"\n===== SheetProof =====\nSource file: {file_path.name}\nWorksheets: {len(results)}\nData rows: {total_rows}\nTotal issues: {len(issues)}\nReport saved: {output}\nOriginal file was not modified.")
    return {"source": file_path, "report": output, "total_rows": total_rows,
            "total_issues": len(issues), "issues": issues,
            "sheets": [{"name": name, "total_rows": count, "total_issues": len(items)}
                       for name, count, items in results]}


