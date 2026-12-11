"""Read original PCSPF formats and write portable, value-only result workbooks."""

from contextlib import contextmanager
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "PCSPF_v1_0_US_Operations_Toolkit_QA_Corrected.xlsx"
DOCUMENTS = {
    "Technical validation report (PDF)": ROOT / "PCSPF_v1.0_Technical_Validation_Report.pdf",
    "User and implementation guide (PDF)": ROOT / "PCSPF_v1_0_User_and_Implementation_Guide_EN.pdf",
    "Technical validation report (DOCX)": ROOT / "PCSPF_v1.0_Technical_Validation_Report.docx",
    "Corrected Excel workbook (XLSX)": SOURCE,
    "Original project README (Markdown)": ROOT / "README.md",
}
TX_FIELDS = (
    "shipment_id service_date commodity asset_id quantity_tons load_ticket_id invoice_ref_base "
    "invoice_ref_alt arrival departure_base departure_alt quoted_rate billed_revenue material_cost "
    "freight_cost other_direct_cost fuel_liters equipment_hours invoice_date due_date paid_date source_note"
).split()
EQ_FIELDS = (
    "record_id period_start asset_id equipment_class productive_hours idle_hours "
    "fuel_liters tons_handled fuel_rate other_variable_cost note"
).split()
TX_OUTPUTS = (
    "match_base match_alt base_minutes alt_minutes expected_revenue pricing_variance direct_cost "
    "contribution margin fuel_lph fuel_gph collection_days days_past_due receivable_status "
    "integrity delta_minutes id_status"
).split()
EQ_OUTPUTS = "total_hours utilization fuel_lph fuel_gph fuel_cost fuel_cost_per_ton integrity".split()
MAX_ROWS = 50_000
MAX_UPLOAD_BYTES = 15 * 1024**2


@contextmanager
def open_workbook(source=SOURCE, *, data_only=False):
    book = load_workbook(source, read_only=True, data_only=data_only, keep_links=False)
    try:
        yield book
    finally:
        book.close()


def input_value(cell):
    value = cell.value
    if cell.data_type == "f":
        raise ValueError("The input columns must contain values. Paste formulas as values before importing.")
    if isinstance(value, datetime):
        return value.isoformat(sep=" ") if value.time() != datetime.min.time() else value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return "" if value is None else str(value)


def read_ledger(book, title, fields, original_header):
    if title not in book.sheetnames:
        raise ValueError(f"Missing {title} sheet.")
    sheet = book[title]
    first_row = next(sheet.iter_rows(min_row=1, max_row=1, max_col=len(fields), values_only=True), ())
    if list(first_row) == fields:
        start = 2
    else:
        header = next(sheet.iter_rows(min_row=6, max_row=6, max_col=len(fields), values_only=True), ())
        if header != original_header:
            raise ValueError(f"{title} headers must match the original PCSPF workbook or the app template.")
        start = 7
    sheet.reset_dimensions()
    rows = []
    for row in sheet.iter_rows(min_row=start, max_col=len(fields)):
        if not any(cell.value is not None for cell in row):
            continue
        if len(rows) >= MAX_ROWS:
            raise ValueError(f"{title} exceeds {MAX_ROWS:,} input records.")
        rows.append([input_value(cell) for cell in row])
    return pd.DataFrame(rows, columns=fields)


def ledger_layout():
    with open_workbook() as book:
        for title, fields in (("TRANSACTIONS", TX_FIELDS), ("EQUIPMENT LOG", EQ_FIELDS)):
            header = next(book[title].iter_rows(min_row=6, max_row=6, max_col=len(fields), values_only=True))
            yield title, fields, header


def read_inputs(content=None):
    source = SOURCE if content is None else BytesIO(content)
    if content is not None:
        if len(content) > MAX_UPLOAD_BYTES:
            raise ValueError("Workbook exceeds 15 MiB.")
        try:
            with ZipFile(source) as archive:
                if sum(part.file_size for part in archive.infolist()) > 100 * 1024**2:
                    raise ValueError("Unpacked workbook exceeds 100 MiB.")
        except BadZipFile as error:
            raise ValueError("The uploaded file is not a valid XLSX workbook.") from error
        source.seek(0)
    try:
        with open_workbook(source) as book:
            return tuple(read_ledger(book, *layout) for layout in ledger_layout())
    except (BadZipFile, InvalidFileException, KeyError, SyntaxError, OSError) as error:
        raise ValueError("The XLSX workbook could not be read.") from error


def write_tables(tables):
    """Write literal strings even when an input begins with an Excel formula marker."""
    book = Workbook(write_only=True)
    book.properties.creator = "Ricardo Lopes Wiest"
    for name, table in tables.items():
        sheet = book.create_sheet(name)
        sheet.freeze_panes = "A2"
        sheet.append(table.columns.tolist())
        for row in table.itertuples(index=False, name=None):
            sheet.append([excel_value(sheet, value) for value in row])
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def excel_value(sheet, value):
    from openpyxl.cell import WriteOnlyCell

    if pd.isna(value):
        return None
    if isinstance(value, str):
        cell = WriteOnlyCell(sheet, value=value)
        cell.data_type = "s"
        return cell
    return value


def source_text():
    """Expose the original worksheet notes, controls and definitions in the web app."""
    with open_workbook() as book:
        return {name: list(book[name].values) for name in (
            "START HERE", "CONTROL", "QA TESTS", "DATA DICTIONARY", "TECHNICAL NOTES", "CHANGE LOG"
        )}


def formula_reference():
    """List each distinct formula layout using the first row in repeated ranges."""
    ranges = {
        "DASHBOARD": [(6, 6), (12, 23)], "TRANSACTIONS": [(7, 7)],
        "EQUIPMENT LOG": [(7, 7)], "COST MODEL": [(7, 7), (12, 12)],
        "DISPATCH ANALYSIS": [(7, 7), (12, 12)], "RECEIVABLES": [(7, 7), (11, 16)],
        "QA TESTS": [(7, 19), (22, 22)],
    }
    with open_workbook() as book:
        return pd.DataFrame(
            (name, cell.coordinate, cell.value)
            for name, blocks in ranges.items()
            for start, end in blocks
            for row in book[name].iter_rows(min_row=start, max_row=end)
            for cell in row if cell.data_type == "f"
        ).set_axis(["Worksheet", "Cell", "Excel formula"], axis=1)
