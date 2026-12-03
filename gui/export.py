"""Export scan and classification results to a new Excel workbook."""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from gui.classification import Classification

STATUS_LT = {
    "in_customs": "Muitinama",
    "shipped": "Gabenama",
    "ready_to_ship": "Paruošta išvežti",
    "unknown": "Nežinoma",
}
STATUS_FILL = {
    "in_customs": "FDE68A",     # amber: someone may need to act
    "shipped": "BBF7D0",        # green
    "ready_to_ship": "BFDBFE",  # blue
    "unknown": "E5E7EB",        # grey
    "failed": "FECACA",         # red
}
HEADERS = ("PO", "LINE", "Statusas", "Status code", "Laiškų", "Pokalbių",
           "Paskutinis laiškas", "Paskutinio laiško tema", "Paskutinis siuntėjas", "Pastaba")
WIDTHS = (12, 7, 18, 14, 8, 10, 19, 60, 32, 50)


def default_export_path(source_path):
    source = Path(source_path)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    return source.with_name(f"{source.stem}_statusai_{stamp}.xlsx")


def _received(value):
    try:
        return datetime.fromisoformat(value).replace(tzinfo=None)
    except (TypeError, ValueError):
        return value


def _row(order, outcome):
    emails = order.get("emails") or []
    last = max(emails, key=lambda e: e["received_at"]) if emails else None
    conversations = order.get("conversations")
    conversation_count = len(conversations) if conversations is not None else (1 if emails else 0)

    if isinstance(outcome, Classification):
        status, code, note = STATUS_LT.get(outcome.status, outcome.status), outcome.status, ""
    elif isinstance(outcome, str):
        status, code, note = "Klaida", "failed", outcome
    elif not emails:
        status, code, note = "", "", "Laiškų nerasta"
    else:
        status, code, note = "", "", "Neklasifikuota"

    return [
        order.get("PO"),
        order.get("LINE"),
        status,
        code,
        len(emails),
        conversation_count,
        _received(last["received_at"]) if last else None,
        last["subject"] if last else "",
        last["sender"] if last else "",
        note,
    ], code


def export_results(path, results, classifications, *, source_path=None, model_name=None):
    """Write one row per PO/LINE. classifications maps row index -> Classification or error text."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Statusai"
    sheet.append(HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")

    counts = {}
    for index, order in enumerate(results):
        values, code = _row(order, classifications.get(index))
        sheet.append(values)
        counts[code or "-"] = counts.get(code or "-", 0) + 1
        excel_row = sheet.max_row
        sheet.cell(excel_row, 7).number_format = "yyyy-mm-dd hh:mm"
        if code in STATUS_FILL:
            fill = PatternFill("solid", fgColor=STATUS_FILL[code])
            sheet.cell(excel_row, 3).fill = fill

    for column, width in enumerate(WIDTHS, 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(sheet.max_row, 1)}"

    info = workbook.create_sheet("Info")
    info.append(["Eksportuota", datetime.now().replace(microsecond=0)])
    info.append(["Šaltinio failas", str(source_path or "")])
    info.append(["Modelis", model_name or "—"])
    info.append(["Eilučių", len(results)])
    for code, label in [*STATUS_LT.items(), ("failed", "Klaida"), ("-", "Be statuso")]:
        info.append([label, counts.get(code, 0)])
    info.column_dimensions["A"].width = 18
    info.column_dimensions["B"].width = 60
    info["B1"].number_format = "yyyy-mm-dd hh:mm"

    workbook.save(path)
    return Path(path)
