"""Small helpers shared by the steps: workbook properties, header styling, table reading."""
import datetime as dt

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

AUTHOR = "Julian Chang"
HEAD_FILL = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF")


def new_workbook():
    wb = Workbook()
    return wb


def save(wb, path):
    """Save with only the author name in the file properties."""
    p = wb.properties
    p.creator = AUTHOR
    p.lastModifiedBy = AUTHOR
    for field in ("title", "subject", "description", "keywords", "category", "identifier", "language"):
        setattr(p, field, None)
    wb.save(path)


def header(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def widths(ws, mapping):
    for letter, w in mapping.items():
        ws.column_dimensions[letter].width = w


def read_table(path):
    """First sheet, first row = headers. Returns (headers, list of dict rows)."""
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    head = [str(h).strip() if h is not None else "" for h in rows[0]]
    data = [dict(zip(head, r)) for r in rows[1:] if any(v not in (None, "") for v in r)]
    return head, data


def as_date(v):
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return dt.datetime.strptime(str(v).strip()[:10], "%Y-%m-%d").date()


def as_dt(v):
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v
    return dt.datetime.strptime(str(v).strip()[:16], "%Y-%m-%d %H:%M")


def page_fit(ws, area=None, landscape=True):
    """One page per sheet when printed or converted to PDF."""
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if area:
        ws.print_area = area
