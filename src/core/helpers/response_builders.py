from __future__ import annotations

from django.http import HttpResponse

from io import BytesIO, StringIO
from typing import Iterable, Optional


HEADERS = [
    "id",
    "title",
    "bank",
    "p2m_qty",
    "p2m_val",
    "p2p_qty",
    "p2p_val",
    "m2m_qty",
    "m2m_val",
]


def _fmt_val(v: Optional[int]) -> Optional[str]:
    """Format milli-int value (stored x1000) as a string with 3 decimals."""
    return f"{(v or 0) / 1000:.3f}" if v is not None else None


def _row_from_obj(obj) -> list:
    bank_name = getattr(getattr(obj, "bank_name", None), "name", None)
    p2m = getattr(obj, "p2m", None)
    p2p = getattr(obj, "p2p", None)
    m2m = getattr(obj, "m2m", None)
    return [
        getattr(obj, "id", None),
        getattr(obj, "title", None),
        bank_name,
        getattr(p2m, "quantity", None),
        _fmt_val(getattr(p2m, "value", None)),
        getattr(p2p, "quantity", None),
        _fmt_val(getattr(p2p, "value", None)),
        getattr(m2m, "quantity", None),
        _fmt_val(getattr(m2m, "value", None)),
    ]


def build_powerpi_process_sheets_response(
    created: Iterable[object],
    errors: Optional[list[str]] = None,
    filename_xlsx: str = "powerpi_process_sheets.xlsx",
    filename_csv: str = "powerpi_process_sheets.csv",
) -> HttpResponse:
    """Build an HttpResponse containing an Excel (.xlsx) summary for created objects.

    Falls back to CSV if openpyxl is unavailable.
    Attaches any errors in an 'X-Import-Errors' header (truncated to 2000 chars).
    """
    rows = [_row_from_obj(obj) for obj in created]

    try:
        from openpyxl import Workbook  # type: ignore

        wb = Workbook()
        ws = wb.active
        ws.title = "ProcessSheets"
        ws.append(HEADERS)
        for row in rows:
            ws.append(row)

        stream = BytesIO()
        wb.save(stream)
        stream.seek(0)
        resp = HttpResponse(
            stream.read(),
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        resp["Content-Disposition"] = f"attachment; filename={filename_xlsx}"
    except ImportError:
        import csv

        s = StringIO()
        writer = csv.writer(s)
        writer.writerow(HEADERS)
        writer.writerows(rows)
        data = s.getvalue().encode("utf-8")
        resp = HttpResponse(data, content_type="text/csv; charset=utf-8")
        resp["Content-Disposition"] = f"attachment; filename={filename_csv}"

    if errors:
        resp["X-Import-Errors"] = "; ".join(errors)[:2000]

    return resp
