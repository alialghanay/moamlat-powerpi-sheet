"""
Extract pivot table(s) from a saved Power BI HTML file (no <table> tags) and export one to Excel.

The saved Power BI report uses absolutely positioned <div> elements with ARIA roles
instead of <table>. Each visual pivot table appears inside a container:
    <div class="pivotTableContainer"> ... <div class="pivotTable"> ... </div></div>

Inside we have a grid region:
    <div role="grid" class="interactive-grid innerContainer" aria-rowcount="R" aria-colcount="C"> ...
        <div role="row" aria-rowindex="1"> ... header cells (role=columnheader) ...
        <div role="row" aria-rowindex="2"> ... more headers ...
        <div role="row" aria-rowindex="3"> ... first data row (cells role=gridcell) ...

Cell elements:
    Header: role="columnheader" (text maybe nested in .pivotTableCellWrap)
    Data:   role="gridcell"

This script:
    1. Finds all div.pivotTableContainer occurrences (each is a logical table)
    2. Within each, collects rows in document order by role="row"
    3. Extracts cell text from role=columnheader and role=gridcell children
    4. Normalizes uneven row lengths
    5. Writes the selected table (by index, default 1 == second) to Excel

Usage:
        python extract_second_table.py \
                --html "IPS prod - Power BI Report Server_files/saved_resource.html" \
                --output second_table.xlsx \
                --index 1

Options:
    --index : 0-based index of pivotTableContainer to export.
    --all   : If set, exports every pivot table to separate sheets in one workbook.

Limitations:
    * Formatting / merged headers not reconstructed; each header row kept as-is.
    * Absolutely positioned duplicates or hidden (visually-hidden) headers retained unless --dedupe-headers.
    * If multiple header rows exist, they are stacked at top. You can manually merge later.
"""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

import pandas as pd
from bs4 import BeautifulSoup
import re
import json


def _clean_text(s: str) -> str:
    return ' '.join(s.split()) if s else ''


LEFT_RE = re.compile(r"left:\s*([0-9]+)px")


def _cell_left(style: str | None) -> int:
    if not style:
        return 10**9  # push unknown to end
    m = LEFT_RE.search(style)
    if m:
        try:
            return int(m.group(1))
        except ValueError:
            return 10**9
    return 10**9


def _make_soup(html: str) -> BeautifulSoup:
    # Try robust parsers first, fallback to stdlib parser
    for parser in ("lxml", "html5lib", "html.parser"):
        try:
            return BeautifulSoup(html, parser)
        except Exception:
            continue
    # Last resort
    return BeautifulSoup(html, "html.parser")


def extract_pivot_tables(html: str, dedupe_headers: bool = False, debug: bool = False):
    """Return list of tables, each as list-of-lists (rows)."""
    soup = _make_soup(html)
    # Prefer explicit containers; fallback to any role=grid if none found
    candidates = soup.find_all('div', class_='pivotTableContainer')
    fallback_grids = []
    if not candidates:
        fallback_grids = soup.find_all('div', {'role': 'grid'})
        candidates = fallback_grids

    tables = []
    for cont in candidates:
        grid = cont if cont.get('role') == 'grid' else cont.find('div', {'role': 'grid'})
        if not grid:
            if debug:
                print("[DEBUG] Skipping candidate without grid role")
            continue
        rows_data = []
        for row_div in grid.find_all('div', {'role': 'row'}, recursive=True):
            # Collect ALL descendant cells (not just direct children) to avoid missing nested ones
            # Include rowheader to capture row labels (e.g., bank names) in the first column
            cell_elems = [
                c for c in row_div.find_all('div', recursive=True)
                if c.get('role') in ('columnheader', 'gridcell', 'rowheader')
            ]
            if not cell_elems:
                continue
            # Sort by CSS left position to preserve visual order
            cell_elems.sort(key=lambda c: _cell_left(c.get('style')))
            cells = []
            for cell in cell_elems:
                text = cell.get_text(strip=True)
                if not text:
                    wrap = cell.find(class_='pivotTableCellWrap')
                    if wrap:
                        text = wrap.get_text(strip=True)
                if not text:
                    # sometimes value in aria-label
                    text = cell.get('aria-label', '')
                cells.append(_clean_text(text))
            if cells:
                rows_data.append(cells)
        if debug:
            print(f"[DEBUG] Extracted {len(rows_data)} raw rows from one container")
        if dedupe_headers and rows_data:
            # remove consecutive duplicate rows (common with visually-hidden secondary headers)
            deduped = []
            prev = None
            for r in rows_data:
                if r != prev:
                    deduped.append(r)
                prev = r
            rows_data = deduped
        # normalize width
        width = max((len(r) for r in rows_data), default=0)
        norm = [r + [''] * (width - len(r)) for r in rows_data]
        if norm:
            tables.append(norm)
    return tables


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Extract Power BI pivot tables to Excel")
    p.add_argument("--html", required=True, help="Path to the input HTML file")
    p.add_argument(
        "--output", "-o", default="second_table.xlsx", help="Output Excel file path"
    )
    p.add_argument(
        "--index",
        "-i",
        type=int,
        default=1,
        help="0-based index of pivot table container to export (default 1 for second)",
    )
    p.add_argument(
        "--all",
        action='store_true',
        help="Export all pivot tables into separate sheets instead of a single one",
    )
    p.add_argument(
        "--dedupe-headers",
        action='store_true',
        help="Remove consecutive duplicate header rows",
    )
    p.add_argument(
        "--sheet-name",
        default="Table",
        help="Worksheet name to write inside the Excel file",
    )
    return p.parse_args()


def extract_power_pi_process_sheet(
    html: str | Path,
    index: int = 1,
    export_all: bool = False,
    sheet_name: str = "Table",
    dedupe_headers: bool = False,
):
    """
    Produce payload(s) aligned with PowerPiProcessSheetSerializer from a saved Power BI HTML.

    Inputs:
    - html: path to HTML file or the raw HTML string
    - index: 0-based index of the pivot table to export when export_all is False (default 1 = second)
    - export_all: when True, returns a list of payloads for all tables
    - sheet_name: base title used in payload (Table, Table_2, ...)
    - dedupe_headers: remove consecutive duplicate header rows

    Output:
    - dict payload if a single table is requested, else list[dict]
    """
    # Accept either a filesystem path or raw HTML string.
    # Avoid probing extremely long strings as file paths (can raise OSError: [Errno 63] File name too long).
    html_text: str
    if isinstance(html, Path):
        html_text = html.read_text(encoding="utf-8", errors="ignore")
    elif isinstance(html, str):
        # Heuristic: consider it a path only when it looks like one and exists.
        # Also guard Path() calls with try/except to avoid OSError on very long strings.
        looks_like_path = ("<" not in html) and ("\n" not in html) and (len(html) < 1024)
        if looks_like_path:
            try:
                p = Path(html)
                if p.exists():
                    html_text = p.read_text(encoding="utf-8", errors="ignore")
                else:
                    html_text = html
            except OSError:
                # Fall back to treating it as raw HTML
                html_text = html
        else:
            html_text = html
    else:
        # Unknown type, coerce to string
        html_text = str(html)

    tables_raw = extract_pivot_tables(html_text, dedupe_headers=dedupe_headers)
    if not tables_raw:
        raise ValueError("No pivotTableContainer structures found with role=grid rows")

    if export_all:
        return _tables_to_process_payload(tables_raw, title=sheet_name)

    if index < 0 or index >= len(tables_raw):
        raise IndexError(f"Requested table index {index} out of range. Found {len(tables_raw)} table(s).")

    return _tables_to_process_payload([tables_raw[index]], title=sheet_name)


def main() -> int:
    args = parse_args()
    html_path = Path(args.html)
    if not html_path.exists():
        print(f"ERROR: HTML file not found: {html_path}", file=sys.stderr)
        return 1

    html_text = html_path.read_text(encoding='utf-8', errors='ignore')
    tables_raw = extract_pivot_tables(html_text, dedupe_headers=args.dedupe_headers)
    if not tables_raw:
        print("No pivotTableContainer structures found with role=grid rows")
        return 2

    output_path = Path(args.output)
    if output_path.suffix.lower() == ".json":
        # JSON mode: emit payload(s) aligned with PowerPiProcessSheetSerializer
        try:
            payload = _tables_to_process_payload(
                tables_raw if args.all else [tables_raw[args.index]],
                title=args.sheet_name,
            )
            output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception as e:
            print(f"Failed to write JSON file: {e}", file=sys.stderr)
            return 5
        count = len(payload) if isinstance(payload, list) else 1
        print(f"Exported {count} process payload(s) to {output_path}")
        return 0

    if args.all:
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                for idx, table in enumerate(tables_raw):
                    df = pd.DataFrame(table)
                    sheet = f"Table_{idx+1}"[:31]
                    df.to_excel(writer, sheet_name=sheet, index=False, header=False)
        except Exception as e:
            print(f"Failed to write Excel file: {e}", file=sys.stderr)
            return 5
        print(f"Exported {len(tables_raw)} pivot tables to {output_path}")
        return 0
    else:
        if args.index < 0 or args.index >= len(tables_raw):
            print(
                f"Requested table index {args.index} out of range. Found {len(tables_raw)} table(s)."
            )
            return 4
        table = tables_raw[args.index]
        df = pd.DataFrame(table)
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name=args.sheet_name, index=False, header=False)
        except Exception as e:
            print(f"Failed to write Excel file: {e}", file=sys.stderr)
            return 5
        print(
            f"Exported pivot table {args.index} (rows={len(df)}, cols={len(df.columns)}) to {output_path}"
        )
        return 0


# ---------------------- Serializer-aligned payload building ----------------------

HEADER_KEYS_QTY = ("quantity", "qty", "qnt", "count", "العدد")
HEADER_KEYS_VAL = ("value", "amount", "val", "sum", "total", "القيمة")
ROW_KEYS = ("p2m", "p2p", "m2m")


def _normalize(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (s or "").lower()).strip()


def _build_headers(rows: list[list[str]]) -> list[str]:
    """Build column headers by combining up to the first 2 rows that look like headers."""
    if not rows:
        return []
    # Heuristic: use first row as headers; if the second row has no digits and many texts, append
    h1 = rows[0]
    headers = [str(x) for x in h1]
    if len(rows) > 1:
        has_digits = any(any(ch.isdigit() for ch in cell) for cell in rows[1])
        textish = sum(1 for c in rows[1] if c and not any(ch.isdigit() for ch in c))
        if not has_digits and textish >= max(1, len(rows[1]) // 2):
            # combine: H = H1 + " " + H2
            h2 = rows[1]
            width = max(len(headers), len(h2))
            headers = [
                f"{headers[i] if i < len(headers) else ''} {h2[i] if i < len(h2) else ''}".strip()
                for i in range(width)
            ]
    return headers


def _find_column_indices(headers: list[str]):
    normalized = [_normalize(h) for h in headers]
    qty_idx = None
    val_idx = None
    bank_idx = None
    label_idx = 0  # default row label column
    for i, h in enumerate(normalized):
        if bank_idx is None and ("bank" in h or "البنك" in h or "المصرف" in h):
            bank_idx = i
        if qty_idx is None and any(k in h for k in HEADER_KEYS_QTY):
            qty_idx = i
        if val_idx is None and any(k in h for k in HEADER_KEYS_VAL):
            val_idx = i
        if i == 0 and ("label" in h or "type" in h):
            label_idx = i
    return label_idx, bank_idx, qty_idx, val_idx


def _parse_int(s: str) -> int | None:
    """Parse integers that may include thousands separators (e.g., 19,197 -> 19197)."""
    if s is None:
        return None
    # Remove everything except digits and minus
    cleaned = re.sub(r"[^0-9\-]", "", s)
    if cleaned in ("", "-", None):
        return None
    try:
        return int(cleaned)
    except Exception:
        return None


def _parse_value_to_milli_int(s: str) -> int | None:
    """Parse monetary/decimal strings like '33,697.012' into thousandths as int (33697012).

    Rationale: DB model stores BigInteger; keep three decimal places precision by scaling by 1000.
    """
    if s is None:
        return None
    text = s.strip()
    if not text:
        return None
    # Heuristic: treat comma as thousands and dot as decimal (as observed in sample reports)
    # 1) Remove thousands separators
    text = text.replace(",", "")
    # 2) If decimal point present, scale to milli int; else just append .000
    try:
        if "." in text:
            whole, frac = text.split(".", 1)
            frac = (frac + "000")[:3]  # pad/truncate to 3 decimals
            return int(whole) * 1000 + int(frac)
        else:
            return int(text) * 1000
    except Exception:
        # Fallback: strip non-digits and parse as int (already milli)
        cleaned = re.sub(r"[^0-9]", "", s)
        return int(cleaned) if cleaned else None


def _rows_to_payload(rows: list[list[str]], title: str):
    if not rows:
        raise ValueError("Empty table")
    headers = _build_headers(rows)
    body = rows[1:] if headers else rows
    label_idx, bank_idx, qty_idx, val_idx = _find_column_indices(headers)

    # Detect columnar layout: first header row includes categories (m2m, p2p, p2m)
    heads_norm = [_normalize(h) for h in headers]
    heads_raw_lower = [(h or "").lower() for h in headers]
    has_cols_layout = any("m2m" in h for h in heads_norm) and any("p2p" in h for h in heads_norm) and any("p2m" in h for h in heads_norm)
    if has_cols_layout:
        # Expect columns like: [bank, m2m_qty, m2m_val, p2p_qty, p2p_val, p2m_qty, p2m_val]
        # Some headers may omit the base keyword on qty/val cells; infer by proximity and keywords.
        AR_QTY = "العدد"
        AR_VAL = "القيمة"
        EN_QTY_KEYS = tuple(k for k in HEADER_KEYS_QTY if k.isascii())
        EN_VAL_KEYS = tuple(k for k in HEADER_KEYS_VAL if k.isascii())

        def is_qty(idx: int) -> bool:
            if idx < 0 or idx >= len(heads_norm):
                return False
            return any(k in heads_norm[idx] for k in EN_QTY_KEYS) or (AR_QTY in heads_raw_lower[idx])

        def is_val(idx: int) -> bool:
            if idx < 0 or idx >= len(heads_norm):
                return False
            return any(k in heads_norm[idx] for k in EN_VAL_KEYS) or (AR_VAL in heads_raw_lower[idx])

        bank_col = bank_idx if bank_idx is not None else 0

        def find_group_indices(base_kw: str):
            positions = [i for i, h in enumerate(heads_norm) if base_kw in h]
            if not positions:
                return (None, None)
            # First try: among positions that include base_kw, pick qty/val directly
            q_idx = next((i for i in positions if is_qty(i)), None)
            v_idx = next((i for i in positions if is_val(i)), None)
            if q_idx is not None and v_idx is not None:
                return (q_idx, v_idx)

            # Otherwise, choose an anchor near the first base occurrence right of bank_col
            right_positions = [i for i in positions if i != bank_col and i > bank_col]
            anchor = min(right_positions) if right_positions else positions[0]

            # Prefer value to the right and quantity at anchor/left
            candidate_right = [anchor + 1, anchor + 2]
            candidate_near = [anchor, anchor - 1]
            if q_idx is None:
                q_idx = next((i for i in candidate_near if 0 <= i < len(heads_norm) and is_qty(i)), None)
            if v_idx is None:
                v_idx = next((i for i in candidate_right if 0 <= i < len(heads_norm) and is_val(i)), None)

            # Final fallback: linear scan forward for first qty/val after anchor
            if q_idx is None:
                for i in range(anchor, min(len(heads_norm), anchor + 4)):
                    if is_qty(i):
                        q_idx = i
                        break
            if v_idx is None:
                for i in range(anchor, min(len(heads_norm), anchor + 6)):
                    if is_val(i):
                        v_idx = i
                        break
            # Special-case bank-col anchor for m2m: assume next two are q/v
            if base_kw == "m2m" and bank_col in positions:
                if q_idx is None and bank_col + 1 < len(heads_norm):
                    q_idx = bank_col + 1
                if v_idx is None and bank_col + 2 < len(heads_norm):
                    v_idx = bank_col + 2
            return (q_idx, v_idx)

        m2m_q, m2m_v = find_group_indices("m2m")
        p2p_q, p2p_v = find_group_indices("p2p")
        p2m_q, p2m_v = find_group_indices("p2m")

        results = []
        # Body already excludes header rows; iterate all rows in body
        data_rows = body
        for r in data_rows:
            bank_val = r[bank_col] if bank_col < len(r) else ""
            if not bank_val:
                continue
            def gv(idx):
                # For values use milli-int; for quantities use regular int
                if idx is None or idx >= len(r):
                    return None
                raw = r[idx]
                # Decide based on header keyword at this index
                h = heads_norm[idx] if idx < len(heads_norm) else ""
                if any(k in h for k in HEADER_KEYS_VAL):
                    return _parse_value_to_milli_int(raw)
                return _parse_int(raw)
            payload = {
                "title": title,
                "bank": bank_val,
                "p2m": {"quantity": gv(p2m_q) or 0, "value": gv(p2m_v) or 0},
                "p2p": {"quantity": gv(p2p_q) or 0, "value": gv(p2p_v) or 0},
                "m2m": {"quantity": gv(m2m_q) or 0, "value": gv(m2m_v) or 0},
            }
            results.append(payload)
        return results

    # Fallbacks if missing headers
    if qty_idx is None or val_idx is None:
        # try to find first two numeric columns across body
        numeric_columns = set()
        for r in body:
            for i, c in enumerate(r):
                if _parse_int(c) is not None:
                    numeric_columns.add(i)
        numeric_sorted = sorted(numeric_columns)
        qty_idx = qty_idx if qty_idx is not None else (numeric_sorted[0] if numeric_sorted else None)
        val_idx = val_idx if val_idx is not None else (numeric_sorted[1] if len(numeric_sorted) > 1 else None)

    # Bank name: use first non-empty cell from bank column, else None
    bank_name = None
    if bank_idx is not None:
        for r in body:
            if bank_idx < len(r) and r[bank_idx]:
                bank_name = r[bank_idx]
                break

    result = {
        "title": title,
        "bank": bank_name or "",
        "p2m": {"quantity": 0, "value": 0},
        "p2p": {"quantity": 0, "value": 0},
        "m2m": {"quantity": 0, "value": 0},
    }

    # For each row, if label matches p2m/p2p/m2m, set values
    for r in body:
        label = _normalize(r[label_idx] if label_idx < len(r) else "")
        for key in ROW_KEYS:
            if key in label:
                qv = result[key]
                q = _parse_int(r[qty_idx]) if (qty_idx is not None and qty_idx < len(r)) else None
                v = _parse_value_to_milli_int(r[val_idx]) if (val_idx is not None and val_idx < len(r)) else None
                if q is not None:
                    qv["quantity"] = q
                if v is not None:
                    qv["value"] = v

    return result


def _tables_to_process_payload(tables: list[list[list[str]]], title: str):
    if len(tables) == 1:
        return _rows_to_payload(tables[0], title=title)
    # Flatten lists when _rows_to_payload returns list for columnar layout
    result = []
    for i, t in enumerate(tables):
        item = _rows_to_payload(t, title=f"{title}_{i+1}")
        if isinstance(item, list):
            result.extend(item)
        else:
            result.append(item)
    return result


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
