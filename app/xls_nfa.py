from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple
from collections import defaultdict

import xlrd
from xlutils.copy import copy as xl_copy

WS = re.compile(r"\s+")


def norm(s: str) -> str:
    return WS.sub(" ", s.strip()).lower()


# Unicode escape needles (avoid terminal encoding issues)
MARK1 = "\u043e\u0441\u043c\u043e\u0442\u0440\u0435\u043b"  # "осмотрел"
MARK2 = "\u043d\u0435\u0444\u0438\u043d\u0430\u043d\u0441"  # "нефинанс"
NAIMEN = "\u043d\u0430\u0438\u043c\u0435\u043d"  # "наимен"


@dataclass(frozen=True)
class TableAnchor:
    sheet_index: int
    marker_row: int  # 0-based
    header_row: int  # 0-based
    cols: Dict[str, int]  # logical field -> col idx (0-based)


# Fields you asked to fill (logical names)
FIELD_YEAR = "year"
FIELD_SERIAL = "serial"
FIELD_CONDITION = "condition"
FIELD_LOCATION = "location"
FIELD_READY = "ready"
FIELD_RESPONSIBLE = "responsible"
FIELD_USER = "user"
FIELD_STATUS = "status"  # internal: status object column (maps from 'ready')

KIND_MAIN = "main"
KIND_STATUS = "status"


def _find_marker(sheet) -> Optional[int]:
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, str):
                t = norm(v)
                if MARK1 in t and MARK2 in t:
                    return r
    return None


def _row_cells_text(sheet, r: int) -> List[Tuple[int, str]]:
    out: List[Tuple[int, str]] = []
    for c in range(sheet.ncols):
        v = sheet.cell_value(r, c)
        if isinstance(v, str):
            t = v.strip()
            if t:
                out.append((c, WS.sub(" ", t)))
    return out


def _is_new_table_header(sheet, r: int) -> bool:
    # "№" or "п/п" and "наимен" in same row
    num = "\u2116"  # №
    pp = "\u043f/\u043f"  # п/п
    has_idx = False
    has_name = False
    for _, t in _row_cells_text(sheet, r):
        tt = norm(t)
        if num in t or pp in tt:
            has_idx = True
        if NAIMEN in tt:
            has_name = True
    return has_idx and has_name


def _is_section_title(sheet, r: int) -> bool:
    # section rows like "1. ...." usually appear in early columns
    for c in range(min(6, sheet.ncols)):
        v = sheet.cell_value(r, c)
        if isinstance(v, str):
            t = norm(v)
            if re.match(r"^\d+\.", t):
                return True
    return False


def _find_header_after(sheet, start_r: int, window: int = 120) -> Optional[Tuple[int, Dict[str, int]]]:
    """
    Returns (header_row, cols_map) for the first table after the marker.
    We locate columns by their positions in the known template relative to header row:
    - col with 'Наименование' header is used as base
    Then read other headers in same row by keyword matching.
    """
    for r in range(start_r, min(sheet.nrows, start_r + window)):
        cells = _row_cells_text(sheet, r)
        if not cells:
            continue
        cols: Dict[str, int] = {}
        # keyword stems (unicode escapes)
        kw_year = "\u0433\u043e\u0434"  # год
        kw_release = "\u0432\u044b\u043f\u0443\u0441\u043a"  # выпуск
        kw_serial = "\u0441\u0435\u0440\u0438\u0439"  # серий
        kw_factory = "\u0437\u0430\u0432\u043e\u0434"  # завод
        kw_condition = "\u0441\u043e\u0441\u0442\u043e\u044f\u043d"  # состояни
        kw_location = "\u043c\u0435\u0441\u0442\u043e\u043d\u0430\u0445\u043e\u0436\u0434"  # местонахожд
        kw_responsible = "\u043e\u0442\u0432\u0435\u0442\u0441\u0442\u0432\u0435\u043d"  # ответствен
        kw_material = "\u043c\u0430\u0442\u0435\u0440\u0438\u0430\u043b"  # материал
        kw_user = "\u043f\u043e\u043b\u044c\u0437\u043e\u0432\u0430\u0442\u0435\u043b"  # пользовател
        kw_status = "\u0441\u0442\u0430\u0442\u0443\u0441"  # статус

        for c, t in cells:
            tt = norm(t)
            if NAIMEN in tt:
                cols["name"] = c
            # Try to map other columns by header keywords
            if (FIELD_YEAR not in cols) and (kw_year in tt) and (kw_release in tt):
                cols[FIELD_YEAR] = c
            if (FIELD_SERIAL not in cols) and ((kw_serial in tt) or (kw_factory in tt)):
                cols[FIELD_SERIAL] = c
            if (FIELD_CONDITION not in cols) and (kw_condition in tt):
                cols[FIELD_CONDITION] = c
            if (FIELD_LOCATION not in cols) and (kw_location in tt):
                cols[FIELD_LOCATION] = c
            if (FIELD_RESPONSIBLE not in cols) and ((kw_responsible in tt) or (kw_material in tt)):
                cols[FIELD_RESPONSIBLE] = c
            if (FIELD_USER not in cols) and (kw_user in tt):
                cols[FIELD_USER] = c
            if (FIELD_STATUS not in cols) and (kw_status in tt):
                cols[FIELD_STATUS] = c
        if "name" in cols and _is_new_table_header(sheet, r):
            return r, cols
    return None


def find_nfa_table_anchors(book: xlrd.book.Book) -> Dict[str, TableAnchor]:
    """
    Finds anchors for:
    - main table (has year/serial/condition/location etc)
    - status table (has responsible/user/status object)
    """
    anchors: Dict[str, TableAnchor] = {}
    for si in range(book.nsheets):
        sh = book.sheet_by_index(si)
        mr = _find_marker(sh)
        if mr is None:
            continue
        # scan for headers after marker; pick by what columns were discovered
        for r in range(mr + 1, sh.nrows):
            hdr = _find_header_after(sh, r, window=1)
            if hdr is None:
                continue
            hr, cols = hdr
            # classify
            if (FIELD_YEAR in cols) and (FIELD_SERIAL in cols) and (FIELD_CONDITION in cols) and (FIELD_LOCATION in cols):
                anchors.setdefault(KIND_MAIN, TableAnchor(sheet_index=si, marker_row=mr, header_row=hr, cols=cols))
            if (FIELD_USER in cols) and (FIELD_RESPONSIBLE in cols) and (FIELD_STATUS in cols):
                anchors.setdefault(KIND_STATUS, TableAnchor(sheet_index=si, marker_row=mr, header_row=hr, cols=cols))
            if KIND_MAIN in anchors and KIND_STATUS in anchors:
                return anchors
        if anchors:
            return anchors
    return anchors


def iter_nfa_rows(book: xlrd.book.Book) -> List[Dict]:
    """
    Parse rows from the first NFA table after the marker.
    Returns a list of dicts: row_index (0-based), name, and current field values.
    """
    anchors = find_nfa_table_anchors(book)
    if not anchors:
        return []

    def parse_table(kind: str, anchor: TableAnchor) -> List[Dict]:
        sh = book.sheet_by_index(anchor.sheet_index)
        name_col = anchor.cols["name"]
        out: List[Dict] = []
        started = False
        for r in range(anchor.header_row + 1, sh.nrows):
            if _is_new_table_header(sh, r) or _is_section_title(sh, r):
                break
            name_v = sh.cell_value(r, name_col)
            name = name_v.strip() if isinstance(name_v, str) else ""
            if name:
                started = True
                item = {
                    "name": WS.sub(" ", name),
                    f"row_index_{kind}": r,
                }
                for f in [FIELD_YEAR, FIELD_SERIAL, FIELD_CONDITION, FIELD_LOCATION, FIELD_RESPONSIBLE, FIELD_USER, FIELD_STATUS]:
                    c = anchor.cols.get(f)
                    if c is None:
                        continue
                    v = sh.cell_value(r, c)
                    item[f] = WS.sub(" ", v.strip()) if isinstance(v, str) else (str(v) if v not in (None, "") else "")
                out.append(item)
            elif started:
                # stop after a small blank gap
                blank_streak = 1
                for rr in range(r + 1, min(sh.nrows, r + 3)):
                    nv = sh.cell_value(rr, name_col)
                    if isinstance(nv, str) and nv.strip():
                        blank_streak = 0
                        break
                    blank_streak += 1
                if blank_streak >= 3:
                    break
        return out

    # Build indices that distinguish одинаковые наименования по порядку (name, occurrence_index)
    merged_by_key: Dict[Tuple[str, int], Dict] = {}

    def index_by_name_occ(rows: List[Dict], kind_label: str) -> Dict[Tuple[str, int], Dict]:
        counters = defaultdict(int)
        idx: Dict[Tuple[str, int], Dict] = {}
        for rec in rows:
            name = rec["name"]
            occ = counters[name]
            counters[name] += 1
            key = (name, occ)
            idx[key] = rec
        return idx

    main_rows = parse_table(KIND_MAIN, anchors[KIND_MAIN]) if KIND_MAIN in anchors else []
    status_rows = parse_table(KIND_STATUS, anchors[KIND_STATUS]) if KIND_STATUS in anchors else []

    main_idx = index_by_name_occ(main_rows, KIND_MAIN)
    status_idx = index_by_name_occ(status_rows, KIND_STATUS)

    all_keys = set(main_idx.keys()) | set(status_idx.keys())
    for key in sorted(all_keys, key=lambda x: (x[0], x[1])):  # deterministic order
        name, _ = key
        rec: Dict = {"name": name}
        if key in main_idx:
            rec.update(main_idx[key])
        if key in status_idx:
            rec.update(status_idx[key])
        merged_by_key[key] = rec

    # Convert status->ready for UI field
    rows: List[Dict] = []
    for (name, occ), rec in merged_by_key.items():
        out = {
            "name": name,
            "year": rec.get(FIELD_YEAR, ""),
            "serial": rec.get(FIELD_SERIAL, ""),
            "condition": rec.get(FIELD_CONDITION, ""),
            "location": rec.get(FIELD_LOCATION, ""),
            "ready": rec.get(FIELD_STATUS, ""),  # map
            "responsible": rec.get(FIELD_RESPONSIBLE, ""),
            "user": rec.get(FIELD_USER, ""),
            "row_index_main": rec.get("row_index_main", None),
            "row_index_status": rec.get("row_index_status", None),
        }
        rows.append(out)
    return rows


def apply_updates_xls(
    xls_bytes: bytes,
    updates_main: Dict[int, Dict[str, str]],
    updates_status: Dict[int, Dict[str, str]],
) -> bytes:
    """
    Update an .xls file in-memory. Keeps formatting by copying via xlutils.
    updates_by_row: {row_index: {field: value}}
    """
    rb = xlrd.open_workbook(file_contents=xls_bytes, formatting_info=True)
    anchors = find_nfa_table_anchors(rb)
    if not anchors:
        return xls_bytes
    wb = xl_copy(rb)
    ws_main = wb.get_sheet(anchors[KIND_MAIN].sheet_index) if KIND_MAIN in anchors else None
    ws_status = wb.get_sheet(anchors[KIND_STATUS].sheet_index) if KIND_STATUS in anchors else None
    # Preserve cell formatting: we restore the original xlwt cell's xf_idx after writing.
    # xlwt stores per-cell formatting as `xf_idx` on the cell object inside row._Row__cells.
    def _get_xf_idx(ws, row: int, col: int) -> Optional[int]:
        row_obj = ws._Worksheet__rows.get(row)  # type: ignore[attr-defined]
        if row_obj is None:
            return None
        cell = row_obj._Row__cells.get(col)  # type: ignore[attr-defined]
        if cell is None:
            return None
        return getattr(cell, "xf_idx", None)

    def _set_xf_idx(ws, row: int, col: int, xf_idx: int) -> None:
        row_obj = ws._Worksheet__rows.get(row)  # type: ignore[attr-defined]
        if row_obj is None:
            return
        cell = row_obj._Row__cells.get(col)  # type: ignore[attr-defined]
        if cell is None:
            return
        setattr(cell, "xf_idx", xf_idx)

    def _apply(ws, anchor: TableAnchor, row_idx: int, field: str, value: str) -> None:
        col = anchor.cols.get(field)
        if col is None:
            return
        old_xf = _get_xf_idx(ws, row_idx, col)
        ws.write(row_idx, col, value)
        if old_xf is not None:
            _set_xf_idx(ws, row_idx, col, old_xf)

    if ws_main is not None and KIND_MAIN in anchors:
        anchor = anchors[KIND_MAIN]
        for row_idx, fields in updates_main.items():
            for field, value in fields.items():
                _apply(ws_main, anchor, row_idx, field, value)

    if ws_status is not None and KIND_STATUS in anchors:
        anchor = anchors[KIND_STATUS]
        for row_idx, fields in updates_status.items():
            for field, value in fields.items():
                _apply(ws_status, anchor, row_idx, field, value)
    import io

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

