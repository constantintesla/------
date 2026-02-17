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
MARK_READY = "\u0440\u0435\u0437\u0443\u043b\u044c\u0442\u0430\u0442\u0435"  # "результате"
MARK_READY2 = "\u043e\u043f\u0440\u0435\u0434\u0435\u043b\u0435\u043d\u0430"  # "определена"
MARK_COMMISSION = "\u043a\u043e\u043c\u0438\u0441\u0441\u0438\u0435\u0439"  # "комиссией"
MARK_COMMISSION2 = "\u043e\u043f\u0440\u0435\u0434\u0435\u043b\u0435\u043d\u043e"  # "определено"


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
FIELD_STATUS_OBJECT = "status_object"  # Статус объекта из таблицы комиссии (Используется/Не используется)

KIND_MAIN = "main"
KIND_STATUS = "status"
KIND_READY = "ready"  # Таблица готовности после "В результате осмотра было определена готовность к использованию:"


def _find_marker(sheet) -> Optional[int]:
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, str):
                t = norm(v)
                if MARK1 in t and MARK2 in t:
                    return r
    return None


def _find_ready_marker(sheet) -> Optional[int]:
    """Находит строку с текстом 'В результате осмотра было определена готовность к использованию:'"""
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, str):
                t = norm(v)
                if MARK_READY in t and MARK_READY2 in t:
                    return r
    return None


def _find_commission_marker(sheet) -> Optional[int]:
    """Находит строку с текстом 'Комиссией было определено:'"""
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, str):
                t = norm(v)
                if MARK_COMMISSION in t and MARK_COMMISSION2 in t:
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
        kw_ready = "\u0433\u043e\u0442\u043e\u0432"  # готов
        kw_usage = "\u0438\u0441\u043f\u043e\u043b\u044c\u0437\u043e\u0432\u0430\u043d"  # использован
        kw_absence = "\u043e\u0442\u0441\u0443\u0442\u0441\u0442\u0432"  # отсутств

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
            # НЕ ищем FIELD_RESPONSIBLE в основной таблице - там "Материально ответственное лицо", 
            # которое отличается от "Ответственный" в таблице готовности/статуса
            if (FIELD_USER not in cols) and (kw_user in tt):
                cols[FIELD_USER] = c
            # Ищем колонку статуса объекта (только слово "статус", без готовности)
            if (FIELD_STATUS not in cols) and (kw_status in tt):
                cols[FIELD_STATUS] = c
        if "name" in cols and _is_new_table_header(sheet, r):
            return r, cols
    return None


def _find_header_after_ready(sheet, start_r: int, window: int = 120) -> Optional[Tuple[int, Dict[str, int]]]:
    """
    Ищет таблицу готовности после маркера "В результате осмотра было определена готовность к использованию:".
    В этой таблице ищет колонку "Готовность к использованию/отсутствие".
    """
    for r in range(start_r, min(sheet.nrows, start_r + window)):
        cells = _row_cells_text(sheet, r)
        if not cells:
            continue
        cols: Dict[str, int] = {}
        kw_ready = "\u0433\u043e\u0442\u043e\u0432"  # готов
        kw_usage = "\u0438\u0441\u043f\u043e\u043b\u044c\u0437\u043e\u0432\u0430\u043d"  # использован
        kw_absence = "\u043e\u0442\u0441\u0443\u0442\u0441\u0442\u0432"  # отсутств
        kw_responsible = "\u043e\u0442\u0432\u0435\u0442\u0441\u0442\u0432\u0435\u043d"  # ответствен
        kw_material = "\u043c\u0430\u0442\u0435\u0440\u0438\u0430\u043b"  # материал
        kw_face = "\u043b\u0438\u0446\u043e"  # лицо
        kw_user = "\u043f\u043e\u043b\u044c\u0437\u043e\u0432\u0430\u0442\u0435\u043b"  # пользовател

        for c, t in cells:
            tt = norm(t)
            if NAIMEN in tt:
                cols["name"] = c
            # Ищем "Ответственный" БЕЗ "материал" и "лицо" (чтобы не путать с "Материально ответственное лицо")
            if (FIELD_RESPONSIBLE not in cols) and (kw_responsible in tt) and (kw_material not in tt) and (kw_face not in tt):
                cols[FIELD_RESPONSIBLE] = c
            if (FIELD_USER not in cols) and (kw_user in tt):
                cols[FIELD_USER] = c
            # Ищем колонку готовности к использованию/отсутствие
            if (FIELD_STATUS not in cols) and (
                (kw_ready in tt) or 
                (kw_ready in tt and kw_usage in tt) or
                (kw_ready in tt and kw_absence in tt) or
                (kw_usage in tt and kw_absence in tt)
            ):
                cols[FIELD_STATUS] = c
        if "name" in cols and _is_new_table_header(sheet, r):
            return r, cols
    return None


def _find_header_after_status(sheet, start_r: int, window: int = 120) -> Optional[Tuple[int, Dict[str, int]]]:
    """
    Ищет таблицу статуса после маркера "Комиссией было определено:".
    В этой таблице ищет колонку "Ответственный" (БЕЗ "материал" и "лицо").
    """
    for r in range(start_r, min(sheet.nrows, start_r + window)):
        cells = _row_cells_text(sheet, r)
        if not cells:
            continue
        cols: Dict[str, int] = {}
        kw_responsible = "\u043e\u0442\u0432\u0435\u0442\u0441\u0442\u0432\u0435\u043d"  # ответствен
        kw_material = "\u043c\u0430\u0442\u0435\u0440\u0438\u0430\u043b"  # материал
        kw_face = "\u043b\u0438\u0446\u043e"  # лицо
        kw_user = "\u043f\u043e\u043b\u044c\u0437\u043e\u0432\u0430\u0442\u0435\u043b"  # пользовател
        kw_status = "\u0441\u0442\u0430\u0442\u0443\u0441"  # статус

        for c, t in cells:
            tt = norm(t)
            if NAIMEN in tt:
                cols["name"] = c
            # Ищем "Ответственный" БЕЗ "материал" и "лицо" (чтобы не путать с "Материально ответственное лицо")
            if (FIELD_RESPONSIBLE not in cols) and (kw_responsible in tt) and (kw_material not in tt) and (kw_face not in tt):
                cols[FIELD_RESPONSIBLE] = c
            if (FIELD_USER not in cols) and (kw_user in tt):
                cols[FIELD_USER] = c
            # Ищем колонку статуса объекта (только слово "статус", без готовности)
            if (FIELD_STATUS not in cols) and (kw_status in tt):
                cols[FIELD_STATUS] = c
        if "name" in cols and _is_new_table_header(sheet, r):
            return r, cols
    return None


def find_nfa_table_anchors(book: xlrd.book.Book) -> Dict[str, TableAnchor]:
    """
    Finds anchors for:
    - main table (has year/serial/condition/location etc)
    - ready table (has responsible/user/ready column) - таблица готовности после "В результате осмотра..."
    - status table (has responsible/user, но БЕЗ колонки готовности) - таблица статуса после "Комиссией было определено:"
    """
    anchors: Dict[str, TableAnchor] = {}
    for si in range(book.nsheets):
        sh = book.sheet_by_index(si)
        mr = _find_marker(sh)
        if mr is None:
            continue
        
        # Ищем маркер для таблицы готовности
        ready_mr = _find_ready_marker(sh)
        # Ищем маркер для таблицы статуса (комиссией)
        commission_mr = _find_commission_marker(sh)
        
        # Ищем основную таблицу
        for r in range(mr + 1, sh.nrows):
            hdr = _find_header_after(sh, r, window=1)
            if hdr is None:
                continue
            hr, cols = hdr
            if (FIELD_YEAR in cols) and (FIELD_SERIAL in cols) and (FIELD_CONDITION in cols) and (FIELD_LOCATION in cols):
                anchors.setdefault(KIND_MAIN, TableAnchor(sheet_index=si, marker_row=mr, header_row=hr, cols=cols))
                break
        
        # Ищем таблицу готовности после маркера готовности
        if ready_mr is not None:
            for r in range(ready_mr + 1, sh.nrows):
                hdr = _find_header_after_ready(sh, r, window=1)
                if hdr is None:
                    continue
                hr, cols = hdr
                # Таблица готовности: должна иметь колонку готовности (FIELD_STATUS)
                # user и responsible опциональны (могут быть пустыми)
                if FIELD_STATUS in cols:
                    anchors.setdefault(KIND_READY, TableAnchor(sheet_index=si, marker_row=ready_mr, header_row=hr, cols=cols))
                    break
        
        # Ищем таблицу статуса после маркера комиссии (БЕЗ колонки готовности)
        if commission_mr is not None:
            for r in range(commission_mr + 1, sh.nrows):
                hdr = _find_header_after_status(sh, r, window=1)
                if hdr is None:
                    continue
                hr, cols = hdr
                # Таблица статуса: должна иметь user и responsible
                # (колонка статуса объекта может быть, но она не используется для поля ready)
                # Убираем проверку FIELD_STATUS not in cols, так как колонка "Статус объекта" может быть
                if (FIELD_USER in cols) and (FIELD_RESPONSIBLE in cols):
                    anchors.setdefault(KIND_STATUS, TableAnchor(sheet_index=si, marker_row=commission_mr, header_row=hr, cols=cols))
                    break
        
        # Если не нашли таблицу готовности, но нашли таблицу статуса с колонкой статуса - используем её как готовность
        # (для обратной совместимости со старыми файлами)
        if KIND_READY not in anchors and KIND_STATUS in anchors:
            status_anchor = anchors[KIND_STATUS]
            if FIELD_STATUS in status_anchor.cols:
                # Проверяем, что это не таблица комиссии
                if commission_mr is None or status_anchor.marker_row != commission_mr:
                    anchors[KIND_READY] = status_anchor
        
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
                # Для таблицы статуса (комиссией) FIELD_STATUS означает "Статус объекта"
                if kind == KIND_STATUS and FIELD_STATUS in anchor.cols:
                    item[FIELD_STATUS_OBJECT] = item.get(FIELD_STATUS, "")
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
    ready_rows = parse_table(KIND_READY, anchors[KIND_READY]) if KIND_READY in anchors else []
    status_rows = parse_table(KIND_STATUS, anchors[KIND_STATUS]) if KIND_STATUS in anchors else []

    main_idx = index_by_name_occ(main_rows, KIND_MAIN)
    ready_idx = index_by_name_occ(ready_rows, KIND_READY)
    status_idx = index_by_name_occ(status_rows, KIND_STATUS)

    # Объединяем ready и status индексы для responsible и user
    # ready используется для поля ready, status - для других полей статуса
    all_keys = set(main_idx.keys()) | set(ready_idx.keys()) | set(status_idx.keys())
    for key in sorted(all_keys, key=lambda x: (x[0], x[1])):  # deterministic order
        name, _ = key
        rec: Dict = {"name": name}
        if key in main_idx:
            rec.update(main_idx[key])
        # Приоритет: ready для поля ready, иначе status
        if key in ready_idx:
            rec.update(ready_idx[key])
        elif key in status_idx:
            rec.update(status_idx[key])
        merged_by_key[key] = rec

    # Convert status->ready for UI field
    rows: List[Dict] = []
    for (name, occ), rec in merged_by_key.items():
        row_index_main = rec.get("row_index_main")
        
        # Поле ready берется из таблицы готовности (KIND_READY)
        ready_value = ""
        row_index_ready = None
        if (name, occ) in ready_idx:
            ready_rec = ready_idx[(name, occ)]
            ready_value = ready_rec.get(FIELD_STATUS, "")
            row_index_ready = ready_rec.get("row_index_ready", None)
        
        # Если row_index_ready не установлен, используем row_index_main
        # Это позволяет редактировать поле ready даже если таблица готовности не найдена или строка еще не создана
        if row_index_ready is None and row_index_main is not None:
            row_index_ready = row_index_main
        
        # responsible и user могут быть в любой из таблиц
        # Приоритет: сначала из таблицы статуса (комиссией), потом из таблицы готовности
        responsible_value = ""
        user_value = ""
        status_object_value = ""
        row_index_status = None
        
        # Сначала пытаемся взять из таблицы статуса (комиссией было определено)
        if (name, occ) in status_idx:
            status_rec = status_idx[(name, occ)]
            responsible_value = status_rec.get(FIELD_RESPONSIBLE, "")
            user_value = status_rec.get(FIELD_USER, "")
            # Статус объекта из таблицы комиссии
            status_object_value = status_rec.get(FIELD_STATUS_OBJECT, "")
            # Используем row_index_status из таблицы статуса
            row_index_status = status_rec.get("row_index_status", None)
        
        # Если не нашли в таблице статуса, берем из таблицы готовности
        if (name, occ) in ready_idx:
            ready_rec = ready_idx[(name, occ)]
            # Берем из таблицы готовности только если в таблице статуса не было данных
            if not responsible_value:
                responsible_value = ready_rec.get(FIELD_RESPONSIBLE, "")
            if not user_value:
                user_value = ready_rec.get(FIELD_USER, "")
            # Используем row_index_ready для responsible и user, если row_index_status еще не установлен
            if row_index_status is None:
                row_index_status = ready_rec.get("row_index_ready", None)
        
        # Fallback логика: всегда устанавливаем row_index_status, чтобы поля были редактируемыми
        if row_index_status is None:
            # Приоритет 1: если таблица статуса найдена, используем row_index_main (строки должны совпадать)
            if KIND_STATUS in anchors and row_index_main is not None:
                row_index_status = row_index_main
            # Приоритет 2: если таблица готовности найдена, используем row_index_ready
            elif KIND_READY in anchors and row_index_ready is not None:
                row_index_status = row_index_ready
            # Приоритет 3: используем row_index_main (всегда доступен, если есть основная таблица)
            elif row_index_main is not None:
                row_index_status = row_index_main
        
        out = {
            "name": name,
            "year": rec.get(FIELD_YEAR, ""),
            "serial": rec.get(FIELD_SERIAL, ""),
            "condition": rec.get(FIELD_CONDITION, ""),
            "location": rec.get(FIELD_LOCATION, ""),
            "ready": ready_value,
            "responsible": responsible_value,
            "user": user_value,
            "status_object": status_object_value,  # Статус объекта из таблицы комиссии
            "row_index_main": rec.get("row_index_main", None),
            "row_index_ready": row_index_ready,  # Индекс строки в таблице готовности (для ready)
            "row_index_status": row_index_status,  # Индекс строки для responsible/user/status_object (может быть из ready или status таблицы)
        }
        rows.append(out)
    return rows


def apply_updates_xls(
    xls_bytes: bytes,
    updates_main: Dict[int, Dict[str, str]],
    updates_status: Dict[int, Dict[str, str]],
    updates_ready: Dict[int, Dict[str, str]],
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
    ws_ready = wb.get_sheet(anchors[KIND_READY].sheet_index) if KIND_READY in anchors else None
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
    
    if ws_ready is not None and KIND_READY in anchors:
        anchor = anchors[KIND_READY]
        for row_idx, fields in updates_ready.items():
            for field, value in fields.items():
                _apply(ws_ready, anchor, row_idx, field, value)
    import io

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

