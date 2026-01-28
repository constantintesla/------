import os
import re
import sys
from dataclasses import dataclass
from typing import Optional, Tuple, List

import xlrd


WS = re.compile(r"\s+")


def norm(s: str) -> str:
    return WS.sub(" ", s.strip()).lower()


# Unicode-escape needles to avoid terminal encoding issues
MARK1 = "\u043e\u0441\u043c\u043e\u0442\u0440\u0435\u043b"  # "осмотрел"
MARK2 = "\u043d\u0435\u0444\u0438\u043d\u0430\u043d\u0441"  # "нефинанс"
NAIMEN = "\u043d\u0430\u0438\u043c\u0435\u043d"  # "наимен"
PP = "\u043f/\u043f"  # "п/п"
NUM = "\u2116"  # "№"


@dataclass(frozen=True)
class Anchor:
    sheet_name: str
    marker_row: int  # 0-based


def find_marker(sheet) -> Optional[int]:
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, str):
                t = norm(v)
                if MARK1 in t and MARK2 in t:
                    return r
    return None


def find_first_header_after(sheet, start_r: int, window: int = 120) -> Optional[Tuple[int, int]]:
    """
    Find first table header row after marker that includes an index column ("№" or "п/п")
    and a 'Наимен...' column. Returns (header_row, name_col) 0-based.
    """
    for r in range(start_r, min(sheet.nrows, start_r + window)):
        has_idx = False
        name_col = None
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if not isinstance(v, str):
                continue
            t = v.strip()
            if not t:
                continue
            tt = norm(t)
            if (NUM in t) or (PP in tt):
                has_idx = True
            if (name_col is None) and (NAIMEN in tt):
                name_col = c
        if has_idx and name_col is not None:
            return r, name_col
    return None


def dump_headers(xls_path: str) -> List[Tuple[str, int, List[Tuple[int, str]]]]:
    wb = xlrd.open_workbook(xls_path)
    out = []
    for sh in wb.sheets():
        mr = find_marker(sh)
        if mr is None:
            continue
        hdr = find_first_header_after(sh, mr + 1)
        if hdr is None:
            out.append((sh.name, mr + 1, []))
            continue
        hr, _ = hdr
        cells: List[Tuple[int, str]] = []
        for c in range(sh.ncols):
            v = sh.cell_value(hr, c)
            if isinstance(v, str) and v.strip():
                cells.append((c + 1, WS.sub(" ", v.strip())))
        out.append((sh.name, mr + 1, cells))
    return out


def main() -> int:
    if len(sys.argv) != 2:
        print("Usage: python tools/analyze_template.py <folder_with_xls>")
        return 2
    root = sys.argv[1]
    files = sorted([f for f in os.listdir(root) if f.lower().endswith(".xls")])
    if not files:
        print("No .xls files found in", root)
        return 1
    for f in files[:3]:
        p = os.path.join(root, f)
        print("\n===", f, "===")
        for sheet_name, marker_row_1based, header_cells in dump_headers(p):
            print("sheet:", sheet_name, "marker_row:", marker_row_1based)
            print("header_cells:", header_cells)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

