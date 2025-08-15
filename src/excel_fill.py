from typing import Dict, Set
import win32com.client as win32
from .semantics import find_value_for_label, resolve_canonical


def _fill_named_ranges(wb, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    if wb is None:
        return 0
    try:
        for name in wb.Names:
            try:
                label = name.Name
                canon = resolve_canonical(label) or label
                if canon in used_canons:
                    continue
                val = find_value_for_label(label, data)
                if val:
                    ref = name.RefersToRange
                    ref.Value = val
                    used_canons.add(canon)
                    count += 1
            except Exception:
                continue
    except Exception:
        pass
    return count


def _fill_header_row(ws, data: Dict[str, str], used_canons: Set[str]) -> int:
    if ws is None:
        return 0
    count = 0
    try:
        used = ws.UsedRange
        rows = used.Rows.Count
        cols = used.Columns.Count
    except Exception:
        return 0
    if rows < 1 or cols < 1:
        return 0
    for c in range(1, cols + 1):
        try:
            cell_val = ws.Cells(1, c).Value
            label = str(cell_val) if cell_val is not None else ''
        except Exception:
            continue
        if not label.strip():
            continue
        canon = resolve_canonical(label) or label
        if canon in used_canons:
            continue
        val = find_value_for_label(label, data)
        if val:
            try:
                ws.Cells(2, c).Value = val
                used_canons.add(canon)
                count += 1
            except Exception:
                continue
    return count


def _fill_label_value_pairs(ws, data: Dict[str, str], used_canons: Set[str]) -> int:
    if ws is None:
        return 0
    count = 0
    try:
        used = ws.UsedRange
        rows = used.Rows.Count
    except Exception:
        return 0
    if rows < 1:
        return 0
    for r in range(1, rows + 1):
        try:
            label_cell = ws.Cells(r, 1)
            value_cell = ws.Cells(r, 2)
            label_raw = label_cell.Value
            label = str(label_raw) if label_raw is not None else ''
        except Exception:
            continue
        if not label.strip():
            continue
        canon = resolve_canonical(label) or label
        if canon in used_canons:
            continue
        val = find_value_for_label(label, data)
        if val:
            try:
                value_cell.Value = val
                used_canons.add(canon)
                count += 1
            except Exception:
                continue
    return count


def _count_canon_in_row(ws, row_index: int, cols: int) -> int:
    matched = 0
    for c in range(1, cols + 1):
        try:
            v = ws.Cells(row_index, c).Value
            label = str(v) if v is not None else ''
        except Exception:
            continue
        if not label.strip():
            continue
        if resolve_canonical(label):
            matched += 1
    return matched


def _count_canon_in_col(ws, col_index: int, rows: int) -> int:
    matched = 0
    for r in range(1, rows + 1):
        try:
            v = ws.Cells(r, col_index).Value
            label = str(v) if v is not None else ''
        except Exception:
            continue
        if not label.strip():
            continue
        if resolve_canonical(label):
            matched += 1
    return matched


def _detect_layout(ws) -> str:
    # 返回 'label_value' 或 'header'
    if ws is None:
        return 'label_value'
    try:
        used = ws.UsedRange
        rows = used.Rows.Count
        cols = used.Columns.Count
    except Exception:
        return 'label_value'
    if rows < 1 or cols < 1:
        return 'label_value'

    row1 = _count_canon_in_row(ws, 1, cols)
    col1 = _count_canon_in_col(ws, 1, rows)

    # 优先识别两列标签-值布局：首列出现≥2个语义标签
    if col1 >= 2 and row1 <= 1:
        return 'label_value'
    # 明显表头布局：首行出现≥2个语义标签，且首列标签较少
    if row1 >= 2 and col1 <= 1:
        return 'header'

    # 兜底：以更多的一侧为准
    return 'label_value' if col1 >= row1 else 'header'


def _ensure_active_workbook_and_sheet(excel):
    wb = getattr(excel, 'ActiveWorkbook', None)
    ws = getattr(excel, 'ActiveSheet', None)
    try:
        if wb is None and excel.Workbooks.Count > 0:
            wb = excel.Workbooks(1)
    except Exception:
        wb = None
    try:
        if ws is None and wb is not None:
            ws = getattr(wb, 'ActiveSheet', None)
            if ws is None and wb.Worksheets.Count > 0:
                ws = wb.Worksheets(1)
    except Exception:
        ws = None
    return wb, ws


def fill_active_excel_from_db(data: Dict[str, str]) -> int:
    try:
        excel = win32.GetActiveObject('Excel.Application')
    except Exception:
        excel = win32.Dispatch('Excel.Application')
    wb, ws = _ensure_active_workbook_and_sheet(excel)
    if wb is None or ws is None:
        raise RuntimeError('未检测到打开的 Excel 工作簿/工作表，请先打开目标文件并置于前台。')
    used_canons: Set[str] = set()
    total = 0
    total += _fill_named_ranges(wb, data, used_canons)
    layout = _detect_layout(ws)
    if layout == 'header':
        total += _fill_header_row(ws, data, used_canons)
    else:
        total += _fill_label_value_pairs(ws, data, used_canons)
    return total
