from typing import Dict, Set, List
import win32com.client as win32
from .semantics import find_value_for_label, CANONICAL_SYNONYMS, resolve_canonical


WHITESPACE_CHARS = {' ', '\t', '\u3000', '\xa0'}  # 空格、Tab、全角空格、不换行空格
COLON_CHARS = {':', '：'}
PLACEHOLDER_CHARS = ['_', '—', '–', '－', '＿']
WD_INFORMATION_WITHIN_TABLE = 12  # Range.Information(wdWithInTable)

# 某些字段可能在文档中出现多次（如邮政编码），需要全部填写而不是仅首次
MULTI_FILL_CANONS = {'邮编'}
# 对于这些字段，禁止在“含标签的同一单元格”内填写，只在其它目标单元格填写
AVOID_SAME_CELL_CANONS = {'邮编'}


def _normalize_for_compare(text: str) -> str:
    if text is None:
        return ''
    t = text.replace('\x07', '').replace('\r', '')
    return ''.join(t.split())


def _is_placeholder_text(text: str) -> bool:
    if text is None:
        return True
    cleaned = text
    for ch in PLACEHOLDER_CHARS:
        cleaned = cleaned.replace(ch, '')
    cleaned = ''.join(cleaned.split())
    return cleaned == ''


def _compute_fill_span_after_label(text: str, label_end_index: int) -> int:
    line_end_index = max(0, len(text) - 1)
    p = label_end_index
    while p < line_end_index and text[p] in WHITESPACE_CHARS:
        p += 1
    if p < line_end_index and text[p] in COLON_CHARS:
        p += 1
        while p < line_end_index and text[p] in WHITESPACE_CHARS:
            p += 1
    return max(label_end_index, p)


def _is_label_token(text: str, idx: int, label: str) -> bool:
    """判断在 text 中位置 idx 的 label 是否为“独立标签”：
    - 前一个字符是文本起始或空白
    - 后一个字符是空白、冒号或文本终止
    """
    if idx < 0:
        return False
    before_ok = idx == 0 or text[idx - 1] in WHITESPACE_CHARS or text[idx - 1] == '\n'
    after_pos = idx + len(label)
    if after_pos >= len(text):
        after_ok = True
    else:
        after_ch = text[after_pos]
        after_ok = (
            after_ch in WHITESPACE_CHARS
            or after_ch in COLON_CHARS
            or after_ch in PLACEHOLDER_CHARS
            or after_ch == '\r'
            or after_ch == '\n'
        )
    return before_ok and after_ok


def _find_label_token_span(text: str, label: str):
    """在 text 中查找 label 的跨度 (start, end)。
    支持 label 内部无空格，但在文本中字符之间允许出现任意空白（含全角空格）。
    若未找到，返回 (-1, -1)。
    """
    if not text or not label:
        return -1, -1
    # 1) 直接精确匹配
    idx = text.find(label)
    if idx != -1 and _is_label_token(text, idx, label):
        return idx, idx + len(label)

    # 2) 允许文本中字符间混入空白：
    #    例如 label="姓名"，文本可能是 "姓\u3000名" 或 "姓  名"
    label_chars = [ch for ch in label if ch not in WHITESPACE_CHARS]
    if not label_chars:
        return -1, -1
    n = len(text)
    for start in range(n):
        if text[start] != label_chars[0]:
            continue
        # 起始边界校验
        if not (start == 0 or text[start - 1] in WHITESPACE_CHARS or text[start - 1] in {'\n', '\r'}):
            continue
        pos = start
        j = 1
        ok = True
        while j < len(label_chars):
            pos += 1
            while pos < n and text[pos] in WHITESPACE_CHARS:
                pos += 1
            if pos >= n or text[pos] != label_chars[j]:
                ok = False
                break
            j += 1
        if not ok:
            continue
        end = pos + 1
        # 结束边界校验
        if end >= n:
            return start, end
        after_ch = text[end]
        if (
            after_ch in WHITESPACE_CHARS
            or after_ch in COLON_CHARS
            or after_ch in PLACEHOLDER_CHARS
            or after_ch in {'\n', '\r'}
        ):
            return start, end
    return -1, -1


def _fill_content_controls(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    for cc in getattr(doc, 'ContentControls', []):
        label = (getattr(cc, 'Title', None) or getattr(cc, 'Tag', None) or '').strip()
        if not label:
            continue
        canon = resolve_canonical(label) or label
        if canon in used_canons and canon not in MULTI_FILL_CANONS:
            continue
        val = find_value_for_label(label, data)
        if val:
            existing_norm = _normalize_for_compare(cc.Range.Text)
            desired_norm = _normalize_for_compare(val)
            if existing_norm == desired_norm:
                if canon not in MULTI_FILL_CANONS:
                    used_canons.add(canon)
                continue
            cc.Range.Text = val
            if canon not in MULTI_FILL_CANONS:
                used_canons.add(canon)
            count += 1
    return count


def _fill_bookmarks(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    for bm in getattr(doc, 'Bookmarks', []):
        name = getattr(bm, 'Name', '')
        canon = resolve_canonical(name) or name
        if canon in used_canons and canon not in MULTI_FILL_CANONS:
            continue
        val = find_value_for_label(name, data)
        if val:
            rng = bm.Range
            existing_norm = _normalize_for_compare(rng.Text)
            desired_norm = _normalize_for_compare(val)
            if existing_norm == desired_norm:
                if canon not in MULTI_FILL_CANONS:
                    used_canons.add(canon)
                continue
            rng.Text = val
            if canon not in MULTI_FILL_CANONS:
                used_canons.add(canon)
            count += 1
    return count


def _fill_placeholders(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    for key in list(data.keys()):
        canon = resolve_canonical(key) or key
        if canon in used_canons:
            continue
        placeholder = '{{' + key + '}}'
        rng = doc.Content
        find = rng.Find
        try:
            replaced = find.Execute(FindText=placeholder, ReplaceWith=data[key], Replace=2)
        except Exception:
            try:
                find.Text = placeholder
                find.Replacement.Text = data[key]
                find.Forward = True
                find.MatchWildcards = False
                replaced = find.Execute(Replace=2)
            except Exception:
                replaced = False
        if replaced:
            used_canons.add(canon)
            count += 1
    return count


def _labels_for_canon(canon: str) -> List[str]:
    syns = CANONICAL_SYNONYMS.get(canon, [])
    labels = [canon]
    for s in syns:
        if s not in labels:
            labels.append(s)
    return labels


def _fill_label_followed_area(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    paragraphs = getattr(doc, 'Paragraphs', [])
    if not paragraphs:
        return 0

    for canon_key, value in data.items():
        canon_norm = resolve_canonical(canon_key) or canon_key
        candidate_labels = _labels_for_canon(canon_norm)
        desired_norm = _normalize_for_compare(value)

        # 段落外填充：默认允许多处填写，不受 used_canons 限制
        fill_all = True
        filled_this_key = False
        for para in paragraphs:
            try:
                pr = para.Range
                # 跳过表格内段落，避免在单元格内二次写入
                if pr.Information(WD_INFORMATION_WITHIN_TABLE):
                    continue
                text = pr.Text
            except Exception:
                continue
            if not text or text == '\r':
                continue

            for label in candidate_labels:
                start_idx, end_idx = _find_label_token_span(text, label)
                if start_idx == -1:
                    continue
                start_char_index = _compute_fill_span_after_label(text, end_idx)
                start = pr.Start + start_char_index
                end = pr.End - 1
                fill_range = pr.Duplicate
                if end <= start:
                    tail_rng = pr.Duplicate
                    tail_rng.SetRange(Start=end, End=end)
                    existing_norm = _normalize_for_compare(pr.Text)
                    if desired_norm in existing_norm:
                        filled_this_key = True
                        if not fill_all:
                            break
                    try:
                        tail_rng.Text = str(value)
                        count += 1
                        filled_this_key = True
                        if not fill_all:
                            break
                    except Exception:
                        continue
                else:
                    fill_range.SetRange(Start=start, End=end)
                    existing = (fill_range.Text or '')
                    if not _is_placeholder_text(existing):
                        if desired_norm in _normalize_for_compare(existing):
                            filled_this_key = True
                            if not fill_all:
                                break
                        try:
                            fill_range.Text = str(value)
                            count += 1
                            filled_this_key = True
                            if not fill_all:
                                break
                        except Exception:
                            continue
                    else:
                        try:
                            fill_range.Text = str(value)
                            count += 1
                            filled_this_key = True
                            if not fill_all:
                                break
                        except Exception:
                            continue

            if filled_this_key and not fill_all:
                break

    return count


def _cell_text_without_eoc(cell_range_text: str) -> str:
    if not cell_range_text:
        return ''
    t = cell_range_text
    if t.endswith('\x07'):
        t = t[:-1]
    if t.endswith('\r'):
        t = t[:-1]
    return t


def _fill_tables(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    try:
        table_count = doc.Tables.Count
    except Exception:
        table_count = 0
    if table_count == 0:
        return 0

    for canon_key, value in data.items():
        canon_norm = resolve_canonical(canon_key) or canon_key
        if canon_norm in used_canons and canon_norm not in MULTI_FILL_CANONS:
            continue
        candidate_labels = _labels_for_canon(canon_norm)
        desired_norm = _normalize_for_compare(value)

        for t_index in range(1, table_count + 1):
            try:
                tbl = doc.Tables(t_index)
                rows = tbl.Rows.Count
                cols = tbl.Columns.Count
            except Exception:
                continue
            if rows < 1 or cols < 1:
                continue

            if cols >= 2:
                wrote = False
                for r in range(1, rows + 1):
                    try:
                        left_r = tbl.Cell(r, 1).Range
                        right_r = tbl.Cell(r, 2).Range
                        left_text = _cell_text_without_eoc(left_r.Text)
                        right_text = _cell_text_without_eoc(right_r.Text)
                    except Exception:
                        continue

                    matched = False
                    for label in candidate_labels:
                        sidx, eidx = _find_label_token_span(left_text, label)
                        if sidx == -1:
                            continue
                        matched = True
                        break
                    if not matched:
                        continue

                    try:
                        start = right_r.Start
                        end = right_r.End - 1
                        if end < start:
                            continue
                        rng = right_r.Duplicate
                        content_rng = right_r.Duplicate
                        content_rng.SetRange(Start=start, End=end)
                        existing = _cell_text_without_eoc(content_rng.Text)
                        existing_norm = _normalize_for_compare(existing)
                        if existing_norm == desired_norm:
                            wrote = True
                            if canon_norm not in MULTI_FILL_CANONS:
                                break
                        rng.SetRange(Start=start, End=end)
                        rng.Text = str(value)
                        count += 1
                        wrote = True
                        if canon_norm not in MULTI_FILL_CANONS:
                            break
                    except Exception:
                        continue

                # 若在双列表格模式已写入，则无论是否为可多处填写字段（如“邮编”），
                # 都跳过同表的“单元格内兜底”逻辑，避免在左侧标签单元格再次写入。
                if wrote:
                    if canon_norm not in MULTI_FILL_CANONS:
                        used_canons.add(canon_norm)
                    continue

            # 单列表格“同单元格 标签:____”
            wrote_single = False
            # 如果该字段要求避免在同单元格填写，则直接跳过此兜底逻辑，
            # 由复杂表格流程负责寻找目标单元格。
            if canon_norm not in AVOID_SAME_CELL_CANONS:
                for r in range(1, rows + 1):
                    for c in range(1, cols + 1):
                        try:
                            cell_r = tbl.Cell(r, c).Range
                            text = _cell_text_without_eoc(cell_r.Text)
                        except Exception:
                            continue
                        if not text:
                            continue
                        for label in candidate_labels:
                            idx, end_idx = _find_label_token_span(text, label)
                            if idx == -1:
                                continue
                            start_char_index = _compute_fill_span_after_label(text, end_idx)
                            start = cell_r.Start + start_char_index
                            end = cell_r.End - 1
                            fill_range = cell_r.Duplicate
                            if end <= start:
                                existing_norm = _normalize_for_compare(text)
                                if desired_norm in existing_norm:
                                    wrote_single = True
                                    if canon_norm not in MULTI_FILL_CANONS:
                                        break
                                try:
                                    tail = cell_r.Duplicate
                                    tail.SetRange(Start=end, End=end)
                                    # 避免重复运行叠加空格
                                    try:
                                        next_ch_rng = cell_r.Duplicate
                                        next_ch_rng.SetRange(Start=end, End=min(end + 1, cell_r.End))
                                        next_ch = next_ch_rng.Text
                                    except Exception:
                                        next_ch = ''
                                    prefix = '' if (not next_ch or next_ch in WHITESPACE_CHARS or next_ch in COLON_CHARS) else ' '
                                    tail.Text = prefix + str(value)
                                    count += 1
                                    wrote_single = True
                                except Exception:
                                    pass
                                if canon_norm not in MULTI_FILL_CANONS:
                                    break
                            else:
                                fill_range.SetRange(Start=start, End=end)
                                existing = (fill_range.Text or '')
                                ex_norm = _normalize_for_compare(existing)
                                if ex_norm == desired_norm:
                                    wrote_single = True
                                    if canon_norm not in MULTI_FILL_CANONS:
                                        break
                                try:
                                    # 若起始已有空白/冒号则不再加空格
                                    try:
                                        start_ch_rng = cell_r.Duplicate
                                        start_ch_rng.SetRange(Start=start, End=min(start + 1, cell_r.End))
                                        start_ch = start_ch_rng.Text
                                    except Exception:
                                        start_ch = ''
                                    prefix = '' if (start_ch in WHITESPACE_CHARS or start_ch in COLON_CHARS) else ' '
                                    fill_range.Text = prefix + str(value)
                                    count += 1
                                    wrote_single = True
                                except Exception:
                                    pass
                                if canon_norm not in MULTI_FILL_CANONS:
                                    break
                if wrote_single and canon_norm not in MULTI_FILL_CANONS:
                    break
            if wrote_single and canon_norm not in MULTI_FILL_CANONS:
                used_canons.add(canon_norm)

    return count


def _fill_by_find_paragraphs_outside_tables(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    count = 0
    for canon_key, value in data.items():
        canon_norm = resolve_canonical(canon_key) or canon_key
        candidate_labels = _labels_for_canon(canon_norm)
        desired_norm = _normalize_for_compare(value)

        # 段落外填充：默认允许多处填写
        fill_all = True
        filled_this_key = False
        for label in candidate_labels:
            rng = doc.Content.Duplicate
            find = rng.Find
            while True:
                try:
                    ok = find.Execute(FindText=label, Forward=True)
                except Exception:
                    try:
                        find.Text = label
                        find.Forward = True
                        ok = find.Execute()
                    except Exception:
                        ok = False
                if not ok:
                    break

                try:
                    # 边界判定，避免匹配到“北京市”等
                    para_rng = rng.Paragraphs(1).Range
                    # 若在表格内，跳过，避免对表格单元格再次写入
                    try:
                        if para_rng.Information(WD_INFORMATION_WITHIN_TABLE):
                            rng.SetRange(Start=rng.End, End=rng.End)
                            continue
                    except Exception:
                        pass
                    para_text = para_rng.Text
                    label_end_offset = rng.End - para_rng.Start
                    start_of_label = label_end_offset - len(label)
                    if start_of_label < 0 or not _is_label_token(para_text, start_of_label, label):
                        rng.SetRange(Start=rng.End, End=rng.End)
                        continue

                    start_char_index = _compute_fill_span_after_label(para_text, label_end_offset)
                    start = para_rng.Start + start_char_index
                    end = para_rng.End - 1
                    fill_range = para_rng.Duplicate
                    if end <= start:
                        existing_norm = _normalize_for_compare(para_text)
                        if desired_norm in existing_norm:
                            rng.SetRange(Start=rng.End, End=rng.End)
                            filled_this_key = True
                            if not fill_all:
                                break
                        fill_tail = para_rng.Duplicate
                        fill_tail.SetRange(Start=end, End=end)
                        # 不额外添加空格，严格写入值，保证幂等
                        fill_tail.Text = str(value)
                    else:
                        fill_range.SetRange(Start=start, End=end)
                        existing = (fill_range.Text or '')
                        ex_norm = _normalize_for_compare(existing)
                        if ex_norm == desired_norm:
                            rng.SetRange(Start=rng.End, End=rng.End)
                            filled_this_key = True
                            if not fill_all:
                                break
                        # 不额外添加空格，严格写入值，保证幂等
                        fill_range.Text = str(value)
                except Exception:
                    rng.SetRange(Start=rng.End, End=rng.End)
                    continue

                count += 1
                filled_this_key = True
                if not fill_all:
                    break

            if filled_this_key and not fill_all:
                break

    return count


def _cell_is_effectively_empty(cell_rng) -> bool:
    try:
        txt = _cell_text_without_eoc(cell_rng.Text)
    except Exception:
        return False
    return _is_placeholder_text(txt)


def _find_nearest_target_cell(tbl, start_row: int, start_col: int, allow_full_scan: bool = True):
    """从 (start_row, start_col) 右侧开始寻找最近的可写入单元格；若本行右侧无，则向下同列查找；再退化为整个表从左到右、上到下查找第一个空单元格。考虑合并单元格，使用 Range 获取。"""
    try:
        rows = tbl.Rows.Count
        cols = tbl.Columns.Count
    except Exception:
        return None
    # 1) 右侧扫描
    for c in range(start_col + 1, cols + 1):
        try:
            rng = tbl.Cell(start_row, c).Range
            if _cell_is_effectively_empty(rng):
                return rng
        except Exception:
            continue
    # 2) 向下同列
    for r in range(start_row + 1, rows + 1):
        try:
            rng = tbl.Cell(r, start_col).Range
            if _cell_is_effectively_empty(rng):
                return rng
        except Exception:
            continue
    # 3) 全表扫描（可选）。某些字段（如邮编）为避免误填，禁用此降级策略。
    if allow_full_scan:
        for r in range(1, rows + 1):
            for c in range(1, cols + 1):
                try:
                    rng = tbl.Cell(r, c).Range
                    if _cell_is_effectively_empty(rng):
                        return rng
                except Exception:
                    continue
    return None


def _fill_complex_tables(doc, data: Dict[str, str], used_canons: Set[str]) -> int:
    """
    针对复杂的多列表格（如学籍/报名表）：
      - 在任意单元格中检测标签（含冒号/空白）
      - 填入“右侧最近的空白单元格”；若本行无空，则向下同列最近空；再退化全表第一个空
      - 保持幂等：目标单元格已有相同值则跳过
    """
    count = 0
    try:
        table_count = doc.Tables.Count
    except Exception:
        table_count = 0
    if table_count == 0:
        return 0

    for canon_key, value in data.items():
        canon_norm = resolve_canonical(canon_key) or canon_key
        if canon_norm in used_canons and canon_norm not in MULTI_FILL_CANONS:
            continue
        candidate_labels = _labels_for_canon(canon_norm)
        desired_norm = _normalize_for_compare(value)

        fill_all = canon_norm in MULTI_FILL_CANONS
        filled_this_key = False
        for t_index in range(1, table_count + 1):
            try:
                tbl = doc.Tables(t_index)
                rows = tbl.Rows.Count
                cols = tbl.Columns.Count
            except Exception:
                continue
            if rows < 1 or cols < 1:
                continue

            for r in range(1, rows + 1):
                if filled_this_key:
                    if not fill_all:
                        break
                for c in range(1, cols + 1):
                    try:
                        cell_r = tbl.Cell(r, c).Range
                        text = _cell_text_without_eoc(cell_r.Text)
                    except Exception:
                        continue
                    if not text:
                        continue
                    matched_here = False
                    for label in candidate_labels:
                        sidx, eidx = _find_label_token_span(text, label)
                        if sidx == -1:
                            continue
                        matched_here = True
                        break
                    if not matched_here:
                        continue

                    # 为防误填：对“邮编”禁用全表扫描，仅在右侧或本列向下寻找
                    target_rng = _find_nearest_target_cell(
                        tbl, r, c, allow_full_scan=(canon_norm not in AVOID_SAME_CELL_CANONS)
                    )
                    if target_rng is None:
                        continue
                    existing = _cell_text_without_eoc(target_rng.Text)
                    if _normalize_for_compare(existing) == desired_norm:
                        filled_this_key = True
                        if not fill_all:
                            break
                    try:
                        start = target_rng.Start
                        end = target_rng.End - 1
                        write_rng = target_rng.Duplicate
                        write_rng.SetRange(Start=start, End=end)
                        write_rng.Text = str(value)
                        count += 1
                        filled_this_key = True
                        if not fill_all:
                            break
                    except Exception:
                        continue

            if filled_this_key and not fill_all:
                used_canons.add(canon_norm)
                break

    return count


def fill_active_word_from_db(data: Dict[str, str]) -> int:
    # 获取 Word 应用并确保存在打开的文档
    try:
        word = win32.GetActiveObject('Word.Application')
    except Exception:
        word = win32.Dispatch('Word.Application')
    try:
        doc = getattr(word, 'ActiveDocument', None)
        if doc is None:
            if getattr(word, 'Documents', None) is not None and word.Documents.Count > 0:
                doc = word.Documents(1)
        if doc is None:
            raise RuntimeError('未检测到打开的 Word 文档，请先打开目标文档并置于前台。')
    except Exception:
        raise RuntimeError('未检测到打开的 Word 文档，请先打开目标文档并置于前台。')

    used_canons: Set[str] = set()
    total = 0
    total += _fill_content_controls(doc, data, used_canons)
    total += _fill_bookmarks(doc, data, used_canons)
    # 简单双列表格
    total += _fill_tables(doc, data, used_canons)
    # 复杂多列表格兜底（最近空单元格）
    total += _fill_complex_tables(doc, data, used_canons)
    # 非表格段落
    total += _fill_by_find_paragraphs_outside_tables(doc, data, used_canons)
    total += _fill_label_followed_area(doc, data, used_canons)
    total += _fill_placeholders(doc, data, used_canons)
    return total
