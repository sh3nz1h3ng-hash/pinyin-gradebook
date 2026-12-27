"""
登记助手 - 通过输入姓名首字母快速登记作业/考试成绩
支持拖拽 Excel 文件到程序上使用
"""
import json
import os
import re
import shutil
import sys
import time
import unicodedata
import zipfile
from copy import copy
from datetime import datetime
from io import BytesIO

import openpyxl
from openpyxl.styles import (
    Alignment,
    Border,
    Color,
    Font,
    GradientFill,
    PatternFill,
    Side,
)
from pypinyin import Style, pinyin

if sys.platform == 'win32':
    import msvcrt
else:
    msvcrt = None

SHEET_KIND_HOMEWORK = 'homework'
SHEET_KIND_EXAM = 'exam'

META_SHEET = '_meta'
META_PENDING_STATUS_COL = 6
META_KIND_SHEET_COL = 7
META_KIND_VALUE_COL = 8
META_KIND_TIME_COL = 9
META_KIND_COL_COL = 10
META_KIND_TASK_COL = 11

_USE_COLOR = False
_USE_VT = False
_UI_COLORS = {'title': '38;2;147;180;236', 'ok': '38;2;166;227;161', 'warn': '33', 'error': '31', 'muted': '90'}


def _ui(text, tone):
    return f'\033[{_UI_COLORS[tone]}m{text}\033[0m' if _USE_COLOR else text


def display_width(s):
    """计算字符串的终端显示宽度（CJK字符占2列，ASCII占1列）"""
    w = 0
    for ch in s:
        ea = unicodedata.east_asian_width(ch)
        if ea in ('F', 'W'):
            w += 2
        else:
            w += 1
    return w


def _print_columns(items):
    if not items:
        print(_ui('  无', 'muted'))
        return
    width = max(display_width(item) for item in items) + 3
    columns = max(1, min(4, (shutil.get_terminal_size((80, 24)).columns - 2) // width))
    for start in range(0, len(items), columns):
        line = items[start:start + columns]
        print('  ' + ''.join(item + ' ' * (width - display_width(item)) for item in line).rstrip())


def load_workbook_safe(file_path):
    if not os.fspath(file_path).lower().endswith('.xlsx'):
        raise ValueError('只支持 .xlsx 文件')
    with BytesIO() as buffer:
        with zipfile.ZipFile(file_path) as source, zipfile.ZipFile(buffer, 'w') as cleaned:
            for part in source.infolist():
                data = source.read(part)
                if part.filename.endswith(('.xml', '.rels')):
                    data = re.sub(b'\xed[\xa0-\xbf][\x80-\xbf]', b'?', data)
                cleaned.writestr(part.filename, data)
        buffer.seek(0)
        wb = openpyxl.load_workbook(buffer)
    for name in wb.sheetnames:
        if name.casefold() == META_SHEET:
            ws = wb[name]
            header = [ws.cell(1, i).value for i in range(1, 6)]
            if name != META_SHEET or ws.sheet_state == 'visible' or header != ['sheet', 'col', 'task', 'time', 'digest']:
                wb.close()
                raise ValueError('工作表 _meta 已被占用，请先给它改名')
    return wb


def _file_is_locked(file_path):
    if sys.platform != 'win32':
        return False
    import ctypes
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    open_file = kernel.CreateFileW
    open_file.argtypes = [ctypes.c_wchar_p, ctypes.c_ulong, ctypes.c_ulong, ctypes.c_void_p,
                          ctypes.c_ulong, ctypes.c_ulong, ctypes.c_void_p]
    open_file.restype = ctypes.c_void_p
    handle = open_file(str(file_path), 0x40000000 | 0x00010000, 7, None, 3, 0, None)
    if handle == ctypes.c_void_p(-1).value:
        return ctypes.get_last_error() in (32, 33)
    kernel.CloseHandle.argtypes = [ctypes.c_void_p]
    kernel.CloseHandle(handle)
    return False


def safe_save(wb, file_path, expected_stamp=None):
    """安全保存工作簿，清理无效XML字符"""
    try:
        if os.path.exists(file_path):
            with open(file_path, 'r+b'):
                pass
    except PermissionError:
        raise PermissionError('文件正在被其他程序使用，请关闭 Excel 后重试')

    # 清理所有单元格中的无效XML字符
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None and isinstance(cell.value, str):
                    # 过滤掉代理对范围内的unicode字符
                    if any(0xD800 <= ord(ch) <= 0xDFFF for ch in cell.value):
                        cell.value = ''.join(
                            ch for ch in cell.value
                            if not (0xD800 <= ord(ch) <= 0xDFFF)
                        )

    # 先保存到临时文件，然后替换
    tmpname = file_path + '.tmp_save.' + str(os.getpid()) + '.xlsx'
    try:
        wb.save(tmpname)
        if expected_stamp is not None:
            stat = os.stat(file_path)
            if (stat.st_mtime_ns, stat.st_size) != expected_stamp:
                raise RuntimeError('表格又有更新，请重试保存')
        os.replace(tmpname, file_path)
    except Exception:
        try:
            os.unlink(tmpname)
        except Exception:
            pass
        raise


def get_initials_set(name):
    """获取姓名的拼音首字母集合（含多音字所有可能组合）"""
    py = pinyin(_name_base(name), style=Style.FIRST_LETTER, heteronym=True)
    combos = ['']
    for chars in py:
        if not chars:
            continue
        letters = [ch[0].lower() for ch in chars]
        combos = [prefix + letter for prefix in combos for letter in letters]
    return set(combos)


def load_students_with_rows(ws):
    """从工作表的第1列加载学生姓名列表和真实行号"""
    names = []
    initials_sets = []
    rows = []
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row, 1).value
        if not name:
            continue
        name = str(name).strip()
        if not name:
            continue
        names.append(name)
        initials_sets.append(get_initials_set(name))
        rows.append(row)
    return names, initials_sets, rows


def load_students(ws):
    """从工作表的第1列加载学生姓名列表"""
    names, initials_sets, _ = load_students_with_rows(ws)
    return names, initials_sets


def _copy_fill(src_fill):
    """复制单元格填充样式"""
    if src_fill is None or not src_fill.fill_type:
        return PatternFill()

    if isinstance(src_fill, GradientFill):
        return copy(src_fill)

    kwargs = {'fill_type': src_fill.fill_type}

    def _copy_color(c):
        if c is None:
            return None
        params = {}
        if c.type == 'theme':
            params['theme'] = c.theme
            params['tint'] = c.tint
        elif c.type == 'indexed':
            params['indexed'] = c.indexed
        elif c.type == 'auto':
            params['auto'] = True
        else:
            params['rgb'] = c.rgb
        return Color(**params)

    if src_fill.fgColor:
        kwargs['fgColor'] = _copy_color(src_fill.fgColor)
    if src_fill.bgColor:
        kwargs['bgColor'] = _copy_color(src_fill.bgColor)

    return PatternFill(**kwargs)


def get_column_style(ws):
    """从工作表已有表头获取样式，若无则返回默认样式"""
    # 先尝试从现有表头（第1行）获取样式
    for col in range(2, ws.max_column + 1):
        sample = ws.cell(1, col)
        if sample.value is None:
            continue

        font = copy(sample.font) if sample.font else Font()
        alignment = copy(sample.alignment) if sample.alignment else Alignment('center', 'center')
        border = copy(sample.border) if sample.border else Border()
        fill = _copy_fill(sample.fill)

        return {'font': font, 'alignment': alignment, 'border': border, 'fill': fill}

    # 无现有表头：返回默认样式（表头灰色背景，与现有表格格式一致）
    font = Font(bold=True, size=11)
    alignment = Alignment('center', 'center')
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )
    fill = PatternFill(
        fill_type='solid',
        fgColor=Color(theme=0, tint=-0.25),
        bgColor=Color(indexed=64),
    )

    return {'font': font, 'alignment': alignment, 'border': border, 'fill': fill}


def create_homework_column(ws, homework_name):
    """在末尾创建作业列或复用空列，返回列号"""
    style = get_column_style(ws)
    new_col = ws.max_column
    if new_col < 2 or any(ws.cell(row, new_col).value is not None for row in range(1, ws.max_row + 1)):
        new_col += 1

    # 设置表头
    header = ws.cell(1, new_col)
    header.value = homework_name
    header.font = style['font']
    header.alignment = style['alignment']
    header.border = style['border']
    header.fill = style['fill']

    # 数据单元格样式
    data_align = Alignment('center', 'center')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row, new_col)
        cell.alignment = data_align
        cell.border = thin_border

    return new_col


def _col_letter(n):
    """列号转Excel列字母（1→A, 27→AA）"""
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _disp_initials(initials_set):
    """显示首字母（字母序第一个）"""
    return sorted(initials_set)[0] if initials_set else ''


def show_status(names, done_set, homework_name, scores=None):
    """显示本次登记"""
    print(_ui(f'\n{homework_name}  ·  已登记 {len(done_set)} 人', 'title'))
    _print_columns([f'{names[i]} {scores[i]}分' if scores is not None else names[i]
                    for i in sorted(done_set)])


class _NextEntry(Exception):
    pass


def _getch():
    """读取单个字符，无需回车确认"""
    if msvcrt is not None and sys.stdin.isatty():
        return msvcrt.getwch()
    else:
        ch = sys.stdin.read(1)
        if not ch:
            raise EOFError
        return ch


def _instant_choice(prompt, valid_chars, preserve_input=False):
    """显示提示，等待用户按下有效键，即按即生效"""
    print(_ui(prompt, 'warn'), end='', flush=True)
    while True:
        ch = _getch().lower()
        if preserve_input and ch.isprintable():
            if ch not in valid_chars or not sys.stdin.isatty() or msvcrt is None or msvcrt.kbhit():
                try:
                    ch += input()
                except EOFError:
                    pass
                ch = ch.strip().lower()
                if ch not in valid_chars:
                    raise _NextEntry(ch)
        if ch in valid_chars:
            print(ch)
            return ch


def choose_option(prompt, items, preserve_input=False):
    """让用户从列表中选择一项（数字即按即生效）"""
    for i, (idx, text) in enumerate(items):
        print(f"  {i + 1}. {text}")
    if len(items) > 9 or msvcrt is None or not sys.stdin.isatty():
        while True:
            text = input(_ui(prompt, 'title')).strip()
            if not text:
                return None
            try:
                n = int(text)
            except ValueError:
                if preserve_input:
                    raise _NextEntry(text)
                continue
            if 1 <= n <= len(items):
                return items[n - 1][0]
    print(_ui(prompt, 'title'), end='', flush=True)
    n = len(items)
    while True:
        ch = _getch()
        if ch in ('\r', '\n'):
            print()
            return None
        try:
            idx = int(ch) - 1
            if 0 <= idx < n:
                print(ch)
                return items[idx][0]
        except ValueError:
            if preserve_input and ch.isprintable():
                try:
                    ch += input()
                except EOFError:
                    pass
                raise _NextEntry(ch)


_NAME_CORE = r'[a-z\u3400-\u9fff\U00020000-\U000323af]+(?:[·•][a-z\u3400-\u9fff\U00020000-\U000323af]+)*'
_NAME_SUFFIX = r'(?:\([^()\r\n]*\)|\[[^\[\]\r\n]*\]|【[^【】\r\n]*】|[\u2460-\u24ff\u2776-\u2793]|[^\w\s:;,.·•+\-()\[\]{}])'
_ENTRY_NAME = rf'{_NAME_CORE}(?:{_NAME_SUFFIX})*'
_NAME_BASE_RE = re.compile(rf'(?P<base>{_NAME_CORE})(?:{_NAME_SUFFIX})*')
_ENTRY_SCORE = r'(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)'
_ENTRY_PATTERN = rf'(?P<name>{_ENTRY_NAME})(?:(?:[^\S\r\n]*:[^\S\r\n]*|[^\S\r\n]*)(?P<score>{_ENTRY_SCORE}))?'
_ENTRY_RE = re.compile(_ENTRY_PATTERN)
_NONFINITE_SCORE_RE = re.compile(r'(?:nan|inf(?:inity)?)')
_COMMANDS = {'save', 'stop', 'quit', 'exit', '完成', '退出', 'clear', '清空',
             'cancel', '取消', 'new', '新建', 'undo', 'revoke', 'chexiao', '撤销',
             'status', 'help', '帮助', '?'}


def normalize_entry_text(raw):
    text = ''.join(ch if '\u2460' <= ch <= '\u24ff' or '\u2776' <= ch <= '\u2793'
                   else unicodedata.normalize('NFKC', ch) for ch in raw)
    return text.strip().lower().replace('、', ',')


def _name_base(name):
    text = normalize_entry_text(name)
    match = _NAME_BASE_RE.fullmatch(text)
    return match.group('base') if match else text


class _SelectedEntry(str):
    def __new__(cls, text, student):
        value = super().__new__(cls, text)
        value.student = student
        return value

    def strip(self, chars=None):
        return type(self)(super().strip(chars), self.student)


def _score_value(text):
    if not text.isascii() or not text.isdigit() or not 0 <= int(text) <= 150:
        raise ValueError('请输入 0～150 的整数')
    return int(text)


def _one_edit_apart(left, right):
    if min(len(left), len(right)) < 2 or abs(len(left) - len(right)) > 1:
        return False
    if len(left) == len(right):
        differences = [i for i, (a, b) in enumerate(zip(left, right)) if a != b]
        if len(differences) == 1:
            return True
        return (len(differences) == 2 and differences[1] == differences[0] + 1
                and left[differences[0]] == right[differences[1]]
                and left[differences[1]] == right[differences[0]])
    short, long = (left, right) if len(left) < len(right) else (right, left)
    position = next((i for i, (a, b) in enumerate(zip(short, long)) if a != b), len(short))
    return short[position:] == long[position + 1:]


class _LiveEntry:
    def __init__(self, names, initials, kind, order=None, registered=()):
        self.names = names
        self.aliases = [group | {_name_base(name), normalize_entry_text(name)}
                        for name, group in zip(names, initials)]
        self.kind = kind
        self.order = order if kind == SHEET_KIND_HOMEWORK and order is not None else range(len(names))
        self.registered = set(registered)
        self.text = ''
        self.matches = []
        self.position = 0
        self.locked = None
        self.prefix = ''
        self.hint = ''
        self.name = self.score = ''
        self.fuzzy = False

    def _refresh(self):
        previous = self.matches[self.position] if self.matches else None
        match = _ENTRY_RE.fullmatch(normalize_entry_text(self.text))
        self.name = match.group('name') if match else ''
        self.score = (match.group('score') or '') if match else ''
        self.fuzzy = False
        if self.locked is not None and (self.score or normalize_entry_text(self.text)
                                        == normalize_entry_text(self.names[self.locked])):
            self.matches = [self.locked]
        else:
            self.locked = None
            self.matches = [i for i in self.order
                            if self.name and any(alias.startswith(self.name) for alias in self.aliases[i])]
            if not self.matches and len(self.name) >= 2 and self.name not in _COMMANDS:
                self.matches = [i for i in self.order
                                if i not in self.registered
                                and any(_one_edit_apart(self.name, alias) for alias in self.aliases[i])]
                self.fuzzy = bool(self.matches)
            else:
                self.matches = [i for i in self.matches if i not in self.registered]
        self.position = self.matches.index(previous) if previous in self.matches else 0

    def feed(self, key):
        self.hint = ''
        if key in ('\x03', '\x04', '\x1a'):
            raise KeyboardInterrupt
        if key in ('up', 'down'):
            if self.matches:
                self.position = (self.position + (-1 if key == 'up' else 1)) % len(self.matches)
            return None
        if key in ('\r', '\n'):
            text = normalize_entry_text(self.text)
            if not text or text in _COMMANDS:
                return text
            if not self.matches:
                if any(self.name in self.aliases[i] for i in self.registered):
                    return text
                recorded = self.name and any(alias.startswith(self.name)
                                             for i in self.registered for alias in self.aliases[i])
                self.hint = '已登记，请输入其他姓名' if recorded else '未匹配姓名，请修改'
                return None
            name = self.names[self.matches[self.position]]
            if self.kind == SHEET_KIND_EXAM or (self.kind is None and self.score):
                if not self.score:
                    self.locked = self.matches[self.position]
                    self.prefix = self.text
                    self.text = name
                    self._refresh()
                    self.hint = '输入分数'
                    return None
                try:
                    score = _score_value(self.score)
                except ValueError as exc:
                    self.hint = str(exc)
                    return None
                return _SelectedEntry(name + str(score), name)
            if self.score:
                self.hint = '当前登记作业'
                return None
            return _SelectedEntry(name, name)
        if key == '\x1b':
            self.text = ''
        elif key == '\b':
            self.text = self.text[:-1]
            if self.locked is not None and normalize_entry_text(self.text) == normalize_entry_text(self.names[self.locked]):
                self.text = self.prefix
                self.locked = None
        elif len(key) == 1 and key.isprintable():
            normalized = unicodedata.normalize('NFKC', key)
            if (self.kind == SHEET_KIND_EXAM and normalized in '0123456789'
                    and self.locked is None and len(self.matches) == 1 and not self.score and not self.fuzzy):
                self.locked = self.matches[self.position]
                self.prefix = self.text
                self.text = self.names[self.locked]
            self.text += key
        else:
            return None
        self._refresh()
        text = normalize_entry_text(self.text)
        if not self.matches or self.fuzzy or any(command.startswith(text) for command in _COMMANDS):
            return None
        name = self.names[self.matches[self.position]]
        if self.kind == SHEET_KIND_EXAM or (self.kind is None and self.score):
            if len(self.matches) == 1 and self.score.isascii() and self.score.isdigit() and 16 <= int(self.score) <= 150:
                return _SelectedEntry(name + str(int(self.score)), name)
        elif (self.kind == SHEET_KIND_HOMEWORK and not self.score
              and len(self.matches) == 1 and self.name in self.aliases[self.matches[0]]
              and not (normalize_entry_text(name).startswith(self.name)
                       and normalize_entry_text(name) != self.name)):
            return _SelectedEntry(name, name)
        return None


class _FirstEntry(_LiveEntry):
    def __init__(self, sheets):
        students, self.groups = {}, []
        for sname, ws, names, initials, _ in sheets:
            indices = set()
            for name, aliases in zip(names, initials):
                if name not in students:
                    students[name] = (len(students), set())
                index, combined = students[name]
                combined.update(aliases)
                indices.add(index)
            self.groups.append((_sheet_effective_kind(ws.parent, sname, ws),
                                _sheet_meta_time(ws.parent, sname), indices))
        super().__init__(list(students), [item[1] for item in students.values()], None)

    def _refresh(self):
        previous = self.matches[self.position] if self.matches else None
        super()._refresh()
        matched = set(self.matches)
        kind = SHEET_KIND_EXAM if self.score else SHEET_KIND_HOMEWORK
        typed = [(stamp, indices & matched) for sheet_kind, stamp, indices in self.groups
                 if sheet_kind == kind and indices & matched]
        empty = set().union(*(indices & matched for sheet_kind, _, indices in self.groups
                              if sheet_kind == 'empty'))
        dated = sorted((stamp for stamp, _ in typed if stamp), reverse=True)
        if dated and (len(dated) == 1 or dated[0] != dated[1]):
            typed = [item for item in typed if item[0] == dated[0]]
        eligible = empty.union(*(indices for _, indices in typed))
        if eligible:
            self.matches = [i for i in self.matches if i in eligible]
            self.position = self.matches.index(previous) if previous in self.matches else 0


def _draw_live_entry(entry, finished=False):
    width, height = shutil.get_terminal_size((80, 24))
    width = max(1, width - 3)
    visible = entry.text
    while display_width(visible) > width:
        visible = visible[1:]
    prompt = _ui('> ', 'title') + visible
    lines = [prompt]
    if not finished:
        if entry.hint:
            label = entry.hint
            while display_width(label) > width:
                label = label[:-1]
            lines.append(_ui('  ' + label, 'warn'))
        else:
            count = min(5, max(1, height - 3))
            start = max(0, min(entry.position - count // 2, len(entry.matches) - count))
            for position in range(start, min(len(entry.matches), start + count)):
                label = entry.names[entry.matches[position]]
                while display_width(label) > width:
                    label = label[:-1]
                if position == entry.position:
                    lines.append('  \033[7m' + label + '\033[0m')
                else:
                    lines.append(_ui('  ' + label, 'muted'))
    sys.stdout.write('\r\033[J' + '\n'.join(lines))
    if finished:
        sys.stdout.write('\n')
    else:
        if len(lines) > 1:
            sys.stdout.write(f'\033[{len(lines) - 1}A')
        sys.stdout.write(f'\r\033[{display_width(visible) + 2}C')
    sys.stdout.flush()


def _homework_order(ws, rows, current_col):
    columns = [col for col in range(2, ws.max_column + 1)
               if col != current_col and _infer_column_kind(ws, col) == SHEET_KIND_HOMEWORK]
    counts = [sum(_has_record_value(ws.cell(row, col).value) for col in columns) for row in rows]
    return sorted(range(len(rows)), key=lambda i: -counts[i])


def _read_registration(sheets, active, refresh=None):
    if not sys.stdin.isatty() or not _USE_VT:
        return input(_ui('> ', 'title'))

    def build_entry(current_sheets, current):
        if current is None:
            return _FirstEntry(current_sheets)
        _, ws, names, initials, rows = next(item for item in current_sheets if item[0] == current['sheet'])
        if current['kind'] == SHEET_KIND_HOMEWORK and '_homework_order' not in current:
            current['_homework_order'] = _homework_order(ws, rows, current['col'])
        registered = {i for i, row in enumerate(rows) if _has_record_value(ws.cell(row, current['col']).value)}
        return _LiveEntry(names, initials, current['kind'], current.get('_homework_order'), registered)

    def refresh_entry(entry):
        updated = refresh()
        if updated is None:
            return entry
        text = entry.prefix + entry.score if entry.locked is not None else entry.text
        current_sheets, current = updated
        if current is None and active is not None:
            raise _NextEntry(text)
        fresh = build_entry(current_sheets, current)
        fresh.text = text
        fresh._refresh()
        if entry.matches:
            selected = entry.names[entry.matches[entry.position]]
            fresh.position = next((p for p, i in enumerate(fresh.matches)
                                   if fresh.names[i] == selected), 0)
        return fresh

    entry = build_entry(sheets, active)
    return _read_live_entry(entry, refresh_entry) if refresh else _read_live_entry(entry)


def _read_live_entry(entry, refresh=None):
    confirmation_required = False
    try:
        while True:
            _draw_live_entry(entry)
            key = _getch()
            if key in ('\x00', '\xe0'):
                key = {'H': 'up', 'P': 'down'}.get(_getch(), '')
            if key in ('\x03', '\x04', '\x1a'):
                raise KeyboardInterrupt
            if refresh:
                selected = entry.names[entry.matches[entry.position]] if entry.matches else None
                try:
                    entry = refresh(entry)
                except (OSError, ValueError, RuntimeError, zipfile.BadZipFile) as exc:
                    entry.feed(key)
                    confirmation_required = True
                    entry.hint = f'表格暂时无法更新，请重试：{exc}'
                    continue
                if selected and not any(entry.names[i] == selected for i in entry.matches):
                    confirmation_required = True
                    if key in ('\r', '\n'):
                        continue
            result = entry.feed(key)
            if not entry.text:
                confirmation_required = False
            if result is not None:
                if (confirmation_required and key not in ('\r', '\n')
                        and normalize_entry_text(result) not in _COMMANDS):
                    continue
                return result
    finally:
        _draw_live_entry(entry, finished=True)


def parse_entry(raw):
    text = normalize_entry_text(raw)
    match = _ENTRY_RE.fullmatch(text)
    if match is None or _NONFINITE_SCORE_RE.fullmatch(text):
        raise ValueError('格式有误，请一次输入一人。')
    name = match.group('name')
    if isinstance(raw, _SelectedEntry):
        name = _SelectedEntry(name, raw.student)
    score_text = match.group('score')
    if score_text is None:
        return name, 1, SHEET_KIND_HOMEWORK
    score = _score_value(score_text)
    return name, score, SHEET_KIND_EXAM


def _correct_entry(text, score=None, sheets=(), active=None):
    candidate = None
    if sheets:
        names, initials, registered = [], [], set()
        for sname, ws, sheet_names, sheet_initials, rows in sheets:
            if active and sname != active['sheet']:
                continue
            order = range(len(sheet_names))
            if active and active['kind'] == SHEET_KIND_HOMEWORK:
                if '_homework_order' not in active:
                    active['_homework_order'] = _homework_order(ws, rows, active['col'])
                order = active['_homework_order']
            for i in order:
                if sheet_names[i] not in names:
                    if active and _has_record_value(ws.cell(rows[i], active['col']).value):
                        registered.add(len(names))
                    names.append(sheet_names[i])
                    initials.append(sheet_initials[i])
        candidate = _LiveEntry(names, initials, SHEET_KIND_EXAM if score is not None else SHEET_KIND_HOMEWORK,
                               registered=registered)
        candidate.text = text
        candidate._refresh()
    if candidate is not None and candidate.fuzzy:
        if sys.stdin.isatty() and _USE_VT:
            return _read_live_entry(candidate)
        for i, index in enumerate(candidate.matches, 1):
            print(f'  {i}. {candidate.names[index]}')
        reply = input(_ui('输入序号或姓名（回车略过）: ', 'warn')).strip()
        if reply.isdigit() and 1 <= int(reply) <= len(candidate.matches):
            reply = candidate.names[candidate.matches[int(reply) - 1]]
    else:
        reply = input(_ui(f'“{text}”请重输姓名（回车略过）: ', 'warn')).strip()
    normalized = normalize_entry_text(reply)
    if not reply or normalized in _COMMANDS:
        return reply
    if score is not None:
        try:
            target, _, kind = parse_entry(reply)
            if kind == SHEET_KIND_HOMEWORK:
                return target + str(score)
        except ValueError:
            pass
    return reply


def _match_students(initials_list, input_initials, names=None):
    target = normalize_entry_text(input_initials)
    if names is not None:
        exact = [i for i, name in enumerate(names)
                 if (normalize_entry_text(name) if isinstance(input_initials, _SelectedEntry)
                     or _name_base(target) != target else _name_base(name)) == target]
        if exact:
            return exact
    return [i for i, init_set in enumerate(initials_list) if target in init_set]


def _has_record_value(val):
    if val is None:
        return False
    if isinstance(val, str):
        return val.strip() != ''
    return True


def _kind_from_score(score):
    return SHEET_KIND_EXAM if score != 1 else SHEET_KIND_HOMEWORK


def _kind_label(kind):
    return '成绩' if kind == SHEET_KIND_EXAM else '作业'


def _entry_label(kind):
    return '首字母+分数' if kind == SHEET_KIND_EXAM else '纯首字母'


def _confirm_mismatch_write(col_kind, input_kind, name, score):
    ch = _instant_choice(
        f'当前列是{_kind_label(col_kind)}列，但你输入的是{_kind_label(input_kind)}格式，'
        f'是否在{name}行填入 {score}？(y/n): ',
        {'y', 'n'}, preserve_input=True
    )
    return ch == 'y'


def classify_sheet(ws):
    for row in range(2, ws.max_row + 1):
        for col in range(2, ws.max_column + 1):
            val = ws.cell(row, col).value
            if _has_record_value(val):
                try:
                    if float(val) != 1:
                        return SHEET_KIND_EXAM
                except (ValueError, TypeError):
                    return SHEET_KIND_EXAM
    for row in range(2, ws.max_row + 1):
        for col in range(2, ws.max_column + 1):
            if _has_record_value(ws.cell(row, col).value):
                return SHEET_KIND_HOMEWORK
    return 'empty'


# ====== 断点续传 meta 管理 ======

def _ensure_meta(wb):
    if META_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(META_SHEET)
        ws.cell(1, 1).value = 'sheet'
        ws.cell(1, 2).value = 'col'
        ws.cell(1, 3).value = 'task'
        ws.cell(1, 4).value = 'time'
        ws.cell(1, 5).value = 'digest'
        ws.cell(1, META_PENDING_STATUS_COL).value = 'status'
        ws.cell(1, META_KIND_SHEET_COL).value = 'kind_sheet'
        ws.cell(1, META_KIND_VALUE_COL).value = 'kind'
        ws.cell(1, META_KIND_TIME_COL).value = 'kind_time'
        ws.cell(1, META_KIND_COL_COL).value = 'kind_col'
        ws.cell(1, META_KIND_TASK_COL).value = 'kind_task'
    else:
        ws = wb[META_SHEET]
        ws.cell(1, META_PENDING_STATUS_COL).value = ws.cell(1, META_PENDING_STATUS_COL).value or 'status'
        ws.cell(1, META_KIND_SHEET_COL).value = ws.cell(1, META_KIND_SHEET_COL).value or 'kind_sheet'
        ws.cell(1, META_KIND_VALUE_COL).value = ws.cell(1, META_KIND_VALUE_COL).value or 'kind'
        ws.cell(1, META_KIND_TIME_COL).value = ws.cell(1, META_KIND_TIME_COL).value or 'kind_time'
        ws.cell(1, META_KIND_COL_COL).value = ws.cell(1, META_KIND_COL_COL).value or 'kind_col'
        ws.cell(1, META_KIND_TASK_COL).value = ws.cell(1, META_KIND_TASK_COL).value or 'kind_task'
    ws.sheet_state = 'veryHidden'
    return wb[META_SHEET]


def _calc_digest(ws, col):
    """计算列的数据摘要，用于检测外部修改"""
    parts = []
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row, col).value
        if val is not None:
            parts.append(f'{row}:{val}')
    return '/'.join(parts)


def _write_meta(wb, sheet_name, col, task_name, digest, order=None, history=None):
    ws = _ensure_meta(wb)
    ts = datetime.now().strftime('%Y-%m-%d %H:%M')
    row = ws.max_row + 1
    ws.cell(row, 1).value = sheet_name
    ws.cell(row, 2).value = col
    ws.cell(row, 3).value = task_name
    ws.cell(row, 4).value = ts
    ws.cell(row, 5).value = digest
    ws.cell(row, META_PENDING_STATUS_COL).value = 'pending'
    for key, value in (('register_headers', ProgressStore._headers(wb[sheet_name])),
                       ('register_order', order or []), ('register_history', history or {})):
        column = next((c for c in range(1, ws.max_column + 1)
                       if ws.cell(1, c).value == key), ws.max_column + 1)
        ws.cell(1, column).value = key
        ws.cell(row, column).value = json.dumps(value, ensure_ascii=False, separators=(',', ':'))


def _read_meta(wb, with_headers=False, with_order=False, with_history=False):
    """返回未完成任务列表 [(sheet, col, task, time_str, digest), ...]"""
    if META_SHEET not in wb.sheetnames:
        return []
    ws = wb[META_SHEET]
    extra_keys = ((['register_headers'] if with_headers else []) + (['register_order'] if with_order else [])
                  + (['register_history'] if with_history else []))
    extra_cols = [next((c for c in range(1, ws.max_column + 1)
                       if ws.cell(1, c).value == key), None) for key in extra_keys]
    tasks = []
    for row in range(2, ws.max_row + 1):
        sname = ws.cell(row, 1).value
        col = ws.cell(row, 2).value
        task = ws.cell(row, 3).value
        ts = ws.cell(row, 4).value
        digest = ws.cell(row, 5).value
        status = ws.cell(row, META_PENDING_STATUS_COL).value
        if status and str(status).strip().lower() != 'pending':
            continue
        if sname and col and task:
            try:
                col = int(col)
            except (TypeError, ValueError):
                continue
            item = (sname, col, task, ts or '', digest or '')
            tasks.append(item + tuple(ws.cell(row, c).value if c else None for c in extra_cols))
    return tasks


def _clear_meta(wb, sheet_name, col):
    if META_SHEET not in wb.sheetnames:
        return
    ws = wb[META_SHEET]
    for row in range(ws.max_row, 1, -1):
        try:
            meta_col = int(ws.cell(row, 2).value)
        except (TypeError, ValueError):
            continue
        if ws.cell(row, 1).value == sheet_name and meta_col == col:
            ws.cell(row, META_PENDING_STATUS_COL).value = 'done'


def _get_sheet_kind_info(wb, sheet_name):
    if META_SHEET not in wb.sheetnames:
        return None
    ws = wb[META_SHEET]
    for row in range(ws.max_row, 1, -1):
        if ws.cell(row, META_KIND_SHEET_COL).value != sheet_name:
            continue
        kind = ws.cell(row, META_KIND_VALUE_COL).value
        if kind not in (SHEET_KIND_HOMEWORK, SHEET_KIND_EXAM):
            continue
        return {
            'kind': kind,
            'time': ws.cell(row, META_KIND_TIME_COL).value or '',
            'col': ws.cell(row, META_KIND_COL_COL).value,
            'task': ws.cell(row, META_KIND_TASK_COL).value or '',
        }
    return None


def _get_sheet_kind(wb, sheet_name):
    info = _get_sheet_kind_info(wb, sheet_name)
    return info['kind'] if info else None


def _set_sheet_kind(wb, sheet_name, kind, task_name='', col=None):
    if kind not in (SHEET_KIND_HOMEWORK, SHEET_KIND_EXAM):
        return
    ws = _ensure_meta(wb)
    row = None
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, META_KIND_SHEET_COL).value == sheet_name:
            row = r
            break
    if row is None:
        row = ws.max_row + 1
    ws.cell(row, META_KIND_SHEET_COL).value = sheet_name
    ws.cell(row, META_KIND_VALUE_COL).value = kind
    ws.cell(row, META_KIND_TIME_COL).value = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    ws.cell(row, META_KIND_COL_COL).value = col
    ws.cell(row, META_KIND_TASK_COL).value = task_name


def _infer_column_kind(ws, col):
    seen = False
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row, col).value
        if not _has_record_value(val):
            continue
        seen = True
        try:
            if float(val) != 1:
                return SHEET_KIND_EXAM
        except (ValueError, TypeError):
            return SHEET_KIND_EXAM
    return SHEET_KIND_HOMEWORK if seen else None


def _column_has_records(ws, col):
    for row in range(2, ws.max_row + 1):
        if _has_record_value(ws.cell(row, col).value):
            return True
    return False


def _sheet_effective_kind(wb, sheet_name, ws):
    info = _get_sheet_kind_info(wb, sheet_name)
    if info:
        return info['kind']
    return classify_sheet(ws)


def _sheet_meta_time(wb, sheet_name):
    info = _get_sheet_kind_info(wb, sheet_name)
    return info['time'] if info else ''


def _candidate_sheet_map(candidates):
    sheet_map = {}
    for si, ni in candidates:
        sheet_map.setdefault(si, []).append(ni)
    return sheet_map


def _choose_sheet_from_candidates(wb, sheets_info, candidates, raw, kind, prefer_latest=False, interactive=True):
    sheet_map = _candidate_sheet_map(candidates)
    if not sheet_map:
        return None
    if len(sheet_map) == 1:
        return next(iter(sheet_map))

    if prefer_latest:
        dated = [
            (_sheet_meta_time(wb, sheets_info[si][0]), si)
            for si in sheet_map
            if _sheet_meta_time(wb, sheets_info[si][0])
        ]
        if dated:
            dated.sort(reverse=True)
            latest_time, latest_si = dated[0]
            if len(dated) == 1 or dated[1][0] != latest_time:
                return latest_si

    if not interactive:
        return None
    print(f'\n“{raw}”匹配多个{_kind_label(kind)}表:')
    items = []
    for si in sorted(sheet_map.keys()):
        sn = sheets_info[si][0]
        ns = sheets_info[si][2]
        matched_names = [ns[ni] for ni in sheet_map[si]]
        time_text = _sheet_meta_time(wb, sn)
        suffix = f'，上次登记 {time_text}' if time_text else ''
        items.append((si, f'{sn}: {", ".join(matched_names)}{suffix}'))
    return choose_option('请选择表格: ', items, preserve_input=True)


def _choose_between_existing_and_new(wb, sheets_info, existing_si, empty_candidates, kind, interactive=True):
    empty_map = _candidate_sheet_map(empty_candidates)
    if not empty_map:
        return existing_si
    if not interactive:
        return None

    old_name = sheets_info[existing_si][0]
    print()
    items = [(existing_si, f'{old_name}（新增一列）')]
    for si in sorted(empty_map.keys()):
        items.append((si, f'{sheets_info[si][0]}（新表）'))

    return choose_option('选择登记表: ', items, preserve_input=True)


def _iter_homework_headers(wb, sheets_info):
    for sname, ws, _, _, _ in sheets_info:
        if _sheet_effective_kind(wb, sname, ws) != SHEET_KIND_HOMEWORK:
            continue
        for col in range(2, ws.max_column + 1):
            value = ws.cell(1, col).value
            if value is None:
                continue
            name = str(value).strip()
            if name and _column_has_records(ws, col):
                yield sname, ws, col, name


def _top_homework_names_by_frequency(wb, sheets_info):
    counts = {}
    first_order = {}
    for _, _, _, name in _iter_homework_headers(wb, sheets_info):
        counts[name] = counts.get(name, 0) + 1
        first_order.setdefault(name, len(first_order))
    return sorted(counts, key=lambda name: (-counts[name], first_order[name]))


def _latest_homework_name_from_meta(wb, sheets_info, excluded):
    candidates = []
    for sname, ws, _, _, _ in sheets_info:
        info = _get_sheet_kind_info(wb, sname)
        if not info or info['kind'] != SHEET_KIND_HOMEWORK or not info['time']:
            continue
        candidates.append((str(info['time']), sname, ws))

    for _, _, ws in sorted(candidates, reverse=True):
        info = _get_sheet_kind_info(wb, ws.title)
        if info:
            try:
                col = int(info['col'])
            except (TypeError, ValueError):
                col = None
            if col and 1 < col <= ws.max_column:
                value = ws.cell(1, col).value
                if value is not None:
                    name = str(value).strip()
                    if name and name not in excluded and _column_has_records(ws, col):
                        return name
            task = str(info['task']).strip() if info['task'] else ''
            if task and task not in excluded:
                return task
        for col in range(ws.max_column, 1, -1):
            value = ws.cell(1, col).value
            if value is None:
                continue
            name = str(value).strip()
            if name and name not in excluded and _column_has_records(ws, col):
                return name
    return None


def get_homework_name_suggestions(wb, sheets_info):
    ranked = _top_homework_names_by_frequency(wb, sheets_info)
    suggestions = ranked[:2]
    if len(ranked) >= 3:
        third = _latest_homework_name_from_meta(wb, sheets_info, set(suggestions))
        if third is None:
            third = next((name for name in ranked if name not in suggestions), None)
        if third and third not in suggestions:
            suggestions.append(third)
    return suggestions


def input_task_name(wb, sheets_info):
    suggestions = get_homework_name_suggestions(wb, sheets_info)
    if suggestions:
        print(_ui('\n常用名称:', 'title'))
        for i, name in enumerate(suggestions, 1):
            print(f'  {i}. {name}')
        prompt = f'\n登记名称（输入名称或选 1-{len(suggestions)}）: '
    else:
        prompt = '\n登记名称: '

    while True:
        text = input(_ui(prompt, 'title')).strip()
        if text.isdigit():
            idx = int(text) - 1
            if 0 <= idx < len(suggestions):
                return suggestions[idx]
        if text:
            return text
        prompt = '请输入名称: '


def _select_first_sheet(wb, sheets_info, input_initials, raw, kind, interactive=True):
    typed_candidates = []
    empty_candidates = []

    for si, (sname, ws, names, init_list, _) in enumerate(sheets_info):
        matches = _match_students(init_list, input_initials, names)
        if not matches:
            continue
        sheet_kind = _sheet_effective_kind(wb, sname, ws)
        for ni in matches:
            if sheet_kind == kind:
                typed_candidates.append((si, ni))
            elif sheet_kind == 'empty':
                empty_candidates.append((si, ni))

    if typed_candidates:
        existing_si = _choose_sheet_from_candidates(
            wb, sheets_info, typed_candidates, raw, kind, prefer_latest=True, interactive=interactive
        )
        if existing_si is None:
            return None
        if empty_candidates:
            chosen = _choose_between_existing_and_new(
                wb, sheets_info, existing_si, empty_candidates, kind, interactive=interactive
            )
            return chosen if chosen is not None or not interactive else existing_si
        return existing_si

    if empty_candidates:
        return _choose_sheet_from_candidates(
            wb, sheets_info, empty_candidates, raw, kind, prefer_latest=False, interactive=interactive
        )

    return None


def _print_final_stats(ws, names, rows, col, file_path, homework_name, sname, sheet_kind=None):
    entries = []
    for i, row in enumerate(rows):
        val = ws.cell(row, col).value
        if _has_record_value(val):
            try:
                entries.append((names[i], float(val)))
            except (ValueError, TypeError):
                entries.append((names[i], 1))
    submitted = len(entries)
    scores = [s for _, s in entries]
    is_exam = sheet_kind == SHEET_KIND_EXAM or (sheet_kind is None and any(s != 1 for s in scores))
    print(_ui(f'\n已保存 · {os.path.basename(file_path)}', 'ok'))
    print(_ui(f'{sname} / {homework_name}', 'title'))
    print(f'  已登记: {submitted} 人')
    if is_exam and scores:
        avg = sum(scores) / len(scores)
        sorted_scores = sorted(scores)
        n = len(sorted_scores)
        if n % 2 == 1:
            median = sorted_scores[n // 2]
        else:
            median = (sorted_scores[n // 2 - 1] + sorted_scores[n // 2]) / 2
        if median == int(median):
            median = int(median)
        max_score = max(scores)
        top_names = [n for n, s in entries if s == max_score]
        max_score_text = str(int(max_score)) if max_score == int(max_score) else str(max_score)
        std_dev = (sum((s - avg) ** 2 for s in scores) / len(scores)) ** 0.5
        _print_columns([f'平均分: {avg:.1f}', f'中位数: {median}', f'标准差: {std_dev:.1f}'])
        print(f'  最高分: {max_score_text}（{" ".join(top_names)}）')
        _print_columns([f'{cutoff}以上: {sum(s >= cutoff for s in scores)} 人' for cutoff in (130, 120, 100, 90)])


class ProgressStore:
    def __init__(self, file_path):
        self.path = os.path.abspath(file_path)
        self.sidecar = self.path + '.register.json'
        self.data = None
        self.base = []
        self.stamp = self._stamp()
        if os.path.exists(self.sidecar):
            try:
                with open(self.sidecar, encoding='utf-8') as f:
                    self.data = json.load(f)
                required = {'version', 'id', 'sheet', 'col', 'task', 'kind',
                            'created', 'headers', 'roster', 'changes'}
                if not isinstance(self.data, dict) or not required <= self.data.keys():
                    raise ValueError
                if self.data['version'] != 1:
                    raise ValueError
            except (ValueError, TypeError) as exc:
                raise ValueError('进度文件无法读取，已保留原文件：' + self.sidecar) from exc

    @property
    def has_pending(self):
        return self.data is not None

    def _stamp(self):
        stat = os.stat(self.path)
        return stat.st_mtime_ns, stat.st_size

    def changed(self):
        return self._stamp() != self.stamp

    @staticmethod
    def _headers(ws):
        return [[type(ws.cell(1, col).value).__name__, str(ws.cell(1, col).value)]
                for col in range(1, ws.max_column + 1)]

    @staticmethod
    def _rows(ws, col):
        return [(str(ws.cell(row, 1).value).strip(), row, ws.cell(row, col).value)
                for row in range(2, ws.max_row + 1)
                if ws.cell(row, 1).value is not None and str(ws.cell(row, 1).value).strip()]

    def _write(self, data=None):
        temporary = self.sidecar + '.tmp.' + str(os.getpid())
        try:
            with open(temporary, 'w', encoding='utf-8') as f:
                json.dump(self.data if data is None else data, f, ensure_ascii=False, allow_nan=False,
                          separators=(',', ':'))
                f.flush()
                os.fsync(f.fileno())
            os.replace(temporary, self.sidecar)
        except (TypeError, ValueError) as exc:
            raise ValueError('进度包含无法保存的值，原进度文件已保留') from exc
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)

    def _info(self):
        return {key: self.data[key] for key in ('sheet', 'col', 'task', 'kind', 'created')}

    @staticmethod
    def _rebase_history(ws, col, entries, roster, created=False):
        if not isinstance(entries, list) or not isinstance(roster, list):
            return []
        current = [[name, row] for name, row, _ in ProgressStore._rows(ws, col)]
        locations = {}
        for name, row in current:
            locations.setdefault(name, []).append(row)
        original_names = [item[0] if isinstance(item, list) else item for item in roster]
        result = []
        for entry in entries:
            if not isinstance(entry, (list, tuple)) or len(entry) != 4:
                continue
            row, old, name, new = entry
            if row == -1:
                if created:
                    result.append([-1, None, None, None])
                continue
            if not isinstance(name, str):
                continue
            matches = locations.get(name, [])
            if row is not None:
                if len(matches) == 1 and original_names.count(name) == 1:
                    row = matches[0]
                elif roster != current or row not in matches:
                    row = None
            result.append([row, old, name, new])
        return result

    def begin(self, wb, sheet, col, task, kind, created=False, pending_col=None, order=None, history=None):
        if self.has_pending:
            raise ValueError('尚有未提交的登记进度，请先恢复或保存')
        ws = wb[sheet]
        base = self._rows(ws, col)
        history = history if isinstance(history, dict) else {}
        entries = self._rebase_history(ws, col, history.get('entries', []), history.get('roster', []))
        if created:
            entries.insert(0, [-1, None, None, None])
        data = {'version': 1, 'id': os.urandom(16).hex(), 'sheet': sheet,
                     'col': col, 'task': task, 'kind': kind, 'created': bool(created),
                     'pending_col': col if pending_col is None else pending_col,
                     'headers': self._headers(ws),
                     'roster': [[name, row] for name, row, _ in base], 'changes': [],
                     'order': [name for name, _, _ in _registration_records(ws, col, order)],
                     'history': entries}
        self._write(data)
        self.data, self.base = data, base
        return self._info()

    def checkpoint(self, wb, kind=None, history=None):
        if not self.has_pending:
            return
        ws = wb[self.data['sheet']]
        col = self.data['col']
        changes = []
        for name, row, old in self.base:
            new = ws.cell(row, col).value
            if new != old:
                changes.append({'name': name, 'row': row, 'old': old, 'new': new})
        data = dict(self.data, changes=changes,
                    order=[name for name, _, _ in _registration_records(ws, col, self.data.get('order'))])
        if kind is not None:
            data['kind'] = kind
        if history is not None:
            data['history'] = list(history)
        self._write(data)
        self.data = data

    def discard(self):
        if os.path.exists(self.sidecar):
            os.unlink(self.sidecar)
        self.data = None
        self.base = []

    @staticmethod
    def _subsequence(needles, values):
        pos = 0
        for value in values:
            if pos < len(needles) and needles[pos] == value:
                pos += 1
        return pos == len(needles)

    def _column(self, ws):
        before, after = self.data['headers'], self._headers(ws)
        index = self.data['col'] - 1
        if not 0 <= index < len(before):
            raise ValueError('进度中的列位置无效，已保留进度')
        candidates = [i for i, value in enumerate(after) if value == before[index]]
        if len(candidates) != 1 or before.count(before[index]) > 1:
            candidates = [i for i in candidates
                          if self._subsequence(before[:index], after[:i])
                          and self._subsequence(before[index + 1:], after[i + 1:])]
        if len(candidates) != 1:
            raise ValueError('登记列已移动或重名，无法唯一定位，已保留进度：' + self.data['task'])
        return candidates[0] + 1

    def _latest(self):
        for _ in range(2):
            stamp = self._stamp()
            wb = load_workbook_safe(self.path)
            if stamp == self._stamp():
                return wb, stamp
            wb.close()
        raise RuntimeError('表格又有更新，请重试保存')

    def _committed(self, wb):
        if META_SHEET not in wb.sheetnames:
            return False
        ws = wb[META_SHEET]
        columns = [col for col in range(1, ws.max_column + 1)
                   if ws.cell(1, col).value == 'register_progress_id']
        return any(ws.cell(row, col).value == self.data['id']
                   for col in columns for row in range(2, ws.max_row + 1))

    def _merge(self, wb):
        sheet = self.data['sheet']
        if sheet not in wb.sheetnames or wb[sheet].sheet_state != 'visible':
            raise ValueError('登记工作表已删除或隐藏，已保留进度：' + sheet)
        ws = wb[sheet]
        col = create_homework_column(ws, self.data['task']) if self.data['created'] else self._column(ws)
        base = self._rows(ws, col)
        locations = {}
        for name, row, _ in base:
            locations.setdefault(name, []).append(row)
        same_roster = self.data['roster'] == [[name, row] for name, row, _ in base]
        original_names = [item[0] if isinstance(item, list) else item for item in self.data['roster']]
        targets = []
        for change in self.data['changes']:
            rows = locations.get(change['name'], [])
            if len(rows) == 1 and original_names.count(change['name']) == 1:
                targets.append(rows[0])
            elif len(rows) > 1 and same_roster and change.get('row') in rows:
                targets.append(change['row'])
            else:
                raise ValueError('学生已改名、删除或同名，无法唯一定位，已保留进度：' + change['name'])
        notices = []
        for change, row in zip(self.data['changes'], targets):
            current = ws.cell(row, col).value
            if current == change['old'] or current == change['new']:
                ws.cell(row, col).value = change['new']
            else:
                notices.append(change['name'] + '已在表格中更新，保留表格中的值')
        info = self._info()
        info['col'] = col
        return wb, info, notices, base

    def restore(self, wb=None):
        if not self.has_pending:
            if wb is None:
                wb, stamp = self._latest()
            else:
                stamp = self._stamp()
            self.stamp = stamp
            return wb, None, []
        latest, stamp = self._latest()
        if self._committed(latest):
            self.discard()
            self.stamp = stamp
            return latest, None, ['上次操作已完成，已清理恢复记录']
        latest, info, notices, base = self._merge(latest)
        previous_data, previous_base = self.data, self.base
        self.data = dict(self.data, **info)
        self.data['history'] = self._rebase_history(
            latest[info['sheet']], info['col'], previous_data.get('history', []),
            previous_data['roster'], info['created'])
        self.base = base
        self.data['headers'] = self._headers(latest[info['sheet']])
        self.data['roster'] = [[name, row] for name, row, _ in base]
        try:
            self.checkpoint(latest)
        except (OSError, ValueError, RuntimeError):
            self.data, self.base = previous_data, previous_base
            raise
        self.stamp = stamp
        return latest, info, notices

    def commit(self, complete, cancel=False):
        if not self.has_pending:
            wb, self.stamp = self._latest()
            return wb, None, []
        for attempt in range(2):
            latest, stamp = self._latest()
            if self._committed(latest):
                self.discard()
                self.stamp = stamp
                return latest, None, ['上次操作已完成，已清理恢复记录']
            if cancel and self.data['created']:
                self.discard()
                self.stamp = stamp
                return latest, None, []
            if cancel:
                info, notices = self._info(), []
                sheet = info['sheet']
                if sheet not in latest.sheetnames or latest[sheet].sheet_state != 'visible':
                    raise ValueError('登记工作表已删除或隐藏，已保留进度：' + sheet)
                info['col'] = self._column(latest[sheet])
            else:
                latest, info, notices, _ = self._merge(latest)
            sheet, col = info['sheet'], info['col']
            if not info['created'] and META_SHEET in latest.sheetnames:
                meta = latest[META_SHEET]
                for row in range(2, meta.max_row + 1):
                    if (meta.cell(row, 1).value == sheet
                            and meta.cell(row, 2).value == self.data.get('pending_col', col)
                            and meta.cell(row, 3).value == info['task']):
                        meta.cell(row, META_PENDING_STATUS_COL).value = 'done'
            meta = _ensure_meta(latest)
            if cancel:
                ws = latest[sheet]
                for cells in ws.iter_rows(min_col=col, max_col=col):
                    cells[0].value = None
                has_records = any(_has_record_value(cell.value)
                                  for cells in ws.iter_rows(min_row=2, min_col=2) for cell in cells)
                for row in range(2, meta.max_row + 1):
                    if meta.cell(row, META_KIND_SHEET_COL).value != sheet:
                        continue
                    if not has_records:
                        meta.cell(row, META_KIND_VALUE_COL).value = None
                    if not has_records or (
                            meta.cell(row, META_KIND_COL_COL).value == self.data.get('pending_col', col)
                            and meta.cell(row, META_KIND_TASK_COL).value == info['task']):
                        for c in (META_KIND_TIME_COL, META_KIND_COL_COL, META_KIND_TASK_COL):
                            meta.cell(row, c).value = None
            else:
                if info['kind']:
                    _set_sheet_kind(latest, sheet, info['kind'], info['task'], col)
                if not complete:
                    order = [name for name, _, _ in _registration_records(latest[sheet], col, self.data.get('order'))]
                    history = {
                        'entries': self._rebase_history(latest[sheet], col, self.data.get('history', []),
                                                        self.data['roster']),
                        'roster': [[name, row] for name, row, _ in self._rows(latest[sheet], col)]}
                    _write_meta(latest, sheet, col, info['task'], _calc_digest(latest[sheet], col), order, history)
            marker_col = next((c for c in range(1, meta.max_column + 1)
                               if meta.cell(1, c).value == 'register_progress_id'), meta.max_column + 1)
            meta.cell(1, marker_col).value = 'register_progress_id'
            marker_row = next((r for r in range(2, meta.max_row + 1)
                               if meta.cell(r, META_KIND_SHEET_COL).value == sheet), meta.max_row + 1)
            meta.cell(marker_row, marker_col).value = self.data['id']
            try:
                safe_save(latest, self.path, expected_stamp=stamp)
            except RuntimeError as exc:
                latest.close()
                if attempt or str(exc) != '表格又有更新，请重试保存':
                    raise
                continue
            self.stamp = self._stamp()
            try:
                self.discard()
            except OSError:
                self.data = None
                notices.append('表格已保存，恢复记录将在下次启动时清理')
            return latest, None if cancel else info, notices


def _scan_sheets(wb):
    sheets = []
    for ws in wb.worksheets:
        if ws.title == META_SHEET or ws.sheet_state != 'visible':
            continue
        names, initials, rows = load_students_with_rows(ws)
        if names:
            sheets.append((ws.title, ws, names, initials, rows))
    return sheets


def _registration_records(ws, col, order=None):
    order = order if isinstance(order, list) else []
    positions = {name: i for i, name in enumerate(order) if isinstance(name, str)}
    records = [item for item in ProgressStore._rows(ws, col) if _has_record_value(item[2])]
    return sorted(records, key=lambda item: positions.get(item[0], len(positions)))


def _registration_message(name, score, kind):
    if kind == SHEET_KIND_EXAM:
        return f'{name} {score}分'
    return name if score == 1 else f'{name} → {score}'


def _show_progress(ws, rows, col, message, done=None):
    if done is None:
        done = sum(_has_record_value(ws.cell(row, col).value) for row in rows)
    tone = 'muted' if '略过' in message else 'warn' if '撤销' in message else 'ok'
    progress = f'已登记 {done} 人'
    print(f'{_ui(message, tone)}  {_ui(progress, "muted")}', flush=True)


def _print_help():
    print(_ui('\n用法', 'title'))
    print('  登记作业：张三 或 zs')
    print('  登记成绩：张三95 或 zs95')
    print('  自动匹配，↑↓选人，回车确认；作业首条按回车')
    print('  成绩：0～150 整数，16～150 且唯一匹配时自动登记')
    print()
    print('  undo    撤销上一次登记')
    print('  clear   清空本次登记')
    print('  status  查看已登记名单')
    print('  save    保存到 Excel 并结束')
    print('  new     暂存当前登记，开始新登记')
    print('临时离开可直接关闭窗口，下次继续。')


def _pending_task(wb, sheets):
    visible = {item[0] for item in sheets}
    tasks = {}
    for sheet, col, task, stamp, digest, saved_headers, saved_order, saved_history in _read_meta(
            wb, with_headers=True, with_order=True, with_history=True):
        if sheet not in visible or col < 2:
            continue
        pending_col = col
        ws = wb[sheet]
        matching = [c for c in range(2, ws.max_column + 1)
                    if str(ws.cell(1, c).value) == str(task)]
        if len(matching) > 1:
            located = []
            try:
                before = json.loads(saved_headers) if saved_headers else None
            except (TypeError, ValueError):
                before = None
            if isinstance(before, list) and 0 < col <= len(before):
                after = ProgressStore._headers(ws)
                if before == after and col in matching:
                    located = [col]
                else:
                    located = [c for c in matching
                               if ProgressStore._subsequence(before[:col - 1], after[:c - 1])
                               and ProgressStore._subsequence(before[col:], after[c:])]
            if len(located) == 1:
                col = located[0]
            else:
                options = [(c, f'{sheet} / {task}（第{c}列）') for c in located or matching]
                col = choose_option('选择同名登记列，回车略过: ', options)
                if col is None:
                    continue
        elif matching:
            col = matching[0]
        else:
            print(f'未找到暂停的登记列“{sheet} / {task}”，已保留该任务记录')
            continue
        try:
            order = json.loads(saved_order) if saved_order else []
        except (TypeError, ValueError):
            order = []
        try:
            history = json.loads(saved_history) if saved_history else None
        except (TypeError, ValueError):
            history = None
        tasks[(sheet, col)] = dict(sheet=sheet, col=col, task=task,
                                   kind=_get_sheet_kind(wb, sheet) or _infer_column_kind(ws, col),
                                   created=False, pending_col=pending_col, order=order, history=history)
    choices = list(tasks.values())
    if len(choices) == 1:
        return choices[0]
    if choices:
        items = [(i, f'{item["sheet"]} / {item["task"]}') for i, item in enumerate(choices)]
        selected = choose_option('请选择继续的任务，回车新建: ', items)
        if selected is not None:
            return choices[selected]
    return None


def _startup_error(message):
    print(_ui(message, 'error'))
    if sys.stdin.isatty():
        try:
            input('\n按回车关闭...')
        except (EOFError, KeyboardInterrupt):
            pass


def _demo():
    path = os.path.abspath('demo.xlsx')
    if os.path.exists(path + '.register.json'):
        raise FileExistsError('已有示例进度，请用 demo.xlsx 继续')
    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = '示例表'
        for name in ('姓名', '张三', '李四', '蓝宝石', '蓝宝山'):
            ws.append([name])
        ws.column_dimensions['A'].width = 16
        with open(path, 'xb') as output:
            wb.save(output)
    finally:
        wb.close()
    return path


def main():
    global _USE_COLOR, _USE_VT
    _USE_COLOR = False
    _USE_VT = False
    if sys.platform == 'win32':
        import ctypes
        ctypes.windll.kernel32.SetConsoleOutputCP(65001)
        ctypes.windll.kernel32.SetConsoleCP(65001)
        try:
            sys.stdout.reconfigure(encoding='utf-8')
            sys.stdin.reconfigure(encoding='utf-8')
        except (AttributeError, OSError):
            pass
        if sys.stdout.isatty():
            try:
                handle = ctypes.c_void_p(msvcrt.get_osfhandle(sys.stdout.fileno()))
                mode = ctypes.c_ulong()
                kernel = ctypes.windll.kernel32
                _USE_VT = bool(kernel.GetConsoleMode(handle, ctypes.byref(mode))
                               and kernel.SetConsoleMode(handle, mode.value | 4))
                _USE_COLOR = _USE_VT and 'NO_COLOR' not in os.environ
            except (OSError, ValueError):
                pass

    print(_ui('拼音登记助手', 'title'))
    if len(sys.argv) == 2 and sys.argv[1] in ('-h', '--help'):
        print('python register.py [名单.xlsx | --demo]')
        _print_help()
        return
    if sys.argv[1:] == ['--demo']:
        try:
            file_path = _demo()
        except FileExistsError:
            _startup_error('已有示例文件或进度。请用 python register.py demo.xlsx 继续。')
            return
        except OSError as exc:
            _startup_error(f'无法创建示例表格：{exc}')
            return
    elif len(sys.argv) == 2:
        file_path = os.path.abspath(sys.argv[1].strip('"'))
    elif len(sys.argv) > 2:
        _startup_error('请一次打开一个 .xlsx 表格。')
        return
    else:
        app_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
        files = sorted(f for f in os.listdir(app_dir)
                       if f.lower().endswith('.xlsx') and not f.startswith(('~', '_')))
        if not files:
            _startup_error('未找到 .xlsx 表格，请拖到程序图标上。')
            return
        selected = 0
        if len(files) > 1:
            try:
                selected = choose_option('请选择表格: ', list(enumerate(files)))
            except (EOFError, KeyboardInterrupt):
                return
        if selected is None:
            return
        file_path = os.path.join(app_dir, files[selected])

    print(_ui(f'\n登记助手 · {os.path.basename(file_path)}', 'title'))
    try:
        wb = load_workbook_safe(file_path)
        store = ProgressStore(file_path)
        active = None
        if store.has_pending:
            wb, active, notices = store.restore(wb)
            for notice in notices:
                print(_ui(notice, 'warn'))
        sheets = _scan_sheets(wb)
        if not sheets:
            _startup_error('未找到姓名名单。')
            return
        if active is None:
            active = _pending_task(wb, sheets)
            if active:
                store.begin(wb, active['sheet'], active['col'], active['task'], active['kind'],
                            pending_col=active['pending_col'], order=active['order'], history=active['history'])
    except FileNotFoundError:
        _startup_error(f'错误: 找不到文件 {file_path}')
        return
    except (OSError, ValueError, RuntimeError, KeyError, zipfile.BadZipFile) as exc:
        _startup_error(f'错误: 无法读取表格或恢复进度 - {exc}')
        return
    except (EOFError, KeyboardInterrupt):
        return

    history = list(store.data.get('history', [])) if active else []
    if active:
        homework_name = active['task']
        _, ws, names, _, rows = next(item for item in sheets if item[0] == active['sheet'])
        print(_ui(f'\n正在接续：{active["sheet"]} / {homework_name}', 'title'), flush=True)
    else:
        try:
            homework_name = input_task_name(wb, sheets)
        except (EOFError, KeyboardInterrupt):
            return
    print(_ui('save 完成  |  undo 撤销  |  clear 清空  |  help 帮助', 'title'))
    if active:
        records = _registration_records(ws, active['col'], store.data.get('order'))
        for done, (name, _, score) in enumerate(records, 1):
            _show_progress(ws, rows, active['col'], _registration_message(name, score, active['kind']), done)
        if not records:
            print(_ui('已登记 0 人', 'muted'))

    def finish(complete):
        nonlocal wb, active, sheets
        if active is None:
            print('尚未登记')
            return True
        try:
            store.checkpoint(wb, active['kind'])
            waiting = False
            while True:
                try:
                    wb, active, notices = store.commit(complete)
                    break
                except PermissionError:
                    if not complete or not _file_is_locked(file_path):
                        raise
                    if not waiting:
                        print(_ui('请关闭 Excel 中的表格，登记助手会自动保存。', 'warn'), flush=True)
                        waiting = True
                    while _file_is_locked(file_path):
                        time.sleep(0.5)
            sheets = _scan_sheets(wb)
        except (OSError, ValueError, RuntimeError, zipfile.BadZipFile) as exc:
            print(_ui(f'未写入 Excel，进度已保留：{exc}', 'error'))
            return False
        for notice in notices:
            print(_ui(notice, 'warn'))
        if active is None:
            return True
        _, ws, names, _, rows = next(item for item in sheets if item[0] == active['sheet'])
        if complete:
            _print_final_stats(ws, names, rows, active['col'], file_path,
                               active['task'], active['sheet'], active['kind'])
        else:
            _show_progress(ws, rows, active['col'], '已暂存，下次继续')
        return True

    def refresh_workbook():
        nonlocal wb, sheets, active, homework_name, history
        if not store.changed():
            return None
        wb, info, notices = store.restore()
        sheets = _scan_sheets(wb)
        if info:
            active = info
            homework_name = info['task']
        elif active:
            active = None
            homework_name = input_task_name(wb, sheets)
        history = list(store.data.get('history', [])) if info else []
        for notice in notices:
            print(_ui(notice, 'warn'))
        return sheets, active

    pending_entries = []
    while True:
        try:
            raw = pending_entries.pop(0) if pending_entries else _read_registration(sheets, active, refresh_workbook)
            raw = _correct_entry(*raw, sheets=sheets, active=active) if isinstance(raw, tuple) else raw.strip()
        except _NextEntry as exc:
            raw = str(exc)
        except (EOFError, KeyboardInterrupt):
            finish(False)
            return
        if not raw:
            continue
        try:
            command = normalize_entry_text(raw)
            if command in ('clear', '清空', 'cancel', '取消'):
                if active is None:
                    print('尚未登记')
                    continue
                while True:
                    try:
                        answer = _instant_choice('确认清除本次登记？(y/n): ',
                                                 {'y', 'n'}, preserve_input=True)
                        break
                    except _NextEntry:
                        pass
                if answer != 'y':
                    continue
                wb, active, notices = store.commit(True, cancel=True)
                sheets = _scan_sheets(wb)
                history.clear()
                pending_entries.clear()
                for notice in notices:
                    print(_ui(notice, 'warn'))
                print('已清空')
                while True:
                    try:
                        restart = _instant_choice('开始新统计？(y/n): ', {'y', 'n'}, preserve_input=True)
                        break
                    except _NextEntry:
                        pass
                if restart == 'n':
                    return
                homework_name = input_task_name(wb, sheets)
                continue
            refresh_workbook()

            if command in ('save', 'stop', 'quit', 'exit', '完成', '退出'):
                complete = command in ('save', '完成')
                if finish(complete):
                    if complete and sys.stdin.isatty():
                        try:
                            input('\n按回车关闭...')
                        except (EOFError, KeyboardInterrupt):
                            pass
                    return
                continue
            if command in ('help', '帮助', '?'):
                _print_help()
                continue
            if command in ('new', '新建'):
                if not finish(False):
                    continue
                active = None
                history.clear()
                homework_name = input_task_name(wb, sheets)
                continue
            if command == 'status':
                if active:
                    _, ws, names, initials, rows = next(item for item in sheets if item[0] == active['sheet'])
                    done = {i for i, row in enumerate(rows) if _has_record_value(ws.cell(row, active['col']).value)}
                    scores = {i: ws.cell(rows[i], active['col']).value for i in done} if active['kind'] == SHEET_KIND_EXAM else None
                    show_status(names, done, homework_name, scores)
                else:
                    print('尚未登记')
                continue
            if command in ('undo', 'revoke', 'chexiao', '撤销'):
                if not history or active is None:
                    print('无可撤销记录')
                    continue
                _, ws, names, initials, rows = next(item for item in sheets if item[0] == active['sheet'])
                row, old_value, name, recorded_value = history[-1]
                if row == -1:
                    store.discard()
                    ws.delete_cols(active['col'])
                    _clear_meta(wb, active['sheet'], active['col'])
                    active = None
                    history.pop()
                    print('已撤销新建列')
                else:
                    if row is None or ws.cell(row, active['col']).value != recorded_value:
                        store.checkpoint(wb, active['kind'], history=history[:-1])
                        history.pop()
                        print(_ui(f'{name}已在表格中变更，未撤销', 'warn'))
                        continue
                    cell = ws.cell(row, active['col'])
                    current_value = cell.value
                    cell.value = old_value
                    try:
                        store.checkpoint(wb, active['kind'], history=history[:-1])
                    except (OSError, ValueError, RuntimeError):
                        cell.value = current_value
                        raise
                    history.pop()
                    _show_progress(ws, rows, active['col'], f'已撤销 {name}')
                continue

            try:
                target, score, input_kind = parse_entry(raw)
            except ValueError as exc:
                print(_ui(str(exc), 'warn'))
                continue
            if active:
                _, ws, names, initials, rows = next(item for item in sheets if item[0] == active['sheet'])
                sname = active['sheet']
                col = active['col']
            else:
                si = _select_first_sheet(wb, sheets, target, raw, input_kind)
                if si is None:
                    matching_sheets = [(sn, sheet) for sn, sheet, ns, init, _ in sheets
                                       if _match_students(init, target, ns)]
                    if not matching_sheets:
                        pending_entries.append((raw, score if input_kind == SHEET_KIND_EXAM else None))
                    elif any(_sheet_effective_kind(wb, sn, sheet) in (input_kind, 'empty')
                             for sn, sheet in matching_sheets):
                        print('已跳过')
                    else:
                        label = _kind_label(input_kind)
                        print(_ui(f'未找到匹配的{label}表，请使用{label}表或仅含姓名的空表。', 'warn'))
                    continue
                sname, ws, names, initials, rows = sheets[si]
                col = None
            matches = _match_students(initials, target, names)
            if not matches:
                pending_entries.append((raw, score if input_kind == SHEET_KIND_EXAM else None))
                continue
            candidates = [i for i in matches if col is None or not _has_record_value(ws.cell(rows[i], col).value)]
            if not candidates:
                _show_progress(ws, rows, col, f'{target}：已登记，略过')
                continue
            if len(candidates) == 1:
                i = candidates[0]
            elif sys.stdin.isatty() and _USE_VT:
                registered = {n for n, row in enumerate(rows)
                              if col is not None and _has_record_value(ws.cell(row, col).value)}
                entry = _LiveEntry(names, initials, input_kind, registered=registered)
                entry.text = raw
                entry._refresh()
                selected = _read_live_entry(entry)
                if not isinstance(selected, _SelectedEntry):
                    pending_entries.append(selected)
                    continue
                target, score, input_kind = parse_entry(selected)
                i = entry.matches[entry.position]
            else:
                i = choose_option(f'“{raw}”请选择同学，回车略过: ',
                                  [(n, names[n]) for n in candidates], preserve_input=True)
                if i is None:
                    continue
            row = rows[i]
            old_value = ws.cell(row, col).value if col else None
            kind = active['kind'] if active else input_kind
            if kind and kind != input_kind:
                if not _confirm_mismatch_write(kind, input_kind, names[i], score):
                    print('已跳过')
                    continue
            kind = kind or input_kind
            if active is None:
                col = create_homework_column(ws, homework_name)
                try:
                    store.begin(wb, sname, col, homework_name, kind, created=True)
                except (OSError, ValueError, RuntimeError):
                    ws.delete_cols(col)
                    raise
                active = dict(sheet=sname, col=col, task=homework_name, kind=kind, created=True)
                history = list(store.data['history'])
                print(_ui(f'{sname} / {homework_name}', 'title'))
            ws.cell(row, col).value = score
            try:
                store.checkpoint(wb, kind, history=history + [[row, old_value, names[i], score]])
            except (OSError, ValueError, RuntimeError):
                ws.cell(row, col).value = old_value
                raise
            active['kind'] = kind
            history.append([row, old_value, names[i], score])
            message = _registration_message(names[i], score, kind)
            _show_progress(ws, rows, col, message)
        except _NextEntry as exc:
            pending_entries.append(str(exc))
            print('已跳过')
        except (EOFError, KeyboardInterrupt):
            finish(False)
            return
        except (OSError, ValueError, RuntimeError, zipfile.BadZipFile) as exc:
            print(_ui(f'[ERROR] {exc}', 'error'))


if __name__ == '__main__':
    main()
