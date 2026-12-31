"""仅供测试复用原有打分，正式入口不得调用。"""
import json
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

from 读取账表 import 字段, 规范, 展开表头, 匹配表头, 读取布局, 工作表部件
from 接入专用格式 import 打开源, 定位专用表头, 名称映射, 源标记, 原始预览


维度覆盖 = {
    '部门': ('部门', '部门编码'),
    '子科目': ('子科目', '子科目编码'),
    '产品': ('产品', '产品编码'),
    '项目': ('项目', '项目编码'),
    '往来': ('往来', '往来编码'),
    '客户': ('客户', '客户编码'),
    '供应商': ('供应商', '供应商编码'),
    '个人': ('个人', '个人编码'),
    '银行': ('银行', '银行编码'),
    '银行账号': ('银行账号',),
    '贷款银行': ('贷款银行', '贷款银行编码'),
    '辅助记录': ('辅助维度', '辅助编码', '辅助名称', '维度组合', '合并辅助'),
    '组合': ('组合',),
}
列归属 = {column: name for name, columns in 维度覆盖.items() for column in columns}
别名 = {key: labels | 名称映射.get('级次' if key == '科目级次' else key, set()) for key, labels in 名称映射.items()}


def 追加方案(files, extra, 行规则=None):
    """测试调用正式入口时，替模型补一份方案。已经带方案、查看结构或旧参数时不补。"""
    extra = tuple(str(item) for item in extra)
    if any(flag in extra for flag in ('--版式方案', '--查看结构', '--表头别名', '--指定列')):
        return extra
    plan = 写出(files,行规则)
    if plan is None:
        return extra
    return extra + ('--版式方案', plan)


def 写出(files,行规则=None):
    entries = {}
    for file in files:
        entry = 一份(Path(file))
        if entry is None:
            return None
        if 行规则 and entry['类型']=='余额表' and entry.get('读取')!='专用格式':
            entry['行规则']=行规则
        entries[Path(file).name] = entry
    handle = tempfile.NamedTemporaryFile('w', suffix='.json', delete=False, encoding='utf-8')
    json.dump(entries, handle, ensure_ascii=False)
    handle.close()
    return handle.name


def 一份(path):
    if path.suffix.casefold() in ('.xlsx', '.xlsm'):
        return 工作簿(path)
    return 旧表(path)


def 工作簿(path):
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        parts = dict(工作表部件(path))
        found = []
        for sheet in book.worksheets:
            if sheet.sheet_state != 'visible' or sheet.title not in parts:
                continue
            sheet.reset_dimensions()
            raw = list(sheet.iter_rows(max_row=120, values_only=True))
            if not raw:
                continue
            merges, _ = 读取布局(path, parts[sheet.title])
            grid = 展开表头(raw, merges)
            tokens = {规范(value) for row in raw for value in row}
            special = None
            if (tokens & 源标记 or any(str(value or '').startswith('账面') for row in raw for value in row)) and not tokens & 字段['组合']:
                special = 定位专用表头(grid, f'{path.name} / {sheet.title}', 别名, {})
            if special:
                end, kind, columns, _ = special
                found.append((sheet.title, end, kind, columns, True))
                continue
            normalized = [[规范(value) for value in row] for row in grid]
            best = None
            for kind in ('序时账', '余额表'):
                hit = 匹配表头(kind, normalized, {}, 120)
                if hit and (best is None or hit[0] > best[0]):
                    best = hit[0], hit[1], kind, {field: cols for field, (_, cols) in hit[2].items()}
            if best:
                _, end, kind, columns = best
                found.append((sheet.title, end, kind, columns, False))
        if len(found) != 1:
            return None
        title, end, kind, columns, special = found[0]
        return 整理(title, end, kind, columns, special)
    finally:
        book.close()


def 旧表(path):
    with 打开源(path) as sheets:
        found = []
        for title, visibility, rows, _, _ in sheets:
            if visibility != 'visible':
                continue
            raw = 原始预览(rows, 120)
            if not raw:
                continue
            grid = 展开表头(raw, [])
            tokens = {规范(value) for row in raw for value in row}
            special = None
            if tokens & 源标记 or any(str(value or '').startswith('账面') for row in raw for value in row):
                special = 定位专用表头(grid, f'{path.name} / {title}', 别名, {})
            if special:
                end, kind, columns, _ = special
                found.append((title, end, kind, columns, True))
                continue
            normalized = [[规范(value) for value in row] for row in grid]
            best = None
            for kind in ('序时账', '余额表'):
                hit = 匹配表头(kind, normalized, {}, 120)
                if hit and (best is None or hit[0] > best[0]):
                    best = hit[0], hit[1], kind, {field: cols for field, (_, cols) in hit[2].items()}
            if best:
                _, end, kind, columns = best
                found.append((title, end, kind, columns, False))
        if len(found) != 1:
            return None
        title, end, kind, columns, special = found[0]
        entry = 整理(title, end, kind, columns, True)
        return entry


def 整理(title, end, kind, columns, special):
    chosen = {}
    for field, cols in columns.items():
        if isinstance(cols, int):
            cols = [cols]
        if len(cols) == 1:
            chosen[field] = cols[0]
    if chosen.get('账面借方') == chosen.get('借方'):
        chosen.pop('账面借方', None)
    if chosen.get('账面贷方') == chosen.get('贷方'):
        chosen.pop('账面贷方', None)
    if '借方' not in chosen and '账面借方' in chosen:
        chosen['借方'] = chosen.pop('账面借方')
    if '贷方' not in chosen and '账面贷方' in chosen:
        chosen['贷方'] = chosen.pop('账面贷方')
    occupied = {}
    for field, col in list(chosen.items()):
        if col in occupied:
            chosen.pop(field, None)
        else:
            occupied[col] = field
    dims = []
    for field in chosen:
        name = 列归属.get(field)
        if name and name not in dims:
            dims.append(name)
    if '组合' in chosen and len(dims) > 1:
        chosen.pop('组合', None)
        dims = [name for name in dims if name != '组合']
    elif '组合' in chosen and '科目编码' in chosen:
        chosen.pop('科目编码', None)
    entry = {
        '类型': kind,
        '工作表': title,
        '表头末行': end,
        '辅助维度': dims,
        '列': {field: get_column_letter(col + 1) for field, col in chosen.items()},
    }
    if special:
        entry['读取'] = '专用格式'
    return entry
