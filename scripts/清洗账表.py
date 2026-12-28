"""把同类账户组合账表转换成借贷两列。"""
import argparse
from time import monotonic
from 批量判断 import (汇集疑点, 交接, 输入指纹, 规则明细, 写资料, 特征, 复用版式,
                 核查复用, 保存版式, 复用判断, 已验证方案, 行有效规则, 行候选, 候选列, 占位值, _有效对)
from collections import Counter, defaultdict
from dataclasses import replace
from datetime import date
import json
import ntpath
from pathlib import Path
import re
import sys
import tempfile
from zipfile import BadZipFile

try:
    from openpyxl import load_workbook
    from openpyxl.utils.cell import column_index_from_string, get_column_letter
    from openpyxl.utils.exceptions import InvalidFileException
    import xlsxwriter
except ImportError as exc:
    raise SystemExit('缺少 Excel 读写组件。请由 Agent 按技能中的安装说明补齐后再运行。') from exc

from 读取账表 import 输入错误, 字段, 规范, 文本, 有值, 标识, 读表, 查看结构, 金额, 位置, 核实分录日期, 行会计期间, 金额文字, 判别期初形态, 净额毛额差额说明
from 接入专用格式 import 辅助表, 核对列, 应用辅助, 标记上级, 查看旧表, 直接下级, 维度资料, 维度来源, 采用维度, 读专用格式, 核对上级, 汇总, 标注配套候选
import 辅助复核


ROOT = Path(__file__).resolve().parents[1]
表名 = {'序时账':'序时账', '余额表':'科目余额表'}
表头 = {
    '序时账': ['日期','凭证类型','凭证号','摘要','科目编码','科目名称','借方金额','贷方金额','辅助核算编码','辅助核算名称','一级编码','一级科目','期间'],
    '余额表': ['科目编码','科目名称','辅助核算编码','辅助核算名称',
             '期初余额(借方)','期初余额(贷方)','累计发生额(借方)','累计发生额(贷方)','期末余额(借方)','期末余额(贷方)','科目级次'],
}
原金额 = {'序时账': ('借方发生额','贷方发生额'), '余额表': ('期初净额','借方发生额','贷方发生额','期末净额')}
金额列 = {'序时账': (6,7), '余额表': (4,6,7,8)}
可选来源 = {1,3,5,6,7,8,9,'loan','interest','year','literal','currency'}
期间格式 = re.compile(r'\d{4}-(?:0[1-9]|1[0-2])~\d{4}-(?:0[1-9]|1[0-2])')


def 准备参数():
    p = argparse.ArgumentParser(description='按已确认的版式方案清洗序时账或科目余额表。')
    p.add_argument('--输入', type=Path, nargs='+', help='一个或多个源工作簿，顺序随意')
    p.add_argument('--序时账', type=Path, help='已确认此文件为序时账时使用')
    p.add_argument('--余额表', type=Path, help='已确认此文件为余额表时使用')
    p.add_argument('--工作表', help='只提供一个文件时，限制到指定工作表')
    p.add_argument('--序时账工作表')
    p.add_argument('--余额表工作表')
    p.add_argument('--公司标识', help='账套未标注时使用已经确认的本批公司标识')
    p.add_argument('--余额期间', help='专用格式余额表未标注期间时，使用已核实的起止月份，例如 2025-01~2025-12')
    p.add_argument('--序时期间', help='序时账未标注期间时，使用已核实的起止月份')
    p.add_argument('--输出目录', type=Path, help='年度文件夹的上层目录，默认在第一份原表旁的“账表清洗结果”内')
    p.add_argument('--批次名称', help='多公司总核对表显示的名称，默认“本批公司”')
    p.add_argument('--预检', action='store_true', help='识别、对账并报告歧义，不生成结果文件')
    p.add_argument('--科目规则', type=Path, help='补充规则文件，不得覆盖已有类别')
    p.add_argument('--判断目录', type=Path, help='本次交接疑点和判断的独立目录')
    p.add_argument('--等待秒数', type=int, default=300)
    p.add_argument('--复用方案', type=Path, help='由本机已验证的版式和判断，新表仍校验结构')
    p.add_argument('--可复核版', action='store_true',help='允许显式保留尚未选定的主辅助，禁止作为定稿')
    p.add_argument('--表头别名', type=Path, help='用户确认的表头别名文件')
    p.add_argument('--指定列', type=Path, help='用户确认的列位置文件，用于解决重名列')
    p.add_argument('--查看结构', action='store_true', help='只查看工作表、合并区域、列位置和样例行')
    p.add_argument('--样例行数', type=int, default=18, help='查看结构时读取前多少行')
    p.add_argument('--版式方案', type=Path, help='Agent 根据原表证据整理的版式与字段位置')
    p.add_argument('--表头扫描行数', type=int, default=120)
    p.add_argument('--金额小数位', type=int, choices=range(0,7), default=2)
    return p.parse_args()


def 选择文件():
    if sys.platform != 'win32':
        raise 输入错误('请由 Agent 传入选好的工作簿。文件选择窗口面向 Windows。')
    try:
        from tkinter import Tk, filedialog, TclError
    except ImportError as exc:
        raise 输入错误('本机没有可用的 Windows 文件选择组件，请让 Agent 传入选好的文件。') from exc
    try:
        root = Tk()
        root.withdraw()
        try:
            files = filedialog.askopenfilenames(title='选择序时账、余额表或核算项目表', filetypes=[('账表文件','*.xlsx *.xlsm *.xls *.tsv *.txt')])
            if not files:
                raise 输入错误('未选择文件。')
            return [Path(name) for name in files]
        finally:
            root.destroy()
    except TclError as exc:
        raise 输入错误('当前无法打开文件选择窗口，请通过 Agent 提供文件。') from exc


def 载入规则(override):
    exact = json.loads((ROOT/'references'/'科目规则.json').read_text(encoding='utf-8-sig'))
    updates = json.loads(override.read_text(encoding='utf-8-sig')) if override else {}
    if not isinstance(updates, dict):
        raise 输入错误('科目规则文件应以科目编码为索引。')
    for code, row in updates.items():
        if (not isinstance(row, list) or len(row) not in (3,4) or
            not all(isinstance(v,str) and v.strip() for v in row[:2]) or
            not isinstance(row[2],(str,int)) or isinstance(row[2],bool) or
            (row[2] not in 可选来源 and not (isinstance(row[2],str) and row[2].startswith('专用格式:') and 规范(row[2][5:]))) or
            (row[2] == 'literal') != (len(row) == 4) or
            (len(row) == 4 and (not isinstance(row[3],str) or not row[3].strip()))):
            raise 输入错误(f'科目 {code} 的自定义规则格式不完整，请核对科目名、维度和取值来源。')
    return exact, updates


def 统一公司(books):
    codes, by_name, by_code = set(), {}, {}
    for book in books:
        for row in book.行:
            if row.名称作标识 or row.后备标识:
                continue
            code, name = row.编码[0], row.名称.get(1)
            codes.add(code)
            if not name:
                continue
            for catalog,key,value in ((by_code,code,name),(by_name,name,code)):
                prior, loc = catalog.setdefault(key,(value,row.位置))
                if prior != value:
                    raise 输入错误(f'公司标识冲突：「{key}」对应「{prior}」和「{value}」，来源为 {loc}、{row.位置}。')
    for book in books:
        for row in book.行:
            if not row.名称作标识 and not row.后备标识:
                continue
            if row.后备标识 and row.编码[0] in codes and row.编码[0] not in by_name:
                continue
            name = row.编码[0]
            if name in by_name:
                code = by_name[name][0]
                if name not in codes or name==code:
                    row.编码 = (code,*row.编码[1:])
                    continue
            if name in codes and by_code.get(name,(None,))[0] != name:
                raise 输入错误(f'{row.位置} 的公司名称「{name}」与另一公司编码重名，请核实来源。')


def 核实余额期间(book):
    periods = {}
    for row in book.行:
        if not row.期间:
            continue
        period = 行会计期间(row)
        if not period:
            continue
        key = row.编码[0],row.编码[3]
        prior,loc = periods.get(key,(period,row.位置))
        if not (period.startswith(prior) or prior.startswith(period)):
            raise 输入错误(f'{loc} 和 {row.位置} 是同公司同科目不同期间的科目余额（{prior}、{period}），请按期间分别导出。')
        if len(period)>=len(prior):
            periods[key] = period,row.位置


def 识别分户余额(book, precision=2):
    """空公司行仅在同科目的公司金额能独立对回时作为集团控制数。"""
    if not book.集团控制:
        if '维度组合' not in book.字段 or any(r.科目级次 is not None for r in book.行):
            return
        plain = {(r.编码[0],r.编码[3]) for r in book.行 if not r.维度原文}
        if not any(r.维度原文 and (r.编码[0],r.编码[3]) in plain for r in book.行):
            return
    controls = {}
    subtotals = {}
    # 同一公司同一科目按出现顺序，第一条空维度行是汇总，后面的空维度行是未填名称的明细。
    空维度明细 = set()
    for row in book.行:
        if row.维度原文:
            continue
        key = row.编码[0],row.编码[3]
        if key in subtotals:
            空维度明细.add(id(row))
            continue
        subtotals[key] = row
    amounts = defaultdict(lambda:[0,0,0,0])
    for (_,code),row in subtotals.items():
        for i,value in enumerate(row.金额):
            amounts[code][i] += value
    for pos,code,values in book.集团控制:
        if code in controls or tuple(amounts.get(code,(0,0,0,0))) != values:
            raise 输入错误(f'{pos} 公司为空，科目 {code} 的四项金额无法唯一对回各公司汇总。')
        controls[code] = values
    if controls and not any(code in amounts and any(values) for code,values in controls.items()):
        raise 输入错误(f'{book.集团控制[0][0]} 缺少可验证的非零公司汇总，无法确认空白行的归属。')
    hierarchy = {key:1 for key in subtotals}
    for key,children in sorted(直接下级(subtotals).items(),key=lambda pair:len(pair[0][1])):
        for child in children:
            hierarchy[key[0],child.编码[3]] = hierarchy[key]+1
    details = defaultdict(list)
    for row in book.行:
        key = row.编码[0],row.编码[3]
        if key not in subtotals:
            raise 输入错误(f'{row.位置} 的辅助行找不到同公司的科目汇总。')
        if row.维度原文 or id(row) in 空维度明细:
            row.行类型,row.科目级次 = '辅助明细',None
            if id(row) in 空维度明细:
                row.行类型 = '未列明辅助项目'
                row.辅助指定 = ('','未列明辅助项目','原行未填辅助名称')
            details[key].append(row)
        else:
            row.行类型 = '科目汇总'
            if row.科目级次 is None:
                row.科目级次 = hierarchy[key]
    for key,rows in details.items():
        if 向量合计((r.金额 for r in rows),4)!=subtotals[key].金额:
            detail = 净额毛额差额说明(subtotals[key].金额, 向量合计((r.金额 for r in rows), 4), precision)
            if not controls:
                raise 输入错误(f'{subtotals[key].位置} 的辅助金额与公司科目行不符，无法确认是否为汇总行；{detail}')
            book.警示.append((subtotals[key].位置, '辅助金额未覆盖科目',
                             f'科目和原辅助明细分别保留；{detail}'))
    book.行 = [r for key,parent in subtotals.items() for r in (parent,*details[key])]


def 载入别名(file):
    if not file:
        return {}
    data = json.loads(file.read_text(encoding='utf-8-sig'))
    if not isinstance(data,dict):
        raise 输入错误('表头别名应以字段为索引。')
    result = {}
    for k, names in data.items():
        if k not in 字段 or not isinstance(names,list) or not names or not all(isinstance(n,str) and 规范(n) for n in names):
            raise 输入错误(f'无效的表头别名：{k}')
        result[k] = {规范(n) for n in names}
    return result


def 载入指定列(file):
    if not file:
        return {}
    data = json.loads(file.read_text(encoding='utf-8-sig'))
    if not isinstance(data,dict) or not data.keys() <= 表名.keys():
        raise 输入错误('指定列文件需要以「序时账」或「余额表」分类。')
    result = {}
    for kind, mapping in data.items():
        if not isinstance(mapping,dict) or not mapping.keys() <= 字段.keys():
            raise 输入错误(f'{kind} 的指定列文件含不认识的字段。')
        result[kind] = {}
        for key, value in mapping.items():
            if not isinstance(value,str) or not re.fullmatch('[A-Za-z]{1,3}',value.strip()):
                raise 输入错误(f'{kind}「{key}」的指定列应为 Excel 列字母。')
            col = column_index_from_string(value.strip())
            if col > 16384:
                raise 输入错误(f'{kind}「{key}」的指定列超出 Excel 范围。')
            result[kind][key] = col-1
    return result


方案类型 = {'序时账','余额表','核算项目明细表','核算项目余额表'}
方案列 = set(字段) | {'末级','级次','合并辅助','账面借方','账面贷方','年','月','币种'}
维度覆盖 = {
    '部门': ('部门','部门编码'),
    '子科目': ('子科目','子科目编码'),
    '产品': ('产品','产品编码'),
    '项目': ('项目','项目编码'),
    '往来': ('往来','往来编码'),
    '客户': ('客户','客户编码'),
    '供应商': ('供应商','供应商编码'),
    '个人': ('个人','个人编码'),
    '银行': ('银行','银行编码'),
    '银行账号': ('银行账号',),
    '贷款银行': ('贷款银行','贷款银行编码'),
    '辅助记录': ('辅助维度','辅助编码','辅助名称','维度组合','合并辅助'),
    '组合': ('组合',),
}
列归属 = {column: name for name, columns in 维度覆盖.items() for column in columns}


def 检查辅助维度(name, dims, fields):
    if not isinstance(dims, list) or any(not isinstance(item, str) or item not in 维度覆盖 for item in dims):
        raise 输入错误(f'{name} 的辅助维度要写成名称列表。确认原表没有辅助维度时写 []。')
    if '组合' in dims and len(dims) > 1:
        raise 输入错误(f'{name} 把拼接列和其他辅助维度写在一起。请先对照同一笔记录，独立列够用就不要选拼接列。')
    missing = [item for item in dims if not any(key in fields for key in 维度覆盖[item])]
    if missing:
        raise 输入错误(f'{name} 确认了辅助维度「{"、".join(missing)}」，列里没有对应列。')
    extra = [key for key in fields if 列归属.get(key) and 列归属[key] not in dims]
    if extra:
        raise 输入错误(f'{name} 的列里还有尚未确认的辅助维度：{"、".join(extra)}。不会把没确认的维度当成没有。')


def 载入版式(file, input_names, data=None):
    if data is None:
        if not file:
            return {}
        data = json.loads(file.read_text(encoding='utf-8-sig'))
    if not isinstance(data,dict) or not data or len(input_names) != len(set(input_names)) or not data.keys() <= set(input_names):
        raise 输入错误('版式方案需以本次输入中互不重名的文件名为索引。')
    required = {'类型','工作表','表头末行','列','辅助维度'}
    allowed = required | {'公司标识','会计期间','凭证续行','读取','发生额','附页'}
    result = {}
    for name,entry in data.items():
        if not isinstance(entry,dict) or '辅助维度' not in entry:
            raise 输入错误(f'{name} 尚未确认辅助维度。确认原表没有时写 []，脚本不会把没写的当成没有。')
        if not required <= entry.keys() <= allowed:
            raise 输入错误(f'{name} 的版式方案应包含类型、工作表、表头末行、列和辅助维度。')
        kind,title,end,fields = (entry[key] for key in ('类型','工作表','表头末行','列'))
        if not isinstance(kind,str) or kind not in 方案类型 or not isinstance(title,str) or not title.strip():
            raise 输入错误(f'{name} 的版式方案需要有效的类型和工作表名称。')
        if entry.get('读取') not in (None,'通用','专用格式'):
            raise 输入错误(f'{name} 的读取方式只能是「通用」或「专用格式」。')
        if '凭证续行' in entry and (kind != '序时账' or not isinstance(entry['凭证续行'],bool)):
            raise 输入错误(f'{name} 的「凭证续行」只有序时账可用，且需要填写 true 或 false。')
        if type(end) is not int or not 1 <= end <= 10000 or not isinstance(fields,dict) or not fields.keys() <= 方案列:
            raise 输入错误(f'{name} 的版式方案表头行号或字段不合法。')
        检查辅助维度(name, entry['辅助维度'], fields)
        columns = {}
        for key,value in fields.items():
            if not isinstance(value,str) or not re.fullmatch('[A-Za-z]{1,3}',value.strip()):
                raise 输入错误(f'{name} 的「{key}」需要填写 Excel 列字母。')
            col = column_index_from_string(value.strip())
            if col > 16384 or col-1 in columns.values():
                raise 输入错误(f'{name} 的「{key}」指定列超出范围或重复。')
            columns[key] = col-1
        if '公司标识' in entry and (not isinstance(entry['公司标识'],str) or not 有值(entry['公司标识'])):
            raise 输入错误(f'{name} 的公司标识需要填写来自原表的实际标识。')
        if '会计期间' in entry:
            period = entry['会计期间']
            if (not isinstance(period,str) or
                not 期间格式.fullmatch(period) or period[:7] > period[8:]):
                raise 输入错误(f'{name} 的余额表期间需要填写起止月份，例如 2025-01~2025-12。')
        groups = 解析发生额(name, entry.get('发生额'), columns)
        appendix = 解析附页(name, entry.get('附页'))
        result[name] = {**entry,'列':columns}
        if groups:
            result[name]['发生额'] = groups
        if appendix:
            result[name]['附页'] = appendix
    return result


def 列号(name, label, letter):
    if not isinstance(letter, str) or not re.fullmatch(r'[A-Za-z]{1,3}', letter.strip()):
        raise 输入错误(f'{name} 的「{label}」需要填写 Excel 列字母。')
    col = column_index_from_string(letter.strip())
    if col > 16384:
        raise 输入错误(f'{name} 的「{label}」指定列超出范围。')
    return col - 1


def 解析发生额(name, raw, columns):
    if raw is None:
        return None
    if not isinstance(raw, dict) or set(raw) != {'本期', '累计'}:
        raise 输入错误(f'{name} 的发生额要同时写出本期和本年累计的借方、贷方列。')
    groups = {}
    for label, pair in raw.items():
        if not isinstance(pair, dict) or set(pair) != {'借方', '贷方'}:
            raise 输入错误(f'{name} 的{label}发生额要写出借方和贷方两列。')
        groups[label] = {side: 列号(name, f'{label}{side}', pair[side]) for side in ('借方', '贷方')}
        if groups[label]['借方'] == groups[label]['贷方']:
            raise 输入错误(f'{name} 的{label}借方和贷方不能是同一列。')
    selected = (columns.get('借方'), columns.get('贷方'))
    if selected not in {(pair['借方'], pair['贷方']) for pair in groups.values()}:
        raise 输入错误(f'{name} 已选的借方、贷方不是本期或本年累计中的一组，脚本不会另找其他列。')
    return groups


def 解析附页(name, raw):
    if raw is None:
        return None
    if not isinstance(raw, dict) or set(raw) != {'工作表', '表头末行', '列'}:
        raise 输入错误(f'{name} 的附页要写明工作表、表头末行，以及行号和级次两列。')
    title, end, fields = raw['工作表'], raw['表头末行'], raw['列']
    if not isinstance(title, str) or not title.strip() or type(end) is not int or not 1 <= end <= 10000:
        raise 输入错误(f'{name} 的附页工作表或表头末行无效。')
    if not isinstance(fields, dict) or set(fields) != {'行号', '级次'}:
        raise 输入错误(f'{name} 的附页要指定行号列和级次列，脚本不会按页名自行寻找。')
    return {'工作表': title.strip(), '表头末行': end,
            '列': {key: 列号(name, f'附页{key}', fields[key]) for key in ('行号', '级次')}}


def 指定列公司(path, layout):
    """只使用模型确认的名称、编码或后备公司标识。"""
    columns = {key: col for key, col in layout.get('列', {}).items() if key in ('公司', '公司编码')}
    fallback = layout.get('公司标识')
    if not columns:
        return {'公司标识': fallback} if fallback else {}
    title, end = layout['工作表'], layout['表头末行']
    found = {}
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        if title not in book.sheetnames:
            return {}
        for number, row in enumerate(book[title].iter_rows(min_row=end + 1), end + 1):
            for key, col in columns.items():
                if col >= len(row):
                    continue
                cell = row[col]
                value = 标识(cell, 位置(path.name, title, number)) if key == '公司编码' else 文本(cell.value)
                if not 有值(value):
                    continue
                if found.setdefault(key, value) != value:
                    return {}
    finally:
        book.close()
    return found or ({'公司标识': fallback} if fallback else {})


def 早查公司(inp,layouts):
    """只比较两表都明确给出的同类标识，完整读取后再核对名称和编码关系。"""
    if len(inp) != 2 or any(file.suffix.casefold() not in ('.xlsx','.xlsm') for _,file,_ in inp):
        return
    left, right = [file for _,file,_ in inp]
    left_ids = 指定列公司(left, layouts.get(left.name, {}))
    right_ids = 指定列公司(right, layouts.get(right.name, {}))
    比较公司(left.name,right.name,left_ids,right_ids)


def 比较公司(left,right,left_ids,right_ids):
    for key in ('公司编码', '公司', '公司标识'):
        if key not in left_ids or key not in right_ids:
            continue
        a, b = left_ids[key], right_ids[key]
        same = a == b if key == '公司编码' else 规范(a) == 规范(b)
        if not same:
            raise 输入错误(
                f'两份文件各自明确标注的公司不同，疑似混入了不同批次的账表：'
                f'{left} 为「{a}」，{right} 为「{b}」。请分开清洗或先核实文件。')
        return


def 核实已读公司(inputs,layouts):
    """在已解析数据上比较同类标识，不另读整张原表。"""
    ids = []
    for book in inputs:
        fields = layouts[book.文件]['列']
        current = {}
        for field in ('公司编码','公司'):
            if field in fields:
                values = {r.编码[0] if field=='公司编码' else r.名称.get(1) for r in book.行
                          if (not r.名称作标识 and not r.后备标识) or field=='公司'}
                values.discard(None)
                if len(values)==1:
                    current[field] = next(iter(values))
                elif len(values)>1:
                    return
        if not current and layouts[book.文件].get('公司标识'):
            current['公司标识'] = layouts[book.文件]['公司标识']
        ids.append(current)
    比较公司(inputs[0].文件,inputs[1].文件,*ids)


def 补充规则(title):
    leaf = re.split(r'[-－_]', title)[-1].strip()
    account_kind = re.sub(r'^重分类[_-]', '', title)
    if title.endswith(('结转','结转损益')):
        return '结转类别', 'literal', title
    if account_kind.startswith('银行存款'):
        return '银行账户（名称和账号）', 5
    if account_kind.startswith('库存现金'):
        currency = next((c for c in ('人民币','美元','欧元','港币','日元') if c in title), None)
        return ('币种','literal',currency) if currency else None
    if account_kind.startswith('其他货币资金'):
        return '结算账户', 5
    if account_kind.startswith(('应付长期借款利息','应付短期借款利息')) or (account_kind.startswith('应付利息') and '借款' in title):
        return '贷款银行', 'interest'
    if account_kind.startswith('应付利息'):
        return '付息对象', 8
    if account_kind.startswith(('长期借款','短期借款')):
        return '贷款银行', 'loan'
    if account_kind.startswith(('应收应付中转','虚拟银行中转')):
        return '中转用途', 'literal', leaf
    if account_kind.startswith(('应收','应付账款','应付票据','应付股利','其他应付','其他应收','预付','预收','合同负债','合同资产')):
        return '往来单位或个人', 8
    if account_kind.startswith(('长期股权投资','实收资本','股本')):
        return ('被投资单位' if account_kind.startswith('长期股权投资') else '股东'), 8
    if account_kind.startswith(('固定资产','累计折旧','无形资产','累计摊销')) and leaf != title:
        return ('固定资产类别' if account_kind.startswith(('固定资产','累计折旧')) else '无形资产类别'), 'literal', leaf
    if account_kind.startswith(('应付职工薪酬','管理费用')):
        return '归属部门', 3
    if account_kind.startswith(('开发成本','开发产品','投资性房地产','主营业务收入','主营业务成本','销售费用')):
        return '归属项目', 7
    if account_kind.startswith(('应交税费','税金及附加')) and leaf != title:
        if any(x in title for x in ('房产税','土地使用税','土地增值税','预交增值税','简易计税')):
            return '涉税项目', 7
        return ('税率档' if re.fullmatch(r'\d+(?:\.\d+)?%|其他税率', leaf) else '税种或核算项目'), 'literal', leaf
    return None


def 一级科目资料(books):
    explicit, inferred = defaultdict(set), defaultdict(set)
    for book in books:
        for row in book.行:
            code, title = row.编码[3], row.名称.get(4,'')
            if row.一级编码 and row.一级科目:
                explicit[row.一级编码].add(row.一级科目)
            if re.fullmatch(r'\d{4}',code) and title:
                explicit[code].add(title)
            if re.fullmatch(r'\d{5,}',code) and title:
                prefix,*children = re.split(r'[-－_＞>]',title,maxsplit=1)
                if children and prefix.strip():
                    inferred[code[:4]].add(prefix.strip())
    return {key:min(group) for key,group in (inferred | explicit).items() if len({规范(v) for v in group}) == 1}


def 专用格式规则(title, root, general, dimensions):
    base = general or 补充规则(root or title)
    kind = root or title
    known = {d for d in dimensions if 维度来源(d) is not None}
    fixed = base and base[1] in ('loan','interest',5,8,'literal')
    eligible = known
    if fixed:
        if base[1] in ('loan','interest','literal'):
            return base
        eligible = {d for d in known if 维度来源(d) == base[1]}
        if kind.startswith(('应收账款','应收票据','预收','合同负债')):
            eligible = {d for d in eligible if '供应商' not in d}
        if kind.startswith(('应付账款','应付票据','预付')):
            eligible = {d for d in eligible if '客户' not in d}
    elif base:
        preferred = {d for d in known if 维度来源(d) == base[1] and '合同' not in d}
        eligible = preferred
    if len({规范(d) for d in eligible}) > 1:
        return base
    if eligible:
        dim = min(eligible)
        return (base[0] if fixed else dim), f'专用格式:{dim}'
    if base:
        return base
    if dimensions and not known:
        return '辅助维度待核', '维度待核'
    if kind.startswith(('库存商品','发出商品','在途物资','委托加工物资','存货','原材料','周转材料','生产成本')):
        return '商品或物料',6
    if kind.startswith(('营业税金','应交税费','税金及附加','所得税费用','递延所得税')):
        return '税种或纳税项目','literal',title
    if kind.startswith(('投资','交易性金融','债权投资','其他权益','其他债券','租赁负债','长期应收','长期应付','坏账准备')):
        return '交易对象',8
    if kind.startswith(('固定资产','累计折旧','无形资产','累计摊销','使用权资产','在建工程','长期待摊','研发')):
        return '资产或项目',7
    if kind.startswith(('财务费用','费用','营业外','其他业务','其他收益','资产减值','信用资产减值','资产处置',
                        '待处理财产','其他流动','一年内到期','递延收益','资本公积','盈余公积','本年利润','利润分配','以前年度损益')):
        return '会计明细类别','literal',title
    if kind == '库存现金':
        return '币种','currency'
    return None


分段名称 = {3:'部门', 5:'子科目', 6:'产品', 7:'项目', 8:'往来', 9:'银行'}


def 归类无类型辅助(books):
    """原表只有辅助编码、名称而无类型时，按同公司同期间同科目序时账的唯一编码名称确定维度。"""
    journal = next((book for book in books if book.类别 == '序时账'), None)
    if journal is None:
        return
    # 按公司、科目、原编码和名称建立索引，避免同一科目多行待核时反复扫描全部金额行。
    index = defaultdict(list)
    for row in journal.行:
        if not 有值(row.期间) or row.编码[0] == '本批账套':
            continue
        for segment, label in 分段名称.items():
            token, title = row.编码[segment-1], row.名称.get(segment,'')
            if 有值(token) and 有值(title):
                index[(row.编码[0],row.编码[3],规范(token),规范(title))].append((row.期间,label))
    for book in books:
        if book.类别 != '余额表':
            continue
        for row in book.行:
            if row.行类型 != '待核辅助' or not row.辅助记录:
                continue
            dim, code, name = row.辅助记录
            if 有值(dim) or not (有值(code) and 有值(name)):
                continue
            # 未确认的公司标识不能当作两表同公司证据。
            if row.编码[0] == '本批账套':
                continue
            period = book.期间 or row.期间
            if not period or not 期间格式.fullmatch(period):
                continue
            start, end = period.split('~')
            labels = {label for source_period, label in
                      index.get((row.编码[0],row.编码[3],规范(code),规范(name)),())
                      if start <= source_period <= end}
            if len(labels) == 1:
                row.辅助记录 = (next(iter(labels)), code, name)
                row.行类型 = '辅助明细'


def 标注实有维度(books):
    """同一公司、同一期间、同一科目里，只统计原表实际有值的已确认维度。"""
    grouped = defaultdict(set)
    for book in books:
        for row in book.行:
            dims = row.确认维度
            if not dims or dims in (['组合'], ['辅助记录']):
                continue
            period = row.期间 or row.年份 or book.期间 or ''
            key = (row.编码[0], period, row.编码[3])
            for name in dims:
                token, label = row.原列.get(name, ('', ''))
                if 有值(token) or 有值(label):
                    grouped[key].add(name)
    for book in books:
        for row in book.行:
            dims = row.确认维度
            if not dims or dims in (['组合'], ['辅助记录']):
                continue
            period = row.期间 or row.年份 or book.期间 or ''
            row.实有维度 = tuple(sorted(grouped.get((row.编码[0], period, row.编码[3]), ())))


def 账户规则(books, exact, overrides, roots, dimensions, 批量=False):
    account_names = defaultdict(set)
    known = defaultdict(set)
    unresolved_names = {}
    待核科目 = {row.编码[3] for book in books for row in book.行 if row.行类型 == '待核辅助'}
    special, other, detail = set(), set(), set()
    composite = defaultdict(set)
    indexed = defaultdict(list)
    for book in books:
        for row in book.行:
            company = row.编码[0]
            for segment, name in row.名称.items():
                token = row.编码[segment-1]
                if 有值(token) and 有值(name):
                    known[(company,segment,token)].add(name)
            code = row.编码[3]
            indexed[code].append(row)
            if '维度组合' in book.字段:
                composite[code].update(row.维度项)
            is_special = book.补充核对 is not None
            (special if is_special else other).add(code)
            if book.类别 == '序时账' or row.末级:
                detail.add(code)
            raw = row.名称.get(4)
            if 有值(raw):
                account_names[code].add(raw)
            else:
                unresolved_names.setdefault(code,row.位置)

    account_rules, names, questions = {}, {}, []
    def 多项无匹配(rows, base_rule, title):
        return any(len(行候选(row, base_rule, title)) > 1
                   for row in rows
                   if row.行类型 not in ('科目汇总','待核辅助'))
    for code in sorted(account_names.keys() | unresolved_names.keys()):
        candidates = account_names[code]
        normalized = {规范(x) for x in candidates}
        if len(normalized) > 1:
            leaves = {规范(re.split(r'[-_－]', name)[-1]) for name in candidates}
            # 序时账常写短名称，余额表写全路径。末级相同就用分段最多的全称。
            if len(leaves) == 1:
                candidates = {max(candidates, key=lambda name: (len(re.split(r'[-_－]', name)), len(name)))}
            else:
                raise 输入错误(f'科目 {code} 在输入中有多个名称：{"、".join(sorted(candidates))}。请确认科目对应关系。')
        if not candidates:
            questions.append(f'{unresolved_names[code]}，科目 {code} 缺少可验证的科目名称。')
            continue
        source_title = sorted(candidates)[0]
        entry = exact.get(code)
        if entry and 规范(entry[0]) == 规范(source_title):
            rule = tuple(entry[1:])
            if isinstance(rule[1],str) and rule[1].startswith('专用格式:'):
                label = rule[1].split(':',1)[1]
                if dimensions.get(code) and not any(规范(label)==规范(d) for d in dimensions[code]):
                    questions.append(f'科目 {code} 的指定维度「{label}」未在原表找到，请核实科目规则。')
                    continue
            basis = '内置逐科目规则'
        else:
            rule = 补充规则(source_title)
            basis = '按科目名称匹配标准规则'
            if code in special and code not in other:
                rule = 专用格式规则(source_title,roots.get(code[:4]),rule,dimensions.get(code,set()))
                basis = '专用格式科目与源维度'
            elif code in dimensions and not rule:
                labels = dimensions[code]
                可用类型 = {label for label in labels if 维度来源(label) is not None}
                if len(可用类型) == 1:
                    label = next(iter(可用类型))
                    rule = (label,'维度:'+label)
                    basis = '原表辅助类型'
                else:
                    rule = ('辅助维度待核','维度待核')
                    basis = '原表辅助类型无法唯一归类'
            elif code in composite and not rule:
                labels = composite[code]
                if '金融工具' in labels and any(t in source_title for t in ('权益工具','债券','金融资产','金融负债')):
                    rule = ('金融工具','维度:金融工具')
                elif source_title.startswith('内部往来'):
                    rule = ('往来单位或个人',8)
                elif source_title.startswith('专项应付款') and '项目' in labels:
                    rule = ('专项项目','维度:项目')
                elif len(labels)==1:
                    label = next(iter(labels))
                    rule = (label,'维度:'+label)
                else:
                    rule = 专用格式规则(source_title,roots.get(code[:4]),None,set())
                if not rule:
                    rule = ('辅助维度待核','维度待核') if labels else ('原表未列辅助','无辅助')
                basis = '科目性质和原辅助维度'
        candidates = dimensions.get(code,set()) | composite.get(code,set())
        if code in overrides:
            title, label, source, *literal = overrides[code]
            if 规范(title) != 规范(source_title):
                questions.append(f'科目 {code} 的本批规则名称与原表不符。')
                continue
            specific = isinstance(source,str) and source.startswith('专用格式:')
            target = source.split(':',1)[1] if specific else ''
            if specific and candidates and target not in candidates:
                questions.append(f'科目 {code} 的指定维度「{target}」未在原表找到。')
                continue
            if rule and rule[1] not in ('维度待核','无辅助'):
                if (rule[1:] != (source,*literal)
                        and not (specific and 维度来源(target) == rule[1])):
                    questions.append(f'科目 {code} 已有规则「{rule[0]}」，不得改为「{label}」。')
                    continue
                label = rule[0]
            rule = (label, '维度:'+target if specific and code in composite else source, *literal)
            basis = '本批提供规则'
        if 批量 and not rule and code in special and code not in other and candidates:
            rule,basis = ('辅助维度待核','维度待核'),'按原始辅助维度核实'
        if not 批量 and ((not rule and code in special and code not in other and candidates)
                or (rule and rule[1]=='维度待核' and len(candidates)>1
                    and 多项无匹配(indexed[code], rule, source_title))):
            listed = '、'.join(sorted(candidates))
            questions.append(f'科目 {code} {source_title}：原表辅助维度有 {listed}，无法确定保留哪个，请确认后写入科目规则。')
            continue
        if not rule and code in 待核科目:
            rule = ('辅助维度待核','维度待核')
            basis = '原表辅助仅有编码和名称，未能按序时账唯一归类'
        if not rule and code in special and code not in detail:
            rule = ('上级科目','literal',source_title)
            basis = '保留原表科目级次'
        if not rule:
            rows_of = indexed[code]
            confirmed = [row.确认维度 for row in rows_of]
            if confirmed and all(item is not None and item != ['组合'] for item in confirmed):
                usable = [row for row in rows_of if row.确认维度 != ['辅助记录']]
                groups = [set(row.实有维度 or ()) for row in usable]
                nonempty = [group for group in groups if group]
                single = {next(iter(group)) for group in nonempty if len(group) == 1}
                if not usable:
                    rule = ('辅助维度待核','维度待核')
                    basis = '原表辅助记录'
                elif not nonempty:
                    rule = ('原表未列辅助','无辅助')
                    basis = '该科目没有有值的辅助维度'
                elif all(len(group) == 1 for group in nonempty) and len(single) == 1:
                    dim = next(iter(single))
                    rule = (dim, '维度:'+dim)
                    basis = '该科目实际只有一个辅助维度'
                elif 批量 or not 多项无匹配(rows_of, None, source_title):
                    rule,basis = ('辅助维度待核','维度待核'),'按原始辅助维度核实'
                else:
                    listed = '、'.join(sorted(set().union(*nonempty)))
                    questions.append(f'科目 {code} {source_title}：原表辅助维度有 {listed}，请确认主维度并写入科目规则。')
                    continue
            elif 批量 or not 多项无匹配(rows_of, None, source_title):
                rule,basis = ('辅助维度待核','维度待核'),'按原始辅助维度逐行选择'
            else:
                listed = '、'.join(sorted(dimensions.get(code,())))
                suffix = f' 源表候选：{listed}。' if listed else ''
                questions.append(f'科目 {code} {source_title}：现有规则无法确定该保留哪个维度。{suffix}')
                continue
        account_rules[code] = (*rule, basis)
        names[code] = source_title
    if questions:
        details = '\n'.join(questions[:30])
        suffix = f'\n另有 {len(questions)-30} 项。' if len(questions) > 30 else ''
        raise 输入错误('确认以下科目规则后再清洗：\n' + details + suffix)
    return account_rules,names,known


def 项目名称(row, segment, catalog):
    token = row.编码[segment-1]
    direct = row.名称.get(segment)
    candidates = catalog.get((row.编码[0],segment,token), set())
    distinct = {规范(v) for v in candidates}
    if segment == 7 and (token == '9999' or direct == '重分类-项目段'):
        return '', ''
    if not 有值(token):
        return ('',direct) if row.分列 and 有值(direct) else ('','')
    if len(distinct) > 1:
        return '', ''
    if len(distinct) == 1:
        return token,min(candidates)
    if 有值(direct):
        return token,direct
    return '', ''


def 贷款银行(row, catalog):
    code,name = row.贷款行
    if 有值(name):
        return (code if 有值(code) else ''),name
    token, lender = 项目名称(row,8,catalog)
    if token and token != row.编码[0] and (
        (not row.分列 and 有值(row.编码[8])) or any(term in lender for term in ('银行','信用社','信用合作','财务有限','财务公司'))
    ):
        return token,lender
    return '', ''


def 辅助规则(books, rules, catalog, precision=2, review=False):
    loans = defaultdict(set)
    专用代码 = {row.编码[3] for book in books if book.补充核对 is not None for row in book.行}
    for book in books:
        for row in book.行:
            if rules[row.编码[3]][1] != 'loan':
                continue
            bank = 贷款银行(row,catalog)
            contract = row.合同 if row.分列 else row.编码[6]
            if bank[1] and 有值(contract):
                loans[(row.编码[0],contract)].add(bank)

    def 缺项(row,label,reason):
        return '', '', reason

    def 分列维度(row, source):
        """按已选维度的来源复用普通分列段位，取本行有明确字段证据的真实编码和名称。"""
        if not row.分列:
            return '', ''
        if isinstance(source,str):
            if not source.startswith('维度:'):
                return '', ''
            target = 维度来源(source[3:])
        elif isinstance(source,int):
            target = source
        else:
            target = None
        if target is None:
            return '', ''
        for segment,name in 分段名称.items():
            if 维度来源(name) != target:
                continue
            token, title = row.编码[segment-1], row.名称.get(segment,'')
            if 有值(token) and 有值(title):
                return token, title
        return '', ''

    def 从原列(row, source, dims):
        title = row.名称.get(4, '')
        if source in ('loan', 'interest'):
            order = ['贷款银行']
        elif source == 5:
            order = ['银行账号', '银行', '子科目']
        elif source == 9:
            order = ['银行']
        elif source == 3:
            order = ['部门']
        elif source == 6:
            order = ['产品']
        elif source == 7:
            order = ['项目']
        elif source == 8:
            if str(title).startswith(('应付', '预付')):
                order = ['供应商', '个人', '往来', '客户']
            elif str(title).startswith(('应收', '预收', '合同负债', '合同资产')):
                order = ['客户', '个人', '往来', '供应商']
            else:
                order = ['往来', '客户', '供应商', '个人']
        elif isinstance(source, str) and (source.startswith('维度:') or source.startswith('专用格式:')):
            order = [source.split(':', 1)[1]]
        else:
            return None
        fields = [name for name in order if name in dims]
        for name in fields:
            token, label = row.原列.get(name, ('', ''))
            if name == '银行账号':
                number = token or label
                bank = row.原列.get('银行', ('', ''))[1]
                if not (有值(number) or 有值(bank)):
                    continue
                shown = f'{bank} {number}' if bank and number and not 规范(bank).endswith(规范(number)) else (bank or number)
                return number, shown
            if 有值(token) or 有值(label):
                return token, label
        return ('','') if fields and source not in ('loan','interest') else None

    def choose(row):
        if row.辅助指定 is not None:
            return row.辅助指定
        if row.行类型 == '待核辅助':
            _, code, name = row.辅助记录 or ('','','')
            return code, name, (f'原辅助编码 {code or "空"}、名称 {name or "空"}、'
                                f'{金额文字(row.金额, precision)} '
                                f'未能在同公司同期间同科目序时账按编码和名称唯一归类，保留原值待核')
        scope = row.编码[0],row.编码[3]
        rule = rules.get(scope,rules[scope[1]])
        picked_rule = 行有效规则(row, rules, 专用代码)
        if picked_rule is not None:
            if picked_rule[1] == '维度待核' or picked_rule[0] == '待判断':
                if not review:
                    labels = '、'.join(行候选(row, rules.get(scope[1]), row.名称.get(4, '')))
                    raise 输入错误(f'{row.位置} 科目 {scope[1]} 本行候选维度（{labels}）尚未唯一选定，'
                                   '不能猜测输出；请提供判断目录完成判断。')
                return '', '', '主辅助待判断，未确定对象'
            if isinstance(picked_rule[1], str) and picked_rule[1].startswith('维度:'):
                label = picked_rule[1][3:]
                pair = 候选列(row).get(label)
                if pair is None and row.辅助记录 and row.辅助记录[0] == label:
                    pair = row.辅助记录[1:]
                values = list(pair) if isinstance(pair, (list, tuple)) else [pair]
                values = (values + ['', ''])[:2]
                token, name = ('' if not 有值(v) or str(v).strip().lower() in 占位值 else v
                               for v in values)
                if token or name:
                    return token, name, ''
                return '', '', '本行未填所选辅助维度，其他原始维度见右侧维度列'
        if scope in rules and rule[1]=='维度待核':
            return '', '', '主辅助待判断，未确定对象'
        if row.辅助记录 and 有值(row.辅助记录[0]) and 有值(row.辅助记录[2]):
            if 采用维度(row, rule, row.名称.get(4,'')):
                return row.辅助记录[1], row.辅助记录[2], ''
            # 原辅助记录属于另一维度：本行对已选维度有明确分列字段时继续确认规则，不提前返回缺值。
            if not 分列维度(row, rule[1])[0]:
                return '', '', f'原表辅助类型「{row.辅助记录[0]}」与科目规则不符，保留原行待核'
        if row.确认维度 is not None and row.确认维度 not in (['组合'], ['辅助记录']):
            dims = list(row.确认维度)
            if not dims:
                return '', '', ''
            present = list(row.实有维度) if row.实有维度 is not None else dims
            if not present:
                return '', '', ''
            # 两表可能以不同名称表示同一类别，例如产品和存货类别。不能跨类别补位。
            if len(present)==1 and scope not in rules and isinstance(rule[1],str):
                original = present[0]
                if rule[1]=='维度待核' or (rule[1].startswith('维度:') and 维度来源(original) is not None
                                       and 维度来源(original)==维度来源(rule[1][3:])):
                    return *row.原列[original], ''
            picked = 从原列(row, rule[1], present)
            if not picked and isinstance(rule[1],int):
                return '', '', f'原行缺少{rule[0]}，其他原始维度见右侧维度列'
            if scope in rules and not picked:
                return '', '', '本行未填所选辅助维度，其他原始维度见右侧维度列'
            if picked:
                issue = '' if any(picked) else '本行未填所选辅助维度，其他原始维度见右侧维度列'
                return picked[0], picked[1], issue
            if rules[row.编码[3]][1] not in ('loan', 'interest'):
                raise 输入错误(f'{row.位置} 科目 {row.编码[3]} 无法确定主维度，请从{"、".join(present)}中确认科目规则。')
        dimension, source = rule[:2]
        if source=='无辅助':
            return '', '', ''
        if source=='维度待核':
            return 缺项(row,'辅助维度待核','辅助组合无法唯一选定业务维度，原文保留在来源表')
        if row.维度项:
            if isinstance(source,str) and source.startswith('维度:'):
                labels = [source[3:]] if source[3:] in row.维度项 else []
            else:
                labels = [k for k in row.维度项 if 维度来源(k)==source]
                if source in ('loan','interest'):
                    labels = [k for k in ('贷款行','贷款银行','借款银行')
                              if k in row.维度项 and any(有值(x) for x in row.维度项[k])]
                    if not labels and not 有值(row.贷款行[1]) and 有值(row.维度项.get('金融机构',('',''))[1]):
                        labels = ['金融机构']
                preferred = {7:('项目','工程项目'),8:('往来单位','客商','往来对象'),5:('银行账户','银行账号'),
                             3:('部门','成本中心'),6:('物料','商品')}.get(source,())
                match = next((k for k in preferred if k in labels),None)
                if match:
                    labels = [match]
            if len(labels)>1:
                raise 输入错误(f'{row.位置} 的「{dimension}」有多个候选维度：{"、".join(labels)}。')
            if labels:
                token,name = row.维度项[labels[0]]
                token = token if 有值(token) and str(token).strip().lower() not in 占位值 else ''
                name = name if 有值(name) and str(name).strip().lower() not in 占位值 else ''
                if token or name:
                    return token,name,''
        if isinstance(source,str) and source.startswith('维度:'):
            if scope in rules:
                return '', '', '原行缺少所选维度'
            token,name = 分列维度(row, source)
            if 有值(token):
                return token,name,''
            return 缺项(row,dimension+'未记录','原行缺少所选维度')
        if (source in (5,9) or '银行账户' in dimension or dimension=='结算账户') and 有值(row.银行账号):
            return row.银行账号,row.名称.get(5) or row.银行账号,''
        if source == 'literal':
            return '', '', ''
        if source == 'year':
            return (row.年份,row.年份,'') if row.年份 else 缺项(row,'会计年度未记录','会计期间无法确认')
        if source == 'currency':
            return ('',row.币种,'') if row.币种 else 缺项(row,'币种未记录','原表缺币种')
        if source == 'loan':
            if not 有值(row.贷款行[1]) and row.往来冲突:
                raise 输入错误(row.往来冲突)
            token, name = 贷款银行(row,catalog)
        elif source == 'interest':
            contract = row.合同 if row.分列 else row.编码[6]
            candidates = loans.get((row.编码[0],contract), set())
            candidates = set(candidates)
            if 有值(row.贷款行[1]):
                candidates.add(贷款银行(row,catalog))
            names = {规范(name) for _,name in candidates}
            codes = {code for code,_ in candidates if 有值(code)}
            if len(names) > 1 or len(codes) > 1:
                if 有值(row.贷款行[1]):
                    raise 输入错误(f'{row.位置} 的利息贷款银行与同公司同合同的本金资料冲突。请核对贷款银行和合同编码。')
            if len(names) != 1 or len(codes) > 1:
                return '', '', '同公司同合同未唯一匹配贷款银行'
            token = next(iter(codes),'')
            name = min(name for _,name in candidates)
        elif isinstance(source,str) and source.startswith('专用格式:'):
            token,name = '', ''
        else:
            if source == 8 and row.往来冲突:
                raise 输入错误(row.往来冲突)
            token,name = 项目名称(row,source,catalog)
        if token:
            return token,name,''
        if name:
            return '',name,f'{dimension}只有名称，按原行保留'
        if source == 7 and (row.编码[6] == '9999' or row.名称.get(7) == '重分类-项目段'):
            return '', '重分类调整', '重分类项目占位单独留痕'
        label = '往来' if source == 8 else ('项目' if source == 7 else dimension)
        return 缺项(row,f'{label}未记录',f'{dimension}缺值或同一编码名称有冲突')
    return choose


def 前段编码(code):
    """去掉点或横杠的最后一段，得到分段上级编码候选。"""
    cut = max(code.rfind(sep) for sep in '.-')
    return code[:cut] if cut > 0 else ''


def 校验科目级次(book):
    """在同公司同期间的科目汇总行内沿分段编码找真实存在、可唯一定位的最近上级，核对父子级次；不重算级次，证据不足只记待核。"""
    rows = [r for r in book.行 if r.行类型 == '科目汇总']
    if not any(r.科目级次 is not None for r in rows):
        return
    groups = defaultdict(list)
    for row in rows:
        groups[(row.编码[0],行会计期间(row) or book.期间)].append(row)
    for group in groups.values():
        catalog = defaultdict(list)
        for row in group:
            catalog[row.编码[3]].append(row)
        for child in group:
            code, level = child.编码[3], child.科目级次
            parent, walk = None, code
            while walk:
                walk = 前段编码(walk)
                hits = catalog.get(walk) if walk else None
                if not hits:
                    continue
                if len(hits) > 1:
                    book.警示.append((child.位置,'分段上级不唯一',f'科目 {code} 的分段上级 {walk} 在同一公司有多行，无法唯一定位，保留原级次和金额'))
                else:
                    parent = hits[0]
                break
            if parent is None:
                if level is not None and re.fullmatch(r'\d+',code):
                    for end in range(len(code)-1,0,-1):
                        hits = catalog.get(code[:end])
                        if hits:
                            if len(hits) == 1 and hits[0].科目级次 is not None and level <= hits[0].科目级次:
                                book.警示.append((child.位置,'科目级次证据不足',f'科目 {code} 级次 {level} 与纯数字前缀上级 {code[:end]} 级次 {hits[0].科目级次} 相同或倒挂，证据不足，保留原级次和金额'))
                            break
                continue
            if level is None or parent.科目级次 is None:
                book.警示.append((child.位置,'科目级次缺失',f'科目 {code} 与分段上级 {parent.编码[3]} 中有级次空缺，无法核对，保留原值'))
            elif level <= parent.科目级次:
                raise 输入错误(f'科目 {code}（{child.位置}）级次为 {level}，其分段上级 {parent.编码[3]}（{parent.位置}）级次为 {parent.科目级次}，父子级次相同或倒挂，子科目级次必须大于上级。')



def 向量合计(rows, size):
    amounts = [0] * size
    for row in rows:
        for index, value in enumerate(row):
            amounts[index] += value
    return tuple(amounts)


def 银行跨表对应(journal_aux, balance_aux, journal_accounts, balance_accounts):
    links = []
    for identity in sorted(journal_accounts.keys() & balance_accounts.keys()):
        left, right = journal_accounts[identity], balance_accounts[identity]
        if len(left) != 1 or len(right) != 1:
            continue
        j_key,j_numbers = next(iter(left.items()))
        b_key,b_numbers = next(iter(right.items()))
        numbers = j_numbers | b_numbers
        if len(numbers) != 1 or j_key == b_key:
            continue
        # 至少一边有独立账号列，另一边的完整开户行及账号与其一致。
        target, previous, moving = (j_key,b_key,balance_aux) if j_numbers else (b_key,j_key,journal_aux)
        if target in moving:
            continue
        moving[target] = moving.pop(previous)
        links.append((*identity[:2],j_key[2],b_key[2],next(iter(numbers)),target[3]))
    return links


def 余额保留行(book, data, trace):
    keep = {number for number,values in enumerate(data,2)
            if any(values[col] for col in 金额列['余额表'])}
    if not keep or len(keep) == len(data):
        return keep
    scopes = {item[-1]:(item[4],item[5]) for item in trace}
    account_rows = {item[-1]:row for row,item in zip(book.行,trace,strict=True)
                    if row.行类型 == '科目汇总' or (not row.行类型 and row.科目级次 is not None)}
    controls = {scopes[number]:row for number,row in account_rows.items()}
    parents = {(child.编码[0],child.编码[3]):key
               for key,children in 直接下级(controls).items() for child in children}
    needed = {scopes[number] for number in keep}
    for key in tuple(needed):
        while key in parents and parents[key] not in needed:
            key = parents[key]
            needed.add(key)
    keep.update(number for number in account_rows if scopes[number] in needed)
    return keep


def 区分科目与辅助(book,rules,choose):
    if not any(r.行类型=='科目汇总' for r in book.行):
        return
    existing = {(r.编码[0],r.编码[3]) for r in book.行 if r.行类型 in ('辅助明细','未列明辅助项目')}
    expanded = []
    if book.源行数 is None:
        book.源行数 = len(book.行)
    for row in book.行:
        expanded.append(row)
        if row.行类型!='科目汇总':
            continue
        key = row.编码[0],row.编码[3]
        token,name,issue = choose(row)
        row.辅助指定 = ('','','')
        if '维度组合' in book.字段 or not row.末级 or key in existing or not any(row.金额):
            continue
        if issue and not (token or name):
            book.警示.append((row.位置,'未取得辅助对象',issue))
            continue
        # 原科目名称和编码已在前两列展示，不再复制成一个辅助对象。
        repeats_subject = (rules[key[1]][1]=='literal' and token==key[1]
                           and 规范(name)==规范(row.名称.get(4)))
        if (token or name) and not repeats_subject:
            expanded.append(replace(row,行类型='辅助明细',科目级次=None,辅助指定=(token,name,issue)))
    book.行 = expanded


def 准备输出(books, rules, names, choose, roots):
    results, traces, checks, warnings = {}, {}, [], []
    movements, bank_accounts = {}, {}
    专用代码 = {row.编码[3] for book in books if getattr(book,'补充核对',None) is not None for row in book.行}
    for book in books:
        kind = book.类别
        if kind=='余额表':
            区分科目与辅助(book,rules,choose)
            for row in book.行:
                # 类型无法归入任何业务维度的明细只留待核，避免辅助列为空被当成科目汇总。
                if (row.行类型 == '辅助明细' and row.辅助记录 and row.辅助指定 is None
                        and 有值(row.辅助记录[0]) and 维度来源(row.辅助记录[0]) is None
                        and not 采用维度(row,rules.get((row.编码[0],row.编码[3]),rules[row.编码[3]]),names[row.编码[3]])):
                    row.行类型,row.科目级次 = '待核辅助',None
        data = []
        trace = []
        amounts = {}
        group_keys = {}
        by_subject = defaultdict(lambda:[0,0])
        by_aux = defaultdict(lambda:[0,0])
        banks = defaultdict(lambda:defaultdict(set))
        vouchers = defaultdict(int)
        balance_layers = defaultdict(list)
        leaf_rows = set()
        for position, row in enumerate(book.行):
            company, code = row.编码[0], row.编码[3]
            空分录 = (
                kind == '序时账' and not row.行类型 and row.辅助指定 is None
                and not row.辅助记录 and not row.往来冲突
                and not row.配套维度 and not getattr(row, '配套候选', None)
                and not 有值(row.银行账号) and not 有值(row.合同) and not _有效对(row.贷款行)
                and not any(_有效对(pair) for pair in
                            (*候选列(row).values(), *row.维度项.values(), *row.原列.values()))
            )
            if 空分录:
                aux, aux_name, issue = '', '', ''
            else:
                aux, aux_name, issue = choose(row)
            if kind=='余额表' and row.行类型 in ('辅助明细','待核辅助') and not (aux or aux_name):
                issue = issue or '未列明主辅助对象，保留原始维度和来源'
            if issue:
                warnings.append((kind,str(row.位置),code,issue))
            movement = row.金额 if kind == '序时账' else row.金额[1:3]
            aux_key = (company,code,aux,aux_name)
            destinations = []
            if not row.行类型 or (row.行类型 == '科目汇总' and row.末级):
                destinations.append(((company,code),by_subject,movement))
            if row.辅助分项:
                for object_code,object_name,part in row.辅助分项:
                    destinations.append(((company,code,object_code,object_name),by_aux,part))
                allocated = 向量合计((part for _,_,part in row.辅助分项),2)
                remainder = tuple(value-used for value,used in zip(movement,allocated,strict=True))
                if any(remainder):
                    destinations.append(((company,code,'','未列明辅助项目'),by_aux,remainder))
            # 专用格式为追溯待核项目另造的零金额行不参与核对。原表有发生额的待核行仍须比较。
            elif row.行类型 != '科目汇总' and (row.行类型 != '待核辅助' or any(movement)):
                destinations.append((aux_key,by_aux,movement))
            for key,destination,part in destinations:
                for i,value in enumerate(part):
                    destination[key][i] += value
            if rules[code][0] in ('银行账户（名称和账号）','结算账户') and aux and aux_name:
                label, number = 规范(aux_name),规范(row.银行账号)
                observed = banks[(company,code,label)][aux_key]
                if number and aux == row.银行账号 and label.endswith(number) and len(label) > len(number):
                    observed.add(row.银行账号)
            if kind == '序时账':
                vouchers[(company,row.期间,row.类型,row.凭证)] += movement[0] - movement[1]
                first_code = row.一级编码 or (code[:4] if re.fullmatch(r'\d{4,}|\d{4}(?:[.-]\d+)+',code) else '')
                first_name = row.一级科目 or roots.get(first_code)
                if not first_name:
                    warnings.append((kind,str(row.位置),code,'源表未提供可确认的一级科目名称'))
                data.append((row.日期,row.类型 or None,row.凭证,row.摘要 or None,code,row.名称.get(4) or names[code],*row.金额,
                             aux or None,aux_name or None,first_code or None,first_name or None,row.期间 or None))
                output_row = len(data)+1
            elif row.行类型 == '待核辅助' and book.补充核对 is not None:
                output_row = None
            elif row.行类型:
                # 缺项说明只用于导入时区别科目与明细，不能当作原始辅助名称参与跨表核对。
                if row.行类型 in ('辅助明细','待核辅助') and not (aux or aux_name):
                    aux_name = '未列明辅助项目'
                o,d,c,e = row.金额
                level = row.科目级次 if row.行类型 == '科目汇总' else None
                data.append((code,names[code],aux or None,aux_name or None,o,None,d,c,e,None,level))
                output_row = len(data)+1
                if row.行类型 == '科目汇总' and row.末级:
                    leaf_rows.add(output_row)
                if book.补充核对 is not None:
                    balance_layers[(company,code)].append((row.行类型,row.金额))
            else:
                key = (company,code,aux,aux_name,row.科目级次) if aux else (company,code,position)
                if key not in amounts:
                    amounts[key] = [0,0,0,0]
                    group_keys[key] = (len(amounts)+1,code,names[code],aux or None,aux_name or None,row.科目级次)
                for i,value in enumerate(row.金额):
                    amounts[key][i] += value
                output_row = group_keys[key][0]
            if kind == '余额表' and row.行类型 != '未列明辅助项目' and row.金额[0]+row.金额[1]-row.金额[2] != row.金额[3]:
                warnings.append((kind,str(row.位置),code,'原表期初加借减贷不等于期末，原金额已保留'))
            trace_aux, trace_name = ((row.辅助记录[1],row.辅助记录[2])
                                     if row.行类型=='待核辅助' and row.辅助记录 else (aux,aux_name))
            if row.行类型 == '待核辅助' and row.辅助记录 and row.辅助记录[0]:
                trace_label = row.辅助记录[0]
            elif kind == '余额表' and row.行类型 == '辅助明细' and row.辅助记录 and row.辅助记录[0]:
                trace_label = row.辅助记录[0]
            elif 空分录 or (kind == '余额表' and row.行类型 == '科目汇总' and not (aux or aux_name)):
                trace_label = None
            else:
                picked = 行有效规则(row, rules, 专用代码)
                trace_label = (picked[0] if picked and picked[0] != '待判断'
                               else rules.get((company,code),rules[code])[0])
                trace_label = getattr(row, '选定标签', None) or trace_label
                if kind == '序时账' and not row.行类型 and not (aux or aux_name) and not 原始维度(row):
                    trace_label = None
                elif len(row.维度项) == 1 and next(iter(row.维度项)) in ('银行账户','银行账号'):
                    trace_label = next(iter(row.维度项))
            trace.append((row.位置.文件,row.位置.页,row.位置.行,row.行号 or None,company,code,row.原始组合 or None,trace_label,
                          trace_aux or None,trace_name,row.维度原文 or None,output_row))
        if kind == '余额表':
            for (_,code),layer in balance_layers.items():
                if len(layer) > 1 and layer[0][1] != 向量合计((amount for _,amount in layer[1:]),4):
                    raise 输入错误(f'科目 {code} 的辅助明细与未列明项目无法对回科目汇总。')
            for key,(o,d,c,e) in amounts.items():
                _,code,name,aux,aux_name,level = group_keys[key]
                data.append((code,name,aux,aux_name,o,None,d,c,e,None,level))
            keep = 余额保留行(book,data,trace)
            additional_trace = []
            for row,item in zip(book.行,trace,strict=True):
                for source in row.来源位置[1:]:
                    additional_trace.append((source.文件,source.页,source.行,*item[3:]))
            trace.extend(additional_trace)
            kept_rows = [(number,row) for number,row in enumerate(data,2) if number in keep]
            if len(kept_rows) != len(data):
                # 结果行号按筛选后重排，未出表的源行仍有来源记录。
                result_numbers = {old:new for new,(old,_) in enumerate(kept_rows,2)}
                trace = [(*item[:-1],result_numbers.get(item[-1])) for item in trace]
            data = [row for _,row in kept_rows]
            check_rows = [row for number,row in kept_rows if number in leaf_rows] if book.控制合计 is not None else data
        else:
            check_rows = data
            if any(vouchers.values()):
                bad_vouchers = sum(v != 0 for v in vouchers.values())
                warnings.append((kind,book.文件,'',f'{bad_vouchers} 个凭证分组借贷发生额不同，原分录已保留'))
        results[kind], traces[kind] = data, trace
        movements[kind] = (by_subject,by_aux)
        bank_accounts[kind] = banks
        size = len(原金额[kind])
        controlled = book.控制合计 is not None
        source_total = book.控制合计 if controlled else 向量合计((r.金额 for r in book.行),size)
        output_total = 向量合计((tuple(r[i] for i in 金额列[kind]) for r in check_rows),size)
        if source_total != output_total:
            raise 输入错误(f'{kind} 清洗前后金额不一致，停止交付。')
        for field,a,b in zip(原金额[kind],source_total,output_total):
            checks.append((kind,field,a,b,a-b,'清洗前后一致'))
        for pos,amount in book.合计:
            if any(v is not None and v!=actual for v,actual in zip(amount,source_total,strict=True)):
                warnings.append((kind,str(pos),'','源表合计行和明细合计不同，建议检查源表范围'))
        warnings.extend((kind,str(pos),'',f'{reason}：{text}') for pos,reason,text in book.警示)
    differences, auxiliary, bank_links = [], [], []
    cross_status = '单表运行'
    if len(books) == 2:
        journal = next(b for b in books if b.类别 == '序时账')
        balance = next(b for b in books if b.类别 == '余额表')
        companies = {r.编码[0] for r in journal.行}
        same_company = '本批账套' not in companies and companies == {r.编码[0] for r in balance.行}
        same_period = balance.期间 and journal.期间 == balance.期间
        cross_status = '公司、会计期间可对应' if same_company and same_period else '公司或会计期间未确认一致，跨表差异供参考'
        for index,destination in [(0,differences),(1,auxiliary)]:
            j,b = movements['序时账'][index],movements['余额表'][index]
            if index == 1 and same_company and same_period:
                bank_links = 银行跨表对应(j,b,bank_accounts['序时账'],bank_accounts['余额表'])
            if index == 1:
                # 两边都只有科目金额时没有辅助可比。只要任一边有对象，空项也必须对账。
                detailed = {key[:2] for source in (j,b) for key in source if any(key[2:])}
            for key in sorted(j.keys()|b.keys()):
                jd,jc = j.get(key,(0,0))
                bd,bc = b.get(key,(0,0))
                if (jd,jc) == (bd,bc):
                    continue
                company, code, *aux = key
                if index == 1 and not any(aux) and (company,code) not in detailed:
                    continue
                destination.append((company,code,names[code],*aux,jd,jc,bd,bc,jd-bd,jc-bc))
        for field,i in (('跨表借方发生额',0),('跨表贷方发生额',1)):
            j = sum(v[i] for v in movements['序时账'][0].values())
            b = sum(v[i] for v in movements['余额表'][0].values())
            checks.append(('跨表',field,j,b,j-b,cross_status))
    return results,traces,checks,warnings,differences,auxiliary,bank_links,cross_status


原始余额表头 = ['科目编码','科目名称','原始维度','辅助编码','辅助名称','期初净额','借方发生额','贷方发生额','期末净额','源文件','工作表','源行号']


def 原始维度(row):
    """只取原始字段和已定位到本分录的项目，不把计算所得的辅助对象倒填到来源列。"""
    items = [(k,*pair) for k,pair in row.原列.items() if k not in ('辅助记录','合同编码')]
    items.extend((k,*pair) for k,pair in row.维度项.items())
    if row.原始组合:
        parts = re.split('[.．]',row.原始组合)
        for i,label in {2:'组合第2段',**分段名称,10:'组合第10段'}.items():
            code,title = parts[i-1],row.名称.get(i,'')
            if 有值(code) or 有值(title):
                items.append((label,code if 有值(code) else '',title if 有值(title) else ''))
    if row.辅助记录:
        items.append(row.原辅助记录())
    elif any(row.原列.get('辅助记录',())):
        items.append(('未标明维度',*row.原列['辅助记录']))
    if '合同编码' in row.原列:
        items.append(('合同',row.原列['合同编码'][0],''))
    items.extend(row.配套维度)
    result = defaultdict(list)
    for dim,code,name in items:
        if (code or name) and (code,name) not in result[dim]:
            result[dim].append((code,name))
    return result


def 汇集原始维度(source, trace):
    """按结果行关联，汇总时只展示全部来源行一致的维度。不同表的同行号不能互配。"""
    flat, labels, details = {}, defaultdict(dict), defaultdict(list)
    if source.类别 == '序时账':
        for row,item in zip(source.行,trace,strict=True):
            dims = 原始维度(row)
            labels[item[4]].update(dict.fromkeys(dims))
            flat[item[-1]] = dims
    else:
        by_location = {}
        for row in source.原始余额行:
            company,code = row.编码[0],row.编码[3]
            dims = 原始维度(row)
            loc = (row.位置.文件,row.位置.页,row.位置.行)
            by_location[company,*loc] = dims
            labels[company].update(dict.fromkeys(dims))
            for dim,pairs in dims.items():
                for token,name in pairs:
                    details[company].append((code,row.名称.get(4) or None,dim,token or None,name or None,*row.金额,*loc))
        for item in trace:
            n = item[-1]
            if n is None:
                continue
            dims = by_location.get((item[4],*item[:3]),{})
            if n not in flat:
                flat[n] = dims
            else:
                flat[n] = {k:v for k,v in flat[n].items() if dims.get(k)==v}
    order = source.行[0].确认维度 if source.行 else None
    for company,dims in labels.items():
        labels[company] = list(dict.fromkeys([d for d in order or () if d in dims]+list(dims)))
    return flat, labels, details


def 展开维度(dims, labels):
    for label in labels:
        pairs = dims.get(label)
        if not pairs:
            yield None
            yield None
        else:
            for values in zip(*pairs):
                yield '；'.join(v or '' for v in values) if any(values) else None


def _write_book(path, sheets, precision):
    opts = {'constant_memory':True,'strings_to_formulas':False,'strings_to_urls':False,'strings_to_numbers':False}
    with xlsxwriter.Workbook(path,opts) as book:
        header_fmt = book.add_format({'bold':True,'font_color':'white','bg_color':'#174D6C'})
        amount_fmt = book.add_format({'num_format':'#,##0' + ('.'+'0'*precision if precision else '')})
        date_fmt = book.add_format({'num_format':'yyyy-mm-dd'})
        for name,columns,rows,num_cols,widths in sheets:
            sheet = book.add_worksheet(name)
            if name == '原始辅助余额':
                sheet.hide()
            if len(columns)>16384:
                raise 输入错误(f'{name} 的原始维度超出 Excel 列数上限。')
            sheet.freeze_panes(1,0)
            sheet.hide_gridlines(2)
            for i,width in enumerate(widths):
                sheet.set_column(i,i,width)
            for i,title in enumerate(columns):
                sheet.write(0,i,title,header_fmt)
            for r,row in enumerate(rows,1):
                if r >= 1048576:
                    raise 输入错误(f'{name} 的结果超过 Excel 单张表可容纳的行数。')
                for c,value in enumerate(row):
                    if value is None:
                        continue
                    if c in num_cols:
                        if abs(value) >= 10**15:
                            raise 输入错误(f'{name} 第{r+1}行金额超过 Excel 可安全回读的精度。')
                        sheet.write_number(r,c,value/(10**precision),amount_fmt)
                    elif isinstance(value,date):
                        sheet.write_datetime(r,c,value,date_fmt)
                    else:
                        if sheet.write(r,c,value) != 0:
                            raise 输入错误(f'{name} 第{r+1}行的值超出Excel单元格允许长度。')
            if rows:
                sheet.autofilter(0,0,len(rows),len(columns)-1)


def _verify_output(path, kind, expected, precision, source, company, columns, details):
    from datetime import datetime
    book = load_workbook(path,read_only=True,data_only=True)
    try:
        if details:
            raw = book['原始辅助余额']
            lines = raw.values
            if raw.sheet_state != 'hidden' or list(next(lines)) != 原始余额表头:
                raise 输入错误('原始辅助余额的表头或隐藏状态不符。')
            for n,(got,wanted) in enumerate(zip(lines,details,strict=True),2):
                actual = list(got)
                for col in range(5,9):
                    actual[col] = 金额(actual[col],位置(path.name,raw.title,n),col,precision)
                if tuple(actual)!=wanted:
                    raise 输入错误(f'原始辅助余额第{n}行回读不一致。')
        iterator = book[kind].values
        if list(next(iterator)) != columns:
            raise 输入错误(f'{kind} 保存后表头复核失败。')
        # 从原科目取数，用导入方看的辅助栏识别成品科目，独立于写表时生成的行。
        entries = None
        if kind=='序时账':
            entries = iter(r for r in source.行 if company is None or r.编码[0]==company)
        accounts = None
        if kind=='余额表' and any(row.行类型=='科目汇总' for row in source.行):
            accounts = iter((r.编码[3],r.科目级次,r.金额) for r in source.行
                            if r.行类型=='科目汇总' and any(r.金额)
                            and (company is None or r.编码[0]==company))
        count = 0
        for index,(got,wanted) in enumerate(zip(iterator,expected,strict=True),2):
            actual = list(got)
            for col in 金额列[kind]:
                actual[col] = 金额(actual[col],位置(path.name,kind,index),col,precision)
            if kind == '序时账' and isinstance(actual[0],datetime):
                actual[0] = actual[0].date()
            if entries is not None:
                r = next(entries,None)
                if r is None or (actual[0],actual[1],actual[2],actual[3],actual[4],actual[6],actual[7],actual[12]) != (
                        r.日期,r.类型 or None,r.凭证,r.摘要 or None,r.编码[3],*r.金额,r.期间 or None):
                    raise 输入错误(f'序时账第{index}行与原始分录的身份、期间或借贷不符。')
            if accounts is not None and not any(actual[2:4]):
                values = tuple(actual[col] for col in 金额列[kind])
                if any(values) and next(accounts,None)!=(actual[0],actual[10],values):
                    raise 输入错误(f'余额表第{index}行按科目导入后，编码、级次或金额与原表不符。')
            if tuple(actual) != wanted:
                raise 输入错误(f'{path} 第{index}行回读结果有变化。')
            count += 1
        if entries is not None and next(entries,None) is not None:
            raise 输入错误('序时账未包含全部原始分录。')
        if count != len(expected):
            raise 输入错误(f'{kind} 保存后条数复核失败。')
        if accounts is not None and next(accounts,None) is not None:
            raise 输入错误('余额表按辅助栏区分科目后有非零原科目漏读，停止交付。')
    except ValueError as exc:
        raise 输入错误(f'{kind} 保存后回读校验失败：{exc}') from exc
    finally:
        book.close()


def 行所属公司(trace):
    """按来源记录还原每个结果行所属的公司标识。"""
    return {item[-1]:item[4] for item in trace if item[-1]}


def 安全名称(text,limit=None):
    text = re.sub(r'[\\/:*?"<>|\x00-\x1f]+','_',text).strip(' .')[:limit].rstrip(' .')
    if ntpath.isreserved(text):
        text = '_'+text
    return text or '未命名公司'


def 核对依据(total,annual,current,missing,evidence):
    if current is None:
        return f'年初余额加本年借方减本年贷方等于期末余额，累计式{annual}/{total}；{evidence}'
    return f'累计式{annual}/{total}；本期式{current}/{total}；未核实{missing}；{evidence}'


def 导出年度(books):
    years = defaultdict(set)
    for book in books:
        declared = set(book.标注年度)
        if book.期间:
            declared = {book.期间[:4],book.期间[8:12]}
        for row in book.行:
            dest = years[book.类别,row.编码[0]]
            if declared:
                dest.update(declared)
            else:
                dest.add(行会计期间(row)[:4])
    return years


def 年度名称(years):
    known = sorted(years-{''})
    if not known:
        return '年度未注明'
    span = known[0] if len(known)==1 else f'{known[0]}-{known[-1]}'
    return span+'年'+('及年度未注明' if '' in years else '')


def 发布年度目录(stage,year):
    index = 1
    while True:
        target = stage.parent/(year if index==1 else f'{year}（{index}）')
        try:
            stage.rename(target)
            return target
        except OSError:
            if not target.exists():
                raise
            index += 1


def 写结果(args, books, supplements, rules, names, prepared):
    results,traces,checks,warnings,differences,auxiliary,bank_links,extra_pages,_ = prepared
    output_dir = args.输出目录.resolve()
    output_dir.mkdir(parents=True,exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix='.处理中-',dir=output_dir))
    prefix = '可复核版_禁止导入_' if args.可复核版 else ''
    writing = monotonic()
    precision = args.金额小数位
    try:
        belongs = {kind:行所属公司(trace) for kind,trace in traces.items()}
        for kind,data in results.items():
            if any(number not in belongs[kind] for number in range(2,len(data)+2)):
                raise 输入错误(f'{kind} 有结果行找不到来源公司，停止交付。')
        company_names = {}
        for book in books:
            for row in book.行:
                if row.名称.get(1):
                    company_names.setdefault(row.编码[0],row.名称[1])
        companies = list(dict.fromkeys(r.编码[0] for book in books for r in book.行))
        split = len(companies) > 1
        years = 导出年度(books)
        batch_year = 年度名称(set().union(*years.values()))
        batch_name = (args.批次名称 or '本批公司') if split else company_names.get(companies[0],companies[0])
        report = stage/f'{prefix}{batch_year}_{安全名称(batch_name)}_清洗核对.xlsx'
        folders,counts = {},defaultdict(dict)
        reserved = {report.name.casefold()}
        verify = []
        for code in companies if split else ():
            name = company_names.get(code)
            base = 安全名称(f'{code} {name}' if name and name!=code else code,60)
            index = 2
            candidate = base
            while candidate.casefold() in reserved or (stage/candidate).exists():
                candidate,index = f'{base} ({index})',index+1
            folders[code] = candidate
            reserved.add(candidate.casefold())
            (stage/candidate).mkdir()
        for kind,data in results.items():
            widths = [14,14,20,48,16,35,17,17,22,37,17,25,22] if kind == '序时账' else [16,43,22,40,18,18,19,19,18,18,23]
            source = next(book for book in books if book.类别==kind)
            flat,labels,details = 汇集原始维度(source,traces[kind])
            groups = {r.编码[0]:[] for r in source.行}
            order = {code:{} for code in groups}
            for number,row in enumerate(data,2):
                code = belongs[kind][number]
                groups[code].append((*row,*展开维度(flat[number],labels[code])))
                order[code][number] = len(groups[code])+1
            for code,rows in groups.items():
                year = 年度名称(years[kind,code])
                name = 安全名称(company_names.get(code,code))
                target = stage/folders.get(code,'')/f'{prefix}{year}_{name}_{表名[kind]}.xlsx'
                if target.exists():
                    raise 输入错误(f'{target} 已经存在，停止写出。')
                extra = [label+('·' if label.endswith(('编号','名称','编码')) else '')+suffix
                         for label in labels[code] for suffix in ('编码','名称')]
                columns = 表头[kind]+extra
                sheets = [(kind,columns,rows,金额列[kind],widths+[19,34]*len(labels[code]))]
                if details[code]:
                    sheets.append(('原始辅助余额',原始余额表头,details[code],range(5,9),
                                   [18,32,18,18,38,19,19,19,19,36,20,12]))
                _write_book(target,sheets,precision)
                verify.append((target,kind,rows,source,code,columns,details[code]))
                counts[code][kind] = len(rows)
            # 结果表行号跟着分户文件重新编号，核对表仍指得回原表。
            traces[kind] = [(*item[:-1],order[item[4]][item[-1]]) if item[-1] else item for item in traces[kind]]
        if split:
            print(f'按公司拆分为 {len(companies)} 个目录：')
            for code in companies:
                detail = '、'.join(f'{kind} {counts[code][kind]} 行' for kind in 表名 if kind in counts[code])
                print(f'  {folders[code]}：{detail}')
        sources = [*books,*supplements.values()]
        overview = [
            (b.类别, b.文件, b.页, b.表头, b.期间 or '未识别',
             b.源行数 if b.源行数 is not None else len(b.行),
             len(results[b.类别]) if b.类别 in results else None, None, None, None)
            for b in sources
        ]
        for b in sources:
            for company, effective, shape, total, annual, current, missing, evidence in b.期初核对:
                overview.append((
                    b.类别, b.文件, b.页, b.表头, b.期间 or '未识别', None, None,
                    f'{company}/{effective}', shape,
                    核对依据(total,annual,current,missing,evidence)))
        trace_columns = ['源文件','源工作表','源表行号','原分录行号','公司标识','科目编码','原账户组合','选定维度','辅助核算编码','辅助核算名称','原辅助维度','结果表行号']
        diff_cols = ['序时账借方','序时账贷方','余额表借方','余额表贷方','借方差额','贷方差额']
        sheets = [
            ('读表结果',
 ['表种类','源文件','工作表','识别的表头末行','会计期间','源表明细行数','输出明细行数',
  '公司/期间','期初形态','判别依据'],
 overview,(),[14,36,24,19,22,17,17,28,48,80]),
            ('字段定位',['表种类','源文件','工作表','字段','原表列','识别方式'],
             [(b.类别,b.文件,b.页,key,get_column_letter(col+1),
               b.识别方式 + (f'；{b.列依据}' if key in ('借方','贷方') and b.列依据 else ''))
              for b in sources for key,col in sorted(b.字段.items(),key=lambda item:item[1])],(),[14,36,24,19,12,46]),
            ('金额核对',['范围','项目','原表或序时账','结果或余额表','差额','说明'],checks,(2,3,4),[13,21,22,22,18,49]),
            ('待核记录',['表种类','位置','科目编码','原因'],warnings,(),[14,51,18,60]),
            ('科目规则',['科目编码','科目名称','选定维度','规则依据','限定公司'],
             list(规则明细(rules,names)),(),[18,48,29,60,32]),
        ]
        if len(books) == 2:
            sheets.extend([
                ('跨表科目差异',['公司编码','科目编码','科目名称',*diff_cols],differences,range(3,9),[16,16,44,*([19]*6)]),
                ('跨表辅助差异',['公司编码','科目编码','科目名称','辅助核算编码','辅助核算名称',*diff_cols,'维度角色'],auxiliary,range(5,11),[16,16,42,19,35,*([19]*6),20]),
            ])
        if bank_links:
            sheets.append(('跨表银行对应',['公司标识','科目编码','序时账辅助编码','余额表辅助编码','实际银行账号','开户行及账号'],
                           bank_links,(),[16,17,23,23,26,48]))
        native_audit = [item for book in books for item in (book.补充核对 or [])]
        if native_audit:
            sheets.append(('辅助匹配',核对列,native_audit,range(8,12),[38,48,48,18,21,19,34,15,*([19]*4)]))
        if split:
            sheets.append(('分户目录',['公司标识','分户目录','序时账行数','余额表行数'],
                          [(c,folders[c],counts[c].get('序时账'),counts[c].get('余额表')) for c in companies],(),[20,48,18,18]))
        controls = [(str(pos),code,*values) for b in books for pos,code,values in b.集团控制]
        if controls:
            sheets.append(('集团控制数',['原表位置','科目编码','期初净额','借方发生额','贷方发生额','期末净额'],
                          controls,range(2,6),[50,18,20,20,20,20]))
        for kind,trace in traces.items():
            sheets.append((kind+'来源',trace_columns,trace,(),[34,25,15,15,16,16,48,26,20,38,55,17]))
        sheets.extend(extra_pages)
        _write_book(report,sheets,precision)
        reading = monotonic()
        audit = load_workbook(report,read_only=True,data_only=True)
        try:
            rows = list(audit['金额核对'].values)
            if len(rows) != len(checks)+1 or len(audit.sheetnames) != len(sheets):
                raise 输入错误('核对工作簿保存后结构复核失败。')
            read_rows = list(audit['读表结果'].values)
            if not read_rows or tuple(read_rows[0][-3:]) != ('公司/期间', '期初形态', '判别依据'):
                raise 输入错误('读表结果表头复核失败。')
            expected_details = []
            for b in sources:
                for company, effective, shape, total, annual, current, missing, evidence in b.期初核对:
                    expected_details.append((
                        f'{company}/{effective}', shape,
                        核对依据(total,annual,current,missing,evidence)))
            actual_details = [tuple(row[-3:]) for row in read_rows[1:] if row[-3] is not None]
            if actual_details != expected_details:
                raise 输入错误('读表结果的期初形态回读不一致，停止交付。')
        finally:
            audit.close()
        expected = {path for path,*_ in verify}
        if len(expected)!=len(verify) or set(stage.rglob('*.xlsx'))!={report,*expected}:
            raise 输入错误('最终文件清单和预计分户不符，停止交付。')
        for path,kind,data,source,code,columns,details in verify:
            _verify_output(path,kind,data,precision,source,code,columns,details)
        final = 发布年度目录(stage,prefix+batch_year)
        print(f'写表 {reading-writing:.2f} 秒，回读 {monotonic()-reading:.2f} 秒。')
    except Exception as exc:
        raise 输入错误(f'结果尚未通过交付。现场文件保留在：{stage}。原因：{exc}') from exc
    return final


def main():
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    start = monotonic()
    args = 准备参数()
    if args.等待秒数 < 0 or (args.可复核版 and not args.判断目录):
        raise 输入错误('等待秒数不能为负，可复核版需要判断目录。')
    inp = [('',path,None) for path in (args.输入 or [])]
    inp += [(kind,path,sheet) for kind,path,sheet in (
        ('序时账',args.序时账,args.序时账工作表),('余额表',args.余额表,args.余额表工作表)
    ) if path]
    if not inp:
        inp = [('',path,None) for path in 选择文件()]
    if args.输出目录 is None:
        args.输出目录 = inp[0][1].resolve().parent/'账表清洗结果'
    if not 1 <= len(inp) <= 4:
        raise 输入错误('每批最多一份序时账、一份科目余额表和各自的一份配套核算项目表。')
    if args.工作表 and len(inp) != 1:
        raise 输入错误('指定单个工作表时，只能提供一份文件。两份文件请分别指定其类型和工作表。')
    if args.表头扫描行数 < 4:
        raise 输入错误('表头扫描行数应至少为4。')
    if not 1 <= args.样例行数 <= 200:
        raise 输入错误('样例行数应在1至200之间。')
    if args.公司标识 is not None and not 有值(args.公司标识):
        raise 输入错误('请使用有效的本批公司标识。')
    for period in (args.余额期间,args.序时期间):
        if period is not None and (not 期间格式.fullmatch(period) or period[:7] > period[8:]):
            raise 输入错误('会计期间须为从早到晚的起止月份，例如 2025-01~2025-12。')
    if len({file.resolve() for _,file,_ in inp}) != len(inp):
        raise 输入错误('同一文件重复提交。')
    for _,file,_ in inp:
        if file.suffix.casefold() not in ('.xlsx','.xlsm','.xls','.tsv','.txt') or not file.is_file():
            raise 输入错误(f'需要可读的 Excel 或专用格式账表：{file.name}。')
    if args.查看结构:
        print(json.dumps([(查看结构 if file.suffix.casefold() in ('.xlsx','.xlsm') else 查看旧表)(file,args.样例行数)
                          for _,file,_ in inp],ensure_ascii=False,default=str))
        return
    if args.表头别名 or args.指定列:
        raise 输入错误('表头别名和指定列不能代替版式方案。请把确认后的工作表、表头行和列写入版式方案。')
    if args.复用方案 and (not args.判断目录 or args.版式方案):
        raise 输入错误('复用时请指定新的判断目录，不同时提供版式方案。')
    if args.判断目录 and args.判断目录.exists() and any(args.判断目录.iterdir()):
        raise 输入错误('判断目录须为空，请为本次运行使用新目录。')
    paths = [file for _,file,_ in inp]+[args.版式方案,args.复用方案,args.科目规则,ROOT/'references'/'科目规则.json']
    fingerprint = 输入指纹(paths) if args.判断目录 else None
    files = [file.name for _,file,_ in inp]
    prior = []
    raw_layout = None
    if args.复用方案:
        raw_layout,templates,prior = 复用版式(args.复用方案,files)
    elif args.版式方案:
        raw_layout = json.loads(args.版式方案.read_text(encoding='utf-8-sig'))
    layouts = 载入版式(args.版式方案,files,raw_layout)
    if not args.判断目录:
        早查公司(inp,layouts)
    books,supplements = [],{}
    seen = {}
    inputs, failures = [], []
    for kind,file,sheet in inp:
        try:
            plan = layouts.get(file.name)
            if not plan:
                raise 输入错误(f'{file.name} 尚未确认工作表、表头行、列和辅助维度。脚本不会自行选择列。')
            selected_sheet = sheet or args.工作表
            use_special = plan.get('读取') == '专用格式' or file.suffix.casefold() not in ('.xlsx','.xlsm')
            if use_special:
                book = 读专用格式(file,selected_sheet,args.表头扫描行数,args.金额小数位,{},{},args.余额期间,plan)
            else:
                book = 读表(file,kind,selected_sheet,args.表头扫描行数,{},{},args.金额小数位,plan,args.公司标识,args.余额期间)
            if kind and book.类别 != kind:
                raise 输入错误(f'{file.name} 实际识别为{book.类别}，与指定的{kind}不同。')
            if book.类别 in seen:
                raise 输入错误(f'{seen[book.类别]} 和 {file.name} 都识别为{book.类别}，请确认使用哪份。')
            seen[book.类别] = file.name
            inputs.append(book)
        except (输入错误, OSError, BadZipFile, InvalidFileException) as exc:
            failures.append(f'{file.name}：{exc}' if file.name not in str(exc) else str(exc))
    if failures:
        raise 输入错误('\n'.join(failures))
    if args.判断目录 and len(inputs)==2:
        核实已读公司(inputs,layouts)
    统一公司(inputs)
    if args.复用方案:
        核查复用(inputs,templates)
    if args.判断目录:
        templates = 保存版式(inputs,raw_layout)
        写资料(args.判断目录,'账表特征.json',[特征(b) for b in inputs])
    loaded = monotonic()
    for book in inputs:
        native = book.补充核对 is not None
        if args.公司标识:
            for row in book.行:
                if row.编码[0] not in ('本批账套',args.公司标识) and row.名称.get(1)!=args.公司标识:
                    raise 输入错误(f'{row.位置} 公司标识与确认的本批账套不一致。')
                row.编码 = (args.公司标识,*row.编码[1:])
        is_balance = book.类别 in ('余额表','核算项目余额表')
        if is_balance:
            核实余额期间(book)
        period = args.余额期间 if is_balance else args.序时期间
        if period:
            if book.期间 and book.期间 != period:
                raise 输入错误(f'{book.文件} 的原表期间 {book.期间} 与指定期间 {period} 不一致。')
            if not book.期间:
                book.警示.append((位置(book.文件,book.页,book.表头),'源表未标注期间',f'本次按已核实的 {period} 处理'))
                book.期间 = period
                for row in book.行:
                    if is_balance:
                        row.年份 = period[:4] if period[:4] == period[8:12] else ''
            if not is_balance:
                核实分录日期(book.行,period)
        if book.类别=='余额表' and not native:
            识别分户余额(book, args.金额小数位)
        if book.类别 == '余额表' and (native or any(r.科目级次 is not None for r in book.行)):
            if not native and not any(r.行类型 for r in book.行):
                graded = {(r.编码[0],r.编码[3]) for r in book.行 if r.科目级次 is not None}
                for row in book.行:
                    key = row.编码[0],row.编码[3]
                    row.行类型 = '辅助明细' if row.科目级次 is None and key in graded else '科目汇总'
            校验科目级次(book)
            originally_leaf = {id(row) for row in book.行 if row.末级}
            标记上级(book.行)
            if native and '末级' in book.字段:
                for row in book.行:
                    if not row.末级 and id(row) in originally_leaf:
                        book.警示.append((row.位置,'末级标识与下级科目冲突','按原级次出表，核对总额只计下级'))
            if not native:
                accounts = [r for r in book.行 if r.行类型=='科目汇总']
                book.控制合计 = 汇总((row for row in accounts if row.末级),4)
                controls = {(r.编码[0],r.编码[3]):r for r in accounts}
                if len(controls)==len(accounts):
                    核对上级(book, controls, args.金额小数位)
        if book.类别 in 辅助表:
            supplements[book.类别] = book
        else:
            books.append(book)
    if not books:
        raise 输入错误('只识别到了核算项目表，请补充相应的序时账或科目余额表。')
    for book in books:
        if book.类别 != '余额表':
            continue
        book.期初核对 = 判别期初形态(
            book.行, book.发生额样本, book.发生额分组, book.期间, args.金额小数位, book.年初累计)
        for company, effective, shape, total, annual, current, missing, evidence in book.期初核对:
            if shape in ('异常：两式均不成立', '证据不足：存在未核实行'):
                book.警示.append((
                    evidence, '期初形态核对',
                    f'{company}/{effective}：{shape}；组内{total}行，累计式{annual}行，'
                    f'本期式{current}行，未核实{missing}行；原金额保留'))
    for book in books:
        if book.类别=='余额表':
            # 在筛选、补录或归并前保存原始行，避免将生成的差额当成原表项目。
            extra = supplements.get('核算项目余额表')
            book.原始余额行 = tuple(book.行) + (tuple(extra.行) if extra else ())
    归类无类型辅助(books)
    exact,user_rules = 载入规则(args.科目规则)
    roots = 一级科目资料(books)
    标注实有维度(books)
    主序时账 = next((b for b in books if b.类别 == '序时账'), None)
    if 主序时账 is not None and '核算项目明细表' in supplements:
        标注配套候选(主序时账, supplements['核算项目明细表'])
    rules,names,catalog = 账户规则(books,exact,user_rules,roots,维度资料(books,supplements),bool(args.判断目录))
    waited = 0
    if args.判断目录:
        items = 汇集疑点([*books,*supplements.values()],rules,names,args.金额小数位)
        pending = 复用判断(items,prior,rules)
        print(f'待选择 {len(items)} 项，复用 {len(items)-len(pending)} 项。')
        waited = 交接(args.判断目录,args.等待秒数,pending,rules,paths,fingerprint,args.可复核版)
        if 输入指纹(paths)!=fingerprint:
            raise 输入错误('输入或规则发生变更，未出表。')
    analyzed = monotonic()
    # 应用辅助可能拆行、补零金额待核行或改写行类型，先保存原始维度快照。
    原始快照 = 辅助复核.保存快照(books,rules,原始维度,维度来源)
    有专用配套 = bool(supplements) or any(b.补充核对 is not None for b in books)
    应用辅助(books,supplements,rules,names,args.金额小数位)
    choose = 辅助规则(books,rules,catalog,args.金额小数位,args.可复核版)
    prepared = 准备输出(books,rules,names,choose,roots)
    辅助复核.关联实取角色(原始快照,prepared[1],rules,维度来源)
    主辅助异常 = 辅助复核.主辅助异常核查(原始快照,维度来源)
    待核整理 = 辅助复核.整理辅助待核(
        原始快照,[*prepared[3],*辅助复核.主辅助异常警示(主辅助异常)],rules,维度来源,金额小数位=args.金额小数位)
    prepared[3][:] = 待核整理.pop('待核记录')
    复核 = 辅助复核.比较快照(原始快照,prepared[5],有专用配套)
    复核.update(待核整理)
    复核['主辅助异常'] = 主辅助异常
    extra_pages = 辅助复核.核对工作表(复核)
    # 页列表放倒数第二，原结果索引与末位 cross_status 不变。
    prepared = (*prepared[:5],复核['跨表辅助差异'],*prepared[6:-1],extra_pages,prepared[-1])
    print(f'清洗及勾稽 {monotonic()-analyzed:.2f} 秒。')
    for book in supplements.values():
        print(f'{book.文件} → {book.类别}，工作表「{book.页}」，表头至第{book.表头}行，{len(book.行)}条。')
    for book in books:
        print(f'{book.文件} → {book.类别}，工作表「{book.页}」，表头至第{book.表头}行，{len(book.行)}条。')
    print(f'科目 {len(names)} 项。待核记录 {len(prepared[3])} 条。跨表科目差异 {len(prepared[4])} 项。跨表辅助差异 {len(prepared[5])} 项。'
          f'原始全维差异 {len(复核["原始全维差异"])} 项。名称差异 {len(复核["名称差异"])} 项。'
          f'核对范围 {len(复核["核对范围"])} 项。{prepared[-1]}。')
    if args.预检:
        for book in books:
            if book.列依据:
                print(f'  {book.文件} 发生额列：{book.列依据}')
            for company, effective, shape, total, annual, current, missing, evidence in book.期初核对:
                if current is None:
                    print(f'  期初形态：{company}/{effective} {shape}，累计式{annual}/{total}')
                else:
                    print(f'  期初形态：{company}/{effective} {shape}；组内{total}行，'
                          f'累计式{annual}行，本期式{current}行，未核实{missing}行')
        issues = Counter(reason for _,_,_,reason in prepared[3])
        for reason,count in issues.most_common(6):
            print(f'  {count} 条 · {reason}')
        for key,field,a,b,diff,note in prepared[2]:
            unit = 10**args.金额小数位
            print(f'  {key} {field}：{a/unit:,.{args.金额小数位}f} / {b/unit:,.{args.金额小数位}f}，差额 {diff/unit:,.{args.金额小数位}f}')
        print('预检通过，已知缺值按规则留痕，本次没有生成结果文件。')
    else:
        final = 写结果(args,books,supplements,rules,names,prepared)
        print('独立复核已通过，原始分录和余额表按输入类型核对。')
        if args.判断目录 and not args.可复核版:
            写资料(args.判断目录,'已验证方案.json',已验证方案(templates,items,rules))
    print(f'读取 {loaded-start:.2f} 秒，候选分析 {analyzed-loaded-waited:.2f} 秒，'
          f'等待判断 {waited:.2f} 秒，总计 {monotonic()-start:.2f} 秒。')
    if not args.预检:
        print(f'成果目录：{final}')


if __name__ == '__main__':
    try:
        main()
    except (输入错误, OSError, BadZipFile, InvalidFileException, json.JSONDecodeError) as exc:
        print(f'请确认：{exc}',file=sys.stderr)
        raise SystemExit(2)
