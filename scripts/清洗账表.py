"""把同类账户组合账表转换成借贷两列。"""
import argparse
from time import monotonic
from 批量判断 import (汇集疑点, 交接, 输入指纹, 规则明细, 写资料, 特征, 复用版式, 办理判断,
                 核查复用, 保存版式, 复用判断, 已验证方案, 行有效规则, 行候选, 候选列, 占位值, _有效对, 合同标识)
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

from 读取账表 import 输入错误, 字段, 规范, 文本, 有值, 标识, 读表, 查看结构, 金额, 位置, 核实分录日期, 行会计期间, 金额文字, 判别期初形态, 净额毛额差额说明, 必需字段
from 接入专用格式 import 辅助表, 核对列, 应用辅助, 标记上级, 查看旧表, 直接下级, 维度资料, 维度来源, 采用维度, 读专用格式, 汇总, 标注配套候选
import 辅助复核
from 辅助选择 import 科目路径, 角色名, 已知角色, 本户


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
    mode = p.add_mutually_exclusive_group()
    mode.add_argument('--查看判断',action='store_true',help='查看待判断摘要或多项的完整证据与分录页')
    mode.add_argument('--提交判断',nargs='+',help='批次 编号=维度:依据 编号.序号=维度:依据')
    p.add_argument('--简表',action='store_true',help='直接分行显示结构或按编号列出科目、候选原值和摘要样例')
    p.add_argument('--事项',help='要查证的事项编号，支持 1,3-5')
    p.add_argument('--起始',type=int,default=1)
    p.add_argument('--条数',type=int,default=20)
    p.add_argument('--等待秒数', type=int, default=300)
    p.add_argument('--复用方案', type=Path, help='由本机已验证的版式和判断，新表仍校验结构')
    p.add_argument('--可复核版', action='store_true',help='允许显式保留尚未选定的主辅助，禁止作为定稿')
    p.add_argument('--表头别名', type=Path, help='用户确认的表头别名文件')
    p.add_argument('--指定列', type=Path, help='用户确认的列位置文件，用于解决重名列')
    mode.add_argument('--查原值',nargs=2,help='工作表 A2:H8,B11:E11')
    p.add_argument('--对照组合',help='查标签指定连续独立列时，另提供同格辅助列逐行核对')
    mode.add_argument('--查标签',nargs=3,help='工作表 组合列 数据首行，汇总原标签和原值样例')
    mode.add_argument('--查科目',nargs=3,help='工作表 科目列 编码，按原值精确查找')
    mode.add_argument('--对比成果',nargs=2,type=Path,help='旧年度目录 新年度目录，逐单元格比较成品')
    p.add_argument('--差异清单',type=Path,help='对比时写入全量差异到新文件')
    p.add_argument('--扩展探查',action='store_true',help='需要尾行和全表特殊格式样例时配合查看结构使用')
    p.add_argument('--查看结构', action='store_true', help='只查看工作表、合并区域、列位置和样例行')
    p.add_argument('--样例行数', type=int, default=18, help='查看结构时读取前多少行')
    p.add_argument('--版式方案', type=Path, help='Agent 根据原表证据整理的版式与字段位置')
    p.add_argument('--生成版式', type=Path, help='根据逐表确认生成新方案后退出')
    p.add_argument('--确认', nargs='+', help='依输入顺序填写 类型|工作表|表头末行|字段=列 ...')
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
    marked = {}
    for row in book.行:
        if row.合计原文:
            key = row.编码[0],row.编码[3]
            if key in marked:
                raise 输入错误(f'{row.位置} 与 {marked[key].位置} 重复列出同一科目合计。')
            marked[key] = row
    if not book.集团控制 and not marked:
        if not {'维度组合','合并辅助'}.intersection(book.字段) or any(r.科目级次 is not None for r in book.行):
            return
        plain = {(r.编码[0],r.编码[3]) for r in book.行 if not r.维度原文}
        if not any(r.维度原文 and (r.编码[0],r.编码[3]) in plain for r in book.行):
            return
    controls = {}
    subtotals = {}
    # 同户同科目有多条空维度时，四项金额同时等于其余行之和才可能是汇总。
    空维度明细 = set()
    groups = defaultdict(list)
    for row in book.行:
        groups[row.编码[0],row.编码[3]].append(row)
    for key,group in groups.items():
        blanks = [r for r in group if not r.维度原文]
        parent = marked.get(key)
        if not parent and len(blanks)>1:
            total = 向量合计((r.金额 for r in group),4)
            hits = [r for r in blanks if tuple(2*v for v in r.金额)==total]
            if len(hits)==1:
                parent = hits[0]
            elif len({(r.名称.get(4),r.金额,r.科目级次) for r in hits})>1:
                raise 输入错误(f'{blanks[0].位置} 有多条不同的空维度行可作科目合计，需确认位置。')
            elif hits:
                parent = hits[0]
        if not parent and blanks:
            parent = blanks[0]
        if parent:
            subtotals[key] = parent
            空维度明细.update(id(r) for r in blanks if r is not parent
                        and (key not in marked or not any(any(v) for v in r.原列.values())))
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
        if row.维度原文 or id(row) in 空维度明细 or (key in marked and row is not marked[key]):
            row.行类型,row.科目级次 = '辅助明细',None
            if id(row) in 空维度明细:
                row.行类型 = '未列明辅助项目'
                row.辅助指定 = ('','未列明辅助项目','')
            details[key].append(row)
        else:
            row.行类型 = '科目汇总'
            if row.科目级次 is None:
                row.科目级次 = hierarchy[key]
    for key,rows in details.items():
        if 向量合计((r.金额 for r in rows),4)!=subtotals[key].金额:
            detail = 净额毛额差额说明(subtotals[key].金额, 向量合计((r.金额 for r in rows), 4), precision)
            if not controls or key in marked:
                raise 输入错误(f'{subtotals[key].位置} 的辅助金额与公司科目行不符，无法确认是否为汇总行；{detail}')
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


def 生成版式(files, specs, target):
    if not target or not specs or len(files) != len(specs):
        raise 输入错误('请同时提供生成版式路径和每份输入的确认内容。')
    data = {}
    for name,spec in zip(files,specs):
        parts = spec.split('|')
        if len(parts)!=4 or not parts[2].isdecimal():
            raise 输入错误(f'{name} 需要 类型|工作表|表头末行|字段=列 ...')
        kind,title,end,bindings = parts
        fields,extensions,roles = {},{},{}
        entry = {'类型':kind,'工作表':title,'表头末行':int(end),'列':fields,
                 '扩展辅助':extensions,'辅助角色':roles}
        seen = set()
        for token in bindings.split():
            key,_,value = token.partition('=')
            if not key or not value or key in seen:
                raise 输入错误(f'{name} 字段缺失或重复：{token}')
            seen.add(key)
            if key.startswith('+'):
                label = key[1:].removesuffix('/编码')
                extensions.setdefault(label,{})['编码' if key.endswith('/编码') else '名称'] = value
            elif key.startswith('@') and len(key)>1:
                roles[key[1:]] = value
            elif key in ('公司标识','会计期间','读取'):
                entry[key] = value
            elif key != '无辅助' or value != '是':
                fields[key] = value
        dims = list(dict.fromkeys(列归属[k] for k in fields if k in 列归属))
        if bool(dims or extensions) == ('无辅助' in seen):
            raise 输入错误(f'{name} 请确认辅助列，确实没有时单独写 无辅助=是。')
        entry['辅助维度'] = dims
        if kind in 表名 and entry.get('读取')!='专用格式':
            missing = 必需字段(kind,fields.keys())-fields.keys()
            if missing:
                raise 输入错误(f'{name} 缺少字段：{"、".join(sorted(missing))}')
        data[name] = entry
    载入版式(None,files,data)
    写资料(target.parent,target.name,data)
    print(f'已生成版式：{target}')
    for name,entry in data.items():
        print(name,entry['工作表'],'确认列',*[f'{k}={v}' for k,v in entry['列'].items()],
              *[f'+{k}{"/编码" if part=="编码" else ""}={v}' for k,pair in entry['扩展辅助'].items() for part,v in pair.items()])
    print('请核实所有独立辅助，包括现金流量和补充项目。即使未选为主辅助也应保留。重复展示同一维度时只取一次。')
    print('下一步使用相同原件，带 --版式方案 和 --判断目录 新目录 后台运行，自动预检。无需单独 --预检。')


def 载入版式(file, input_names, data=None):
    if data is None:
        if not file:
            return {}
        data = json.loads(file.read_text(encoding='utf-8-sig'))
    if not isinstance(data,dict) or not data or len(input_names) != len(set(input_names)) or not data.keys() <= set(input_names):
        raise 输入错误('版式方案需以本次输入中互不重名的文件名为索引。')
    required = {'类型','工作表','表头末行','列','辅助维度'}
    allowed = required | {'公司标识','会计期间','凭证续行','读取','发生额','附页','扩展辅助','辅助角色'}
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
        extensions = entry.get('扩展辅助',{})
        roles = entry.get('辅助角色',{})
        if (not isinstance(extensions,dict) or not isinstance(roles,dict)
                or any(not isinstance(v,str) or not 规范(v) for v in roles.values())
                or (extensions and '组合' in entry['辅助维度'])):
            raise 输入错误(f'{name} 扩展辅助或辅助角色格式错误，十段组合不可重复选列。')
        roles = dict(roles)
        for dim,spec in extensions.items():
            if (not isinstance(dim,str) or not 规范(dim) or dim in 维度覆盖 or dim=='合同编码'
                    or not isinstance(spec,dict) or not set(spec) <= {'编码','名称','角色'}
                    or not set(spec) & {'编码','名称'}):
                raise 输入错误(f'{name} 扩展辅助「{dim}」须单独指定编码或名称列。')
            if '角色' in spec:
                role = spec['角色']
                if not isinstance(role,str) or not 规范(role) or roles.get(dim,role)!=role:
                    raise 输入错误(f'{name} 辅助角色「{dim}」无效或冲突。')
                roles[dim] = role
            for part in ('编码','名称'):
                if part in spec:
                    col = 列号(name,dim,spec[part])
                    if col in columns.values():
                        raise 输入错误(f'{name} 扩展辅助「{dim}」重复使用已确认列。')
                    columns[f'扩展:{dim}:{part}'] = col
        entry = {**entry,'辅助角色':roles,'辅助维度':[*entry['辅助维度'],*extensions]}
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
    if account_kind.startswith(('开发成本','开发产品','在建工程')):
        return '归属项目', 7
    if account_kind.startswith(('管理费用','销售费用','应付职工薪酬','开发间接费用','主营业务','其他业务','投资性房地产')):
        return '按业务性质选择','维度待核'
    if account_kind.startswith(('应交税费','税金及附加')) and leaf != title:
        if any(x in title for x in ('房产税','土地使用税','土地增值税','预交增值税','简易计税')):
            return '涉税项目', 7
        return ('税率档' if re.fullmatch(r'\d+(?:\.\d+)?%|其他税率', leaf) else '税种或核算项目'), 'literal', leaf
    return None


def 分户资料(books):
    grouped = defaultdict(list)
    for book in books:
        rows = defaultdict(list)
        for row in book.行:
            rows[row.编码[0]].append(row)
        for company,items in rows.items():
            grouped[company].append(replace(book,行=items))
    return grouped


def 一级科目资料(books):
    companies = 分户资料(books)
    if len(companies)>1:
        return {(company,k):v for company,group in companies.items() for k,v in 一级科目资料(group).items()}
    explicit, inferred = defaultdict(set), defaultdict(set)
    for book in books:
        for row in book.行:
            code, title = row.编码[3], row.名称.get(4,'')
            if row.一级编码 and row.一级科目:
                explicit[row.一级编码].add(row.一级科目)
            if re.fullmatch(r'\d{4}',code) and title:
                explicit[code].add(title)
            if title and (row.一级编码 or re.fullmatch(r'\d{5,}',code)):
                prefix,*children = 科目路径(code,title)
                if children and prefix.strip():
                    inferred[row.一级编码 or code[:4]].add(prefix.strip())
    return {key:min(group) for key,group in (inferred | explicit).items() if len({规范(v) for v in group}) == 1}


def 专用格式规则(title, root, general, dimensions):
    base = general or 补充规则(root or title)
    kind = root or title
    if base and base[1]=='维度待核':
        return base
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
    if journal is None or not any(r.行类型=='待核辅助' for b in books if b.类别=='余额表' for r in b.行):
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
    companies = 分户资料(books)
    if len(companies)>1:
        rules,names = {},{}
        for company,group in companies.items():
            local = 维度资料(group,{})
            for row in (r for book in group for r in book.行):
                if getattr(row,'配套候选',None):
                    local[row.编码[3]].update(row.配套候选)
            rs,ns = 账户规则(group,exact,overrides,一级科目资料(group),local,批量)
            rules.update({(company,k):v for k,v in rs.items()})
            names.update({(company,k):v for k,v in ns.items()})
        return rules,names
    account_names = defaultdict(set)
    unresolved_names = {}
    待核科目 = {row.编码[3] for book in books for row in book.行 if row.行类型 == '待核辅助'}
    special, other, detail = set(), set(), set()
    composite = defaultdict(set)
    indexed = defaultdict(list)
    for book in books:
        for row in book.行:
            code = row.编码[3]
            indexed[code].append(row)
            if row.维度项:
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
        paths = {x:科目路径(code,x) for x in candidates}
        if len({规范(v[-1]) for v in paths.values()}) > 1:
            raise 输入错误(f'科目 {code} 在输入中有多个名称：{"、".join(sorted(candidates))}。请确认科目对应关系。')
        if paths:
            longest = max(paths,key=lambda x:(len(paths[x]),len(x),x))
            full = tuple(map(规范,paths[longest]))
            if any(tuple(map(规范,p))!=full[-len(p):] for p in paths.values()):
                raise 输入错误(f'科目 {code} 在输入中有多个名称：{"、".join(sorted(candidates))}。请确认科目对应关系。')
            candidates = {longest}
        if not candidates:
            questions.append(f'{unresolved_names[code]}，科目 {code} 缺少可验证的科目名称。')
            continue
        source_title = sorted(candidates)[0]
        semantic = '-'.join(科目路径(code,source_title))
        roots_here = {科目路径(r.一级编码 or code,r.一级科目)[0] for r in indexed[code] if 有值(r.一级科目)}
        if len({规范(k) for k in roots_here})>1:
            raise 输入错误(f'科目 {code} 在同一账套的一级名称不一致。')
        if roots_here and len(科目路径(code,source_title))==1 and 规范(min(roots_here))!=规范(semantic):
            semantic = min(roots_here)+'-'+semantic
        for row in indexed[code]:
            row.判断科目 = semantic
        entry = exact.get(code)
        if entry and 规范('-'.join(科目路径(code,entry[0]))) == 规范(semantic):
            rule = tuple(entry[1:])
            if isinstance(rule[1],str) and rule[1].startswith('专用格式:'):
                label = rule[1].split(':',1)[1]
                if dimensions.get(code) and not any(规范(label)==规范(d) for d in dimensions[code]):
                    questions.append(f'科目 {code} 的指定维度「{label}」未在原表找到，请核实科目规则。')
                    continue
            basis = '内置逐科目规则'
        else:
            rule = 补充规则(semantic)
            basis = '按科目名称匹配标准规则'
            if code in special and code not in other:
                rule = 专用格式规则(semantic,roots.get(code[:4]),rule,dimensions.get(code,set()))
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
        if rule and rule[1] in (3,6,7,8) and code not in overrides:
            rule = ('按业务性质选择','维度待核')
            basis = '按本行科目明细和原始角色选择'
        candidates = dimensions.get(code,set()) | composite.get(code,set())
        if code in overrides:
            candidates = candidates | {k for row in indexed[code] for k in (row.确认维度 or []) if k!='辅助记录'}
            title, label, source, *literal = overrides[code]
            if 规范(title) != 规范(source_title):
                questions.append(f'科目 {code} 的本批规则名称与原表不符。')
                continue
            specific = isinstance(source,str) and source.startswith('专用格式:')
            target = source.split(':',1)[1] if specific else ''
            if specific and candidates and target not in candidates:
                questions.append(f'科目 {code} 的指定维度「{target}」未在原表找到。')
                continue
            if rule and rule[0]=='按业务性质选择' and isinstance(source,int):
                questions.append(f'科目 {code} 的已有规则按业务选择，不能用固定段号覆盖，请按实际维度指定。')
                continue
            if specific and rule and rule[1] in (3,6,7,8,'literal'):
                rule = None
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
            questions.append(f'科目 {code} {source_title}：原表辅助维度有 {listed}，需逐笔判断。')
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
                    questions.append(f'科目 {code} {source_title}：原表辅助维度有 {listed}，需逐笔判断。')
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
        hint = ('请直接带 --判断目录 新目录 后台运行，收到通知后用 --查看判断 --简表 和 --提交判断 办理，无需编写规则。'
                if not 批量 and any('需逐笔判断' in x for x in questions) else '请核对本次科目规则和原表。')
        raise 输入错误(hint+'\n'+details+suffix)
    # 交接前先标注本金能够确定的利息行，避免先要求选择再用合同覆盖答复。
    本金索引(books,account_rules,组合原名(books))
    return account_rules,names


def 项目名称(row, segment, known=None):
    token = row.编码[segment-1]
    direct = row.名称.get(segment)
    if segment==7 and (token=='9999' or direct=='重分类-项目段'):
        return '', ''
    if not 有值(direct) and known and 有值(token):
        direct = known.get((row.编码[0],segment,token))
    return (token if 有值(token) else '',direct if 有值(direct) else '')


def 贷款银行(row,known=None):
    code,name = row.贷款行
    if 有值(name):
        return (code if 有值(code) else ''),name
    token, lender = 项目名称(row,8,known)
    if token and token != row.编码[0] and (
        any(term in lender for term in ('银行','信用社','信用合作','财务有限','财务公司'))
    ):
        return token,lender
    return '', ''


def 本金索引(books, rules,原名):
    loans = defaultdict(set)
    def 已选银行(row):
        picked = 行有效规则(row,rules)
        if picked and picked[1]=='维度:'+picked[0] and 角色名(row.辅助角色.get(picked[0],picked[0])) in ('贷款行','金融机构'):
            parts = {(c,n) for k,c,n,_ in getattr(row,'配套证据',()) if k==picked[0] and (有值(c) or 有值(n))}
            return parts or {候选列(row)[picked[0]]}
        bank = 贷款银行(row,原名)
        return {bank} if any(bank) else set()

    for book in books:
        for row in book.行:
            if 本户(rules,(row.编码[0],row.编码[3]))[1] != 'loan':
                continue
            contract = 合同标识(row)
            if 有值(contract):
                loans[(row.编码[0],contract)].update(已选银行(row))

    for book in books:
        for row in book.行:
            if 本户(rules,(row.编码[0],row.编码[3]))[1]!='interest' or row.行类型 in ('科目汇总','待核辅助'):
                continue
            row.本金匹配 = None
            principal = loans.get((row.编码[0],合同标识(row)))
            if not principal:
                continue
            banks = 已选银行(row)
            if len(banks)>1:
                continue  # 配套处理会保留多个贷款行待核，不能用本金覆盖。
            known = principal | banks
            if len({规范(n) for _,n in known if 有值(n)})>1 or len({c for c,_ in known if 有值(c)})>1:
                if banks:
                    raise 输入错误(f'{row.位置} 的利息贷款银行与同公司同合同的本金资料冲突。')
                row.本金匹配 = ('','','同公司同合同未唯一匹配贷款银行')
            elif not banks and any(有值(n) for _,n in known):
                row.本金匹配 = (next((c for c,_ in known if 有值(c)),''),min(n for _,n in known if 有值(n)),'')


def 组合原名(books):
    # 十段组合缺名称时才使用同户同段的唯一原名，始终保留本行已有名称。
    known = {}
    for book in books:
        for row in book.行:
            if not row.原始组合:
                continue
            for i in (1,5,8,9):
                token,name = row.编码[i-1],row.名称.get(i)
                if 有值(token) and 有值(name):
                    key = row.编码[0],i,token
                    if known.setdefault(key,name)!=name:
                        known[key] = None
    return known


def 辅助规则(books, rules, precision=2, review=False):
    known = 组合原名(books)
    本金索引(books,rules,known)
    def choose(row):
        if row.往来冲突:
            raise 输入错误(row.往来冲突)
        if getattr(row,'本金匹配',None):
            row.选定标签 = '贷款银行'
            return row.本金匹配
        if row.辅助指定 is not None:
            return row.辅助指定
        if (not row.原始组合 and not row.辅助记录 and not row.往来冲突 and not 有值(row.银行账号)
                and not _有效对(row.贷款行) and not 有值(row.合同)
                and not any(_有效对(p) for p in 候选列(row).values())):
            return '', '', ''
        if row.行类型 == '待核辅助':
            _, code, name = row.辅助记录 or ('','','')
            return code, name, (f'原辅助编码 {code or "空"}、名称 {name or "空"}、'
                                f'{金额文字(row.金额, precision)} '
                                f'未能在同公司同期间同科目序时账按编码和名称唯一归类，保留原值待核')
        scope = row.编码[0],row.编码[3]
        rule = 本户(rules,scope)
        picked_rule = 行有效规则(row, rules)
        if picked_rule is not None:
            if picked_rule[1] == '维度待核' or picked_rule[0] == '待判断':
                if not review:
                    labels = '、'.join(行候选(row, rule, row.名称.get(4, '')))
                    raise 输入错误(f'{row.位置} 科目 {scope[1]} 本行候选维度（{labels}）尚未唯一选定，'
                                   '不能猜测输出；请提供判断目录完成判断。')
                return '', '', '主辅助待判断，未确定对象'
            if isinstance(picked_rule[1], str) and picked_rule[1].startswith('维度:'):
                label = picked_rule[1][3:]
                if label=='银行账号' and _有效对(row.原列.get(label,())):
                    token,name = row.原列[label]
                    number = token if 有值(token) else name
                    bank = row.原列.get('银行',('',''))[1]
                    shown = f'{bank} {number}' if bank and not 规范(bank).endswith(规范(number)) else (bank or number)
                    return number,shown,''
                pair = 候选列(row).get(label)
                if pair is None and row.辅助记录 and row.辅助记录[0] == label:
                    pair = row.辅助记录[1:]
                values = list(pair) if isinstance(pair, (list, tuple)) else [pair]
                values = (values + ['', ''])[:2]
                token, name = ('' if not 有值(v) or str(v).strip().lower() in 占位值 else v
                               for v in values)
                if token or name:
                    return token, name, ''
                return '', '', '所选维度无法对应本行有效对象' if any(_有效对(v) for v in 候选列(row).values()) else ''
        # 普通候选已逐行处理。仅保留需要配对的银行、借款和旧格式专有字段。
        dimension,source = rule[:2]
        if source in (5,9) and 有值(row.银行账号):
            return row.银行账号,row.名称.get(5) or row.银行账号,''
        if source in ('loan','interest'):
            token,name = 贷款银行(row,known)
            return token,name,''
        if source in (1,5,9) and row.原始组合:
            token,name = 项目名称(row,source,known)
            return token,name,''
        if source=='year':
            return (row.年份,row.年份,'') if row.年份 else ('','','会计期间无法确认')
        if source=='currency':
            return ('',row.币种,'') if row.币种 else ('','','原表缺币种')
        if row.原始组合 and (row.编码[6]=='9999' or row.名称.get(7)=='重分类-项目段'):
            return '', '重分类调整', ''
        return '', '', ''
    return choose


def 前段编码(code):
    """去掉点或横杠的最后一段，得到分段上级编码候选。"""
    cut = max(code.rfind(sep) for sep in '.-')
    return code[:cut] if cut > 0 else ''


def 校验科目级次(book):
    """在同公司同期间的科目汇总行内沿分段编码找真实存在、可唯一定位的最近上级，核对父子级次；不重算级次，上级不唯一时不推断关系。"""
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
                if len(hits)==1:
                    parent = hits[0]
                break
            if parent is not None and level is not None and parent.科目级次 is not None and level <= parent.科目级次:
                raise 输入错误(f'科目 {code}（{child.位置}）级次为 {level}，其分段上级 {parent.编码[3]}（{parent.位置}）级次为 {parent.科目级次}，父子级次相同或倒挂，子科目级次必须大于上级。')



def 向量合计(rows, size):
    amounts = [0] * size
    for row in rows:
        for index, value in enumerate(row):
            amounts[index] += value
    return tuple(amounts)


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
        if not row.末级 or key in existing or not any(row.金额):
            continue
        if issue and not (token or name):
            book.警示.append((row.位置,'未取得辅助对象',issue))
            continue
        # 原科目名称和编码已在前两列展示，不再复制成一个辅助对象。
        repeats_subject = (本户(rules,key)[1]=='literal' and token==key[1]
                           and 规范(name)==规范(row.名称.get(4)))
        if (token or name) and not repeats_subject:
            expanded.append(replace(row,行类型='辅助明细',科目级次=None,辅助指定=(token,name,issue)))
    book.行 = expanded


def 核实表尾合计(book,precision):
    if not book.表尾控制:
        return
    pos,expected = book.表尾控制
    fields = 原金额[book.类别]
    actual = book.控制合计
    if actual is None:
        actual = 向量合计((r.金额 for r in book.行),len(fields))
    diffs = [f'{k} 原表尾数 {a/10**precision:,.{precision}f}，本次计入 {b/10**precision:,.{precision}f}'
             for k,a,b in zip(fields,expected,actual) if a is not None and a!=b]
    if diffs:
        raise 输入错误(f'{pos} 表尾合计与本次计入范围不符，请核实取数列、科目层级及辅助明细是否重复计入。'+'，'.join(diffs))


def 准备输出(books, rules, names, choose, roots, 取=None):
    取 = 取 or 本批维度(books)
    results, traces, checks, warnings = {}, {}, [], []
    for book in books:
        kind = book.类别
        if kind=='余额表':
            区分科目与辅助(book,rules,choose)
            for row in book.行:
                # 类型无法归入任何业务维度的明细只留待核，避免辅助列为空被当成科目汇总。
                if (row.行类型 == '辅助明细' and row.辅助记录 and row.辅助指定 is None
                        and 有值(row.辅助记录[0]) and 维度来源(row.辅助记录[0]) is None
                        and not 采用维度(row,本户(rules,(row.编码[0],row.编码[3])),本户(names,(row.编码[0],row.编码[3])))):
                    if not 已知角色(row,row.辅助记录[0]):
                        row.行类型,row.科目级次 = '待核辅助',None
        data = []
        trace = []
        amounts = {}
        group_keys = {}
        balance_layers = defaultdict(list)
        leaf_rows = set()
        for position, row in enumerate(book.行):
            company, code = row.编码[0], row.编码[3]
            account_name = 本户(names,(company,code))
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
            if issue:
                warnings.append((kind,str(row.位置),code,issue))
            if kind == '序时账':
                first_code = row.一级编码 or (code[:4] if re.fullmatch(r'\d{4,}|\d{4}(?:[.-]\d+)+',code) else '')
                first_name = row.一级科目 or 本户(roots,(company,first_code))
                data.append((row.日期,row.类型 or None,row.凭证,row.摘要 or None,code,row.名称.get(4) or account_name,*row.金额,
                             aux or None,aux_name or None,first_code or None,first_name or None,row.期间 or None))
                output_row = len(data)+1
            elif row.行类型 == '待核辅助' and book.补充核对 is not None:
                output_row = None
            elif row.行类型:
                # 缺项说明只用于区别科目与明细，不能当作原始辅助名称。
                if row.行类型 in ('辅助明细','待核辅助') and not (aux or aux_name):
                    aux_name = '未列明辅助项目'
                o,d,c,e = row.金额
                level = row.科目级次 if row.行类型 == '科目汇总' else None
                data.append((code,account_name,aux or None,aux_name or None,o,None,d,c,e,None,level))
                output_row = len(data)+1
                if row.行类型 == '科目汇总' and row.末级:
                    leaf_rows.add(output_row)
                if book.补充核对 is not None:
                    balance_layers[(company,code)].append((row.行类型,row.金额))
            else:
                picked = 行有效规则(row,rules)
                label = getattr(row,'选定标签',None) or (picked or 本户(rules,(company,code)))[0]
                role = (label,row.辅助角色.get(label,label))
                key = (company,code,role,aux,aux_name,row.科目级次) if aux else (company,code,position)
                if key not in amounts:
                    amounts[key] = [0,0,0,0]
                    group_keys[key] = (len(amounts)+1,code,account_name,aux or None,aux_name or None,row.科目级次)
                for i,value in enumerate(row.金额):
                    amounts[key][i] += value
                output_row = group_keys[key][0]
            trace_aux, trace_name = ((row.辅助记录[1],row.辅助记录[2])
                                     if row.行类型=='待核辅助' and row.辅助记录 else (aux,aux_name))
            if row.行类型 == '待核辅助' and row.辅助记录 and row.辅助记录[0]:
                trace_label = row.辅助记录[0]
            elif kind == '余额表' and row.行类型 == '辅助明细' and row.辅助记录 and row.辅助记录[0] and row.辅助指定 is not None:
                trace_label = row.辅助记录[0]
            elif 空分录 or (kind == '余额表' and row.行类型 == '科目汇总' and not (aux or aux_name)):
                trace_label = None
            else:
                picked = 行有效规则(row, rules)
                trace_label = (picked[0] if picked and picked[0] != '待判断'
                               else 本户(rules,(company,code))[0])
                trace_label = getattr(row, '选定标签', None) or trace_label
                if kind == '序时账' and not row.行类型 and not (aux or aux_name) and not 取(row):
                    trace_label = None
                elif len(row.维度项) == 1 and next(iter(row.维度项)) in ('银行账户','银行账号'):
                    trace_label = next(iter(row.维度项))
            trace.append((row.位置.文件,row.位置.页,row.位置.行,row.行号 or None,company,code,row.原始组合 or row.合计原文 or None,trace_label,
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
        results[kind], traces[kind] = data, trace
        size = len(原金额[kind])
        controlled = book.控制合计 is not None
        source_total = book.控制合计 if controlled else 向量合计((r.金额 for r in book.行),size)
        output_total = 向量合计((tuple(r[i] for i in 金额列[kind]) for r in check_rows),size)
        if source_total != output_total:
            raise 输入错误(f'{kind} 清洗前后金额不一致，停止交付。')
        for field,a,b in zip(原金额[kind],source_total,output_total):
            checks.append((kind,field,a,b,a-b,'清洗前后一致'))
        warnings.extend((kind,str(pos),'',f'{reason}：{text}') for pos,reason,text in book.警示)
    return results,traces,checks,warnings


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


def 本批维度(books):
    """限定本批缓存普通行的原始维度；专用表、后来转为补充核对的表及新增拆分行实时取。"""
    归属 = {id(row): book for book in books if getattr(book,'补充核对',None) is None for row in book.行}
    缓存 = {}

    def 取(row):
        key = id(row)
        book = 归属.get(key)
        if book is None or getattr(book,'补充核对',None) is not None:
            return 原始维度(row)
        hit = 缓存.get(key)
        if hit is not None and hit[0] is row:
            return hit[1]
        value = 原始维度(row)
        缓存[key] = (row,value)
        return value

    # 本批复用完毕后调用即可释放缓存，避免额外占用内存。
    取.释放 = 缓存.clear
    return 取


def 汇集原始维度(source, trace, 取=None):
    """按结果行关联，汇总时只展示全部来源行一致的维度。不同表的同行号不能互配。"""
    取 = 取 or 原始维度
    flat, labels, details = {}, defaultdict(dict), defaultdict(list)
    if source.类别 == '序时账':
        for row,item in zip(source.行,trace,strict=True):
            dims = 取(row)
            labels[item[4]].update(dict.fromkeys(dims))
            flat[item[-1]] = dims
    else:
        by_location = {}
        for row in source.原始余额行:
            company,code = row.编码[0],row.编码[3]
            dims = 取(row)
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


def 写出文件组(任务, precision, 并行=False):
    from concurrent.futures import ProcessPoolExecutor
    if 并行 and len(任务) > 1:
        主表 = 任务[:-1]
        最大 = max(range(len(主表)), key=lambda i: sum(len(s[1]) * len(s[2]) for s in 主表[i][1]))
        path, sheets = 主表[最大]
        with ProcessPoolExecutor(max_workers=1) as pool:
            future = pool.submit(_write_book, path, sheets, precision)
            for i, (item_path, item_sheets) in enumerate(任务):
                if i != 最大:
                    _write_book(item_path, item_sheets, precision)
            future.result()
    else:
        for path, sheets in 任务:
            _write_book(path, sheets, precision)


def _write_book(path, sheets, precision):
    opts = {'constant_memory':True,'strings_to_formulas':False,'strings_to_urls':False,'strings_to_numbers':False}
    with xlsxwriter.Workbook(path,opts) as book:
        amount_fmt = book.add_format({'num_format':'#,##0' + ('.'+'0'*precision if precision else '')})
        date_fmt = book.add_format({'num_format':'yyyy-mm-dd'})
        for name,columns,rows,num_cols,widths in sheets:
            sheet = book.add_worksheet(name)
            if name == '原始辅助余额':
                sheet.hide()
            if len(columns)>16384:
                raise 输入错误(f'{name} 的原始维度超出 Excel 列数上限。')
            write_string = sheet.write_string
            for i,title in enumerate(columns):
                if write_string(0,i,title) != 0:
                    raise 输入错误(f'{name} 表头超出Excel单元格允许长度。')
            金额列 = set(num_cols)
            for r,row in enumerate(rows,1):
                if r >= 1048576:
                    raise 输入错误(f'{name} 的结果超过 Excel 单张表可容纳的行数。')
                for c,value in enumerate(row):
                    if value is None or value == '':
                        continue
                    if c in 金额列:
                        if abs(value) >= 10**15:
                            raise 输入错误(f'{name} 第{r+1}行金额超过 Excel 可安全回读的精度。')
                        sheet.write_number(r,c,value/(10**precision),amount_fmt)
                    elif isinstance(value,date):
                        sheet.write_datetime(r,c,value,date_fmt)
                    else:
                        if (write_string if isinstance(value,str) else sheet.write)(r,c,value) != 0:
                            raise 输入错误(f'{name} 第{r+1}行的值超出Excel单元格允许长度。')


class _Calamine回读表:
    def __init__(self, sheet, title, hidden):
        self._sheet = sheet
        self.title = title
        self.sheet_state = 'hidden' if hidden else 'visible'

    @property
    def values(self):
        if self._sheet.start != (0,0):
            raise ValueError(f'{self.title} 数据起始行列不是(0,0)。')
        for row in self._sheet.iter_rows():
            yield [None if v == '' else v for v in row]


class _Calamine回读书:
    def __init__(self, calamine, path):
        self._book = calamine.CalamineWorkbook.from_path(str(path))
        hidden_enum = calamine.SheetVisibleEnum.Hidden
        self.sheetnames = self._book.sheet_names
        self._sheets = {m.name:(m.name,m.visible == hidden_enum) for m in self._book.sheets_metadata}

    def __getitem__(self, name):
        title,hidden = self._sheets[name]
        return _Calamine回读表(self._book.get_sheet_by_name(title),title,hidden)

    def close(self):
        self._book.close()


def _回读工作簿(path):
    try:
        import python_calamine
    except ImportError:
        return load_workbook(path,read_only=True,data_only=True)
    try:
        return _Calamine回读书(python_calamine,path)
    except Exception:
        # 仅在未安装或格式不支持打不开时回退；建好后真实不一致照常报错，不回退。
        return load_workbook(path,read_only=True,data_only=True)


def _verify_output(path, kind, expected, precision, source, company, columns, details):
    from datetime import datetime
    book = _回读工作簿(path)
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


def 写结果(args, books, supplements, rules, names, prepared, 取=None):
    取 = 取 or 本批维度(books)
    results,traces,checks,warnings = prepared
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
        任务 = []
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
            flat,labels,details = 汇集原始维度(source,traces[kind],取)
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
                任务.append((target, sheets))
                verify.append((target,kind,rows,source,code,columns,details[code]))
                counts[code][kind] = len(rows)
            # 结果表行号跟着分户文件重新编号，核对表仍指得回原表。
            traces[kind] = [(*item[:-1],order[item[4]][item[-1]]) if item[-1] else item for item in traces[kind]]
        释放 = getattr(取,'释放',None)
        if 释放 is not None:
            释放()
        if split:
            print(f'按公司拆分为 {len(companies)} 个目录：')
            for code in companies:
                detail = '、'.join(f'{kind} {counts[code][kind]} 行' for kind in 表名 if kind in counts[code])
                print(f'  {folders[code]}：{detail}')
        sources = [*books,*supplements.values()]
        overview = []
        audit_checks = list(checks)
        for b in sources:
            kind = b.类别
            def 取数项(*cols):
                overview.append((kind,b.文件,b.页,*cols))
            n = b.源行数 if b.源行数 is not None else len(b.行)
            if kind in results:
                fields = ' '.join(f'{key}={get_column_letter(col+1)}' for key,col in b.字段.items())
                print(f'{kind} 原表 {n} 行，结果 {len(results[kind])} 行。实际取列 {fields}。{b.列依据 or ""}')
            取数项('表头末行',b.表头,b.识别方式,b.期间 or '未注明',n,
                len(results[kind]) if kind in results else None,None,None,None)
            for key,col in sorted(b.字段.items(),key=lambda item:item[1]):
                取数项(key,get_column_letter(col+1),b.列依据 if key in ('借方','贷方') and b.列依据 else b.识别方式)
            for number,reason in b.合计 if b.补充核对 is None else ():
                if b.表尾控制 and b.表尾控制[0].行==number:
                    reason += '，已独立核实 ' + ' '.join(
                        f'{k}={a/10**precision:,.{precision}f}' for k,a in zip(原金额[kind],b.表尾控制[1]) if a is not None)
                    print(f'{kind} 第{number}行{reason}')
                取数项('不计入明细',number,reason)
            for company,effective,shape,total,annual,current,missing,evidence in b.期初核对:
                取数项('期初口径',None,None,None,None,None,f'{company}/{effective}',shape,
                    核对依据(total,annual,current,missing,evidence))
            if kind not in traces:
                continue
            trace = traces[kind]
            represented = {t[2] for t in trace if t[0]==b.文件 and t[1]==b.页}
            linked = {(t[4],t[-1]) for t in trace if t[-1]}
            # 专用配套表可能在匹配时展开或归并，原始行归属另在辅助匹配中记录。
            if b.补充核对 is None and len(represented)!=n:
                raise 输入错误(f'{b.文件} 读取 {n} 行，仅能追溯 {len(represented)} 行。')
            if len(linked)!=len(results[kind]):
                raise 输入错误(f'{b.文件} 结果行号与来源不对应。')
            scale = 10**precision
            if b.补充核对 is None:
                audit_checks.append((kind,'来源行数',n*scale,len(represented)*scale,0,'含保留来源的零额行，按行号去重'))
            audit_checks.append((kind,'结果行数',len(linked)*scale,len(results[kind])*scale,0,'来源对应的结果行与实际出表行'))
        trace_columns = ['源文件','源工作表','源表行号','原分录行号','公司标识','科目编码','原账户组合或合计','选定维度','辅助核算编码','辅助核算名称','原辅助维度','结果表行号']
        sheets = [
            ('读取与取数说明',['表种','源文件','工作表','字段或项目','原表列或行号','取数依据','会计期间','原表行数','结果行数','公司/期间','期初形态','判别依据'],
             overview,(),[14,36,22,20,17,45,22,14,14,28,48,80]),
            ('转换规则',['科目编码','科目名称','选定维度','规则依据','限定公司'],
             list(规则明细(rules,names)),(),[18,48,29,60,32]),
            ('清洗结果核对',['范围','项目','原表或来源','清洗结果','差额','核对口径'],audit_checks,(2,3,4),[13,21,22,22,18,49]),
            ('转换差异',['表种','位置','科目编码','转换问题'],warnings,(),[14,51,18,60]),
        ]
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
        import multiprocessing
        任务.append((report, sheets))
        main_file = getattr(sys.modules.get('__main__'), '__file__', None)
        并行 = (sum(sum(len(s[1]) * len(s[2]) for s in book_sheets) >= 100000
                    for _, book_sheets in 任务) >= 2
                and not multiprocessing.current_process().daemon
                and bool(main_file) and Path(main_file).is_file())
        写出文件组(任务, precision, 并行)
        reading = monotonic()
        audit = load_workbook(report,read_only=True,data_only=True)
        try:
            rows = list(audit['清洗结果核对'].values)
            if len(rows) != len(audit_checks)+1 or len(audit.sheetnames) != len(sheets):
                raise 输入错误('核对工作簿保存后结构复核失败。')
            for values,expected_row in zip(rows[1:],audit_checks):
                if (values[:2]!=expected_row[:2] or any(
                        round(values[i]*(10**precision))!=expected_row[i] for i in (2,3,4))):
                    raise 输入错误(f'{expected_row[0]} {expected_row[1]} 核对数回读不一致。')
            read_rows = list(audit['读取与取数说明'].values)
            if not read_rows or tuple(read_rows[0][-3:]) != ('公司/期间', '期初形态', '判别依据'):
                raise 输入错误('读取与取数说明表头复核失败。')
            expected_details = []
            for b in sources:
                for company, effective, shape, total, annual, current, missing, evidence in b.期初核对:
                    expected_details.append((
                        f'{company}/{effective}', shape,
                        核对依据(total,annual,current,missing,evidence)))
            actual_details = [tuple(row[-3:]) for row in read_rows[1:] if row[-3] is not None]
            if actual_details != expected_details:
                raise 输入错误('读取与取数说明的期初形态回读不一致，停止交付。')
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


def 对比成果(old, new, report):
    """按分户目录和表种配对。只比较清洗成品，含隐藏明细。"""
    from contextlib import closing, nullcontext
    from itertools import zip_longest
    def 文件表(folder):
        files = {}
        for kind in 表名.values():
            for path in folder.rglob('*_'+kind+'.xlsx'):
                key = path.parent.relative_to(folder),kind
                if key in files:
                    raise 输入错误(f'{path.parent} 有多份{kind}，请指定单批成果目录。')
                files[key] = path
        if not files:
            raise 输入错误(f'{folder} 未找到清洗成品。')
        return files
    left,right = 文件表(old),文件表(new)
    total = 0
    with (report.open('x',encoding='utf-8-sig') if report else nullcontext()) as log:
        def 记录(*args):
            nonlocal total
            total += 1
            line = json.dumps(args,ensure_ascii=False,default=str)
            if total<=12:
                print(line)
            if log:
                print(line,file=log)
        for key in sorted(left.keys()|right.keys()):
            tag = str(key[0]/key[1])
            if key not in left or key not in right:
                记录(tag,'原目录缺表' if key not in left else '新目录缺表')
                continue
            with closing(_回读工作簿(left[key])) as a, closing(_回读工作簿(right[key])) as b:
                if a.sheetnames!=b.sheetnames:
                    记录(tag,'工作表',a.sheetnames,b.sheetnames)
                for title in a.sheetnames:
                    if title not in b.sheetnames:
                        continue
                    x,y = a[title],b[title]
                    start = total
                    if x.sheet_state!=y.sheet_state:
                        记录(tag,title,'可见性',x.sheet_state,y.sheet_state)
                    count = 0
                    by_field = Counter()
                    for count,(r,s) in enumerate(zip_longest(x.values,y.values,fillvalue=()),1):
                        if count==1:
                            headers = list(r or s)
                        for j,(v,w) in enumerate(zip_longest(r,s),1):
                            if v!=w:
                                col = get_column_letter(j)
                                field = headers[j-1] if j<=len(headers) else col
                                by_field[col] += 1
                                记录(tag,title,col+str(count),field,v,w)
                    print(f'{tag} / {title} 含表头 {count} 行，差异 {total-start}，按列 {dict(by_field)}')
    print(f'成品差异共 {total} 处。')
    if total:
        raise SystemExit(1)


def 唯一输入(path):
    if not any(c in path.name for c in '*?'):
        return path
    matches = [f for f in path.parent.glob(path.name) if f.is_file() and not f.name.startswith('~$')]
    if len(matches)!=1:
        raise 输入错误(f'{path.name} 匹配到 {len(matches)} 份文件，请缩小到唯一原件。')
    return matches[0]


def 结构简表(data):
    # 供直接阅读，整行保留原始坐标，不自动选列。
    for file in data:
        print('文件',file['文件'])
        for page in file['工作表']:
            print('工作表',page['名称'],page['可见性'],'合并范围',','.join(page['合并区域']) or '无')
            shown = set()
            for section in ('样例行','方向及合计','尾行'):
                for row in page.get(section,()):
                    number = row['行号']
                    if number in shown:
                        continue
                    shown.add(number)
                    cells = [f'{k}={v}' for k,v in row['单元格'].items() if v not in (None,'')]
                    if row.get('未计算公式'):
                        cells.append('公式无缓存 '+','.join(row['未计算公式']))
                    if cells:
                        print(f'{section} {number}', ' | '.join(cells))
            for col,labels in page.get('标签示例',{}).items():
                print(f'{col} 列可能的标签（仅供确认）','、'.join(labels))
            for sample in page.get('格式样例',()):
                print('格式',sample['位置'],sample['原值'])


def 独立列统计(rows,area,start,combined):
    from 读取账表 import 拆维度
    try:
        lo,hi = map(column_index_from_string,area.split(':'))
        source = column_index_from_string(combined) if combined else None
        first = int(start)
        if not 1<=lo<=hi<=16384 or not 1<=first<=1048576 or (source and (first<2 or lo<=source<=hi or source>16384)):
            raise ValueError
    except ValueError:
        raise 输入错误('需要独立列范围和数据首行号，对照组合列应在范围外，上一行为标签。')
    columns = range(lo,hi+1)
    count,samples = Counter(),defaultdict(dict)
    same = different = mapped = 0
    for i,row in enumerate(rows(min_row=max(1,first-1)),max(1,first-1)):
        def value(j):
            return 文本(row[j-1].value) if j<=len(row) else ''
        if i<first:
            labels = [value(j) for j in columns]
            if source and (not all(labels) or len(set(labels))!=len(labels)):
                raise 输入错误('上一行缺少独立列名称或标签重复，请核实范围。')
            continue
        values = {}
        for j in columns:
            raw = value(j)
            if raw:
                count[j] += 1
                if len(samples[j])<2:
                    samples[j].setdefault(raw,i)
                if source:
                    values[labels[j-lo]] = raw
        if not source or not (values or value(source)):
            continue
        try:
            pairs = 拆维度(value(source),f'{combined}{i}')
            expected = {k:','.join(v for v in pair if v) for k,pair in pairs.items() if any(pair)}
        except 输入错误:
            expected = None
        if expected and expected.keys()==values.keys() and all(
                values[k]==v or (pairs[k][0] and values[k].startswith((pairs[k][0]+',',pairs[k][0]+'，')))
                for k,v in expected.items()):
            mapped += 1
        if expected==values and values:
            same += 1
        else:
            different += 1
            if different<=12:
                print(f'第{i}行请查原值',value(source),values)
    for j in columns:
        col = get_column_letter(j)
        print(f'{col} 非空 {count[j]}',*[f'{col}{i}={raw}' for raw,i in samples[j].items()])
    if source:
        print(f'有内容的行按标签和编码名称完整相符 {same} 行，不一致 {different} 行。')
        print(f'标签与编码对应 {mapped} 行，无编码时按名称逐行比对。')
        if mapped and mapped==same+different:
            print('两侧维度对应。若一侧为核算原文，另一侧仅作显示分组，按核算原文取值。分列仍含编码和名称时，不要把编码并入名称。')


def 标签统计(rows,col,start):
    from 读取账表 import 拆维度
    try:
        index = column_index_from_string(col)
        first = int(start)
        if not 1<=first<=1048576 or index>16384:
            raise ValueError
    except ValueError:
        raise 输入错误('查标签需要列字母和数据首行号。')
    empty = placeholder = other = 0
    count = Counter()
    samples = defaultdict(dict)
    for number,row in enumerate(rows(min_row=first),first):
        raw = 文本(row[index-1].value) if len(row)>=index else ''
        if not raw:
            empty += 1
            continue
        pos = f'{col}{number}'
        try:
            pairs = 拆维度(raw,pos)
        except 输入错误:
            other += 1
            if other<=3:
                print('未识别',pos,raw)
            continue
        if not any(any(pair) for pair in pairs.values()):
            placeholder += 1
        for label,pair in pairs.items():
            if any(pair):
                count[label] += 1
                if len(samples[label])<3:
                    samples[label].setdefault(pair,pos)
    print(f'{col} 列从第 {first} 行起，未填 {empty} 行，占位 {placeholder} 行，未识别 {other} 行，含合计与页脚。')
    for label,n in count.items():
        print(f'{label} {n} 行',*[f'{pos}={c},{v}' for (c,v),pos in samples[label].items()])


def 查询原件(path, args):
    from 读取账表 import 合计科目
    from 接入专用格式 import 打开源
    from openpyxl.utils.cell import range_boundaries
    title,loc,*code = args.查原值 or args.查科目 or args.查标签
    try:
        if code and not args.查标签:
            index = column_index_from_string(loc)
            lo,hi,first,last = 1,16384,1,None
        elif not args.查标签:
            areas = defaultdict(list)
            for area in loc.split(','):
                left,top,right,bottom = range_boundaries(area.strip())
                if not (1<=left<=right<=16384 and 1<=top<=bottom<=1048576 and bottom-top<200):
                    raise ValueError
                for n in range(top,bottom+1):
                    areas[n].append((left,right))
                if len(areas)>200:
                    raise ValueError
            first,last = min(areas),max(areas)
    except (TypeError,ValueError):
        raise 输入错误('请提供不超过200行的原表区域或科目列字母。')
    with 打开源(path) as sheets:
        for name,_,rows,_,_ in sheets:
            if name!=title:
                continue
            if args.查标签:
                if ':' in loc or args.对照组合:
                    return 独立列统计(rows,loc,code[0],args.对照组合)
                return 标签统计(rows,loc,code[0])
            matched = 0
            for i,row in enumerate(rows(min_row=first,max_row=last),first):
                if code:
                    raw = 文本(row[index-1].value) if len(row)>=index else ''
                    subtotal = 合计科目(raw)
                    if raw!=code[0] and not (subtotal and subtotal[1]==code[0]):
                        continue
                    matched += 1
                    if not args.起始<=matched<args.起始+args.条数:
                        continue
                if not code and i not in areas:
                    continue
                cells = {get_column_letter(j):cell.value
                         for left,right in ([(lo,hi)] if code else areas[i])
                         for j,cell in enumerate(row[left-1:right],left) if cell.value is not None}
                print(json.dumps([name,i,cells],ensure_ascii=False,default=str))
            if code:
                print(f'科目匹配 {matched} 行（含明确的科目合计）。')
            return
    raise 输入错误(f'{path.name} 没有工作表 {title}，请用 --查看结构 核实。')


def main():
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    start = monotonic()
    args = 准备参数()
    if args.对比成果:
        return 对比成果(*args.对比成果,args.差异清单)
    if args.输入:
        args.输入 = [唯一输入(p) for p in args.输入]
    if args.对照组合 and not args.查标签:
        raise 输入错误('--对照组合 需要 --查标签 和独立列范围。')
    if args.查原值 or args.查科目 or args.查标签:
        if len(args.输入 or [])!=1 or not 1<=args.条数<=200 or args.起始<1:
            raise 输入错误('请用 --输入 指定一份原件，起始从1开始，条数为1至200。')
        return 查询原件(args.输入[0],args)
    if args.查看判断 or args.提交判断:
        return 办理判断(args.判断目录,args.提交判断,args.事项,args.起始,args.条数,args.简表)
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
    if args.生成版式 or args.确认:
        return 生成版式([f.name for _,f,_ in inp],args.确认,args.生成版式)
    if args.查看结构:
        data = [查看结构(file,args.样例行数,args.扩展探查) if file.suffix.casefold() in ('.xlsx','.xlsm')
                else 查看旧表(file,args.样例行数) for _,file,_ in inp]
        if args.简表:
            return 结构简表(data)
        print(json.dumps(data,ensure_ascii=False,default=str))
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
        if not native and book.类别 in 表名:
            核实表尾合计(book,args.金额小数位)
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
    rules,names = 账户规则(books,exact,user_rules,roots,维度资料(books,supplements),bool(args.判断目录))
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
    取 = 本批维度(books)
    原始快照 = 辅助复核.保存快照(books,rules,取,维度来源)
    应用辅助(books,supplements,rules,names,args.金额小数位)
    choose = 辅助规则(books,rules,args.金额小数位,args.可复核版)
    prepared = 准备输出(books,rules,names,choose,roots,取)
    辅助复核.关联实取角色(原始快照,prepared[1],rules,维度来源)
    主辅助异常 = 辅助复核.主辅助异常核查(原始快照,维度来源)
    prepared[3].extend(辅助复核.主辅助异常警示(主辅助异常))
    原始快照.clear()
    print(f'清洗及勾稽 {monotonic()-analyzed:.2f} 秒。')
    for book in supplements.values():
        print(f'{book.文件} → {book.类别}，工作表「{book.页}」，表头至第{book.表头}行，{len(book.行)}条。')
    for book in books:
        print(f'{book.文件} → {book.类别}，工作表「{book.页}」，表头至第{book.表头}行，{len(book.行)}条。')
    print(f'科目 {len(names)} 项。转换差异 {len(prepared[3])} 条。')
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
        print('预检通过，本次没有生成结果文件。')
    else:
        final = 写结果(args,books,supplements,rules,names,prepared,取)
        for kind,key,raw,result,diff,_ in prepared[2]:
            unit = 10**args.金额小数位
            print(f'{kind} {key} 原表 {raw/unit:,.{args.金额小数位}f} 成品 {result/unit:,.{args.金额小数位}f} 差额 {diff/unit:,.{args.金额小数位}f}')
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
