"""把同类账户组合账表转换成借贷两列。"""
import argparse
from time import monotonic, sleep
from 批量判断 import (输入指纹, 规则明细, 写资料, 特征, 复用版式, 核查复用, 保存版式,
                  已验证方案, 行有效规则, 候选列, _有效对)
from 辅助选择 import 选科目, 库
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
except ImportError as exc:
    raise SystemExit('缺少 Excel 读写组件。请由 Agent 按技能中的安装说明补齐后再运行。') from exc

try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None

from 读取账表 import 输入错误, 字段, 规范, 文本, 有值, 标识, 读表, 查看结构, 金额, 位置, 核实分录日期, 行会计期间, 金额文字, 判别期初形态, 净额毛额差额说明, 必需字段, 期间格式
from 接入专用格式 import 辅助表, 核对列, 应用辅助, 标记上级, 查看旧表, 直接下级, 维度资料, 维度来源, 采用维度, 读专用格式, 汇总, 标注配套候选
import 辅助复核
import 账表说明, 成品身份, uuid
import 原件分户 as 分
import 辅助类别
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
    p.add_argument('--科目规则', type=Path, help='旧编码规则已停用')
    p.add_argument('--判断目录', type=Path, help='保存本批版式与选择的空目录')
    mode = p.add_mutually_exclusive_group()
    mode.add_argument('--查看判断',action='store_true', help='从已验证方案查看各科目统一选取的维度、行数和依据')
    p.add_argument('--简表',action='store_true', help='配合 --查看结构 分行显示表头、样例和取数线索')
    p.add_argument('--起始',type=int,default=1)
    p.add_argument('--条数',type=int,default=20)
    p.add_argument('--等待秒数', type=int, default=300, help='兼容旧命令，现行流程无需等待人工答复')
    p.add_argument('--复用方案', type=Path, help='复用已验证版式，核对表头、字段和账套后按科目重新选择')
    p.add_argument('--可复核版', action='store_true',help='沿用旧版可复核文件名前缀')
    p.add_argument('--表头别名', type=Path, help='已停用，请使用 --生成版式 和 --确认')
    p.add_argument('--指定列', type=Path, help='已停用，请在版式方案中确认列位置')
    mode.add_argument('--探查辅助',type=Path,help='将未标注类别及可核实原文组合写入新证据文件后退出')
    p.add_argument('--辅助证据',type=Path,help='本批探查结果，按原件重验')
    p.add_argument('--确认类别',nargs='+',default=[],help='证据组编号、唯一标签序列或 全部=标签序列')
    p.add_argument('--位置定义',nargs='+',default=[],help='经原件明确的 编号=类别一,类别二@依据位置')
    mode.add_argument('--统计列',nargs=3,help='工作表 列字母或逗号分隔多列 数据首行')
    mode.add_argument('--特殊行',nargs=4,help='工作表 列 数据首行 逗号分隔的原文后缀')
    mode.add_argument('--按主体归档',nargs='+',type=Path,help='已通过验收的年度目录，配合新输出目录')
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
    if override:
        raise 输入错误('不再按固定科目编码覆盖顺位，请通过版式中的辅助角色确认列义。')
    return 库,{}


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


from 核算关系 import 识别分户余额, 建立目录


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


方案类型 = {分.配套,'序时账','余额表','核算项目明细表','核算项目余额表'}
方案列 = set(字段) | {'日','账簿编号','末级','级次','合并辅助','账面借方','账面贷方','年','月','币种'}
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
            elif key in ('单行科目','全为明细','仅末级','空维度控制'):
                if value not in ('是','否'):raise 输入错误(f'{name} {key} 只能为是或否')
                entry.setdefault('行规则',{})[key]=value=='是'
            elif key=='名称分隔':
                entry.setdefault('行规则',{})[key]=value
            elif key in 分.参数 or key in ('公司标识','会计期间','读取'):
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
    allowed = required | 分.参数 | {'公司标识','会计期间','凭证续行','读取','发生额','附页','扩展辅助','辅助角色','行规则'}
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
        分.检查(name,entry)
        if kind==分.配套:
            entry={**entry,'类型':'余额表','配套余额':True}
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



分段名称 = {3:'部门', 5:'子科目', 6:'产品', 7:'项目', 8:'往来', 9:'银行'}


def 归类无类型辅助(books):
    """原表只有辅助编码、名称而无类型时，按同公司同期间同科目序时账的唯一编码名称确定维度。"""
    journal = next((book for book in books if book.类别 == '序时账'), None)
    def 待核(r):
        return r.行类型!='科目汇总' and r.辅助记录 and not r.辅助记录[0]
    if journal is None or not any(待核(r) for b in books if b.类别=='余额表' for r in b.行):
        return
    # 按公司、科目、原编码和名称建立索引，避免同一科目多行待核时反复扫描全部金额行。
    index = defaultdict(list)
    for row in journal.行:
        if not 有值(row.期间) or row.编码[0] == '本批账套':
            continue
        for segment, label in 分段名称.items():
            token, title = row.编码[segment-1], row.名称.get(segment,'')
            if 有值(token) and 有值(title):
                index[(row.编码[0],row.编码[3],规范(token),规范(title))].append((行会计期间(row),label))
    for book in books:
        if book.类别 != '余额表':
            continue
        for row in book.行:
            if not 待核(row):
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
                label=next(iter(labels))
                if label in row.原列 or label in row.维度项:
                    continue
                if book.补充核对 is None:
                    row.仅展示+=(('未标明维度',code,name),)
                    row.位置类别={**getattr(row,'位置类别',{}),label:'未标明维度'}
                else:
                    row.辅助记录=(label,code,name)
                row.行类型 = '辅助明细'



def 账户规则(books, exact, overrides, roots, dimensions, 批量=False, prior=()):
    previous={(r['公司'],r['科目编码'],r.get('科目名称')):r['选择'] for r in prior if r.get('统一')}
    grouped=defaultdict(list)
    names,rules={},{}
    for book in books:
        if book.类别=='核算项目明细表':
            continue  # 配套明细已归到对应原始分录
        for row in book.行:
            row.来源表种 = int(book.类别!='序时账')
            grouped[row.编码[0],row.编码[3]].append((book.类别,row))
    for key,rows in sorted(grouped.items()):
        company,code=key
        paths={row.名称[4]:科目路径(code,row.名称[4]) for _,row in rows if 有值(row.名称.get(4))}
        if not paths:
            raise 输入错误(f'{rows[0][1].位置}，科目 {code} 缺少可验证的科目名称。')
        title=max(paths,key=lambda x:(len(paths[x]),len(x),x))
        full=tuple(map(规范,paths[title]))
        if any(tuple(map(规范,p))!=full[-len(p):] for p in paths.values()):
            raise 输入错误(f'科目 {code} 在输入中有多个名称：{"、".join(sorted(paths))}。请确认科目对应关系。')
        root_names={科目路径(row.一级编码 or code,row.一级科目)[0] for _,row in rows if 有值(row.一级科目)}
        if len({规范(k) for k in root_names})>1:
            raise 输入错误(f'科目 {code} 在同一账套的一级名称不一致。')
        path=paths[title]
        if root_names and 规范(min(root_names))!=full[0]:
            path=(min(root_names),*path)
        semantic='-'.join(path)
        names[key]=title
        rules[key]=选科目(rows,semantic,previous.get((*key,title)))
    return rules,names


def 辅助规则(books, rules, precision=2, review=False):
    def choose(row):
        if row.往来冲突:
            raise 输入错误(row.往来冲突)
        if row.辅助指定 is not None:
            return row.辅助指定
        rule=行有效规则(row,rules)
        if not rule or not rule[0] or row.行类型=='待核辅助':
            return '','',''
        label=rule[0]
        pair=候选列(row).get(label)
        if not _有效对(pair):
            return '','',''
        token,name=(x if _有效对(x) else '' for x in pair)
        if label=='银行账号' and label in row.原列:
            number=token or name
            bank=row.原列.get('银行',('',''))[1]
            name=bank if bank and 规范(bank).endswith(规范(number)) else ' '.join(filter(None,(bank,number)))
            token=number
        return token,name,''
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
    keep.update(t[-1] for r,t in zip(book.行,trace,strict=True)
                if t[-1] and any(r.原始六列 or ()))
    if not keep or len(keep) == len(data):
        return keep
    scopes = {item[-1]:(item[4],item[5]) for item in trace}
    account_rows = {item[-1]:row for row,item in zip(book.行,trace,strict=True)
                    if row.行类型 == '科目汇总' or (not row.行类型 and row.科目级次 is not None)}
    controls = {scopes[number]:row for number,row in account_rows.items()}
    parents = {key:(key[0],r.直接上级) for key,r in controls.items() if getattr(r,'直接上级','')}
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
        book.源行数 = sum(not getattr(r,'合成',False) for r in book.行)
    for row in book.行:
        expanded.append(row)
        if row.行类型!='科目汇总':
            continue
        key = row.编码[0],row.编码[3]
        token,name,issue = choose(row)
        row.辅助指定 = ('','','')
        if not row.末级 or key in existing or not any(row.原始六列 or row.金额):
            continue
        if issue and not (token or name):
            book.警示.append((row.位置,'未取得辅助对象',issue))
            continue
        if token or name:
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
    catalog={}
    for b in books:
        if b.类别=='余额表':
            for (org,code),r in 建立目录(b.行,getattr(b,'行规则',None)).items():
                catalog[org[0],code]=r.根
    for book in books:
        kind = book.类别
        if kind=='余额表':
            区分科目与辅助(book,rules,choose)
        data = []
        trace = []
        amounts = {}
        group_keys = {}
        balance_layers = defaultdict(list)
        leaf_rows = set()
        for position, row in enumerate(book.行):
            company, code = row.编码[0], row.编码[3]
            account_name = 本户(names,(company,code))
            aux, aux_name, issue = choose(row)
            空分录 = not (aux or aux_name)
            if issue:
                warnings.append((kind,str(row.位置),code,issue))
            if kind == '序时账':
                first_code = catalog.get((company,code),row.一级编码 or (code[:4] if re.fullmatch(r'\d{4,}|\d{4}(?:[.-]\d+)+',code) else ''))
                first_name = 本户(names,(company,first_code)) or row.一级科目 or 本户(roots,(company,first_code))
                data.append((row.日期,row.类型 or None,row.凭证,row.摘要 or None,code,row.名称.get(4) or account_name,*row.金额,
                             aux or None,aux_name or None,first_code or None,first_name or None,row.期间 or None))
                output_row = len(data)+1
            elif row.行类型 == '待核辅助' and book.补充核对 is not None:
                output_row = None
            elif row.行类型:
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
            trace_aux, trace_name = aux,aux_name
            trace_label = 本户(rules,(company,code))[0] if not 空分录 else None
            # 纯明细合成的科目没有单独源行，不能占用第一条明细的来源和核对记录。
            source_line=None if getattr(row,'合成',False) else row.位置.行
            trace.append((row.位置.文件,row.位置.页,source_line,row.行号 or None,company,code,row.原始组合 or row.合计原文 or None,trace_label,
                          trace_aux or None,trace_name,row.维度原文 or (json.dumps(row.占位原值,ensure_ascii=False) if row.占位原值 else None),output_row))
        if kind == '余额表':
            for (_,code),layer in balance_layers.items():
                if len(layer) > 1 and layer[0][1] != 向量合计((amount for _,amount in layer[1:]),4):
                    warnings.append((kind,'辅助覆盖',code,'明细未覆盖控制数，单列差额'))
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
    items.extend(getattr(row,'仅展示',()))
    if getattr(row,'按组展示',False):
        items.sort(key=lambda p:分.维度顺序(p[0]))
    result = defaultdict(list)
    for dim,code,name in items:
        if (code or name or (dim,code,name) in getattr(row,'仅展示',())) and (code,name) not in result[dim]:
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


隐藏页 = {'原始辅助余额','账表说明','账表行标识','行口径'}


def _write_book(path, sheets, precision):
    from decimal import Decimal
    format_code = '#,##0' + ('.'+'0'*precision if precision else '')
    if xlsxwriter is None:
        from openpyxl import Workbook
        from itertools import chain
        book = Workbook()
        for i,(name,columns,rows,num_cols,_) in enumerate(sheets):
            sheet = book.create_sheet() if i else book.active
            sheet.title = name
            if name in 隐藏页:
                sheet.sheet_state = 'hidden'
            if len(columns)>16384 or len(rows)>=1048576:
                raise 输入错误(f'{name} 超出 Excel 行列上限。')
            for n,row in enumerate(chain([columns],rows)):
                for col,value in enumerate(row):
                    if value is None or value=='':
                        continue
                    cell = sheet.cell(n+1,col+1)
                    if isinstance(value,str):
                        if len(value)>32767:
                            raise 输入错误(f'{name} 第{n+1}行的值超出Excel单元格允许长度。')
                        cell.value,cell.data_type = value,'s'
                    elif col in num_cols:
                        if abs(value)>=10**15:
                            raise 输入错误(f'{name} 第{n+1}行金额超过 Excel 可安全回读的精度。')
                        cell.value,cell.number_format = Decimal(value).scaleb(-precision),format_code
                    else:
                        cell.value = value
        book.save(path)
        return
    opts = {'constant_memory':True,'strings_to_formulas':False,'strings_to_urls':False,'strings_to_numbers':False}
    with xlsxwriter.Workbook(path,opts) as book:
        amount_fmt = book.add_format({'num_format':format_code})
        date_fmt = book.add_format({'num_format':'yyyy-mm-dd'})
        for name,columns,rows,num_cols,widths in sheets:
            sheet = book.add_worksheet(name)
            if name in 隐藏页:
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
                        sheet.write_number(r,c,Decimal(value).scaleb(-precision),amount_fmt)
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


def _verify_output(path, kind, expected, precision, source, company, columns, details,说明=None):
    from datetime import datetime
    book = _回读工作簿(path)
    try:
        if 说明 is not None or '账表说明' in book.sheetnames:
            账表说明.核验(book,kind,columns,说明)
            if kind=='余额表':
                for name in ('账表行标识','行口径'):
                    if book[name].sheet_state!='hidden' or sum(1 for _ in book[name].values)!=len(expected)+1:
                        raise 输入错误(f'{name} 行数或隐藏状态错误。')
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
        # 辅助空白既可能是汇总，也可能是所选维度缺值。按原行顺序复核非零行和科目级次。
        entries = None
        if kind=='序时账':
            entries = iter(r for r in source.行 if company is None or r.编码[0]==company)
        accounts = None
        if kind=='余额表' and any(row.行类型=='科目汇总' for row in source.行):
            accounts = iter((r.编码[3],r.科目级次 if r.行类型=='科目汇总' else None,r.金额,r.行类型)
                            for r in source.行 if any(r.金额)
                            and not (source.补充核对 is not None and r.行类型=='待核辅助')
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
            if accounts is not None:
                values = tuple(actual[col] for col in 金额列[kind])
                if any(values):
                    ref = next(accounts,None)
                    if not ref or ref[:3]!=(actual[0],actual[10],values) or (
                            ref[3]=='科目汇总' and any(actual[2:4])):
                        raise 输入错误(f'余额表第{index}行的编码、级次、行类型或金额与原表不符。')
            if tuple(actual) != wanted:
                raise 输入错误(f'{path} 第{index}行回读结果有变化。')
            count += 1
        if entries is not None and next(entries,None) is not None:
            raise 输入错误('序时账未包含全部原始分录。')
        if count != len(expected):
            raise 输入错误(f'{kind} 保存后条数复核失败。')
        if accounts is not None and next(accounts,None) is not None:
            raise 输入错误('余额表有非零原行漏读，停止交付。')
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
        for attempt in range(4):
            try:
                stage.rename(target)
                return target
            except OSError as error:
                if target.exists():
                    index += 1
                    break
                if attempt==3 or getattr(error,'winerror',None) not in (5,32):
                    raise
                # 文件刚关闭时可能被其他程序短暂占用。
                sleep(0.2*(attempt+1))


def 核对发生额(books,取=原始维度):
    """按同一主体和余额取数范围分别核借、贷。核对结果不改变原账。"""
    ledger={b.类别:b for b in books}
    members=defaultdict(lambda:defaultdict(list))
    for b in books:
        for r in b.行:
            members[r.编码[0]][b.类别].append(r)
    details=defaultdict(list)
    if '余额表' in ledger:
        b=ledger['余额表']
        for r in b.原始余额行 or b.行:
            if r.行类型!='科目汇总' and not getattr(r,'配套重复',False):
                details[r.编码[0],r.编码[3]].append(r)

    for company,rows in members.items():
        def result(code='',dim='',name='',left=None,right=None,reason=''):
            a,b=left or (None,None)
            c,d=right or (None,None)
            if not reason:
                reason=('仅序时账' if left is None else '仅余额表' if right is None else
                        '一致' if (a,b)==(c,d) else '金额不符')
            if trial:
                reason='试算，序时账未注明起止，完整性待核。'+reason
            return (company,code,dim,name,a,c,b,d,None if None in (a,c) else a-c,
                    None if None in (b,d) else b-d,span,reason)

        span=''
        trial=False
        if not rows['余额表'] or not rows['序时账']:
            yield result(reason='缺少余额表' if not rows['余额表'] else '缺少序时账')
            continue
        bal,journal=ledger['余额表'],ledger['序时账']
        start,end,adjust,b_adj=账表说明.期间信息(bal,rows['余额表'],set())[1:]
        first,last,j_adjust,j_adj=账表说明.期间信息(journal,rows['序时账'],set())[1:]
        if (bal.年初累计 or bal.已选发生额=='年度累计') and end:
            start=end[:4]+'01'
        span=f'{start}至{end}'
        if any(len({s for s in values if s})>1 for values in
               ([bal.账簿名称,journal.账簿名称,*[r.账簿名称 for group in rows.values() for r in group]],
                [r.币种 for group in rows.values() for r in group])):
            yield result(reason='账簿或币种不同')
            continue
        if not bal.期间 or not start or not end or (journal.期间 and not first<=start<=end<=last):
            yield result(reason='两表覆盖期间不足或未知')
            continue
        # 序时账可包含期后分录和期后调整，仅核本次余额覆盖范围。
        included={p for p in j_adj.split(',') if start<=p<=end}
        trial=not journal.期间
        if adjust=='未知' or (j_adjust=='未知' and not trial) or '年末调整' in j_adj or set(filter(None,b_adj.split(',')))!=included:
            yield result(reason='调整期间不同或未知')
            continue
        balances={r.编码[3]:r for r in rows['余额表'] if r.行类型=='科目汇总'}
        entries=defaultdict(list)
        for j in rows['序时账']:
            p=行会计期间(j).replace('-','')
            if p.endswith('年末调整') or len(p)!=6:
                break
            if start<=p<=end:
                entries[j.编码[3]].append(j)
        else:
            if not entries:
                yield result(reason='本次余额覆盖期间无分录')
            for code in sorted(balances.keys() | entries.keys()):
                control=balances.get(code)
                lines=entries[code]
                if control and not control.末级 and not lines:
                    continue
                ref=control.金额[1:3] if control else None
                posted=向量合计((j.金额 for j in lines),2) if lines else None
                reason='非末级直接记账，不能按汇总比较' if control and not control.末级 else ''
                if ref==(0,0) and posted is None:
                    reason='余额在账，本期无发生'
                yield result(code,left=ref,right=posted,reason=reason)
                if control and not control.末级:
                    continue
                aux=details[company,code]
                if not aux and control and 取(control):
                    aux=[control]
                for dim,obj,a,c,status in 对象发生额(aux,lines,取,ref):
                    yield result(code,dim,obj,a,c,status)
            continue
        yield result(reason='有分录归属期间无法确定')


def 对象发生额(balances,entries,取,ref):
    # 每个维度分别比较。平行明细不能跨维度相加，单笔分录的多对象金额不能由总额猜分。
    def 未标注(dim):
        return dim=='未标明维度' or dim.startswith('未标注辅助')

    def 组合键(r,dims):
        # 只认连续的原位置。单列无类别的编码、名称按第一个位置处理。
        if '未标明维度' in dims:
            if len(dims)!=1:
                return None
            slots=['未标明维度']
        else:
            slots=[f'未标注辅助{i}' for i in range(1,len(dims)+1)]
        if any(d not in dims or len(dims[d])!=1 for d in slots):
            return None
        marks=账表说明.原貌(r).get('占位',{}) if r.占位原值 else {}
        return tuple((dims[d][0],marks.get(d,('',''))) for d in slots)

    def 组合原文(key):
        return ''.join(f'【{code or mc}｜{name or mn}】' if code or mc else f'【{name or mn}】'
                       for (code,name),(mc,mn) in key)

    def collect(rows,detail):
        sums=defaultdict(lambda:defaultdict(lambda:[0,0]))
        ambiguous=set()
        by_group=defaultdict(set)
        for r in rows:
            names={slot:label for label,slot in getattr(r,'位置类别',{}).items()}
            dims=取(r)
            if dims and not names and not r.维度项 and all(map(未标注,dims)):
                key=组合键(r,dims)
                if key and any(any(pair) for pair,_ in key):
                    # 空维度名只在此处作内部分组，避免与原表中同名的实际维度混合。
                    if detail:
                        by_group[''].add(getattr(r,'维度组','组合'))
                    pair=sums[''][key]
                    debit,credit=r.金额[1:3] if detail else r.金额
                    pair[0]+=debit
                    pair[1]+=credit
                    continue
            for dim,values in dims.items():
                dim=names.get(dim,dim)
                if not any(any(pair) for pair in values):
                    continue
                if detail:
                    by_group[dim].add(getattr(r,'维度组','组合'))
                if 未标注(dim):
                    ambiguous.add(dim)
                    continue
                parts=[(c,n,amount) for label,c,n,amount in getattr(r,'配套证据',()) if label==dim]
                if not parts or (len(values)==1 and (dim in r.原列 or dim in r.维度项)):
                    if len(values)!=1:
                        ambiguous.add(dim)
                        continue
                    parts=[(*values[0],r.金额[1:3] if detail else r.金额)]
                for code,name,(debit,credit) in parts:
                    key=('编码',code) if code else ('名称',name)
                    pair=sums[dim][key]
                    pair[0]+=debit
                    pair[1]+=credit
        ambiguous.update(d for d,g in by_group.items() if len(g)>1)
        return sums,ambiguous
    a,uncertain=collect(balances,True)
    b,other=collect(entries,False)
    for dim in sorted(a.keys()|b.keys()|uncertain|other):
        left,right=a[dim],b[dim]
        label=dim or '完整辅助值组合'
        if dim in uncertain|other:
            yield label,'',None,None,'维度或分项归属未确定'
            continue
        keys=left.keys()|right.keys()
        mixed=bool(dim) and len({k[0] for k in keys})>1
        partial=any(向量合计(group.values(),2)!=total for group,total in
                    [(left,ref),(right,向量合计((j.金额 for j in entries),2))] if total is not None)
        for key in sorted(keys):
            status=''
            if key not in right and left[key]==[0,0]:
                status='余额在账，本期无发生'
            elif not left or not right:
                status='仅一表列示此维度' if dim else '仅一表列示无标签组合'
            elif mixed and (key[0]=='名称' or key not in left or key not in right):
                status='编码缺失，无法唯一对照'
            elif partial:
                status='维度部分覆盖，单列核实'
            yield label,key[1] if dim else 组合原文(key),left.get(key),right.get(key),status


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
        company_codes = set()
        batch_id=uuid.uuid4().hex
        currencies=账表说明.本批币种([*books,*supplements.values()])
        choices = 账表说明.分户选择(rules)
        for book in books:
            for row in book.行:
                if not row.名称作标识 and not row.后备标识 and row.编码[0]!='本批账套':
                    company_codes.add(row.编码[0])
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
        per_company=[]
        for kind,data in results.items():
            widths = [14,14,20,48,16,35,17,17,22,37,17,25,22] if kind == '序时账' else [16,43,22,40,18,18,19,19,18,18,23]
            source = next(book for book in books if book.类别==kind)
            flat,labels,details = 汇集原始维度(source,traces[kind],取)
            members = defaultdict(list)
            for r in source.行:
                members[r.编码[0]].append(r)
            groups = {code:[] for code in members}
            order = {code:{} for code in groups}
            for number,row in enumerate(data,2):
                code = belongs[kind][number]
                groups[code].append((*row,*展开维度(flat[number],labels[code])))
                order[code][number] = len(groups[code])+1
            for code,rows in groups.items():
                if getattr(args,'分账簿',False):
                    selected=members[code]
                    actual=rows
                    if source.控制合计 is not None:
                        selected=[r for r in selected if r.行类型=='科目汇总' and r.末级]
                        indices={t[-1] for r,t in zip(source.行,traces[kind])
                                 if r.编码[0]==code and r.行类型=='科目汇总' and r.末级 and t[-1]}
                        actual=[rows[order[code][i]-2] for i in indices]
                    size=len(原金额[kind])
                    before=向量合计((r.金额 for r in selected),size)
                    after=向量合计((tuple(r[i] for i in 金额列[kind]) for r in actual),size)
                    if before!=after:
                        raise 输入错误(f'{code} 分户前后金额不一致。')
                    for field,a,b in zip(原金额[kind],before,after):
                        per_company.append((code,kind+field,a,b,a-b,'本户原数与本户成品'))
                    linked=len(order[code])
                    if kind=='序时账' and linked!=len(selected):
                        raise 输入错误(f'{code} 分户后分录数量不一致。')
                    per_company.append((code,kind+'行数',linked*10**precision,len(rows)*10**precision,0,'来源对应结果与本户成品'))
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
                说明 = 账表说明.生成(source,members[code],columns,company_names.get(code),
                               code if code in company_codes else None,years[kind,code],precision,details[code],choices[code],batch_id,currencies.get(code))
                sheets.append(('账表说明',账表说明.表头,说明,(),[14,24,26,20]))
                if kind=='余额表':
                    origins={order[code][item[-1]]:r for r,item in zip(source.行,traces[kind])
                             if item[-1] in order[code] and r.编码[0]==code}
                    账表说明.追加原貌(说明,origins)
                    成品身份.追加(sheets,origins)
                else:
                    账表说明.追加原貌(说明,dict(enumerate(members[code],2)))
                任务.append((target, sheets))
                verify.append((target,kind,rows,source,code,columns,details[code],说明))
                counts[code][kind] = len(rows)
            # 结果表行号跟着分户文件重新编号，核对表仍指得回原表。
            traces[kind] = [(*item[:-1],order[item[4]][item[-1]]) if item[-1] else item for item in traces[kind]]
        occurrence=list(核对发生额(books,取))
        释放 = getattr(取,'释放',None)
        if 释放 is not None:
            释放()
        if split:
            print(f'按公司拆分为 {len(companies)} 个目录：')
            for code in companies:
                detail = '、'.join(f'{kind} {counts[code][kind]} 行' for kind in 表名 if kind in counts[code])
                print(f'  {folders[code]}：{detail}')
        mains=[b.配套主表 for b in books if b.配套主表]
        sources = [*books,*supplements.values(),*mains]
        overview = []
        audit_checks = list(checks)+per_company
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
            for no,co,code,reason in getattr(b,'类别记录',()):
                取数项('辅助类别',no,f'{co} / {code} / {reason}',b.期间)
            for k,v in b.确认项.items():
                取数项(k,v,'按本批原件确认')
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
            represented = {t[2] for t in trace if t[0]==b.文件 and t[1]==b.页 and t[2] is not None}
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
            ('发生额核对',['主体','科目编码','维度','对象编码或名称','余额表借方','序时账借方',
                '余额表贷方','序时账贷方','借方差额','贷方差额','覆盖期间','核对结论'],
             occurrence,range(4,10),[24,16,24,42,20,20,20,20,20,20,20,36]),
        ]
        native_audit = [item for book in books for item in (book.补充核对 or [])]
        if native_audit:
            sheets.append(('辅助匹配',核对列,native_audit,range(8,12),[38,48,48,18,21,19,34,15,*([19]*4)]))
        if getattr(args,'分账簿',False):
            sheets.append(('分户目录',['公司标识','分户目录','序时账行数','余额表行数','账簿编号','账簿全名','公司名称'],
                          [(c,folders.get(c),counts[c].get('序时账'),counts[c].get('余额表'),args.账簿映射.get(c),c,company_names.get(c)) for c in companies],(),[20,48,18,18,20,48,36]))
        elif split:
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
            for got,want in zip(audit['发生额核对'].iter_rows(min_row=2,values_only=True),occurrence,strict=True):
                if tuple((round(v*10**precision) if 4<=n<10 and v is not None else (v if 4<=n<10 else v or ''))
                         for n,v in enumerate(got))!=want:
                    raise 输入错误('发生额核对结果回读不一致。')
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
        for path,kind,data,source,code,columns,details,说明 in verify:
            _verify_output(path,kind,data,precision,source,code,columns,details,说明)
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
    cells=0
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
                kind = '余额表' if key[1]=='科目余额表' else '序时账'
                for wb in (a,b):
                    if '账表说明' in wb.sheetnames:
                        账表说明.核验(wb,kind,next(wb[kind].values))
                titles = [t for t in b.sheetnames if t!='账表说明' or t in a.sheetnames]
                if a.sheetnames!=titles:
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
                            cells+=1
                            if v!=w or type(v)!=type(w):
                                col = get_column_letter(j)
                                field = headers[j-1] if j<=len(headers) else col
                                by_field[col] += 1
                                记录(tag,title,col+str(count),field,v,w)
                    print(f'{tag} / {title} 含表头 {count} 行，差异 {total-start}，按列 {dict(by_field)}')
    print(f'逐格比较 {cells} 个单元格。')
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
    formats,examples=Counter(),{}
    empty = placeholder = other = 0
    count = Counter()
    samples = defaultdict(dict)
    for number,row in enumerate(rows(min_row=first),first):
        raw = 文本(row[index-1].value) if len(row)>=index else ''
        if not raw:
            empty += 1
            continue
        pos = f'{col}{number}'
        for key in 分.格式证据(raw):
            formats[key]+=1
            examples.setdefault(key,(pos,raw))
        try:
            pairs = 拆维度(raw,pos)
        except 输入错误:
            other += 1
            formats['未识别原值']+=1
            examples.setdefault('未识别原值',(pos,raw))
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
    for key,n in formats.items():
        print(key,n,*examples[key])
    for label,n in count.items():
        print(f'{label} {n} 行',*[f'{pos}={c},{v}' for (c,v),pos in samples[label].items()])


def 查询原件(path, args):
    from 读取账表 import 合计科目
    from 接入专用格式 import 打开源
    from openpyxl.utils.cell import range_boundaries
    query=args.统计列 or args.特殊行
    title,loc,*code = query or args.查原值 or args.查科目 or args.查标签
    try:
        if query:
            pass
        elif code and not args.查标签:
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
            if query or args.查标签:
                print(path.name,name)
            if query:
                return 分.探查(rows,loc,code[0],code[1].split(',') if args.特殊行 else ())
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
    if args.按主体归档:
        return 分.归档(args.按主体归档,args.输出目录,安全名称)
    if args.对比成果:
        return 对比成果(*args.对比成果,args.差异清单)
    if args.输入:
        args.输入 = [唯一输入(p) for p in args.输入]
    if args.对照组合 and not args.查标签:
        raise 输入错误('--对照组合 需要 --查标签 和独立列范围。')
    if args.统计列 or args.特殊行 or args.查原值 or args.查科目 or args.查标签:
        if len(args.输入 or [])!=1 or not 1<=args.条数<=200 or args.起始<1:
            raise 输入错误('请用 --输入 指定一份原件，起始从1开始，条数为1至200。')
        return 查询原件(args.输入[0],args)
    if args.查看判断:
        if not args.判断目录:
            raise 输入错误('须指定判断目录。')
        saved=json.loads((args.判断目录/'已验证方案.json').read_text(encoding='utf-8-sig'))
        for line in saved['判断'][args.起始-1:args.起始-1+args.条数]:
            print(line['公司'],line['科目编码'],line['选择'],line['依据'])
        return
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
    if bool(args.辅助证据)!=bool(args.确认类别 or args.位置定义) or (
            args.辅助证据 and (args.探查辅助 or not args.判断目录)):
        raise 输入错误('辅助证据须配合确认类别或位置定义、判断目录使用，探查与确认分开。')
    paths = [file for _,file,_ in inp]+[args.辅助证据,args.版式方案,args.复用方案,args.科目规则,ROOT/'references'/'科目规则.json']
    fingerprint = 输入指纹(paths) if args.判断目录 else None
    files = [file.name for _,file,_ in inp]
    prior = []
    saved = []
    raw_layout = None
    if args.复用方案:
        raw_layout,templates,prior = 复用版式(args.复用方案,files)
    elif args.版式方案:
        raw_layout = json.loads(args.版式方案.read_text(encoding='utf-8-sig'))
    layouts = 载入版式(args.版式方案,files,raw_layout)
    by_ledger=any(p.get('按账簿') for p in layouts.values())
    if by_ledger and (not all(p.get('按账簿') for p in layouts.values()) or args.公司标识):
        raise 输入错误('分账簿时须逐表确认账簿归属，不可统一指定公司标识。')
    if not args.判断目录 and not by_ledger:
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
            role=分.配套 if plan.get('配套余额') else book.类别
            if role in seen:
                raise 输入错误(f'{seen[role]} 和 {file.name} 都识别为{role}，请确认使用哪份。')
            seen[role] = file.name
            book.行规则=plan.get('行规则',{})
            inputs.append(book)
        except (输入错误, OSError, BadZipFile, InvalidFileException) as exc:
            failures.append(f'{file.name}：{exc}' if file.name not in str(exc) else str(exc))
    if failures:
        raise 输入错误('\n'.join(failures))
    if args.判断目录 and len(inputs)==2 and not by_ledger:
        核实已读公司(inputs,layouts)
    if not by_ledger:
        统一公司(inputs)
    args.账簿映射=分.统一账簿(inputs)
    args.分账簿=by_ledger
    if 分.配套 in seen and ('余额表' not in seen or '核算项目余额表' in seen):
        raise 输入错误('科目辅助余额表须与一份普通余额表配套。')
    if args.复用方案:
        核查复用(inputs,templates)
        saved=next((item['类别确认'] for item in templates if '类别确认' in item),[])
    if args.判断目录:
        templates = 保存版式(inputs,raw_layout)
        写资料(args.判断目录,'账表特征.json',[特征(b) for b in inputs])
    loaded = monotonic()
    if 分.配套 in seen:
        primary=next(b for b in inputs if b.文件==seen['余额表'])
        detail=next(b for b in inputs if b.文件==seen[分.配套])
        if any(b.补充核对 is not None for b in (primary,detail)):
            raise 输入错误('配套余额仅适用两份已确认的通用分列余额原件。')
        核实余额期间(primary)
        核实余额期间(detail)
        分.配套归并(primary,detail)
        inputs=[b for b in inputs if b is not primary]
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
        if book.类别=='余额表' and not native and not book.配套主表:
            识别分户余额(book, args.金额小数位)
        if book.类别 == '余额表' and (native or book.配套主表 or any(r.行类型=='科目汇总' for r in book.行)):
            if not native and not any(r.行类型 for r in book.行):
                graded = {(r.编码[0],r.编码[3]) for r in book.行 if r.科目级次 is not None}
                for row in book.行:
                    key = row.编码[0],row.编码[3]
                    row.行类型 = '辅助明细' if row.科目级次 is None and key in graded else '科目汇总'
            校验科目级次(book)
            originally_leaf = {id(row) for row in book.行 if row.末级}
            建立目录(book.行,book.行规则)
            if native and '末级' in book.字段:
                for row in book.行:
                    if not row.末级 and id(row) in originally_leaf:
                        book.警示.append((row.位置,'末级标识与下级科目冲突','按原级次出表，核对总额只计下级'))
            if not native:
                accounts = [r for r in book.行 if r.行类型=='科目汇总']
                book.控制合计 = 汇总((row for row in accounts if row.末级),4)
        if not native and book.类别 in 表名:
            分.核控制(book)
            核实表尾合计(book,args.金额小数位)
            if book.配套主表:
                primary=book.配套主表
                primary.控制合计=book.控制合计
                parents={(r.编码[0],r.编码[3]) for r in book.行 if r.行类型=='科目汇总' and not r.末级}
                for src in primary.行:
                    src.末级=(src.编码[0],src.编码[3]) not in parents
                分.核控制(primary)
                核实表尾合计(primary,args.金额小数位)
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
    if args.探查辅助:
        groups=辅助类别.探查(books)
        写资料(args.探查辅助.parent,args.探查辅助.name,groups)
        辅助类别.摘要(groups)
        return
    if args.判断目录:
        if args.辅助证据:
            evidence=json.loads(args.辅助证据.read_text(encoding='utf-8-sig'))
            saved=辅助类别.确认(evidence,args.确认类别,args.位置定义)
        if saved:
            saved=辅助类别.执行(books,saved)
            b=next(b for b in books if b.类别=='余额表')
            next(x for x in templates if x['文件']==b.文件)['类别确认']=saved
    归类无类型辅助(books)
    exact,user_rules = 载入规则(args.科目规则)
    roots = 一级科目资料(books)
    主序时账 = next((b for b in books if b.类别 == '序时账'), None)
    if 主序时账 is not None and '核算项目明细表' in supplements:
        标注配套候选(主序时账, supplements['核算项目明细表'])
    rules,names = 账户规则([*books,*supplements.values()],exact,user_rules,roots,None,prior=prior)
    waited = 0
    if args.判断目录 and 输入指纹(paths)!=fingerprint:
        raise 输入错误('输入或规则发生变更，未出表。')
    print(f'按账套和科目统一选择，{sum(bool(r[0]) for r in rules.values())} 项有主辅助。')
    analyzed = monotonic()
    # 应用辅助可能拆行、补零金额待核行或改写行类型，先保存原始维度快照。
    取 = 本批维度(books)
    原始快照 = 辅助复核.保存快照(books,rules,取,维度来源)
    应用辅助(books,supplements,rules,names,args.金额小数位)
    choose = 辅助规则(books,rules,args.金额小数位,args.可复核版)
    prepared = 准备输出(books,rules,names,choose,roots,取)
    辅助复核.核对主辅助(原始快照,prepared[1],rules)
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
            写资料(args.判断目录,'已验证方案.json',已验证方案(templates,names,rules))
    print(f'读取 {loaded-start:.2f} 秒，科目选择 {analyzed-loaded-waited:.2f} 秒，'
          f'等待判断 {waited:.2f} 秒，总计 {monotonic()-start:.2f} 秒。')
    if not args.预检:
        print(f'成果目录：{final}')


if __name__ == '__main__':
    try:
        main()
    except (输入错误, OSError, BadZipFile, InvalidFileException, json.JSONDecodeError) as exc:
        print(f'请确认：{exc}',file=sys.stderr)
        raise SystemExit(2)
