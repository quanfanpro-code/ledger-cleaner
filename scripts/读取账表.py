"""识别 Excel 账表并统一账户组合和分列账表的读取结果。"""
from collections import defaultdict, deque
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import hashlib
import math
import posixpath
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries, column_index_from_string
from openpyxl.utils.datetime import from_excel


class 输入错误(ValueError):
    pass


def 规范(value):
    text = unicodedata.normalize('NFKC', str(value or '')).casefold().replace('帐','账')
    return ''.join(c for c in text if c.isalnum())


def 文本(value):
    return str(value).strip() if value is not None else ''


def 有值(value):
    return 文本(value) not in ('', '0', '-', '--', '—', '缺省', '默认', '#N/A', '#REF!', '#VALUE!')


字段 = {
    '组合': '账户组合|账户组合编码|账户编码组合|会计账户组合|账户编号|账户编码|科目组合|账户组合编号|account combination|code combination|account number',
    '描述': '账户描述|账户说明|账户名称|组合说明|组合描述|账户组合描述|account description|combination description',
    '科目编码': '科目|科目编码|会计科目|会计科目编码|科目编号|科目段编码|natural account',
    '科目级次': '科目级次|科目级别|科目层级|account level',
    '科目名称': '科目段|科目名称|会计科目名称|科目说明|natural account description',
    '一级编码': '一级编码|一级科目编码|一级科目编号',
    '一级科目': '一级科目|一级科目名称|一级科目说明',
    '日期': '有效日期|记账日期|记账时间|凭证日期|会计日期|业务日期|日期|effective date|accounting date|journal date',
    '凭证号': '凭证号|凭证号码|凭证编号|凭证序号|journal number|voucher number',
    '摘要': '行摘要|分录摘要|业务说明|摘要|分录说明|凭证摘要|line description|journal line description',
    '凭证类型': '凭证类型|凭证种类|凭证类别|凭证字|journal category|voucher type',
    '行号': '行号|分录行号|凭证行号|line number',
    '期间': '期间|会计期间|记账期间|会计月份|period|accounting period',
    '年度': '会计年度|财务年度|fiscal year',
    '公司': '公司段|公司名称|记账公司|公司|核算组织|核算组织名称|核算主体|会计主体|账套名称|company description|company name',
    '公司编码': '公司编码|公司编号|公司代码|账套编码|账套编号|核算组织编码|核算组织编号|会计主体编号|会计主体编码|核算主体编码|ledger code|company code',
    '账簿名称': '账簿名称|账簿|账簿名',
    '维度组合': '核算维度|辅助核算组合|辅助维度组合|核算维度组合',
    '辅助维度': '核算维度类型|核算维度类型名称|辅助核算类型|辅助核算类型名称|辅助维度类型',
    '辅助名称': '核算维度名称|辅助核算名称',
    '辅助编码': '核算维度编码|辅助核算编码',
    '部门': '部门段|部门名称|部门|成本中心名称|cost center description|department',
    '部门编码': '部门编码|部门编号|部门代码|成本中心编码|department code|cost center code',
    '子科目': '子科目段|子科目名称|子科目|subaccount description',
    '子科目编码': '子科目编码|子科目编号|subaccount code',
    '产品': '产品段|产品名称|product description',
    '产品编码': '产品编码|产品编号|product code',
    '项目': '项目段|项目名称|project description',
    '项目编码': '项目编码|项目编号|项目代码|project code',
    '往来': '往来段|往来单位|往来对象|往来名称|往来段名称|counterparty description',
    '往来编码': '往来编码|往来编号|往来对象编码|counterparty code',
    '客户': '客户名称|客户|customer name',
    '客户编码': '客户编码|客户编号|customer code',
    '供应商': '供应商名称|供应商|supplier name|vendor name',
    '供应商编码': '供应商编码|供应商编号|supplier code|vendor code',
    '个人': '职员姓名|员工姓名|个人姓名|employee name',
    '个人编码': '职员编号|员工编号|个人编码|employee code',
    '银行': '银行段|银行名称|开户行|开户银行|bank name',
    '银行编码': '银行编码|银行编号|bank code',
    '银行账号': '银行账号|银行账户号码|银行账户号|bank account number',
    '贷款银行': '贷款银行|贷款行|借款银行|贷款机构|lender name',
    '贷款银行编码': '贷款银行编码|贷款行编码|贷款机构编码|lender code',
    '合同编码': '借款合同编号|合同编号|合同编码|contract number|contract code',
    '借方': '本位币借方金额|本位币借方|本期借方|本期借方发生额|本期发生额借方|本年发生额借方|累计发生额借方|累计借方发生额|借方发生额|借方金额|借方|accounted debit|debit',
    '贷方': '本位币贷方金额|本位币贷方|本期贷方|本期贷方发生额|本期发生额贷方|本年发生额贷方|累计发生额贷方|累计贷方发生额|贷方发生额|贷方金额|贷方|accounted credit|credit',
    '期初': '期初|期初余额|期初净额|开始余额|opening balance|beginning balance',
    '期末': '期末|期末余额|期末净额|结束余额|ending balance|closing balance',
    '期初借方': '期初借方|期初余额借方|期初余额借方金额|期初借方余额|opening debit',
    '期初贷方': '期初贷方|期初余额贷方|期初余额贷方金额|期初贷方余额|opening credit',
    '期末借方': '期末借方|期末余额借方|期末余额借方金额|期末借方余额|closing debit',
    '期末贷方': '期末贷方|期末余额贷方|期末余额贷方金额|期末贷方余额|closing credit',
    '方向': '借贷方向|余额方向',
    '期初方向': '期初方向|年初方向|方向',
    '期末方向': '期末方向|方向',
}
字段 = {key: {规范(x) for x in names.split('|')} for key, names in 字段.items()}
累计标签 = ('本年累计','年度累计','年累计','yeartodate','ytd')
for side,en in (('借方','debit'),('贷方','credit')):
    for period in 累计标签[:3]:
        for amount in (side,side+'金额',side+'发生额','发生额'+side):
            字段[side].update((period+amount,amount+period))
    字段[side].update(('ytd'+en,'yeartodate'+en,en+'ytd'))
公共 = {'借方', '贷方'}
分列标识 = {'科目编码', '科目名称'}
名称段位 = {'公司':1, '部门':3, '科目名称':4, '子科目':5, '产品':6, '项目':7, '往来':8, '银行':9}
分列专用字段 = {
    '公司编码','部门编码','子科目编码','产品编码','项目编码','往来编码',
    '客户','客户编码','供应商','供应商编码','个人','个人编码',
    '银行编码','银行账号','贷款银行','贷款银行编码','合同编码',
}
日期级别 = {'有效日期': 3, '会计日期': 2, '记账日期': 2, '凭证日期': 1, '业务日期': -2, '日期': -1}
金额字段 = {'借方', '贷方', '期初', '期末', '期初借方', '期初贷方', '期末借方', '期末贷方'}
单位 = {'元', '本位币', '记账本位币', '人民币', '金额', '人民币元', 'cny', 'rmb', '单位元'}


@dataclass
class 位置:
    文件: str
    页: str
    行: int

    def __str__(self):
        return f'{self.文件} / {self.页} 第{self.行}行'


@dataclass
class 行:
    位置: 位置
    编码: tuple
    名称: dict
    金额: tuple
    日期: object = None
    凭证: str = ''
    摘要: str = ''
    类型: str = ''
    期间: str = ''
    年份: str = ''
    行号: str = ''
    原始组合: str = ''
    分列: bool = False
    贷款行: tuple = ('','')
    合同: str = ''
    往来冲突: str = ''
    银行账号: str = ''
    一级编码: str = ''
    一级科目: str = ''
    辅助指定: tuple | None = None
    行类型: str = ''
    末级: bool = True
    科目级次: int | None = None
    借贷方向: str = ''
    辅助记录: tuple = ()
    辅助分项: tuple = ()
    配套维度: tuple = ()
    币种: str = ''
    来源位置: tuple = ()
    名称作标识: bool = False
    后备标识: bool = False
    维度原文: str = ''
    维度项: dict = field(default_factory=dict)
    原列: dict = field(default_factory=dict)
    确认维度: list | None = None
    实有维度: tuple | None = None
    辅助角色: dict = field(default_factory=dict)
    判断科目: str = ''
    合计原文: str = ''
    账簿名称: str = ''
    期间取自日期: bool = False
    仅展示: tuple = ()
    占位原值: tuple = ()
    原始六列: tuple | None = None

    def 原辅助记录(self):
        dim,code,name = self.辅助记录
        raw_code,raw_name = self.原列.get('辅助记录',('',''))
        return dim or '未标明维度',raw_code or code,raw_name or name


@dataclass
class 表:
    类别: str
    文件: str
    页: str
    表头: int
    字段: dict
    行: list
    合计: list
    期间: str
    警示: list
    识别方式: str
    补充核对: list | None = None
    源行数: int | None = None
    控制合计: tuple | None = None
    集团控制: list = field(default_factory=list)
    表尾控制: tuple | None = None
    标注年度: tuple = ()
    列依据: str = ''
    发生额样本: list = field(default_factory=list)
    发生额分组: dict | None = None
    期初核对: list = field(default_factory=list)
    原始余额行: tuple = ()
    表头指纹: str = ""
    年初累计: bool = False
    账簿名称: str = ''
    已选发生额: str = ''
    分户控制: list = field(default_factory=list)
    编号表: dict = field(default_factory=dict)
    归属: dict = field(default_factory=dict)
    确认项: dict = field(default_factory=dict)
    配套主表: object = None

    def 记录表头(self,grid):
        self.表头指纹 = 表头指纹(grid)
        titles = {m[1].strip() for row in grid for v in row
                  if (m:=re.fullmatch(r'账簿(?:名称|名)?\s*[:：]\s*([^;；\n]+)',文本(v)))}
        if len(titles)==1:
            self.账簿名称 = titles.pop()
        if self.类别!='余额表':
            return
        group = _已选组名(self.字段,self.发生额分组)
        if self.年初累计 or group=='累计':
            self.已选发生额 = '年度累计'
        elif group=='本期':
            self.已选发生额 = '本期发生'
        else:
            labels = [''.join(规范(r[i]) for r in grid[-5:] if i<len(r)) for i in
                      (self.字段['借方'],self.字段['贷方'])]
            if all(re.search('本期|本月|当期|当月',s) for s in labels):
                self.已选发生额 = '本期发生'
            elif all(re.search('本年|年度累计|年累计|全年|年初至今|yeartodate|ytd',s) for s in labels):
                self.已选发生额 = '年度累计'

    def 补公司全称(self,code,name):
        if not name:
            return
        if code:
            for row in self.行:
                if row.名称作标识 and row.编码[0] == name:
                    row.编码 = (code,*row.编码[1:])
                    row.名称作标识 = False
        identities = {r.编码[0] for r in self.行}
        if len(identities)==1 and (not code or code in identities):
            for row in self.行:
                row.名称.setdefault(1,name)


def 工作表部件(path):
    with ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read('xl/workbook.xml'))
        links = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        parts = {el.get('Id'): el.get('Target') for el in links}
    for el in workbook.iter():
        if el.tag.rsplit('}', 1)[-1] == 'sheet':
            key = next((v for k, v in el.attrib.items() if k.endswith('}id')), None)
            target = parts.get(key)
            if target:
                yield el.get('name'), (
                    target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
                )


def 读取布局(path, part):
    # 普通工作表按1MiB块扫描原始字节，无合并、公式、非UTF-8声明、NUL或DTD等标志时直接返回空布局。
    flags = (b'<mergeCell', b':mergeCell', b'<f', b':f', b'\x00', b'<!')
    uncertain = False
    with ZipFile(path) as archive, archive.open(part) as stream:
        tail = b''
        head = True
        while True:
            chunk = stream.read(1024 * 1024)
            if not chunk:
                break
            data = tail + chunk
            if head:
                head = False
                match = re.search(rb'encoding\s*=\s*["\']([^"\']+)["\']', data[:512])
                if match and match.group(1).strip().lower() not in (b'utf-8', b'utf8'):
                    uncertain = True
                    break
            if any(flag in data for flag in flags):
                uncertain = True
                break
            tail = data[-64:]
    if not uncertain:
        return [], set()
    merges, empty_formulas = [], set()
    with ZipFile(path) as archive, archive.open(part) as stream:
        parents = []
        for event, node in ET.iterparse(stream, events=('start', 'end')):
            if event == 'start':
                parents.append(node)
                continue
            tag = node.tag.rsplit('}', 1)[-1]
            if tag == 'mergeCell':
                merges.append(range_boundaries(node.get('ref')))
            if tag == 'c' and any(child.tag.endswith('}f') for child in node):
                raw = next((child.text for child in node if child.tag.endswith('}v')), None)
                if raw is None:
                    empty_formulas.add(node.get('r'))
            # 每行读完就释放，避免大账表占用过多内存。
            if len(parents) > 1 and tag in ('row', 'mergeCell'):
                parents[-2].remove(node)
            parents.pop()
    return merges, empty_formulas


def 展开表头(raw, merges):
    height = len(raw)
    width = max((len(r) for r in raw), default=0)
    grid = [list(r) + [None] * (width - len(r)) for r in raw]
    for left, top, right, bottom in merges:
        if top > height or left > width:
            continue
        value = grid[top-1][left-1]
        for r in range(top-1, min(bottom, height)):
            for col in range(left-1, min(right, width)):
                grid[r][col] = value
    return grid


def 查看结构(path, row_limit, extended=True):
    """列出原始单元格、合并范围及公式位置，供 Agent 建立版式方案。"""
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        parts = dict(工作表部件(path))
        result = []
        for sheet in book.worksheets:
            sheet.reset_dimensions()
            merges, formulas = 读取布局(path, parts[sheet.title])
            data = []
            missing_by_row = defaultdict(list)
            for cell in formulas:
                number = int(re.search(r'\d+$',cell)[0])
                if number <= row_limit:
                    missing_by_row[number].append(cell)
            tail, samples = deque(maxlen=3), {}
            examples,labels = {},defaultdict(dict)
            special = re.compile(r'^[−+-]\s+\d|【[^】]+[:：]|科目合计\s*$')
            for number, row in enumerate(sheet.iter_rows(max_row=None if extended else row_limit,values_only=True), 1):
                cells = {get_column_letter(col):value for col,value in enumerate(row,1) if value is not None}
                if cells:
                    tail.append({'行号':number,'单元格':cells})
                for col,value in cells.items():
                    if not isinstance(value,str) or not value:
                        continue
                    if special.search(value):
                        samples.setdefault((col, value.lstrip()[:1] if '科目合计' not in value else '合计'),
                                           {'位置':f'{col}{number}','原值':value})
                    if value in ('借','贷','借方','贷方','平','CR','DR') or value.endswith('科目合计'):
                        key = (col,'合计' if value.endswith('科目合计') else value)
                        if key not in examples and len(examples)<24:
                            examples[key] = {'行号':number,'单元格':cells}
                    if '：' in value or ':' in value:
                        for label in re.findall(r'(?:^【?|[【;；|｜\n])\s*([^【】;；|｜\r\n:：]{1,24})[:：]',value):
                            if len(labels[col])<64 and not label.strip().isdigit():
                                labels[col][label.strip()] = None
                if number > row_limit:
                    continue
                missing = sorted(missing_by_row.get(number,()))
                if cells or missing:
                    data.append({'行号':number,'单元格':cells,'未计算公式':missing})
            result.append({
                '名称':sheet.title, '可见性':sheet.sheet_state, '样例行':data,
                '方向及合计':list(examples.values()),'标签示例':{k:list(v) for k,v in labels.items()},
                '尾行':list(tail) if extended else [], '格式样例':list(samples.values())[:20],
                '合并区域':[f'{get_column_letter(a)}{b}:{get_column_letter(c)}{d}'
                           for a,b,c,d in merges if b <= row_limit],
            })
        return {'文件':path.name,'工作表':result}
    finally:
        book.close()


def 列候选(kind, grid, extra):
    hits = defaultdict(list)
    for col, levels in enumerate(zip(*grid)):
        names = list(dict.fromkeys(v for v in levels if v))
        names = [val for val in names if val not in 单位 or val in ('本位币', '人民币')]
        if not names:
            continue
        meaningful = [n for n in names if n not in 单位]
        if not meaningful:
            continue
        leaf = meaningful[-1]
        joined = ''.join(meaningful)
        path = ''.join(names)
        if any(term in path for term in ('外币', '原币', '交易币', 'entered', 'foreigncurrency')):
            foreign = True
        else:
            foreign = False
        end = any(x in leaf or x in joined for x in ('期初', '期末', 'opening', 'closing', 'beginning', 'ending'))
        for key, builtins in 字段.items():
            targets = builtins | extra.get(key, set())
            score = 6 if leaf in targets else 0
            if joined in targets and joined != leaf:
                score = max(score, 7)
            if leaf.removesuffix('元') in targets:
                score = max(score, 5)
            if not score:
                continue
            if key in 金额字段:
                if foreign or (key in ('借方', '贷方') and end):
                    continue
                if key in ('期初', '期末') and leaf in 字段['借方'] | 字段['贷方']:
                    continue
                if key in ('借方', '贷方') and kind == '余额表' and '本年' not in path and '累计' not in path and '本月' in path:
                    continue
                if '本位币' in path or 'accounted' in path:
                    score += 4
                elif '人民币' in path:
                    score += 2
                if kind == '余额表' and key in ('借方','贷方') and any(n in path for n in 累计标签):
                    score += 12
                elif kind == '余额表' and any(n in path for n in ('本期', '本年', '累计')):
                    score += 1
            if key == '日期':
                score += 日期级别.get(leaf, 0)
            hits[key].append((score, col))
    return hits


def 必需字段(kind, fields):
    identity = {'组合'} if '组合' in fields else 分列标识
    required = 公共 | identity
    if kind == '序时账':
        return required | ({'月','日','凭证号'} if '日' in fields else {'日期','凭证号'})
    for base in ('期初', '期末'):
        paired = {base+'借方', base+'贷方'}
        required |= paired if base not in fields and paired <= fields else {base}
    return required


def 币种表头(grid, end, col):
    for row in reversed(grid[max(0,end-5):end]):
        label = 规范(row[col]) if col < len(row) else ''
        if '本位币' in label or label in ('本币','本币金额') or 'accounted' in label:
            return '本位币'
        if any(term in label for term in ('原币','外币','交易币','entered','foreigncurrency')):
            return '原币'
    return ''


def 跨年期间(text):
    """起止跨两个年度才算跨年；只有年度范围、没有月份的标题也按跨年处理。"""
    text = str(text or '')
    years = set(re.findall(r'(?:19|20)\d{2}', text))
    if len(years) < 2:
        return False
    return bool(re.search(
        r'(?:19|20)\d{2}(?:\s*[-/年]\s*\d{1,2}\s*月?)?\s*(?:年度?)?\s*(?:至|到|[-—–~～])\s*(?:19|20)\d{2}',
        text))


def _最佳列(choices, position, side, group):
    if not choices:
        return None
    best = max(score for score,_ in choices)
    cols = [col for score,col in choices if score == best]
    if len(cols) != 1:
        raise 输入错误(f'{position} 的{group}{side}有多个候选列，请核实列位置。')
    return cols[0]


def _可核实数值(row, key, columns, precision, 可空):
    if key not in columns or columns[key] >= len(row):
        return None if not 可空 else 0
    raw = row[columns[key]]
    if raw is None or (isinstance(raw,str) and not raw.strip()):
        return None if not 可空 else 0
    try:
        return 金额(raw, 位置('','',0), columns[key], precision)
    except 输入错误:
        return None


def _余额值(row, key, columns, precision):
    if key in columns:
        return _可核实数值(row, key, columns, precision, False)
    if {key+'借方',key+'贷方'} <= columns.keys():
        values = []
        for side in ('借方','贷方'):
            col = columns[key+side]
            raw = row[col] if col < len(row) else None
            if raw is None or (isinstance(raw,str) and not raw.strip()):
                values.append(0)
                continue
            try:
                values.append(金额(raw, 位置('','',0), col, precision))
            except 输入错误:
                return None
        return values[0] - values[1]
    return None


def _余额对平(期初, 借方, 贷方, 期末, 方向, 期初分列=False, 期末分列=False):
    贷 = 规范(方向) in ('贷','贷方','c','cr','credit')
    # 分列余额已是借减贷的净额，方向只对单一有符号列翻转，两栏各自按实际列判断。
    左 = 期初 if (期初分列 or not 贷) else -期初
    右 = 期末 if (期末分列 or not 贷) else -期末
    return 左 + 借方 - 贷方 == 右


def _核实证据(grid, columns, position):
    """按表头区分本期与本年累计两组借贷列。"""
    header = [[规范(v) for v in row] for row in grid[-4:]]
    annual_cols = {col for col,labels in enumerate(zip(*header))
                   if any(term in label for label in labels for term in 累计标签)
                   and 币种表头(header,len(header),col) != '原币'}
    if not annual_cols:
        return None
    candidates = 列候选('余额表',header,{})
    累计, 本期 = {}, {}
    for side in ('借方','贷方'):
        annual = [(score,col) for score,col in candidates.get(side,()) if col in annual_cols]
        累计[side] = _最佳列(annual, position, side, '本年累计')
        current = [(score,col) for score,col in candidates.get(side,()) if col not in annual_cols]
        if columns[side] not in annual_cols:
            本期[side] = columns[side]
        else:
            本期[side] = _最佳列(current, position, side, '本期')
    return 累计, 本期


def 核实累计列(grid, columns, position, period='', data=None, precision=2, groups=None):
    """发生额列组有冲突时按余额关系取证；单年沿用既有本年累计优先。"""
    header = [[规范(v) for v in row] for row in grid[-4:]]
    annual_cols = {col for col,labels in enumerate(zip(*header))
                   if any(term in label for label in labels for term in 累计标签)
                   and 币种表头(header,len(header),col) != '原币'}
    if groups is None:
        groups = _核实证据(grid, columns, position)
    if groups is None:
        groups = ({}, {})
    if isinstance(groups, dict):
        累计 = groups.get('累计') or {}
        本期 = groups.get('本期') or {}
    else:
        累计, 本期 = groups
    if not 累计 or any(累计.get(side) is None for side in ('借方','贷方')):
        if annual_cols and (累计.get('借方') is not None or 累计.get('贷方') is not None):
            raise 输入错误(f'{position} 的本年累计只识别到借贷一侧，无法确认采用哪组口径，请核实列位置。')
        if annual_cols and any('发生额' in row[col] or '金额' in row[col] for row in header for col in annual_cols):
            raise 输入错误(f'{position} 有本年累计金额，但无法区分借贷两列，请核实列位置。')
        return ''
    if not 跨年期间(period):
        columns.update(累计)
        return f'单年沿用本年累计列（{_列说明(累计)}）'
    if not 本期 or any(本期.get(side) is None for side in ('借方','贷方')):
        raise 输入错误(f'{position} 跨年只识别到本年累计发生额，无法核实是否覆盖全期，请补充本期借贷列或核对报表期间。')
    if data is None:
        raise 输入错误(f'{position} 跨年有本期和本年累计两组发生额，缺少可核实的期初、期末金额，请核对原表。')
    id_key = '科目编码' if '科目编码' in columns else ('组合' if '组合' in columns else None)
    id_col = columns.get(id_key)
    dir_col = columns.get('方向')
    total = r'(?:总计|合计|小计|累计|本页合计|本期合计|本年合计|grand total|total)\s*[:：]?'
    all_rows = list(data)
    aux_cols = [columns[key] for key in ('辅助名称','辅助编码') if key in columns]
    rows = [row for row in all_rows
            if not any(col < len(row) and 有值(row[col]) for col in aux_cols)] if aux_cols else all_rows
    level_col = next((columns[key] for key in ('科目级次','级次') if key in columns), None)
    if level_col is not None:
        graded = [row for row in rows if level_col < len(row) and 有值(row[level_col])]
        if graded:
            rows = graded
    有效 = 本期平 = 累计平 = 0
    期初分列 = {'期初借方','期初贷方'} <= columns.keys()
    期末分列 = {'期末借方','期末贷方'} <= columns.keys()
    for row in rows:
        ident = row[id_col] if id_col is not None and id_col < len(row) else None
        if id_key and (not 有值(ident) or 规范(ident) in 字段[id_key] or re.fullmatch(total,文本(ident),re.I)):
            continue
        期初 = _余额值(row,'期初',columns,precision)
        期末 = _余额值(row,'期末',columns,precision)
        a借 = _可核实数值(row,'借方',本期,precision,True)
        a贷 = _可核实数值(row,'贷方',本期,precision,True)
        b借 = _可核实数值(row,'借方',累计,precision,True)
        b贷 = _可核实数值(row,'贷方',累计,precision,True)
        if 期初 is None or 期末 is None or None in (a借,a贷,b借,b贷):
            continue
        if not any(有值(row[col]) for col in (columns.get('期初'),columns.get('期末'),本期.get('借方'),
                                             本期.get('贷方'),累计.get('借方'),累计.get('贷方'))
                   if col is not None and col < len(row)):
            continue
        方向 = row[dir_col] if dir_col is not None and dir_col < len(row) else ''
        有效 += 1
        本期平 += _余额对平(期初,a借,a贷,期末,方向,期初分列,期末分列)
        累计平 += _余额对平(期初,b借,b贷,期末,方向,期初分列,期末分列)
    不同 = 0
    for row in all_rows:
        ident = row[id_col] if id_col is not None and id_col < len(row) else None
        if id_key and (not 有值(ident) or 规范(ident) in 字段[id_key] or re.fullmatch(total,文本(ident),re.I)):
            continue
        a借 = _可核实数值(row,'借方',本期,precision,True)
        a贷 = _可核实数值(row,'贷方',本期,precision,True)
        b借 = _可核实数值(row,'借方',累计,precision,True)
        b贷 = _可核实数值(row,'贷方',累计,precision,True)
        if None in (a借,a贷,b借,b贷):
            continue
        不同 += (a借,a贷) != (b借,b贷)
    if not 有效:
        raise 输入错误(f'{position} 跨年有本期和本年累计两组发生额，但期初、期末与借贷金额不足以核实，请核对原表。')
    a平 = 本期平 == 有效
    b平 = 累计平 == 有效
    if a平 and b平:
        if 不同:
            raise 输入错误(f'{position} 的本期与本年累计借贷均与期初加借减贷等于期末相符，但借贷总额不同，请在原表核实应采用的发生额列。')
        columns.update(累计)
        return f'跨年两组均与期初加借减贷等于期末相符且金额相同，沿用本年累计列（{_列说明(累计)}）'
    elif a平:
        columns.update(本期)
        return f'跨年按全部可核实行期初加借减贷等于期末取本期列（{_列说明(本期)}）'
    elif b平:
        columns.update(累计)
        return f'跨年按全部可核实行期初加借减贷等于期末取本年累计列（{_列说明(累计)}）'
    else:
        raise 输入错误(f'{position} 的本期与本年累计均无法用期初加借减贷等于期末核实，请在原表核对发生额列组。')


def _列说明(columns):
    return '、'.join(f'{side}{get_column_letter(columns[side]+1)}'
                    for side in ('借方','贷方') if columns.get(side) is not None)


def 表头指纹(grid):
    return hashlib.sha256(repr(grid).encode('utf-8')).hexdigest()


def 年度优先(grid, columns, period, position):
    """同年度、同币种且表头明确时，按年度模板成对选列。"""
    if 期间跨年(period) or 跨年期间(' '.join(文本(x) for row in grid for x in row)) or not {'借方','贷方'} <= columns.keys():
        return '',False
    end = len(grid)
    labels = []
    for col in range(max(map(len,grid))):
        parts = [规范(row[col]) for row in grid[-5:] if col<len(row) and 有值(row[col])]
        labels.append(''.join(dict.fromkeys(parts[-3:])))
    annual = defaultdict(list)
    opening = defaultdict(list)
    chosen_currency = {币种表头(grid,end,columns[k]) for k in ('借方','贷方')}
    if len(chosen_currency)!=1:
        raise 输入错误(f'{position} 已选借贷列币种不一致。')
    currency = next(iter(chosen_currency))
    currencies = set()
    for k in 金额字段 & columns.keys():
        col = columns[k]
        if any(规范(row[col]) in ('数量','单价','借方数量','贷方数量') for row in grid[-2:] if col<len(row)):
            raise 输入错误(f'{position} 的{k}选到了数量或单价列 {get_column_letter(col+1)}。')
        currencies.add(币种表头(grid,end,col))
    if len(currencies-{''})>1:
        raise 输入错误(f'{position} 余额与发生额的币种不一致。')
    for col,label in enumerate(labels):
        if 币种表头(grid,end,col)!=currency:
            continue
        if re.search('上年|去年|以前年度|同期|预算|计划|数量|单价|同比|调整前',label):
            continue
        side = [key for key,pat in [('借方','借方|借额|借$|debit'),('贷方','贷方|贷额|贷$|credit')] if re.search(pat,label)]
        if re.search('年初余额|年初数|年初借|年初贷|年初金额|年初结余|年初净额|年初$|年初方向|年初借贷|年度初余额|期初年初|openingbalanceofyear',label):
            if '方向' not in label:
                opening['期初'+side[0] if len(side)==1 else '期初'].append(col)
        elif re.search('本年(?:度)?(?:累计|发生|借|贷)|全年(?:度)?(?:累计|发生)|年度(?:累计|发生)|年累计|年内(?:累计|发生)|年初至今|yeartodate|ytd',label) and len(side)==1:
            annual[side[0]].append(col)
    changes = {}
    for candidates,keys in ((annual,('借方','贷方')),
                            (opening,('期初',) if '期初' in columns else ('期初借方','期初贷方'))):
        if not candidates or not all(k in columns for k in keys):
            continue
        if not any(k in candidates for k in keys):
            raise 输入错误(f'{position} 年初余额列形态与方案不一致，请按年初列重新确认。')
        for k in keys:
            options = candidates.get(k,[])
            if columns[k] in options:
                continue
            if len(options)!=1:
                raise 输入错误(f'{position} 年度优先取数时「{k}」不能唯一确定，请确认完整年度列。')
            changes[k] = options[0]
    complete = bool(annual and opening)
    if '期初' in changes and '期初方向' in columns:
        raise 输入错误(f'{position} 改取年初金额时须一并确认对应的年初方向。')
    if not changes:
        return ('年初余额和本年累计，'+_列说明(columns) if complete else ''),complete
    updated = columns | changes
    if len(set(updated.values()))!=len(updated):
        raise 输入错误(f'{position} 年度选列与已确认字段重叠。')
    detail = '、'.join(f'{k}由{get_column_letter(columns[k]+1)}改取{get_column_letter(c+1)}' for k,c in changes.items())
    columns.update(changes)
    return '年度优先，'+detail,complete


def 期间跨年(period):
    text = str(period or '')
    match = re.fullmatch(r'((?:19|20)\d{2})-[^~]+~((?:19|20)\d{2})-[^~]+', text)
    if match:
        return match[1] != match[2]
    return 跨年期间(text)


def _金额文本(value, precision):
    number = Decimal(value) / (Decimal(10) ** precision)
    return f'{number:.{precision}f}'


def _已选组名(columns, groups):
    if not groups:
        return '已选'
    selected = (columns.get('借方'), columns.get('贷方'))
    for label, pair in groups.items():
        if (pair.get('借方'), pair.get('贷方')) == selected:
            return label
    return '已选'


def 核对跨年发生额(样本, groups, columns, position, precision):
    """核对模型已指出的列，只返回核对依据，原列和原金额只读。"""
    basis = f'按已确认的{_列说明(columns)}读取，未改选其他列'
    if not 样本:
        return basis

    selected = _已选组名(columns, groups)
    pairs = groups or {'已选': columns}
    mismatches = {}
    for label in pairs:
        bad = []
        for item in 样本:
            debit, credit = item['组'][label]
            if item['期初'] + debit - credit != item['期末']:
                bad.append(item)
        mismatches[label] = bad

    def 明细(item, label):
        debit, credit = item['组'][label]
        return (f'{item["位置"]} 科目 {item["科目"]} 期初{_金额文本(item["期初"], precision)}、'
                f'{label}借方{_金额文本(debit, precision)}、贷方{_金额文本(credit, precision)}、'
                f'期末{_金额文本(item["期末"], precision)}。')

    if mismatches[selected]:
        lines = [f'{position} 已选发生额列对不上期初加借方减贷方等于期末。'
                 '请模型核查原表并确认列后重跑。脚本没有改用其他列。']
        for label, bad in mismatches.items():
            lines.append(f'{label}{_列说明(pairs[label])}：{len(样本) - len(bad)} 行对得上，{len(bad)} 行对不上。')
            lines.extend(明细(item, label) for item in bad[:5])
        raise 输入错误('\n'.join(lines))

    for label, bad in mismatches.items():
        if label == selected or bad:
            continue
        example = next((item for item in 样本 if item['组'][label] != item['组'][selected]), None)
        if example:
            raise 输入错误(
                f'{position} 已选{selected}{_列说明(pairs[selected])}和{label}{_列说明(pairs[label])}'
                '都能对回期末，但借贷发生额不同。请模型核实报表口径并只传入确认的一组。'
                '\n' + 明细(example, selected) + '\n' + 明细(example, label))
    return basis


def 待查公式列(columns, groups):
    watched = {col: key for key, col in columns.items()}
    for label, pair in (groups or {}).items():
        for side, col in pair.items():
            watched.setdefault(col, f'{label}{side}')
    return watched


def 记录发生额(样本, row, code, amounts, values, groups, position, precision):
    bundled = {}
    if groups:
        for label, pair in groups.items():
            bundled[label] = tuple(
                金额(values[pair[side]] if pair[side] < len(values) else None, position, pair[side], precision)
                for side in ('借方', '贷方'))
    else:
        bundled['已选'] = (amounts[1], amounts[2])
    样本.append({'行': row, '位置': row.位置, '科目': code, '期初': amounts[0], '期末': amounts[3], '组': bundled})


def 判别期初形态(rows, samples, 发生额, period='', precision=2, 年初累计=False):
    grouped = defaultdict(list)
    for row in rows:
        row_period = 行会计期间(row)
        if row_period and '-' not in row_period and period and row_period in str(period):
            effective = period
        else:
            effective = row_period or period or '未注明'
        grouped[(row.编码[0], effective)].append(row)
    by_id = {id(item['行']): item for item in samples}
    results = []
    for (company, effective), members in grouped.items():
        if 年初累计:
            符合数 = sum(r.金额[0]+r.金额[1]-r.金额[2]==r.金额[3] for r in members)
            evidence = '；'.join(str(r.位置) for r in members[:3])
            results.append((company,effective,'年初余额与本年累计',len(members),符合数,None,0,evidence))
            continue
        paired = [(row, by_id.get(id(row))) for row in members]
        if 发生额:
            valid = [item for row, item in paired
                     if item is not None and {'本期', '累计'} <= item['组'].keys()]
        else:
            valid = []
        valid_ids = {id(item) for item in valid}
        unverified_rows = [row for row, item in paired
                           if item is None or id(item) not in valid_ids]
        total = len(members)
        unverified = total - len(valid)
        ok_annual = sum(
            item['期初'] + item['组']['累计'][0] - item['组']['累计'][1] == item['期末']
            for item in valid)
        ok_current = sum(
            item['期初'] + item['组']['本期'][0] - item['组']['本期'][1] == item['期末']
            for item in valid)

        if not 发生额:
            shape = '证据不足：缺少本期和本年累计两组发生额'
        elif not valid:
            shape = '证据不足：无可核实行'
        elif unverified:
            shape = '证据不足：存在未核实行'
        elif ok_annual == len(valid):
            shape = ('年初表（两式均成立，优先按年初表处理）'
                     if ok_current == len(valid) else '年初表（累计式成立）')
        elif ok_current == len(valid):
            shape = '截止月当月表（仅本期式成立，不能直接当年初）'
        else:
            shape = '两组金额均不足以确认期初口径'

        def show_row(row):
            return str(row.位置)

        def show_sample(item):
            opening = _金额文本(item['期初'], precision)
            closing = _金额文本(item['期末'], precision)
            return f'{item["位置"]}（期初{opening}，期末{closing}）'

        if unverified_rows:
            evidence_items = [show_row(row) for row in unverified_rows]
        elif shape == '两组金额均不足以确认期初口径':
            failed = [item for item in valid
                      if item['期初'] + item['组']['累计'][0] - item['组']['累计'][1] != item['期末']
                      or item['期初'] + item['组']['本期'][0] - item['组']['本期'][1] != item['期末']]
            evidence_items = [show_sample(item) for item in failed]
        else:
            evidence_items = [show_sample(item) for item in valid]
        evidence = '；'.join(evidence_items[:3])
        if len(evidence_items) > 3:
            evidence += f'；共{len(evidence_items)}条证据'
        results.append((company, effective, shape, total,
                        ok_annual, ok_current, unverified, evidence))
    return results


def 匹配表头(kind, grid, extra, limits):
    best = None
    identity_aliases = 字段['组合'] | 字段['科目编码'] | extra.get('组合',set()) | extra.get('科目编码',set())
    for end in range(1, min(len(grid), limits) + 1):
        if not any(v in identity_aliases or v in 字段['借方'] | 字段['贷方'] for v in grid[end-1]):
            continue
        for start in range(max(0, end-4), end):
            block = grid[start:end]
            if not any(v in identity_aliases for row in block for v in row):
                continue
            matches = 列候选(kind, block, extra)
            for field in 金额字段 & matches.keys():
                matches[field] = [(score + (4 if 币种表头(grid,end,col)=='本位币' else 0),col)
                                  for score,col in matches[field] if 币种表头(grid,end,col)!='原币']
            matches = {field:choices for field,choices in matches.items() if choices}
            required = 必需字段(kind, matches.keys())
            if not required <= matches.keys():
                continue
            selected = {}
            for field, choices in matches.items():
                high = max(score for score, _ in choices)
                selected[field] = (high, [col for score, col in choices if score == high])
            relevant = (set(字段) - {'期初','期末','期初借方','期初贷方','期末借方','期末贷方'}) if kind == '序时账' else (
                set(字段) - {'日期','凭证号','期间','行号','摘要','凭证类型'}
            )
            score = (sum(selected[key][0] for key in required), len(relevant & selected.keys()), -end, start)
            if best is None or score > best[0]:
                best = (score, end, selected, required)
    return best


def 按方案定位(path, book, parts, kind, forced, layout):
    selected_kind, title, end = (layout[key] for key in ('类型','工作表','表头末行'))
    if (kind and kind != selected_kind) or (forced and forced != title):
        raise 输入错误(f'{path.name} 的版式方案和指定的表类型或工作表冲突。')
    if title not in parts or title not in {sheet.title for sheet in book.worksheets}:
        raise 输入错误(f'{path.name} 的版式方案指定了找不到的工作表：{title}。')
    sheet = book[title]
    sheet.reset_dimensions()
    columns = layout['列']
    required = 必需字段(selected_kind, columns.keys())
    if not required <= columns.keys():
        raise 输入错误(f'{path.name} 的版式方案缺少字段：{"、".join(sorted(required-columns.keys()))}。')
    raw = list(sheet.iter_rows(max_row=end, values_only=True))
    if end > len(raw) or not any(v is not None for v in raw[end-1]):
        raise 输入错误(f'{path.name} / {title} 的表头末行 {end} 超出有效范围或为空。')
    width = max(map(len, raw))
    if any(col >= width for col in columns.values()):
        raise 输入错误(f'{path.name} / {title} 的版式方案选了超出表头范围的列。')
    merges, formulas = 读取布局(path, parts[title])
    last = list(raw[-1]) + [None]*(width-len(raw[-1]))
    for key in 金额字段 & columns.keys():
        col = columns[key]
        value = last[col]
        if isinstance(value,(int,float)) and not isinstance(value,bool):
            cell = f'{get_column_letter(col+1)}{end}'
            raise 输入错误(f'{path.name} / {title} 第{end}行{cell}已是金额数据，请改表头末行。')
    if {'组合','科目编码'} <= columns.keys():
        sample = next(sheet.iter_rows(min_row=end+1, max_row=end+20, values_only=True), None)
        def shown(key):
            col = columns[key]
            if not sample or col >= len(sample) or sample[col] is None:
                return ''
            return sample[col]
        raise 输入错误(
            f'{path.name} / {title} 同时确认了拼接列和独立科目列，没有改选。'
            f'拼接列原值「{shown("组合")}」，科目编码原值「{shown("科目编码")}」。请只保留一套。')
    matches = {key:(1,[index]) for key,index in columns.items()}
    return selected_kind, sheet, (None,end,matches,required), merges, formulas, raw


def 定位表(path, book, kind, forced, limit, extra, layout):
    if not layout:
        raise 输入错误(f'{path.name} 尚未确认工作表、表头行和列。脚本不会自行选择列。')
    return 按方案定位(path, book, dict(工作表部件(path)), kind, forced, layout)


组合格式 = re.compile(r'[0-9A-Za-z_/-]+(?:[.．][0-9A-Za-z_/-]+){9}\Z')


def 解析描述(description, parts, explicit):
    body = 文本(description)
    if not body:
        return {}
    pieces = re.split(r'(?<!\\)[.．]', body)
    names = {}
    active = [i for i,c in enumerate(parts) if i in (0, 2, 3, 4, 6) or c != '0']
    if len(pieces) == len(active) and len(active) < 10:
        for j, i in enumerate(active):
            end = active[j+1] if j+1 < len(active) else 10
            count = end-i-1
            suffix = '-' * count
            if count and not pieces[j].endswith(suffix):
                break
            value = pieces[j][:-count] if count else pieces[j]
            if parts[i] == '0' and 有值(value):
                break
            names[i+1] = value.strip().replace('\\.', '.')
        else:
            return names
    if len(pieces) > 10:
        # 旧导出在合同利率中也使用普通点号，只有这能还原整十段时才采用。
        decimal_safe = re.split(r'(?<!\\)(?<!\d)[.．]|(?<!\\)[.．](?!\d)', body)
        if len(decimal_safe) == 10 and all(
            有值(value) == (parts[i] != '0') for i,value in enumerate(decimal_safe) if i != 2
        ):
            pieces = decimal_safe
    if len(pieces) == 10:
        return {i+1: p.strip().replace('\\.', '.') for i,p in enumerate(pieces)}
    if not 10 < len(pieces) <= 35:
        return {}
    # 全点号描述可能把利率、小数或公司名称中的点写成普通点号。只采用能唯一分段的结果。
    results = []

    def search(seg, offset, record):
        if len(results) > 1:
            return
        if seg == 10:
            if offset == len(pieces):
                results.append(record)
            return
        end = len(pieces) - (9-seg)
        for stop in range(offset+1, end+1):
            name = '.'.join(pieces[offset:stop]).strip().replace('\\.', '.')
            if (parts[seg] == '0') != (not 有值(name)) and seg != 2:
                continue
            anchor = explicit.get(seg+1)
            if 有值(anchor) and 规范(name) != 规范(anchor):
                continue
            search(seg+1, stop, {**record, seg+1: name})

    search(0, 0, {})
    return results[0] if len(results) == 1 else {}


def 金额(value, position, column, precision):
    label = f'{position} {get_column_letter(column+1)}{position.行}'
    if value is None or (isinstance(value, str) and not value.strip()):
        return 0
    raw = unicodedata.normalize('NFKC', str(value)).strip().replace('−', '-')
    raw = re.sub(r'^([+-])\s+(?=\d)',r'\1',raw)
    if raw.startswith('(') and raw.endswith(')'):
        raw = '-' + raw[1:-1].strip()
    if raw in ('-', '—', '–'):
        return 0
    if ',' in raw:
        if not re.fullmatch(r'[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?', raw):
            raise 输入错误(f'{label} 金额分组格式无法确认：{value}')
        raw = raw.replace(',', '')
    try:
        result = Decimal(raw)
        scaled = result.scaleb(precision)
        integer = scaled.to_integral_value()
    except InvalidOperation as exc:
        raise 输入错误(f'{label} 无法读取金额：{value}') from exc
    if not result.is_finite():
        raise 输入错误(f'{label} 无法读取金额：{value}')
    tolerance = Decimal(0)
    if isinstance(value, float):
        tolerance = Decimal(str(math.ulp(value) * 2)).scaleb(precision)
    if abs(scaled - integer) > tolerance:
        raise 输入错误(f'{label} 有超过{precision}位的有效小数，请确认金额精度：{value}')
    if abs(integer) >= 10**15:
        raise 输入错误(f'{label} 金额超出本次Excel精度范围。')
    return int(integer)


def 金额文字(amounts, precision):
    """把内部按精度放大的四项余额还原为原元金额，并区分期初、借、贷、期末。"""
    unit = 10 ** precision
    labels = ('期初', '借', '贷', '期末')
    return '、'.join(f'{label}{value/unit:.{precision}f}'
                    for label, value in zip(labels, amounts))


def 净额毛额差额说明(原金额, 核对金额, precision):
    difference = tuple(a - b for a, b in zip(原金额, 核对金额, strict=True))
    return ('期初/期末按借减贷净额、借贷发生额按毛额；'
            f'原行减核对合计差额：{金额文字(difference, precision)}')


def 日期(value, epoch, loc):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = 文本(value)
    if isinstance(value, (int, float)) and 0 < value < 100000:
        interpreted = from_excel(value, epoch)
        if isinstance(interpreted, datetime):
            return interpreted.date()
    raw = re.sub(r'[年月./]', '-', raw).replace('日', '')
    try:
        if re.fullmatch(r'\d{8}', raw):
            return datetime.strptime(raw, '%Y%m%d').date()
        if re.fullmatch(r'\d{4}-\d{1,2}-\d{1,2}(?:[ T].*)?', raw):
            return date(*map(int, re.split(r'[- T]', raw, maxsplit=3)[:3]))
    except (ValueError, OverflowError):
        pass
    raise 输入错误(f'{loc} 日期无法识别：{value}')


def 标识(cell, loc):
    value = cell.value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if int(value) != value or abs(value) >= 10**15:
            raise 输入错误(f'{loc} 编号不是可精确读取的整数，请从源系统以文本导出。')
        fmt = cell.number_format or ''
        return str(int(value)).zfill(len(fmt)) if re.fullmatch(r'0{2,}', fmt) else str(int(value))
    return 文本(value)


def 解析科目级次(value, loc):
    if not 文本(value):
        return None
    match = re.fullmatch(r'(?:第)?([0-9]+)(?:级)?',unicodedata.normalize('NFKC',文本(value)))
    if not match or len(match[1]) > 6:
        raise 输入错误(f'{loc} 科目级次「{文本(value)}」无法识别，请核对原表。')
    return int(match[1])


def 分列往来(title, val, identifier, position):
    direct = (identifier('往来编码'),文本(val('往来')))
    groups = (('个人',('职工','职员','员工','个人')),
              ('供应商',('供应商','应付账款','应付票据','预付')),
              ('客户',('客户','应收账款','应收票据','预收','合同负债','合同资产')))
    from 辅助选择 import 明确往来
    matches = ['个人' if role=='人员' else role for role in 明确往来(title)]
    if not matches:
        from 辅助选择 import 科目路径
        root = 科目路径('',title)[0]
        matches = [role for role,words in groups if root.startswith(words)]
    evidence = {key:(identifier(key+'编码'),文本(val(key))) for key,_ in groups}
    if any(有值(v) for v in direct):
        if len(matches) == 1:
            other = evidence[matches[0]]
            if any(有值(a) and 有值(b) and 规范(a) != 规范(b) for a,b in zip(direct,other)):
                return '', '', f'{position} 的通用往来与「{matches[0]}」列冲突。请确认本次采用的列。'
            token,name = (a if 有值(a) else b for a,b in zip(direct,other))
            return token,name,''
        return direct[0],direct[1],''
    if len(matches) == 1:
        token,name = evidence[matches[0]]
        return token,name,''
    choices = {pair for pair in evidence.values() if any(有值(v) for v in pair)}
    if len(choices) > 1:
        # 不同角色留在原列，交给本行候选判断。
        return '', '', ''
    token,name = next(iter(choices), ('',''))
    return token,name,''


def 表头单位(raw):
    """只采纳标题中有明确标签的公司标识。"""
    codes, names = set(), set()
    for cell in (v for row in raw for v in row if isinstance(v,str)):
        code = re.fullmatch(r'\s*(?:公司|账套)(?:编码|编号|代码)\s*[:：]\s*([A-Za-z0-9_-]+)\s*',cell)
        name = re.fullmatch(r'\s*(?:编制单位|公司名称|核算主体)\s*[:：]\s*([^\n:：]+)\s*',cell)
        if code:
            codes.add(code[1])
        if name:
            names.add(name[1].strip())
    return (next(iter(codes)) if len(codes)==1 else '',
            next(iter(names)) if len(names)==1 and len(codes)<=1 else '')


def 表头年度(text):
    year = r'(?:19|20)\d{2}'
    span = rf'({year})(?:\s*(?:年度?)?\s*(?:至|到|[-—~～])\s*({year}))?'
    labels = re.findall(rf'(?:会计年度|报表年度|财务年度)\s*[:：]\s*{span}(?!\d)',text)
    labels += re.findall(rf'{span}\s*年度?\s*(?:科目余额表|序时账|凭证列表)',text)
    return tuple(sorted({v for pair in labels for v in pair if v}))


期号 = r'(?:0[1-9]|[1-9]\d|AA)'
期间格式 = re.compile(rf'\d{{4}}-{期号}~\d{{4}}-{期号}')


def 会计年月(period,year=''):
    period = 文本(period).upper()
    date_prefix = re.match(r'^((?:19|20)\d{2})[-/.](\d{1,2})[-/.]\d{1,2}(?:\s|$)',period)
    if date_prefix and 1 <= int(date_prefix[2]) <= 12:
        return f'{date_prefix[1]}-{int(date_prefix[2]):02d}'
    match = re.fullmatch(r'(?:(19\d{2}|20\d{2})(?:年|[-/.])?)?第?(\d{1,2}|AA|年末调整)(?:期|月)?(?:\s*[（(]调整[）)])?',period)
    if match and match[2] not in ('0','00'):
        y = match[1] or year
        if re.fullmatch(r'(?:19|20)\d{2}',y):
            return f'{y}-{match[2].zfill(2)}'
    return ''


def 行会计期间(row):
    month = 会计年月(row.期间,row.年份)
    if month:
        return month
    for value in (row.期间,row.年份):
        year = re.fullmatch(r'((?:19|20)\d{2})(?:年度?)?',value)
        if year:
            return year[1]
    return ''


def 表头期间(top_text):
    token = r'(?:19|20)\d{2}(?:年|[-/.])?\s*第?(?:\d{1,2}|AA)(?:期|月)?(?!\d)'
    span = re.search(rf'({token})\s*(?:至|到|[~～]|[;；,，\s]+\s*(?:结束|截止)期间\s*[:：])\s*({token})',top_text)
    if span:
        a,b = (会计年月(re.sub(r'\s+','',x)) for x in span.groups())
        if a and b:
            if a>b:
                raise 输入错误('报表起止月份顺序有误。')
            return f'{a}~{b}'
    for pattern in (
        r'期间\s*[:：]\s*((?:19|20)\d{2})\.(\d{1,2})\s*[-—~～至]\s*((?:19|20)\d{2})\.(\d{1,2})(?![.\d])',
        r'(?:开始|起始)期间\s*[:：]\s*((?:19|20)\d{2})年\s*(\d{1,2})[期月]\s*[;；,，\s]+(?:结束|截止)期间\s*[:：]\s*((?:19|20)\d{2})年\s*(\d{1,2})[期月]',
        r'((?:19|20)\d{2})年\s*(\d{1,2})月?\s*(?:至|到|[-—~～])\s*(?:((?:19|20)\d{2})年)?\s*(\d{1,2})月',
        r'((?:19|20)\d{2})[-/年](\d{1,2})月?\s*(?:至|到|[~～])\s*((?:19|20)\d{2})[-/年](\d{1,2})',
    ):
        match = re.search(pattern, top_text)
        if match:
            a,b,c,d = match.groups()
            if 1 <= int(b) <= 99 and 1 <= int(d) <= 99:
                period = f'{a}-{int(b):02d}~{c or a}-{int(d):02d}'
                if period[:7] > period[8:]:
                    raise 输入错误('报表起止月份顺序有误。')
                return period
    match = re.search(rf'(?:会计期间|报告期间|账表期间|查询期间|起止月份)\s*[:：]?\s*({token})(?!\s*(?:至|到|[~～]))',top_text)
    if match and (month:=会计年月(re.sub(r'\s+','',match[1]))):
        return f'{month}~{month}'
    return ''


def 确认报表期间(header_text, layout, position):
    source = 表头期间(header_text)
    confirmed = (layout or {}).get('会计期间', '')
    if source and confirmed and source != confirmed:
        raise 输入错误(f'{position} 的表头会计期间与版式方案不一致。')
    return confirmed or source


def 分录年度(period,day):
    return period[:4] if period and period[:4]==period[8:12] else str(day.year)


def 核实分录日期(rows, period):
    if period:
        start,end = period.split('~')
        for row in rows:
            actual = 会计年月(row.期间,row.年份) or row.日期.strftime('%Y-%m')
            # 仅写年末调整时核实是否覆盖调整期，不推定具体期号。
            if (actual.endswith('-年末调整') and start[:4]<=actual[:4]<=end[:4]
                    and (actual[:4]<end[:4] or end[5:]>'12')):
                continue
            if not start <= actual <= end:
                raise 输入错误(f'{row.位置} 的分录期间 {actual} 不在注明的会计期间 {period} 内。')


def 按方向分列(side, value):
    # value 是借减贷后的带符号值。方向来自源列，原方向上的红字不换边。
    return (0,-value) if side=='贷' else (value,0)


def 余额方向(direction, amounts, pos):
    value = 规范(direction)
    if value in ('贷','贷方','c','cr','credit'):
        return '贷',(-amounts[0],amounts[1],amounts[2],-amounts[3])
    if value in ('借','借方','d','dr','debit'):
        return '借',amounts
    if value in ('平','无','零','0','') and not (amounts[0] or amounts[3]):
        return '平',amounts
    raise 输入错误(f'{pos} 的余额方向「{文本(direction)}」无法确认。')


def 组合原文(val,pos):
    raw,joined = 文本(val('维度组合')),文本(val('合并辅助'))
    if raw and joined and raw!=joined:
        raise 输入错误(f'{pos} 两列组合内容不同，请确认辅助来源。')
    return raw or joined


def 合计科目(identity):
    return re.fullmatch(r'([^\\\s]+)\\(.+)科目合计',identity)


def 拆维度(value, pos, 占位='~'):
    # 探查时列出疑似占位。正式读表时先保留原文，再由版式确认的占位规则处理。
    result = {}
    bracket = value.startswith('【') and not re.match(r'^【[^【】：:]+】\s*[:：]',value)
    if bracket:
        parts = []
        depth = 0
        for i,ch in enumerate(value):
            if ch=='【':
                if not depth:
                    start = i+1
                depth += 1
            elif ch=='】' and depth:
                depth -= 1
                if not depth:
                    parts.append(value[start:i])
            elif not depth and not ch.isspace():
                raise 输入错误(f'{pos} 辅助标签之间有未识别内容。')
        if depth or any(not p.strip() for p in parts):
            raise 输入错误(f'{pos} 辅助标签未完整配对，请核实原文。')
    else:
        parts = re.split(r'[;；|｜\r\n]+(?=\s*[^;；|｜\r\n:：]+[:：])',value)
    for part in parts:
        if not part.strip():
            continue
        pair = re.split('[:：]',part,maxsplit=1)
        if len(pair)!=2 or not pair[0].strip():
            raise 输入错误(f'{pos} 辅助维度缺少名称或分隔符。')
        label, name = (s.strip() for s in pair)
        if not bracket and re.search(r'[,，/]\s*[^,，/:：]+[:：]',name):
            raise 输入错误(f'{pos} 辅助维度分隔不明确，请核实原文。')
        # 只拆解形如“对象编码,对象名称”的有序对，保留名称内部的标点。
        match = re.fullmatch(r'([A-Za-z0-9][A-Za-z0-9_.-]*)\s*[,，]\s*(.+)',name)
        entry = match.groups() if match else ('','' if bracket and name==占位 else name)
        if label in result and result[label]!=entry:
            raise 输入错误(f'{pos} 同一行的「{label}」出现不同对象。')
        result[label] = entry
    return result


def 分列数据(val, identifier, columns, company, position):
    parts = ['0']*10
    names = {segment:文本(val(field)) for field,segment in 名称段位.items() if 有值(val(field))}
    for field,segment in 名称段位.items():
        code = identifier(field+'编码')
        if 有值(code):
            parts[segment-1] = code
    if parts[0] == '0':
        key = names.get(1) or company
        if not 有值(key):
            raise 输入错误(f'{position} 无法确认公司范围。请核对公司列或报表标题，在版式方案中给出已确认的公司标识。')
        parts[0] = key
    parts[3] = identifier('科目编码')
    account_number = identifier('银行账号')
    if 有值(account_number):
        parts[4] = account_number
        bank = names.get(9) or names.get(5)
        if bank and 规范(bank).endswith(规范(account_number)):
            names[5] = bank
        else:
            names[5] = ' '.join(filter(None,(bank,account_number)))
    token, partner, conflict = 分列往来(names.get(4,''),val,identifier,position)
    parts[7] = token if 有值(token) else '0'
    if 有值(partner):
        names[8] = partner
    lender = (identifier('贷款银行编码'),文本(val('贷款银行')))
    return tuple(parts),names,lender,identifier('合同编码'),conflict


维度原值 = {
    '部门': ('部门编码', '部门'),
    '子科目': ('子科目编码', '子科目'),
    '产品': ('产品编码', '产品'),
    '项目': ('项目编码', '项目'),
    '往来': ('往来编码', '往来'),
    '客户': ('客户编码', '客户'),
    '供应商': ('供应商编码', '供应商'),
    '个人': ('个人编码', '个人'),
    '银行': ('银行编码', '银行'),
    '银行账号': ('银行账号', '银行账号'),
    '贷款银行': ('贷款银行编码', '贷款银行'),
    '辅助记录': ('辅助编码', '辅助名称'),
}


def 记下确认维度(row, layout, identifier, textual):
    row.账簿名称 = 文本(textual('账簿名称'))
    if not layout:
        return
    dims = layout.get('辅助维度')
    if not isinstance(dims, list):
        return
    row.确认维度 = list(dims)
    found = {}
    for name in dims:
        pair = 维度原值.get(name)
        if not pair:
            continue
        code_key, name_key = pair
        found[name] = (identifier(code_key), 文本(textual(name_key)))
    if '银行' in layout.get('列', {}) and '银行' not in found:
        found['银行'] = (identifier('银行编码'), 文本(textual('银行')))
    if '合同编码' in layout.get('列', {}):
        found['合同编码'] = (identifier('合同编码'),'')
    for label, spec in layout.get('扩展辅助',{}).items():
        found[label] = (identifier(f'扩展:{label}:编码'),文本(textual(f'扩展:{label}:名称')))
    row.辅助角色 = layout.get('辅助角色',{})
    row.原列 = found


def 读表(path, kind=None, forced=None, limit=120, extra=None, assigned=None, precision=2, layout=None, company_hint=None, period_hint=None):
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        return _读表(path, book, kind, forced, limit, extra or {}, assigned or {}, precision, layout or {},company_hint,period_hint)
    finally:
        book.close()


def _读表(path, book, kind, forced, limit, extra, assigned, precision, layout,company_hint,period_hint=None):
    kind, sheet, hit, merges, formulas, raw = 定位表(path, book, kind, forced, limit, extra, layout)
    _, end, matches, required = hit
    if '组合' in required:
        matches = {key:value for key,value in matches.items() if key not in 分列专用字段 or key == '银行账号'}
    columns = {}
    assigned = assigned.get(kind, {})
    if layout and assigned:
        raise 输入错误(f'{path.name} 已提供完整版式方案，请在方案内改列位置。')
    for field,col in assigned.items():
        if field not in matches or not 0 <= col < max(map(len,raw)):
            raise 输入错误(f'{path.name} / {sheet.title}：「{field}」指定列超出表头范围或字段尚未识别。')
    for field, (_, choices) in matches.items():
        if field in assigned:
            if field in 金额字段 and assigned[field] not in choices:
                raise 输入错误(f'{path.name} / {sheet.title} 指定的「{field}」不是可用的同口径金额候选列。')
            columns[field] = assigned[field]
            continue
        if len(choices) != 1:
            if field in required or '组合' not in required or field in ('描述','科目名称','科目编码','公司','部门','子科目','项目','往来','银行','摘要','凭证类型','期间'):
                letters = '、'.join(f'{get_column_letter(c+1)}列' for c in choices)
                raise 输入错误(f'{path.name} / {sheet.title} 表头第{end}行，「{field}」匹配到{letters}，请确认使用哪列。')
            continue
        columns[field] = choices[0]
    if len(set(columns.values())) != len(columns):
        raise 输入错误(f'{path.name} / {sheet.title}：多个字段匹配到了同一列，请核对表头或指定列。')
    for base in ('期初', '期末'):
        if kind == '余额表' and base in columns and {base+'借方',base+'贷方'} <= columns.keys():
            raise 输入错误(f'{path.name} / {sheet.title} 同时有带符号{base}与{base}借贷两列，请确认使用哪组。')
    dual = {'期初方向','期末方向'} & columns.keys()
    if dual and (kind!='余额表' or len(dual)!=2 or '方向' in columns or not {'期初','期末'} <= columns.keys()):
        raise 输入错误(f'{path.name} 独立方向须与期初和期末单列余额成对确认。')
    split_layout = '组合' not in columns
    identity_field = '科目编码' if split_layout else '组合'
    header_code,full_name = 表头单位(raw[:end]) if split_layout else ('','')
    header_company = header_code or full_name
    supplied = layout.get('公司标识') or company_hint
    if header_company and supplied and supplied not in (header_code,full_name) and 规范(header_company)!=规范(supplied):
        raise 输入错误(f'{path.name} 的公司标识与表头不同。')
    company = header_company or supplied
    width = max(max(columns.values())+1, min(12, max(map(len, raw))))
    rows, totals, warnings, controls = [], [], [], []
    import 原件分户 as 分
    where=f'{path.name} / {sheet.title}'
    year_cell=分.表头格(raw[:end],layout['年份格'],where) if '年份格' in layout else ''
    info=表(kind,path.name,sheet.title,end,columns,rows,totals,'',warnings,'')
    info.确认项={k:layout[k] for k in sorted(分.参数 & layout.keys())}
    if '账簿清单' in layout:
        cell=layout['账簿清单']
        info.编号表=分.清单(分.表头格(raw[:end],cell,where),layout['编号格式'],where+' '+cell)
    whole_totals = []
    header_fallback = []
    span_start = defaultdict(list)
    横向合并 = {}
    active = {}
    amount_keys = ['借方','贷方'] if kind == '序时账' else ['期初','借方','贷方','期末']
    top_text = ' '.join(文本(v) for row in raw[:end] for v in row if isinstance(v, str))
    period = 确认报表期间(top_text, layout, f'{path.name} / {sheet.title}')

    列依据,年初累计 = '',False
    发生额 = layout.get('发生额') or None
    发生额样本 = []
    if kind == '余额表':
        列依据,年初累计 = 年度优先(展开表头(raw[:end],merges),columns,period or period_hint,f'{path.name} / {sheet.title}')
        列依据 = 列依据 or f'按已确认的{_列说明(columns)}读取，未改选其他列'
    width = max(max(columns.values())+1, min(12, max(map(len, raw))))
    if 发生额:
        width = max(width, max(pair[side] for pair in 发生额.values() for side in ('借方', '贷方')) + 1)
    if len(set(columns.values())) != len(columns):
        raise 输入错误(f'{path.name} / {sheet.title}：多个字段匹配到了同一列，请核对表头或指定列。')
    for left, top, right, bottom in merges:
        if top <= end:
            continue
        affected = [name for name,col in columns.items() if left <= col+1 <= right]
        if not affected:
            continue
        if left != right and top == bottom:
            横向合并[top] = affected[0]
            continue
        if left != right or (affected[0] in 金额字段 and top != bottom):
            raise 输入错误(f'{path.name} / {sheet.title} 第{top}行：数据区合并跨越{affected[0]}列，请拆分后确认原值。')
        if top != bottom:
            span_start[top].append((left-1,bottom))
    used_amounts = [key for key in columns if key in 金额字段 and (kind == '余额表' or key in amount_keys)]
    amount_headers = ' '.join(文本(row[columns[key]]) for row in raw[:end]
                              for key in used_amounts if columns[key] < len(row))
    if re.search(r'单位\s*[:：]?\s*(?:人民币\s*)?[万千百]元', top_text) or re.search(r'[万千百]元', amount_headers):
        raise 输入错误(f'{path.name} / {sheet.title} 的报表金额单位不是元，请确认如何换算后再处理。')
    # 只有未选的同格辅助能逐项证实独立列仍是编码名称对时，才要求重新确认。
    combined = []
    if split_layout and layout.get('辅助维度') and not {'维度组合','合并辅助'}.intersection(columns):
        combined = [i for i,label in enumerate(raw[end-1]) if i<width and i not in columns.values()
                    and 规范(label) in 字段['维度组合']]
    formula_watch = 待查公式列(columns, 发生额)
    凭证续行 = bool(layout.get('凭证续行'))
    续行来源 = None
    for number, cells in enumerate(sheet.iter_rows(min_row=end+1, max_col=width), end+1):
        pos = 位置(path.name, sheet.title, number)
        values = [cell.value for cell in cells]
        for col,bottom in span_start.get(number, []):
            active[col] = (bottom, cells[col])
        for col,(bottom,cell) in tuple(active.items()):
            if number > bottom:
                del active[col]
            else:
                values[col] = cell.value
        def val(key):
            return values[columns[key]] if key in columns else None

        def identifier(key):
            col = columns.get(key)
            return 标识(active[col][1] if col in active else cells[col], pos) if col is not None else ''

        for col, key in formula_watch.items():
            ref = f'{get_column_letter(col+1)}{number}'
            if ref in formulas:
                raise 输入错误(f'{pos} {ref} 的{key}公式没有已保存的计算结果。请在Excel重新计算并保存源文件。')
        if any(isinstance(v,str) and '打印日期' in v for v in values):
            texts = [文本(v) for v in values if 文本(v)]
            if (any(re.match(r'打印人\s*[:：]',v) for v in texts)
                    and any(re.match(r'第\s*[(（]?\d',v) for v in texts)
                    and all(re.fullmatch(r'【[^】]+】|打印(?:日期|人)\s*[:：].+|第[^页]+页[，, ]*共[^页]+页',v) for v in texts)):
                totals.append((number,'打印页脚'))
                continue
        if number in 横向合并:
            raise 输入错误(f'{pos}：数据区合并跨越{横向合并[number]}列，请拆分后确认原值。')
        identity = identifier(identity_field)
        marker=(layout or {}).get('行规则',{}).get('小计列值')
        if marker and kind=='余额表':
            if not isinstance(marker,dict) or set(marker)!={'列','值'} or not marker['值'] or not re.fullmatch('[A-Z]{1,3}',marker['列']):
                raise 输入错误('组内小计须明确指定独立行类型列字母及其标志值。')
            marker_col=column_index_from_string(marker['列'])-1
            if marker_col in columns.values() or marker_col>=len(values):
                raise 输入错误(f'{pos} 小计标志应使用单独的行类型列。')
            if 文本(values[marker_col])==marker['值']:
                totals.append((number,f'分组小计 {identity} {marker["值"]} 原列金额 '+str([val(k) for k in used_amounts])))
                continue
        if 规范(identity) in 字段[identity_field] | extra.get(identity_field, set()):
            if any(isinstance(val(k),(int,float)) or re.search(r'\d',文本(val(k))) for k in used_amounts):
                raise 输入错误(f'{pos} 疑似重复表头含金额，请核实，不能自动跳过。')
            for key in columns:
                col = columns[key]
                if key.startswith('扩展:'):
                    if 规范(values[col]) != 规范(raw[end-1][col]):
                        raise 输入错误(f'{pos} 重复表头的扩展辅助列已改变。')
                    continue
                names = 字段.get(key,set()) | extra.get(key, set())
                found = [i for i,cell in enumerate(values) if 规范(cell) in names]
                if found and col not in found:
                    raise 输入错误(f'{pos} 重复表头的「{key}」列发生变化，请确认是否分开清洗。')
            continue
        money_values = [val(key) for key in used_amounts]
        if not 有值(identity) and all(v is None or not 文本(v) or 规范(v) in 单位 for v in money_values):
            if any(文本(v) in ('合计','总计','小计') for v in values) and not (文本(val('日期')) or identifier('凭证号')):
                totals.append((number,'合计'))
                continue
            if val('日期') or val('凭证号'):
                raise 输入错误(f'{pos} 有凭证信息，「{identity_field}」为空。')
            continue

        def amount(key):
            if key in columns:
                return 金额(val(key), pos, columns[key], precision)
            return amount(key+'借方') - amount(key+'贷方')

        total_labels = r'(?:总计|合计|小计|累计|本页合计|本期合计|本年合计|grand total|total)\s*[:：]?'
        is_total = not 有值(identity) or re.fullmatch(total_labels,identity,re.I) or (not split_layout and not 组合格式.fullmatch(identity))
        rollup = ''
        if is_total:
            rollup = next((文本(x) for x in values if re.fullmatch(total_labels, 文本(x), re.I)), '')
            if rollup and not (文本(val('日期')) or identifier('凭证号')):
                totals.append((number,rollup))
                if (规范(rollup) not in ('合计','总计','grandtotal','total')
                        or not (文本(val('借方')) or 文本(val('贷方')))):
                    continue
            elif split_layout:
                raise 输入错误(f'{pos} 有金额但无法确认科目编码：{identity or "空白"}。')
            else:
                raise 输入错误(f'{pos} 的账户组合无法识别，预期为10段编码：{identity or "空白"}。请先核对版式。')
        amounts = tuple(amount(key) for key in amount_keys)
        if dual:
            opening, debit, credit, closing = amounts
            first, opening = 余额方向(val('期初方向'),(opening,0,0,0),pos)
            last, closing = 余额方向(val('期末方向'),(0,0,0,closing),pos)
            amounts = opening[0],debit,credit,closing[3]
        if kind == '余额表' and '方向' in columns:
            side,signed = 余额方向(val('方向'),amounts,pos)
            first=last=side
            amounts = (signed[0] if '期初' in columns else amounts[0],amounts[1],amounts[2],
                       signed[3] if '期末' in columns else amounts[3])
        if is_total:
            def present(k):
                return any(文本(val(k+x)) for x in ('','借方','贷方'))
            whole_totals.append((pos,tuple(a if present(k) else None for k,a in zip(amount_keys,amounts))))
            continue
        limit=layout.get('上级汇总')
        if identity==layout.get('账簿累计') or (limit and identity.endswith(limit)):
            owner=文本(val('账簿名称')) if '按账簿' in layout and '账簿名称' in columns else identifier('公司编码') or 文本(val('公司')) or company
            code=title=''
            if identity!=layout.get('账簿累计'):
                code,sep,title=identity[:-len(limit)].partition('\\')
                if not (sep and code and title):
                    raise 输入错误(f'{pos} 上级控制行缺科目编码或路径。')
            info.分户控制.append((pos,owner,code,title,amounts))
            continue
        if split_layout:
            blank_org = ('公司' in columns or '公司编码' in columns) and not (有值(val('公司')) or 有值(val('公司编码')))
            if kind=='余额表' and blank_org and not company:
                if 有值(val('维度组合')):
                    raise 输入错误(f'{pos} 的辅助明细缺少公司标识。')
                controls.append((pos,identity,amounts))
                continue
            parts,names,lender,contract,conflict = 分列数据(val,identifier,columns,company,pos)
            suffix=layout.get('科目合计','科目合计')
            subtotal = 合计科目(identity[:-len(suffix)]+'科目合计') if kind=='余额表' and identity.endswith(suffix) else None
            if not subtotal and kind=='余额表' and suffix and identity.endswith(suffix) and '科目合计' in layout and names.get(4):
                bare=identity.removesuffix(suffix).strip()
                if bare and chr(92) not in bare:
                    subtotal=(identity,bare,names[4])
            if subtotal:
                if names.get(4) and names[4] not in (subtotal[2],identity.removesuffix(suffix)):
                    raise 输入错误(f'{pos} 科目合计与名称列不一致。')
                parts = (*parts[:3],subtotal[1],*parts[4:])
                names[4] = subtotal[2]
            elif names.get(4,'').startswith(identity+'\\'):
                names[4] = names[4][len(identity)+1:]
            row = 行(pos,parts,names,amounts,分列=True,贷款行=lender,合同=contract,
                    往来冲突=conflict,银行账号=identifier('银行账号'))
            row.名称作标识 = not 有值(identifier('公司编码')) and bool(names.get(1) or (full_name and not header_code))
            row.后备标识 = bool(supplied and not header_company and not names.get(1)
                                 and not 有值(identifier('公司编码')))
            row.维度原文 = 组合原文(val,pos)
            if not layout.get('辅助格式'):
                row.维度项 = 拆维度(row.维度原文,pos,占位=None)
            if subtotal:
                if row.维度原文:
                    raise 输入错误(f'{pos} 科目合计带辅助对象，无法确认行类型。')
                row.行类型 = '科目汇总'
                row.合计原文 = identity
            if blank_org and company:
                header_fallback.append(row)
        else:
            parts = tuple(re.split('[.．]', identity))
            other_code = identifier('科目编码')
            if other_code and other_code != parts[3]:
                raise 输入错误(f'{pos} 科目列为 {other_code}，账户组合第4段为 {parts[3]}，请确认口径。')
            explicit = {segment:文本(val(field)) for field,segment in 名称段位.items() if 有值(val(field))}
            names = 解析描述(val('描述'), parts, explicit)
            for seg,name in explicit.items():
                alternative = names.get(seg)
                if 有值(alternative) and 规范(alternative) != 规范(name):
                    warnings.append((pos, '分列名称与组合说明不同', f'第{seg}段采用分列：{name}，描述：{alternative}'))
                names[seg] = name
            row = 行(pos,parts,names,amounts,原始组合=identity)
            row.银行账号 = identifier('银行账号')
            if 有值(row.银行账号) and 有值(names.get(5) or names.get(9)):
                bank = names.get(5) or names[9]
                names[5] = bank if 规范(bank).endswith(规范(row.银行账号)) else f'{bank} {row.银行账号}'
                row.编码 = (*row.编码[:4],row.银行账号,*row.编码[5:])
        dim = 文本(val('辅助维度'))
        aux_code, aux_name = identifier('辅助编码'), 文本(val('辅助名称'))
        if 有值(dim) and (有值(aux_name) or 有值(aux_code)):
            row.辅助记录 = (dim,aux_code,aux_name)
            if kind == '余额表':
                row.行类型,row.科目级次 = '辅助明细',None
        elif kind == '余额表' and (有值(aux_code) or 有值(aux_name)):
            # 原表只有辅助编码、名称而缺类型：先留原值待核，不当作主行。
            row.辅助记录 = ('',aux_code,aux_name)
            row.行类型,row.科目级次 = '待核辅助',None
        if kind == '序时账':
            row.摘要 = 文本(val('摘要'))
            if 凭证续行 and 续行来源 is not None and not 文本(val('日期')) and not identifier('凭证号'):
                row.日期, row.凭证 = 续行来源[0], 续行来源[1]
                row.类型 = 文本(val('凭证类型')) or 续行来源[2]
                row.期间 = 文本(val('期间')) or 续行来源[3]
                row.年份 = 文本(val('年度')) or 续行来源[4]
                row.期间取自日期 = not 文本(val('期间')) and 续行来源[5]
            else:
                if '日' in columns:
                    row.日期=分.年月日(year_cell or val('年') or val('年度'),val('月'),val('日'),pos)
                else:
                    row.日期 = 日期(val('日期'), book.epoch, pos)
                row.凭证 = identifier('凭证号')
                if not 有值(row.凭证):
                    raise 输入错误(f'{pos} 凭证号为空或无效。')
                row.类型 = 文本(val('凭证类型'))
                actual_period=文本(val('期间')) or (文本(val('月')) if layout.get('月作期间') else '')
                row.期间取自日期 = not actual_period
                row.期间 = actual_period or row.日期.strftime('%Y-%m')
                row.年份 = 文本(val('年度')) or 分录年度(period,row.日期)
                if 凭证续行:
                    续行来源 = (row.日期, row.凭证, row.类型, row.期间, row.年份,row.期间取自日期)
            row.行号 = identifier('行号')
            row.一级编码 = identifier('一级编码')
            row.一级科目 = 文本(val('一级科目'))
            if '一级路径' in layout:
                size=int(layout['一级路径'])
                if len(identity)<size or not 文本(val('科目名称')).startswith(identity+'\\') or not names.get(4):
                    raise 输入错误(f'{pos} 一级科目来源不符合确认路径。')
                row.一级编码,row.一级科目=identity[:size],names[4].split('\\')[0]
        else:
            row.期间 = 文本(val('期间')) or 文本(val('年度'))
            row.年份 = period[:4] if period and period[:4] == period.split('~')[1][:4] else 文本(val('年度'))
            if dual or '方向' in columns or {'期初借方','期初贷方','期末借方','期末贷方'}<=columns.keys():
                a,b,c,d=amounts
                start=按方向分列(first,a) if '期初' in columns else (amount('期初借方'),amount('期初贷方'))
                end_pair=按方向分列(last,d) if '期末' in columns else (amount('期末借方'),amount('期末贷方'))
                row.原始六列=(*start,b,c,*end_pair)
            row.科目级次 = 解析科目级次(identifier('科目级次'),pos)
            if kind == '余额表' and not row.行类型 and row.科目级次 is not None:
                row.行类型 = '科目汇总'
        row.币种=文本(val('币种'))
        记下确认维度(row, layout, identifier, val)
        if info.确认项:
            分.读辅助(row,layout)
            分.登记账簿(info,layout,row,identifier)
        for col in combined:
            if not values[col]:
                continue
            try:
                source = 拆维度(文本(values[col]),pos)
            except 输入错误:
                continue
            for label,(code,name) in source.items():
                token,direct = row.原列.get(label,('',''))
                if code and name and not token and direct in (code+','+name,code+'，'+name):
                    letter = get_column_letter(col+1)
                    raise 输入错误(f'{pos} {letter}{number} 可核实「{label}」的编码与名称，'
                                 f'当前把两者都作名称。请用 --查标签 对照后改用 维度组合={letter} 或分开指定编码、名称。')
        if kind == '余额表' and (发生额 or 期间跨年(period or period_hint)):
            记录发生额(发生额样本, row, row.编码[3], amounts, values, 发生额, pos, precision)
        rows.append(row)
    if header_fallback and len(header_fallback)<len(rows):
        pending = {id(r) for r in header_fallback}
        explicit = [r for r in rows if id(r) not in pending]
        if any(company not in (r.编码[0],r.名称.get(1)) for r in explicit):
            if kind!='余额表' or any(r.维度原文 for r in header_fallback):
                raise 输入错误(f'{header_fallback[0].位置} 的公司为空，表中其他公司与标题不同。')
            controls.extend((r.位置,r.编码[3],r.金额) for r in header_fallback)
            rows = explicit
    if kind == '余额表' and split_layout and (
            any(r.辅助记录 for r in rows) or any(r.行类型 == '科目汇总' for r in rows)):
        # 同一科目同时有汇总和辅助明细时，无辅助信息的行是原表汇总行；带其他名称段的是辅助行。
        for row in rows:
            if not row.辅助记录 and not row.行类型:
                row.行类型 = ('辅助明细' if row.维度项 or any(row.名称.get(s) for s in (3,5,6,7,8,9)) or any(有值(v) for pair in row.原列.values() for v in pair)
                              else '科目汇总')
    if not rows:
        if controls:
            raise 输入错误(f'{controls[0][0]} 无法确认公司范围，未找到分户科目记录。')
        raise 输入错误(f'{path.name} / {sheet.title} 找到表头，但没有可转换的账户明细。')
    if kind == '序时账':
        核实分录日期(rows,period)
    kept_samples = []
    if kind == '余额表' and (发生额 or 期间跨年(period or period_hint)):
        kept = {id(row) for row in rows}
        kept_samples = [item for item in 发生额样本 if id(item['行']) in kept]
        if 期间跨年(period or period_hint):
            列依据 = 核对跨年发生额(
                kept_samples, 发生额, columns, f'{path.name} / {sheet.title}', precision)
    method = '版式方案' if layout else ('分列自动识别' if split_layout else '账户组合自动识别')
    result = 表(kind,path.name,sheet.title,end,columns,rows,totals,period,warnings,method,集团控制=controls,标注年度=表头年度(top_text),列依据=列依据,年初累计=年初累计)
    # 唯一、末尾且带发生额的整表合计才用作独立控制，页计和科目小计不混入。
    if len(whole_totals)==1 and whole_totals[0][0].行>max(r.位置.行 for r in rows):
        result.表尾控制 = whole_totals[0]
    result.发生额样本 = kept_samples
    result.发生额分组 = 发生额
    result.记录表头(展开表头(raw[:end],merges))
    result.确认项,result.编号表,result.归属,result.分户控制=info.确认项,info.编号表,info.归属,info.分户控制
    if '辅助格式' in layout:
        labels={k for r in rows for k in r.维度项} | {k for r in rows for k,_,_ in r.仅展示}
        rows[0].确认维度=sorted(labels,key=分.维度顺序)
    if '按账簿' not in layout:
        result.补公司全称(header_code,full_name)
    return result
