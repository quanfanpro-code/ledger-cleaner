"""对单户一对一直读结果从原表独立复算，适用分列科目、两位小数和同格辅助。"""
import argparse
from contextlib import closing
from decimal import Decimal
from collections import Counter
import json
from pathlib import Path
import re
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
import 账表说明


def 读页(path, title, 成品=False):
    with closing(load_workbook(path,read_only=True,data_only=True)) as wb:
        sheet = wb[title]
        sheet.reset_dimensions()
        data = list(sheet.values)
        if 成品:
            账表说明.核验(wb,title,data[0])
        width = max(map(len,data),default=0)
        return [tuple(r)+(None,)*(width-len(r)) for r in data]


def 唯一(folder, suffix):
    paths = list(folder.rglob('*_'+suffix+'.xlsx'))
    if len(paths)!=1:
        raise ValueError(f'{folder} 需要恰好一份{suffix}，找到 {len(paths)} 份')
    return paths[0]


def 分(v):
    s = str(v or '').strip().replace(',','').replace('−','-')
    if s in ('','-','—','–'):
        return 0
    if s.startswith('(') and s.endswith(')'):
        s = '-'+s[1:-1]
    return int(round(Decimal(re.sub(r'^([+-])\s+',r'\1',s))*100))


def 对齐字段(old,new):
    if not old or not new or len(set(old[0]))!=len(old[0]) or len(set(new[0]))!=len(new[0]):
        raise ValueError('表头缺失或重名，不能按名称对齐。')
    columns = {name:i for i,name in enumerate(old[0])}
    pairs = [(columns[name],j,name) for j,name in enumerate(new[0]) if name in columns]
    count = Counter()
    examples = []
    for n,(a,b) in enumerate(zip(old[1:],new[1:]),2):
        for i,j,name in pairs:
            if a[i]!=b[j]:
                count[name] += 1
                if len(examples)<15:
                    examples.append([n,name,a[i],b[j]])
    return dict(旧行数=len(old)-1,新行数=len(new)-1,对齐字段数=len(pairs),
                列位置变化=sum(i!=j for i,j,_ in pairs),缺失列=sorted(columns.keys()-set(new[0])),
                新增列=sorted(set(new[0])-columns.keys()),共同位置按字段差异=count,
                差异数=sum(count.values())+abs(len(new)-len(old)),示例=examples)


def 核对同格(aux,where,headers,got):
    from 读取账表 import 拆维度
    count = 0
    for label,pair in 拆维度(aux,where).items():
        if not any(pair):
            continue
        for suffix,value in zip(('编码','名称'),pair):
            key = label+('·' if label.endswith(('编号','编码','名称')) else '')+suffix
            if key not in headers or (got[headers[key]] or '')!=value:
                raise ValueError(where+f' {key} 原始辅助与成品不符')
        count += 1
    return count


def 对照(original, plan, folder, prior=None):
    report = 唯一(folder,'清洗核对')
    results = {}
    config = json.loads(plan.read_text(encoding='utf-8-sig'))
    if isinstance(config.get('原表'),list):
        config = {p['文件']:p['版式'] for p in config['原表']}
    for name,layout in config.items():
        kind,title = layout['类型'],layout['工作表']
        journal = kind=='序时账'
        fields = {k:column_index_from_string(v)-1 for k,v in layout['列'].items()}
        raw = 读页(original/name,title)
        trace = 读页(report,kind+'来源')[1:]
        product = 读页(唯一(folder,'序时账' if journal else '科目余额表'),kind,成品=True)
        headers = {k:i for i,k in enumerate(product[0])}
        same = 0
        extra = {}
        if journal:
            for label,parts in layout.get('扩展辅助',{}).items():
                for part in ('编码','名称'):
                    if part in parts:
                        header = label+('·' if label.endswith(('编号','编码','名称')) else '')+part
                        extra[header] = column_index_from_string(parts[part])-1
        checks = Counter()
        target = {key:product[0].index(key) if key in product[0] else None for key in extra}
        comparison = {}
        if prior:
            suffix = '序时账' if journal else '科目余额表'
            previous = 唯一(prior,suffix)
            comparison['主表'] = 对齐字段(读页(previous,kind),product)
            if not journal:
                def 明细(path):
                    with closing(load_workbook(path,read_only=True,data_only=True)) as wb:
                        if '原始辅助余额' not in wb.sheetnames:
                            return Counter()
                        rows = iter(wb['原始辅助余额'].values)
                        if tuple(next(rows)[-3:])!=('源文件','工作表','源行号'):
                            raise ValueError('隐藏明细来源列已改变')
                        return Counter(tuple(row[:-3]) for row in rows)
                a,b = 明细(previous),明细(唯一(folder,suffix))
                comparison['隐藏明细按对象和四项金额含重复次数核对'] = dict(
                    旧行数=a.total(),新行数=b.total(),仅旧=(a-b).total(),仅新=(b-a).total(),
                    旧例=list((a-b).items())[:3],新例=list((b-a).items())[:3])
        cols = (6,7) if journal else (4,6,7,8)
        used,seen,codes = set(),set(),set()
        omitted = 0
        sums = [0]*len(cols)
        有级次 = not journal and any(r[10] is not None for r in product[1:])
        for t in trace:
            source = int(t[2])
            where = f'{name} / {title} 第{source}行'
            if t[:2]!=(name,title) or source in seen:
                raise ValueError(where+' 来源错误或重复，本核验仅适用一对一直读')
            seen.add(source)
            row = raw[source-1]
            def get(k):
                return row[fields[k]] if k in fields and fields[k]<len(row) else None
            def text(k):
                return '' if get(k) is None else str(get(k)).strip()
            def balance(k):
                if k not in fields:
                    return 分(get(k+'借方'))-分(get(k+'贷方'))
                side = text(k+'方向') or text('方向')
                return 分(get(k))*(-1 if side in ('贷','贷方','C','CR') else 1)
            expected = [分(get('借方')),分(get('贷方'))]
            if not journal:
                expected = [balance('期初'),*expected,balance('期末')]
            code = text('科目编码')
            if code.endswith('科目合计') and '\\' in code:
                code = code.partition('\\')[0]
            codes.add(code)
            aux = text('维度组合') or text('合并辅助')
            if t[5]!=code or (t[10] or '')!=aux:
                raise ValueError(where+' 科目编码或原始辅助不符')
            if not t[-1]:
                if journal or any(expected):
                    raise ValueError(where+' 非零余额或分录遗漏')
                omitted += 1
                continue
            dest = int(t[-1])
            if dest in used or not 2<=dest<=len(product):
                raise ValueError(where+' 结果行号不唯一或超出范围')
            used.add(dest)
            got = product[dest-1]
            if text('维度组合'):
                same += 核对同格(aux,where,headers,got)
            if got[4 if journal else 0]!=code or [分(got[i]) for i in cols]!=expected:
                raise ValueError(where+' 输出科目或金额不符')
            if journal:
                if (str(got[0])[:10],got[1] or '',got[2],got[3] or '') != (
                        text('日期')[:10],text('凭证类型'),text('凭证号'),text('摘要')):
                    raise ValueError(where+' 分录身份不符')
                for key,col in extra.items():
                    value = row[col] if col<len(row) else None
                    result = got[target[key]] if target[key] is not None else None
                    if str('' if value is None else value).strip()!=str('' if result is None else result).strip():
                        raise ValueError(where+f' {key} 原始辅助不符')
                    if value is not None and str(value).strip():
                        checks[key] += 1
                if text('期间') and got[12]!=text('期间'):
                    raise ValueError(where+' 期间不符')
            start = 8 if journal else 2
            if got[start:start+2]!=t[8:10]:
                raise ValueError(where+' 主辅助与来源不符')
            if journal or got[10] is not None or not 有级次:
                for i,v in enumerate(expected):
                    sums[i] += v
        if len(used)!=len(product)-1:
            raise ValueError(kind+' 存在无来源结果行')
        skipped = []
        for n,row in enumerate(raw[layout['表头末行']:],layout['表头末行']+1):
            if n in seen:
                continue
            values = [str(x).strip() for x in row if x is not None and str(x).strip()]
            if not values:
                continue
            if not (set(values)&{'总计','合计','小计'} or any('打印日期' in x for x in values)):
                raise ValueError(f'{name} 第{n}行未见来源')
            skipped.append(n)
        results[kind] = dict(原始行=len(seen),结果行=len(used),全零省略=omitted,科目数=len(codes),
                             排除原行=skipped,同格辅助核对项=same,分列辅助非空=checks,分录或各级科目行合计分=sums,对比=comparison)
    return results
