"""第 1 版交接表。只描述已经确认的本户成品。"""
from collections import defaultdict
from 读取账表 import 会计年月, 输入错误


表头 = ('区块','键','值','备注')
元信息键 = ('协议版本 来源工具 表类型 公司名称 公司编码 账簿名称 年度 起始期间 截止期间 '
         '发生额口径 含调整期 调整期范围 主辅判定 金额精度 主表工作表 原始辅助余额表').split()
固定角色 = {
    '余额表':'科目编码 科目名称 主辅助编码 主辅助名称 期初借 期初贷 累计借 累计贷 期末借 期末贷 科目级次'.split(),
    '序时账':'日期 凭证类型 凭证号 摘要 科目编码 科目名称 借方金额 贷方金额 主辅助编码 主辅助名称 一级编码 一级科目 期间'.split(),
}


def 列角色(kind,columns,current):
    fixed = 固定角色[kind]
    for n,key in enumerate(columns,1):
        if n<=len(fixed):
            role = fixed[n-1]
            if current and role in ('累计借','累计贷'):
                role = '本期'+role[-1]
        elif key.endswith(('编码','名称')):
            role = '维度'+key[-2:]+':'+key[:-2].removesuffix('·')
        else:
            role = '其他'
        yield '列角色',key,role,n


def 期间信息(book,rows,years):
    span = book.期间.split('~') if book.期间 else []
    periods = set(span)
    adjustments = set()
    missing = any(r.期间取自日期 for r in rows)
    for raw,year in {(r.期间,r.年份) for r in rows if not r.期间取自日期}:
        if raw=='年末调整':
            adjustments.add(raw)
            missing = True
            continue
        value = 会计年月(raw,year)
        if value:
            periods.add(value)
        elif raw or not span:
            missing = True
    for value in periods:
        if value[5:]>'12':
            adjustments.add(value.replace('-',''))
    known = sorted(years-{''})
    annual = f'{known[0]}-{known[-1]}' if len(known)>1 else ''.join(known)
    if span:
        start,end = span
    elif periods and not missing:
        start,end = min(periods),max(periods)
    else:
        start=end=''
    status = '是' if adjustments else '否' if span or (periods and not missing) else '未知'
    return annual,start.replace('-',''),end.replace('-',''),status,','.join(sorted(adjustments))


def 分户选择(rules):
    result = defaultdict(list)
    for (company,code),rule in sorted(rules.items()):
        if rule[0]:
            result[company].append(('科目主辅助',code,rule[0],rule[-1].split('，')[0]))
    return result


def 生成(book,rows,columns,company,code,years,precision,details,choices):
    kind = book.类别
    journal = kind=='序时账'
    ledgers = {r.账簿名称 for r in rows if r.账簿名称}
    if book.账簿名称:
        ledgers.add(book.账簿名称)
    annual,start,end,status,adjustments = 期间信息(book,rows,years)
    basis = '双组口径' if book.发生额分组 else book.已选发生额
    levels = {r.科目级次 for r in rows if r.行类型=='科目汇总' or not r.行类型} if not journal else set()
    meta = dict(协议版本=1,来源工具='ledger-cleaner',表类型='序时账' if journal else '科目余额表',
                公司名称=company,公司编码=code,账簿名称=next(iter(ledgers)) if len(ledgers)==1 else None,
                年度=annual,起始期间=start,截止期间=end,发生额口径='序时账逐笔' if journal else basis,
                含调整期=status,调整期范围=adjustments,
                主辅判定='逐笔分录' if journal else '科目级次列' if levels and None not in levels else '无级次列',
                金额精度=precision,主表工作表=kind,原始辅助余额表='原始辅助余额' if details else None)
    data = [('元信息',k,None if v=='' else v,None) for k,v in meta.items()]
    data.extend(列角色(kind,columns,book.已选发生额=='本期发生'))
    data.extend(choices)
    return data


def 核验(wb,kind,columns,expected=None):
    if '账表说明' not in wb.sheetnames:
        raise 输入错误('缺少账表说明。')
    sheet = wb['账表说明']
    lines = iter(sheet.values)
    if sheet.sheet_state!='hidden' or tuple(next(lines,()))!=表头:
        raise 输入错误('账表说明的表头或隐藏状态不符。')
    data = list(map(tuple,lines))
    if any(len(row)!=4 for row in data) or (expected is not None and data!=expected):
        raise 输入错误('账表说明回读不一致。')
    count = len(元信息键)
    if [row[:2] for row in data[:count]]!=[('元信息',key) for key in 元信息键]:
        raise 输入错误('账表说明元信息缺失或顺序不符。')
    meta = {key:value for _,key,value,_ in data[:count]}
    raw = '原始辅助余额' if '原始辅助余额' in wb.sheetnames else None
    journal = kind=='序时账'
    bases = ('序时账逐笔',) if journal else (None,'年度累计','本期发生','双组口径')
    modes = (None,'逐笔分录') if journal else ('科目级次列','无级次列')
    if (meta['协议版本']!=1 or meta['来源工具']!='ledger-cleaner' or meta['主表工作表']!=kind
            or meta['表类型']!=('序时账' if journal else '科目余额表')
            or meta['发生额口径'] not in bases or meta['主辅判定'] not in modes
            or meta['原始辅助余额表']!=raw or meta['含调整期'] not in ('是','否','未知')
            or (meta['含调整期']=='是')!=bool(meta['调整期范围']) or meta['金额精度'] not in range(7)):
        raise 输入错误('账表说明元信息与成品不符。')
    roles = data[count:count+len(columns)]
    current = meta['发生额口径']=='本期发生' or (meta['发生额口径']=='双组口径' and any(r[2]=='本期借' for r in roles))
    if len(columns)<len(固定角色[kind]) or roles!=list(列角色(kind,columns,current)):
        raise 输入错误('账表说明列角色与主表不符。')
    last = ''
    for block,code,label,reason in data[count+len(columns):]:
        if block!='科目主辅助' or not isinstance(code,str) or code<=last or not label or not reason:
            raise 输入错误('账表说明科目主辅助缺项、乱序或重复。')
        last = code
