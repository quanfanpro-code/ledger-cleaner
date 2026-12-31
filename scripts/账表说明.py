"""第 2 版交接表。只描述已经确认的本户成品。"""
from collections import defaultdict
import json
from 读取账表 import 会计年月, 输入错误


表头 = ('区块','键','值','备注')
元信息键 = ('协议版本 来源工具 表类型 公司名称 公司编码 账簿名称 年度 起始期间 截止期间 '
         '发生额口径 含调整期 调整期范围 主辅判定 金额精度 主表工作表 原始辅助余额表 币种 生成批次').split()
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


def 本批币种(books):
    # 相同主体及账簿在本批原件只出现一种明确币种时，补充到未列币种的配套表说明。
    evidence=defaultdict(set)
    ledgers=defaultdict(set)
    for book in books:
        for row in book.行:
            co=row.编码[0]
            ledgers[co].add(row.账簿名称 or book.账簿名称)
            if row.币种:
                evidence[co].add(row.币种)
    return {co:next(iter(values)) for co,values in evidence.items()
            if co and co!='本批账套' and len(values)==1 and len(ledgers[co])==1}


def 生成(book,rows,columns,company,code,years,precision,details,choices,batch_id=None,batch_currency=None):
    kind = book.类别
    journal = kind=='序时账'
    ledgers = {r.账簿名称 for r in rows if r.账簿名称}
    if book.账簿名称:
        ledgers.add(book.账簿名称)
    annual,start,end,status,adjustments = 期间信息(book,rows,years)
    # 原表筛选期可以是单月。选取年初余额和本年累计时，输出数的覆盖期必须与之相符。
    if not journal and book.年初累计 and end:
        if start and start[:4]!=end[:4]:raise ValueError('跨年累计须按年度分别清洗')
        start=end[:4]+'01'
    basis = '双组口径' if book.发生额分组 else book.已选发生额
    import uuid
    currency={r.币种 for r in rows if r.币种}
    if len(currency)>1 or len(ledgers)>1:
        raise ValueError('同一成品有多个币种或账簿，请分别核对并拆分')
    meta = dict(协议版本=2,来源工具='ledger-cleaner',表类型='序时账' if journal else '科目余额表',
                公司名称=company,公司编码=code,账簿名称=next(iter(ledgers)) if len(ledgers)==1 else None,
                年度=annual,起始期间=start,截止期间=end,发生额口径='序时账逐笔' if journal else basis,
                含调整期=status,调整期范围=adjustments,
                主辅判定='逐笔分录' if journal else '行标识',
                金额精度=precision,主表工作表=kind,原始辅助余额表='原始辅助余额' if details else None,
                币种=next(iter(currency)) if currency else batch_currency or '账簿本币',生成批次=batch_id or uuid.uuid4().hex)
    data = [('元信息',k,None if v=='' else v,None) for k,v in meta.items()]
    data.extend(列角色(kind,columns,book.已选发生额=='本期发生'))
    data.extend(choices)
    return data


def 原貌(row):
    result={}
    mapping=getattr(row,'位置类别',{})
    if mapping:
        result['对应']={slot:label for label,slot in mapping.items()}
    marks={}
    for label,code,name in row.占位原值:
        if not label or label=='辅助记录':
            label=(row.辅助记录[0] if row.辅助记录 else '') or '未标明维度'
        marks[label]=(code,name)
    if marks:
        result['占位']=marks
    # 分户后为对齐表头补出的空格不能作为本行使用了该维度的证据。
    blanks={k for pairs in (row.原列,row.维度项) for k,v in pairs.items()
            if k not in ('辅助记录','合同编码') and k not in marks and not any(v)}
    if blanks:
        result['空列']=sorted(blanks)
    return result


def 追加原貌(data,origins):
    for n,r in origins.items():
        raw=原貌(r)
        if raw:
            data.append(('辅助原貌',str(n),r.编码[3],json.dumps(raw,ensure_ascii=False,separators=(',',':'))))


def 核验原貌(value):
    try:
        raw=json.loads(value)
    except (ValueError,TypeError):
        raise 输入错误('辅助原貌无法读取。') from None
    if not isinstance(raw,dict) or not raw or raw.keys()-{'对应','占位','空列'} or not all(raw.values()):
        raise 输入错误('账表说明辅助原貌内容有误。')
    mapping,marks,empty=raw.get('对应',{}),raw.get('占位',{}),raw.get('空列',[])
    if (not isinstance(mapping,dict) or not isinstance(marks,dict) or not isinstance(empty,list)
        or not all(isinstance(s,str) and s.strip() for s in [*mapping,*mapping.values(),*marks,*empty])
        or len(set(mapping.values()))!=len(mapping) or len(set(empty))!=len(empty) or set(marks)&set(empty)
        or any(not isinstance(v,list) or len(v)!=2 or not all(isinstance(s,str) for s in v)
               or not any(v) for v in marks.values())):
        raise 输入错误('辅助原貌中的对应、占位或空列不符合约定。')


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
    modes = (None,'逐笔分录') if journal else ('行标识',)
    if (meta['协议版本']!=2 or meta['来源工具']!='ledger-cleaner' or meta['主表工作表']!=kind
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
    prior=1
    targets={}
    for block,code,label,reason in data[count+len(columns):]:
        if block=='辅助原貌':
            if (not isinstance(code,str) or not code.isdecimal() or len(code)>7 or code.startswith('0')
                    or int(code)<=prior or not isinstance(label,str) or not label):
                raise 输入错误('账表说明辅助原貌行号无效、乱序或重复。')
            prior=int(code)
            核验原貌(reason)
            if expected is None:
                targets[prior]=label
            continue
        if prior!=1 or block!='科目主辅助' or not isinstance(code,str) or code<=last or not label or not reason:
            raise 输入错误('账表说明科目主辅助缺项、乱序或重复。')
        last = code
    # 写出回读已经逐行比过主表和说明。单独验收时补核两者的对应关系。
    if targets:
        index=固定角色[kind].index('科目编码')
        for n,values in enumerate(wb[kind].values,1):
            if n in targets and (len(values)<=index or targets.pop(n)!=values[index]):
                raise 输入错误(f'辅助原貌第{n}行科目与主表不符。')
        if targets:
            raise 输入错误('辅助原貌行号超出主表。')
