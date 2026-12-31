"""按模型确认的原件结构读取。没有确认的含义不从其他字段推断。"""
from collections import Counter, defaultdict
from datetime import date
import json
import re
from openpyxl.utils.cell import coordinate_to_tuple, column_index_from_string
from 读取账表 import 输入错误, 文本, 规范, 有值

参数 = {'月作期间','年份格','账簿清单','编号格式','账簿累计','上级汇总','科目合计','辅助格式','占位',
      '多余右括号','尾组内标记','尾组双左','一级路径','按账簿','位置标签'}
配套 = '科目辅助余额表'


def 检查(name, plan):
    fields = plan['列']
    kind = plan['类型']
    if not all(isinstance(plan[k],str) and plan[k].strip() for k in 参数 & plan.keys()):
        raise 输入错误(f'{name} 新增确认项须填非空文本。')
    if '月作期间' in plan and (plan['月作期间']!='是' or '日' not in fields or '期间' in fields):
        raise 输入错误(f'{name} 月作期间仅用于分列日期且无单独期间列的原件。')
    if '日' in fields or '年份格' in plan:
        if (kind!='序时账' or not {'月','日'}<=fields.keys() or '日期' in fields or
                len({'年','年度'} & fields.keys())+int('年份格' in plan)!=1 or plan.get('凭证续行')):
            raise 输入错误(f'{name} 分列日期请确认唯一年份来源及月、日两列，不与完整日期或续行混用。')
    if {'账簿清单','编号格式'} & plan.keys() and '按账簿' not in plan:
        raise 输入错误(f'{name} 账簿清单或编号格式须明确按账簿=是。')
    if '账簿清单' in plan and '编号格式' not in plan:
        raise 输入错误(f'{name} 须确认账簿清单编号格式。')
    if plan.get('编号格式') not in (None,'数字','字母数字') or plan.get('按账簿') not in (None,'是'):
        raise 输入错误(f'{name} 请确认编号格式为数字或字母数字，分账簿时写按账簿=是。')
    if '按账簿' in plan and not {'账簿名称','公司'} & fields.keys():
        raise 输入错误(f'{name} 按账簿需提供实际名称列。')
    if '账簿编号' in fields and '按账簿' not in plan:
        raise 输入错误(f'{name} 账簿编号列须与按账簿=是一起确认。')
    if plan.get('辅助格式') not in (None,'原名分组') or (
            '辅助格式' in plan and not {'维度组合','合并辅助'} & fields.keys()):
        raise 输入错误(f'{name} 原名分组需指定同格辅助列。')
    if any(plan.get(k) not in (None,'保留') for k in ('尾组双左','多余右括号')) or (
            ({'多余右括号','位置标签','尾组内标记','尾组双左'} & plan.keys()) and '辅助格式' not in plan):
        raise 输入错误(f'{name} 请核实原名分组的处理方式。')
    if '一级路径' in plan and (kind!='序时账' or not re.fullmatch('[1-9][0-9]?',plan['一级路径'])
                          or {'一级编码','一级科目'} & fields.keys()):
        raise 输入错误(f'{name} 一级路径须指定已核实的一级编码位数。')
    if {'账簿累计','上级汇总','科目合计'} & plan.keys() and kind not in ('余额表',配套):
        raise 输入错误(f'{name} 汇总标志仅用于余额。')
    limited=参数-{'占位'} if plan.get('读取')=='专用格式' else 参数
    if (limited & plan.keys() or '日' in fields or kind==配套) and (plan.get('读取')=='专用格式' or '组合' in fields):
        raise 输入错误(f'{name} 分列原件确认项不可用于其他读取方式。')


def 表头格(raw, ref, pos):
    if re.fullmatch('[a-zA-Z]{1,3}[1-9][0-9]*',ref):
        i,j=coordinate_to_tuple(ref.upper())
        if i<=len(raw) and j<=len(raw[i-1]) and 文本(raw[i-1][j-1]):
            return 文本(raw[i-1][j-1])
    raise 输入错误(f'{pos} 表头 {ref} 为空或越界。')


def 年月日(year,month,day,pos):
    parts = 文本(year).removesuffix('年'),文本(month),文本(day)
    if len(parts[0])==4 and all(v.isdecimal() for v in parts):
        try:
            return date(*map(int,parts))
        except ValueError:
            pass
    raise 输入错误(f'{pos} 无效分列日期 {parts}。')


def 清单(raw,style,pos):
    result,reverse={},{}
    pattern = r'([0-9]+)([^0-9].*)' if style=='数字' else r'([0-9A-Za-z]+)([^0-9A-Za-z].*)'
    for part in re.split('[,，;；\n]',raw):
        match = re.fullmatch(pattern,part.strip())
        if not match:
            raise 输入错误(f'{pos} 无法分开账簿编号和全名 {part}。')
        code,name=map(str.strip,match.groups())
        if not name or result.setdefault(name,code)!=code or reverse.setdefault(code,name)!=name:
            raise 输入错误(f'{pos} 账簿编号或名称冲突 {part}。')
    return result


def 括号分组(raw,pos,keep=False,marker=None,double=False):
    raw=raw.rstrip()
    start=depth=0
    for i,ch in enumerate(raw):
        if ch=='【':
            if not depth:
                start=i+1
            depth+=1
        elif ch=='】':
            depth-=1
            if depth==0:
                end=i+1
                if keep:
                    while end<len(raw) and raw[end]=='】':
                        end+=1
                if not raw[start:i].strip():
                    raise 输入错误(f'{pos} 空辅助组。')
                yield raw[start:end-1]
            elif depth<0:
                if not keep or not i or raw[i-1]!='】':
                    raise 输入错误(f'{pos} 未配对右括号。')
                depth=0
        elif not depth and not ch.isspace():
            raise 输入错误(f'{pos} 辅助组外有原文。')
    if depth==1 and (marker or double) and raw.endswith('】'):
        # 仅在最后一个组的内层标记已核实且没有其他组边界时，原样取外框内文。
        part=raw[start:-1]
        if double and re.fullmatch(r'[^【】：:]+：【【[^【】：:]+】[^【】：:]+',part):
            yield part
            return
        if marker and re.fullmatch(r'[^【】：:]+：[^【】：:]+【'+re.escape(marker)+r'：[^【】：:]+',part):
            yield part
            return
    if depth:
        raise 输入错误(f'{pos} 辅助括号不完整。')


def 读辅助(row,plan):
    """未标注的序号只用于展示原位置，绝不进入候选。"""
    if plan.get('辅助格式'):
        row.按组展示=True
        mapping=plan.get('位置标签','').split(',')
        found={}
        for i,part in enumerate(括号分组(row.维度原文,row.位置,plan.get('多余右括号')=='保留',plan.get('尾组内标记'),plan.get('尾组双左')=='保留'),1):
            label,sep,name=part.partition('：')
            if not sep:
                label=mapping[i-1] if i<=len(mapping) else ''
                name=part
                if not label:
                    row.仅展示+=((f'未标注辅助{i}','',name),)
                    continue
            label,name=label.strip(),name.strip()
            if (not label or label in found or label in row.原列 or
                    re.fullmatch('未标注辅助[0-9]+',label) or label in ('合同编码','辅助记录')):
                raise 输入错误(f'{row.位置} 辅助组名为空、重复或与已有列冲突 {part}。')
            found[label]=('',name)
        row.维度项=found
    mark=plan.get('占位')
    if not mark:
        return
    def clean(label,pair):
        row.占位原值+=((label,*(x if x==mark else '' for x in pair)),)
        return tuple('' if x==mark else x for x in pair)
    if row.仅展示:
        row.仅展示=tuple((k,*clean(k,(c,n))) if mark in (c,n) else (k,c,n) for k,c,n in row.仅展示)
    for pairs in (row.原列,row.维度项):
        for label,pair in pairs.items():
            if mark in pair:
                pairs[label]=clean(label,pair)
                if not any(pairs[label]) and label!='辅助记录':
                    row.仅展示+=((label,'',''),)
    if row.辅助记录:
        label,*pair=row.辅助记录
        if mark in pair:
            row.辅助记录=(label,*clean(label,pair))


def 维度顺序(d):
    position=re.fullmatch(r'未标注辅助([0-9]+)',d)
    return (0 if d=='部门' else 1 if d=='项目' else 2,
            ('未标注辅助',int(position[1])) if position else (d,0))


def 登记账簿(book,plan,row,identifier):
    if '按账簿' not in plan:
        return
    name=row.账簿名称 if '账簿名称' in book.字段 else row.名称.get(1)
    if not 有值(name):
        raise 输入错误(f'{row.位置} 缺少账簿名称。')
    code=identifier('账簿编号')
    if '编号格式' in plan and '账簿清单' not in plan and not code:
        name,code=next(iter(清单(name,plan['编号格式'],row.位置).items()))
    if '账簿编号' in book.字段 and not code:
        raise 输入错误(f'{row.位置} 缺少指定的账簿编号。')
    if code and book.编号表.setdefault(name,code)!=code:
        raise 输入错误(f'{row.位置} 账簿名称对应不同编号。')
    if '账簿名称' in book.字段:
        owner=(row.编码[0],row.名称.get(1))
        if book.归属.setdefault(name,owner)!=owner:
            raise 输入错误(f'{row.位置} 同一账簿归属不一致。')
    else:
        row.名称[1]=name
    row.编码=(name,*row.编码[1:])
    row.名称作标识=True


def 统一账簿(books):
    ids,reverse,owners={},{},{}
    for b in books:
        for name,code in b.编号表.items():
            if ids.setdefault(name,code)!=code or reverse.setdefault(code,name)!=name:
                raise 输入错误(f'{b.文件} 账簿对应关系冲突 {code} {name}。')
        for name,owner in b.归属.items():
            if owners.setdefault(name,owner)!=owner:
                raise 输入错误(f'{b.文件} 账簿 {name} 的所属公司不一致。')
    for b in books:
        names={r.编码[0] for r in b.行}
        print(f'{b.文件} {b.期间} 实际 {len(names)} 户，{len(b.行)} 行，控制行 {len(b.分户控制)}。')
        if b.确认项.get('账簿清单'):
            for row in b.行:
                if row.编码[0] not in b.编号表:
                    raise 输入错误(f'{row.位置} 账簿 {row.编码[0]} 不在确认清单。')
    return ids


def 核控制(book):
    if not book.分户控制:
        return
    groups=defaultdict(list)
    for r in book.行:
        if r.末级 and r.行类型 in ('','科目汇总'):
            groups[r.编码[0]].append(r)
    seen=set()
    for pos,company,code,path,amounts in book.分户控制:
        key=company,code
        rows=groups[company]
        if code:
            rows=[r for r in rows if r.编码[3]!=code and r.编码[3].startswith(code)
                  and r.名称.get(4,'').startswith(path+'\\')]
        if not rows or key in seen or tuple(map(sum,zip(*(r.金额 for r in rows))))!=amounts:
            raise 输入错误(f'{pos} {company} {code} 控制范围不唯一或四项金额不符。')
        seen.add(key)
        book.合计.append((pos.行,f'{company} {code or "账簿"} 核实四项控制数，未重复计入'))


def 配套归并(primary,detail):
    """按明确配套关系使用科目原数，保留配套表的顺序和两份位置。"""
    if not primary.期间 or primary.期间!=detail.期间:
        raise 输入错误('两份配套余额须有一致的已核实期间。')
    def key(r):
        return r.编码[0],r.编码[3]
    accounts={}
    for row in primary.行:
        if (key(row) in accounts or row.行类型 not in ('','科目汇总') or
                row.辅助记录 or row.维度原文 or any(any(p) for p in row.原列.values())):
            raise 输入错误(f'{row.位置} 普通余额须为同户同科目唯一科目行。')
        accounts[key(row)]=row
    groups=defaultdict(list)
    for r in detail.行:
        if key(r) not in accounts:
            raise 输入错误(f'{r.位置} 配套明细找不到相同账簿和编码的原科目。')
        groups[key(r)].append(r)
    result=[]
    for k in dict.fromkeys([*groups,*accounts]):
        src=accounts[k]
        group=groups[k]
        parents=[r for r in group if r.合计原文 or r.科目级次 is not None]
        if not parents and len(group)==1 and getattr(detail,"行规则",{}).get("单行科目") and not (group[0].占位原值 or group[0].维度项 or group[0].维度原文 or group[0].辅助记录
                or any(any(v) for v in group[0].原列.values()) or group[0].仅展示):
            parents=group
        if len(parents)>1:
            raise 输入错误(f'{src.位置} 配套表有多个科目合计。')
        if (len(group)==1 and not parents and not getattr(detail,'行规则',{}).get('全为明细') and
                not (group[0].维度原文 or group[0].辅助记录 or group[0].占位原值 or group[0].维度项 or
                     any(any(v) for v in group[0].原列.values()) or group[0].仅展示)):
            raise 输入错误(f'{group[0].位置} 配套表单行缺少对象，须确认是科目还是明细。')
        parent=parents[0] if parents else src
        if parent.金额!=src.金额 or (parent.科目级次 is not None and src.科目级次 is not None
                               and parent.科目级次!=src.科目级次):
            raise 输入错误(f'{parent.位置} 与 {src.位置} 的科目金额或级次不符。')
        if parent is not src:
            parent.来源位置=(parent.位置,src.位置)
        parent.金额=src.金额
        parent.原始六列=src.原始六列 or parent.原始六列
        parent.科目级次=src.科目级次 if src.科目级次 is not None else parent.科目级次
        parent.行类型='科目汇总'
        result.append(parent)
        children=[r for r in group if r is not parent]
        for r in group:
            if r.名称.get(4) and src.名称.get(4) and 规范(r.名称[4])!=规范(src.名称[4]):
                raise 输入错误(f'{r.位置} 与 {src.位置} 的科目名称不符。')
        from 核算关系 import 分组,求和
        for label,parts in 分组(children,getattr(detail,'行规则',{}).get('分组')).items():
            if 求和(parts)!=src.金额:
                detail.警示.append((src.位置,'辅助未核平',label+'仅保留原行，不补差'))
        for r in children:
            r.行类型='辅助明细'
            r.科目级次=None
        result.extend(children)
    detail.源行数=len(detail.行)
    detail.行=result
    detail.配套主表=primary


def 探查(rows,columns,start,labels=()):
    try:
        first=int(start)
        cols=[column_index_from_string(c)-1 for c in columns.split(',')]
        if not 1<=first<=1048576 or max(cols)>=16384:
            raise ValueError
    except ValueError:
        raise 输入错误('请提供列字母和数据首行号。')
    counts=Counter()
    samples={}
    prior=None
    pending=[]
    for i,row in enumerate(rows(min_row=first),first):
        values=tuple(文本(row[c].value) if c<len(row) else '' for c in cols)
        if labels:
            for sample in pending:
                sample.append(values)
            pending=[]
            for label in labels:
                if any(v.endswith(label) for v in values):
                    counts[label]+=1
                    if label not in samples:
                        samples[label]=[i,prior,values]
                        pending.append(samples[label])
            prior=values
        else:
            counts[values]+=1
            samples.setdefault(values,i)
    for key,n in counts.items():
        print(json.dumps([key,n,samples[key]],ensure_ascii=False))
    print(f'共 {len(counts)} 种，含空白与页脚。')


def 格式证据(raw):
    if re.search(r'[:：]\s*~\s*(?:】|$)',raw) or raw=='~':
        yield '含占位样例'
    if raw.startswith('【'):
        try:
            items=list(括号分组(raw,''))
        except 输入错误:
            if '：【【' in raw:
                yield '内层连续左括号'
            elif raw.count('【')>raw.count('】'):
                yield '缺右括号'
            elif raw.count('【')<raw.count('】'):
                yield '多余右括号'
            else:
                yield '括号或分隔异常'
            return
        if len(items)>1:
            yield '多组'
        if any('【' in s for s in items):
            yield '嵌套'
        if any('：' not in s and ':' not in s for s in items):
            yield '无标签'


def 归档(folders,target,safe):
    from openpyxl import load_workbook
    from 批量判断 import 输入指纹
    from shutil import copyfileobj
    if not target or target.exists():
        raise 输入错误('请指定尚不存在的归档输出目录。')
    tasks={}
    codes,names={},{}
    for folder in folders:
        reports=list(folder.glob('*_清洗核对.xlsx'))
        if len(reports)!=1:
            raise 输入错误(f'{folder} 须含唯一年度核对表。')
        wb=load_workbook(reports[0],read_only=True,data_only=True)
        try:
            if '分户目录' not in wb.sheetnames:
                raise 输入错误(f'{folder} 缺少已核实的分户目录。')
            rows=iter(wb['分户目录'].values)
            header=next(rows)
            if header[4:6]!=('账簿编号','账簿全名'):
                raise 输入错误(f'{folder} 无账簿映射。')
            for row in rows:
                _,sub,j,b,code,name,*_=row
                if (not name or (sub and (folder/sub).resolve().parent!=folder.resolve())
                        or (code and (codes.setdefault(code,name)!=name or names.setdefault(name,code)!=code))):
                    raise 输入错误(f'{folder} 目录或账簿对应关系异常 {name}。')
                base=safe(f'{code}_{name}' if code else name)
                for kind,n in [('序时账',j),('科目余额表',b)]:
                    files=list((folder/(sub or '')).glob('*_'+kind+'.xlsx'))
                    if len(files)!=int(n is not None):
                        raise 输入错误(f'{folder} {name} {kind} 与分户目录不符。')
                    if files:
                        src=files[0]
                        year=src.name.split('_')[0]
                        dest=target/base/f'{year}_{base}_{kind}.xlsx'
                        if dest in tasks or not re.fullmatch(r'[0-9年到至\-]+',year):
                            raise 输入错误(f'归档重名或年度不明确 {dest}。')
                        tasks[dest]=src
        finally:
            wb.close()
    if not tasks:
        raise 输入错误('未找到可归档的分户账表。')
    target.mkdir(parents=True)
    for dest,src in tasks.items():
        dest.parent.mkdir(exist_ok=True)
        with src.open('rb') as a,dest.open('xb') as b:
            copyfileobj(a,b)
        if 输入指纹([src])!=输入指纹([dest]):
            raise 输入错误(f'{dest} 归档副本校验失败。')
    print(f'按主体归档 {len(tasks)} 份，逐份校验一致。')
