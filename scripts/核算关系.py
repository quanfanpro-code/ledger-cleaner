"""先在同一账簿、同一期间内确认行性质，再用合并后的完整目录确认上级。"""
from collections import defaultdict
from dataclasses import replace
from 读取账表 import 输入错误
from 批量判断 import 自带候选


def 求和(rows):
    return tuple(map(sum,zip(*(r.金额 for r in rows)))) if rows else (0,0,0,0)


def 有对象(r):
    if r.原始组合:
        return bool(自带候选(r))
    return bool(r.仅展示 and any(a or b for _,a,b in r.仅展示) or
                any(any(v) for v in r.维度项.values()) or
                any(any(v) for v in r.原列.values()) or
                r.辅助记录 and any(r.辅助记录[1:]) or
                r.维度原文 and not r.维度项 and not r.占位原值)


def 分组(rows,rule):
    parts=defaultdict(list)
    for r in rows:
        if rule:
            tags=set(r.维度项) or {r.维度原文}
            hits=[k for k,v in rule.items() if tags and tags<=set(v)]
            if len(hits)!=1:
                raise 输入错误(f'{r.位置} 辅助行须且只能属于一个可加范围，命中{hits}。')
            r.维度组=hits[0]
        else:
            r.维度组='组合'
        parts[r.维度组].append(r)
    return parts


def 识别分户余额(book,precision=2):
    rules=getattr(book,'行规则',{})
    rule=rules.get('分组',{})
    if not isinstance(rule,dict) or any(not isinstance(k,str) or not k.strip() or not isinstance(v,list)
        or not v or not all(isinstance(t,str) and t for t in v) for k,v in rule.items()):
        raise 输入错误('维度分组应提供组名和对应的非空维度清单。')
    if not set(rules)<={'全为明细','分组','空维度控制','名称分隔','仅末级','小计列值','单行科目'}:
        raise 输入错误('存在不支持的行规则。')
    if rules.get('全为明细') and rules.get('空维度控制'):
        raise 输入错误('全为明细与空维度控制不能同时使用。')
    groups=defaultdict(list)
    for r in book.行:
        groups[r.编码[0],r.编码[3]].append(r)
    result=[]
    controls=defaultdict(list)
    for (org,code),rows in groups.items():
        marked=[r for r in rows if r.合计原文 or r.科目级次 is not None]
        if rules.get('全为明细'):
            if marked:
                raise 输入错误(f'{marked[0].位置} 声明纯明细但存在科目控制行。')
            parts=分组(rows,rules.get('分组'))
            totals={求和(group) for group in parts.values()}
            if len(totals)!=1:
                raise 输入错误(f'{rows[0].位置} 各完整维度无法独立核平。')
            main=replace(rows[0],金额=totals.pop(),原始组合='',维度原文='',维度项={},原列={},辅助记录=(),
                         仅展示=(),占位原值=(),辅助指定=('','',''),来源位置=())
            main.合成=True
            components=[]
            for group in parts.values():
                if all(getattr(r,'原始六列',None) for r in group):
                    components.append(tuple(map(sum,zip(*(r.原始六列 for r in group)))))
            if len(set(components))>1:
                raise 输入错误(f'{rows[0].位置} 完整分组双边余额不一致，不能合成。')
            main.原始六列=components[0] if components else None
        else:
            if not marked:
                if len(rows)==1 and not 有对象(rows[0]) and not rows[0].占位原值 and (
                    rules.get('单行科目') or not {'维度组合','合并辅助'}.intersection(book.字段)):
                    marked=rows
                elif rules.get('空维度控制') or book.集团控制:
                    marked=[r for r in rows if not (r.维度原文 or 有对象(r) or r.占位原值)]

            if len(marked)>1 and not any(r.合计原文 or r.科目级次 is not None for r in marked) and rules.get('空维度控制') and any(有对象(r) for r in rows):
                # 已确认该版式每组必有空维度控制行。候选还须与包含具名对象的完整分解逐项相等。
                totals=求和(rows)
                marked=[r for r in marked if tuple(2*v for v in r.金额)==totals]
            if len(marked)>1 and not any(any(r.原始六列 or r.金额) for r in rows) and not any(r.合计原文 for r in rows):
                if any(owner==org and child.startswith(code) and child!=code for owner,child in groups):
                    raise 输入错误(f'{rows[0].位置} 重复全零行可能是上级，请核实。')
                for r in rows:
                    book.合计.append((r.位置.行,'全零重复行，身份未定，保留原件行号，不参与金额'))
                continue
            if len(marked)!=1:
                raise 输入错误(f'{rows[0].位置} 科目{code}有{len(marked)}个有依据的控制行，请确认合计范围或纯明细版式。')
            main=marked[0]
            parts=分组([r for r in rows if r is not main],rules.get('分组'))
        main.行类型='科目汇总'
        controls[code].append(main)
        result.append(main)
        for label,group in parts.items():
            if 求和(group)!=main.金额:
                if not main.合计原文 and main.科目级次 is None:
                    raise 输入错误(f'{main.位置} {label}明细不符，不能确认空对象行为汇总。')
                book.警示.append((main.位置,'辅助未核平',label+'仅列原始明细，不补差'))
            for r in group:
                r.行类型='辅助明细' if 有对象(r) else '未列明辅助项目'
                r.科目级次=None
                if not 有对象(r):r.辅助指定=('','','')
                result.append(r)
    seen=set()
    for pos,code,amount in book.集团控制:
        if code in seen or not controls[code] or 求和(controls[code])!=amount:
            raise 输入错误(f'{pos} 无法确认集团控制范围。')
        seen.add(code)
    if seen and not any(any(求和(controls[k])) for k in seen):
        raise 输入错误('没有非零集团控制数。')
    book.行=result


def 建立目录(rows,rules=None):
    rules=rules or {}
    sep=rules.get('名称分隔','\\')
    accounts={}
    names=defaultdict(list)
    for r in rows:
        if r.行类型!='科目汇总':continue
        org=(r.编码[0],r.账簿名称,r.期间 or r.年份)
        code=r.编码[3]
        if (org,code) in accounts:
            raise 输入错误(f'{r.位置} 科目{code}存在多个汇总。')
        accounts[org,code]=r
        names[org,r.名称.get(4,'')].append(code)
    parents={}
    for (org,code),r in accounts.items():
        title=r.名称.get(4,'')
        prefix,token,_=title.rpartition(sep)
        hits=names[org,prefix] if token else []
        if len(hits)>1:hits=[p for p in hits if code.startswith(p)]
        if len(hits)>1:raise 输入错误(f'{r.位置} 同名上级不唯一。')
        parent=hits[0] if hits else ''
        if not parent and not token:
            for n in range(len(code)-1,0,-1):
                candidate=accounts.get((org,code[:n]))
                if not candidate:continue
                if code[n] in '.-．－/' or (r.科目级次 is not None and candidate.科目级次 is not None and
                                       candidate.科目级次+1==r.科目级次):
                    parent=code[:n]
                break
        if rules.get('仅末级'):parent=''
        r.直接上级=parent
        r.父状态='有上级' if parent else ('未知' if token or rules.get('仅末级') or (r.科目级次 or 0)>1 else '根')
        r.级次依据=getattr(r,'级次依据','原级次' if r.科目级次 is not None else '仅末级' if r.父状态=='未知' else '确认关系推定')
        r.末级=True
        parents[org,code]=parent
    done=set()
    for key in accounts:
        chain=[]
        while key not in done:
            if key in chain:raise 输入错误(f'{key[1]} 上级关系成环。')
            chain.append(key)
            if not parents[key]:break
            key=key[0],parents[key]
        for k in reversed(chain):
            r=accounts[k]
            p=accounts.get((k[0],parents[k]))
            if p:
                if r.科目级次 is not None and p.级次依据=='原级次' and p.科目级次+1!=r.科目级次:
                    raise 输入错误(f'{r.位置} 级次与直接上级矛盾。')
                p.末级=False
                r.根=p.根
                r.展示级次=p.展示级次+1
            else:
                r.根=k[1] if r.父状态=='根' else ''
                r.展示级次=1 if r.根 else 0
            if r.级次依据!='原级次':r.科目级次=r.展示级次
            done.add(k)
    return accounts
