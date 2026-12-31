"""从原件收集可复查的标签证据。选择维度用原规则，取值只用余额本行。"""
from collections import Counter, defaultdict
import hashlib
import json
import re
from 读取账表 import 输入错误, 行会计期间, 期间格式
from 原件分户 import 括号分组
from 批量判断 import _有效对, 候选列


def 分段(row,plan):
    if not row.维度原文 or not plan.get('辅助格式'):
        return ()
    parts=括号分组(row.维度原文,row.位置,plan.get('多余右括号')=='保留',
                   plan.get('尾组内标记'),plan.get('尾组双左')=='保留')
    items=[]
    for part in parts:
        key,sep,value=part.partition('：')
        known=plan.get('位置标签','').split(',')
        label=known[len(items)] if len(known)>len(items) else ''
        items.append((key.strip(),value.strip()) if sep else (label.strip(),part))
    return tuple(items)


def 有效(value,plan):
    return bool(value.strip()) and value.strip()!=plan.get('占位') and _有效对(value)


def 范围(row):
    return row.编码[0],row.编码[3]


def 指纹(data):
    return hashlib.sha256(json.dumps(data,ensure_ascii=False,sort_keys=True).encode()).hexdigest()


def 探查(books):
    counts=Counter(b.类别 for b in books)
    if counts['余额表']!=1 or counts['序时账']>1:
        raise 输入错误('请先按方案核实单一余额来源与序时来源。')
    balance=next(b for b in books if b.类别=='余额表')
    journal=next((b for b in books if b.类别=='序时账'),None)
    if not balance.确认项.get('辅助格式'):
        raise 输入错误('探查未标注类别需要已确认原名分组的余额原件。')
    groups=defaultdict(list)
    seen=set()
    for r in balance.行:
        if r.行类型 in ('科目汇总','待核辅助','未列明辅助项目'):
            continue
        if any(k.startswith('未标注辅助') for k,_,_ in r.仅展示):
            loc=(r.位置.文件,r.位置.页,r.位置.行)
            if loc[:2]!=(balance.文件,balance.页) or loc in seen:
                raise 输入错误(f'{r.位置} 未标注辅助不在已确认页或来源重复。')
            seen.add(loc)
            parts=分段(r,balance.确认项)
            shape=tuple(label for label,_ in parts)
            groups[范围(r),shape].append((r,parts))
    scopes={key for key,_ in groups}
    evidence=defaultdict(lambda:defaultdict(list))
    labels=defaultdict(lambda:defaultdict(set))
    span=balance.期间
    if journal and 期间格式.fullmatch(span):
        for r in journal.行:
            key=范围(r)
            if key not in scopes or key[0]=='本批账套':
                continue
            if (r.位置.文件,r.位置.页)!=(journal.文件,journal.页):
                raise 输入错误(f'{r.位置} 标签来源与已确认页不符。')
            month=行会计期间(r)
            if not re.fullmatch(r'\d{4}-(?:\d{2}|AA)',month) or not span[:7]<=month<=span[8:]:
                continue
            for label,(_,name) in 候选列(r).items():
                if name and 有效(name,journal.确认项):
                    labels[key][name].add(label)
            parts=分段(r,journal.确认项)
            if not parts:
                # 独立列无明确段序，只接受单一有值的名称维度。
                parts=tuple((k,v) for k,(_,v) in 候选列(r).items() if v and 有效(v,journal.确认项))
                if len(parts)!=1:
                    continue
            tags=tuple(t for t,_ in parts)
            if not all(tags):
                continue
            values=tuple(v for _,v in parts)
            evidence[key][tags,values].append(r.位置.行)
    result=[]
    for (key,shape),items in sorted(groups.items()):
        ref=evidence[key]
        options={tags for tags,_ in ref if len(tags)==len(shape)}
        tags=next(iter(options)) if len(options)==1 else ()
        conflict=len(options)>1 or any(k and k!=t for k,t in zip(shape,tags))
        refs=[{'类别':list(t),'原值':list(v),'行号':nums} for (t,v),nums in ref.items()]
        checks=[]
        for r,parts in items:
            values=tuple(v for _,v in parts)
            hits=ref.get((tags,values),[])
            issues=[]
            # 占位不能独立证明类别，同一范围有完整带标原文时才保留其位置。
            mark=balance.确认项.get('占位')
            witnessed=hits and mark and mark==journal.确认项.get('占位')
            if (not any(有效(v,balance.确认项) for v in values) or
                    not all(有效(v,balance.确认项) or (witnessed and v==mark) for v in values)):
                issues.append('含占位或无效项')
            if not hits:
                issues.append('无同期间完整原文组合')
            if any(len(labels[key][v])>1 for v in values):
                issues.append('同名多类')
            if tags and any(labels[key][v] - {t} for t,v in zip(tags,values)):
                issues.append('位置与标签冲突')
            checks.append({'行':r.位置.行,'原文':r.维度原文,'原值':list(values),
                           '证据行':hits[:1],'依据数':len(hits),'原因':'、'.join(issues)})
        if conflict:
            for item in checks:
                item['原因']='同一范围的标签顺序冲突'
        available=sum(not c['原因'] for c in checks)
        scope=[balance.文件,balance.页,key[0],span,key[1],list(shape)]
        group={'范围':scope,'建议':list(tags) if available else [],'标签顺序':list(tags),'可核实':available,
               '明细':checks,'序时证据':refs,'冲突':conflict,
               '序时来源':[journal.文件,journal.页,journal.期间] if journal else [],
               '表头':{b.类别:b.表头指纹 for b in books if b.类别 in ('序时账','余额表')}}
        group['指纹']=指纹(group)
        group['编号']=len(result)+1
        result.append(group)
    return result


def 确认(groups,selectors,definitions):
    """按本次探查编号或完整标签序列确认，保存到原表模板以便下次重验。"""
    if not selectors and not definitions:
        raise 输入错误('须由模型选择已核实的范围或提供明确原件定义。')
    result=[]
    pending=set(selectors)
    explicit={}
    for spec in definitions:
        n,_,rest=spec.partition('=')
        tags,_,source=rest.partition('@')
        if not n.isdecimal() or not source.strip() or n in explicit:
            raise 输入错误('原件定义应为 编号=类别一,类别二@依据位置。')
        explicit[n]=(tags.split(','),source)
    if not isinstance(groups,list):
        raise 输入错误('辅助证据应为原探查清单。')
    for i,g in enumerate(groups,1):
        if (not isinstance(g,dict) or g.get('编号')!=i or
                g.get('指纹')!=指纹({k:v for k,v in g.items() if k not in ('指纹','编号')})):
            raise 输入错误('探查证据已变化，请从原件重新探查。')
        n=str(g['编号'])
        tags=g['建议']
        selected={n}.intersection(selectors)
        if tags and n not in explicit:
            label=','.join(tags)
            if '全部='+label in selectors:
                selected.add('全部='+label)
            if not label.isdecimal() and label in selectors:
                if label not in pending:
                    raise 输入错误(f'{label} 涉及多个范围，请指定编号或显式确认 全部={label}。')
                selected.add(label)
        source=''
        shape=g['范围'][-1]
        if n in explicit:
            tags,source=explicit.pop(n)
            if selected or g['冲突'] or (g['标签顺序'] and tags!=g['标签顺序']):
                raise 输入错误(f'第{n}组存在冲突，不能覆盖证据。')
        elif selected:
            pending.difference_update(selected)
        else:
            continue
        if (not tags or len(shape)!=len(tags) or len(set(tags))!=len(tags) or
                any(not t.strip() or t!=t.strip() or t in ('合同编码','辅助记录') or t.startswith('未标注辅助') or (s and t!=s)
                    for s,t in zip(shape,tags))):
            raise 输入错误(f'第{n}组没有唯一可确认的类别。')
        result.append({'范围':g['范围'],'指纹':g['指纹'],'类别':tags,'定义':source})
    if pending or explicit:
        raise 输入错误(f'未找到指定的辅助证据 {sorted(pending|explicit.keys())}。')
    return result


def 执行(books,saved):
    groups=探查(books)
    balance=next(b for b in books if b.类别=='余额表')
    rows={(r.位置.文件,r.位置.页,r.位置.行):r for r in balance.行
          if r.行类型 not in ('科目汇总','待核辅助','未列明辅助项目')}
    choices={指纹(x['范围']):x for x in saved}
    if len(choices)!=len(saved):
        raise 输入错误('同一范围重复确认辅助类别。')
    notes=[]
    expired=0
    active=[]
    for g in groups:
        chosen=choices.pop(指纹(g['范围']),None)
        if chosen and g['指纹']!=chosen['指纹']:
            expired+=1
        elif chosen:
            active.append(chosen)
        for c in g['明细']:
            r=rows[(*g['范围'][:2],c['行'])]
            reason=c['原因'] or '尚未确认'
            mapping={}
            if chosen:
                tags=chosen['类别']
                source=chosen['定义']
                if g['指纹']!=chosen['指纹']:
                    reason='原件范围或证据变化，确认失效'
                elif (g['冲突'] or (not source and tags!=g['建议']) or
                      (g['标签顺序'] and tags!=g['标签顺序']) or
                      any(t!=s for s,t in zip(g['范围'][-1],tags) if s)):
                    reason='类别与证据冲突'
                elif not c['原因'] or (source and c['原因']=='无同期间完整原文组合'):
                    if len(tags)!=len(c['原值']) or len(set(tags))!=len(tags):
                        raise 输入错误(f'{r.位置} 标签数或顺序不符。')
                    for i,(label,existing) in enumerate(zip(tags,g['范围'][-1]),1):
                        if existing:
                            continue
                        if label in r.原列 or label in r.维度项 or not label or label.startswith('未标注辅助'):
                            raise 输入错误(f'{r.位置} 已有同名维度或确认标签无效。')
                        mapping[label]=f'未标注辅助{i}'
                    proof=source or (f'{g["序时来源"][0]} / {g["序时来源"][1]} 第{c["证据行"][0]}行'
                                     f'，共{c["依据数"]}行，完整行号见探查第{g["编号"]}组序时证据')
                    reason='，'.join(f'{k}为{t}' for t,k in mapping.items())+'；依据 '+proof
            r.位置类别=mapping
            notes.append((r.位置.行,r.编码[0],r.编码[3],reason))
    total=len(notes)
    for lost in choices.values():
        file,page,co,period,code,shape=lost['范围']
        notes.append((None,co,code,f'原确认失效，范围已消失 {file} / {page} / {period} / {len(shape)}段'))
    balance.类别记录=notes
    print(f'未标注余额 {total} 行，核实 {sum(bool(getattr(r,"位置类别",{})) for r in rows.values())} 行，证据失效 {expired} 组，范围已消失 {len(choices)} 组。')
    return active


def 摘要(groups):
    stats=Counter()
    for g in groups:
        _,_,co,span,code,shape=g['范围']
        label=','.join(g['建议']) or '暂不归类'
        stats[label]+=g['可核实']
        print(g['编号'],co,span,code,len(shape),'段',label,g['可核实'],'/',len(g['明细']))
    print('可核实的原文组合',json.dumps(stats,ensure_ascii=False))
