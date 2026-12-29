"""同一次清洗中交接候选证据和判断。只交换本批数据，不保存解析后的账套。"""
from collections import Counter, defaultdict
from decimal import Decimal
import re
import hashlib
import json
from time import monotonic, sleep
from uuid import uuid4

from 读取账表 import 输入错误, 有值, 规范
from 接入专用格式 import 余额维度选择
from 辅助选择 import 选择标签, 角色名, 科目路径, 判断键, 本户


def 输入指纹(paths):
    result = []
    for path in paths:
        if path:
            with path.open('rb') as stream:
                result.append(hashlib.file_digest(stream,'sha256').hexdigest())
    return result


def 候选列(row):
    配套 = getattr(row, '配套候选', None)
    return dict(配套) if 配套 is not None else 自带候选(row)


def 自带候选(row):
    if getattr(row,'原始组合',''):
        result = {}
        for i,label in {3:'部门',5:'子科目',6:'产品',7:'项目',8:'往来',9:'银行'}.items():
            pair = (row.编码[i-1],row.名称.get(i,''))
            if i == 7 and (str(pair[0]).strip() == '9999' or row.名称.get(i) == '重分类-项目段'):
                continue
            if 有值(pair[0]) or 有值(pair[1]):
                result[label] = pair
        return result
    if not getattr(row,'原列',None) and not getattr(row,'辅助记录',None):
        return dict(getattr(row,'维度项',{}))
    result = {k:v for k,v in (getattr(row,'原列',None) or {}).items()
              if k not in ('合同编码','辅助记录')}
    if '合同编码' in getattr(row,'原列',{}) and (getattr(row,'判断科目','') or row.名称.get(4,'')).startswith(
            ('租赁负债','使用权资产','长期应收','长期应付','合同资产','合同负债')):
        result['合同'] = row.原列['合同编码']
    def 合并(label,pair):
        if label not in result:
            result[label] = pair
            return
        before = result[label]
        if any(_有效对(x) and _有效对(y) and 规范(x)!=规范(y) for x,y in zip(before,pair)):
            raise 输入错误(f'{row.位置} 同一维度「{label}」的编码或名称冲突。')
        result[label] = tuple(x if _有效对(x) else y for x,y in zip(before,pair))
    for label,pair in (getattr(row,'维度项',None) or {}).items():
        合并(label,pair)
    aux = getattr(row,'辅助记录',None)
    if aux and aux[0]:
        合并(aux[0],aux[1:])
    return result


占位值 = {'-','--','—','——','/','\\','无','空','（空）','(空)','暂无','n/a','null','none'}


def _有效对(pair):
    values = pair if isinstance(pair,(list,tuple)) else (pair,)
    return any(有值(x) and str(x).strip().lower() not in 占位值 for x in values)


def 合同标识(row):
    ids = {row.合同} if 有值(row.合同) else set()
    if row.原始组合 and '合同' in row.名称.get(7,'') and 有值(row.编码[6]) and row.编码[6]!='9999':
        ids.add(row.编码[6])
    pairs = list(候选列(row).items())
    pairs.extend((k,(c,n)) for k,c,n,_ in getattr(row,'配套证据',()))
    for k,v in pairs:
        if 角色名(row.辅助角色.get(k,k))=='合同' and _有效对(v):
            if 有值(v[0]):
                ids.add(v[0])
            elif k in ('合同编号','合同编码') and 有值(v[1]):
                ids.add(v[1])
    if len(ids)>1:
        raise 输入错误(f'{row.位置} 借款合同不唯一。')
    return next(iter(ids),'')


def _十段配对(row, source):
    """十段银行/借款配对仅在原组合含真实银行、往来贷款行、合同利息或存款子科目时保留。"""
    if source not in (5,9,'loan','interest'):
        return False
    编码, 名称 = row.编码, row.名称
    if source in ('loan','interest'):
        if any(w in 名称.get(8,'') for w in ('银行','信用社','信用合作','财务有限','财务公司')):
            return True
        return source=='interest' and '合同' in 名称.get(7,'') and 有值(编码[6]) and 编码[6]!='9999'
    return source == 5 and _有效对((编码[4],名称.get(5,'')))


def 行候选(row, rule, title):
    if getattr(row,'本金匹配',None):
        return ()
    items = 候选列(row)
    valued = {k:v for k,v in items.items() if k and _有效对(v)}
    if '银行账号' in valued:
        valued.pop('银行',None)
    if getattr(row,'原始组合','') and _十段配对(row,rule[1] if rule else None):
        return ()
    title = getattr(row,'判断科目',None) or '-'.join(科目路径(row.编码[3],title))
    objects = defaultdict(set)
    for label,c,n,_ in getattr(row,'配套证据',()):
        objects[label].add((c,n))
    return 选择标签(valued,title,rule,valued,getattr(row,'辅助角色',None),objects)


def 行有效规则(row, rules):
    company,code = row.编码[0],row.编码[3]
    if row.行类型 == '待核辅助':
        return None
    title = row.名称.get(4,'')
    cands = 行候选(row,本户(rules,(company,code)),title)
    if not cands:
        return None
    return 行规则(row,rules,title,cands)


def 行规则(row, rules, title, cands=None):
    company,code = row.编码[0],row.编码[3]
    rule = 本户(rules,(company,code))
    if cands is None:
        cands = 行候选(row,rule,title)
    if not cands:
        return rules.get((company,code),rule)
    if len(cands)==1:
        label = cands[0]
        return label,'维度:'+label,'本行实取'
    decision = rules.get(判断键(company,code,cands,getattr(row,'辅助角色',{})))
    if not decision:
        return (rule[0] if rule else '待判断','维度待核','本行多候选待交接')
    if len(decision)==4 and isinstance(decision[2],dict):
        return decision[2].get(getattr(row,'判断序号',''),decision)
    return decision


def _事项键(item):
    if '候选元组' in item and item['候选元组'] is not None:
        return 判断键(item['公司'],item['科目编码'],item['候选元组'],item.get('角色',{}))
    return item['公司'],item['科目编码']


def _证据明细(rows, precision):
    evidence = {}
    for book,row in rows:
        period = row.期间 or book.期间 or row.年份
        stats = evidence.setdefault((book.类别,period),
            {'表种':book.类别,'期间':period,'总行数':0,'多候选行数':0,'维度':{}})
        stats['总行数'] += 1
        stats.setdefault('明细摘要',hashlib.sha256()).update(json.dumps(
            [候选列(row),getattr(row,'辅助角色',{}),row.金额,row.摘要,row.合同,row.判断科目,row.日期,row.凭证,row.行号,getattr(row,'配套证据',())],
            sort_keys=True,ensure_ascii=False,default=str).encode('utf-8'))
        hits = 0
        for label,pair in 候选列(row).items():
            if not _有效对(pair):
                continue
            hits += 1
            rec = stats['维度'].setdefault(label,{'行数':0,'借方':0,'贷方':0,
                     '样例':list(pair),'位置':str(row.位置)})
            parts = [(c,n,amount) for k,c,n,amount in getattr(row,'配套证据',()) if k==label]
            objects = [(c,n) for c,n,_ in parts]
            for obj in objects or [tuple(pair)]:
                rec.setdefault('对象',set()).add(obj)
                if len(rec.setdefault('示例',[])) < 4 and list(obj) not in rec['示例']:
                    rec['示例'].append(list(obj))
            rec['角色'] = 角色名(getattr(row,'辅助角色',{}).get(label) or label)
            rec['行数'] += 1
            amount = tuple(map(sum,zip(*(v for _,_,v in parts)))) if parts else row.金额
            debit,credit = amount if len(amount)==2 else amount[1:3]
            if len(row.金额)==2:
                for side,v in zip(('对应分录借方','对应分录贷方'),row.金额):
                    rec[side] = rec.get(side,0)+v
            rec['借方'] += debit
            rec['贷方'] += credit
        stats['多候选行数'] += hits>1
    for stats in evidence.values():
        stats['明细摘要'] = stats['明细摘要'].hexdigest()
        for rec in stats['维度'].values():
            rec['对象数'] = len(rec.pop('对象'))
            rec['覆盖率'] = f"{rec['行数']/stats['总行数']:.2%}"
            if '对应分录借方' in rec:
                for side in ('借方','贷方'):
                    rec['未覆盖'+side] = rec['对应分录'+side]-rec[side]
            for side in ('借方','贷方','对应分录借方','对应分录贷方','未覆盖借方','未覆盖贷方'):
                if side not in rec:
                    continue
                value = rec[side]
                whole,part = divmod(abs(value),10**precision)
                rec[side] = ('-' if value<0 else '')+str(whole)+(f'.{part:0{precision}d}' if precision else '')
    return list(evidence.values())


def 汇集疑点(books, rules, names, precision):
    grouped = defaultdict(list)
    for book in books:
        if book.类别 in ('核算项目明细表','核算项目余额表'):
            continue
        for row in book.行:
            key = row.编码[0],row.编码[3]
            if (not 本户(rules,key) or (row.行类型 == '科目汇总' and not (row.末级 and (row.维度项 or row.原列)))
                    or (row.行类型 == '辅助明细' and row.辅助记录 and book.补充核对 is not None)):
                continue
            cands = 行候选(row,本户(rules,key),本户(names,key))
            if len(cands)>1:
                grouped[判断键(*key,cands,row.辅助角色)].append((book,row))
    items = []
    for key,rows in sorted(grouped.items()):
        company,code,cands = key[:3]
        title,source = 本户(rules,(company,code))[:2]
        details = []
        for book,row in rows:
            if book.类别!='序时账':
                continue
            row.判断序号 = str(len(details)+1)
            details.append({'序号':row.判断序号,'位置':str(row.位置),'凭证':row.凭证,
                            '期间':row.期间,'摘要':row.摘要,'候选':候选列(row),
                            '配套对象':[(k,c,n) for k,c,n,_ in getattr(row,'配套证据',())]})
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':本户(names,(company,code)),
                      '已有规则':title if source!='维度待核' else None,
                      '可选':list(cands),'候选元组':list(cands),
                       '分录':details,'角色':dict(key[3]) if len(key)>3 else {},'证据':_证据明细(rows,precision)})
    balance_books = [b for b in books if b.类别 in ('余额表','核算项目余额表') and b.补充核对 is not None]
    balance_rows = defaultdict(list)
    for book in balance_books:
        for row in book.行:
            if row.辅助记录 and row.辅助记录[0]:
                balance_rows[row.编码[0],row.编码[3]].append((book,row))
    for (company,code),(label,candidates) in sorted(余额维度选择(balance_books,rules,names).items()):
        if label is not None or len(candidates) < 2:
            continue
        rows = balance_rows[company,code]
        rule = 本户(rules,(company,code))
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':本户(names,(company,code)) or code,
                      '已有规则':rule[0] if rule[1] != '维度待核' else None,
                      '可选':list(candidates),'候选元组':list(candidates),
                       '角色':{k:v for _,r in rows for k,v in r.辅助角色.items() if k in candidates},
                      '证据':_证据明细(rows,precision)})
    merged = {}
    for item in items:
        key = _事项键(item)
        if key in merged:
            merged[key]['证据'].extend(item['证据'])
        else:
            merged[key] = item
    items = list(merged.values())
    for i,item in enumerate(items,1):
        item['编号'] = i
        options = '、'.join(f"{k}（{角色名(item['角色'].get(k,k))}）" for k in item['可选'])
        item['推荐依据'] = f"「{item['科目名称']}」仍有{options}。结合各期对象、覆盖和原账核实，优先补足科目未体现的性质或对象，不能只按数量选择。"

        item['全部原始维度'] = sorted({k for e in item['证据'] for k in e['维度']})
    return items


def 判断摘要(item):
    rows = item.get('分录',[])
    summary = {k:item[k] for k in ('编号','公司','科目编码','科目名称','可选','已有规则','角色') if k in item}
    summary['分录数'] = len(rows)
    summary['摘要样例'] = list(dict.fromkeys(r['摘要'] for r in rows))[:3]
    distribution = {}
    for label in item['可选']:
        counter = Counter(tuple(r['候选'][label]) for r in rows if label in r['候选'])
        stats = {'分录对象数':len(counter),'常见值':counter.most_common(3)}
        for e in item['证据']:
            v = e['维度'].get(label)
            if not v:
                continue
            part = stats.setdefault(e['表种'],{'覆盖行数':0,'总行数':0,'样例':v.get('示例',[])[:2]})
            part['覆盖行数'] += v['行数']
            part['总行数'] += e['总行数']
            for key in ('借方','贷方','未覆盖借方','未覆盖贷方'):
                if key in v:
                    part[key] = str(Decimal(part.get(key,'0'))+Decimal(v[key]))
        distribution[label] = stats
    summary['分布'] = distribution
    return summary


def 解析编号(ids,items):
    for group in ids.split(','):
        match = re.fullmatch(r'([1-9]\d{0,8})(?:-([1-9]\d{0,8})|\.([1-9]\d{0,8}))?',group)
        if not match:
            raise 输入错误(f'编号格式错误：{group}')
        first,last,index = match.groups()
        span = range(int(first),int(last or first)+1)
        if not span or len(span)>len(items):
            raise 输入错误(f'编号范围错误：{group}')
        for n in span:
            key = str(n)
            if key not in items:
                raise 输入错误(f'本批无编号 {n}。')
            yield group,key,index


def 展示事项(item,ticket,number,start,count,compact):
    rows = item.get('分录',[])
    if compact:
        print('批次',ticket,'编号',number,item.get('公司',''),item.get('科目编码',''),item.get('科目名称',''))
        print('可选',*item['可选'],'分录数',len(rows),'已有规则',item.get('已有规则') or '无')
        print('全部原始维度',*item.get('全部原始维度',item['可选']))
        print('推荐依据',item.get('推荐依据',''))
        for e in item['证据']:
            print(e['表种'],e.get('期间',''),'总行数',e['总行数'],'多候选行数',e.get('多候选行数',''))
            for label,detail in e['维度'].items():
                print(' ',label,*[f'{k} {v}' for k,v in detail.items() if k not in ('样例','示例')])
                print('  示例',*detail.get('示例',[]))
        for row in rows[start-1:start-1+count]:
            print('分录',row['序号'],*[f'{k}={v}' for k,v in row.items() if k!='序号'])
        return
    print(json.dumps({**item,'批次':ticket,'分录数':len(rows),
                      '分录':rows[start-1:start-1+count]},ensure_ascii=False))


def 办理判断(directory, submit, number, start, count, compact=False):
    if not directory or start<1 or not 1<=count<=200:
        raise 输入错误('请指定判断目录，起始从1开始，条数为1至200。')
    payload = json.loads((directory/'待判断.json').read_text(encoding='utf-8-sig'))
    ticket = payload['批次']
    items = {str(i['编号']):i for i in payload['事项']}
    if not submit:
        if number is None:
            print('批次',ticket,'事项数',len(items))
            for item in list(items.values())[start-1:start-1+count]:
                summary = 判断摘要(item)
                if compact:
                    labels = {}
                    for label,stats in summary['分布'].items():
                        examples = [p for p,_ in stats['常见值']] or stats.get('余额表',{}).get('样例',[])
                        labels[label] = [p[1] or p[0] for p in examples[:2]]
                    summary = [summary.get(k) for k in ('编号','公司','科目编码','科目名称','分录数')]+[labels,summary['摘要样例'][:1]]
                print(json.dumps(summary,ensure_ascii=False))
        else:
            numbers = {}
            for group,key,index in 解析编号(str(number),items):
                if index or key in numbers:
                    raise 输入错误(f'请按事项编号查证，不可重复或指定分录：{group}')
                numbers[key] = items[key]
            for number,item in numbers.items():
                展示事项(item,ticket,number,start,count,compact)
        return
    if submit[0]!=ticket:
        raise 输入错误('答复批次不符，请查看当前批次。')
    answers = {}
    for token in submit[1:]:
        ids,_,value = token.partition('=')
        label,_,reason = value.partition(':')
        for group,key,index in 解析编号(ids,items):
            answer = answers.setdefault(key,{})
            if index:
                answer = answer.setdefault('逐笔',{}).setdefault(index,{})
            if '维度' in answer:
                raise 输入错误(f'编号 {group} 重复答复。')
            answer.update(维度=label,依据=reason,来源='Agent')
    for key,item in items.items():
        if key not in answers or '维度' not in answers[key]:
            raise 输入错误(f'缺少第 {key} 项默认答复。')
        解析答复(item,answers[key],payload.get('可复核版',False))
    target = directory/'判断.json'
    if target.exists():
        raise 输入错误('已有答复，不能覆盖。')
    temp = uuid4().hex+'.tmp'
    写资料(directory,temp,{'批次':ticket,'选择':answers})
    (directory/temp).rename(target)
    print(f'已校验并提交 {len(answers)} 项。')


def 交接(directory, seconds, items, rules, paths, fingerprint, review):
    if not items:
        return 0
    ticket = uuid4().hex
    request = directory/'待判断.json'
    reply = directory/'判断.json'
    if reply.exists() or request.exists():
        raise 输入错误('判断目录已有交接文件，请为本次运行使用新目录。')
    directory.mkdir(parents=True,exist_ok=True)
    payload = {'批次':ticket,'输入指纹':fingerprint,'事项':items,'可复核版':review}
    # 先写临时文件再改名交接，避免读取方读到写了一半的清单
    staging = directory/(ticket+'.tmp')
    with staging.open('x',encoding='utf-8-sig') as f:
        json.dump(payload,f,ensure_ascii=False)
    staging.rename(request)
    print(f'待判断 {len(items)} 项，清单在 {request}，请在 {seconds} 秒内用以下命令办理，程序自动保存答复。'
          f'用 --判断目录 "{directory}" --查看判断 --简表 查证，再用 --提交判断 {ticket} 提交。',flush=True)
    start = monotonic()
    while True:
        if reply.is_file():
            try:
                decision = json.loads(reply.read_text(encoding='utf-8-sig'))
                break
            except (PermissionError,json.JSONDecodeError,UnicodeDecodeError):
                pass
        if monotonic()-start>=seconds:
            raise 输入错误('等待结束，待判断事项未收到完整答复。保留清单，未出表。')
        sleep(.2)
    if 输入指纹(paths)!=fingerprint:
        raise 输入错误('原表、版式或规则发生变更，请重新核实。')
    if not isinstance(decision,dict) or decision.get('批次')!=ticket:
        raise 输入错误('答复批次不符。')
    choices = decision.get('选择')
    if not isinstance(choices,dict) or set(choices)!={str(i['编号']) for i in items}:
        raise 输入错误('判断编号与待判断事项不一致。')
    for item in items:
        num = str(item['编号'])
        rules[_事项键(item)] = 解析答复(item,choices[num],review)
    return monotonic()-start


def 解析答复(item,answer,review):
    num = item['编号']
    def 单项(part):
        if not isinstance(part,dict):
            raise 输入错误(f'第 {num} 项判断格式不正确。')
        label,reason = part.get('维度'),part.get('依据')
        if not isinstance(reason,str) or not reason.strip() or len(reason)>500:
            raise 输入错误(f'第 {num} 项应说明判断依据，最多 500 字。')
        if label not in item['可选'] and not (review and label==''):
            raise 输入错误(f'第 {num} 项只能使用本项可选维度。')
        origin = part.get('来源','Agent')
        if origin not in ('Agent','用户确认'):
            raise 输入错误(f'第 {num} 项来源应为 Agent 或用户确认。')
        basis = (item['已有规则'] or '无既定类别')+'，'+origin+'判断，'+reason.strip()
        return label or '待判断','维度:'+label if label else '维度待核',basis

    default = 单项(answer)
    extra = answer.get('逐笔',{})
    details = {x['序号']:x for x in item.get('分录',())}
    if not isinstance(extra,dict) or not extra.keys() <= details.keys():
        raise 输入错误(f'第 {num} 项逐笔选择只能使用本组分录序号。')
    if not extra:
        return default
    choices = {k:单项(v) for k,v in extra.items()}
    return default[0],default[1],choices,default[2]


def 规则明细(rules,names):
    decisions = [k for k in rules if isinstance(k,tuple) and len(k)>2]
    chosen = {k[:2] for k in decisions}
    decided_codes = {k[1] for k in decisions}
    for key in sorted(names):
        company,code = key if isinstance(key,tuple) else (None,key)
        if key in chosen or (company is None and code in decided_codes):
            continue
        r = rules[key]
        if r[1]=='无辅助':
            continue
        yield code,names[key],r[0],r[-1],company
    for key in sorted(decisions):
        company,code = key[:2]
        r = rules[key]
        name = 本户(names,key[:2]) or code
        yield code,name,r[0],r[-1],company
        if len(r)==4 and isinstance(r[2],dict):
            for num,chosen in r[2].items():
                yield code,name,chosen[0],f'本组分录 {num}，'+chosen[-1],company


def 写资料(directory, name, data):
    directory.mkdir(parents=True,exist_ok=True)
    with (directory/name).open('x',encoding='utf-8-sig') as f:
        json.dump(data,f,ensure_ascii=False,indent=2)


def 特征(book):
    from collections import Counter
    dims = Counter()
    for row in book.行:
        dims.update(k for k,pair in 候选列(row).items() if any(有值(x) for x in pair))
    return {'文件':book.文件,'表种':book.类别,'工作表':book.页,'表头末行':book.表头,
            '行数':len(book.行),'科目数':len({r.编码[3] for r in book.行}),
            '公司数':len({r.编码[0] for r in book.行}),
            '期间行数':dict(Counter(r.期间 or book.期间 or r.年份 for r in book.行)),
            '维度行数':dict(dims),'列依据':book.列依据}


def 复用版式(path,files):
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    if (not isinstance(data,dict) or data.get('版本')!=1 or not isinstance(data.get('原表'),list)
            or len(data['原表'])!=len(files)):
        raise 输入错误('复用方案版本或文件数量与本批不同，请重新查看结构。')
    required = {'文件','版式','表头指纹','实际字段','账套'}
    if (any(not isinstance(x,dict) or not required<=x.keys() or not isinstance(x['文件'],str)
            for x in data['原表']) or not isinstance(data.get('判断'),list)
            or any(not isinstance(x,dict) or not all(isinstance(x.get(k),str)
                   for k in ('公司','科目编码','选择','依据')) for x in data['判断'])):
        raise 输入错误('复用方案字段不完整，请使用正式回读通过后保存的方案。')
    templates = {x['文件']:x for x in data['原表']}
    ordered = [templates[f] for f in files] if set(files)==set(templates) else data['原表']
    return {f:item['版式'] for f,item in zip(files,ordered)},ordered,data['判断']


def 核查复用(books, templates):
    for book,item in zip(books,templates,strict=True):
        if book.表头指纹!=item['表头指纹'] or book.字段!=item['实际字段']:
            raise 输入错误(f'{book.文件} 的表头或字段发生变化，请查看结构并重新确认版式。')
        if sorted({r.编码[0] for r in book.行})!=item['账套']:
            raise 输入错误(f'{book.文件} 的账套范围发生变化，请重新确认版式。')


def 保存版式(books, layouts):
    return [{'文件':b.文件,'版式':layouts[b.文件],'表头指纹':b.表头指纹,'实际字段':b.字段,
             '账套':sorted({r.编码[0] for r in b.行})} for b in books]


def 判断条件(item):
    # 样例位置包含可变的文件名。核对完整内容和口径，换文件名不影响判断。
    evidence = ['业务角色-v3',[(e['表种'],e['期间'],e['总行数'],e['明细摘要']) for e in item['证据']]]
    result = {k:item[k] for k in ('公司','科目编码','科目名称','已有规则','可选')} | {
        '原维度':sorted({label for e in item['证据'] for label in e['维度']}),
        '证据指纹':hashlib.sha256(json.dumps(evidence,ensure_ascii=False,
                   sort_keys=True).encode('utf-8')).hexdigest()}
    if '候选元组' in item:
        result['候选元组'] = list(item['候选元组'])
        result['角色'] = item.get('角色',{})
    return result


def 复用判断(items, prior, rules):
    saved = {_事项键(x):x for x in prior}
    pending = []
    for item in items:
        key = _事项键(item)
        old = saved.get(key)
        if (not old or old.get('选择') not in item['可选']
                or not all(old.get(k)==v for k,v in 判断条件(item).items())):
            pending.append(item)
        else:
            label = old['选择']
            basis = '复用已验证判断，'+old['依据'].removeprefix('复用已验证判断，')
            if '逐笔' in old:
                extra = old['逐笔']
                valid = {r['序号'] for r in item.get('分录',())}
                if (not isinstance(extra,dict) or not extra.keys() <= valid
                        or any(not isinstance(v,(list,tuple)) or len(v)!=3 or v[0] not in item['可选']
                               or v[1]!='维度:'+v[0] or not isinstance(v[2],str) or not v[2].strip() for v in extra.values())):
                    pending.append(item)
                    continue
                rules[key] = (label,'维度:'+label,extra,basis)
            else:
                rules[key] = (label,'维度:'+label,basis)
    return pending


def 已验证方案(templates,items,rules):
    selected = []
    for item in items:
        rule = rules.get(_事项键(item)) or rules[item['公司'],item['科目编码']]
        entry = 判断条件(item) | {'选择':rule[0],'依据':rule[-1]}
        if len(rule)==4 and isinstance(rule[2],dict):
            entry['逐笔'] = rule[2]
        selected.append(entry)
    return {'版本':1,'原表':templates,'判断':selected}
