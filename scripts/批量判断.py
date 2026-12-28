"""同一次清洗中交接候选证据和判断。只交换本批数据，不保存解析后的账套。"""
from collections import defaultdict
import hashlib
import json
from time import monotonic, sleep
from uuid import uuid4

from 读取账表 import 输入错误, 有值
from 接入专用格式 import 维度来源, 采用维度, 余额维度选择


def 输入指纹(paths):
    result = []
    for path in paths:
        if path:
            with path.open('rb') as stream:
                result.append(hashlib.file_digest(stream,'sha256').hexdigest())
    return result


def 候选列(row):
    配套 = getattr(row, '配套候选', None)
    if 配套 is not None:
        return dict(配套)
    if getattr(row,'原始组合',''):
        result = {}
        for i,label in {3:'部门',5:'子科目',6:'产品',7:'项目',8:'往来',9:'银行'}.items():
            pair = (row.编码[i-1],row.名称.get(i,''))
            if i == 7 and (str(pair[0]).strip() == '9999' or row.名称.get(i) == '重分类-项目段'):
                continue
            if 有值(pair[0]) or 有值(pair[1]):
                result[label] = pair
        return result
    维度项 = getattr(row,'维度项',None)
    if 维度项:
        return 维度项
    辅助记录 = getattr(row,'辅助记录',None)
    if 辅助记录 and 辅助记录[0]:
        return {辅助记录[0]:辅助记录[1:]}
    return {k:v for k,v in (getattr(row,'原列',None) or {}).items() if k not in ('合同编码','辅助记录')}


非争用标签 = {'银行名称','银行名','合同','合同编码','合同名称','合同编号'}
占位值 = {'-','--','—','——','/','\\','无','空','（空）','(空)','暂无','n/a','null','none'}
优先标签 = {7:('项目','工程项目'),8:('往来单位','客商','往来对象'),
            5:('银行账户','银行账号'),3:('部门','成本中心'),6:('物料','商品')}


def _有效对(pair):
    values = pair if isinstance(pair,(list,tuple)) else (pair,)
    return any(有值(x) and str(x).strip().lower() not in 占位值 for x in values)


def _十段配对(row, source):
    """十段银行/借款配对仅在原组合含真实银行、往来贷款行、合同利息或存款子科目时保留。"""
    if source not in (5,9,'loan','interest'):
        return False
    编码, 名称 = row.编码, row.名称
    if _有效对((编码[8],名称.get(9,''))) or _有效对((编码[7],名称.get(8,''))):
        return True
    if source == 'interest' and not (str(编码[6]).strip() == '9999' or 名称.get(7) == '重分类-项目段'):
        return _有效对((编码[6],名称.get(7,'')))
    return source == 5 and _有效对((编码[4],名称.get(5,'')))


def 客商候选标签(labels, title):
    """真实客户/供应商标签优先；返回 None 表示没有真实客户或供应商标签。"""
    customers = {k for k in labels if k in ('客户','往来客户')}
    suppliers = {k for k in labels if k in ('供应商','供货商')}
    if not (customers or suppliers):
        return None
    if customers and suppliers:
        text = str(title or '')
        if any(w in text for w in ('应收','预收')) and not any(w in text for w in ('应付','预付')):
            return customers
        if any(w in text for w in ('应付','预付')) and not any(w in text for w in ('应收','预收')):
            return suppliers
        return customers | suppliers
    return customers or suppliers


def 行候选(row, rule, title):
    """返回本行可直接争用的排序标签元组；客户/供应商优先，其余按规则来源收窄。"""
    辅助记录 = getattr(row,'辅助记录',None)
    配套 = getattr(row,'配套候选',None)
    原标签 = 配套 is not None or bool(getattr(row,'维度项',None) or 辅助记录)
    valued = {label:pair for label,pair in 候选列(row).items()
              if label and (原标签 or label not in 非争用标签) and _有效对(pair)}
    if '银行账号' in valued:
        valued.pop('银行',None)
    if not valued:
        return ()
    labels = set(valued)
    partner = 客商候选标签(labels, title)
    if partner is not None:
        labels = partner
    else:
        source = rule[1] if rule else None
        if isinstance(source,int):
            matched = {k for k in labels if 维度来源(k) == source and
                       (not 辅助记录 or 采用维度(row,rule,title))}
            fixed = next((k for k in 优先标签.get(source,()) if k in matched),None)
            labels = {fixed} if fixed else matched
        elif source in ('loan','interest'):
            if getattr(row,'原始组合',''):
                if _十段配对(row, source):
                    return ()
            else:
                explicit = {k for k in labels if k in ('贷款行','贷款银行','借款银行')}
                loan = getattr(row,'贷款行',None)
                bank_ok = not (loan and len(loan)>1 and 有值(loan[1]))
                labels = explicit or ({k for k in labels if k=='金融机构' and bank_ok})
        elif isinstance(source,str) and source.startswith(('维度:','专用格式:')):
            target = source.split(':',1)[1]
            labels = {k for k in labels if k == target}
        # literal 与 维度待核 不限制标签范围
    return tuple(sorted(labels or set(valued)))


def 行有效规则(row, rules, 专用代码=()):
    """普通行有行级候选时返回行级规则；专用配套、公司指定及原银行、合同借款配对路径返回 None。"""
    company, code = row.编码[0], row.编码[3]
    base = rules.get(code)
    source = base[1] if base and len(base) > 1 else None
    if ((code in 专用代码 and getattr(row, '配套候选', None) is None) or row.行类型 == '待核辅助'
            or (company,code) in rules
            or (isinstance(source,str) and source.startswith('专用配套:'))):
        return None
    if getattr(row,'原始组合','') and _十段配对(row, source):
        return None
    title = row.名称.get(4,'')
    cands = 行候选(row,base,title)
    if not cands:
        return None
    if source in (5,9) and all(维度来源(k) == source for k in cands):
        return None
    return 行规则(row,rules,title)


def 行规则(row, rules, title):
    company,code = row.编码[0],row.编码[3]
    rule = rules.get(code)
    cands = 行候选(row,rule,title)
    if not cands:
        return rules.get((company,code),rule)
    if len(cands)==1:
        label = cands[0]
        return label,'维度:'+label,'本行实取'
    return rules.get((company,code,cands),(rule[0] if rule else '待判断','维度待核','本行多候选待交接'))


def _事项键(item):
    if '候选元组' in item and item['候选元组'] is not None:
        return item['公司'],item['科目编码'],tuple(item['候选元组'])
    return item['公司'],item['科目编码']


def _证据明细(rows, labels, precision):
    evidence = {}
    for book,row in rows:
        period = row.期间 or book.期间 or row.年份
        stats = evidence.setdefault((book.类别,period),
            {'表种':book.类别,'期间':period,'总行数':0,'多候选行数':0,'维度':{}})
        stats['总行数'] += 1
        hits = 0
        for label,pair in 候选列(row).items():
            if label not in labels or not any(有值(x) for x in pair):
                continue
            hits += 1
            rec = stats['维度'].setdefault(label,{'行数':0,'借方':0,'贷方':0,
                     '样例':list(pair),'位置':str(row.位置)})
            rec['行数'] += 1
            debit,credit = row.金额 if len(row.金额)==2 else row.金额[1:3]
            rec['借方'] += debit
            rec['贷方'] += credit
        stats['多候选行数'] += hits>1
    for stats in evidence.values():
        for rec in stats['维度'].values():
            rec['覆盖率'] = f"{rec['行数']/stats['总行数']:.2%}"
            for side in ('借方','贷方'):
                value = rec[side]
                whole,part = divmod(abs(value),10**precision)
                rec[side] = ('-' if value<0 else '')+str(whole)+(f'.{part:0{precision}d}' if precision else '')
    return list(evidence.values())


def 汇集疑点(books, rules, names, precision):
    grouped = defaultdict(list)
    legacy = defaultdict(list)
    for book in books:
        if book.类别 in ('核算项目明细表','核算项目余额表'):
            continue
        for row in book.行:
            key = row.编码[0],row.编码[3]
            if (key[1] not in rules or row.行类型 == '科目汇总'
                    or (row.行类型 == '辅助明细' and row.辅助记录 and book.补充核对 is not None)):
                continue
            source = rules[key[1]][1]
            # 预先指定公司科目规则或专用配套来源保留原两元键流程，不跨行选择独立维度。
            if key in rules or (isinstance(source,str) and source.startswith('专用配套:')):
                if source == '维度待核' or isinstance(source,int) or source in ('loan','interest'):
                    legacy[key].append((book,row))
                continue
            cands = 行候选(row,rules[key[1]],names[key[1]])
            grouped[key+(cands,)].append((book,row))
    items = []
    for (company,code,cands),rows in sorted(grouped.items()):
        if len(cands) < 2:
            continue
        title,source = rules[code][:2]
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':names[code],
                      '已有规则':title if source!='维度待核' else None,
                      '可选':list(cands),'候选元组':list(cands),
                      '证据':_证据明细(rows,set(cands),precision)})
    for (company,code),rows in sorted(legacy.items()):
        title,source = rules[code][:2]
        labels = set()
        for book,row in rows:
            candidates = 候选列(row)
            if source in ('loan','interest'):
                explicit = {k for k,pair in candidates.items()
                            if k in ('贷款行','贷款银行','借款银行') and any(有值(x) for x in pair)}
                for label,pair in candidates.items():
                    if not any(有值(x) for x in pair):
                        continue
                    if label in explicit or (label=='金融机构' and not explicit and not 有值(row.贷款行[1])):
                        labels.add(label)
                continue
            for label,pair in candidates.items():
                if not any(有值(x) for x in pair):
                    continue
                if source == '维度待核' or (维度来源(label) == source and
                        (not row.辅助记录 or 采用维度(row,rules[code],names[code]))):
                    labels.add(label)
        if not labels or (source != '维度待核' and len(labels)<2):
            continue
        fixed = next((k for k in 优先标签.get(source,()) if k in labels),None)
        if fixed or len(labels)==1:
            label = fixed or next(iter(labels))
            rules[company,code] = (label,'维度:'+label,'按已有优先规则' if fixed else '本户唯一原始维度')
            continue
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':names[code],
                      '已有规则':title if source!='维度待核' else None,
                      '可选':sorted(labels),'证据':_证据明细(rows,labels,precision)})
    balance_books = [b for b in books if b.类别 in ('余额表','核算项目余额表') and b.补充核对 is not None]
    for (company,code),(label,candidates) in sorted(余额维度选择(balance_books,rules,names).items()):
        if label is not None or len(candidates) < 2:
            continue
        rows = [(book,row) for book in balance_books for row in book.行
                if (row.编码[0],row.编码[3]) == (company,code) and row.辅助记录 and row.辅助记录[0] in candidates]
        rule = rules.get((company,code),rules[code])
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':names.get(code,code),
                      '已有规则':rule[0] if rule[1] != '维度待核' else None,
                      '可选':list(candidates),'候选元组':list(candidates),
                      '证据':_证据明细(rows,set(candidates),precision)})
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
    return items


def 交接(directory, seconds, items, rules, paths, fingerprint, review):
    if not items:
        return 0
    ticket = uuid4().hex
    request = directory/'待判断.json'
    reply = directory/'判断.json'
    if reply.exists() or request.exists():
        raise 输入错误('判断目录已有交接文件，请为本次运行使用新目录。')
    directory.mkdir(parents=True,exist_ok=True)
    payload = {'批次':ticket,'输入指纹':fingerprint,'事项':items}
    # 先写临时文件再改名交接，避免读取方读到写了一半的清单
    staging = directory/(ticket+'.tmp')
    with staging.open('x',encoding='utf-8-sig') as f:
        json.dump(payload,f,ensure_ascii=False)
    staging.rename(request)
    print(f'待判断 {len(items)} 项，清单在 {request}，请在 {seconds} 秒内写入 {reply}',flush=True)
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
        answer = choices[num]
        if not isinstance(answer,dict):
            raise 输入错误(f'第 {num} 项判断格式不正确。')
        label,reason = answer.get('维度'),answer.get('依据')
        if not isinstance(reason,str) or not reason.strip() or len(reason)>500:
            raise 输入错误(f'第 {num} 项应说明判断依据，最多 500 字。')
        if label not in item['可选'] and not (review and label==''):
            raise 输入错误(f'第 {num} 项只能使用本项可选维度。')
        origin = answer.get('来源','Agent')
        if origin not in ('Agent','用户确认'):
            raise 输入错误(f'第 {num} 项来源应为 Agent 或用户确认。')
        basis = (item['已有规则'] or '无既定类别')+'，'+origin+'判断，'+reason.strip()
        rules[_事项键(item)] = (label or '待判断','维度:'+label if label else '维度待核',basis)
    return monotonic()-start


def 规则明细(rules,names):
    scoped = {key[1] for key in rules if isinstance(key,tuple)}
    for code in sorted(names):
        if code not in scoped:
            r = rules[code]
            yield code,names[code],r[0],r[-1],None
    for key in sorted(k for k in rules if isinstance(k,tuple)):
        company,code = key[0],key[1]
        r = rules[key]
        yield code,names.get(code,code),r[0],r[-1],company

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
    evidence = [{'表种':e['表种'],'期间':e['期间'],
                 '维度':{label:{'样例':rec['样例'],'覆盖率':rec['覆盖率']}
                         for label,rec in e['维度'].items()}}
                for e in item['证据']]
    result = {k:item[k] for k in ('公司','科目编码','科目名称','已有规则','可选')} | {
        '原维度':sorted({label for e in item['证据'] for label in e['维度']}),
        '证据指纹':hashlib.sha256(json.dumps(evidence,ensure_ascii=False,
                   sort_keys=True).encode('utf-8')).hexdigest()}
    if '候选元组' in item:
        result['候选元组'] = list(item['候选元组'])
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
            rules[key] = (label,'维度:'+label,'复用已验证判断，'+old['依据'].removeprefix('复用已验证判断，'))
    return pending


def 已验证方案(templates,items,rules):
    selected = []
    for item in items:
        rule = rules.get(_事项键(item)) or rules[item['公司'],item['科目编码']]
        selected.append(判断条件(item) | {'选择':rule[0],'依据':rule[-1]})
    return {'版本':1,'原表':templates,'判断':selected}
