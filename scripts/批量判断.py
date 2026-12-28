"""同一次清洗中交接候选证据和判断。只交换本批数据，不保存解析后的账套。"""
from collections import defaultdict
import hashlib
import json
from time import monotonic, sleep
from uuid import uuid4

from 读取账表 import 输入错误, 有值
from 接入专用格式 import 维度来源, 采用维度


def 输入指纹(paths):
    result = []
    for path in paths:
        if path:
            with path.open('rb') as stream:
                result.append(hashlib.file_digest(stream,'sha256').hexdigest())
    return result


def 候选列(row):
    if row.维度项:
        return row.维度项
    if row.辅助记录 and row.辅助记录[0]:
        return {row.辅助记录[0]:row.辅助记录[1:]}
    return {k:v for k,v in row.原列.items() if k not in ('合同编码','辅助记录')}


def 汇集疑点(books, rules, names, precision):
    grouped = defaultdict(list)
    for book in books:
        for row in book.行:
            key = row.编码[0],row.编码[3]
            if key[1] not in rules or row.行类型 == '科目汇总':
                continue
            source = rules[key[1]][1]
            if source == '维度待核' or isinstance(source,int) or source in ('loan','interest'):
                grouped[key].append((book,row))
    items = []
    for (company,code),rows in sorted(grouped.items()):
        title,source = rules[code][:2]
        labels = set()
        for book,row in rows:
            candidates = 候选列(row)
            if source in ('loan','interest'):
                # 金融机构只是借款银行的后备同义角色；本行已有明确贷款银行时只算明确项。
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
        preferred = {7:('项目','工程项目'),8:('往来单位','客商','往来对象'),
                     5:('银行账户','银行账号'),3:('部门','成本中心'),6:('物料','商品')}
        fixed = next((k for k in preferred.get(source,()) if k in labels),None)
        if fixed or len(labels)==1:
            label = fixed or next(iter(labels))
            rules[company,code] = (label,'维度:'+label,'按已有优先规则' if fixed else '本户唯一原始维度')
            continue
        evidence = {}
        for book,row in rows:
            period = row.期间 or book.期间 or row.年份
            stats = evidence.setdefault((book.类别,period),
                {'表种':book.类别,'期间':period,'总行数':0,'多候选行数':0,'维度':{}})
            stats['总行数'] += 1
            hits = 0
            for label,pair in 候选列(row).items():
                if not any(有值(x) for x in pair):
                    continue
                hits += label in labels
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
        items.append({'编号':len(items)+1,'公司':company,'科目编码':code,'科目名称':names[code],
                      '已有规则':title if source!='维度待核' else None,
                      '可选':sorted(labels),'证据':list(evidence.values())})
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
    with request.open('x',encoding='utf-8-sig') as f:
        json.dump(payload,f,ensure_ascii=False)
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
        rules[item['公司'],item['科目编码']] = (label or '待判断','维度:'+label if label else '维度待核',basis)
    return monotonic()-start


def 规则明细(rules,names):
    scoped = {key[1] for key in rules if isinstance(key,tuple)}
    for code in sorted(names):
        if code not in scoped:
            r = rules[code]
            yield code,names[code],r[0],r[-1],None
    for key in sorted(k for k in rules if isinstance(k,tuple)):
        company,code = key
        r = rules[key]
        yield code,names[code],r[0],r[-1],company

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
    return {k:item[k] for k in ('公司','科目编码','科目名称','已有规则','可选')} | {
        '原维度':sorted({label for e in item['证据'] for label in e['维度']})}


def 复用判断(items, prior, rules):
    saved = {(x['公司'],x['科目编码']):x for x in prior}
    pending = []
    for item in items:
        key = item['公司'],item['科目编码']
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
        rule = rules[item['公司'],item['科目编码']]
        selected.append(判断条件(item) | {'选择':rule[0],'依据':rule[-1]})
    return {'版本':1,'原表':templates,'判断':selected}
