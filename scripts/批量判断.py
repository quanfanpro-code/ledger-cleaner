"""全科目批量选定一次。只复用版式与同口径并列偏好。"""
from collections import Counter
import hashlib
import json
from 读取账表 import 输入错误, 有值, 规范
from 辅助选择 import 本户

def 输入指纹(paths):
    result = []
    for path in paths:
        if path:
            with path.open('rb') as stream:
                result.append(hashlib.file_digest(stream,'sha256').hexdigest())
    return result


def 候选列(row):
    配套 = getattr(row, '配套候选', None)
    result=dict(配套) if 配套 is not None else 自带候选(row)
    if getattr(row,'位置类别',None):
        local={k:(c,n) for k,c,n in row.仅展示}
        for label,slot in row.位置类别.items():
            if label in result or slot not in local:
                raise 输入错误(f'{row.位置} 辅助类别重叠或缺少原位置。')
            if any(local[slot]):
                result[label]=local[slot]
    for label,_,_ in getattr(row,'占位原值',()):
        if label in result and not any(result[label]):
            del result[label]
    return result


def 自带候选(row):
    if getattr(row,'原始组合',''):
        result = {}
        for i,label in {3:'部门',5:'子科目',6:'产品',7:'项目',8:'往来',9:'银行'}.items():
            pair = (row.编码[i-1],row.名称.get(i,''))
            if 有值(pair[0]) or 有值(pair[1]):
                result[label] = tuple(x if 有值(x) else "" for x in pair)
        return result
    if not getattr(row,'原列',None) and not getattr(row,'辅助记录',None):
        return dict(getattr(row,'维度项',{}))
    result = {k:v for k,v in (getattr(row,'原列',None) or {}).items()
              if k not in ('合同编码','辅助记录')}
    if '合同编码' in getattr(row,'原列',{}):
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



def _有效对(pair):
    values = pair if isinstance(pair,(list,tuple)) else (pair,)
    return any(x is not None and str(x).strip() not in ('','-','--','—','——','#N/A','#REF!','#VALUE!') for x in values)


def 行有效规则(row,rules):
    rule=本户(rules,(row.编码[0],row.编码[3]))
    if not rule or len(rule)!=4 or not isinstance(rule[2],dict):
        return rule
    label=rule[2].get(getattr(row,'来源表种',0))
    return (label,'维度:'+label,rule[-1]) if label else None


def 规则明细(rules,names):
    for key in sorted(names):
        company,code = key if isinstance(key,tuple) else (None,key)
        r = rules[key]
        yield code,names[key],r[0],r[-1],company


def 写资料(directory, name, data):
    directory.mkdir(parents=True,exist_ok=True)
    with (directory/name).open('x',encoding='utf-8-sig') as f:
        json.dump(data,f,ensure_ascii=False,indent=2)


def 特征(book):
    from collections import Counter
    dims = Counter()
    for row in book.行:
        dims.update(k for k,pair in 候选列(row).items() if _有效对(pair))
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
    # 单份没有顺序歧义，仍须重新比对表头、主体及业务口径。
    if len(files)==1 and len(templates)==1:
        templates={next(iter(files)):next(iter(templates.values()))}
    if set(files)!=set(templates):
        raise 输入错误('原件名称变化，须按内容重新确认版式对应关系，不能按文件顺序套用。')
    ordered = [templates[f] for f in files]
    return {f:item['版式'] for f,item in zip(files,ordered)},ordered,data['判断']


def 口径证据(book):
    return {'表种':book.类别,'期间':book.期间,'发生额':book.已选发生额,
            '账簿':sorted({r.账簿名称 for r in book.行 if r.账簿名称}),
            '币种':sorted({r.币种 for r in book.行 if r.币种}),
            '维度':sorted({k for r in book.行 for k in r.维度项}),
            '合计标记':any(r.合计原文 for r in book.行),
            '原级次':any(r.科目级次 is not None for r in book.行)}


def 核查复用(books, templates):
    for book,item in zip(books,templates,strict=True):
        evidence=item.get('口径证据')
        if book.表头指纹!=item['表头指纹'] or book.字段!=item['实际字段']:
            raise 输入错误(f'{book.文件} 的表头或字段发生变化，请查看结构并重新确认版式。')
        if not evidence or evidence!=口径证据(book):
            raise 输入错误(f'{book.文件} 期间、金额或分组依据有变化，请重核版式。')
        if sorted({r.编码[0] for r in book.行})!=item['账套']:
            raise 输入错误(f'{book.文件} 的账套范围发生变化，请重新确认版式。')


def 保存版式(books, layouts):
    return [{'文件':b.文件,'版式':layouts[b.文件],'表头指纹':b.表头指纹,'实际字段':b.字段,'口径证据':口径证据(b),
             '账套':sorted({r.编码[0] for r in b.行})} for b in books]


def 已验证方案(templates,items,rules):
    return {'版本':1,'原表':templates,'判断':[
        {'公司':company,'科目编码':code,'选择':rule[0],'依据':rule[-1],'统一':True,'科目名称':items[company,code]}
        for (company,code),rule in sorted(rules.items()) if rule[0]]}
