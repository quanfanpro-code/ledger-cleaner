"""按原表的明确科目路径、维度列义和全科目行数确定唯一主辅助。"""
import json
import unicodedata
from pathlib import Path
import re
from functools import lru_cache
from collections import Counter, defaultdict


@lru_cache(maxsize=8192)
def 科目路径(code, title):
    text = str(title or '').strip()
    if code:
        text = re.sub(r'^'+re.escape(str(code))+r'(?=[\s\\／/＞>_－.．:：-])[\s\\／/＞>_－.．:：-]+','',text)
    # 数字之间的点可能属于利率，不能拆成上下级。
    text = re.sub(r'(?<!\d)[.．]|[.．](?!\d)|[：:]', '/', text)
    return tuple(s.strip() for s in re.split(r'[\\／/＞>_－-]',text) if s.strip()) or ('',)

库 = json.loads((Path(__file__).resolve().parents[1]/'references'/'科目规则.json').read_text(encoding='utf-8-sig'))
顺位 = {k:tuple(order.split()) for k,_,order in 库['顺位']}
样例 = {k:names.split()[0] for k,names,_ in 库['顺位']}
科目 = {name:k for k,names,_ in 库['顺位'] for name in names.split()}
别名 = {s:k for k,terms in 库['别名'].items() for s in (k,*terms.split())}
别名.update({k:k for k in 库['别名']})
别名.update({k:k for order in 顺位.values() for k in order})


@lru_cache(maxsize=4096)
def 角色名(label):
    s = unicodedata.normalize('NFKC',str(label)).strip().casefold()
    if s in 别名:
        return 别名[s]
    m = re.fullmatch(r'(customer|supplier|vendor)[ _-]?(?:id|code|name)',s)
    if m:
        return 别名[m[1]]
    s = re.sub(r'\s+', '', s)
    s = re.sub(r'^(?:辅助核算|核算项目|辅助项)[_:/-]', '',s)
    s = re.sub(r'^(?:辅助核算|核算项目|辅助项)\(([^()]+)\)(?:编码|名称|编号|代码)?$',r'\1',s)
    if s in 别名:
        return 别名[s]
    core = re.sub(r'(?:[_:/-]?(?:编码|名称|编号|代码)|\((?:编码[+/]名称|编码|名称|编号|代码)\))$','',s)
    if core in 别名:
        return 别名[core]
    if re.fullmatch(r'现金流量表?(补充资料|附表)(项目)?',core):
        return '现金流量表补充资料'
    return s


def 已知角色(row,label):
    return label in row.辅助角色 or 角色名(label) in 别名


def 本户(table,scope):
    return table.get(scope,table.get(scope[1]))


# 只在对应的上级科目下解释明细词，不能拿摘要或某个辅助对象来定科目。
细分 = {
    '1': [('131','汇兑|汇率差'),('130','利息支出|借款利息|利息费用')],
    '4': [('9','存出投资款|证券资金'),('7','结算备付金')],
    '3': [('17','非银行借款|关联方借款')],
    '11':[('17','非银行借款|关联方借款'),('3','借款利息|长期借款|短期借款')],
    '16':[('17','非银行借款|关联方借款'),('3','长期借款|短期借款')],
    '21':[('22','职工薪酬|员工薪酬')],
    '25':[('24','存款')],
    '26':[('7b','存出保证金'),('30','内部往来|内部单位'),('31','合作方|合作往来'),
          ('27','^(个人|职员|职工|员工|备用金|代扣个人|个人往来)$'),('28','^客户$'),('29','^供应商$')],
    '39':[('39b','合同资产'),('38','其他应收款|其它应收款'),('37','应收账款')],
    '71':[('72','社保|社会保险|公积金|养老保险|失业保险|工伤保险|医疗保险|生育保险')],
    '73':[('74','企业所得税'),('75','个人所得税'),('81','房产税'),('82','土地使用税|土地增值税'),
          ('83','车船税'),('84','印花税|契税'),('80','预交增值税|简易计税'),('76','增值税')],
    '76':[('79','进项税额转出'),('77','进项税|待认证进项|待抵扣进项'),('78','^(待转)?销项税额(?:$|[（(])')],
    '102':[('67','资本化支出|资本化研发'),('125','费用化支出|费用化研发')],
    '106':[('107','资本化利息')],
    '121':[('122','房产税|土地增值税|土地使用税')],
    '123':[('126','职工薪酬|员工薪酬|社会保险|公积金|工资|社保'),('127','折旧|摊销|修理'),
           ('128','差旅'),('129','中介|专业服务|审计鉴证')],
    '111':[('118','房产销售|房地产销售|房产收入|房产成本'),('119','租赁|物业'),
           ('117','工程|施工|建造'),('115','商品销售|产品销售|材料销售|^商品$|^产品$'),
           ('116','服务|劳务|加工')],
}
细分['124'] = 细分['123']
for k in ('112','113','114'):
    细分[k] = 细分['111']


@lru_cache(maxsize=8192)
def 科目类别(title):
    path = 科目路径('',title)
    root,*children = path
    k = 科目.get(root)
    if not k:
        return None
    for base in (k,'76') if k=='73' else (k,):
        if base!=k:
            break
        for target,pattern in 细分.get(k,()):
            if any(re.search(pattern,x) for x in children):
                k=target
                break
    return k


@lru_cache(maxsize=16384)
def 列义(label,k,title,combo):
    role = 角色名(label)
    if role=='收支项目' and k in ('1','100','123','124','125','126','127','128','129','130','131','140','156','161','166','171'):
        return '费用性质'
    if k=='83' and role in ('车辆','船舶'):
        return '应税车船'
    if k=='27' and role=='职工':
        return '个人'
    if combo and label=='子科目' and k in ('2','4'):
        return '银行账户'
    return role


def 选科目(rows, title, previous=None):
    k = 科目类别(title)
    order = 顺位.get(k,())
    if '利息' not in title:
        order = tuple(x for x in order if x!='利息类别')
    # 同一表内两个独立字段可能同义，不能随本行缺值互换。不同表仅对齐无歧义的同义字段。
    from 批量判断 import 候选列, _有效对
    counts = defaultdict(Counter)
    余额有数 = set()
    labels = defaultdict(lambda:defaultdict(set))
    seen = set()
    for kind,row in rows:
        if row.行类型=='待核辅助':
            continue
        side = 0 if kind=='序时账' else 1
        for label,pair in 候选列(row).items():
            if not _有效对(pair) or label=='未列明辅助项目':
                continue
            role = 列义(row.辅助角色.get(label,label),k,title,bool(row.原始组合))
            pos = row.位置
            key = (side,pos.文件,pos.页,pos.行,label)
            if key in seen:
                continue
            seen.add(key)
            labels[role][side].add(label)
            counts[role,label][side]+=1
            if side and any(row.金额):
                余额有数.add((role,label))
    options = []
    for role,by_side in labels.items():
        joint = all(len(group)==1 for group in by_side.values())
        for label in sorted(set.union(*by_side.values())):
            mapping = {i:next(iter(group)) for i,group in by_side.items()} if joint else {i:label for i,group in by_side.items() if label in group}
            nj,nb = (counts[role,mapping.get(i)][i] for i in (0,1))
            if role in ('现金流量表主表项目','现金流量表补充资料'):
                rank,why = len(order)+3,'现金流分类兜底'
            elif role=='部门':
                rank,why = len(order)+2,'部门兜底'
            elif role in order:
                rank = order.index(role)
                why = f'科目优先级第{rank+1}位'
            elif (role,mapping.get(1)) in 余额有数:
                rank,why = len(order),'双表共有' if nj else '余额表有值'
            else:
                rank,why = len(order)+1,'有效行数'
            display = role if len(set(mapping.values()))>1 else label
            options.append(((rank,-nj,-nb,display!=previous,role,display),mapping,why))
            if joint:
                break
    if not options:
        return ('','无辅助',{},'原表无有效辅助')
    (_,j,b,_,_,label),mapping,why = min(options,key=lambda x:x[0])
    return (label,'维度:'+label,mapping,f'{why}，序时账{-j}行，余额表{-b}行')

def 明确往来(title):
    return sorted({('个人' if s=='职工' else s) for word in 科目路径('',title)
                   if (s:=角色名(word)) in ('客户','供应商','个人','职工')})
