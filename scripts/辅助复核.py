"""按原始对象与来源逐笔比对，缺值不取其他维度。"""
from 读取账表 import 规范, 输入错误
from 批量判断 import _有效对


def 保存快照(books,rules,取维度,维度来源=None):
    expected={}
    for book in books:
        side=int(book.类别=='余额表')
        for row in book.行:
            scope=row.编码[0],row.编码[3]
            label,_,mapping,_=rules[scope]
            field=mapping.get(side)
            if row.行类型 in ('科目汇总','待核辅助','未列明辅助项目'):
                continue
            dims=取维度(row)
            slot=getattr(row,'位置类别',{}).get(field,field)
            pairs=set(dims.get(slot,()))
            pairs.update((c,n) for k,c,n,_ in getattr(row,'配套证据',()) if field==k)
            pairs=sorted({tuple(x if _有效对(x) else '' for x in pair) for pair in pairs if _有效对(pair)})
            if side and book.补充核对 is not None and not pairs:
                # 其他独立余额不在主表重复展开，原始对象与金额由隐藏明细逐格回读。
                continue
            if len(pairs)==2 and pairs[0][0]=='' and pairs[0][1]==pairs[1][1] and field in row.原列:
                pairs=pairs[1:]
            code=name=''
            if len(pairs)==1:
                code,name=pairs[0]
                if field=='银行账号' and field in row.原列:
                    code=code or name
                    bank=row.原列.get('银行',('',''))[1]
                    name=bank if bank and 规范(bank).endswith(规范(code)) else (bank+' '+code).strip()
            elif pairs:
                code='；'.join(c or '未登记编码' for c,_ in pairs) if any(c for c,_ in pairs) else ''
                name='；'.join(n for _,n in pairs)
            pos=row.位置
            expected[book.类别,pos.文件,pos.页,pos.行,*scope]=(label if code or name else '',code,name)
    return expected


def 核对主辅助(expected,traces,rules):
    for kind,items in traces.items():
        for t in items:
            key=(kind,*t[:3],t[4],t[5])
            actual=tuple(x or '' for x in t[7:10])
            if actual[0] and actual[0]!=rules[t[4],t[5]][0]:
                raise 输入错误(f'{key} 主辅助维度与该科目选择不一致。')
            target=expected.pop(key,None)
            if target is not None and target!=actual:
                raise 输入错误(f'{key} 主辅助与原行不符，应取{target}，实际{actual}。')
    if expected:
        raise 输入错误(f'{next(iter(expected))} 未找到对应输出来源。')
