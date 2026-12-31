"""第二版清洗成品。行号从工作表第一行起算，金额校验使用最小金额单位。"""
import json
from hashlib import sha256
from collections import defaultdict
from 核算关系 import 求和,有对象
from 读取账表 import 输入错误

身份列='版本 归属校验 主表行号 科目编码 行类型 直接上级编码 展示级次 行校验'.split()
范围列='主表行号 维度组 覆盖范围 控制来源 级次依据 父状态 原始六列 未分配差额'.split()


def 编码(value):
    return json.dumps(value,ensure_ascii=False,separators=(',',':'))


def 摘要(value):
    return sha256(编码(value).encode()).hexdigest()


def 规范(row,cols=()):
    return [None if v in ('',None) else str(v) if i in cols else v for i,v in enumerate(row)]


def 追加(sheets,origins):
    _,columns,rows,amounts,_=sheets[0]
    note=sheets[-1]
    control={}
    parts=defaultdict(list)
    for i,row in enumerate(rows,2):
        r=origins[i]
        if r.行类型=='科目汇总':
            if row[0] in control:
                raise 输入错误(f'{r.位置} 科目重复，请按账簿、期间拆分。')
            control[row[0]]=r
        else:
            parts[row[0],getattr(r,'维度组','组合')].append(r)
    gaps={k:tuple(a-b for a,b in zip(control[k[0]].金额,求和(group))) for k,group in parts.items() if k[0] in control}
    roles=[]
    scopes=[]
    for n,row in enumerate(rows,2):
        r=origins[n]
        code=row[0]
        if code not in control:raise 输入错误(f'{r.位置} 缺少科目控制数。')
        subject=control[code]
        main=r is subject
        group=None if main else getattr(r,'维度组','组合')
        gap=None if main else gaps[code,group]
        cover='不适用' if main else '部分' if any(gap) else '完整'
        role='科目汇总' if main else '辅助明细' if 有对象(r) or any((*row[2:4],*row[11:])) else '未列明辅助明细'
        origin=('合成' if getattr(r,'合成',False) else '原表') if main else '不适用'
        six=getattr(r,'原始六列',None)
        if six and (six[0]-six[1],six[2],six[3],six[4]-six[5])!=r.金额:
            raise 输入错误(f'{r.位置} 原始六列与净额不符。')
        scopes.append([n,group,cover,origin,subject.级次依据,subject.父状态,
                       编码(six) if six else None,编码(gap) if gap and any(gap) else None])
        roles.append([1,None,n,code,role,subject.直接上级 or None,subject.展示级次])
    trace=None
    if len(sheets)>2:
        _,head,raw,cols,_=sheets[1]
        trace=[head]+[规范(r,cols) for r in raw]
    owner=摘要([[note[1],*[规范(r) for r in note[2]]],columns,trace,[范围列,*scopes]])
    for info,row in zip(roles,rows,strict=True):
        info[1]=owner
        info.append(摘要([*info,规范(row,amounts)]))
    sheets.extend([('账表行标识',身份列,roles,(),[20]*8),('行口径',范围列,scopes,(),[20]*8)])
