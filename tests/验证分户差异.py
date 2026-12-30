"""针对同目录、原维度成对直出的成果，逐格对比后独立核实辅助差异的来源。"""
import argparse
from collections import Counter,defaultdict
from contextlib import closing
import json
from pathlib import Path
import sys
import unittest
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 清洗账表 import _回读工作簿


def 变化原因(old,new,dirty):
    if old.startswith('未标注辅助'):
        return '未标注退出选择'
    if old in dirty:
        return '本维度占位' if old==new else '占位影响选择'
    raise ValueError(f'无法以旧维度的占位或未标注解释 {old} 改为 {new}')


def 说明(wb):
    fixed=[]
    choices={}
    for line in wb['账表说明'].values:
        if line[0]!='科目主辅助':
            fixed.append(tuple(line))
        else:
            choices[line[1]]=tuple(line[2:])
    return fixed,choices


def 核验(old,new,mark):
    """仅适用于两版同一原始维度同名直出、主辅助只取原行的账表。"""
    counts=Counter()
    labels=defaultdict(set)
    rules={}
    changed=defaultdict(Counter)
    other=[]
    def check(ok,where):
        if not ok:
            raise ValueError(where)
    def files(root):
        return {p.relative_to(root) for p in root.rglob('*.xlsx')
                if p.name.endswith(('_序时账.xlsx','_科目余额表.xlsx'))}
    batch=files(old)
    check(batch and batch==files(new),'两版成品文件集合不一致')
    for path in sorted(batch):
        co=str(path.parent)
        journal=path.name.endswith('_序时账.xlsx')
        kind='序时账' if journal else '余额表'
        width,index,subject=(13,8,4) if journal else (11,2,0)
        with closing(_回读工作簿(old/path)) as a,closing(_回读工作簿(new/path)) as b:
            check(a.sheetnames==b.sheetnames,path)
            x,left=说明(a)
            y,right=说明(b)
            check(x==y,f'{path} 说明固定字段有差异')
            for code in left.keys()|right.keys():
                pair=left.get(code,('','')),right.get(code,('',''))
                check(rules.setdefault((co,code),pair)==pair,f'{path} {code} 同户两表选择不同')
            if '原始辅助余额' in a.sheetnames:
                for i,(v,w) in enumerate(zip(a['原始辅助余额'].values,b['原始辅助余额'].values,strict=True),1):
                    if v!=w:
                        check(v[4]==mark and w[4] is None and v[:4]+v[5:]==w[:4]+w[5:],f'{path} 隐藏行{i}')
                        counts['隐藏占位清空']+=1
                        labels[co,v[0]].add(v[2])
                    if i>1:
                        counts['隐藏原始行']+=1
            rows=zip(a[kind].values,b[kind].values,strict=True)
            h,t=next(rows)
            check(h==t,f'{path} 表头')
            cols={h[j][:-2].removesuffix('·'):j for j in range(width,len(h),2)}
            for i,(v,w) in enumerate(rows,2):
                counts[kind+'行']+=1
                key=(co,v[subject])
                where=f'{path} {kind} {i}'
                check(v[:index]+v[index+2:width]==w[:index]+w[index+2:width],where)
                for label,j in cols.items():
                    if v[j:j+2]!=w[j:j+2]:
                        for oldval,newval in zip(v[j:j+2],w[j:j+2],strict=True):
                            if oldval!=newval:
                                check(oldval==mark and newval is None,where+' '+label)
                                counts[kind+'原维度占位清空']+=1
                                labels[key].add(label)
                if v[index:index+2]==w[index:index+2]:
                    continue
                for row,mapping in ((v,left),(w,right)):
                    label=mapping.get(v[subject],('',''))[0]
                    p=cols.get(label)
                    expected=tuple(row[p:p+2]) if p is not None else (None,None)
                    check(tuple(row[index:index+2])==expected,where+' 与该行选定维度不符 '+label)
                changed[key][kind]+=1
                counts[kind+'主辅助变化']+=1
                counts['原主辅助占位' if v[index+1]==mark else '原主辅助非空' if v[index+1] else '原主辅助空白']+=1
    for key,(a,b) in sorted(rules.items()):
        if a==b and not changed.get(key):
            continue
        try:
            why=变化原因(a[0],b[0],labels[key])
        except ValueError as exc:
            other.append((key,str(exc),sorted(labels[key])))
            continue
        n=changed[key]
        counts[why]+=sum(n.values())
        counts['选定维度变化科目数']+=int(a[0]!=b[0])
        print(json.dumps([*key,*a,*b,why,n['序时账'],n['余额表']],ensure_ascii=False))
    print(json.dumps(counts,ensure_ascii=False))
    check(not other,f'另有 {len(other)} 项需核实 {other[:4]}')
    return counts


class 变化测试(unittest.TestCase):
    def test_按户科目取证(self):
        self.assertEqual(变化原因('客户','部门',{'客户'}),'占位影响选择')
        self.assertEqual(变化原因('未标注辅助2','部门',set()),'未标注退出选择')
        self.assertEqual(变化原因('客户','客户',{'客户'}),'本维度占位')
        with self.assertRaises(ValueError):
            变化原因('客户','部门',{'供应商'})


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('旧目录',type=Path)
    cli.add_argument('新目录',type=Path)
    cli.add_argument('--占位',required=True)
    args=cli.parse_args()
    核验(args.旧目录,args.新目录,args.占位)
