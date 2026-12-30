"""只读逐格结果，按原来源追踪历史退出选择的余额名称，验证新值取自本行。"""
import argparse
from collections import Counter
from contextlib import closing
import csv
import json
from pathlib import Path
import re
import sys

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 清洗账表 import _回读工作簿
from openpyxl import load_workbook


def 检查(ok,msg):
    if not ok:
        raise ValueError(msg)


def 读表(path,title):
    with closing(_回读工作簿(path)) as wb:
        return list(wb[title].values)


def 清单(args,name):
    with (args.上次验收/name).open(encoding='utf-8-sig',newline='') as f:
        for r in csv.DictReader(f):
            if r['年度']==args.年度:
                yield r


def 定位(args):
    expected=Counter()
    for r in 清单(args,'分户辅助变化.csv'):
        if r['变化原因']=='未标注退出选择' and int(r['余额表名称变化行数']):
            expected[r['核算账簿'],r['科目编码']]+=int(r['余额表名称变化行数'])
    targets={}
    found=Counter()
    for r in 清单(args,'逐格差异.csv'):
        if r['工作表']=='余额表' and r['列名']=='辅助核算名称' and not r['新版直读值']:
            co=r['核算账簿']
            key=(co,int(r['单元格'][1:]))
            检查(key not in targets,key)
            targets[key]=r['同步版原值']
    result={}
    for co in sorted({company for company,_ in expected}):
        def rows(root):
            return 读表(next((root/co).glob('*_科目余额表.xlsx')),'余额表')
        old,new=rows(args.旧目录),rows(args.新目录)
        检查(len(old)==len(new) and old[0]==new[0],co)
        for i,(a,b) in enumerate(zip(old,new),1):
            key=(co,i)
            if key not in targets or (co,a[0]) not in expected:
                continue
            检查(not a[3] and a[:3]==b[:3] and a[4:]==b[4:],key)
            found[co,a[0]]+=1
            result[key]=(targets[key],new[0],b)
    检查(found==expected and found,(expected-found,found-expected))
    return result


def 来源(folder,targets):
    file=next(folder.glob('*_清洗核对.xlsx'))
    lines={}
    for r in 读表(file,'余额表来源')[1:]:
        if r[11]:
            key=(r[4],int(r[11]))
            if key in targets:
                检查(key not in lines,key)
                lines[key]=r
    检查(lines.keys()==targets.keys(),list(targets.keys()-lines.keys())[:3])
    return file,lines


def 追踪(args):
    targets=定位(args)
    all_rows=dict(targets)
    cache={}
    with args.差异.open(encoding='utf-8-sig') as f:
        for line in f:
            path,title,addr,field,before,after=json.loads(line)
            if (title,field)!=('余额表','辅助核算名称'):
                continue
            co=Path(path).parts[-2]
            i=int(addr[1:])
            检查(before is None and after,(co,i))
            if (co,i) in targets:
                continue
            if co not in cache:
                cache[co]=读表(next((args.新目录/co).glob('*_科目余额表.xlsx')),'余额表')
            all_rows[co,i]=(None,cache[co][0],cache[co][i-1])
    _,old=来源(args.旧目录,all_rows)
    file,now=来源(args.新目录,all_rows)
    reasons={(r[1],r[2],int(r[4])):r[5].split(' / ',2)[2]
             for r in 读表(file,'读取与取数说明')[1:] if r[3]=='辅助类别' and r[4]}
    raw={}
    for name,page in {(r[0],r[1]) for r in now.values()}:
        with closing(load_workbook(args.原表目录/name,read_only=True,data_only=True)) as wb:
            sheet=wb[page]
            sheet.reset_dimensions()
            for i,(v,) in enumerate(sheet.iter_rows(min_col=args.原文列,max_col=args.原文列,values_only=True),1):
                raw[name,page,i]=v
    out=[]
    extra=[]
    for (co,i),(first,headers,row) in all_rows.items():
        a,b=old[co,i],now[co,i]
        loc=(b[0],b[1],int(b[2]))
        检查(a[:7]==b[:7] and a[10:]==b[10:] and b[5]==row[0] and b[9]==row[3],loc)
        检查(raw[loc]==b[10] and not a[9] and (first is None or first==row[headers.index('未标注辅助1名称')]),loc)
        note=reasons[loc]
        match=re.findall(r'未标注辅助(\d+)为([^，；]+)',note.split('；依据 ')[0])
        slot=''
        if row[3]:
            slot=next(n for n,t in match if t==b[7])
            检查(row[3]==row[headers.index('未标注辅助'+slot+'名称')] and row[3] in raw[loc],loc)
            status='恢复原名称' if first==row[3] else '选定本行其他名称'
        else:
            status='已识别但未选中' if match else '未恢复'
        if first is None:
            status='范围外新增名称'
        (out if first is not None else extra).append((args.年度,co,row[0],row[1],'D'+str(i),*loc,b[10],first,a[9],row[3],b[7],slot,status,note))
    for file,items in ((args.明细,out),(args.明细.with_name(args.明细.stem+'其他.csv'),extra)):
        写出(file,items)
    print(args.年度,len(out),Counter(r[-2] for r in out),Counter(r[-1] for r in out if r[-2]=='未恢复'))
    print('其他逐笔核实',len(extra))
    return targets


def 写出(file,items):
    with file.open('x',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f)
        w.writerow('年度 核算账簿 科目编码 科目名称 成品位置 原文件 原工作表 原行 原文 最初名称 修改前名称 修改后名称 选定类别 取值段 结果 判断依据'.split())
        w.writerows(items)


def 影响(args,targets):
    # 逐格比较包含科目说明插入后引起的整段行号变化。按科目另查实际变更。
    stats=Counter()
    affected=set()
    with (args.证据).open(encoding='utf-8-sig') as f:
        for group in json.load(f):
            if group['可核实']:
                affected.add((group['范围'][2],group['范围'][4]))
    files=set()
    changed=Counter()
    data={}
    with args.差异.open(encoding='utf-8-sig') as f:
        for line in f:
            path,title,addr,field,before,after=json.loads(line)
            co,kind=Path(path).parts[-2:]
            files.add((co,kind))
            stats[title,field]+=1
            if title=='账表说明':
                continue
            检查(title in ('序时账','余额表') and field in ('辅助核算编码','辅助核算名称'),line)
            i=int(addr[1:])
            if path not in data:
                data[path]=读表(next((args.新目录/co).glob('*_'+kind+'.xlsx')),title)
            row=data[path][i-1]
            code=row[0 if title=='余额表' else 4]
            检查((co,code) in affected,(co,code,i))
            if title=='余额表' and (co,i) in targets:
                检查(after==targets[co,i][2][3] and not before,(co,i))
            else:
                changed[co,code,title,field]+=1
    actual=set()
    for co,kind in sorted(files):
        def 说明(root):
            lines=读表(next((root/co).glob('*_'+kind+'.xlsx')),'账表说明')
            return ([r for r in lines if r[0]!='科目主辅助'],
                    {r[1]:r[2:] for r in lines if r[0]=='科目主辅助'})
        a,m=说明(args.旧目录)
        b,n=说明(args.新目录)
        检查(a==b,(co,kind))
        for code in m.keys()|n.keys():
            if m.get(code)!=n.get(code):
                检查((co,code) in affected,(co,code))
                actual.add((co,code))
    print('逐格',stats,'实际变动科目',len(actual),'目标外主表变化',sum(changed.values()),changed.most_common(8))


if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('--年度',required=True)
    p.add_argument('--原文列',type=int,required=True)
    for name in ['上次验收','旧目录','新目录','原表目录','明细','差异','证据']:
        p.add_argument('--'+name,type=Path,required=True)
    args=p.parse_args()
    影响(args,追踪(args))
