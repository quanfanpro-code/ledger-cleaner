"""按已验证版式从原件批量清洗单户账表，核验前后差异，不接受逐笔人工答复。"""
import argparse
from collections import Counter
from contextlib import closing
import json
from pathlib import Path
import subprocess
import sys
from time import monotonic

from 清洗账表 import _回读工作簿, 对比成果
from 原表复核 import 唯一, 对照
import 账表说明
from 批量判断 import 写资料, 输入指纹


def 读(path,title,成品=False):
    with closing(_回读工作簿(path)) as wb:
        data = [tuple(r) for r in wb[title].values]
        if 成品 or '账表说明' in wb.sheetnames:
            账表说明.核验(wb,title,data[0])
        return data


def 比较(kind,old,new,details):
    if old[0]!=new[0] or len(old)!=len(new):
        raise ValueError(f'{kind} 两版表头或行数不一致，请用 --对比成果 查看具体位置。')
    journal=kind=='序时账'
    offset=8 if journal else 2
    base=13 if journal else 11
    counts=Counter()
    changed=Counter()
    roles=Counter()
    dimensions=Counter()
    for n,(a,b) in enumerate(zip(old[1:],new[1:],strict=True),2):
        code=b[4 if journal else 0]
        for i in range(base,len(new[0]),2):
            if any(x not in ('',None) for x in b[i:i+2]):
                dimensions[new[0][i][:-2]]+=1
        if a==b:
            continue
        for i,(x,y) in enumerate(zip(a,b,strict=True)):
            if x!=y and i not in (offset,offset+1):
                changed[new[0][i]]+=1
                details.append((kind,n,code,new[0][i],x,y))
        before,after=a[offset:offset+2],b[offset:offset+2]
        if before!=after:
            what='转为空白' if not any(after) else '原空新增' if not any(before) else '对象或编码变动'
            counts[what]+=1
            roles[code]+=1
            details.append((kind,n,code,what,before,after))
    return dict(结果行=len(new)-1,字段数=len(new[0]),主辅助差异行=counts.total(),转为空白=counts['转为空白'],
                原空新增=counts['原空新增'],对象或编码变动=counts['对象或编码变动'],分科目=roles,
                其他字段差异=changed,原始维度非空行=dimensions)


def 对比版本(old,new):
    report=唯一(new,'清洗核对')
    baseline=唯一(old,'清洗核对')
    selected={}
    changes=[]
    summary={}
    for kind,suffix in [('序时账','序时账'),('余额表','科目余额表')]:
        p,q=唯一(old,suffix),唯一(new,suffix)
        result=读(q,kind,成品=True)
        stats=比较(kind,读(p,kind),result,changes)
        if kind=='余额表':
            with closing(_回读工作簿(p)) as left,closing(_回读工作簿(q)) as right:
                title='原始辅助余额'
                def raw(book):
                    if title not in book.sheetnames:
                        return []
                    if book[title].sheet_state!='hidden':
                        raise ValueError('原始余额明细未隐藏')
                    return [tuple(row) for row in book[title].values]
                a,b=raw(left),raw(right)
                stats['隐藏明细行']=max(0,len(b)-1)
                stats['隐藏明细不同行']=sum(u!=v for u,v in zip(a,b))+abs(len(a)-len(b))
        oldtrace=读(baseline,kind+'来源')[1:]
        trace=读(report,kind+'来源')[1:]
        if len(trace)!=len(oldtrace):
            raise ValueError(kind+' 来源行数变化')
        diff=Counter()
        transitions=Counter()
        for x,y in zip(oldtrace,trace,strict=True):
            if (*x[:7],*x[10:])!=(*y[:7],*y[10:]):
                raise ValueError(f'{kind} 第{y[2]}行原始来源或对应位置变化。')
            if x[7]!=y[7]:
                transitions[(x[7] or '空')+' 改为 '+(y[7] or '空')]+=1
                changes.append((kind,y[-1],y[5],'原行维度',x[7],y[7],y[2]))
            if any(y[8:10]):
                key=(y[4],y[5])
                if not y[7] or selected.setdefault(key,y[7])!=y[7]:
                    raise ValueError(f'{key} 同科目混用维度')
                diff[y[7]]+=1
        stats['主辅助有值行']=diff.total()
        stats['来源维度变化']=transitions
        summary[kind]=stats
    summary['实取主辅助科目数']=len(selected)
    return summary,changes


def 执行(folder,inputs,plan,old,repeat):
    root=folder.resolve()
    root.mkdir(parents=True,exist_ok=False)
    meta=json.loads(plan.read_text(encoding='utf-8-sig'))
    files=[inputs/p['文件'] for p in meta['原表']]
    if any(p.resolve().parent!=inputs.resolve() for p in files):
        raise ValueError('已验证方案文件名须在指定原表目录内。')
    hashes=输入指纹(files)
    report={}
    for stage in (['首跑','复跑'] if repeat else ['首跑']):
        case=root/stage
        prior=plan if stage=='首跑' else root/'首跑'/'方案'/'已验证方案.json'
        args=[sys.executable,'-B','-X','utf8',str(Path(__file__).with_name('清洗账表.py')),
              '--输入',*map(str,files),'--复用方案',str(prior),'--判断目录',str(case/'方案'),
              '--输出目录',str(case/'成品')]
        start=monotonic()
        proc=subprocess.run(args,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,encoding='utf-8')
        (root/(stage+'.log')).write_text(proc.stdout,encoding='utf-8-sig')
        if proc.returncode:
            raise ValueError(proc.stdout)
        report[stage+'进程秒']=round(monotonic()-start,2)
        print(folder.name,stage,proc.stdout.splitlines()[-2],flush=True)
        if stage=='首跑':
            first=case/'成品'
        else:
            对比成果(first,case/'成品',root/'复跑差异.jsonl')
            report['复跑差异单元格']=0
    report['逐项对比'],changes=对比版本(old,first)
    with (root/'逐项差异.jsonl').open('x',encoding='utf-8-sig') as f:
        for change in changes:
            print(json.dumps(change,ensure_ascii=False,default=str),file=f)
    report['原件独立核验']=对照(inputs,plan,first)
    report['原件指纹一致']=hashes==输入指纹(files)
    写资料(root,'验收结果.json',report)
    for kind in ('序时账','余额表'):
        s=report['逐项对比'][kind]
        print(folder.name,kind,s['结果行'],'行，主辅助变化',s['主辅助差异行'],'行，其他差异',dict(s['其他字段差异']))
        if s['其他字段差异'] or s.get('隐藏明细不同行') or not report['原件指纹一致']:
            raise ValueError('原件、其他字段或隐藏明细有变化，请查看验收结果。')


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--任务文件',type=Path,help='按 JSON 清单处理多套账')
    parser.add_argument('--原表目录',type=Path)
    parser.add_argument('--输出目录',type=Path)
    parser.add_argument('--账套',action='append',nargs=3,metavar=('名称','已验证方案','旧成果目录'))
    parser.add_argument('--复跑',action='store_true')
    args=parser.parse_args()
    if args.任务文件:
        if args.原表目录 or args.输出目录 or args.账套 or args.复跑:
            parser.error('任务文件与其他参数不能混用。')
        task=json.loads(args.任务文件.read_text(encoding='utf-8-sig'))
        args.原表目录=Path(task['原表目录'])
        args.输出目录=Path(task['输出目录'])
        args.账套=task['账套']
        args.复跑=task.get('复跑') is True
    if not args.原表目录 or not args.输出目录 or not args.账套:
        parser.error('需要原表目录、输出目录和至少一套账。')
    for name,plan,old in args.账套:
        if not name or Path(name).name!=name or name in ('.','..'):
            parser.error('账套名称不能是路径。')
        执行(args.输出目录/name,args.原表目录,Path(plan),Path(old),args.复跑)


if __name__=='__main__':
    main()
