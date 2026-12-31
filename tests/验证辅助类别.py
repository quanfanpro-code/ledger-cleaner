"""未标注的辅助，只接受可重验的原件证据。"""
import sys
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 读取账表 import 行,表,位置,输入错误
from 原件分户 import 读辅助
from 批量判断 import 候选列
from 清洗账表 import 原始维度
import 辅助类别 as 类


def 示例(journal,balances,period='2025-01~2025-11'):
    books=[]
    for kind,values in [('序时账',journal),('余额表',balances)]:
        b=表(kind,kind+'.xlsx','原文',1,{},[],[],period,[],'确认')
        b.确认项={'辅助格式':'原名分组','占位':'~'}
        for n,value in enumerate(values,2):
            raw,co,code,month=(value,'甲','001','01') if isinstance(value,str) else value
            r=行(位置(b.文件,b.页,n),(co,'','',code),{4:'科目'},(100,0,0,100),
                年份='2025',期间=month,维度原文=raw,行类型='辅助明细' if kind=='余额表' else '')
            读辅助(r,b.确认项)
            b.行.append(r)
        books.append(b)
    return books


class 确认测试(unittest.TestCase):
    def test_确认前后及原文(self):
        books=示例(['【部门：甲办】','【部门：乙办】'],['【甲办】','【乙办】','【无证】'])
        a,b,c=books[1].行
        evidence=类.探查(books)
        self.assertEqual(候选列(a),{})
        self.assertEqual(len(evidence),1)
        saved=类.确认(evidence,['部门'],[])
        类.执行(books,saved)
        self.assertEqual(候选列(a),{'部门':('','甲办')})
        self.assertEqual(候选列(b),{'部门':('','乙办')})
        self.assertEqual(候选列(c),{})
        self.assertEqual(dict(原始维度(a)),{'未标注辅助1':[('','甲办')]})
        self.assertEqual(a.金额,(100,0,0,100))

    def test_整组和缺段(self):
        books=示例(['【项目：公共】【银行档案：甲行】'],['【公共】【甲行】','【甲行】','【甲行】【公共】'])
        类.执行(books,类.确认(类.探查(books),['项目,银行档案'],[]))
        a,b,c=books[1].行
        self.assertEqual(候选列(a),{'项目':('','公共'),'银行档案':('','甲行')})
        self.assertFalse(候选列(b) or 候选列(c))

    def test_实值加占位须有带标的同序原文证据(self):
        books=示例(['【人员：甲】【客户：空项】'],['【甲】【空项】','【甲】【未知】','【空项】【空项】'])
        for b in books:
            b.确认项['占位']='空项'
            for r in b.行:
                r.仅展示=()
                读辅助(r,b.确认项)
        groups=类.探查(books)
        self.assertEqual(groups[0]['可核实'],1)
        类.执行(books,类.确认(groups,['人员,客户'],[]))
        a,b,c=books[1].行
        self.assertEqual(a.位置类别,{'人员':'未标注辅助1','客户':'未标注辅助2'})
        self.assertEqual(候选列(a),{'人员':('','甲')})
        self.assertFalse(候选列(b) or 候选列(c))

    def test_同名多义与越界(self):
        for reason in [['【客户：甲】','【供应商：甲】'],[('【客户：甲】','乙','001','01')],
                       [('【客户：甲】','甲','001','12')],[('【客户：甲】','甲','002','01')],
                       ['【客户：甲公司】'],['【客户：~】']]:
            books=示例(reason,['【甲】','【~】'])
            self.assertFalse(any(g['建议'] for g in 类.探查(books)))

    def test_复用只失效冲突范围(self):
        row=('【部门：乙处】','乙','001','01')
        aux=('【乙处】','乙','001','01')
        books=示例(['【部门：甲处】',row],['【甲处】',aux])
        with self.assertRaises(输入错误):
            类.确认(类.探查(books),['部门'],[])
        saved=类.确认(类.探查(books),['全部=部门'],[])
        self.assertEqual(len(saved),2)
        removed=示例(['【部门：甲处】'],['【甲处】'])
        self.assertEqual(len(类.执行(removed,saved)),1)
        self.assertIn('范围已消失',removed[1].类别记录[-1][-1])
        new=示例(['【部门：甲处】',row,'【项目：甲处】'],['【甲处】',aux])
        类.执行(new,saved)
        self.assertFalse(候选列(new[1].行[0]))
        self.assertEqual(候选列(new[1].行[1]),{'部门':('','乙处')})

    def test_入口原件确认与复跑(self):
        from openpyxl import Workbook, load_workbook
        import tempfile,subprocess,json
        from 验证批量判断 import 入口
        root=Path(tempfile.mkdtemp(prefix='确认类别-'))
        def make(file,rows):
            wb=Workbook()
            for line in rows:
                wb.active.append(line)
            wb.save(root/file)
            return root/file
        j=make('序时.xlsx',[['公司','编码','名称','日期','凭证号','借方','贷方','维度'],
                   ['甲','001','费用','2025-01-05','01',100,0,'【部门：财务处】'],
                   ['甲','001','费用','2025-01-06','02',80,0,'【部门：综合办】']])
        b=make('余额.xlsx',[['公司','编码','名称','期初','借方','贷方','期末','辅助'],
                   ['甲','001','费用',0,180,0,180,None],
                   ['甲','001','费用',0,100,0,100,'【财务处】'],
                   ['甲','001','费用',0,80,0,80,'【综合办】']])
        def run(*args):
            p=subprocess.run([sys.executable,'-B','-X','utf8',str(入口),'--输入',str(j),str(b),*map(str,args)],
                             capture_output=True,encoding='utf8',timeout=30)
            self.assertEqual(p.returncode,0,p.stderr[-350:]+p.stdout[-250:])
        fields='|Sheet|1|公司=A 科目编码=B 科目名称=C 维度组合=H 辅助格式=原名分组 会计期间=2025-01~2025-12 '
        plan=root/'版式.json'
        proof=root/'证据.json'
        run('--生成版式',plan,'--确认','序时账'+fields+'日期=D 凭证号=E 借方=F 贷方=G',
            '余额表'+fields+'期初=D 借方=E 贷方=F 期末=G 空维度控制=是')
        run('--版式方案',plan,'--探查辅助',proof)
        self.assertEqual(json.loads(proof.read_text(encoding='utf-8-sig'))[0]['可核实'],2)
        run('--版式方案',plan,'--辅助证据',proof,'--确认类别','部门','--判断目录',root/'一','--输出目录',root/'首跑')
        run('--复用方案',root/'一'/'已验证方案.json','--判断目录',root/'二','--输出目录',root/'复跑')
        for name in ('首跑','复跑'):
            file=next((root/name).rglob('*_科目余额表.xlsx'))
            wb=load_workbook(file,read_only=True)
            try:
                first,*body=list(wb['余额表'].values)
                self.assertIn('未标注辅助1名称',first)
                self.assertNotIn('部门名称',first)
                self.assertEqual([x[3] for x in body],[None,'财务处','综合办'])
                self.assertEqual([x[4] for x in list(wb['原始辅助余额'].values)[1:]],['财务处','综合办'])
            finally:
                wb.close()

    def test_证据改写和定义冲突(self):
        g=类.探查(示例(['【部门：乙处】'],['【甲处】']))
        with self.assertRaises(输入错误):
            类.确认(g,[],['1=项目@C2'])
        g[0]['建议']=['客户']
        with self.assertRaises(输入错误):
            类.确认(g,['客户'],[])

    def test_复核边界(self):
        books=示例(['【部门：一】'],['【一】'])
        r=books[1].行[0]
        r.行类型='科目汇总'
        self.assertEqual(类.探查(books),[])
        r.行类型='辅助明细'
        r.位置=位置(books[1].文件,'其他页',2)
        with self.assertRaises(输入错误):
            类.探查(books)
        with self.assertRaises(输入错误):
            类.探查([books[1],books[1]])
        other=('【1：二】','甲甲','001','01')
        g=类.探查(示例(['【部门：一】',other],['【一】',('【二】','甲甲','001','01')]))
        self.assertEqual(len(类.确认(g,['1'],[])),1)

    def test_原表定义(self):
        books=示例([],['【仓一】'])
        plan=类.确认(类.探查(books),[],['1=仓库@原表表头C2'])
        类.执行(books,plan)
        self.assertEqual(候选列(books[1].行[0]),{'仓库':('','仓一')})
        with self.assertRaises(输入错误):
            类.确认(类.探查(books),[],['1=仓库'])
