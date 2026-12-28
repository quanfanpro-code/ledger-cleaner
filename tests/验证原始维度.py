"""独立核查主表、原始维度、金额和待核的边界。"""
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook
import 验证清洗
import 验证模型确认列

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from 清洗账表 import 准备输出
from 读取账表 import 行, 表, 位置


class 原始维度(unittest.TestCase):
    def test_数字分段保留原值金额且无待核(self):
        def 来源(kind, data):
            return 表(kind,kind,'明细',1,{},data,[],'2025-01',[],'分列')
        def 一行(code,amt,aux=''):
            row = 行(位置('源','明细',2),('甲','','',code),{4:'货款'},amt)
            row.辅助指定 = (aux,aux,'')
            return row
        j = 来源('序时账',[一行('220201',(0,20)),一行('2202.02',(0,30))])
        b = 来源('余额表',[一行('220201',(0,0,20,-20),'甲厂'),一行('2202.02',(0,0,30,-30))])
        rules = {c:('往来',8) for c in ('220201','2202.02')}
        results,traces,checks,warnings = 准备输出([j,b],rules,dict.fromkeys(rules,'货款'),lambda r:r.辅助指定,{'2202':'应付账款'})
        self.assertEqual([r[10:12] for r in results['序时账']],[('2202','应付账款')]*2)
        self.assertEqual([t[5] for t in traces['序时账']],['220201','2202.02'])
        self.assertEqual([(r[4],r[6],r[7]) for r in results['序时账']],[('220201',0,20),('2202.02',0,30)])
        self.assertEqual([(r[2],r[4],r[6],r[7],r[8]) for r in results['余额表']],
                         [('甲厂',0,0,20,-20),(None,0,0,30,-30)])
        self.assertTrue(checks)
        self.assertTrue(all(c[2]==c[3] and c[4]==0 for c in checks))
        self.assertEqual(warnings,[])

    def test_不能跳过有金额的待核对象(self):
        j = 行(位置('序时账','明细',2),('甲','','','1122'),{4:'应收账款'},(30,0))
        b = 行(位置('余额表','明细',2),j.编码,j.名称,(0,30,0,30),行类型='待核辅助',辅助记录=('','01','甲厂'))
        books=[表(kind,kind,'明细',1,{},[row],[],'2025-01',[],'分列') for kind,row in [('序时账',j),('余额表',b)]]
        results,traces,checks,warnings = 准备输出(books,{'1122':('往来',8)},{'1122':'应收账款'},
                       lambda r: ('01','甲厂','待核') if r is b else ('','',''),{'1122':'应收账款'})
        self.assertEqual([(t[8],t[9]) for t in traces['余额表']],[('01','甲厂')])
        self.assertEqual([(r[2],r[3],r[6],r[7],r[8]) for r in results['余额表']],[('01','甲厂',30,0,30)])
        self.assertEqual([r[6:8] for r in results['序时账']],[(30,0)])
        self.assertTrue(checks)
        self.assertTrue(all(c[2]==c[3] and c[4]==0 for c in checks))
        self.assertTrue(any(w[0]=='余额表' and w[2]=='1122' and w[3]=='待核' for w in warnings))

    def test_专用多维度与空年度规则(self):
        from 清洗账表 import 账户规则, 输入错误
        row = 行(位置('源','明细',2),('甲','','','1475'),{4:'合同履约成本'},(0,20))
        book = 表('序时账','源','明细',1,{},[row],[],'2025-01',[],'专用格式',补充核对=[])
        dims = {'1475':{'客户','项目编号'}}
        with self.assertRaisesRegex(输入错误,'1475.*客户.*项目编号'):
            账户规则([book],{}, {},{},dims)
        rules = {'1475':['合同履约成本','项目编号','专用格式:项目编号']}
        for actual in (dims,{}):
            chosen,_,_=账户规则([book],rules,rules,{},actual)
            self.assertEqual(chosen['1475'][1],'专用格式:项目编号')
        with self.assertRaisesRegex(输入错误,'未在原表找到'):
            账户规则([book],rules,rules,{},{'1475':{'客户'}})

    def test_专用格式多对象不扩行(self):
        case=验证清洗.清洗行为()
        case.setUp()
        out=case.run_skill(files=case.make_special(dated=True))
        for kind,n in [('序时账',13),('余额表',11)]:
            wb=load_workbook(next(out.glob('*_'+('科目余额表' if kind=='余额表' else kind)+'.xlsx')))
            sheet=wb[kind]
            rows=list(sheet.values)
            header=rows[0]
            self.assertGreater(len(header),n)
            for i in range(n+1,len(header)+1):
                self.assertFalse(any(c.hidden and c.min<=i<=c.max for c in sheet.column_dimensions.values()))
            if kind=='序时账':
                self.assertEqual(len(rows),3)
                self.assertEqual(rows[2][header.index('供应商编码')],'0001；0002')
                self.assertEqual(rows[2][header.index('部门名称')],'采购部')
            else:
                self.assertEqual(wb['原始辅助余额'].sheet_state,'hidden')
                raw=list(wb['原始辅助余额'].values)
                self.assertEqual(len(raw),4)
                self.assertEqual(raw[3][2:9],('部门','001','采购部',-25,0,100,-125))
                self.assertTrue(all(row[header.index('部门名称')] is None for row in rows[1:]))
            wb.close()

    def test_分列余额同源才可并排(self):
        case=验证模型确认列.模型确认列()
        case.setUp()
        file=case.写表('示例.xlsx',[
            ['科目','名称','期初','借','贷','期末','户','客户号','单位','项目号','项目'],
            ['1122','应收账款',0,10,0,10,'甲','01','一厂','001','项目一'],
            ['1122','应收账款',0,20,0,20,'甲','01','一厂','002','项目二'],
            ['1122','应收账款',0,30,0,30,'甲','02','二厂','003','项目三']])
        plan=case.写方案(file.name,{'类型':'余额表','工作表':'明细','表头末行':1,'辅助维度':['客户','项目'],
            '列':dict(zip('科目编码 科目名称 期初 借方 贷方 期末 公司 客户编码 客户 项目编码 项目'.split(),'ABCDEFGHIJK'))})
        res=case.跑(file,'--版式方案',str(plan))
        rows=case.结果行(res,'余额表')
        self.assertEqual([r[6] for r in rows],[30,30])
        self.assertEqual(rows[0][11:],('01','一厂',None,None))
        self.assertEqual(rows[1][11:],('02','二厂','003','项目三'))
