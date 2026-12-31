"""验证借款类金融机构后备取值与多同类候选批量判断。"""
import json
import unittest

import 验证批量判断 as fixtures


class 辅助复核(unittest.TestCase):
    def setUp(self):
        self.f = fixtures.批量判断()
        self.f.setUp()

    def test_借款与非借款仅有金融机构均取原名(self):
        f = self.f
        f.原表('序时账',[
            ['短期借款','2001','金融机构:海风农村信用社',10,0,'2025-01-01','1','甲厂'],
            ['销售费用','6601','金融机构:海风农村信用社',5,0,'2025-01-02','2','甲厂']])
        p = f.执行('--判断目录',f.交换,'--等待秒数',0)
        self.assertEqual(p.returncode,0,p.stderr)
        rows = f.结果('序时账','序时账')[1:]
        loan = next(r for r in rows if r[4]=='2001')
        self.assertIsNone(loan[8])
        self.assertEqual(loan[9],'海风农村信用社')
        self.assertEqual(loan[6:8],(10,0))
        expense = next(r for r in rows if r[4]=='6601')
        self.assertIsNone(expense[8])
        self.assertEqual(expense[9],'海风农村信用社')
        self.assertEqual(expense[6:8],(5,0))
        pending = [r for r in f.结果('清洗核对','转换差异')[1:] if r[2] in ('2001','6601')]
        self.assertEqual(pending,[])

    def test_借款已有明确贷款行优先于金融机构(self):
        f = self.f
        f.原表('序时账',[
            ['短期借款','2001','贷款行:北城银行;金融机构:海风农村信用社',10,0,'2025-01-01','1','甲厂']])
        p = f.执行('--判断目录',f.交换,'--等待秒数',0)
        self.assertEqual(p.returncode,0,p.stderr)
        rows = f.结果('序时账','序时账')[1:]
        self.assertEqual(rows[0][9],'北城银行')
        pending = [r for r in f.结果('清洗核对','转换差异')[1:] if r[2]=='2001']
        self.assertEqual(pending,[])


    def test_错码跨维度漏取均停止交付(self):
        import sys
        sys.path.insert(0,str(fixtures.入口.parent))
        import 辅助复核 as 核
        rules={('甲','1'):('客户','维度:客户',{0:'客户'},'核对')}
        for actual in [('客户','2','甲'),('客户','1','乙'),('供应商','1','甲'),('','','')]:
            with self.subTest(actual=actual), self.assertRaises(核.输入错误):
                snap={('序时账','原','页',3,'甲','1'):('客户','1','甲')}
                核.核对主辅助(snap,{'序时账':[('原','页',3,None,'甲','1',None,*actual)]},rules)

class 清洗边界(unittest.TestCase):
    def setUp(self):
        self.f = fixtures.批量判断()
        self.f.setUp()

    def test_原样输出各编码名称金额空项且不报告原账异常(self):
        f = self.f
        f.原表('序时账',[
            ['应收账款','1122','客户:C1,甲客户',100,0,'2025-01-01','1','甲厂'],
            ['应收账款','1122','客户:C1,乙客户',20,0,'2025-01-01','1','甲厂'],
            ['应付账款','2202','供应商:C1,丙供应商',0,50,'2025-01-01','1','甲厂'],
            ['应收账款','1122',None,10,0,'2025-01-02','2','甲厂'],
            ['应付账款','2202','供应商:C1,丁供应商',0,30,'2025-01-02','2','甲厂']])
        f.原表('余额表',[
            ['应收账款','1122','客户:C1,余额原名',300,0,0,300],
            ['应付账款','2202','供应商:C1,丙供应商',0,50,50,0]])
        f.版式['余额表.xlsx'].update(会计期间='2025-01~2025-01',行规则={'全为明细':True})
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        rows = f.结果('序时账','序时账')[1:]
        self.assertEqual(len(rows),5)
        self.assertEqual([r[4] for r in rows],['1122','1122','2202','1122','2202'])
        self.assertEqual([(r[6],r[7]) for r in rows],[(100,0),(20,0),(0,50),(10,0),(0,30)])
        self.assertIn(('C1','甲客户'),[tuple(r[8:10]) for r in rows])
        self.assertIn(('C1','乙客户'),[tuple(r[8:10]) for r in rows])
        self.assertIn(('C1','丙供应商'),[tuple(r[8:10]) for r in rows])
        self.assertIn(('C1','丁供应商'),[tuple(r[8:10]) for r in rows])
        self.assertIn((None,None),[tuple(r[8:10]) for r in rows])
        b_rows = f.结果('科目余额表','余额表')[1:]
        self.assertEqual([r[0] for r in b_rows],['1122','1122','2202','2202'])
        self.assertEqual([r[2:4] for r in b_rows],[(None,None),('C1','余额原名'),(None,None),('C1','丙供应商')])
        self.assertEqual([(r[6],r[7]) for r in b_rows],[(300,0),(300,0),(0,50),(0,50)])

        wb = fixtures.load_workbook(next(f.输出.rglob('*_清洗核对.xlsx')), read_only=True)
        try:
            self.assertEqual(wb.sheetnames,['读取与取数说明','转换规则','清洗结果核对','转换差异',
                                            '发生额核对','序时账来源','余额表来源'])
            self.assertEqual([r[-1] for r in list(wb['发生额核对'].values)[1:] if not r[2]],['金额不符','金额不符'])
            self.assertTrue(any(r[1]=='来源行数' and r[2:5]==(5,5,0)
                                for r in wb['清洗结果核对'].values))
            self.assertEqual(list(wb['转换差异'].values)[1:],[])
        finally:
            wb.close()


if __name__ == '__main__':
    unittest.main()
