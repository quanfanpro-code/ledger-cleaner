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

    def test_借款多同类候选限制可选并列入批量判断(self):
        f = self.f
        f.原表('序时账',[
            ['短期借款','2001','贷款行:北城银行;借款银行:南港银行;项目:P1,一号项目',10,0,'2025-01-01','1','甲厂'],
            ['短期借款','2001','贷款行:北城银行;借款银行:南港银行',5,0,'2025-01-02','2','甲厂']])
        p = f.执行('--判断目录',f.交换,'--等待秒数',0)
        self.assertNotEqual(p.returncode,0)
        self.assertIn('待判断',p.stderr)
        items = json.loads((f.交换/'待判断.json').read_text(encoding='utf-8-sig'))['事项']
        matched = [x for x in items if x['科目编码']=='2001']
        self.assertEqual(len(matched),1)
        self.assertEqual(set(matched[0]['可选']),{'贷款行','借款银行'})



class 主辅助核查(unittest.TestCase):
    def setUp(self):
        import sys
        from pathlib import Path
        sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
        import 辅助复核 as audit
        from 接入专用格式 import 维度来源
        self.audit, self.维度来源 = audit, 维度来源
        self.f = fixtures.批量判断()
        self.f.setUp()

    def 核对页(self, 页):
        return self.f.结果('清洗核对', 页)[1:]

    def test_印花税两表主辅助为印花税(self):
        f = self.f
        f.原表('序时账', [
            ['税金及附加_印花税', '649901', '税种:印花税', 10, 0, '2025-01-03', '1', '甲厂'],
        ])
        f.原表('余额表', [
            ['税金及附加_印花税', '649901', None, 10, 0, 0, 10],
            ['税金及附加_印花税', '649901', '税种:印花税', 10, 0, 0, 10],
        ])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间', '2025-01~2025-01')
        self.assertEqual(p.returncode, 0, p.stderr)
        j_rows = [r for r in f.结果('序时账', '序时账')[1:] if r[4] == '649901']
        b_rows = [r for r in f.结果('科目余额表', '余额表')[1:] if r[0] == '649901' and r[10] is None]
        self.assertEqual([r[8:10] for r in j_rows], [(None, '印花税')])
        self.assertEqual([r[2:4] for r in b_rows], [(None, '印花税')])
        self.assertFalse([r for r in self.核对页('转换差异') if r[2] == '649901'])

    @staticmethod
    def 合成行(公司, 科目, dims, 实取, rule, 类别='序时账', 行类型=None, 位置序号=2):
        return {
            '公司': 公司, '科目': 科目, '科目名称': '测试科目', 'dims': dims, '规则': rule,
            '行类型': ('' if 行类型 is None else 行类型) if 类别 == '序时账' else (行类型 or '辅助明细'),
            '位置全文': f'原始.xlsx / 原始 第{位置序号}行', '期间': '2024-01', '实取编码名称': 实取,
        }


    def test_保存快照补存字段与关联实取另存实际编码名称(self):
        from types import SimpleNamespace
        from 读取账表 import 位置
        rule = ('归属项目', 7, '按科目名称匹配标准规则')
        row = SimpleNamespace(
            编码=('甲厂', '', '', '6601', '', '', '', '', ''), 名称={4: '测试科目'}, 行类型='',
            末级=True, 辅助记录=None, 金额=(100, 0), 期间='2024-01', 日期='2024-01-05',
            类型='记', 凭证='V1', 位置=位置('序时账.xlsx', '原始', 2))
        book = SimpleNamespace(类别='序时账', 期间='2024-01', 文件='序时账.xlsx', 补充核对=None, 行=[row])
        snaps = self.audit.保存快照([book], {'6601': rule}, lambda r: {'项目': [('P1', '一号')]}, self.维度来源)
        item = snaps[0]['行'][0]
        self.assertEqual(item['期间'], '2024-01')
        self.assertEqual(item['位置全文'], str(row.位置))
        self.assertEqual(item['规则'], rule)
        # 实取依据必须来自实际 t[8:10]，不能用原主对象冒充。
        item['源键'] = ('序时账.xlsx', '原始', 2)
        trace = ('序时账.xlsx', '原始', 2, None, '甲厂', '6601', None, '项目', 'REAL', '实际名称', None, 2)
        self.audit.关联实取角色(snaps, {'序时账': [trace]}, {'6601': rule}, self.维度来源)
        self.assertEqual(item['实取编码名称'], ('REAL', '实际名称'))

    def test_独立主辅助核查双侧漏取错码跨类指定项且literal不混入(self):
        self.assertTrue(hasattr(self.audit, '主辅助异常核查'), '缺少独立可调用的主辅助异常核查')
        r7 = ('归属项目', 7, '按科目名称匹配标准规则')
        r_dim = ('客户', '维度:客户', '本批提供规则')
        r_lit = ('税种或核算项目', 'literal', '印花税', '按科目名称匹配标准规则')
        j1 = self.合成行('甲厂', '6601', {'项目': [('P1', '一号')]}, ('', ''), r7, 位置序号=2)
        b1 = self.合成行('甲厂', '6601', {'项目': [('P1', '一号')]}, ('', ''), r7, 类别='余额表', 位置序号=3)
        j2 = self.合成行('甲厂', '6602', {'项目': [('P1', '一号')]}, ('P2', '一号'), r7, 位置序号=4)
        j3 = self.合成行('甲厂', '6603', {'项目': [('P1', '一号')], '部门': [('D1', '一部')]}, ('D1', '一部'), r7, 位置序号=5)
        j4 = self.合成行('甲厂', '6604', {'客户': [('C1', '甲')], '部门': [('D1', '一部')]}, ('D1', '一部'), r_dim, 位置序号=6)
        j5 = self.合成行('甲厂', '6499', {'税种': [('T1', '印花税')]}, ('', ''), r_lit, 位置序号=7)
        b2 = self.合成行('甲厂', '6602', {'项目': [('P1', '一号')]}, ('P1', '一号'), r7, 类别='余额表', 位置序号=8)
        b3 = self.合成行('甲厂', '6603', j3['dims'], ('P1', '一号'), r7, 类别='余额表', 位置序号=9)
        b4 = self.合成行('甲厂', '6604', j4['dims'], ('C1', '甲'), r_dim, 位置序号=10)
        b5 = self.合成行('甲厂', '6499', j5['dims'], ('', ''), r_lit, 类别='余额表', 位置序号=11)
        r_loan = ('贷款银行', 'loan', '按科目名称匹配标准规则')
        j6 = self.合成行('甲厂', '2001', {'贷款行': [('B1', '北城银行')]}, ('', ''), r_loan, 位置序号=12)
        b6 = self.合成行('甲厂', '2001', {'贷款行': [('B1', '北城银行')]}, ('', '北城银行'), r_loan,
                         类别='余额表', 位置序号=13)
        snaps = [
            {'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False,
             '行': [j1, j2, j3, j4, j5, j6], '角色键': {}},
            {'类别': '余额表', '期间': '2024-01', '文件': 'b', '专用': False,
             '行': [b1, b2, b3, b4, b5, b6], '角色键': {}},
        ]
        rows = self.audit.主辅助异常核查(snaps, self.维度来源)
        self.assertTrue(all(len(r) == 13 for r in rows), rows)
        kinds = {}
        for r in rows:
            kinds.setdefault((r[2], r[5]), []).append(r)
        # 两侧都漏取也要双双抓出（跨表差额为 0 也逃不掉）。
        self.assertEqual(len(kinds.get(('6601', '有值漏取'), [])), 2, rows)
        self.assertIn(('6602', '错误编码'), kinds)
        self.assertIn(('6603', '跨类替代'), kinds)
        self.assertIn(('6604', '跨类替代'), kinds)
        self.assertIn(('2001', '有值漏取'), kinds)
        self.assertFalse(any(r[2] == '6499' for r in rows), rows)
        warnings = self.audit.主辅助异常警示(rows)
        self.assertEqual(len(warnings), len(rows))
        self.assertTrue(all('主辅助异常' in w[3] for w in warnings))

    def test_客户供应商同码同名实取正确不报且真缺trace实取为空仍报漏取(self):
        rule = ('供应商', '维度:供应商', '本批提供规则')
        ok = self.合成行('甲厂', '220201', {'客户': [('C1', '同名单位')], '供应商': [('C1', '同名单位')]},
                         ('C1', '同名单位'), rule, 位置序号=2)
        miss = self.合成行('甲厂', '220202', {'客户': [('C1', '同名单位')], '供应商': [('C1', '同名单位')]},
                           ('', ''), rule, 位置序号=3)
        ok['源键'] = ('序时账.xlsx', '原始', 2)
        miss['源键'] = ('序时账.xlsx', '原始', 3)
        snaps = [{'类别': '序时账', '期间': '2024-01', '文件': '序时账.xlsx', '专用': False,
                  '行': [ok, miss], '角色键': {}}]
        trace = ('序时账.xlsx', '原始', 2, None, '甲厂', '220201', None, '供应商', 'C1', '同名单位', None, 2)
        self.audit.关联实取角色(snaps, {'序时账': [trace]}, {}, self.维度来源)
        self.assertEqual(ok['实取编码名称'], ('C1', '同名单位'))
        self.assertIsNone(miss['实取编码名称'])
        rows = self.audit.主辅助异常核查(snaps, self.维度来源)
        self.assertFalse([r for r in rows if r[2] == '220201'], rows)
        self.assertEqual([r[5] for r in rows if r[2] == '220202'], ['有值漏取'], rows)


    def test_主辅助编码名称同查与原无码造码及真实占位名(self):
        rule = ('客户', '维度:客户', '本批提供规则')
        a1 = self.合成行('甲厂', '112201', {'客户': [('A', '甲')]}, ('A', '乙'), rule, 位置序号=2)
        a2 = self.合成行('甲厂', '112202', {'客户': [('A', '甲')]}, ('', '甲'), rule, 位置序号=3)
        a3 = self.合成行('甲厂', '112203', {'客户': [('', '甲')]}, ('M1', '甲'), rule, 位置序号=4)
        b4 = self.合成行('甲厂', '112204', {'客户': [('', '未列明项目')]}, ('', '未列明项目'), rule, 位置序号=5)
        snaps = [{'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False,
                  '行': [a1, a2, a3, b4], '角色键': {}}]
        rows = self.audit.主辅助异常核查(snaps, self.维度来源)
        by_subj = {}
        for r in rows:
            by_subj.setdefault(r[2], []).append(r)
        self.assertTrue(by_subj.get('112201'), rows)
        self.assertTrue(by_subj.get('112202'), rows)
        self.assertTrue(by_subj.get('112203'), rows)
        self.assertFalse(by_subj.get('112204'), rows)

        # 实取必须取自实际 t[8:10]，不能用原主对象掩盖错取。
        a5 = self.合成行('甲厂', '112205', {'客户': [('A', '甲')]}, ('A', '甲'), rule, 位置序号=6)
        a5['主角色'], a5['主对象'] = ('往来角色', '客户'), ('A', '甲')
        a5['源键'] = ('序时账.xlsx', '原始', 6)
        snaps2 = [{'类别': '序时账', '期间': '2024-01', '文件': '序时账.xlsx', '专用': False,
                   '行': [a5], '角色键': {}}]
        trace = ('序时账.xlsx', '原始', 6, None, '甲厂', '112205', None, '客户', 'A', '乙', None, 2)
        self.audit.关联实取角色(snaps2, {'序时账': [trace]}, {}, self.维度来源)
        self.assertEqual(a5['实取编码名称'], ('A', '乙'))
        self.assertTrue(self.audit.主辅助异常核查(snaps2, self.维度来源))

    def test_唯一银行账户直取纳入主辅助核查(self):
        bank_rule = ('银行账户（名称和账号）', 5, '按科目名称匹配标准规则')
        j1 = self.合成行('甲厂', '100201', {'银行账户': [('BA1', '工行')]}, ('', ''), bank_rule, 位置序号=2)
        b1 = self.合成行('甲厂', '100201', {'银行账户': [('BA1', '工行')]}, ('', ''), bank_rule,
                         类别='余额表', 位置序号=3)
        j2 = self.合成行('甲厂', '100202', {'银行账户': [('BA1', '工行')]}, ('BA2', '工行'), bank_rule, 位置序号=4)
        角色键 = {k: self.audit._角色键(k, self.维度来源) for k in ('银行账户', '银行账号')}
        snaps = [
            {'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False, '行': [j1, j2], '角色键': dict(角色键)},
            {'类别': '余额表', '期间': '2024-01', '文件': 'b', '专用': False, '行': [b1], '角色键': dict(角色键)},
        ]
        rows = self.audit.主辅助异常核查(snaps, self.维度来源)
        self.assertEqual(sum(r[5] == '有值漏取' for r in rows), 2, rows)
        self.assertTrue(any(r[2] == '100202' and r[5] == '错误编码' for r in rows), rows)
        配对 = self.合成行('甲厂', '100203', {'银行账号': [('BA1', '工行')]}, ('', ''), bank_rule, 位置序号=5)
        转换 = self.合成行('甲厂', '100204', {'银行账户': [('BA1', '工行')]}, ('', ''), bank_rule, 位置序号=6)
        转换['银行'] = True
        snaps[0]['行'].extend([配对, 转换])
        self.assertFalse(any(r[2] in ('100203', '100204') for r in self.audit.主辅助异常核查(snaps, self.维度来源)))
    def test_真实组合直取银行账户链路核查与快照标记(self):
        from 读取账表 import 读表
        from 清洗账表 import 原始维度
        f = self.f
        f.原表('序时账', [['银行存款_人民币', '1002.01', '银行账户:001234,一号银行', 10, 10, '2025-01-05', '1', '甲厂']])
        f.原表('余额表', [['银行存款_人民币', '1002.01', '银行账户:001234,一号银行', 10, 10, 0, 0]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间', '2025-01~2025-01')
        self.assertEqual(p.returncode, 0, p.stderr)
        from openpyxl.utils import column_index_from_string
        plans = {}
        for name in ('序时账.xlsx', '余额表.xlsx'):
            plan = dict(f.版式[name])
            plan['列'] = {k: column_index_from_string(v) - 1 for k, v in plan['列'].items()}
            plans[name] = plan
        books = [读表(f.目录 / name, kind, layout=plans[name], company_hint='甲厂' if kind == '余额表' else None,
                      period_hint='2025-01~2025-01' if kind == '余额表' else None)
                 for name, kind in (('序时账.xlsx', '序时账'), ('余额表.xlsx', '余额表'))]
        rule = ('银行账户（名称和账号）', 5, '按科目名称匹配标准规则')
        rules = {r.编码[3]: rule for b in books for r in b.行}
        snaps = self.audit.保存快照(books, rules, 原始维度, self.维度来源)
        for book in snaps:
            self.assertTrue(all(r['银行'] and r['真实维度组合'] for r in book['行']), book['行'])
            for r in book['行']:
                r['实取编码名称'] = ('001234', '一号银行')
        self.assertEqual(self.audit.主辅助异常核查(snaps, self.维度来源), [])
        for book in snaps:
            for r in book['行']:
                r['实取编码名称'] = ('', '')
        self.assertEqual(sum(r[5] == '有值漏取' for r in self.audit.主辅助异常核查(snaps, self.维度来源)), 2)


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
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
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
        self.assertEqual(len(b_rows),2)
        self.assertEqual([r[0] for r in b_rows],['1122','2202'])
        self.assertEqual([(r[6],r[7]) for r in b_rows],[(300,0),(0,50)])

        wb = fixtures.load_workbook(next(f.输出.rglob('*_清洗核对.xlsx')), read_only=True)
        try:
            self.assertEqual(wb.sheetnames,['读取与取数说明','转换规则','清洗结果核对','转换差异',
                                            '序时账来源','余额表来源'])
            self.assertTrue(any(r[1]=='来源行数' and r[2:5]==(5,5,0)
                                for r in wb['清洗结果核对'].values))
            self.assertEqual(list(wb['转换差异'].values)[1:],[])
        finally:
            wb.close()


if __name__ == '__main__':
    unittest.main()
