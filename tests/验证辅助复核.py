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
        pending = [r for r in f.结果('清洗核对','待核记录')[1:] if r[2] in ('2001','6601')]
        self.assertEqual(pending,[])

    def test_借款已有明确贷款行优先于金融机构(self):
        f = self.f
        f.原表('序时账',[
            ['短期借款','2001','贷款行:北城银行;金融机构:海风农村信用社',10,0,'2025-01-01','1','甲厂']])
        p = f.执行('--判断目录',f.交换,'--等待秒数',0)
        self.assertEqual(p.returncode,0,p.stderr)
        rows = f.结果('序时账','序时账')[1:]
        self.assertEqual(rows[0][9],'北城银行')
        pending = [r for r in f.结果('清洗核对','待核记录')[1:] if r[2]=='2001']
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


class 原始与单维复核(unittest.TestCase):
    def setUp(self):
        self.f = fixtures.批量判断()
        self.f.setUp()

    def 读核对(self, 页):
        return self.f.结果('清洗核对',页)[1:]

    def test_组合内部门变动主辅助为零而全维与名称可追溯(self):
        f = self.f
        f.原表('序时账',[
            ['应收账款','1122','客户:C01,甲客户;部门:D01,一部',30,0,'2025-01-01','1','甲厂'],
            ['应收账款','1122','客户:C01,甲客户;部门:D02,二部',15,0,'2025-01-02','2','甲厂']])
        f.原表('余额表',[
            ['应收账款','1122','客户:C01,甲客户改名;部门:D01,一部',30.01,0,0,30.01],
            ['应收账款','1122','客户:C01,甲客户改名;部门:D02,二部',14.99,0,0,14.99]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertIn('原始全维差异 2 项',p.stdout)
        self.assertFalse([r for r in self.读核对('跨表辅助差异') if r[1]=='1122'])
        full = [r for r in self.读核对('原始全维差异') if r[1]=='1122']
        self.assertEqual(len(full),2)
        self.assertEqual(sorted(round(r[8],2) for r in full),[-0.01,0.01])
        names = [r for r in self.读核对('名称差异') if 'C01' in r and '甲客户改名' in str(r)]
        self.assertTrue(names)
        self.assertTrue(any('甲客户' in str(r) and ('.xlsx' in str(r)) for r in names))
        self.assertTrue(self.读核对('核对范围'))

    def test_跨角色同码不合并且单侧真实对象保留(self):
        f = self.f
        f.原表('序时账',[
            ['应收账款','1122','客户:T1,同名码客户;部门:D9,部门九',10,0,'2025-01-01','1','甲厂'],
            ['应收账款','1122','客户:C9,单侧客户;部门:T1,同名码部门',5,0,'2025-01-02','2','甲厂']])
        f.原表('余额表',[
            ['应收账款','1122','客户:C10,余额侧客户',15,0,0,15]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        aux = [r for r in self.读核对('跨表辅助差异') if r[1]=='1122']
        self.assertEqual({r[3] for r in aux},{'T1','C9','C10'})
        cross_role = [r for r in self.读核对('名称差异') if '跨角色同码' in str(r) and 'T1' in r]
        self.assertEqual(len(cross_role),1)
        self.assertIn('客户',str(cross_role[0]))
        self.assertIn('部门',str(cross_role[0]))
        full = [str(r[3]) for r in self.读核对('原始全维差异') if r[1]=='1122']
        self.assertTrue(any('客户' in text and 'T1' in text for text in full))
        self.assertTrue(any('部门' in text and 'T1' in text for text in full))

    def test_均无辅助且余额仅汇总无占位差异并标注期间未确证(self):
        f = self.f
        f.原表('序时账',[
            ['销售费用','6601',None,8,0,'2025-01-01','1','甲厂']])
        f.原表('余额表',[
            ['销售费用','6601',None,8,0,0,8]])
        p = f.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertFalse([r for r in self.读核对('跨表辅助差异') if r[1]=='6601'])
        self.assertFalse([r for r in self.读核对('原始全维差异') if r[1]=='6601'])
        scope = [str(r) for r in self.读核对('核对范围')]
        self.assertTrue(any('未确证' in row and '供参考' in row for row in scope))

    def test_无维度明细空组合借贷差额且汇总不双计(self):
        f = self.f
        f.原表('序时账',[
            ['应收账款','1122',None,11,0,'2025-01-01','1','甲厂'],
            ['应收账款','1122',None,0,11,'2025-01-02','2','甲厂'],
            ['应收账款','1122','客户:C1,客户甲',10,0,'2025-01-03','3','甲厂'],
            ['应收账款','1122','客户:C1,客户甲',0,10,'2025-01-04','4','甲厂']])
        f.原表('余额表',[
            ['应收账款','1122',None,20,20,20,20],
            ['应收账款','1122',None,10,10,10,10],
            ['应收账款','1122','客户:C1,客户甲',10,10,10,10]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        full = [r for r in self.读核对('原始全维差异') if r[1]=='1122']
        self.assertEqual(len(full),1)
        self.assertIn('空',full[0][3])
        self.assertEqual(tuple(full[0][4:10]),(11,11,10,10,1,1))
        aux = [r for r in self.读核对('跨表辅助差异') if r[1]=='1122']
        self.assertEqual(len(aux),1)
        self.assertIsNone(aux[0][3])
        self.assertEqual(aux[0][4],'未列明辅助项目')
        self.assertEqual(tuple(aux[0][5:11]),(11,11,10,10,1,1))
        self.assertEqual(len(aux[0]),12)
        self.assertTrue(aux[0][11])

    def test_两表均无明细时仅科目核对(self):
        f = self.f
        f.原表('序时账',[
            ['应收账款','1122',None,10,0,'2025-01-01','1','甲厂'],
            ['应收账款','1122',None,0,10,'2025-01-02','2','甲厂']])
        f.原表('余额表',[
            ['应收账款','1122',None,10,10,10,10]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertFalse([r for r in self.读核对('原始全维差异') if r[1]=='1122'])
        self.assertFalse([r for r in self.读核对('跨表辅助差异') if r[1]=='1122'])
        scope = [r for r in self.读核对('核对范围') if r[2]=='1122']
        self.assertTrue(scope and all('仅科目' in str(r[3]) for r in scope))

    def test_多角色逐角色不重复空项一次且尾列角色(self):
        f = self.f
        f.原表('序时账',[
            ['其他应收款','1221','客户:C1,客户甲',10,0,'2025-01-01','1','甲厂'],
            ['其他应收款','1221','供应商:S1,供应商乙',5,0,'2025-01-02','2','甲厂'],
            ['其他应收款','1221',None,3,0,'2025-01-03','3','甲厂']])
        f.原表('余额表',[
            ['其他应收款','1221',None,19,0,0,19],
            ['其他应收款','1221','客户:C1,客户甲',10,0,0,10],
            ['其他应收款','1221','供应商:S1,供应商乙',8,0,0,8],
            ['其他应收款','1221',None,1,0,0,1]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        aux = [r for r in self.读核对('跨表辅助差异') if r[1]=='1221']
        self.assertEqual(len(aux),2)
        self.assertFalse([r for r in aux if r[4] and '未记录' in str(r[4])])
        supplier = [r for r in aux if r[3]=='S1']
        self.assertEqual(len(supplier),1)
        self.assertEqual(supplier[0][9],-3)
        self.assertIn('供应商',supplier[0][11])
        empty = [r for r in aux if r[3] is None]
        self.assertEqual(len(empty),1)
        self.assertEqual(empty[0][4],'未列明辅助项目')
        self.assertEqual(empty[0][9],2)
        self.assertTrue(empty[0][11])

    def test_跨角色同码按实取角色列单维且科目汇总侧不造空对象(self):
        f = self.f
        f.原表('序时账',[
            ['其他应收款','1221','客户:X,甲',11,11,'2025-01-01','1','甲厂'],
            ['应收账款','1122','客户:K1,客户甲',11,11,'2025-01-02','2','甲厂']])
        f.原表('余额表',[
            ['其他应收款','1221',None,11,11,0,0],
            ['其他应收款','1221','供应商:X,甲',11,11,0,0],
            ['应收账款','1122',None,11,11,0,0]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        aux1221 = [r for r in self.读核对('跨表辅助差异') if r[1]=='1221']
        self.assertEqual(len(aux1221),2,aux1221)
        cust = [r for r in aux1221 if '客户' in str(r[11])]
        supp = [r for r in aux1221 if '供应商' in str(r[11])]
        self.assertEqual(len(cust),1,aux1221)
        self.assertEqual(len(supp),1,aux1221)
        self.assertEqual(cust[0][3],'X')
        self.assertEqual(supp[0][3],'X')
        self.assertFalse([r for r in self.读核对('原始全维差异') if r[1]=='1221'])
        scope1221 = [r for r in self.读核对('核对范围') if r[2]=='1221']
        self.assertTrue(scope1221 and all('不可比' in r[3] for r in scope1221),scope1221)

        aux1122 = [r for r in self.读核对('跨表辅助差异') if r[1]=='1122']
        self.assertEqual(len(aux1122),1,aux1122)
        self.assertEqual(aux1122[0][3],'K1')
        self.assertEqual(aux1122[0][5],11)
        self.assertEqual(aux1122[0][7],0)
        self.assertFalse([r for r in self.读核对('原始全维差异') if r[1]=='1122'])
        scope1122 = [r for r in self.读核对('核对范围') if r[2]=='1122']
        self.assertTrue(scope1122 and any('不可比' in r[3] for r in scope1122),scope1122)

    def test_原始全维产品存货类别同义匹配(self):
        f = self.f
        f.原表('序时账',[
            ['库存商品','1405','产品:R-7,甲材料',40,0,'2025-01-01','1','甲厂']])
        f.原表('余额表',[
            ['库存商品','1405','存货类别:R-7,甲材料',40,0,0,40]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertFalse([r for r in self.读核对('原始全维差异') if r[1]=='1405'])
        self.assertFalse([r for r in self.读核对('跨表辅助差异') if r[1]=='1405'])
        self.assertFalse([r for r in self.读核对('名称差异') if '1405' in [str(x) for x in r]])

    def test_名称似占位词的真实对象不过滤(self):
        f = self.f
        f.原表('序时账',[
            ['其他应收款','1221','客户:未列明项目',7,0,'2025-01-01','1','甲厂']])
        f.原表('余额表',[
            ['其他应收款','1221','客户:未列明项目',9,0,0,9]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间','2025-01~2025-01')
        self.assertEqual(p.returncode,0,p.stderr)
        full = [r for r in self.读核对('原始全维差异') if r[1]=='1221']
        self.assertEqual(len(full),1)
        self.assertIn('未列明项目',full[0][3])
        aux = [r for r in self.读核对('跨表辅助差异') if r[1]=='1221']
        self.assertEqual(len(aux),1)
        self.assertEqual(aux[0][4],'未列明项目')

    def test_指定维度不回退非末级不混算专用只标范围(self):
        import sys
        from pathlib import Path
        sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
        import 辅助复核 as audit
        from 接入专用格式 import 维度来源

        rule = ('收入成本项目','维度:收入成本项目')
        self.assertIsNone(audit._主维度({'业务项目':[('B1','业务一')]},None,'',rule,维度来源)[2])
        self.assertIsNone(audit._主维度({'供应商':[('S1','供一')]},None,'',
                                       ('客户','维度:客户'),维度来源)[2])
        self.assertEqual(audit._主维度({'收入成本项目':[('B2','收入项')]},None,'',rule,维度来源)[2],
                         ('B2','收入项'))
        self.assertEqual(audit._余额选取([
            {'末级':False,'行类型':'科目汇总'},
            {'末级':True,'行类型':'辅助明细'}]),[])

        def 行(side, amount, pos):
            return {'公司':'甲厂','科目':'1122','科目名称':'应收账款','金额':amount,
                    '行类型':'' if side=='序时账' else '辅助明细','末级':True,
                    'dims':{'客户':[('C1','甲')]},'主角色':('往来角色','客户'),
                    '主对象':('C1','甲'),'银行':False,'位置':f'{side}.xlsx/原始第{pos}行'}
        j_rows = [行('序时账',(10,0),i) for i in range(2,28)]
        j_rows[0]['dims'] = {'客户':[('C1','甲旧名')]}
        snaps = [
            {'类别':'序时账','期间':'2025-01','文件':'序时账.xlsx','专用':True,'行':j_rows,
             '角色键':{'客户':('往来角色','客户')}},
            {'类别':'余额表','期间':'2025-01','文件':'余额表.xlsx','专用':True,
             '行':[行('余额表',(9,0),2)],'角色键':{'客户':('往来角色','客户')}}]
        原差异 = [('甲厂','1122','应收账款','C9','原辅助对象',90,0,0,0,90,0)]
        res = audit.比较快照(snaps,原差异,True)
        self.assertEqual(len(res['跨表辅助差异']),1)
        self.assertEqual(res['跨表辅助差异'][0][:11],原差异[0])
        self.assertEqual(res['原始全维差异'],[])
        scope = [r for r in res['核对范围'] if r[2]=='1122']
        self.assertTrue(scope and all('不可比' in r[3] for r in scope))
        names = [r for r in audit._名称差异(snaps) if r[0]=='同码异名']
        self.assertTrue(names)
        self.assertIn('第27行',names[0][8])
        self.assertNotIn('…',names[0][8])

        j2, b2 = 行('序时账',(10,0),2), 行('余额表',(9,0),2)
        b2['dims'] = {'部门':[('D1','一部')]}
        snaps2 = [
            {'类别':'序时账','期间':'2025-01','文件':'序时账.xlsx','专用':False,'行':[j2],
             '角色键':{'客户':('往来角色','客户')}},
            {'类别':'余额表','期间':'2025-01','文件':'余额表.xlsx','专用':False,'行':[b2],
             '角色键':{'部门':('源',3)}}]
        res2 = audit.比较快照(snaps2,原差异,False)
        self.assertEqual(res2['原始全维差异'],[])
        self.assertEqual(len(res2['跨表辅助差异']),1)
        self.assertEqual(res2['跨表辅助差异'][0][:11],原差异[0])
        scope2 = [r for r in res2['核对范围'] if r[2]=='1122']
        self.assertTrue(scope2 and all('不可比' in r[3] for r in scope2))


class 辅助分类转入与主辅助核查(unittest.TestCase):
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

    def 核对页名(self):
        from openpyxl import load_workbook
        wb = load_workbook(next(self.f.输出.rglob('*_清洗核对.xlsx')), read_only=True)
        try:
            return wb.sheetnames
        finally:
            wb.close()

    def test_部门直取与无辅助不进说明待核且全零不计凭证不平保留(self):
        f = self.f
        f.原表('序时账', [
            ['销售费用', '6601', '部门:D01,一部', 5, 0, '2025-01-05', '1', '甲厂'],
            ['管理费用', '6602', None, 7, 0, '2025-01-06', '2', '甲厂'],
        ])
        f.原表('余额表', [
            ['销售费用', '6601', None, 0, 0, 0, 0],
            ['销售费用', '6601', '部门:D01,一部', 0, 0, 0, 0],
            ['管理费用', '6602', None, 7, 0, 0, 7],
        ])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间', '2025-01~2025-01')
        self.assertEqual(p.returncode, 0, p.stderr)
        for 页 in ('来源说明', '分类未传对象', '历史转入说明', '待核汇总', '覆盖变化', '主辅助异常'):
            self.assertIn(页, self.核对页名())
        j_rows = {r[4]: r for r in f.结果('序时账', '序时账')[1:]}
        # 销售费用仅有部门也直取部门，有部门的全零余额行不计入四项全零说明。
        self.assertEqual(j_rows['6601'][8:10], ('D01', '一部'))
        self.assertEqual(j_rows['6601'][6:8], (5, 0))
        # 普通无原始辅助分录主辅助两列留空、金额不变，不进来源说明或待核。
        self.assertEqual(j_rows['6602'][8:10], (None, None))
        self.assertEqual(j_rows['6602'][6:8], (7, 0))
        source = self.核对页('来源说明')
        self.assertFalse(any('四项全零' in str(r[0]) or r[3] in ('6601', '6602') for r in source), source)
        self.assertTrue(self.核对页('待核汇总'))
        self.assertTrue(self.核对页('覆盖变化'))
        pending = self.核对页('待核记录')
        self.assertFalse(any(r[2] in ('6601', '6602') for r in pending), pending)
        self.assertTrue(any('凭证分组借贷发生额不同' in str(r[3]) for r in pending), pending)

    def test_印花税两表主辅助为印花税且分类未传为空(self):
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
        self.assertEqual(self.核对页('分类未传对象'), [])
        j_rows = [r for r in f.结果('序时账', '序时账')[1:] if r[4] == '649901']
        b_rows = [r for r in f.结果('科目余额表', '余额表')[1:] if r[0] == '649901' and r[10] is None]
        self.assertEqual([r[8:10] for r in j_rows], [(None, '印花税')])
        self.assertEqual([r[2:4] for r in b_rows], [(None, '印花税')])
        self.assertFalse([r for r in self.核对页('待核记录') if r[2] == '649901'])

    def test_历史转入充分证明才移出待核并保留凭证金额位置(self):
        f = self.f
        f.原表('序时账', [
            ['应收账款', '1122', None, 50, 0, '2025-01-05', '1', '甲厂'],
            ['应收账款', '1122', '客户:C1,甲客户', -50, 0, '2025-01-05', '1', '甲厂'],
            ['应收账款', '1122', None, 0, 50, '2025-01-06', '2', '甲厂'],
            ['应收账款', '1122', '客户:C1,甲客户', 0, -50, '2025-01-06', '2', '甲厂'],
        ])
        f.原表('余额表', [
            ['应收账款', '1122', None, 50, 50, 0, 0],
            ['应收账款', '1122', '客户:C1,甲客户', 0, 0, 0, 0],
            ['应收账款', '1122', None, 50, 50, 0, 0],
        ])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间', '2025-01~2025-01')
        self.assertEqual(p.returncode, 0, p.stderr)
        moved = self.核对页('历史转入说明')
        self.assertTrue({r[5] for r in moved} >= {'1', '2'}, moved)
        self.assertTrue(all(r[10] and '第' in str(r[10]) and r[11] is not None for r in moved), moved)
        pending = self.核对页('待核记录')
        self.assertFalse([r for r in pending if r[2] == '1122' and '往来' in str(r[3])], pending)

    @staticmethod
    def 合成行(公司, 科目, dims, 实取, rule, 借=0, 贷=0, 类别='序时账', 期末=0, 借发生=None, 贷发生=None,
             期间='2024-01', 日期='2024-01-05', 凭证='1', 行类型=None, 位置序号=2, 原始组合=''):
        if 类别 == '序时账':
            完整 = (借, 贷)
            行类型 = '' if 行类型 is None else 行类型
        else:
            完整 = (0, 借 if 借发生 is None else 借发生, 贷 if 贷发生 is None else 贷发生, 期末)
            行类型 = '辅助明细' if 行类型 is None else 行类型
        return {
            '公司': 公司, '科目': 科目, '科目名称': '测试科目', '金额': (借, 贷) if 类别 == '序时账' else (借, 贷),
            '完整金额': 完整, '行类型': 行类型, '末级': True, 'dims': dims,
            '主角色': None, '主标签': '', '主对象': None, '银行': False,
            '位置': f'原始.xlsx/原始第{位置序号}行', '位置全文': f'原始.xlsx / 原始 第{位置序号}行',
            '源键': ('原始.xlsx', '原始', 位置序号), '期间': 期间, '日期': 日期,
            '凭证类型': '记', '凭证': 凭证, '规则': rule, '原始组合': 原始组合,
            '实取编码名称': 实取,
        }

    def 快照组(self, 序行, 余行, 规则):
        return [
            {'类别': '序时账', '期间': '2024-01~2024-12', '文件': '序时账.xlsx', '专用': False, '行': 序行, '角色键': {}},
            {'类别': '余额表', '期间': '2024-01~2024-12', '文件': '余额表.xlsx', '专用': False, '行': 余行, '角色键': {}},
        ], {(序行[0]['公司'], 序行[0]['科目']): 规则}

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
        self.assertEqual(item['完整金额'], (100, 0))
        self.assertEqual(item['期间'], '2024-01')
        self.assertEqual(item['日期'], '2024-01-05')
        self.assertEqual(item['凭证'], 'V1')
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

    def test_历史转入与强制待判断分类的独立反例(self):
        r8 = ('往来单位或个人', 8, '按科目名称匹配标准规则')

        def 组(尾款期末=0, 缺平=False, 后续活动=False):
            空1 = self.合成行('甲厂', '1122', {}, ('', '往来未记录'), r8, 借=100, 期间='2024-01', 凭证='1', 位置序号=2)
            取1 = self.合成行('甲厂', '1122', {'客户': [('C1', '甲')]}, ('C1', '甲'), r8, 借=-60 if 缺平 else -100, 期间='2024-01', 凭证='1', 位置序号=3)
            j_rows = [空1, 取1]
            if 后续活动:
                j_rows.append(self.合成行('甲厂', '1122', {}, ('', '往来未记录'), r8, 借=10, 期间='2024-03', 日期='2024-03-02', 凭证='9', 位置序号=4))
            b_sum = self.合成行('甲厂', '1122', {}, ('', ''), r8, 类别='余额表', 行类型='科目汇总', 借发生=100, 贷发生=0, 期末=0, 位置序号=5)
            b_obj = self.合成行('甲厂', '1122', {'客户': [('C1', '甲')]}, ('C1', '甲'), r8, 类别='余额表', 位置序号=6)
            b_emp = self.合成行('甲厂', '1122', {}, ('', '未列明辅助项目'), r8, 类别='余额表', 行类型='未列明辅助项目',
                               借发生=100, 贷发生=0, 期末=尾款期末, 位置序号=7)
            序行 = j_rows
            # 余额空项明细借贷与序时累计保持一致，单独用反例改期末。
            if 尾款期末:
                b_emp['完整金额'] = (尾款期末, 100, 0, 尾款期末)
            行们 = (j_rows, [b_sum, b_obj, b_emp])
            warns = [
                ('序时账', 空1['位置全文'], '1122', '往来单位或个人缺值或同一编码名称有冲突'),
                ('余额表', b_emp['位置全文'], '1122', '原行未填辅助名称'),
            ]
            if 后续活动:
                warns.append(('序时账', j_rows[-1]['位置全文'], '1122', '往来单位或个人缺值或同一编码名称有冲突'))
            return 行们, warns

        正常行, 正常警 = 组()
        snaps, rules = self.快照组(正常行[0], 正常行[1], r8)
        out = self.audit.整理辅助待核(snaps, 正常警, rules, self.维度来源)
        self.assertTrue(out['历史转入说明'], out)
        self.assertFalse([w for w in out['待核记录'] if '往来' in w[3]], out['待核记录'])

        for 名, 参数 in (('未分别转平', dict(缺平=True)), ('期末非零', dict(尾款期末=20)), ('此后空项活动', dict(后续活动=True))):
            with self.subTest(反例=名):
                行们, 警 = 组(**参数)
                snaps, rules = self.快照组(行们[0], 行们[1], r8)
                out = self.audit.整理辅助待核(snaps, 警, rules, self.维度来源)
                self.assertEqual(out['历史转入说明'], [], out)
                self.assertEqual(len(out['待核记录']), len(警), out['待核记录'])

        # 显式强制选择与待判断即便满足整科目无辅助或字面条件也留待核。
        j = self.合成行('甲厂', '6602', {}, ('', '项目未记录'), ('归属项目', 7, '本批提供规则'), 借=9)
        b = self.合成行('甲厂', '6602', {}, ('', ''), ('归属项目', 7, '本批提供规则'), 类别='余额表', 行类型='科目汇总')
        snaps, rules = self.快照组([j], [b], j['规则'])
        警 = [('序时账', j['位置全文'], '6602', '原行缺少归属项目，其他原始维度见右侧维度列')]
        out = self.audit.整理辅助待核(snaps, 警, rules, self.维度来源)
        self.assertEqual(len(out['待核记录']), 1)
        j2 = self.合成行('甲厂', '6603', {}, ('', ''), ('辅助维度待核', '维度待核', '原表辅助类型无法唯一归类'), 借=3)
        snaps, rules = self.快照组([j2], [], j2['规则'])
        out = self.audit.整理辅助待核(
            snaps, [('序时账', j2['位置全文'], '6603', '主辅助待判断，未确定对象')], rules, self.维度来源)
        self.assertEqual(len(out['待核记录']), 1)

    def _装修1801样例(self):
        rule = ('项目', 7, '按科目名称匹配标准规则')
        j_hist = self.合成行('甲厂', '1801', {}, ('', '项目未记录'), rule, 借=10,
                             期间='2024-01', 日期='2024-01-31', 凭证='J1', 位置序号=2)
        j_emp = self.合成行('甲厂', '1801', {}, ('', '项目未记录'), rule, 借=-20,
                            期间='2024-02', 日期='2024-02-10', 凭证='V2', 位置序号=3)
        j_p = self.合成行('甲厂', '1801', {'项目': [('P', '业务项目P')]}, ('P', '业务项目P'), rule, 借=20,
                          期间='2024-02', 日期='2024-02-10', 凭证='V2', 位置序号=4)
        b_sum = self.合成行('甲厂', '1801', {}, ('', ''), rule, 类别='余额表', 行类型='科目汇总',
                            借发生=10, 贷发生=0, 期末=20, 位置序号=5)
        b_emp = self.合成行('甲厂', '1801', {}, ('', ''), rule, 类别='余额表',
                            借发生=-10, 贷发生=0, 期末=0, 位置序号=6)
        b_p = self.合成行('甲厂', '1801', {'项目': [('P', '业务项目P')]}, ('P', '业务项目P'), rule, 类别='余额表',
                          借发生=20, 贷发生=0, 期末=20, 位置序号=7)
        序行, 余行 = [j_hist, j_emp, j_p], [b_sum, b_emp, b_p]
        warns = [
            ('序时账', j_hist['位置全文'], '1801', '本行未填所选辅助维度，其他原始维度见右侧维度列'),
            ('序时账', j_emp['位置全文'], '1801', '本行未填所选辅助维度，其他原始维度见右侧维度列'),
            ('余额表', b_emp['位置全文'], '1801', '原行未填辅助名称'),
        ]
        return rule, (j_hist, j_emp, j_p, b_emp), (序行, 余行), warns

    def test_历史转入允许转入前历史空项且位置可查金额不重复(self):
        rule, 目标, (序行, 余行), warns = self._装修1801样例()
        j_hist, j_emp, j_p, b_emp = 目标
        snaps, rules = self.快照组(序行, 余行, rule)
        out = self.audit.整理辅助待核(snaps, warns, rules, self.维度来源)
        self.assertEqual(out['待核记录'], [], out['待核记录'])
        hist = out['历史转入说明']
        self.assertTrue(hist)
        positions = {r[10] for r in hist}
        for r in (j_hist, j_emp, b_emp):
            self.assertIn(r['位置全文'], positions, hist)
        text = '\n'.join(str(x) for r in hist for x in r)
        self.assertIn('转入行', text)
        self.assertIn('历史行', text)
        self.assertIn('余额行', text)
        self.assertIn('业务项目P', text)
        # 凭证已取金额只在对应转入凭证出现一次，不与其它行重复累加。
        self.assertEqual(sum(r[8] for r in hist), 20, hist)
        self.assertEqual(sum(r[6] for r in hist if '转入行' in str(r[12]) or '历史行' in str(r[12])), -10, hist)

    def test_历史转入反例不完整不合角色跨年同日强制均不得消警(self):
        rule, 目标, _, _ = self._装修1801样例()
        j_hist, j_emp, j_p, b_emp = 目标

        def 基础():
            return [dict(r) for r in self._装修1801样例()[2][0]]

        def 跑(序行, 余行, 警):
            snaps, rules = self.快照组(序行, 余行, rule)
            return self.audit.整理辅助待核(snaps, 警, rules, self.维度来源)

        原余 = self._装修1801样例()[2][1]

        # 期末未清
        余 = [dict(r) for r in 原余]
        余[1] = dict(余[1], 完整金额=(-10, -10, 0, 5))
        序 = 基础()
        警 = [('序时账', 序[1]['位置全文'], '1801', '原行缺少项目辅助')]
        out = 跑(序, 余, 警)
        self.assertEqual(out['历史转入说明'], [], '期末未清')

        # 不在同凭证
        序 = 基础()
        序[2] = dict(序[2], 凭证='V9')
        out = 跑(序, 原余, 警)
        self.assertEqual(out['历史转入说明'], [], '不在同凭证')

        # 转后又有空项
        序 = 基础()
        after = self.合成行('甲厂', '1801', {}, ('', '项目未记录'), rule, 借=5,
                            期间='2024-03', 日期='2024-03-01', 凭证='V3', 位置序号=8)
        序.append(after)
        警2 = 警 + [('序时账', after['位置全文'], '1801', '原行缺少项目辅助')]
        out = 跑(序, 原余, 警2)
        self.assertEqual(out['历史转入说明'], [], '转后又有空项')
        self.assertEqual(len(out['待核记录']), 2, '转后又有空项')

        # 不同年（早于转入日但跨年）
        序 = 基础()
        序[0] = dict(序[0], 日期='2023-12-31', 期间='2023-12')
        self.assertEqual(跑(序, 原余, 警)['历史转入说明'], [], '不同年')

        # 同日非本转入凭证顺序不明
        序 = 基础()
        序[0] = dict(序[0], 日期='2024-02-10', 期间='2024-02')
        self.assertEqual(跑(序, 原余, 警)['历史转入说明'], [], '同日顺序不明')

        # 同月但缺具体日期保守拒绝
        序 = 基础()
        序[0] = dict(序[0], 日期='', 期间='2024-02')
        self.assertEqual(跑(序, 原余, 警)['历史转入说明'], [], '同月无日')

        # 余额表无空明细（仅科目汇总）不得凭汇总证明转移
        self.assertEqual(跑(基础(), [原余[0], 原余[2]], 警)['历史转入说明'], [], '余额无空明细')

        # 对方仅其它无关维度且未实际取到
        序 = 基础()
        序[2] = dict(序[2], dims={'部门': [('D1', '一部')]}, 实取编码名称=('', ''))
        self.assertEqual(跑(序, 原余, 警)['历史转入说明'], [], '无关维度未实取')

        # 对方实取了非应取角色（部门抵金额但规则应取项目）
        序 = 基础()
        序[2] = dict(序[2], dims={'部门': [('D1', '一部')]}, 实取编码名称=('D1', '一部'))
        self.assertEqual(跑(序, 原余, 警)['历史转入说明'], [], '对方角色不符')

        # 强制待判断与显式指定辅助不可消警
        序 = 基础()
        警待 = [('序时账', 序[1]['位置全文'], '1801', '主辅助待判断，未确定对象')]
        out = 跑(序, 原余, 警待)
        self.assertTrue(out['历史转入说明'])
        self.assertEqual(len(out['待核记录']), 1, out['待核记录'])
        序[1] = dict(序[1], 辅助指定=('项目', 'P', '业务项目P'))
        out = 跑(序, 原余, [('序时账', 序[1]['位置全文'], '1801', '原行缺少项目辅助')])
        self.assertEqual(len(out['待核记录']), 1, '显式指定不可消警')

    def test_连续期间跨年与中文期及累计区间(self):
        self.assertEqual(self.audit._连续期间(['2024-11', '2024-12', '2025-01']), '2024-11~2025-01')
        self.assertEqual(self.audit._连续期间(['2024-12']), '2024-12')
        self.assertEqual(self.audit._连续期间(['2025年8期', '2025-09']), '2025-08~2025-09')
        self.assertEqual(self.audit._连续期间(['2024-01~2024-03']), '2024-01~2024-03')

    def test_覆盖变化按序时实际月份正规化且待核汇总区分表种(self):
        rule = ('项目', 7, '按科目名称匹配标准规则')
        j1 = self.合成行('甲厂', '6601', {'项目': [('P1', '一')]}, ('P1', '一'), rule,
                         借=5, 期间='2025年8期', 日期='2025-08-05', 位置序号=2)
        j2 = self.合成行('甲厂', '6601', {}, ('', ''), rule,
                         借=0, 期间='2025-08', 日期='2025-08-20', 位置序号=3)
        j3 = self.合成行('甲厂', '6601', {}, ('', ''), rule,
                         借=0, 期间='2025-12', 日期='2025-12-03', 位置序号=4)
        j4 = self.合成行('甲厂', '6601', {'项目': [('P1', '一')]}, ('P1', '一'), rule,
                         借=5, 期间='2026-01', 日期='2026-01-04', 位置序号=5)
        b1 = self.合成行('甲厂', '6601', {'客户': [('C1', '客')]}, ('C1', '客'), rule, 类别='余额表', 位置序号=6)
        b1['期间'] = '2025-01~2025-08'
        snaps = [
            {'类别': '序时账', '期间': '2025-01~2026-12', '文件': 'j', '专用': False,
             '行': [j4, j2, j1, j3], '角色键': {}},
            {'类别': '余额表', '期间': '2025-01~2025-08', '文件': 'b', '专用': False,
             '行': [b1], '角色键': {}},
        ]
        警 = [('序时账', j2['位置全文'], '6601', '凭证分组借贷发生额不同'),
              ('余额表', b1['位置全文'], '6601', '凭证分组借贷发生额不同')]
        out = self.audit.整理辅助待核(snaps, 警, {}, self.维度来源)
        cov = [r for r in out['覆盖变化'] if r[1] == '6601']
        self.assertEqual(len(cov), 1, cov)
        分期 = cov[0][5]
        self.assertNotIn('2025-13', 分期)
        pos_08, pos_12, pos_01 = 分期.index('2025-08'), 分期.index('2025-12'), 分期.index('2026-01')
        self.assertTrue(pos_08 < pos_12 < pos_01, 分期)
        seg_08 = 分期[pos_08:分期.index('；', pos_08) if '；' in 分期[pos_08:] else len(分期)]
        self.assertNotIn('客户', seg_08)
        self.assertIn('1', seg_08)
        self.assertIn('2', seg_08)
        self.assertIn('有值', seg_08)
        汇总 = out['待核汇总']
        self.assertTrue(汇总 and all(('序时账' in r[3] or '余额表' in r[3]) for r in 汇总), 汇总)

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

    def test_literal仅真实原对象且非零才列未传(self):
        r_lit = ('税种或核算项目', 'literal', '印花税', '按科目名称匹配标准规则')
        无维度 = self.合成行('甲厂', '6499', {}, ('', '未列明辅助项目'), r_lit,
                           借=10, 行类型='未列明辅助项目', 位置序号=2)
        全零 = self.合成行('甲厂', '6499', {'税种': [('T1', '印花税')]}, ('', '未列明辅助项目'), r_lit,
                         类别='余额表', 位置序号=3)
        正常 = self.合成行('甲厂', '6499', {'税种': [('T1', '印花税')]}, ('', ''), r_lit,
                         借=10, 位置序号=4)
        snaps = [{'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False, '行': [无维度, 正常], '角色键': {}},
                 {'类别': '余额表', '期间': '2024-01', '文件': 'b', '专用': False, '行': [全零], '角色键': {}}]
        warnings = [(book['类别'], r['位置全文'], r['科目'], '本行未填所选辅助维度，其他原始维度见右侧维度列')
                    for book in snaps for r in book['行']]
        out = self.audit.整理辅助待核(snaps, warnings, {}, self.维度来源)
        未传位置 = {r[5] for r in out['分类未传对象']}
        self.assertEqual(未传位置, {正常['位置全文']}, out['分类未传对象'])
        self.assertIn(全零['位置全文'], {r[5] for r in out['来源说明'] if '四项全零' in str(r[0])}, out['来源说明'])

    def test_唯一银行账户直取纳入主辅助核查且转换配对仍列未覆盖(self):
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
        res = self.audit.比较快照(snaps, [], False)
        self.assertFalse(any('银行账号类' in str(r) for r in res['核对范围']), res['核对范围'])

        配对 = self.合成行('甲厂', '100203', {'银行账号': [('BA1', '工行')]}, ('', ''), bank_rule, 位置序号=5)
        转换 = self.合成行('甲厂', '100204', {'银行账户': [('BA1', '工行')]}, ('', ''), bank_rule, 位置序号=6)
        转换['银行'] = True
        snaps[0]['行'].extend([配对, 转换])
        self.assertFalse(any(r[2] in ('100203', '100204') for r in self.audit.主辅助异常核查(snaps, self.维度来源)))
        res2 = self.audit.比较快照(snaps, [], False)
        self.assertTrue(any('银行账号类2行' in str(r) for r in res2['核对范围']), res2['核对范围'])

    def test_真实组合直取银行账户链路核查与快照标记(self):
        from 读取账表 import 读表
        from 清洗账表 import 原始维度
        f = self.f
        f.原表('序时账', [['银行存款_人民币', '1002.01', '银行账户:001234,一号银行', 10, 10, '2025-01-05', '1', '甲厂']])
        f.原表('余额表', [['银行存款_人民币', '1002.01', '银行账户:001234,一号银行', 10, 10, 0, 0]])
        f.版式['余额表.xlsx']['会计期间'] = '2025-01~2025-01'
        p = f.执行('--序时期间', '2025-01~2025-01')
        self.assertEqual(p.returncode, 0, p.stderr)
        scope = self.核对页('核对范围')
        self.assertFalse(any('银行账号类' in str(r) for r in scope), scope)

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

    def test_主辅助异常警示进待核汇总且核对范围标未覆盖(self):
        rule = ('客户', '维度:客户', '本批提供规则')
        j = self.合成行('甲厂', '1122', {'客户': [('A', '甲')]}, ('A', '乙'), rule, 位置序号=2)
        snaps, rules = self.快照组([j], [], rule)
        异常 = self.audit.主辅助异常核查(snaps, self.维度来源)
        self.assertTrue(异常, 异常)
        out = self.audit.整理辅助待核(snaps, self.audit.主辅助异常警示(异常), rules, self.维度来源)
        self.assertTrue(out['待核记录'], out)
        self.assertTrue(any('主辅助异常' in str(r[2]) for r in out['待核汇总']), out['待核汇总'])

        bank_rule = ('银行账户（名称和账号）', 5, '按科目名称匹配标准规则')
        b_row = self.合成行('甲厂', '1002', {}, ('', ''), bank_rule, 位置序号=3)
        b_row['银行'] = True
        pend_row = self.合成行('甲厂', '6601', {}, ('', ''), ('辅助维度待核', '维度待核', '原表辅助类型无法唯一归类'), 位置序号=4)
        sp_row = self.合成行('甲厂', '6602', {}, ('', ''), rule, 位置序号=5)
        res = self.audit.比较快照([
            {'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False, '行': [b_row, pend_row], '角色键': {}},
            {'类别': '序时账', '期间': '2024-01', '文件': 's', '专用': True, '行': [sp_row], '角色键': {}},
        ], [], False)
        cover = [r for r in res['核对范围'] if '主辅助' in str(r) and '未覆盖' in str(r)]
        self.assertTrue(cover, res['核对范围'])
        self.assertTrue(all('不宣称通过' in str(r) for r in cover), cover)

    def test_历史转入真实工作簿程序占位放行且金额精度与12月(self):
        f = self.f
        f.原表('序时账', [
            ['应收账款', '1122', None, 10, 0, '2024-01-05', '1', '甲厂'],
            ['应收账款', '1122', None, -20, 0, '2024-12-10', '2', '甲厂'],
            ['应收账款', '1122', '客户:C1,甲客户', 20, 0, '2024-12-10', '2', '甲厂'],
        ])
        f.原表('余额表', [
            ['应收账款', '1122', None, 10, 0, 10, 20],
            ['应收账款', '1122', None, -10, 0, 10, 0],
            ['应收账款', '1122', '客户:C1,甲客户', 20, 0, 0, 20],
        ])
        f.版式['余额表.xlsx']['会计期间'] = '2024-01~2024-12'
        p = f.执行('--序时期间', '2024-01~2024-12')
        self.assertEqual(p.returncode, 0, p.stderr)
        moved = self.核对页('历史转入说明')
        self.assertTrue(moved, moved)
        self.assertTrue(any('余额行' in str(r[12]) for r in moved), moved)
        self.assertTrue(any(str(r[3]) == '2024-12' for r in moved), moved)
        text = '\n'.join(str(x) for r in moved for x in r)
        self.assertIn('累计借-10.00/贷0.00', text)
        self.assertIn('10.00/-10.00/0.00/0.00', text)
        self.assertTrue(any('转入行' in str(r[12]) and '（2024-12）' in str(r[12]) for r in moved), moved)
        pending = self.核对页('待核记录')
        self.assertFalse([r for r in pending if r[2] == '1122' and r[3] == '原行未填辅助名称'], pending)
        # 非 choose 辅助原因的不相关警示仍保留。
        self.assertTrue(any('凭证分组借贷发生额不同' in str(r[3]) for r in pending), pending)

        # 大额文本按精度格式化且不走浮点除法；精度参数与12月期间有效。
        self.assertEqual(self.audit._金额说明({'完整金额': (123456789012345, 1, -1)}, 2),
                         '1234567890123.45/0.01/-0.01')
        self.assertEqual(self.audit._金额说明({'完整金额': (123456,)}, 3), '123.456')
        self.assertEqual(self.audit._连续期间(['2024年12月']), '2024-12')
        self.assertEqual(self.audit._连续期间(['2024年12月', '2025-01']), '2024-12~2025-01')

    def test_工作簿分类文字不含内部英文词(self):
        r_lit = ('税种或核算项目', 'literal', '印花税', '按科目名称匹配标准规则')
        j = self.合成行('甲厂', '6499', {'税种': [('T1', '印花税')]}, ('', ''), r_lit,
                        借=10, 位置序号=2)
        snaps = [{'类别': '序时账', '期间': '2024-01', '文件': 'j', '专用': False, '行': [j], '角色键': {}}]
        out = self.audit.整理辅助待核(
            snaps, [('序时账', j['位置全文'], '6499', '本行未填所选辅助维度，其他原始维度见右侧维度列')],
            {}, self.维度来源)
        self.assertTrue(out['分类未传对象'])
        for row in out['分类未传对象']:
            for cell in row:
                self.assertNotIn('literal', str(cell).lower())
                self.assertNotIn('choose', str(cell).lower())


if __name__ == '__main__':
    unittest.main()
