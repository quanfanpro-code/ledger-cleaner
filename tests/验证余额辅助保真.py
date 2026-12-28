"""用合成账表验证余额表通用维度列：汇总只留科目、真实辅助明细保真。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook


入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'
流水 = ['记账时间','凭证编号','凭证种类','编号','业务说明','科目编号','科目名称','借方发生额','贷方发生额']
余额 = ['科目编号','科目名称','借贷方向','是否明细科目','科目级次',
        '账面期初数','账面借方发生额','账面贷方发生额','账面期末数',
        '核算维度编码','核算维度名称','核算维度类型']


class 余额辅助保真(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='余额辅助保真-'))

    def 写(self, name, rows):
        book = Workbook()
        sheet = book.active
        sheet.append(['公司名称：甲公司'])
        sheet.append(['2025年1月至1月'])
        for row in rows:
            sheet.append(row)
        path = self.目录 / (name + '.xlsx')
        book.save(path)
        return path

    def 跑(self, files, *extra):
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from 模拟模型确认 import 追加方案
        extra = 追加方案(files, extra)
        result = subprocess.run(
            [sys.executable, str(入口), '--输入', *map(str, files), '--输出目录', str(self.目录), *extra],
            capture_output=True, encoding='utf-8')
        self.assertEqual(result.returncode, 0, result.stderr)
        return Path(result.stdout.split('成果目录：')[-1].strip()) if '成果目录：' in result.stdout else result

    def 读(self, out, tab):
        label = {'序时账':'序时账', '余额表':'科目余额表'}.get(tab, '清洗核对')
        file, = out.glob(f'*_{label}.xlsx')
        book = load_workbook(file, read_only=True, data_only=True)
        try:
            return list(book[tab].values)[1:]
        finally:
            book.close()

    def 凭证明细(self):
        return [*流水, '产品编码', '产品名称']

    def test_通用维度列保留存货汇总和真实明细(self):
        凭 = self.写('凭', [
            self.凭证明细(),
            ['2025-1-5','01','记','1','入库','1405','库存商品',40,0,'C01','A材料'],
            ['2025-1-5','01','记','2','入库','1405','库存商品',60,0,'C02','B材料'],
            ['2025-1-5','01','记','3','采购','2202','应付账款',0,100,None,None],
        ])
        余 = self.写('余', [
            余额,
            ['1405','库存商品','借','是',1,0,100,0,100,None,None,None],
            ['1405','库存商品','借','是',None,0,40,0,40,'C01','A材料','存货类别'],
            ['1405','库存商品','借','是',None,0,60,0,60,'C02','B材料','存货类别'],
            ['2202','应付账款','贷','是',1,0,0,100,100,None,None,None],
        ])
        out = self.跑([凭,余])
        明细 = [r for r in self.读(out,'余额表') if r[0]=='1405']
        汇总 = [r for r in 明细 if not any(r[2:4])]
        self.assertEqual(len(汇总), 1)
        self.assertEqual(汇总[0][6], 100)
        self.assertEqual({(r[2],r[3],r[6]) for r in 明细 if any(r[2:4])},
                         {('C01','A材料',40),('C02','B材料',60)})
        self.assertFalse([r for r in self.读(out,'跨表科目差异') if r[1]=='1405'])
        self.assertFalse([r for r in self.读(out,'待核记录') if r[2]=='1405'])

    def test_普通分列保留汇总和多种辅助类型(self):
        余 = self.写('余', [
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','期末余额',
             '辅助核算类型','辅助核算编码','辅助核算名称'],
            ['甲公司','1406.01','库存商品',0,100,0,100,None,None,None],
            ['甲公司','1406.01','库存商品',0,40,0,40,'存货类别','R-7','甲材料'],
            ['甲公司','1406.01','库存商品',0,60,0,60,'存货类别','R-9','乙材料'],
            ['甲公司','1221.03','应收账款',0,50,0,50,None,None,None],
            ['甲公司','1221.03','应收账款',0,50,0,50,'客户','U-5','丙公司'],
        ])
        out = self.跑([余])
        行 = self.读(out, '余额表')
        汇总 = [r for r in 行 if not (r[2] or r[3])]
        self.assertEqual(len(汇总), 2)
        self.assertEqual({(r[0],r[6]) for r in 汇总}, {('1406.01',100),('1221.03',50)})
        存货 = {r[2:4]+(r[6],) for r in 行 if r[0]=='1406.01' and r[2]}
        self.assertEqual(存货, {('R-7','甲材料',40),('R-9','乙材料',60)})
        客户 = {r[2:4]+(r[6],) for r in 行 if r[0]=='1221.03' and r[2]}
        self.assertEqual(客户, {('U-5','丙公司',50)})
        self.assertFalse([r for r in 行 if r[2]=='R-7' and r[0]!='1406.01'])
        self.assertFalse([r for r in 行 if r[2]=='U-5' and r[0]!='1221.03'])
        self.assertFalse([r for r in self.读(out,'待核记录') if r[2] in ('1406.01','1221.03')])

    def test_普通分列序时账保留产品对象并与余额对平(self):
        凭 = self.写('凭', [
            [*流水, '产品编码', '产品名称'],
            ['2025-1-5','01','记','1','入库','1405','库存商品',40,0,'R-7','甲材料'],
            ['2025-1-5','01','记','2','入库','1405','库存商品',60,0,'R-9','乙材料'],
            ['2025-1-5','01','记','3','采购','2202','应付账款',0,100,None,None],
        ])
        余 = self.写('余', [
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','期末余额',
             '辅助核算类型','辅助核算编码','辅助核算名称'],
            ['甲公司','1405','库存商品',0,100,0,100,None,None,None],
            ['甲公司','1405','库存商品',0,40,0,40,'存货类别','R-7','甲材料'],
            ['甲公司','1405','库存商品',0,60,0,60,'存货类别','R-9','乙材料'],
            ['甲公司','2202','应付账款',0,0,100,100,None,None,None],
        ])
        out = self.跑([凭,余])
        序 = [r for r in self.读(out,'序时账') if r[4]=='1405']
        self.assertEqual({(r[8],r[9],r[6]) for r in 序},
                         {('R-7','甲材料',40),('R-9','乙材料',60)})
        余行 = [r for r in self.读(out,'余额表') if r[0]=='1405' and r[2]]
        self.assertEqual({(r[2],r[3],r[6]) for r in 余行},
                         {('R-7','甲材料',40),('R-9','乙材料',60)})
        self.assertFalse([r for r in self.读(out,'待核记录') if r[2]=='1405'])
        self.assertFalse([r for r in self.读(out,'跨表科目差异') if r[1]=='1405'])
        self.assertFalse([r for r in self.读(out,'跨表辅助差异') if r[1]=='1405'])

    def test_无类型辅助按序时账编码名称唯一归类(self):
        凭 = self.写('凭', [
            [*流水,'产品编码','产品名称','往来编码','往来名称'],
            ['2025-1-5','01','记','1','入库','1406.01','库存商品',40,0,'R-7','甲材料',None,None],
            ['2025-1-5','01','记','2','入库','1406.01','库存商品',60,0,'R-9','乙材料',None,None],
            ['2025-1-5','01','记','3','赊销','1221.03','应收账款',50,0,None,None,'U-5','丙公司'],
        ])
        余 = self.写('余', [
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','期末余额',
             '辅助核算编码','辅助核算名称'],
            ['甲公司','1406.01','库存商品',0,120,0,120,None,None],
            ['甲公司','1406.01','库存商品',0,40,0,40,'R-7','甲材料'],
            ['甲公司','1406.01','库存商品',0,60,0,60,'R-9','乙材料'],
            ['甲公司','1406.01','库存商品',0,20,0,20,'X-1','未知材料'],
            ['甲公司','1221.03','应收账款',0,50,0,50,None,None],
            ['甲公司','1221.03','应收账款',0,50,0,50,'U-5','丙公司'],
        ])
        out = self.跑([凭,余])
        行 = self.读(out, '余额表')
        汇总 = [r for r in 行 if not (r[2] or r[3])]
        self.assertEqual(len(汇总), 2)
        存货 = {r[2:4]+(r[6],) for r in 行 if r[0]=='1406.01' and r[2]}
        self.assertEqual(存货, {('R-7','甲材料',40),('R-9','乙材料',60),('X-1','未知材料',20)})
        客户 = {r[2:4]+(r[6],) for r in 行 if r[0]=='1221.03' and r[2]}
        self.assertEqual(客户, {('U-5','丙公司',50)})
        待核 = ' '.join(str(c) for r in self.读(out,'待核记录') if r[2]=='1406.01' for c in r)
        self.assertIn('X-1', 待核)
        self.assertIn('未知材料', 待核)
        来源 = ' '.join(str(c) for r in self.读(out,'余额表来源') if r[5]=='1406.01' for c in r)
        self.assertIn('X-1', 来源)
        self.assertIn('未知材料', 来源)

    def test_短科目分段下级上级无需单独辅助规则(self):
        凭 = self.写('凭', [
            self.凭证明细(),
            ['2025-1-5','01','记','1','入库','140501','库存商品',40,0,'C01','甲材料'],
            ['2025-1-5','01','记','2','入库','140501','库存商品',60,0,'C02','乙材料'],
            ['2025-1-5','01','记','3','采购','2202','应付账款',0,100,None,None],
        ])
        余 = self.写('余', [
            余额,
            ['1405','库存商品','借','否',1,0,100,0,100,None,None,None],
            ['140501','库存商品','借','是',2,0,100,0,100,None,None,None],
            ['140501','库存商品','借','是',None,0,40,0,40,'C01','甲材料','存货类别'],
            ['140501','库存商品','借','是',None,0,60,0,60,'C02','乙材料','存货类别'],
            ['2202','应付账款','贷','是',1,0,0,100,100,None,None,None],
        ])
        out = self.跑([凭,余])
        行 = self.读(out,'余额表')
        上级 = [r for r in 行 if r[0]=='1405']
        self.assertEqual(len(上级), 1)
        self.assertFalse(any(上级[0][2:4]))
        self.assertEqual(上级[0][6], 100)
        下级 = [r for r in 行 if r[0]=='140501' and any(r[2:4])]
        self.assertEqual({(r[2],r[3],r[6]) for r in 下级},
                         {('C01','甲材料',40),('C02','乙材料',60)})

    def test_专用余额保留明确的自定义维度及来源(self):
        凭 = self.写('凭', [
            self.凭证明细(),
            ['2025-1-5','01','记','1','入库','1405','库存商品',40,0,'C01','A材料'],
            ['2025-1-5','01','记','2','入库','1405','库存商品',60,0,'C02','B材料'],
            ['2025-1-5','01','记','3','采购','2202','应付账款',0,100,None,None],
        ])
        余 = self.写('余', [
            余额,
            ['1405','库存商品','借','是',1,0,100,0,100,None,None,None],
            ['1405','库存商品','借','是',None,0,40,0,40,'Z01','未分类甲','自定义维度'],
            ['1405','库存商品','借','是',None,0,60,0,60,'Z02','未分类乙','自定义维度'],
            ['2202','应付账款','贷','是',1,0,0,100,100,None,None,None],
        ])
        out = self.跑([凭,余])
        行 = self.读(out,'余额表')
        汇总 = [r for r in 行 if r[0]=='1405' and not any(r[2:4])]
        self.assertEqual([r[6] for r in 汇总], [100])
        明细 = [r for r in 行 if r[0]=='1405' and any(r[2:4])]
        self.assertEqual(sorted((r[2],r[3],r[6]) for r in 明细),
                         [('Z01','未分类甲',40),('Z02','未分类乙',60)])
        self.assertTrue(all(r[10] is None for r in 明细))
        self.assertEqual(sum(r[6] for r in 明细), 100)
        来源 = ' '.join(str(c) for r in self.读(out,'余额表来源') if r[5]=='1405' for c in r)
        self.assertIn('Z01', 来源)
        self.assertIn('未分类甲', 来源)


    def test_普通分列未知类型明细两次都留待核且金额按元(self):
        余 = self.写('余', [
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','期末余额',
             '核算维度类型','核算维度编码','核算维度名称'],
            ['甲公司','1405','库存商品',0,100,0,100,None,None,None],
            ['甲公司','1405','库存商品',0,40,0,40,'未登记的类别','Z01','未分类甲'],
            ['甲公司','1405','库存商品',0,60,0,60,'未登记的类别','Z02','未分类乙'],
            ['甲公司','2202','应付账款',0,0,100,100,None,None,None],
        ])
        预 = self.跑([余], '--预检')
        self.assertIn('预检通过', 预.stdout)
        for token in ('Z01','未分类甲','40.00','60.00'):
            self.assertIn(token, 预.stdout)
        self.assertNotIn('4000', 预.stdout)
        self.assertNotIn('6000', 预.stdout)
        out = self.跑([余])
        行 = self.读(out,'余额表')
        汇总 = [r for r in 行 if r[0]=='1405' and not (r[2] or r[3])]
        self.assertEqual(len(汇总), 1)
        self.assertEqual(汇总[0][6], 100)
        明细 = {(r[2],r[3],r[6]) for r in 行 if r[0]=='1405' and r[2]}
        self.assertEqual(明细, {('Z01','未分类甲',40),('Z02','未分类乙',60)})
        待核 = ' '.join(str(c) for r in self.读(out,'待核记录') if r[2]=='1405' for c in r)
        for token in ('Z01','Z02','未分类甲','未分类乙'):
            self.assertIn(token, 待核)
        self.assertIn('40.00', 待核)
        self.assertIn('60.00', 待核)
        self.assertNotIn('4000', 待核)
        self.assertNotIn('6000', 待核)

    def test_版式方案陌生表头映射产品对象(self):
        凭 = self.写('凭', [
            ['日期','凭证号','摘要','科目编码','科目名称','借方','贷方','属性甲编码','属性甲名称'],
            ['2025-1-5','01','入库','1405','库存商品',40,0,'R-7','甲材料'],
            ['2025-1-5','02','入库','1405','库存商品',60,0,'R-9','乙材料'],
            ['2025-1-5','03','采购','2202','应付账款',0,100,None,None],
        ])
        余 = self.写('余', [
            ['科目编号','科目名称','期初数','本期借','本期贷','期末数','属性乙类型','属性乙编码','属性乙名称'],
            ['1405','库存商品',0,100,0,100,None,None,None],
            ['1405','库存商品',0,40,0,40,'产品','R-7','甲材料'],
            ['1405','库存商品',0,60,0,60,'产品','R-9','乙材料'],
            ['2202','应付账款',0,0,100,100,None,None,None],
        ])
        方案 = self.目录/'方案.json'
        方案.write_text(json.dumps({
            '凭.xlsx': {'类型':'序时账','工作表':'Sheet','表头末行':3,'辅助维度':['产品'],
                       '列':{'日期':'A','凭证号':'B','摘要':'C','科目编码':'D','科目名称':'E',
                            '借方':'F','贷方':'G','产品编码':'H','产品':'I'}},
            '余.xlsx': {'类型':'余额表','工作表':'Sheet','表头末行':3,'辅助维度':['辅助记录'],
                       '列':{'科目编码':'A','科目名称':'B','期初':'C','借方':'D','贷方':'E','期末':'F',
                            '辅助维度':'G','辅助编码':'H','辅助名称':'I'}},
        }, ensure_ascii=False), encoding='utf-8')
        out = self.跑([凭,余], '--版式方案', str(方案))
        序 = [r for r in self.读(out,'序时账') if r[4]=='1405']
        self.assertEqual({(r[8],r[9],r[6]) for r in 序},
                         {('R-7','甲材料',40),('R-9','乙材料',60)})
        余行 = [r for r in self.读(out,'余额表') if r[0]=='1405' and r[2]]
        self.assertEqual({(r[2],r[3],r[6]) for r in 余行},
                         {('R-7','甲材料',40),('R-9','乙材料',60)})
        self.assertFalse([r for r in self.读(out,'待核记录') if r[2]=='1405'])
        self.assertFalse([r for r in self.读(out,'跨表科目差异') if r[1]=='1405'])
        self.assertFalse([r for r in self.读(out,'跨表辅助差异') if r[1]=='1405'])


if __name__ == '__main__':
    unittest.main()
