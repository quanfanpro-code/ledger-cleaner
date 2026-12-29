"""统一科目维度的集成测试：复用批量判断的夹具方法，不继承以免重复收集。"""
import json
from pathlib import Path
import subprocess
import sys
import time
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent))
import 验证批量判断 as f


class 逐行选择测试(unittest.TestCase):
    def setUp(self):
        self.夹具 = f.批量判断()
        self.夹具.setUp()
        self.目录 = self.夹具.目录
        self.交换 = self.夹具.交换
        self.输出 = self.夹具.输出

    def __getattr__(self, 名):
        夹具 = self.__dict__.get('夹具')
        if 夹具 is None:
            raise AttributeError(名)
        return getattr(夹具, 名)

    def 配平行(self, 编号, 借方):
        return ['银行存款', '1002', '', 0, 借方, '2025-03-01', str(编号), '甲厂']

    def 按凭证(self):
        rows = self.结果('序时账', '序时账')[1:]
        return {str(r[2]): r for r in rows if str(r[4]) != '1002'}

    def test_销售费用全科目统一客户其余原列仍在(self):
        self.原表('序时账', [
            ['销售费用', '6601', '部门:D1,销售一部', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['销售费用', '6601', '部门:D2,销售二部;项目:P1,甲项目', 200, 0, '2025-03-01', '2', '甲厂'],
            self.配平行('2', 200),
            ['销售费用', '6601', '客户:C1,甲公司;项目:P2,乙项目;部门:D3,三部', 300, 0, '2025-03-01', '3', '甲厂'],
            self.配平行('3', 300),
            ['销售费用', '6601', '供应商:S1,乙公司', 400, 0, '2025-03-01', '4', '甲厂'],
            self.配平行('4', 400),
            ['销售费用', '6601', '客户:;部门:D5,五部', 500, 0, '2025-03-01', '5', '甲厂'],
            self.配平行('5', 500),
            ['销售费用', '6601', '税率:R13,13%;项目:P8,税项目', 60, 0, '2025-03-01', '6', '甲厂'],
            self.配平行('6', 60),
            ['其他应收款', '1221', '项目:P9,往来项目', 70, 0, '2025-03-01', '7', '甲厂'],
            self.配平行('7', 70),
            ['税金及附加_附加费', '2230', '税率:R14,13%', 80, 0, '2025-03-01', '8', '甲厂'],
            self.配平行('8', 80)])
        p=self.执行('--判断目录',self.交换)
        self.assertEqual(p.returncode,0,p.stderr)
        records=self.按凭证()
        self.assertEqual(records['3'][8:10],('C1','甲公司'))
        for i in ('1','2','4','5','6'):
            self.assertEqual(records[i][8:10],(None,None))
        self.assertIn('甲项目',records['2'][13:])
        self.assertIn('乙公司',records['4'][13:])
        self.assertEqual(records['7'][8:10],('P9','往来项目'))
        self.assertEqual(records['8'][8:10],('R14','13%'))

    def test_同科目优先维度空行不按部门补(self):
        self.原表('余额表',[
            ['销售费用','6601',None,50,0,0,50],
            ['销售费用','6601','费用项目:1,差旅费',30,0,0,30],
            ['销售费用','6601','部门:D,甲部',20,0,0,20]])
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        rows=self.结果('科目余额表','余额表')
        self.assertEqual(rows[2][2:4],('1','差旅费'))
        self.assertEqual(rows[3][2:4],(None,None))
        self.assertIn('甲部',rows[3][11:])
        self.assertEqual(rows[3][6],20)

    def test_同级按使用量部门最后(self):
        for label in ('项目','部门'):
            self.夹具.setUp()
            self.原表('序时账',[
                ['自设科目','0001',label+':1,原对象',10,0,'2025-03-01','1','甲厂'],
                ['自设科目','0001',label+':2,第二对象;区域:西',20,0,'2025-03-01','2','甲厂']])
            p=self.执行()
            self.assertEqual(p.returncode,0,p.stderr)
            rows=self.结果('序时账','序时账')
            self.assertEqual(rows[2][9],'西' if label=='部门' else '第二对象')
