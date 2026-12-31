"""科目级次用例：分段父子科目级次相同或倒挂时预检和正式出表都拒绝；纯数字前缀等证据不足只留待核。"""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook


入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'
余额 = ['科目编号','科目名称','借贷方向','是否明细科目','科目级次','账面期初数','账面借方发生额','账面贷方发生额','账面期末数']

def 父子同级行():
    # 1002/1002.01 是明确分段的父子科目，两行级次都错填 1；
    # 金额按借贷方向算术和上下级汇总都对平，级次是唯一的问题。
    return [
        ['1001','库存现金','借','是',1,0,10,0,10],
        ['1002','银行存款','借','否',1,5,7,2,10],
        ['1002.01','工行存款','借','是',1,5,7,2,10],
        ['2202','应付账款','贷','是',1,5,2,17,20],
    ]

def 倒挂行():
    # 子科目 1002.01 的级次比上级 1002 还小。
    return [
        ['1001','库存现金','借','是',1,0,10,0,10],
        ['1002','银行存款','借','否',2,5,7,2,10],
        ['1002.01','工行存款','借','是',1,5,7,2,10],
        ['2202','应付账款','贷','是',1,5,2,17,20],
    ]

def 正常行():
    # 跳级冲突示例。1002 级次 1 直接跳到 1002.01 级次 3；2202/2202.01 是常规 1→2。
    return [
        ['1001','库存现金','借','是',1,0,10,0,10],
        ['1002','银行存款','借','否',1,5,7,2,10],
        ['1002.01','工行存款','借','是',3,5,7,2,10],
        ['2202','应付账款','贷','否',1,5,2,17,20],
        ['2202.01','应付账款-货款','贷','是',2,5,2,17,20],
    ]

def 弱证据行():
    # 100201 只有纯数字前缀指向 1002，证据不足：级次冲突也只留待核，不拒绝。
    return [
        ['1001','库存现金','借','是',1,0,10,0,10],
        ['1002','银行存款','借','否',1,5,7,2,10],
        ['100201','工行存款','借','是',1,5,7,2,10],
        ['2202','应付账款','贷','是',1,5,2,17,20],
    ]

def 跨期同名行():
    # 同公司同表：2025-01 的 2202 和 2025-02 的 2202.08 属于不同期间，
    # 不构成父子；旧版只按公司分组，会错当父子同级而拒绝。
    return [
        ['1001','库存现金','2025-01','借','是',1,0,10,0,10],
        ['2202','应付账款','2025-01','贷','否',1,5,2,17,20],
        ['2202.08','应付账款-工程款','2025-02','贷','是',1,5,2,17,20],
    ]

def 短前缀弱证据行():
    # 1201 只有两位纯数字前缀 12 可对照，前缀不足四位；旧版扫描写死四位以上，漏记待核。
    return [
        ['1001','库存现金','借','是',1,0,10,0,10],
        ['12','银行存款','借','否',1,5,7,2,10],
        ['1201','银行存款-工行','借','是',1,5,7,2,10],
        ['2202','应付账款','贷','是',1,5,2,17,20],
    ]

class 科目级次(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix='科目级次-'))

    def 写(self, rows, header=None, name='余额表', top=()):
        book = Workbook()
        sheet = book.active
        for line in top:
            sheet.append(line)
        if header is None:
            sheet.append(['公司名称：甲公司'])
            sheet.append(['2025年1月至1月'])
            sheet.append(余额)
        else:
            sheet.append(header)
        for row in rows:
            sheet.append(row)
        path = self.dir/(name+'.xlsx')
        book.save(path)
        return path

    def 跑(self, files, *args):
        before = {p.name for p in self.dir.iterdir()}
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from 模拟模型确认 import 追加方案
        args = 追加方案(files, args)
        result = subprocess.run([sys.executable,str(入口),'--输入',*map(str,files),'--输出目录',str(self.dir),*args],
                                capture_output=True,encoding='utf-8')
        新增 = {p.name for p in self.dir.iterdir()} - before
        return result,新增

    def 断言拒绝(self, result, 新增):
        self.assertNotEqual(result.returncode,0,f'错放了父子同级的级次：{result.stdout}{result.stderr}')
        self.assertIn('级次',result.stderr)
        self.assertIn('1002',result.stderr)
        self.assertIn('1002.01',result.stderr)
        self.assertFalse(新增,f'被拒绝时不应产出文件：{新增}')

    def 跑通(self, files, *args):
        result,新增 = self.跑(files,*args)
        self.assertEqual(result.returncode,0,result.stdout+result.stderr)
        if '--预检' in args:
            self.assertFalse(新增,f'预检不应产出文件：{新增}')
            return None
        return Path(result.stdout.split('成果目录：')[-1].strip())

    def 读(self, out, tab):
        label = {'余额表':'科目余额表'}.get(tab,'清洗核对')
        file, = out.glob(f'*_{label}.xlsx')
        wb = load_workbook(file,read_only=True,data_only=True)
        try:
            return list(wb[tab].values)[1:]
        finally:
            wb.close()

    def test_预检拒绝父子同级级次(self):
        self.断言拒绝(*self.跑([self.写(父子同级行())],'--预检'))

    def test_正式出表拒绝父子同级级次(self):
        self.断言拒绝(*self.跑([self.写(父子同级行())]))

    def test_倒挂同样被两种模式拒绝(self):
        path = self.写(倒挂行())
        self.断言拒绝(*self.跑([path],'--预检'))
        self.断言拒绝(*self.跑([path]))

    def test_正确级次放行且跳级冲突拒绝(self):
        rows=正常行()
        illegal=self.写(rows,name='层级冲突')
        for options in [('--预检',),()]:
            result,added=self.跑([illegal],*options)
            self.assertNotEqual(result.returncode,0)
            self.assertIn('级次与直接上级矛盾',result.stderr)
            self.assertFalse(added)
        rows[2][4]=2
        path = self.写(rows)
        self.跑通([path],'--预检')
        out = self.跑通([path])
        levels = {r[0]:r[10] for r in self.读(out,'余额表')}
        self.assertEqual((levels['1002.01'],levels['2202.01']),(2,2))
        self.assertFalse(any('级次' in str(r) for r in self.读(out,'转换差异')))

    def test_纯数字前缀维持原级次(self):
        path = self.写(弱证据行())
        out = self.跑通([path])
        self.assertEqual({r[0]:r[10] for r in self.读(out,'余额表')}['100201'],1)
        self.assertFalse(self.读(out,'转换差异'))
        self.跑通([path],'--预检')

    def test_短纯数字前缀不改级次(self):
        path = self.写(短前缀弱证据行())
        out = self.跑通([path])
        self.assertEqual({r[0]:r[10] for r in self.读(out,'余额表')}['1201'],1)
        self.assertFalse(self.读(out,'转换差异'))
        self.跑通([path],'--预检')

    def test_分段上级只在同公司内定位(self):
        rows = [
            ['甲公司','1001','库存现金','借','是',1,0,10,0,10],
            ['甲公司','1002','银行存款','借','否',1,5,7,2,10],
            ['甲公司','1002.01','工行存款','借','是',1,5,7,2,10],
            ['乙公司','1002.01','工行存款','借','是',1,5,7,2,10],
        ]
        result,新增 = self.跑([self.写(rows,header=['公司名称',*余额])])
        self.assertNotEqual(result.returncode,0,f'错放了跨公司同码的级次：{result.stdout}')
        self.assertIn('级次',result.stderr)
        self.assertIn('1002.01',result.stderr)
        self.assertIn('第4行',result.stderr,'甲公司的子行应被点名')
        self.assertIn('第3行',result.stderr,'甲公司的父行应被点名')
        self.assertNotIn('第5行',result.stderr,'乙公司的同码行不应被牵连')
        self.assertFalse(新增,f'被拒绝时不应产出文件：{新增}')

    def test_不同期间的父子候选不算同级阻断(self):
        header = ['科目编号','科目名称','会计期间','借贷方向','是否明细科目','科目级次','账面期初数','账面借方发生额','账面贷方发生额','账面期末数']
        path = self.写(跨期同名行(),header=header,top=[['公司名称：甲公司'],['2025年1月至2月']])
        out = self.跑通([path])
        self.assertEqual({r[0]:r[10] for r in self.读(out,'余额表')}['2202.08'],1)
        self.跑通([path],'--预检')

if __name__ == '__main__':
    unittest.main()
