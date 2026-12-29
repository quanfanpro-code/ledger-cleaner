"""合成表：表结构和选列必须来自确认后的位置，脚本不得自行判断。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook


入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'
解释器 = Path(r'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe')


class 模型确认列(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='模型确认列-'))

    def 写表(self, name, rows, merges=()):
        book = Workbook()
        sheet = book.active
        sheet.title = '明细'
        for row in rows:
            sheet.append(row)
        for ref in merges:
            sheet.merge_cells(ref)
        path = self.目录 / name
        book.save(path)
        return path

    def 写方案(self, name, entry):
        path = self.目录 / '方案.json'
        path.write_text(json.dumps({name: entry}, ensure_ascii=False), encoding='utf-8')
        return path

    def 跑(self, files, *extra):
        if isinstance(files, (str, Path)):
            files = [files]
        program = str(解释器 if 解释器.is_file() else sys.executable)
        return subprocess.run(
            [program, str(入口), '--输入', *map(str, files), '--输出目录', str(self.目录), *extra],
            capture_output=True, encoding='utf-8')

    def 结果行(self, process, kind):
        self.assertEqual(process.returncode, 0, process.stderr)
        root = Path(process.stdout.split('成果目录：')[-1].strip())
        label = {'序时账': '序时账', '余额表': '科目余额表'}[kind]
        file, = root.glob(f'*_{label}.xlsx')
        book = load_workbook(file, read_only=True, data_only=True)
        try:
            return list(book[kind].values)[1:]
        finally:
            book.close()

    def 没有结果(self):
        self.assertFalse(list(self.目录.glob('*/*_序时账.xlsx')))
        self.assertFalse(list(self.目录.glob('*/*_科目余额表.xlsx')))

    def test_标准表头也不自行选列(self):
        source = self.写表('标准.xlsx', [
            ['公司名称', '科目编码', '科目名称', '期初余额', '借方', '贷方', '期末余额'],
            ['甲公司', '1001', '库存现金', 10, 3, 1, 12],
        ])
        process = self.跑(source)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('尚未确认', process.stderr)
        self.assertIn('辅助维度', process.stderr)
        self.没有结果()

    def test_指定列不能代替确认(self):
        source = self.写表('指定.xlsx', [
            ['甲列', '乙列', '丙列', '丁列', '入账', '出账'],
            ['1001', '库存现金', '甲公司', 8, 2, 1],
        ])
        alias = self.目录 / '指定列.json'
        alias.write_text(json.dumps({'余额表': {'借方': 'E'}}, ensure_ascii=False), encoding='utf-8')
        process = self.跑(source, '--指定列', str(alias))
        self.assertNotEqual(process.returncode, 0)
        self.assertIn('版式方案', process.stderr)
        self.没有结果()

    def test_陌生列名颠倒顺序和合并表头(self):
        source = self.写表('颠倒.xlsx', [
            ['封面文字'],
            ['金额汇总', None, '户头', '代码', '叫法', '月初数', '月末数'],
            ['出账数', '入账数', None, None, None, None, None],
            ['1', '4', '甲公司', '1001', '库存现金', 10, 13],
        ], merges=('A2:B2',))
        plan = self.写方案('颠倒.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 3, '辅助维度': [],
            '公司标识': '甲公司',
            '列': {'贷方': 'A', '借方': 'B', '公司': 'C', '科目编码': 'D',
                   '科目名称': 'E', '期初': 'F', '期末': 'G'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(plan)), '余额表')
        self.assertEqual(rows[0][0], '1001')
        self.assertEqual(rows[0][1], '库存现金')
        self.assertEqual(rows[0][2:4], (None, None))
        self.assertEqual(rows[0][4:10], (10, None, 4, 1, 13, None))

    def test_两套列一起确认时列出原值且不改选(self):
        source = self.写表('两套.xlsx', [
            ['拼起来', '单独的科目', '入', '出', '月初', '月末', '户'],
            ['甲公司.0.0.1001.0.0.0.0.0.0', '1001', 5, 1, 0, 5, '甲公司'],
        ])
        plan = self.写方案('两套.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': ['组合'],
            '列': {'组合': 'A', '科目编码': 'B', '借方': 'C', '贷方': 'D',
                   '期初': 'E', '期末': 'F', '公司': 'G'},
        })
        process = self.跑(source, '--版式方案', str(plan), '--预检')
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('1001', process.stderr)
        self.assertIn('甲公司.0.0.1001.0.0.0.0.0.0', process.stderr)
        self.assertIn('没有改选', process.stderr)
        self.没有结果()

    def test_独立列够用时不读取拼接列(self):
        source = self.写表('独立优先.xlsx', [
            ['拼起来', '代码', '叫法', '入', '出', '月初', '月末', '户', '柜组'],
            ['甲公司.0.0.9999.0.0.0.西柜.0.0', '1001', '库存现金', 4, 1, 10, 13, '甲公司', '东柜'],
        ])
        plan = self.写方案('独立优先.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': ['部门'],
            '列': {'科目编码': 'B', '科目名称': 'C', '借方': 'D', '贷方': 'E',
                   '期初': 'F', '期末': 'G', '公司': 'H', '部门': 'I'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(plan)), '余额表')
        self.assertEqual(rows[0][0], '1001')
        self.assertEqual(rows[0][6:8], (4, 1))
        self.assertEqual(rows[0][3], '东柜')
        self.assertNotIn('西柜', ''.join(str(cell) for cell in rows[0]))
        self.assertNotIn('9999', ''.join(str(cell) for cell in rows[0]))

    def test_只确认拼接列时按拼接列读取(self):
        source = self.写表('只用拼接.xlsx', [
            ['拼起来', '代码', '叫法', '入', '出', '月初', '月末'],
            ['001.0.0.1001.0.0.0.0.0.0', '9999', '库存现金-人民币', 4, 1, 10, 13],
        ])
        plan = self.写方案('只用拼接.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': ['组合'],
            '列': {'组合': 'A', '科目名称': 'C', '借方': 'D', '贷方': 'E', '期初': 'F', '期末': 'G'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(plan)), '余额表')
        self.assertEqual(rows[0][0], '1001')
        self.assertNotEqual(rows[0][0], '9999')

    def test_没写辅助维度不能当成没有(self):
        source = self.写表('未确认维度.xlsx', [
            ['代码', '叫法', '入', '出', '月初', '月末', '户'],
            ['1001', '固定资产-运输设备', 4, 1, 10, 13, '甲公司'],
        ])
        plan = self.写方案('未确认维度.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1,
            '列': {'科目编码': 'A', '科目名称': 'B', '借方': 'C', '贷方': 'D',
                   '期初': 'E', '期末': 'F', '公司': 'G'},
        })
        process = self.跑(source, '--版式方案', str(plan), '--预检')
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('辅助维度', process.stderr)
        self.没有结果()

    def test_确认没有辅助维度时留空并保留金额(self):
        source = self.写表('没有维度.xlsx', [
            ['代码', '叫法', '入', '出', '月初', '月末', '户'],
            ['1601', '固定资产-运输设备', 4, 1, 10, 13, '甲公司'],
        ])
        plan = self.写方案('没有维度.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [],
            '列': {'科目编码': 'A', '科目名称': 'B', '借方': 'C', '贷方': 'D',
                   '期初': 'E', '期末': 'F', '公司': 'G'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(plan)), '余额表')
        self.assertEqual(rows[0][0:2], ('1601', '固定资产-运输设备'))
        self.assertEqual(rows[0][2:4], (None, None))
        self.assertEqual(rows[0][4:10], (10, None, 4, 1, 13, None))
        self.assertNotIn('运输设备', ''.join(str(cell) for cell in rows[0][2:4]))
        self.assertNotIn('1601', ''.join(str(cell) for cell in rows[0][2:]))

    def test_银行存款仅有一个部门维度时直取部门(self):
        source = self.写表('一个维度.xlsx', [
            ['日期格', '票号', '代码', '叫法', '入', '出', '户', '柜组名', '楼盘名'],
            ['2025-01-05', '001', '1002', '银行存款-人民币', 20, 0, '甲公司', '东柜', 'A楼'],
        ])
        plan = self.写方案('一个维度.xlsx', {
            '类型': '序时账', '工作表': '明细', '表头末行': 1, '辅助维度': ['部门'],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '部门': 'H'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(plan)), '序时账')
        self.assertEqual(rows[0][6:10], (20, 0, None, '东柜'))
        self.assertIn('东柜',rows[0][13:])
        self.assertNotIn('A楼', ''.join(str(cell) for cell in rows[0]))
        self.assertNotIn('人民币', str(rows[0][9]))

    def test_管理费用证据不足先确认再按本批维度取值(self):
        source = self.写表('多个维度.xlsx', [
            ['日期格', '票号', '代码', '叫法', '入', '出', '户', '柜组名', '楼盘名'],
            ['2025-01-05', '001', '6602', '管理费用', 7, 0, '甲公司', '财务部', 'A楼'],
            ['2025-01-06', '002', '5001', '开发成本', 9, 0, '甲公司', '财务部', 'B楼'],
        ])
        plan = self.写方案('多个维度.xlsx', {
            '类型': '序时账', '工作表': '明细', '表头末行': 1,
            '辅助维度': ['部门', '项目'],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '部门': 'H', '项目': 'I'},
        })
        refusal = self.跑(source,'--版式方案',str(plan))
        self.assertNotEqual(refusal.returncode,0)
        self.assertIn('部门',refusal.stderr)
        rule = self.目录 / '规则.json'
        rule.write_text(json.dumps({'6602':['管理费用','部门','专用格式:部门']}),encoding='utf-8')
        rows = self.结果行(self.跑(source,'--版式方案',str(plan),'--科目规则',str(rule)), '序时账')
        by_code = {row[4]: row for row in rows}
        self.assertEqual(by_code['6602'][9], '财务部')
        self.assertNotIn('A楼', str(by_code['6602'][9]))
        self.assertEqual(by_code['5001'][9], 'B楼')

    def test_多个维度无法决定时列候选暂停(self):
        source = self.写表('并列.xlsx', [
            ['日期格', '票号', '代码', '叫法', '入', '出', '户', '柜组名', '楼盘名'],
            ['2025-01-05', '001', '6301', '营业外收入', 6, 0, '甲公司', '财务部', 'A楼'],
        ])
        plan = self.写方案('并列.xlsx', {
            '类型': '序时账', '工作表': '明细', '表头末行': 1,
            '辅助维度': ['部门', '项目'],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '部门': 'H', '项目': 'I'},
        })
        process = self.跑(source, '--版式方案', str(plan))
        self.assertNotEqual(process.returncode,0)
        for label in ('6301','部门','项目'):
            self.assertIn(label,process.stderr)
        self.没有结果()

    def test_旧文本表没有方案也不扫描表头(self):
        path = self.目录 / '旧表.xls'
        path.write_text('公司名称：甲公司\n科目编号\t科目名称\t借方发生额\t贷方发生额\t期初余额\t期末余额\n1001\t库存现金\t4\t1\t10\t13\n', encoding='gb18030')
        process = self.跑(path)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('尚未确认', process.stderr)
        self.没有结果()

    def test_冲突后按新方案重跑且不改去另一列(self):
        source = self.写表('两组金额.xlsx', [
            ['代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末', '户', '拼起来'],
            ['1001', '库存现金', 10, 4, 1, 80, 70, 13, '甲公司', '甲公司.0.0.1001.0.0.0.0.0.0'],
        ])
        wrong = self.写方案('两组金额.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': ['组合'],
            '列': {'科目编码': 'A', '科目名称': 'B', '期初': 'C', '借方': 'D', '贷方': 'E',
                   '期末': 'H', '公司': 'I', '组合': 'J'},
        })
        failed = self.跑(source, '--版式方案', str(wrong), '--预检')
        self.assertNotEqual(failed.returncode, 0)
        self.assertIn('没有改选', failed.stderr)
        corrected = self.写方案('两组金额.xlsx', {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [],
            '列': {'科目编码': 'A', '科目名称': 'B', '期初': 'C', '借方': 'D', '贷方': 'E',
                   '期末': 'H', '公司': 'I'},
        })
        rows = self.结果行(self.跑(source, '--版式方案', str(corrected)), '余额表')
        self.assertEqual(rows[0][6:8], (4, 1))
        self.assertNotEqual(rows[0][6:8], (80, 70))


if __name__ == '__main__':
    unittest.main()
