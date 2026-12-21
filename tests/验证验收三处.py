"""合成表复现：公司只认确认列、维度按科目实际值、跨年发生额只核对并按模型确认的列读取。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook


入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'
解释器 = Path(r'C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe')


class 验收三处(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='验收三处-'))

    def 写表(self, name, rows, sheet='明细'):
        book = Workbook()
        ws = book.active
        ws.title = sheet
        for row in rows:
            ws.append(row)
        path = self.目录 / name
        book.save(path)
        book.close()
        return path

    def 写簿(self, name, sheets):
        book = Workbook()
        first = True
        for title, rows in sheets:
            ws = book.active if first else book.create_sheet(title)
            ws.title = title
            first = False
            for row in rows:
                ws.append(row)
        path = self.目录 / name
        book.save(path)
        book.close()
        return path

    def 方案(self, mapping):
        path = self.目录 / '方案.json'
        path.write_text(json.dumps(mapping, ensure_ascii=False), encoding='utf-8')
        return path

    def 跑(self, files, plan, *extra):
        if isinstance(files, (str, Path)):
            files = [files]
        program = str(解释器 if 解释器.is_file() else sys.executable)
        return subprocess.run(
            [program, str(入口), '--输入', *map(str, files),
             '--输出目录', str(self.目录), '--版式方案', str(plan), *extra],
            capture_output=True, encoding='utf-8')

    def 余额行(self, process):
        self.assertEqual(process.returncode, 0, process.stderr + process.stdout)
        root = Path(process.stdout.split('成果目录：')[-1].strip())
        file, = root.glob('*_科目余额表.xlsx')
        book = load_workbook(file, read_only=True, data_only=True)
        try:
            return list(book['余额表'].values)[1:]
        finally:
            book.close()

    def 序时行(self, process):
        self.assertEqual(process.returncode, 0, process.stderr + process.stdout)
        root = Path(process.stdout.split('成果目录：')[-1].strip())
        file, = root.glob('*_序时账.xlsx')
        book = load_workbook(file, read_only=True, data_only=True)
        try:
            return list(book['序时账'].values)[1:]
        finally:
            book.close()

    def 没有结果(self):
        self.assertFalse(list(self.目录.glob('*/*_科目余额表.xlsx')))
        self.assertFalse(list(self.目录.glob('*/*_序时账.xlsx')))

    def test_未选中的公司列不能用来判断两表(self):
        left = self.写表('甲批.xlsx', [
            ['户名', '代码', '叫法', '月初', '入', '出', '月末', '公司名称'],
            ['同一家', '1001', '库存现金-人民币', 10, 4, 1, 13, '古渡实验有限公司'],
        ])
        right = self.写表('乙批.xlsx', [
            ['户名', '代码', '叫法', '月初', '入', '出', '月末', '公司名称'],
            ['同一家', '1001', '库存现金-人民币', 10, 4, 1, 13, '深港示例有限公司'],
        ])
        columns = {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'G'}
        plan = self.方案({
            left.name: {'类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [], '列': columns},
            right.name: {'类型': '序时账', '工作表': '明细', '表头末行': 1, '辅助维度': [],
                         '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '日期': 'D',
                                '凭证号': 'E', '借方': 'F', '贷方': 'G'}},
        })
        # 乙批按余额列来写会读失败，这里只验证早查不拿 H 列的公司名称做比较。
        right_plan_fix = {
            left.name: {'类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [], '列': columns},
            right.name: {'类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [], '列': columns},
        }
        plan = self.方案(right_plan_fix)
        process = self.跑([left, right], plan, '--预检')
        self.assertNotIn('各自明确标注的公司不同', process.stderr)
        self.assertNotIn('古渡实验有限公司', process.stderr)
        self.assertNotIn('深港示例有限公司', process.stderr)

    def test_确认的公司列不同仍然早停(self):
        left = self.写表('左表.xlsx', [
            ['户名', '代码', '叫法', '月初', '入', '出', '月末', '公司名称'],
            ['甲公司', '1001', '库存现金-人民币', 10, 4, 1, 13, '同一别名'],
        ])
        right = self.写表('右表.xlsx', [
            ['户名', '代码', '叫法', '月初', '入', '出', '月末', '公司名称'],
            ['乙公司', '1001', '库存现金-人民币', 10, 4, 1, 13, '同一别名'],
        ])
        columns = {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'G'}
        body = {'类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [], '列': columns}
        plan = self.方案({left.name: body, right.name: body})
        process = self.跑([left, right], plan, '--预检')
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('各自明确标注的公司不同', process.stderr)
        self.assertIn('甲公司', process.stderr)
        self.assertIn('乙公司', process.stderr)
        self.assertNotIn('同一别名', process.stderr)
        self.没有结果()

    def test_公司名称与编码有原表对应时通过并归同一户(self):
        journal = self.写表('日记.xlsx', [
            ['时点', '凭据', '代码', '叫法', '进', '出', '主体名', '主体号'],
            ['2025-01-05', '001', '1001', '库存现金', 10, 0, '银杏公司', 'A001'],
        ])
        journal_plan = {
            '类型': '序时账', '工作表': '明细', '表头末行': 1, '辅助维度': [],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '公司编码': 'H'},
        }
        balance_plan = {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [],
            '列': {'公司编码': 'A', '科目编码': 'B', '科目名称': 'C',
                   '期初': 'D', '借方': 'E', '贷方': 'F', '期末': 'G'},
        }
        for code, blocked in (('B002', True), ('A001', False)):
            with self.subTest(code=code):
                balance = self.写表(f'{code}余额.xlsx', [
                    ['主体号', '代码', '叫法', '月初', '进', '出', '月末'],
                    [code, '1001', '库存现金', 0, 10, 0, 10],
                ])
                plan = self.方案({journal.name: journal_plan, balance.name: balance_plan})
                result = self.跑([journal, balance], plan, '--预检')
                if blocked:
                    self.assertNotEqual(result.returncode, 0, result.stdout)
                    self.assertIn('各自明确标注的公司不同', result.stderr)
                    self.assertIn('A001', result.stderr)
                    self.assertIn('B002', result.stderr)
                    self.没有结果()
                else:
                    self.assertEqual(result.returncode, 0, result.stderr)
                    result = self.跑([journal, balance], plan)
                    self.assertEqual(len(self.序时行(result)), 1)
                    self.assertEqual(len(self.余额行(result)), 1)
                    root = Path(result.stdout.split('成果目录：')[-1].strip())
                    self.assertEqual(len(list(root.glob('*银杏公司*.xlsx'))), 3)

    def test_未指定附页时不读取核对明细(self):
        source = self.写簿('旧余额.xlsx', [
            ('主表', [
                ['科目编号', '科目名称', '辅助核算信息', '借贷方向', '期初余额', '借方发生额', '贷方发生额', '期末余额'],
                ['2202', '应付账款', None, '贷', 30, 10, 50, 70],
                ['220201', '应付账款-货款', None, '贷', 30, 10, 50, 70],
                ['220201', '应付账款-货款', '供应商：甲供应商', '贷', 30, 10, 50, 70],
            ]),
            ('核对明细', [
                ['主表行号', '科目级次'],
                ['2', '1'],
                ['3', '2'],
                ['4', None],
            ]),
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '读取': '专用格式', '工作表': '主表', '表头末行': 1,
            '辅助维度': ['辅助记录'],
            '列': {'科目编码': 'A', '科目名称': 'B', '合并辅助': 'C', '方向': 'D',
                   '期初': 'E', '借方': 'F', '贷方': 'G', '期末': 'H'},
        }})
        rows = self.余额行(self.跑(source, plan))
        self.assertEqual([row[10] for row in rows], [None, None, None])
        self.assertEqual(rows[2][3], '甲供应商')

    def test_指定附页和列后才读取级次(self):
        source = self.写簿('旧余额附页.xlsx', [
            ('主表', [
                ['科目编号', '科目名称', '辅助核算信息', '借贷方向', '期初余额', '借方发生额', '贷方发生额', '期末余额'],
                ['2202', '应付账款', None, '贷', 30, 10, 50, 70],
                ['220201', '应付账款-货款', None, '贷', 30, 10, 50, 70],
                ['220201', '应付账款-货款', '供应商：甲供应商', '贷', 30, 10, 50, 70],
            ]),
            ('层数附页', [
                ['行指针', '层数'],
                ['2', '1'],
                ['3', '2'],
                ['4', None],
            ]),
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '读取': '专用格式', '工作表': '主表', '表头末行': 1,
            '辅助维度': ['辅助记录'],
            '列': {'科目编码': 'A', '科目名称': 'B', '合并辅助': 'C', '方向': 'D',
                   '期初': 'E', '借方': 'F', '贷方': 'G', '期末': 'H'},
            '附页': {'工作表': '层数附页', '表头末行': 1, '列': {'行号': 'A', '级次': 'B'}},
        }})
        rows = self.余额行(self.跑(source, plan))
        self.assertEqual([(row[0], row[10]) for row in rows], [('2202', 1), ('220201', 2), ('220201', None)])

    def test_按科目实际有值的维度而不是整表列数(self):
        source = self.写表('维度粒度.xlsx', [
            ['日期格', '票号', '代码', '叫法', '入', '出', '户', '部门号', '部门名', '项目号', '项目名'],
            ['2025-01-05', '001', '5001', '开发成本', 9, 0, '甲公司', None, None, 'P01', '东楼'],
            ['2025-01-06', '002', '6602', '管理费用', 7, 0, '甲公司', 'D01', '财务部', None, None],
            ['2025-01-07', '003', '1601', '固定资产-运输设备', 4, 0, '甲公司', None, None, None, None],
            ['2025-01-08', '004', '6301', '营业外收入', 6, 0, '甲公司', 'D02', '行政部', 'P02', '西楼'],
        ])
        plan = self.方案({source.name: {
            '类型': '序时账', '工作表': '明细', '表头末行': 1,
            '辅助维度': ['部门', '项目'],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '部门编码': 'H', '部门': 'I',
                   '项目编码': 'J', '项目': 'K'},
        }})
        rule = self.目录 / '本批规则.json'
        rule.write_text(json.dumps({'6301':['营业外收入','项目',7]}),encoding='utf-8')
        process = self.跑(source, plan, '--科目规则',str(rule))
        rows = {row[4]: row for row in self.序时行(process)}
        self.assertEqual(rows['5001'][8:10], ('P01', '东楼'))
        self.assertNotIn('多个', str(rows['5001'][8]) + str(rows['5001'][9]))
        self.assertEqual(rows['6602'][8:10], ('D01', '财务部'))
        self.assertEqual(rows['1601'][6:10], (4, 0, None, None))
        self.assertNotIn('运输设备', str(rows['1601'][8]) + str(rows['1601'][9]))
        self.assertEqual(rows['6301'][8:10],('P02','西楼'))
        self.assertEqual(rows['6301'][13:],('D02','行政部','P02','西楼'))

    def test_旧版只有一个部门时直接保留编码和名称(self):
        source = self.写表('旧部门.xlsx', [
            ['记账日期', '凭证编号', '科目编号', '科目名称', '借方发生额', '贷方发生额', '公司名称', '柜号', '柜名', '项号', '项名'],
            ['2025-01-05', '001', '6602', '管理费用', 7, 0, '甲公司', 'D01', '财务部', None, None],
            ['2025-01-06', '002', '5001', '开发成本', 9, 0, '甲公司', None, None, 'P01', '东楼'],
        ])
        plan = self.方案({source.name: {
            '类型': '序时账', '读取': '专用格式', '工作表': '明细', '表头末行': 1,
            '辅助维度': ['部门', '项目'],
            '列': {'日期': 'A', '凭证号': 'B', '科目编码': 'C', '科目名称': 'D',
                   '借方': 'E', '贷方': 'F', '公司': 'G', '部门编码': 'H', '部门': 'I',
                   '项目编码': 'J', '项目': 'K'},
        }})
        rows = {row[4]: row for row in self.序时行(self.跑(source, plan))}
        self.assertEqual(rows['6602'][8:10], ('D01', '财务部'))
        self.assertEqual(rows['5001'][8:10], ('P01', '东楼'))

    def test_已选发生额对不上且未指出另一组时停下(self):
        source = self.写表('错列.xlsx', [
            ['2022年1月至2023年12月'],
            ['户', '代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末'],
            ['甲公司', '1001', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '工作表': '明细', '表头末行': 2, '辅助维度': [],
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'G', '贷方': 'H', '期末': 'I'},
        }})
        process = self.跑(source, plan)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('期初10.00', process.stderr)
        self.assertIn('借方6.00', process.stderr)
        self.assertIn('贷方1.00', process.stderr)
        self.assertIn('期末35.00', process.stderr)
        self.assertIn('没有改用', process.stderr)
        self.assertNotIn('借方30.00', process.stderr)
        self.没有结果()

    def test_只在模型更新方案后才使用另一组(self):
        source = self.写表('一组对上.xlsx', [
            ['户', '代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末', '方向'],
            ['甲公司', '1001', '库存现金-人民币', 10, 30, 5, 6, 1, 35, '借'],
        ])
        config = {
            '类型': '余额表', '工作表': '明细', '表头末行': 1, '辅助维度': [],
            '会计期间': '2022-01~2023-12',
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'G', '贷方': 'H', '期末': 'I', '方向': 'J'},
        }
        groups = {'本期': {'借方': 'E', '贷方': 'F'}, '累计': {'借方': 'G', '贷方': 'H'}}
        for mode in ('通用', '专用格式'):
            for extra in ({}, {'发生额': groups}):
                for flags in (('--预检',), ()):
                    with self.subTest(mode=mode, candidates=bool(extra), flags=flags):
                        plan = self.方案({source.name: {**config, '读取': mode, **extra}})
                        result = self.跑(source, plan, *flags)
                        self.assertNotEqual(result.returncode, 0, result.stdout)
                        self.assertIn('借方6.00', result.stderr)
                        self.assertIn('没有改用', result.stderr)
                        self.assertIn('第2行', result.stderr)
                        if extra:
                            self.assertIn('本期', result.stderr)
                            self.assertIn('1 行对得上', result.stderr)
                        self.没有结果()
        for mode in ('通用', '专用格式'):
            confirmed = {**config, '读取': mode, '发生额': groups,
                         '列': {**config['列'], **groups['本期']}}
            rows = self.余额行(self.跑(source, self.方案({source.name: confirmed})))
            self.assertEqual(rows[0][6:8], (30, 5))

    def test_两组净额都对上但借贷发生额不同时停下(self):
        source = self.写表('两组都平.xlsx', [
            ['2022年1月至2023年12月'],
            ['户', '代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末'],
            ['甲公司', '1001', '库存现金-人民币', 10, 30, 5, 50, 25, 35],
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '工作表': '明细', '表头末行': 2, '辅助维度': [],
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'I'},
            '发生额': {'本期': {'借方': 'E', '贷方': 'F'}, '累计': {'借方': 'G', '贷方': 'H'}},
        }})
        process = self.跑(source, plan)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('借贷发生额不同', process.stderr)
        self.assertIn('借方30.00', process.stderr)
        self.assertIn('借方50.00', process.stderr)
        self.没有结果()

    def test_两组都对不上时停下并列出证据(self):
        source = self.写表('两组都不平.xlsx', [
            ['2022年1月至2023年12月'],
            ['户', '代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末'],
            ['甲公司', '1001', '库存现金-人民币', 10, 1, 1, 2, 2, 35],
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '工作表': '明细', '表头末行': 2, '辅助维度': [],
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'I'},
            '发生额': {'本期': {'借方': 'E', '贷方': 'F'}, '累计': {'借方': 'G', '贷方': 'H'}},
        }})
        process = self.跑(source, plan)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('本期', process.stderr)
        self.assertIn('累计', process.stderr)
        self.assertIn('对不上', process.stderr)
        self.assertIn('没有改用', process.stderr)
        self.没有结果()

    def test_已选发生额只差一行也停下(self):
        source = self.写表('少数不平.xlsx', [
            ['2022年1月至2023年12月'],
            ['户', '代码', '叫法', '月初', '本次入', '本次出', '累计入', '累计出', '月末'],
            ['甲公司', '1001', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
            ['甲公司', '1002', '银行存款-人民币', 0, 8, 3, 1, 1, 5],
            ['甲公司', '1601', '固定资产', 0, 4, 1, 1, 0, 9],
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '工作表': '明细', '表头末行': 2, '辅助维度': [],
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'I'},
            '发生额': {'本期': {'借方': 'E', '贷方': 'F'}, '累计': {'借方': 'G', '贷方': 'H'}},
        }})
        process = self.跑(source, plan)
        self.assertNotEqual(process.returncode, 0, process.stdout)
        self.assertIn('1601', process.stderr)
        self.assertIn('2 行对得上，1 行对不上', process.stderr)
        self.没有结果()

    def test_单年金额对不上仍保留原金额(self):
        source = self.写表('单年不平.xlsx', [
            ['2025年1月至2025年12月'],
            ['户', '代码', '叫法', '月初', '入', '出', '月末'],
            ['甲公司', '1001', '库存现金-人民币', 10, 6, 1, 35],
        ])
        plan = self.方案({source.name: {
            '类型': '余额表', '工作表': '明细', '表头末行': 2, '辅助维度': [],
            '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '期初': 'D',
                   '借方': 'E', '贷方': 'F', '期末': 'G'},
        }})
        rows = self.余额行(self.跑(source, plan))
        self.assertEqual(rows[0][6:8], (6, 1))
        self.assertEqual(rows[0][4], 10)
        self.assertEqual(rows[0][8], 35)


if __name__ == '__main__':
    unittest.main()
