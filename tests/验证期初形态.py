import json
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

import 读取账表 as reader
from types import SimpleNamespace
from 接入专用格式 import 核对上级

位置 = reader.位置
行 = reader.行
两组 = {'本期': {}, '累计': {}}


def 造行(company='甲公司', period='2025-01', code='1001', amounts=(1000, 0, 0, 1000), line=2):
    codes = (company, '0', '0', code, '0', '0', '0', '0', '0', '0')
    return 行(位置('合成.xlsx', 'Sheet', line), codes, {4: '库存现金'}, amounts, 期间=period)


def 造样本(row, current, annual):
    return {
        '行': row, '位置': row.位置, '科目': row.编码[3],
        '期初': row.金额[0], '期末': row.金额[3],
        '组': {'本期': current, '累计': annual},
    }


class 期初形态(unittest.TestCase):
    def 判别(self, rows, samples, groups=两组, period='2025-01~2025-12'):
        function = getattr(reader, '判别期初形态', None)
        self.assertIsNotNone(function, '尚未提供共享期初形态判别函数')
        return function(rows, samples, groups, period)

    def test_四种判别状态和毛额差异(self):
        cases = [
            ('只有累计', (1000, 500, 200, 1300), (300, 100), (500, 200),
             '年初表（累计式成立）', 1, 0),
            ('只有本期', (1200, 300, 100, 1400), (300, 100), (1000, 500),
             '截止月当月表（仅本期式成立，不能直接当年初）', 0, 1),
            ('两式成立但毛额不同', (1000, 600, 400, 1200), (300, 100), (600, 400),
             '年初表（两式均成立，优先按年初表处理）', 1, 1),
            ('两式不成立', (1000, 0, 0, 2000), (100, 0), (200, 0),
             '异常：两式均不成立', 0, 0),
        ]
        for label, amounts, current, annual, shape, ok_annual, ok_current in cases:
            with self.subTest(label=label):
                row = 造行(amounts=amounts)
                result = self.判别([row], [造样本(row, current, annual)])
                self.assertEqual(result[0][2], shape)
                self.assertEqual(result[0][3:7], (1, ok_annual, ok_current, 0))
                self.assertNotIn('已证明本期是整段期间', result[0][2])
                self.assertIn('合成.xlsx', result[0][7])

    def test_整组异常仍有原表证据(self):
        annual_row = 造行(amounts=(1000, 500, 200, 1300))
        current_row = 造行(code='1002', line=3, amounts=(1200, 300, 100, 1400))
        samples = [
            造样本(annual_row, (300, 100), (500, 200)),
            造样本(current_row, (300, 100), (1000, 500)),
        ]
        result = self.判别([annual_row, current_row], samples)
        self.assertEqual(result[0][2], '异常：两式均不成立')
        self.assertEqual(result[0][3:7], (2, 1, 1, 0))
        self.assertIn('合成.xlsx', result[0][7])

    def test_缺两组和未核实行不能伪装整组成立(self):
        row = 造行()
        result = self.判别([row], [], groups=None)
        self.assertEqual(result[0][2], '证据不足：缺少本期和本年累计两组发生额')
        self.assertEqual(result[0][3:7], (1, 0, 0, 1))

        result = self.判别([row], [], groups=两组)
        self.assertEqual(result[0][2], '证据不足：无可核实行')

        other = 造行(code='1002', line=3)
        sample = 造样本(row, (0, 0), (0, 0))
        result = self.判别([row, other], [sample])
        self.assertEqual(result[0][2], '证据不足：存在未核实行')
        self.assertEqual(result[0][3:7], (2, 1, 1, 1))

    def test_一月公司和期间分组及大额整数(self):
        base = 100_000_000_000_000
        first = 造行(company='甲公司', period='2025-01', amounts=(base, 600, 400, base + 200))
        second = 造行(company='乙公司', period='2025-02', code='1002', line=3,
                     amounts=(1200, 300, 100, 1400))
        samples = [
            造样本(first, (300, 100), (600, 400)),
            造样本(second, (300, 100), (1000, 500)),
        ]
        result = self.判别([first, second], samples)
        self.assertEqual({(item[0], item[1]) for item in result},
                         {('甲公司', '2025-01'), ('乙公司', '2025-02')})
        self.assertEqual(result[0][2], '年初表（两式均成立，优先按年初表处理）')
        self.assertEqual(result[1][2], '截止月当月表（仅本期式成立，不能直接当年初）')
        self.assertEqual(self.判别([], []), [])


def 写余额(case, name, rows):
    directory = Path(tempfile.mkdtemp(prefix='期初形态-'))
    book = Workbook()
    sheet = book.active
    sheet.title = '明细'
    sheet.append(['公司', '科目编码', '科目名称', '方向', '期初',
                  '本期借', '本期贷', '累计借', '累计贷', '期末'])
    for row in rows:
        sheet.append(row)
    source = directory / name
    book.save(source)
    book.close()
    return source


def 写方案(source, period='2025-01~2025-12', mode='通用', include_groups=True):
    entry = {
        '类型': '余额表', '读取': mode, '工作表': '明细', '表头末行': 1,
        '辅助维度': [], '会计期间': period,
        '列': {'公司': 'A', '科目编码': 'B', '科目名称': 'C', '方向': 'D',
               '期初': 'E', '借方': 'F', '贷方': 'G', '期末': 'J'},
    }
    if include_groups:
        entry['发生额'] = {
            '本期': {'借方': 'F', '贷方': 'G'},
            '累计': {'借方': 'H', '贷方': 'I'},
        }
    plan = source.with_suffix('.json')
    plan.write_text(json.dumps({source.name: entry}, ensure_ascii=False), encoding='utf-8')
    return plan


def 运行(source, plan, preview=False):
    command = [sys.executable, '-X', 'utf8', str(ROOT / 'scripts' / '清洗账表.py'),
               '--输入', str(source), '--输出目录', str(source.parent),
               '--版式方案', str(plan)]
    if preview:
        command.append('--预检')
    return subprocess.run(command, capture_output=True, encoding='utf-8')


class 期初形态入口(unittest.TestCase):
    def test_单年两式不成立保留原金额并留痕(self):
        source = 写余额(self, '单年异常.xlsx', [
            ['甲公司', '1001', '库存现金', '借', 10, 1, 0, 2, 0, 20],
        ])
        plan = 写方案(source)
        preview = 运行(source, plan, preview=True)
        self.assertEqual(preview.returncode, 0, preview.stderr)
        self.assertIn('异常：两式均不成立', preview.stdout)
        process = 运行(source, plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        book = load_workbook(next(result.glob('*_科目余额表.xlsx')), read_only=True, data_only=True)
        rows = list(book.active.values)
        book.close()
        self.assertEqual(rows[1][4], 10)
        self.assertEqual(rows[1][8], 20)
        report = next(result.glob('*_清洗核对.xlsx'))
        book = load_workbook(report, read_only=True, data_only=True)
        pending = list(book['待核记录'].values)
        book.close()
        self.assertTrue(any('异常：两式均不成立' in str(row) for row in pending))

    def test_通用和专用格式同口径(self):
        for mode in ('通用', '专用格式'):
            with self.subTest(mode=mode):
                source = 写余额(self, f'{mode}.xlsx', [
                    ['甲公司', '1001', '库存现金', '借', 12, 3, 1, 10, 5, 14],
                ])
                result = 运行(source, 写方案(source, mode=mode), preview=True)
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertIn('截止月当月表（仅本期式成立，不能直接当年初）', result.stdout)

    def test_跨年两式不成立仍由现有门禁停止(self):
        for preview in (True, False):
            source = 写余额(self, f'跨年异常{preview}.xlsx', [
                ['甲公司', '1001', '库存现金', '借', 10, 1, 0, 2, 0, 20],
            ])
            result = 运行(source, 写方案(source, period='2022-01~2023-12'), preview=preview)
            self.assertNotEqual(result.returncode, 0, result.stdout)
            self.assertIn('已选发生额列对不上', result.stderr)
            self.assertFalse(list(source.parent.glob('20*年')))

    def test_缺两组旧方案仍运行(self):
        source = 写余额(self, '缺两组.xlsx', [
            ['甲公司', '1001', '库存现金', '借', 10, 3, 1, 3, 1, 12],
        ])
        result = 运行(source, 写方案(source, include_groups=False), preview=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('证据不足：缺少本期和本年累计两组发生额', result.stdout)



class 期初形态核对页(unittest.TestCase):
    def test_核对页包含公司期间形态和证据(self):
        source = 写余额(self, '核对页.xlsx', [
            ['甲公司', '1001', '库存现金', '借', 10, 3, 1, 3, 1, 12],
            ['乙公司', '1001', '库存现金', '借', 12, 3, 1, 10, 5, 14],
        ])
        plan = 写方案(source)
        preview = 运行(source, plan, preview=True)
        self.assertEqual(preview.returncode, 0, preview.stderr)
        self.assertIn('年初表（两式均成立，优先按年初表处理）', preview.stdout)
        process = 运行(source, plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        report = next(result.glob('*_清洗核对.xlsx'))
        book = load_workbook(report, read_only=True, data_only=True)
        rows = list(book['读表结果'].values)
        book.close()
        self.assertEqual(rows[0][-3:], ('公司/期间', '期初形态', '判别依据'))
        details = [row for row in rows[1:] if row[-3] is not None]
        self.assertEqual(len(details), 2)
        shapes = {row[-3]: row[-2] for row in details}
        self.assertEqual(shapes['甲公司/2025-01~2025-12'],
                         '年初表（两式均成立，优先按年初表处理）')
        self.assertEqual(shapes['乙公司/2025-01~2025-12'],
                         '截止月当月表（仅本期式成立，不能直接当年初）')
        self.assertTrue(all('累计式' in row[-1] and '本期式' in row[-1] and '未核实' in row[-1]
                            for row in details))
        self.assertTrue(all('核对页.xlsx' in row[-1] for row in details))



def 科目行(company, code, amounts, level, line):
    row = 造行(company=company, code=code, amounts=amounts, line=line)
    row.科目级次 = level
    return row


class 勾稽差额(unittest.TestCase):
    def test_父子差额借贷反向不误报且真实差异有口径(self):
        parent = 科目行('甲公司', '1001', (0, 0, 0, 0), 1, 2)
        debit = 科目行('甲公司', '100101', (10000, 0, 0, 10000), 2, 3)
        credit = 科目行('甲公司', '100102', (-10000, 0, 0, -10000), 2, 4)
        controls = {('甲公司', '1001'): parent,
                    ('甲公司', '100101'): debit, ('甲公司', '100102'): credit}
        book = SimpleNamespace(警示=[])
        核对上级(book, controls)
        self.assertEqual(book.警示, [])

        parent.金额 = (10000, 0, 0, 10000)
        核对上级(book, controls)
        text = str(book.警示)
        self.assertIn('净额', text)
        self.assertIn('毛额', text)
        self.assertIn('100.00', text)
        self.assertIn('第3行', text)

    def test_差额说明四项均保留(self):
        function = getattr(reader, '净额毛额差额说明', None)
        self.assertIsNotNone(function, '尚未提供净额毛额差额说明')
        text = function((10000, 300, 100, 10200), (0, 300, 100, 300), 2)
        self.assertIn('期初100.00', text)
        self.assertIn('期末99.00', text)
        self.assertIn('净额', text)
        self.assertIn('毛额', text)



def 公式单元格(path):
    parts = dict(reader.工作表部件(path))
    _, formulas = reader.读取布局(path, parts['明细'])
    return formulas


def 写入公式缓存(path, cached):
    source = path.read_bytes()
    output = BytesIO()
    with zipfile.ZipFile(BytesIO(source)) as src, zipfile.ZipFile(output, 'w') as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename.startswith('xl/worksheets/') and info.filename.endswith('.xml'):
                sheet = data.decode('utf-8')
                for ref, value in cached.items():
                    pattern = rf'(<c[^>]* r="{ref}"[^>]*>\s*<f[^>]*>.*?</f>)'
                    updated, count = re.subn(pattern, rf'\1<v>{value}</v>', sheet, count=1, flags=re.S)
                    if count != 1:
                        raise AssertionError(f'{ref} 未能写入已保存结果')
                    sheet = updated
                data = sheet.encode('utf-8')
            dst.writestr(info, data)
    path.write_bytes(output.getvalue())


def 写公式余额(name, kind):
    directory = Path(tempfile.mkdtemp(prefix='公式期初-'))
    book = Workbook()
    sheet = book.active
    sheet.title = '明细'
    sheet.append(['公司', '科目编码', '科目名称', '方向', '期初',
                  '本期借', '本期贷', '累计借', '累计贷', '期末'])
    sheet.append(['甲公司', '1001', '库存现金', '借', 10, 3, 1, None, None, 12])
    if kind != '空白':
        sheet['H2'] = '=3'
        sheet['I2'] = '=1'
    source = directory / name
    book.save(source)
    book.close()
    if kind == '无缓存':
        missing = 公式单元格(source)
        if 'H2' not in missing or 'I2' not in missing:
            raise AssertionError(f'夹具不是无缓存公式：{sorted(missing)}')
    elif kind == '有缓存':
        写入公式缓存(source, {'H2': '3', 'I2': '1'})
        missing = 公式单元格(source)
        if 'H2' in missing or 'I2' in missing:
            raise AssertionError(f'夹具仍被当成未计算公式：{sorted(missing)}')
    return source


class 未计算公式发生额(unittest.TestCase):
    def test_无缓存公式两种入口预检和正式都停下(self):
        for mode in ('通用', '专用格式'):
            for preview in (True, False):
                with self.subTest(mode=mode, preview=preview):
                    source = 写公式余额(f'{mode}-无缓存-{preview}.xlsx', '无缓存')
                    result = 运行(source, 写方案(source, mode=mode), preview=preview)
                    self.assertNotEqual(result.returncode, 0, result.stdout)
                    self.assertIn('H2', result.stderr)
                    self.assertIn('公式', result.stderr)
                    self.assertNotIn('截止月当月表', result.stdout)
                    self.assertNotIn('成果目录：', result.stdout)
                    self.assertFalse(list(source.parent.glob('20*年')))

    def test_空白非公式仍按零值(self):
        for mode in ('通用', '专用格式'):
            for preview in (True, False):
                with self.subTest(mode=mode, preview=preview):
                    source = 写公式余额(f'{mode}-空白-{preview}.xlsx', '空白')
                    result = 运行(source, 写方案(source, mode=mode), preview=preview)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    self.assertNotIn('公式', result.stderr)
                    if preview:
                        self.assertIn('截止月当月表（仅本期式成立，不能直接当年初）', result.stdout)
                        self.assertIn('未核实0行', result.stdout)
                    else:
                        folder = Path(result.stdout.split('成果目录：')[-1].strip())
                        report = next(folder.glob('*_清洗核对.xlsx'))
                        book = load_workbook(report, read_only=True, data_only=True)
                        rows = list(book['读表结果'].values)
                        book.close()
                        self.assertTrue(any('截止月当月表（仅本期式成立，不能直接当年初）' in str(row) for row in rows))
                        self.assertTrue(any('未核实0' in str(row) for row in rows))

    def test_已保存公式结果不拦截(self):
        for mode in ('通用', '专用格式'):
            for preview in (True, False):
                with self.subTest(mode=mode, preview=preview):
                    source = 写公式余额(f'{mode}-有缓存-{preview}.xlsx', '有缓存')
                    result = 运行(source, 写方案(source, mode=mode), preview=preview)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    self.assertNotIn('没有已保存', result.stderr)
                    if preview:
                        self.assertIn('年初表（两式均成立，优先按年初表处理）', result.stdout)
                    else:
                        folder = Path(result.stdout.split('成果目录：')[-1].strip())
                        report = next(folder.glob('*_清洗核对.xlsx'))
                        book = load_workbook(report, read_only=True, data_only=True)
                        rows = list(book['读表结果'].values)
                        book.close()
                        self.assertTrue(any('年初表（两式均成立，优先按年初表处理）' in str(row) for row in rows))


if __name__ == '__main__':
    unittest.main()
