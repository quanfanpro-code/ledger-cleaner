"""用合成余额表核验跨年余额取数：本期与本年累计按余额关系取证。"""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'


class 余额取数(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='余额取数-'))

    def 写(self, file, rows):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        path = self.目录 / file
        book.save(path)
        return path

    def 读(self, path, sheet=None):
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            return list((book[sheet] if sheet else book.active).values)[1:]
        finally:
            book.close()

    def 跑(self, *files, 预检=False, 余额期间=None):
        args = [sys.executable, str(入口), '--输入', *map(str, files),
                '--输出目录', str(self.目录)]
        if 预检:
            args.append('--预检')
        if 余额期间:
            args.extend(['--余额期间', 余额期间])
        return subprocess.run(args, capture_output=True, encoding='utf8')

    def test_跨年应取本期而非本年累计(self):
        source = self.写('跨年余额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
        ])
        process = self.跑(source)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))
        fields = {row[3]: row[4] for row in self.读(
            next(result.glob('*_清洗核对.xlsx')), '字段定位')}
        self.assertEqual((fields['借方'], fields['贷方']), ('E', 'F'))

    def test_同净额不同总额预检和出表均失败(self):
        source = self.写('同净额不同总额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 50, 25, 35],
        ])
        for 预检 in (True, False):
            process = self.跑(source, 预检=预检)
            self.assertNotEqual(process.returncode, 0, process.stdout)
            self.assertIn('本期', process.stderr)
        self.assertFalse(list(self.目录.glob('*/*_清洗核对.xlsx')))


    def test_命令行余额期间触发跨年核验(self):
        source = self.写('无期间余额.xlsx', [
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
        ])
        process = self.跑(source, 余额期间='2022-01~2023-12')
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))

    def test_标题只有跨年年度时触发核验(self):
        source = self.写('标题跨年余额.xlsx', [
            ['2022年至2023年科目余额表'],
            ['公司名称', '科目编号', '科目名称', '借贷方向', '是否明细科目', '科目级次',
             '账面期初数', '账面借方发生额', '账面贷方发生额', '账面期末数',
             '本年累计借方金额', '本年累计贷方金额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', '借', '是', 1, 10, 30, 5, 35, 6, 1],
        ])
        process = self.跑(source)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))

    def test_候选列在无关列右侧仍按全期证据取数(self):
        source = self.写('候选列偏右余额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '期末余额',
             '本年累计借方金额', '本年累计贷方金额',
             *[f'备注{i}' for i in range(1, 11)],
             '本期借方', '本期贷方'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 35, 6, 1,
             *([None] * 10), 30, 5],
        ])
        process = self.跑(source, 预检=True)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertIn('本期列', process.stdout)
        self.assertIn('借方R', process.stdout)
        process = self.跑(source)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))
        fields = {row[3]: row[4] for row in self.读(
            next(result.glob('*_清洗核对.xlsx')), '字段定位')}
        self.assertEqual((fields['借方'], fields['贷方']), ('R', 'S'))

    def test_辅助行两组借贷不同也判冲突(self):
        source = self.写('辅助两列不同.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '期末余额',
             '本年累计借方金额', '本年累计贷方金额', '本期借方', '本期贷方', '辅助核算名称'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 35, 30, 5, 30, 5, None],
            ['桥湾物流', '1001010101', '库存现金-人民币', 0, 10, 6, 0, 10, 0, '甲对象'],
        ])
        for 预检 in (True, False):
            process = self.跑(source, 预检=预检)
            self.assertNotEqual(process.returncode, 0, process.stdout)
            self.assertIn('借贷总额不同', process.stderr)
        self.assertFalse(list(self.目录.glob('*/*_清洗核对.xlsx')))

    def test_期初期末借贷分列空白一侧按零(self):
        source = self.写('分列余额.xlsx', [
            ['2023年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初借方', '期初贷方',
             '本期借方', '本期贷方', '期末借方', '期末贷方'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 100, None, 30, 5, 125, None],
        ])
        process = self.跑(source)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertIn(125, rows[0])


    def test_期初期末分列同时有贷方向不改净值(self):
        source = self.写('分列并带方向.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '借贷方向',
             '期初借方', '期初贷方', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末借方', '期末贷方'],
            ['桥湾物流', '1001010101', '库存现金-人民币', '贷',
             None, 10, 5, 30, 1, 6, None, 35],
        ])
        process = self.跑(source)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (5, 30))


if __name__ == '__main__':
    unittest.main()
