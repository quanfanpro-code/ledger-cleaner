"""用合成余额表核验：发生额列由方案写明，脚本按该列读取，不改选。"""
import json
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

    def 方案(self, source, columns, end=1):
        mark = columns.get('借方', '') + columns.get('贷方', '')
        path = self.目录 / f'{source.stem}-{mark}-方案.json'
        path.write_text(json.dumps({source.name: {
            '类型': '余额表', '工作表': 'Sheet', '表头末行': end, '辅助维度': [],
            '列': columns,
        }}, ensure_ascii=False), encoding='utf-8')
        return path

    def 跑(self, *files, 预检=False, 余额期间=None, 方案=None):
        args = [sys.executable, str(入口), '--输入', *map(str, files),
                '--输出目录', str(self.目录)]
        if 预检:
            args.append('--预检')
        if 余额期间:
            args.extend(['--余额期间', 余额期间])
        if 方案:
            args.extend(['--版式方案', str(方案)])
        return subprocess.run(args, capture_output=True, encoding='utf8')

    def test_跨年应取本期而非本年累计(self):
        source = self.写('跨年余额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
        ])
        plan = self.方案(source, {'公司':'A','科目编码':'B','科目名称':'C','期初':'D','借方':'E','贷方':'F','期末':'I'}, 2)
        preview = self.跑(source, 预检=True, 方案=plan)
        self.assertEqual(preview.returncode, 0, preview.stderr)
        self.assertIn('未改选', preview.stdout)
        process = self.跑(source, 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))
        fields = {row[3]: row[4] for row in self.读(
            next(result.glob('*_清洗核对.xlsx')), '读取与取数说明')}
        self.assertEqual((fields['借方'], fields['贷方']), ('E', 'F'))

    def test_同净额不同总额两套方案都按所写列读取(self):
        source = self.写('同净额不同总额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 50, 25, 35],
        ])
        base = {'公司':'A','科目编码':'B','科目名称':'C','期初':'D','期末':'I'}
        current = self.方案(source, {**base, '借方':'E', '贷方':'F'}, 2)
        annual = self.方案(source, {**base, '借方':'G', '贷方':'H'}, 2)
        for plan, amounts in ((current, (30, 5)), (annual, (50, 25))):
            process = self.跑(source, 方案=plan)
            self.assertEqual(process.returncode, 0, process.stderr)
            self.assertNotIn('借贷总额不同', process.stderr)
            result = Path(process.stdout.split('成果目录：')[-1].strip())
            rows = self.读(next(result.glob('*_科目余额表.xlsx')))
            self.assertEqual(rows[0][6:8], amounts)

    def test_命令行余额期间按方案列读取(self):
        source = self.写('无期间余额.xlsx', [
            ['公司名称', '科目编码', '科目名称', '期初余额', '本期借方', '本期贷方',
             '本年累计借方金额', '本年累计贷方金额', '期末余额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 30, 5, 6, 1, 35],
        ])
        plan = self.方案(source, {'公司':'A','科目编码':'B','科目名称':'C','期初':'D','借方':'E','贷方':'F','期末':'I'})
        process = self.跑(source, 余额期间='2022-01~2023-12', 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))

    def test_标题跨年时按方案中的账面发生额读取(self):
        source = self.写('标题跨年余额.xlsx', [
            ['2022年至2023年科目余额表'],
            ['公司名称', '科目编号', '科目名称', '借贷方向', '是否明细科目', '科目级次',
             '账面期初数', '账面借方发生额', '账面贷方发生额', '账面期末数',
             '本年累计借方金额', '本年累计贷方金额'],
            ['桥湾物流', '1001010101', '库存现金-人民币', '借', '是', 1, 10, 30, 5, 35, 6, 1],
        ])
        plan = self.方案(source, {
            '公司':'A','科目编码':'B','科目名称':'C','期初':'G','借方':'H','贷方':'I','期末':'J'}, 2)
        process = self.跑(source, 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))

    def test_方案指定右侧本期列时不改选(self):
        source = self.写('候选列偏右余额.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '期末余额',
             '本年累计借方金额', '本年累计贷方金额',
             *[f'备注{i}' for i in range(1, 11)],
             '本期借方', '本期贷方'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 10, 35, 6, 1,
             *([None] * 10), 30, 5],
        ])
        plan = self.方案(source, {
            '公司':'A','科目编码':'B','科目名称':'C','期初':'D','期末':'E','借方':'R','贷方':'S'}, 2)
        process = self.跑(source, 预检=True, 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertIn('未改选', process.stdout)
        self.assertIn('借方R', process.stdout)
        process = self.跑(source, 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (30, 5))
        fields = {row[3]: row[4] for row in self.读(
            next(result.glob('*_清洗核对.xlsx')), '读取与取数说明')}
        self.assertEqual((fields['借方'], fields['贷方']), ('R', 'S'))

    def test_两组发生额分别按方案读取(self):
        source = self.写('辅助两列不同.xlsx', [
            ['2022年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初余额', '期末余额',
             '本年累计借方金额', '本年累计贷方金额', '本期借方', '本期贷方', '辅助核算名称'],
            ['桥湾物流', r'1001010101\库存现金-人民币科目合计', '库存现金-人民币', 10, 35, 30, 5, 30, 5, None],
            ['桥湾物流', '1001010101', '库存现金-人民币', 0, 10, 6, 0, 10, 0, '甲对象'],
        ])
        base = {'公司':'A','科目编码':'B','科目名称':'C','期初':'D','期末':'E'}
        current = self.方案(source, {**base, '借方':'H', '贷方':'I'}, 2)
        annual = self.方案(source, {**base, '借方':'F', '贷方':'G'}, 2)
        process = self.跑(source, 方案=current)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertNotIn('借贷总额不同', process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual({row[6] for row in rows}, {30, 10})
        failed = self.跑(source, 方案=annual)
        self.assertNotEqual(failed.returncode, 0, failed.stdout)
        self.assertIn('对不上', failed.stderr)

    def test_期初期末借贷分列空白一侧按零(self):
        source = self.写('分列余额.xlsx', [
            ['2023年1月至2023年12月'],
            ['公司名称', '科目编码', '科目名称', '期初借方', '期初贷方',
             '本期借方', '本期贷方', '期末借方', '期末贷方'],
            ['桥湾物流', '1001010101', '库存现金-人民币', 100, None, 30, 5, 125, None],
        ])
        plan = self.方案(source, {
            '公司':'A','科目编码':'B','科目名称':'C','期初借方':'D','期初贷方':'E',
            '借方':'F','贷方':'G','期末借方':'H','期末贷方':'I'}, 2)
        process = self.跑(source, 方案=plan)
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
        plan = self.方案(source, {
            '公司':'A','科目编码':'B','科目名称':'C','方向':'D',
            '期初借方':'E','期初贷方':'F','借方':'G','贷方':'H','期末借方':'K','期末贷方':'L'}, 2)
        process = self.跑(source, 方案=plan)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = Path(process.stdout.split('成果目录：')[-1].strip())
        rows = self.读(next(result.glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8], (5, 30))


if __name__ == '__main__':
    unittest.main()
