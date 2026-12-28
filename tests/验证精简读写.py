from types import SimpleNamespace
import sys
import tempfile
import unittest
import zipfile
from contextlib import ExitStack, contextmanager
from datetime import date
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

脚本目录 = Path(__file__).resolve().parents[1] / 'scripts'
if str(脚本目录) not in sys.path:
    sys.path.insert(0, str(脚本目录))

import 读取账表
import 清洗账表


@contextmanager
def 强制不用calamine():
    with mock.patch.dict(sys.modules,{'python_calamine':None}):
        yield
class 精简写出测试(unittest.TestCase):
    def test_write_book只保留必要写出_001文本公式文本日期小数与隐藏余额(self):
        with tempfile.TemporaryDirectory() as 目录:
            路径 = Path(目录) / '极简.xlsx'
            sheets = [
                ('序时账', ['编码','公式文本','日期','金额','级次'], [('001','=1+1',date(2024,1,2),12345,3)],(3,),[12]*5),
                ('原始辅助余额', ['辅助项', '余额'], [['甲', 100]], (1,), [12, 12]),
            ]
            清洗账表._write_book(路径, sheets, 2)

            book = load_workbook(路径, data_only=False)
            try:
                ws = book['序时账']
                self.assertIsNone(ws.freeze_panes, '精简后不应冻结窗格')
                self.assertIn(ws.auto_filter.ref, (None, ''), '精简后不应保留自动筛选')
                for 维度 in ws.column_dimensions.values():
                    self.assertFalse(维度.customWidth, '精简后不应写自定义列宽')

                标题 = ws.cell(1, 1)
                self.assertIsNone(标题.fill.fill_type, '标题不应再带彩色底色')
                self.assertFalse(标题.font.color and str(标题.font.color.rgb).endswith('FFFFFF'),
                                 '标题不应再带白色字体颜色')

                self.assertEqual(ws.cell(2, 1).value, '001')
                self.assertEqual(ws.cell(2, 1).data_type, 's')
                self.assertEqual(ws.cell(2, 2).value, '=1+1')
                self.assertEqual(ws.cell(2, 2).data_type, 's', '=1+1 必须按原文本写出而非公式')
                self.assertEqual(ws.cell(2, 3).value.date(), date(2024, 1, 2))
                self.assertAlmostEqual(ws.cell(2, 4).value, 123.45, places=6)
                self.assertEqual(book['原始辅助余额'].sheet_state, 'hidden')
                self.assertEqual(ws.cell(2,5).value,3)
                self.assertEqual(ws.cell(2,5).data_type,'n')
            finally:
                book.close()


class 精简回读复核测试(unittest.TestCase):
    def _样例(self):
        行类 = 读取账表.行
        位置 = 读取账表.位置
        r1 = 行类(位置('来源', '凭证', 2), ('甲', '', '', '3801'), {4: '其他收入'}, (0, 100),
                 日期=date(2024, 1, 1), 凭证='1', 期间='2024-01')
        r2 = 行类(位置('来源', '凭证', 3), ('甲', '', '', '3801'), {4: '其他收入'}, (200, 0),
                 日期=date(2024, 1, 2), 凭证='2', 期间='2024-01')
        原表 = 读取账表.表('序时账', '来源', '凭证', 1, {}, [r1, r2], [], '', [], '分列')
        表头 = 清洗账表.表头['序时账']
        金额列 = set(清洗账表.金额列['序时账'])
        辅助列=表头.index('辅助核算名称')

        def 预期行(r, 辅助值):
            值 = [None] * len(表头)
            值[0], 值[1], 值[2], 值[3] = r.日期, r.类型 or None, r.凭证, r.摘要 or None
            值[4], 值[5] = r.编码[3], '其他收入'
            值[6], 值[7] = r.金额
            值[12] = r.期间 or None
            值[辅助列] = 辅助值
            return tuple(值)

        return 原表, 表头, 金额列, 辅助列, [预期行(r1, '辅助一'), 预期行(r2, '辅助二')]

    def _写盘(self, 路径, 表头, 金额列, 行元组们, precision, 改动=None):
        wb = Workbook()
        ws = wb.active
        ws.title = '序时账'
        ws.append(list(表头))
        改动 = 改动 or {}
        for 序号, 行元组 in enumerate(行元组们, start=2):
            单元格行 = []
            for 列号, 值 in enumerate(行元组):
                if (序号, 列号) in 改动:
                    值 = 改动[(序号, 列号)]
                elif 值 is not None and 列号 in 金额列:
                    值 = 值 / (10 ** precision)
                单元格行.append(值)
            ws.append(单元格行)
        wb.save(路径)
        wb.close()

    def test_verify_output合法通过且三类篡改均拦截_openpyxl与可选calamine共用(self):
        原表, 表头, 金额列, 辅助列, 预期 = self._样例()
        首个金额列 = sorted(金额列)[0]
        with tempfile.TemporaryDirectory() as 目录:
            目录 = Path(目录)
            场景 = [
                ('合法', 预期, {}, True),
                ('实际金额错', 预期, {(2, 首个金额列): 999.0}, False),
                ('尾行漏', 预期, '只写一行', False),
                ('改辅助', 预期, {(2, 辅助列): '篡改后的辅助'}, False),
            ]
            for 模式 in ('默认读取(可用时calamine)', 'openpyxl共用回读'):
                for 场景名, 预期行集, 改动, 应通过 in 场景:
                    with self.subTest(模式=模式, 场景=场景名):
                        路径 = 目录 / f'{模式[:3]}_{场景名}.xlsx'
                        落盘行 = 预期行集[:1] if 改动 == '只写一行' else 预期行集
                        覆盖 = {} if 改动 in ({}, '只写一行') else 改动
                        self._写盘(路径, 表头, 金额列, 落盘行, 2, 覆盖)
                        上下文 = 强制不用calamine() if 模式.startswith('openpyxl') else ExitStack()
                        with 上下文:
                            if 应通过:
                                清洗账表._verify_output(路径, '序时账', 预期行集, 2, 原表, '甲', 表头, [])
                            else:
                                with self.assertRaises(清洗账表.输入错误):
                                    清洗账表._verify_output(路径, '序时账', 预期行集, 2, 原表, '甲', 表头, [])


class 读取布局内存zip测试(unittest.TestCase):
    def _读布局(self, 目录, 名称, 单元格xml):
        # 所有标签显式加命名空间前缀 x:，合并单元格放在 sheetData 之后且引用空白坐标 F2:G2。
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<x:sheetData><x:row r="1">{单元格xml}</x:row></x:sheetData>'
            '<x:mergeCells count="1"><x:mergeCell ref="F2:G2"/></x:mergeCells>'
            '</x:worksheet>'
        )
        路径 = Path(目录) / f'{名称}.xlsx'
        with zipfile.ZipFile(路径, 'w') as zf:
            zf.writestr('xl/worksheets/sheet1.xml', xml)
        return 读取账表.读取布局(str(路径), 'xl/worksheets/sheet1.xml')

    def test_命名空间前缀合并范围与三类公式值处理正确(self):
        with tempfile.TemporaryDirectory() as 目录:
            布局 = self._读布局(
                目录, '全部形态',
                '<x:c r="C1" t="str"><x:f>"甲"</x:f><x:v/></x:c>'
                '<x:c r="D1" t="str"><x:f>"乙"</x:f></x:c>'
                '<x:c r="E1"><x:f>1-1</x:f><x:v>0</x:v></x:c>')
        self.assertEqual(布局, ([(6, 2, 7, 2)], {'C1','D1'}))
class 本批维度测试(unittest.TestCase):
    def test_本批维度缓存隔离与补充核对联动(self):
        row = 读取账表.行(读取账表.位置('源','页',2),('甲','','','1001'),{4:'测试'},(1,0))
        row.原列 = {'客户':('01','甲方')}
        book = SimpleNamespace(补充核对=None,行=[row])
        取 = 清洗账表.本批维度([book])
        首次 = 取(row)
        self.assertIs(取(row), 首次)
        另一本 = SimpleNamespace(补充核对=[],行=[row])
        清洗账表.本批维度([另一本])(row)
        self.assertIs(取(row), 首次)
        book.补充核对 = []
        row.配套维度 = (('部门','02','二部'),)
        self.assertEqual(取(row)['部门'],[('02','二部')])
class 写出文件组测试(unittest.TestCase):
    def _任务组(self, 目录, 前缀):
        sheets = ('序时账', ['摘要', '金额'], [['测试', 12345]], (1,), [12, 12])
        return [
            (Path(目录) / f'{前缀}一.xlsx', [sheets]),
            (Path(目录) / f'{前缀}二.xlsx', [sheets]),
        ]

    def test_串行与并行均完整写出真实小文件(self):
        with tempfile.TemporaryDirectory() as 目录:
            for 并行 in (False, True):
                with self.subTest(并行=并行):
                    任务 = self._任务组(目录, f'正常{并行}')
                    清洗账表.写出文件组(任务, 2, 并行=并行)
                    for 路径, _ in 任务:
                        self.assertTrue(路径.exists())
                        book = load_workbook(路径, read_only=True, data_only=True)
                        try:
                            行们 = list(book['序时账'].values)
                            self.assertEqual(行们[0], ('摘要', '金额'))
                            self.assertEqual(行们[1][0], '测试')
                            self.assertAlmostEqual(行们[1][1], 123.45, places=6)
                        finally:
                            book.close()

    def test_串行与并行金额过大均传播异常(self):
        with tempfile.TemporaryDirectory() as 目录:
            for 并行 in (False, True):
                with self.subTest(并行=并行):
                    任务 = self._任务组(目录, f'超限{并行}')
                    坏表 = ('序时账', ['摘要', '金额'], [['过大', 10 ** 15]], (1,), [12, 12])
                    任务[0] = (Path(目录) / f'超限{并行}坏.xlsx', [坏表])
                    with self.assertRaises(清洗账表.输入错误):
                        清洗账表.写出文件组(任务, 2, 并行=并行)


if __name__ == '__main__':
    unittest.main()
