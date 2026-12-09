"""验证序时账凭证续行：后续分录继承首行的日期、凭证号和凭证类型，金额保持原行。"""
import json
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

import 清洗账表
import 读取账表


class 凭证续行验证(unittest.TestCase):
    def setUp(self):
        self.work = Path(tempfile.mkdtemp(prefix='凭证续行验证-'))
        self.source = self.work / '序时账样本.xlsx'
        self.make_source()

    def make_source(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '序时账'
        sheet.append(('日期', '凭证号', '凭证类型', '摘要', '科目编码', '科目名称', '借方', '贷方'))
        sheet.append((date(2025, 1, 5), '记-001', '记', '提现', '1001', '库存现金', 100, 0))
        sheet.append((None, None, None, '取备用金', '1002', '银行存款', 0, 100))
        sheet.append((date(2025, 2, 10), '付-002', '付', '付货款', '2202', '应付账款', 0, 300))
        sheet.append((None, None, None, '付二期款', '2203', '预收账款', 50, 0))
        book.save(self.source)

    def 版式方案(self):
        方案 = {'类型': '序时账', '工作表': '序时账', '表头末行': 1, '辅助维度': [],
                '列': {'日期': 'A', '凭证号': 'B', '凭证类型': 'C', '摘要': 'D',
                       '科目编码': 'E', '科目名称': 'F', '借方': 'G', '贷方': 'H'},
                '公司标识': '示例公司', '凭证续行': True}
        原文件 = self.work / '版式.json'
        原文件.write_text(json.dumps({self.source.name: 方案}, ensure_ascii=False), encoding='utf-8')
        return 清洗账表.载入版式(原文件, [self.source.name])

    def test_续行继承首行信息且金额保持(self):
        表 = 读取账表.读表(self.source, layout=self.版式方案()[self.source.name])
        self.assertEqual(表.类别, '序时账')
        self.assertEqual(len(表.行), 4)
        首行甲, 续行甲, 首行乙, 续行乙 = 表.行
        self.assertEqual((首行甲.日期, 首行甲.凭证, 首行甲.类型), (date(2025, 1, 5), '记-001', '记'))
        self.assertEqual((续行甲.日期, 续行甲.凭证, 续行甲.类型), (date(2025, 1, 5), '记-001', '记'))
        self.assertEqual(续行甲.金额, (0, 10000))
        self.assertEqual((首行乙.日期, 首行乙.凭证, 首行乙.类型), (date(2025, 2, 10), '付-002', '付'))
        self.assertEqual((续行乙.日期, 续行乙.凭证, 续行乙.类型), (date(2025, 2, 10), '付-002', '付'))
        self.assertEqual(续行乙.金额, (5000, 0))

    def test_占位日期与凭证号报原行不继承(self):
        book = load_workbook(self.source)
        sheet = book['序时账']
        sheet['A3'] = '--'
        sheet['B3'] = '0'
        book.save(self.source)
        with self.assertRaises(读取账表.输入错误) as ctx:
            读取账表.读表(self.source, layout=self.版式方案()[self.source.name])
        self.assertIn('序时账样本.xlsx / 序时账 第3行', str(ctx.exception))


if __name__ == '__main__':
    unittest.main()
