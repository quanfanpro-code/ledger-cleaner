# 期初形态判别与勾稽核对增强实施计划

> **For agentic workers:** 本计划由 Cursor 在用户授权的隔离工作区串行执行，读取 `executing-plans.md`，不采用子代理。步骤使用复选框跟踪。

**Goal:** 为期初时间点增加可追溯的统一判别，并增强父子、辅助核算的净额与毛额差异证据，不改变默认结果表和原金额。

**Architecture:** 通用与鼎信诺入口只负责按版式方案保存发生额样本；主流程在公司和期间统一后调用一个纯函数。结果复用现有 `读表结果`、`待核记录`，跨年继续由现有发生额校验拦截。

**Tech Stack:** Windows、Git Bash、本机 Python 3.14.10、openpyxl 3.1.5、XlsxWriter 3.3.5、xlrd 2.0.2、unittest。

**Spec:** `C:\Users\27651\.workbuddy\skills\ledger-cleaner\docs\superpowers\specs\2026-12-11-period-form-and-reconciliation-design.md`

**Requirement:** `C:\Users\27651\.workbuddy\skills\ledger-cleaner\docs\requirements\2026-12-11-period-form-and-reconciliation-requirement.md`

## Global Constraints

- 项目目录：`C:\Users\27651\.workbuddy\skills\ledger-cleaner`。用户交给 Cursor 的提示应明确允许创建隔离工作区；实际执行路径以 Cursor 返回为准。
- Python 只能使用 `C:\Users\27651\AppData\Local\Programs\Python\Python314\python.exe`，Git Bash 路径为 `/c/Users/27651/AppData/Local/Programs/Python/Python314/python.exe`。
- 不新增依赖，不读取或修改 `ledger-cleanse`，不直接复用其算法代码。
- 每次修改已有文件前，先备份到 `C:\Users\27651\BackUp\ledger-cleaner_年月日_时分秒\`，保留相对目录并用 `cmp` 校验；同一文件的全部修改串行完成。
- 不提交、不推送、不合并、不删除分支或工作区，不安装依赖。Git 交付由 Kimi 在第五阶段复核后处理。
- 不改变默认 13 列序时账、11 列余额表的列序和内容，不改变原编码、原级次、原金额及辅助核算证据。
- 不自动倒算年初，不将损益年初置零，不做完整截止月互证、改编码、补层级、试算平衡或脏数据自动处理。
- 脚本不得按表头关键词补选本期或累计列。只有版式方案明确写出 `发生额` 两组时才做完整判别。
- 每个新行为先 RED，再 GREEN，再 VERIFY。RED 必须是测试失败而不是语法错误、导入错误或找不到文件。
- Cursor 最终回复列出每项 RED/GREEN/VERIFY 的实际命令、退出码、测试数量、变更文件、实际工作区路径和未解决事项，不写额外过程报告。

以下命令均假定当前目录为实际项目工作区，Python 变量先设置为：

```bash
PY="/c/Users/27651/AppData/Local/Programs/Python/Python314/python.exe"
export PYTHONDONTWRITEBYTECODE=1
```

---

### Task 1: 共享期初形态纯判别函数

**Files:**
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\读取账表.py`，在 `记录发生额` 后增加函数。
- Create: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\tests\验证期初形态.py`

**Interfaces:**
- Consumes: 现有 `行`、`记录发生额` 样本、`行会计期间`、`_金额文本`。
- Produces: `判别期初形态(rows, samples, 发生额, period='', precision=2) -> list[tuple]`。
- 返回元组固定为 `(公司, 有效期间, 期初形态, 组内行数, 累计成立数, 本期成立数, 未核实行数, 原表证据)`。

- [ ] **Step 1: 写失败测试及最小合成数据构造器**

在测试文件写入以下构造器。金额直接用项目内部的整数缩放值，避免测试依赖 Excel 浮点显示。

```python
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

import 读取账表 as reader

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
```

- [ ] **Step 2: 运行 RED**

```bash
"$PY" -X utf8 tests/验证期初形态.py
```

预期：测试失败，明确提示 `尚未提供共享期初形态判别函数`。若出现语法错误或其他导入错误，先修测试本身，不计为 RED。

- [ ] **Step 3: 写最小实现**

在 `记录发生额` 后增加以下函数。实现只读内存数据，不读文件、不写文件、不选列。

```python
def 判别期初形态(rows, samples, 发生额, period='', precision=2):
    grouped = defaultdict(list)
    for row in rows:
        effective = 行会计期间(row) or period or '未注明'
        grouped[(row.编码[0], effective)].append(row)
    by_id = {id(item['行']): item for item in samples}
    results = []
    for (company, effective), members in grouped.items():
        paired = [(row, by_id.get(id(row))) for row in members]
        if 发生额:
            valid = [item for row, item in paired
                     if item is not None and {'本期', '累计'} <= item['组'].keys()]
        else:
            valid = []
        valid_ids = {id(item) for item in valid}
        unverified_rows = [row for row, item in paired
                           if item is None or id(item) not in valid_ids]
        total = len(members)
        unverified = total - len(valid)
        ok_annual = sum(
            item['期初'] + item['组']['累计'][0] - item['组']['累计'][1] == item['期末']
            for item in valid)
        ok_current = sum(
            item['期初'] + item['组']['本期'][0] - item['组']['本期'][1] == item['期末']
            for item in valid)

        if not 发生额:
            shape = '证据不足：缺少本期和本年累计两组发生额'
        elif not valid:
            shape = '证据不足：无可核实行'
        elif unverified:
            shape = '证据不足：存在未核实行'
        elif ok_annual == len(valid):
            shape = ('年初表（两式均成立，优先按年初表处理）'
                     if ok_current == len(valid) else '年初表（累计式成立）')
        elif ok_current == len(valid):
            shape = '截止月当月表（仅本期式成立，不能直接当年初）'
        else:
            shape = '异常：两式均不成立'

        def show_row(row):
            return str(row.位置)

        def show_sample(item):
            opening = _金额文本(item['期初'], precision)
            closing = _金额文本(item['期末'], precision)
            return f'{item["位置"]}（期初{opening}，期末{closing}）'

        if unverified_rows:
            evidence_items = [show_row(row) for row in unverified_rows]
        elif shape == '异常：两式均不成立':
            failed = [item for item in valid
                      if item['期初'] + item['组']['累计'][0] - item['组']['累计'][1] != item['期末']
                      or item['期初'] + item['组']['本期'][0] - item['组']['本期'][1] != item['期末']]
            evidence_items = [show_sample(item) for item in failed]
        else:
            evidence_items = [show_sample(item) for item in valid]
        evidence = '；'.join(evidence_items[:3])
        if len(evidence_items) > 3:
            evidence += f'；共{len(evidence_items)}条证据'
        results.append((company, effective, shape, total,
                        ok_annual, ok_current, unverified, evidence))
    return results
```

- [ ] **Step 4: 运行 GREEN**

```bash
"$PY" -X utf8 tests/验证期初形态.py
```

预期：本文件全部测试通过。逐组核对 `组内行数 = 已核实行 + 未核实行`，不得通过缩小分母让测试变绿。

- [ ] **Step 5: 运行受影响旧测试**

```bash
"$PY" -X utf8 tests/验证余额取数.py
"$PY" -X utf8 tests/验证验收三处.py
```

预期：既有 8 + 13 项测试通过，行为未变。

---

### Task 2: 两条读取入口保存样本并在主流程统一判别

**Files:**
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\读取账表.py`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\接入鼎信诺.py`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\清洗账表.py`
- Test: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\tests\验证期初形态.py`

**Interfaces:**
- `表` 末尾新增 `发生额样本: list = field(default_factory=list)`、`发生额分组: dict | None = None`、`期初核对: list = field(default_factory=list)`。
- 主流程调用 Task 1 的 `判别期初形态`，两条读取入口不各自复制判别逻辑。

- [ ] **Step 1: 写正式入口失败测试**

在 `验证期初形态.py` 增加工作簿和方案构造器：

```python
import json
import subprocess
import tempfile
from openpyxl import Workbook, load_workbook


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
```

增加以下集成测试：

```python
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

    def test_通用和鼎信诺同口径(self):
        for mode in ('通用', '鼎信诺'):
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
```

- [ ] **Step 2: 运行 RED**

```bash
"$PY" -X utf8 tests/验证期初形态.py -k 入口
```

预期：纯函数测试保持通过；入口测试因预检没有期初形态输出而失败。跨年测试属于旧行为保护，可以通过。

- [ ] **Step 3: 保存样本**

`表` 数据类末尾增加：

```python
发生额样本: list = field(default_factory=list)
发生额分组: dict | None = None
期初核对: list = field(default_factory=list)
```

通用入口将记录条件改为：

```python
if kind == '余额表' and (发生额 or 期间跨年(period or period_hint)):
    记录发生额(发生额样本, row, row.编码[3], amounts, values, 发生额, pos, precision)
```

鼎信诺入口将记录条件改为：

```python
if not is_journal and (发生额 or 期间跨年(period or period_hint)):
    记录发生额(发生额样本, row, code, row.金额, [cell.value for cell in cells], 发生额, pos, precision)
```

通用入口在现有跨年校验前形成 `kept` 和 `kept_samples`，现有校验继续使用同一批样本；构造 `result` 后保存：

```python
result.发生额样本 = kept_samples
result.发生额分组 = 发生额
```

鼎信诺构造 `book` 后保存：

```python
book.发生额样本 = 发生额样本
book.发生额分组 = 发生额
```

- [ ] **Step 4: 主流程统一判别**

在 `清洗账表.py` 从 `读取账表` 的导入列表加入 `判别期初形态`。在主表、附表已经分离，且公司、期间参数已经处理完毕后，即 `归类无类型辅助(books)` 前插入：

```python
for book in books:
    if book.类别 != '余额表':
        continue
    book.期初核对 = 判别期初形态(
        book.行, book.发生额样本, book.发生额分组, book.期间, args.金额小数位)
    for company, effective, shape, total, annual, current, missing, evidence in book.期初核对:
        if shape in ('异常：两式均不成立', '证据不足：存在未核实行'):
            book.警示.append((
                evidence, '期初形态核对',
                f'{company}/{effective}：{shape}；组内{total}行，累计式{annual}行，'
                f'本期式{current}行，未核实{missing}行；原金额保留'))
```

预检分支逐组打印：

```python
for company, effective, shape, total, annual, current, missing, evidence in book.期初核对:
    print(f'  期初形态：{company}/{effective} {shape}；组内{total}行，'
          f'累计式{annual}行，本期式{current}行，未核实{missing}行')
```

不得新增第二个跨年停止门禁。现有 `核对跨年发生额` 已覆盖两式均不成立的情况。

- [ ] **Step 5: 运行 GREEN 和受影响测试**

```bash
"$PY" -X utf8 tests/验证期初形态.py
"$PY" -X utf8 tests/验证余额取数.py
"$PY" -X utf8 tests/验证验收三处.py
"$PY" -X utf8 tests/验证多户.py
```

预期：新增测试和既有测试全部通过，缺两组旧方案只新增证据不足信息。

---

### Task 3: 现有核对页、预检与回读

**Files:**
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\清洗账表.py`
- Test: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\tests\验证期初形态.py`

**Interfaces:**
- `读表结果` 保留原七列，追加 `公司/期间`、`期初形态`、`判别依据`。
- 每条期初核对结果对应一条明细行；原读取概览行保留。

- [ ] **Step 1: 写核对工作簿回读失败测试**

```python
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
```

- [ ] **Step 2: 运行 RED**

```bash
"$PY" -X utf8 tests/验证期初形态.py -k 核对页
```

预期：正式程序可以生成文件，但 `读表结果` 没有新增三列，测试失败。

- [ ] **Step 3: 写最小实现**

在 `写结果` 中，将原概览行扩展为十列，并追加期初核对明细：

```python
overview = [
    (b.类别, b.文件, b.页, b.表头, b.期间 or '未识别',
     b.源行数 if b.源行数 is not None else len(b.行),
     len(results[b.类别]) if b.类别 in results else None, None, None, None)
    for b in sources
]
for b in sources:
    for company, effective, shape, total, annual, current, missing, evidence in b.期初核对:
        overview.append((
            b.类别, b.文件, b.页, b.表头, b.期间 or '未识别', None, None,
            f'{company}/{effective}', shape,
            f'累计式{annual}/{total}；本期式{current}/{total}；未核实{missing}；{evidence}'))
```

将 `读表结果` 的表头和列宽改为：

```python
('读表结果',
 ['表种类', '源文件', '工作表', '识别的表头末行', '会计期间', '源表明细行数', '输出明细行数',
  '公司/期间', '期初形态', '判别依据'],
 overview, (), [14, 36, 24, 19, 22, 17, 17, 28, 48, 80])
```

回读 `读表结果` 时，筛选第七索引（即 `公司/期间`）非空的明细，逐条与 `b.期初核对` 形成的预期数量、公司/期间、形态和依据比较；不一致则停止交付。不得只检查文件能打开。

- [ ] **Step 4: 运行 GREEN 和回读相关旧测试**

```bash
"$PY" -X utf8 tests/验证期初形态.py
"$PY" -X utf8 tests/验证复核.py
"$PY" -X utf8 tests/验证多户.py
"$PY" -X utf8 tests/验证余额辅助保真.py
```

预期：新增回读通过，旧核对表结构及结果表回读保持通过。

---

### Task 4: 父子、辅助核算差异证据

**Files:**
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\读取账表.py`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\接入鼎信诺.py`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\scripts\清洗账表.py`
- Test: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\tests\验证期初形态.py`

**Interfaces:**
- 新增 `净额毛额差额说明(原金额, 核对金额, precision) -> str`。
- `核对上级(book, controls, precision=2)`；`识别分户余额(book, precision=2)`。默认参数保持旧调用兼容，正式入口传入本批精度。

- [ ] **Step 1: 写失败测试**

```python
from types import SimpleNamespace
from 接入鼎信诺 import 核对上级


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
```

- [ ] **Step 2: 运行 RED**

```bash
"$PY" -X utf8 tests/验证期初形态.py -k 差额
```

预期：缺少 `净额毛额差额说明`，且旧父子警示不含完整口径和差额，测试失败。借贷反向不误报可以作为保护测试先通过。

- [ ] **Step 3: 写最小实现**

在 `读取账表.py` 增加：

```python
def 净额毛额差额说明(原金额, 核对金额, precision):
    difference = tuple(a - b for a, b in zip(原金额, 核对金额, strict=True))
    return ('期初/期末按借减贷净额、借贷发生额按毛额；'
            f'原行减核对合计差额：{金额文字(difference, precision)}')
```

两个使用模块分别导入该函数。

`核对上级` 改为接收 `precision=2`，差异分支保留原行为，仅将警示原因改为：

```python
children = by_parent.get(key, ())
expected = 汇总(children, 4)
detail = 净额毛额差额说明(parent.金额, expected, precision)
locations = '、'.join(str(child.位置) for child in children[:3])
book.警示.append((parent.位置, '上级金额与下级汇总不同',
                 f'{detail}；两层金额分别留存；直接子级位置：{locations}'))
```

保留原“没有可核实下级”和“级次冲突”分支，不改 `直接下级`。

`识别分户余额` 同样接收 `precision=2`，在辅助明细与汇总行差异的警示或错误中加入：

```python
detail = 净额毛额差额说明(subtotals[key].金额, 向量合计((r.金额 for r in rows), 4), precision)
if not controls:
    raise 输入错误(f'{subtotals[key].位置} 的辅助金额与公司科目行不符，无法确认是否为汇总行；{detail}')
book.警示.append((subtotals[key].位置, '辅助金额未覆盖科目',
                 f'科目和原辅助明细分别保留；{detail}'))
```

正式调用分别改为 `核对上级(book, controls, args.金额小数位)`、`识别分户余额(book, args.金额小数位)`；`整理余额` 内调用 `核对上级(balance, controls, precision)`。不改任何停止或放行条件。

- [ ] **Step 4: 运行 GREEN 和辅助相关旧测试**

```bash
"$PY" -X utf8 tests/验证期初形态.py
"$PY" -X utf8 tests/验证余额辅助保真.py
"$PY" -X utf8 tests/验证复核.py
"$PY" -X utf8 tests/验证多户.py
```

预期：新增差额证据通过，所有既有辅助核对和分户测试通过。

---

### Task 5: 文档原文与全量验证

**Files:**
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\SKILL.md`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\references\运行参数.md`
- Modify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\readme.md`
- Verify: `C:\Users\27651\.workbuddy\skills\ledger-cleaner\CONTEXT.md` 已由 Kimi 更新，Cursor 不改。

- [ ] **Step 1: 在 `SKILL.md` 的“取值与金额”中加入以下规则**

```markdown
- 原表同时提供本期和本年累计发生额时，版式方案要写明两组列。脚本先核「期初净额 + 本年累计借方 − 累计贷方 = 期末净额」，再核本期式。累计式成立即按年初表留痕；两式同时成立也优先按年初表，但不能据此宣称已证明本期是整段期间。只有本期式成立时，期初是截止月月初，不能直接当年初，默认不倒算也不改原金额。缺两组或存在未核实行时写明证据不足，不猜列、不补数。
- 单年两式均不成立时保留原金额并加入待核；跨年仍由现有发生额校验停止，不能因期初形态判别而放宽已选组差异或同净额不同毛额的拦截。预检和正式出表使用同一判别结果，期初形态及两式证据写入现有核对表。
- 父子科目和辅助核算核对时，期初、期末按借减贷的净额，累计借贷分别按毛额。下级一借一贷、净额相符不是错账；真实差异保留双方原金额、四项差额和原表位置，不改数凑平。
- 全表只有一种编码长度且都是末级时，不得按编码前几位推断上级。合计行不得并入相邻或最后一个科目；重复表头沿用已验证流程。「冻结-」前缀、零净额但借贷很大的过渡科目、同码重复行都要先核实，不能自动删除、改名或仅凭首行汇总、后续明细归类。判成辅助明细还需同公司、同期间、同科目、行类型及金额合计证据。
```

- [ ] **Step 2: 在 `references/运行参数.md` 的“输出约定”中补充**

```markdown
原表同时提供本期和本年累计两组发生额时，应在「发生额」写全两组借贷列，「列」只放实际出表采用的一组。未写全两组时，脚本不猜列，期初形态标为证据不足，旧方案仍按原有规则清洗。两式均不成立的单年账表保留原金额并留痕；跨年继续执行现有发生额和期间门禁。核对工作簿的「读表结果」逐公司、逐期间记录期初形态、累计式与本期式成立数、未核实行数及原表位置。
```

- [ ] **Step 3: 在 `readme.md` 的“最后回读核对金额”中补充**

```markdown
余额表明确提供本期和本年累计两组发生额时，核对表还会说明期初属于年初还是截止月月初。两式同时成立优先按年初处理，只有本期式成立时会标明不能直接当年初；缺两组或证据不足不会猜列。单年异常保留原金额，跨年仍按原有规则停止。父子及辅助核对中，期初和期末看净额，累计借贷看毛额，借贷相抵不会误报为差异。
```

同时通读三份文档，删除或改写与上述行为冲突的旧句子，不新写重复规则库。

- [ ] **Step 4: 运行新增测试和文档一致性检查**

```bash
"$PY" -X utf8 tests/验证期初形态.py
git diff --check
```

预期：新增测试全部通过，`git diff --check` 无输出。人工检查 `SKILL.md`、`运行参数.md`、`readme.md`、`CONTEXT.md` 使用同一组术语，没有“两式同时成立就证明整段期间”“单年异常一律停止”等错误表述。

- [ ] **Step 5: 运行全部现有及新增验证入口**

```bash
for test in \
  tests/验证余额取数.py \
  tests/验证余额辅助保真.py \
  tests/验证凭证续行.py \
  tests/验证复核.py \
  tests/验证多户.py \
  tests/验证模型确认列.py \
  tests/验证清洗.py \
  tests/验证科目级次.py \
  tests/验证验收三处.py \
  tests/验证期初形态.py \
  tests/验证账套早查.py
do
  "$PY" -X utf8 "$test" || exit $?
done
```

预期：所有命令退出码均为 0。基线为 109 项 unittest 加账套早查专项，最终数量等于基线加本轮新增测试数。不得省略账套早查专项。

- [ ] **Step 6: 最终现场检查并交回 Kimi**

```bash
git diff --check
git status --short --untracked-files=all
git diff --stat
```

Cursor 最终回复必须包含：

1. 实际工作区路径；
2. 每项 RED 的失败摘要及 GREEN/VERIFY 的退出码、测试数量；
3. 全部变更文件；
4. 全量验证结果；
5. 未解决问题和需要 Kimi 重点复核的边界；
6. 确认未提交、未推送、未修改默认结果表结构、未修改 `ledger-cleanse`。

Kimi 收到结果后独立运行测试并审查实现，不能直接以 Cursor 的自报结果代替第五阶段复核。
