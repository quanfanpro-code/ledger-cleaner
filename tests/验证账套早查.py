"""验证公司早查：两份文件各自明确标注不同公司要早停，同公司或识别不清不拦。"""
from pathlib import Path
from tempfile import mkdtemp
import os
import subprocess
import sys

from openpyxl import Workbook


树 = Path(__file__).resolve().parents[1]
工作 = Path(mkdtemp(prefix="账套早查验证-"))
标记 = "各自明确标注的公司不同"


def 命令(*args):
    return subprocess.run(
        [sys.executable,"-X","utf8",str(树/"scripts"/"清洗账表.py"),*map(str,args)],
        cwd=树,env=dict(os.environ,PYTHONDONTWRITEBYTECODE="1"),
        capture_output=True,encoding="utf-8",
    )


def 写表(文件,页,行):
    book = Workbook()
    sheet = book.active
    sheet.title = 页
    for row in 行:
        sheet.append(row)
    book.save(文件)


def 旧流程(result):
    """早查不拦时，脚本照旧走到读表后的表头报错。"""
    assert result.returncode != 0 and 标记 not in result.stderr,result.stderr


甲 = 工作/"甲批序时账.xlsx"
写表(甲,"另一页",[
    ("文本说明",None,None,None),
    ("自定义行号","交易票样",None,"（单据头）账簿#名称"),
    ("v101","附录甲",None,"古渡实验有限公司"),
    ("v102","附录乙",None,"古渡实验有限公司"),
])
乙 = 工作/"乙批余额表.xlsx"
写表(乙,"未知汇总",[
    (None,"编制单位：深港示例有限公司"),
    ("汇总标题","借贷摘记"),("甲","乙"),
])
bad = 命令("--输入",乙,甲,"--预检")
assert bad.returncode != 0 and all(p in bad.stderr for p in
    (乙.name,甲.name,"古渡实验有限公司","深港示例有限公司")),bad.stderr
assert 命令("--输入",甲,乙,"--查看结构","--样例行数",2).returncode == 0

同名 = 工作/"同名账户.xlsx"
写表(同名,"金额预览",[("编制单位：古渡实验有限公司",),("未知","其他")])
旧流程(命令("--输入",同名,甲,"--预检"))

混户 = 工作/"多户一览.xlsx"
写表(混户,"金额预览",[("公司名称",),("古渡实验有限公司",),("深港示例有限公司",)])
旧流程(命令("--输入",混户,乙,"--预检"))

只有编号 = 工作/"编号账簿.xlsx"
写表(只有编号,"金额预览",[("账簿名称",),("V101",),("V102",)])
旧流程(命令("--输入",只有编号,乙,"--预检"))

变体标题 = 工作/"变体标题.xlsx"
写表(变体标题,"金额预览",[("公司名称：古渡实验有限公司",),("未知","其他")])
旧流程(命令("--输入",变体标题,甲,"--预检"))

# 回归一：三份资料（含无公司标注的附表）不做早查，直接交旧流程。
附表 = 工作/"核算附件.xlsx"
写表(附表,"附件",[("未知标题",)])
旧流程(命令("--输入",甲,乙,附表,"--预检"))

# 回归二：账簿这类通用标签的值不是机构名时不作公司证据，冒号右侧也不猜值。
法定账簿 = 工作/"法律主体未明的账簿.xlsx"
写表(法定账簿,"普通标题",[("账簿：法定总账",),("未知标题",)])
旧流程(命令("--输入",甲,法定账簿,"--预检"))

右猜值 = 工作/"空冒号标题.xlsx"
写表(右猜值,"金额预览",[("编制单位：","法定总账"),("未知","其他")])
旧流程(命令("--输入",甲,右猜值,"--预检"))

print("账套早查验证通过",工作)
