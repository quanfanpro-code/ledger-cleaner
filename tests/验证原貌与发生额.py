"""原始借贷方向与辅助身份在分户、核对后仍应可以还原。"""
from pathlib import Path
import json
import sys
import unittest
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 读取账表 import 行, 表
import 账表说明
import 原件分户
import 清洗账表 as 清
import 读取账表 as 读


def 示例(kind, rows):
    book=表(kind,'原件','页',1,{},rows,[],'2025-01~2025-11',[],'确认')
    book.已选发生额='年度累计'
    return book


def 明细(code, amounts, **dims):
    r=行('原件',('甲','','',code),{},amounts,维度项={k:('',v) for k,v in dims.items()})
    r.行类型='辅助明细' if dims else '科目汇总'
    r.期间='2025-11'
    r.年份='2025'
    return r


class 核对测试(unittest.TestCase):
    def test_年度目录只对临时占用短暂重试(self):
        from unittest.mock import Mock,patch
        for code,success,calls in [(5,True,2),(32,True,2),(5,False,4),(3,False,1)]:
            error=OSError('模拟发布异常')
            error.winerror=code
            stage=Mock(parent=None)
            stage.parent.__truediv__=Mock(return_value=Mock())
            target=stage.parent/'年'
            target.exists.return_value=False
            stage.rename.side_effect=[error,None] if success else error
            with self.subTest(code=code,恢复=success),patch.object(清,'sleep',create=True) as wait:
                if success:
                    self.assertEqual(清.发布年度目录(stage,'年'),target)
                else:
                    with self.assertRaises(OSError):
                        清.发布年度目录(stage,'年')
                self.assertEqual(stage.rename.call_count,calls)
                self.assertEqual(wait.call_count,calls-1)

    def test_同净额不同方向和红字(self):
        self.assertEqual(读.按方向分列('借',-13),(-13,0))
        side,net=读.余额方向('贷',(-13,0,0,-13),'样例')
        self.assertEqual(读.按方向分列(side,net[0]),(0,-13))
        self.assertEqual(读.按方向分列('贷',-13),(0,13))
        self.assertEqual(读.按方向分列('平',0),(0,0))

    def test_空白占位和真名分别保留(self):
        r=明细('X',(10,0))
        r.维度原文='【甲】【客户：~】【部门：】【地区：北】'
        原件分户.读辅助(r,{'辅助格式':'原名分组','占位':'~'})
        r.位置类别={'项目':'未标注辅助1'}
        self.assertEqual(账表说明.原貌(r),dict(对应={'未标注辅助1':'项目'},占位={'客户':('','~')},空列=['部门']))
        r=明细('A',(2,0))
        r.维度原文='【供应商：~】'
        原件分户.读辅助(r,{'辅助格式':'原名分组'})
        self.assertEqual(账表说明.原貌(r),{})
        self.assertEqual(读.拆维度('【客户：~】','原表',占位=None)['客户'],('','~'))

    def test_币种只共用同一户同一账簿唯一证据(self):
        b=示例('余额表',[明细('X',(10,0,0,10))])
        j=示例('序时账',[明细('X',(10,0))])
        self.assertEqual(账表说明.本批币种([b,j]),{})
        j.行[0].币种='欧元'
        self.assertEqual(账表说明.本批币种([b,j]),{'甲':'欧元'})
        j.账簿名称='账一'
        b.账簿名称='账二'
        self.assertEqual(账表说明.本批币种([b,j]),{})
        b.账簿名称='账一'
        b.行[0].币种='日元'
        self.assertEqual(账表说明.本批币种([b,j]),{})

    def test_原貌核验绑定实际行号和科目(self):
        from openpyxl import Workbook
        wb=Workbook()
        kind='序时账'
        sheet=wb.active
        sheet.title=kind
        cols=账表说明.固定角色[kind]
        sheet.append(cols)
        sheet.append(['','','','','X'])
        r=明细('X',(1,0))
        r.维度项={'客户':('','')}
        data=账表说明.生成(示例(kind,[r]),[r],cols,'甲','01',{'2025'},2,[],[])
        账表说明.追加原貌(data,{2:r})
        note=wb.create_sheet('账表说明')
        note.sheet_state='hidden'
        note.append(账表说明.表头)
        for item in data:note.append(item)
        账表说明.核验(wb,kind,cols)
        from types import SimpleNamespace
        from unittest.mock import MagicMock
        fast=MagicMock()
        fast.sheetnames=wb.sheetnames
        fast.__getitem__.side_effect=lambda k:SimpleNamespace(values=wb[k].values,sheet_state=wb[k].sheet_state)
        账表说明.核验(fast,kind,cols)
        for slot,bad in [(2,'3'),(3,'Y'),(4,'{"对应":[]}'),(4,'{"占位":{"客户":"~"}}'),(4,'{"空列":[""]}')]:
            cell=note.cell(note.max_row,slot)
            value=cell.value
            cell.value=bad
            with self.subTest(bad=bad),self.assertRaises(读.输入错误):
                账表说明.核验(wb,kind,cols)
            cell.value=value
        wb.close()

    def test_跨表核对含单方对象和跨期(self):
        b=示例('余额表',[明细('X',(0,300,100,200)),明细('X',(0,300,100,200),客户='甲')])
        j=示例('序时账',[明细('X',(280,90),客户='乙'),明细('X',(10,0),客户='甲'),明细('Y',(5,5)),明细('X',(90,0),客户='甲')])
        j.期间='2025-01~2025-12'
        j.行[-1].期间='2025-12'
        rows=list(清.核对发生额([b,j]))
        self.assertEqual(rows[0][:8],('甲','X','','',300,290,100,90))
        self.assertEqual({r[3] for r in rows if r[2]}, {'甲','乙'})
        self.assertIn('仅序时账',rows[-1][-1])
        j.期间='2025-02~2025-12'
        self.assertIn('覆盖',list(清.核对发生额([b,j]))[0][-1])

    def test_序时账没有范围只能按已给分录试算(self):
        b=示例('余额表',[明细('X',(0,11,0,11))])
        j=示例('序时账',[明细('X',(11,0)),明细('X',(1,2))])
        j.期间=''
        j.行[0].期间取自日期=True
        j.行[1].期间='2025-12'
        rows=list(清.核对发生额([b,j]))
        self.assertEqual(rows[0][4:8],(11,11,0,0))
        self.assertIn('试算',rows[0][-1])
        self.assertIn('完整性',rows[0][-1])
        j.行[0].期间='2025-12'
        self.assertIn('无分录',next(清.核对发生额([b,j]))[-1])

    def test_分列辅助类型缺失仍保留原占位(self):
        for tag,record in [('',True),('客户',True),('',False)]:
            for pair in [('~','甲'),('003','~'),('','甲')]:
                with self.subTest(tag=tag,record=record,pair=pair):
                    r=明细('A',(0,2,0,2))
                    r.原列={'辅助记录':pair}
                    if record:
                        r.辅助记录=(tag,*pair)
                    原件分户.读辅助(r,{'占位':'~'})
                    label=tag or '未标明维度'
                    seen=tuple('' if v=='~' else v for v in pair)
                    mark=tuple('~' if v=='~' else '' for v in pair)
                    self.assertEqual(清.原始维度(r),{label:[seen]})
                    self.assertEqual(账表说明.原貌(r),{'占位':{label:mark}} if any(mark) else {})
                    self.assertTrue(all(not m or not v for m,v in zip(mark,seen)))

    def test_未知维度同码不能核为一致(self):
        a=明细('A',(0,100,0,100))
        a.辅助记录=('','003','甲客户')
        b=明细('A',(100,0))
        b.原列={'辅助记录':('003','乙项目')}
        self.assertEqual(list(清.对象发生额([a],[b],清.原始维度,(100,0))),
                        [('未标明维度','',None,None,'维度或分项归属未确定')])
        a.位置类别={'客户':'未标明维度'}
        b.原列={'客户':('003','甲客户')}
        self.assertEqual(list(清.对象发生额([a],[b],清.原始维度,(100,0))),
                        [('客户','003',[100,0],[100,0],'')])

    def test_分列占位只记被替换的值(self):
        r=明细('A',(2,0))
        r.原列={'客户':('~','甲'),'部门':('','')}
        原件分户.读辅助(r,{'占位':'~'})
        self.assertEqual(账表说明.原貌(r),dict(占位={'客户':('~','')},空列=['部门']))
        self.assertEqual(r.原列['客户'],('','甲'))

    def test_余额挂账无发生且期后调整不干扰(self):
        b=示例('余额表',[明细('X',(18,11,0,29)),明细('X',(18,0,0,18),客户='甲'),明细('X',(0,11,0,11),客户='乙')])
        j=示例('序时账',[明细('X',(11,0),客户='乙'),明细('X',(5,3),客户='甲')])
        j.期间='2025-01~2025-13'
        j.行[-1].期间='2025-13'
        rows=list(清.核对发生额([b,j]))
        self.assertEqual(rows[0][-1],'一致')
        self.assertIn('无发生',next(r[-1] for r in rows if r[3]=='甲'))
        b.期间='2025-01~2025-13'
        j.期间='2025-01~2025-12'
        self.assertNotEqual(next(清.核对发生额([b,j]))[-1],'一致')

    def test_专用格式多对象依原始分项金额核对(self):
        b=示例('余额表',[明细('X',(0,50,0,50)),明细('X',(0,20,0,20),客户='甲'),明细('X',(0,30,0,30),客户='乙')])
        j=示例('序时账',[明细('X',(50,0))])
        j.行[0].配套维度=(('客户','','甲'),('客户','','乙'))
        j.行[0].配套证据=(('客户','','甲',(20,0)),('客户','','乙',(30,0)))
        rows=list(清.核对发生额([b,j]))
        self.assertEqual([r[-1] for r in rows],['一致']*3)
        j.行[0].配套证据=()
        self.assertIn('未确定',list(清.核对发生额([b,j]))[-1][-1])

    def test_平行组不重计且空值不强配(self):
        b=示例('余额表',[明细('X',(0,50,0,50)),明细('X',(0,50,0,50),部门='甲'),明细('X',(0,50,0,50),客户='丙')])
        for row in b.行[1:]:row.维度组=next(iter(row.维度项))
        j=示例('序时账',[明细('X',(40,0),部门='甲',客户='丙'),明细('X',(10,0),部门='甲')])
        rows=list(清.核对发生额([b,j]))
        self.assertEqual(rows[0][4:6],(50,50))
        self.assertEqual(next(r[-1] for r in rows if r[2]=='部门'),'一致')
        self.assertIn('部分',next(r[-1] for r in rows if r[2]=='客户'))


if __name__=='__main__':unittest.main()
