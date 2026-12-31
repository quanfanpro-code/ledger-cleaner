"""通过公开入口和最小原行验证新增的确认规则。"""
from pathlib import Path
import sys
import unittest
from datetime import date
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 读取账表 import 输入错误, 行, 位置, 表
from 批量判断 import 候选列
from 清洗账表 import 原始维度, 载入版式
import 原件分户 as 分
import subprocess
import tempfile
from openpyxl import Workbook,load_workbook
from 验证批量判断 import 入口


class 分户验证(unittest.TestCase):
    def test_三份原件分户复用及归档(self):
        root=Path(tempfile.mkdtemp(prefix='原件分户-'))
        def write(name,rows):
            wb=Workbook()
            for row in rows:
                wb.active.append(row)
            wb.save(root/name)
            return str(root/name)
        j=write('分录.xlsx',[['2024年'],['月','日','公司','凭证号','科目编码','科目名称','借方','贷方','辅助'],
            ['02','29','甲','记1','2202','应付账款',10,0,'【供应商：~】【客户：乙】'],
            ['02','29','甲','记2','2202','应付账款',10,0,'【供应商：丙】']])
        head=[['001甲,01A乙'],['科目编码','科目名称','公司','期初','借方','贷方','期末','辅助']]
        a=['2202','应付账款','甲',0,50,0,50]
        b=['2202','应付账款','乙',0,60,0,60]
        c=['账簿累计',None,'甲',0,50,0,50]
        p=write('科目.xlsx',head+[a,c,b])
        d=write('辅助.xlsx',head+[[r'2202\应付账款科目合计',None,'甲',0,50,0,50],
                           [*a,'【供应商：~】【客户：乙】'],c,b])
        cmd=[sys.executable,'-B','-X','utf8',str(入口)]
        def run(*args):
            res=subprocess.run([*cmd,*args],capture_output=True,encoding='utf8')
            self.assertEqual(res.returncode,0,res.stdout+res.stderr)
        fields='|Sheet|2|科目编码=A 科目名称=B 公司=C 期初=D 借方=E 贷方=F 期末=G 账簿累计=账簿累计 按账簿=是 账簿清单=A1 编号格式=字母数字 会计期间=2024-01~2024-02 '
        run('--输入',j,p,d,'--生成版式',root/'版式.json','--确认',
            '序时账|Sheet|2|月=A 日=B 年份格=A1 月作期间=是 公司=C 凭证号=D 科目编码=E 科目名称=F 借方=G 贷方=H 维度组合=I 辅助格式=原名分组 占位=~ 按账簿=是',
            '余额表'+fields+'无辅助=是','科目辅助余额表'+fields+'维度组合=H 辅助格式=原名分组 占位=~ 单行科目=是')
        run('--输入',j,p,d,'--版式方案',root/'版式.json','--输出目录',root/'成品','--判断目录',root/'判断')
        run('--输入',d,j,p,'--复用方案',root/'判断'/'已验证方案.json','--预检','--判断目录',root/'复跑')
        run('--按主体归档',next((root/'成品').iterdir()),'--输出目录',root/'归档')
        wb=load_workbook(root/'归档'/'001_甲'/'2024年_001_甲_序时账.xlsx',read_only=True)
        try:
            data=list(wb['序时账'].values)
            self.assertEqual(data[1][12],'02')
            self.assertEqual(data[1][9],None)
            self.assertEqual(data[2][9],'丙')
            self.assertEqual(data[1][data[0].index('客户名称')],'乙')
        finally:
            wb.close()
        self.assertTrue((root/'归档'/'01A_乙'/'2024年_01A_乙_科目余额表.xlsx').exists())

    def test_日期(self):
        self.assertEqual(分.年月日('2024年','02',29,'位置'),date(2024,2,29))
        for day in (0,29,2.5):
            with self.assertRaises(输入错误):
                分.年月日(2025,2,day,'位置')

    def test_无标签和嵌套(self):
        row = 行('位置',(),{},())
        row.维度原文='【甲】【项目：银行【编号：1】存款】【供应商：~】【客户：甲~】'
        分.读辅助(row,{'辅助格式':'原名分组','占位':'~'})
        self.assertEqual(候选列(row).get('项目'),('','银行【编号：1】存款'))
        self.assertEqual(候选列(row)['客户'],('','甲~'))
        self.assertFalse(any(候选列(row).get('供应商',())))
        self.assertNotIn('未标注辅助1',候选列(row))
        self.assertEqual(原始维度(row)['未标注辅助1'],[('','甲')])
        row.维度原文='【部门：甲】【部门：乙】'
        with self.assertRaises(输入错误):
            分.读辅助(row,{'辅助格式':'原名分组'})

    def test_只展示原位(self):
        row=行('位置',(),{},(),维度原文='【供应商：~】'+''.join(f'【第{i}项】' for i in range(2,12)))
        分.读辅助(row,{'辅助格式':'原名分组','占位':'~'})
        self.assertNotIn('供应商',候选列(row))
        self.assertEqual([k for k in 原始维度(row) if k.startswith('未标注')],[f'未标注辅助{i}' for i in range(2,12)])

    def test_配套末级(self):
        from 接入专用格式 import 标记上级
        rows=[行(位置('主表','页',i),('甲','','',code),{4:code},(1,2,3,0),科目级次=i)
              for i,code in enumerate(['1002','100201'],1)]
        primary=表('余额表','主表','页',1,{},rows,[],'2024-01~2024-12',[],'确认')
        child=行(位置('明细','页',1),('甲','','','100201'),{4:'100201'},(1,2,3,0),维度原文='【项目：甲】')
        detail=表('余额表','明细','页',1,{},[child],[],primary.期间,[],'确认')
        分.配套归并(primary,detail)
        标记上级(detail.行)
        self.assertEqual([r.编码[3] for r in detail.行 if r.末级 and r.行类型=='科目汇总'],['100201'])
        detail.分户控制=[(child.位置,'甲','','',(1,2,3,0))]
        分.核控制(detail)

    def test_尾组缺括号(self):
        row=行('位置',(),{},(),维度原文='【部门：甲】【项目：存款【编号：ABC】')
        with self.assertRaises(输入错误):
            分.读辅助(row,{'辅助格式':'原名分组'})
        分.读辅助(row,{'辅助格式':'原名分组','尾组内标记':'编号'})
        self.assertEqual(候选列(row)['项目'],('','存款【编号：ABC'))
        self.assertEqual(候选列(row)['部门'],('','甲'))
        row.维度原文='【项目：存款【编号：ABC：客户：乙】'
        with self.assertRaises(输入错误):
            分.读辅助(row,{'辅助格式':'原名分组','尾组内标记':'编号'})
        row.维度原文='【项目：存款【编号：ABC】【客户：乙】'
        with self.assertRaises(输入错误):
            分.读辅助(row,{'辅助格式':'原名分组','尾组内标记':'编号'})

    def test_尾组双左(self):
        r=行('位置',(),{},(),维度原文='【项目：【【部门一】合同名称】')
        分.读辅助(r,{'辅助格式':'原名分组','尾组双左':'保留'})
        self.assertEqual(候选列(r)['项目'],('','【【部门一】合同名称'))
        for s in ['【】】','【项目：【【部门一】合同名称】【客户：乙】']:
            with self.assertRaises(输入错误):
                list(分.括号分组(s,'位置',True,None,True))

    def test_独立列(self):
        row=行('位置',(),{},(),原列={'供应商':('002','~'),'客户':('~','甲')})
        分.读辅助(row,{'占位':'~'})
        self.assertEqual(候选列(row),{'供应商':('002',''),'客户':('','甲')})

    def test_账簿映射(self):
        self.assertEqual(分.清单('001甲,02A乙','字母数字','位置'),{'甲':'001','乙':'02A'})
        for bad in ('001甲,002甲','001甲,001乙','无编号'):
            with self.assertRaises(输入错误):
                分.清单(bad,'字母数字','位置')

    def test_控制(self):
        pos=位置('原表','页',2)
        row=行(pos,('甲','','','1001'),{4:'现金'},(0,300,300,0),行类型='科目汇总')
        book=表('余额表','原表','页',1,{},[row],[],'',[],'确认')
        book.分户控制=[(pos,'甲','','',row.金额)]
        分.核控制(book)
        for key,amount in [('乙',row.金额),('甲',(1,300,300,0))]:
            book.分户控制=[(pos,key,'','',amount)]
            with self.assertRaises(输入错误):
                分.核控制(book)
