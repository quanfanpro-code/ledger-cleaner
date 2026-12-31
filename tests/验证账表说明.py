"""用虚构账套验证两种原表的清洗成品和交接协议。"""
from datetime import date
from pathlib import Path
import sys
import unittest
from unittest.mock import patch
from contextlib import closing, redirect_stdout
from io import StringIO
from openpyxl import Workbook, load_workbook
import 验证批量判断

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import 读取账表 as 读
import 清洗账表 as 清
from 原表复核 import 唯一
from 验证业务选择 import 源, 表, 规则


class 主辅助(unittest.TestCase):
    def test_现金流和部门不能抢占余额项目(self):
        for label in ('主表项目','补充资料','现金流量表主表项目','现金流量项目','现金流量表补充资料','现金流附表项目','区域'):
            with self.subTest(label=label):
                rows = [源('长期待摊费用',label,i=i) for i in range(2,5)]
                item = 源('长期待摊费用','业务项目')
                item.金额 = (0,100,0,100)
                books = [表(rows),表([item],kind='余额表')]
                rules,_ = 规则(books)
                self.assertEqual(rules['甲','Z9'][0],'业务项目')
                self.assertEqual(清.辅助规则(books,rules)(rows[0]),('','',''))

    def test_双表共有部门和纯现金流(self):
        for labels,other,want in [('区域 业务项目','区域','业务项目'),
                                  ('部门 主表项目','主表项目','部门'),
                                  ('主表项目 补充资料','补充资料','补充资料'),
                                  ('主表项目','主表项目','主表项目')]:
            with self.subTest(labels=labels):
                journal = 表([源('自设科目',labels),源('自设科目',other,i=3)])
                balance = 表([源('自设科目','业务项目')],kind='余额表')
                self.assertEqual(规则([journal,balance] if '区域' in labels else [journal])[0]['甲','Z9'][0],want)


class 期间(unittest.TestCase):
    def test_调整期不借用凭证月份(self):
        for raw,expected in [('2026-13','2026-13'),('2026年第13期','2026-13'),('202613','2026-13'),
                             ('2026-AA','2026-AA'),('2026AA','2026-AA'),('年末调整','2026-年末调整')]:
            with self.subTest(raw=raw):
                r = 源('费用','')
                r.日期,r.期间,r.年份 = date(2026,12,31),raw,'2026'
                self.assertEqual(读.行会计期间(r),expected)
                with self.assertRaises(读.输入错误):
                    读.核实分录日期([r],'2026-01~2026-12')

    def test_标题和确认范围(self):
        for title in ('会计期间：2026-01~2026-AA','开始期间：2026年1期；截止期间：2026年AA期'):
            self.assertEqual(读.表头期间(title),'2026-01~2026-AA')
        self.assertEqual(读.表头期间('报告期间：2026年第13期'),'2026-13~2026-13')
        self.assertTrue(清.期间格式.fullmatch('2026-13~2026-AA'))


class 成品(unittest.TestCase):
    def setUp(self):
        self.case = 验证批量判断.批量判断()
        self.case.setUp()

    def 建表(self,kind,mode,fields,rows):
        wb = Workbook()
        ws = wb.active
        ws.title = '原表'
        ws.append(['账簿名称：示例总账'])
        ws.append(fields)
        for row in rows:
            ws.append(row)
        name = kind+'.xlsx'
        wb.save(self.case.目录/name)
        wb.close()
        columns = {k.removeprefix('本期'):chr(65+i) for i,k in enumerate(fields)}
        self.case.版式[name] = dict(工作表='原表',表头末行=2,读取=mode,类型=kind,列=columns,
                                    辅助维度=['辅助记录'] if '维度组合' in fields else [])

    def 导出(self):
        if getattr(self,'普通',False):
            with redirect_stdout(StringIO()),patch.object(sys,'argv',self.case.命令('--金额小数位','4')[4:]), \
                    patch.object(清,'xlsxwriter',None),patch.dict(sys.modules,{'python_calamine':None}):
                清.main()
            return
        p = self.case.执行('--金额小数位','4')
        self.assertEqual(p.returncode,0,p.stderr)

    def 双表(self,mode):
        common = ['公司编码','公司','科目编码','科目名称','维度组合']
        subject = ['002','示例公司','001.02','长期待摊费用']
        self.建表('序时账',mode,common+['借方','贷方','日期','凭证号','期间'],[
            [*subject,'业务项目:P1,装修;补充资料:A,摊销;主表项目:B,付款',6,0,'2026-12-31','01','2026-12'],
            [*subject,'补充资料:A,摊销',2,0,'2027-01-01','02','2026-13'],
            [*subject,'补充资料:A,摊销',2,0,'2027-01-02','03','2026-AA']])
        amount = ['期初','本期借方','本期贷方','期末','方向','期间']
        base = [*subject,None,0,10,0,10,'借','202613']
        detail = [*subject,'业务项目:P1,装修',0,6,0,6,'借','202613']
        if mode=='专用格式':
            self.建表('余额表',mode,common+amount+['级次'],[[*base,2],[*detail,None]])
        else:
            self.建表('余额表',mode,common+amount,[base,detail,[*subject,None,0,4,0,4,'借','202613']])
            self.case.版式['余额表.xlsx']['行规则']={'空维度控制':True}
        self.导出()

    def test_两入口两类成品(self):
        for mode in ('通用','专用格式'):
            for self.普通 in (False,True):
                with self.subTest(mode=mode,普通=self.普通):
                    self.核对双表(mode)

    def 核对双表(self,mode):
        self.case.setUp()
        self.双表(mode)
        for title,suffix in [('余额表','科目余额表'),('序时账','序时账')]:
            journal = title=='序时账'
            with closing(load_workbook(唯一(self.case.输出,suffix),read_only=True)) as wb:
                self.assertEqual(wb.active.title,title)
                self.assertIn('账表说明',wb.sheetnames)
                self.assertEqual(wb['账表说明'].sheet_state,'hidden')
                header,*data = wb['账表说明'].values
                self.assertEqual(header,('区块','键','值','备注'))
                meta = {k:str(v) if v is not None else '' for block,k,v,_ in data if block=='元信息'}
                self.assertRegex(meta.pop('生成批次'),r'^[0-9a-f]{32}$')
                self.assertEqual(meta,dict(协议版本='2',币种='账簿本币',来源工具='ledger-cleaner',表类型=suffix,公司名称='示例公司',
                    公司编码='002',账簿名称='示例总账',年度='2026',起始期间='202612' if journal else '202613',
                    截止期间='2026AA' if journal else '202613',发生额口径='序时账逐笔' if journal else '本期发生',
                    含调整期='是',调整期范围='202613,2026AA' if journal else '202613',
                    主辅判定='逐笔分录' if journal else '行标识',金额精度='4',主表工作表=title,
                    原始辅助余额表='' if journal else '原始辅助余额'))
                columns,*rows = wb[title].values
                roles = ('日期 凭证类型 凭证号 摘要 科目编码 科目名称 借方金额 贷方金额 主辅助编码 主辅助名称 一级编码 一级科目 期间'
                         if journal else '科目编码 科目名称 主辅助编码 主辅助名称 期初借 期初贷 本期借 本期贷 期末借 期末贷 科目级次').split()
                for label in (['业务项目','补充资料','主表项目'] if journal else ['业务项目']):
                    roles.extend(['维度编码:'+label,'维度名称:'+label])
                self.assertEqual([(k,v,int(n)) for block,k,v,n in data if block=='列角色'],
                                 [(k,v,n) for n,(k,v) in enumerate(zip(columns,roles,strict=True),1)])
                self.assertEqual([(k,v) for block,k,v,n in data if block=='科目主辅助' and n],[('001.02','业务项目')])
                if journal:
                    self.assertEqual(rows[0][13:],('P1','装修','A','摊销','B','付款'))
                    self.assertEqual(rows[1][8:10],(None,None))
                    self.assertEqual([r[12] for r in rows],['2026-12','2026-13','2026-AA'])
                else:
                    self.assertEqual(wb['原始辅助余额'].sheet_state,'hidden')
                    self.assertEqual(rows[1][2:4],('P1','装修'))
                    scopes=list(wb['行口径'].values)[1:]
                    if mode=='专用格式':
                        self.assertEqual([r[6] for r in rows],[10,6])
                        self.assertEqual(scopes[1][2],'部分')
                        self.assertEqual(scopes[1][7],'[0,40000,0,40000]')
                    else:
                        self.assertEqual(rows[2][2:4],(None,None))
                        self.assertEqual(rows[2][10:],(None,None,None))
                        self.assertEqual([r[6] for r in rows],[10,6,4])
                        self.assertEqual(scopes[1][2],'完整')

    def test_分户和无级次(self):
        self.建表('余额表','通用',['公司','科目编码','科目名称','期初','借方','贷方','期末','期间','维度组合'],[
            ['甲公司','002','自设科目',0,5,0,5,'年末调整','客户:A,甲'],
            ['乙公司','002','自设科目',0,4,0,4,'2025-10','部门:B,乙']])
        self.case.版式['余额表.xlsx']['行规则']={'全为明细':True}
        self.导出()
        for name,expected,adjust,period in [('甲公司','客户','是','年末调整'),('乙公司','部门','否',None)]:
            path = next(self.case.输出.rglob('*_'+name+'_科目余额表.xlsx'))
            with closing(load_workbook(path,read_only=True)) as wb:
                self.assertIn('账表说明',wb.sheetnames)
                info = {(b,k):v for b,k,v,_ in wb['账表说明'].values}
                for k,v in [('主辅判定','行标识'),('公司编码',None),('公司名称',name),('含调整期',adjust),('调整期范围',period)]:
                    self.assertEqual(info['元信息',k],v)
                self.assertEqual(info['科目主辅助','002'],expected)


    def test_双组和年度优先(self):
        for dual in (True,False):
            self.case.setUp()
            self.case.双组('本年累计')
            plan = self.case.版式['余额.xlsx']
            if dual:
                plan['发生额'] = {'本期':{'借方':'D','贷方':'E'},'累计':{'借方':'I','贷方':'G'}}
            self.导出()
            with closing(load_workbook(唯一(self.case.输出,'科目余额表'),read_only=True)) as wb:
                self.assertIn('账表说明',wb.sheetnames)
                meta = {(b,k):v for b,k,v,_ in wb['账表说明'].values}
                self.assertEqual(meta['元信息','发生额口径'],'双组口径' if dual else '年度累计')
                self.assertEqual(meta['列角色','累计发生额(借方)'],'累计借')
                self.assertIsNone(meta['元信息','公司编码'])
                self.assertIsNone(meta['元信息','原始辅助余额表'])
                self.assertEqual(meta['元信息','截止期间'],'202409')

    def test_标题调整期和账簿列(self):
        self.建表('余额表','通用',['公司','账簿名称','科目编码','科目名称','期初','借方','贷方','期末'],[
            ['甲公司','示例总账','002','自设科目',0,5,0,5]])
        self.case.版式['余额表.xlsx']['会计期间']='2026-01~2026-AA'
        self.导出()
        with closing(load_workbook(唯一(self.case.输出,'科目余额表'),read_only=True)) as wb:
            info = {(b,k):v for b,k,v,_ in wb['账表说明'].values}
            self.assertEqual(info['元信息','账簿名称'],'示例总账')
            self.assertEqual(info['元信息','调整期范围'],'2026AA')
            self.assertIsNone(info['元信息','发生额口径'])


    def test_旧版对比及说明篡改(self):
        from 原表复核 import 对照
        from 批量验收 import 对比版本
        self.双表('通用')
        old = self.case.目录/'旧版'
        old.mkdir()
        folder = 唯一(self.case.输出,'序时账').parent
        for path in folder.glob('*.xlsx'):
            with closing(load_workbook(path,read_only=True)) as src:
                dst = Workbook()
                for i,sheet in enumerate(src):
                    if sheet.title=='账表说明':
                        continue
                    target = dst.create_sheet() if i else dst.active
                    target.title = sheet.title
                    target.sheet_state = sheet.sheet_state
                    for row in sheet.values:
                        target.append(row)
                dst.save(old/path.name)
                dst.close()
        with self.subTest('无说明的旧版'):
            清.对比成果(old,folder,None)
            self.assertFalse(对比版本(old,folder)[1])
        path = 唯一(folder,'序时账')
        plan = self.case.写入('复核.json',{'序时账.xlsx':self.case.版式['序时账.xlsx']})
        对照(self.case.目录,plan,folder)
        with closing(load_workbook(path)) as wb:
            wb['账表说明'].sheet_state = 'visible'
            wb.save(path)
            for check in (lambda:对照(self.case.目录,plan,folder),lambda:对比版本(old,folder)):
                with self.subTest('可见的说明'),self.assertRaisesRegex(ValueError,'账表说明'):
                    check()
            wb['账表说明'].sheet_state = 'hidden'
            wb['账表说明']['C14'] = '按主辅助是否为空'
            wb.save(path)
            with self.subTest('无效的主辅判定'),self.assertRaisesRegex(ValueError,'账表说明'):
                对照(self.case.目录,plan,folder)
            wb['账表说明']['C14'] = '逐笔分录'
            wb['账表说明']['D20'] = 99
            wb.save(path)
            with self.subTest('错误列号'),self.assertRaisesRegex(ValueError,'账表说明'):
                清.对比成果(folder,folder,None)

    def test_普通写出器也隐藏说明并保留文本(self):
        file = self.case.目录/'普通.xlsx'
        with patch.object(清,'xlsxwriter',None):
            清._write_book(file,[('余额表',['科目编码','金额'],[('001',12345)],(1,),[]),
                                ('原始辅助余额',['辅助名称'],[('=1+1',)],(),[]),
                                ('账表说明',['区块','键','值','备注'],[('元信息','协议版本',1,None)],(),[])],4)
        with closing(load_workbook(file)) as wb:
            self.assertEqual(wb['账表说明'].sheet_state,'hidden')
            self.assertEqual(wb['原始辅助余额'].sheet_state,'hidden')
            self.assertEqual(wb['原始辅助余额']['A2'].data_type,'s')
            self.assertEqual(wb.active['A2'].value,'001')
            self.assertEqual(wb.active['B2'].value,1.2345)


    def test_无期间列不能凭日期排除调整期(self):
        self.建表('序时账','通用',['公司','科目编码','科目名称','借方','贷方','日期','凭证号'],[
            ['甲公司','001','自设科目',2,0,'2026-12-31','01']])
        self.导出()
        with closing(load_workbook(唯一(self.case.输出,'序时账'),read_only=True)) as wb:
            meta = {k:v for b,k,v,_ in wb['账表说明'].values if b=='元信息'}
            self.assertEqual(meta['含调整期'],'未知')
            self.assertIsNone(meta['调整期范围'])
            self.assertIsNone(meta['起始期间'])
            self.assertIsNone(meta['截止期间'])
            self.assertEqual(list(wb.active.values)[1][12],'2026-12')

    def test_文字调整和跨年凭证(self):
        for mode in ('通用','专用格式'):
            with self.subTest(mode=mode):
                self.case.setUp()
                self.建表('序时账',mode,['公司','科目编码','科目名称','借方','贷方','日期','凭证号','期间'],[
                    ['甲公司','001','自设科目',2,0,'2027-01-02','01','年末调整'],
                    ['甲公司','001','自设科目',3,0,'2027-01-03','02','2026年第13期']])
                self.case.版式['序时账.xlsx']['会计期间']='2026-01~2026-13'
                self.导出()
                with closing(load_workbook(唯一(self.case.输出,'序时账'),read_only=True)) as wb:
                    meta = {k:v for b,k,v,_ in wb['账表说明'].values if b=='元信息'}
                    self.assertEqual(meta['调整期范围'],'202613,年末调整')
                    self.assertEqual(meta['年度'],'2026')
                    self.assertEqual([r[12] for r in list(wb.active.values)[1:]],['年末调整','2026年第13期'])


if __name__ == '__main__':
    unittest.main()
