"""按正式入口核验跨表归户、Windows 文件名及集团汇总。"""
import json
from hashlib import sha256
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

入口 = Path(__file__).resolve().parents[1]/'scripts'/'清洗账表.py'


class 分户(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='多户验收-'))

    def 写(self, file, rows):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        path = self.目录/file
        book.save(path)
        return path

    def 跑(self, *files, error=None):
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from 模拟模型确认 import 追加方案
        extra = 追加方案(files, ())
        p = subprocess.run([sys.executable,str(入口),'--输入',*map(str,files),'--输出目录',str(self.目录),*extra],
                           capture_output=True,encoding='utf8')
        if error:
            self.assertNotEqual(p.returncode,0)
            self.assertIn(error,p.stderr)
            self.assertFalse(list(self.目录.glob('*/*_清洗核对.xlsx')))
        else:
            self.assertEqual(p.returncode,0,p.stderr)
            return Path(p.stdout.split('成果目录：')[-1].strip())

    def 读(self,p,sheet=None):
        b = load_workbook(p,read_only=True,data_only=True)
        try:
            return list((b[sheet] if sheet else b.active).values)[1:]
        finally:
            b.close()

    def 流水(self,companies):
        return self.写('流水.xlsx',[['公司代码','公司名称','日期','凭证号','会计科目编码','科目名称','借方金额','贷方金额'],
                     *[[c,n,'2026-02-03','010','1001010101','库存现金-人民币',v,0] for c,n,v in companies]])

    def 余额(self,rows):
        return self.写('余额.xlsx',[['公司编码','公司名称','科目编码','科目名称','期初余额','借方','贷方','期末余额'],
                     *[[c,n,'1001010101','库存现金-人民币',0,v,0,v] for c,n,v in rows]])

    def test_目录冲突和系统保留名(self):
        res = self.跑(self.流水([('AC/19','',11),('ac:19','',22),('NUL','',33)]))
        files = list(res.glob('*/*_序时账.xlsx'))
        self.assertEqual(sorted(self.读(f)[0][6] for f in files),[11,22,33])

    def test_唯一名称合户和全零一侧(self):
        res = self.跑(self.流水([('A2','夏木',10)]),self.余额([('','夏木',10),('C3','秋石',0)]))
        self.assertEqual(len(list(res.glob('*/*_序时账.xlsx'))),1)
        self.assertEqual(self.读(res/'A2 夏木'/'年度未注明_夏木_科目余额表.xlsx')[0][6],10)
        self.assertEqual(self.读(res/'C3 秋石'/'年度未注明_秋石_科目余额表.xlsx'),[])

    def test_同码异名(self):
        self.跑(self.流水([('A','甲',10),('A','乙',20)]),error='公司标识冲突')

    def test_同名异码(self):
        self.跑(self.流水([('A','夏木',10),('B','夏木',20)]),error='公司标识冲突')

    def test_独立表头乱序累计与跨公司同号(self):
        j = self.写('二月流水.xlsx',[
            ['会计主体编号','摘要','会计科目编码','凭证号码','会计主体','业务日期','借方金额','会计科目名称','贷方金额','辅助核算组合'],
            ['R-8','收款','1122','077','虹帆','2026/2/2',9,'应收账款',0,'客户：北岸'],
            ['H-6','收款','1122','077','白原','2026/2/2',7,'应收账款',0,'客户：南山']])
        b = self.写('两户余额.xlsx',[
            ['科目编号','会计主体','会计科目名称','辅助核算组合','本期发生额','本年累计','期初余额','本年累计','期末余额','本期发生额'],
            ['科目编号','会计主体','会计科目名称','辅助核算组合','贷方金额','借方金额','期初余额','贷方金额','期末余额','借方金额'],
            ['1122','白原','应收账款','客户：南山',0,7,0,0,7,2],
            ['1122','','应收账款','',0,16,0,0,16,3],
            ['1122','虹帆','应收账款','',0,9,0,0,9,1],
            ['1122','白原','应收账款','',0,7,0,0,7,2],
            ['1122','虹帆','应收账款','客户：北岸',0,9,0,0,9,1]])
        res = self.跑(b,j)
        self.assertEqual(len(list(res.glob('*/*_科目余额表.xlsx'))),2)
        for label,total,customer in [('R-8 虹帆',9,'北岸'),('H-6 白原',7,'南山')]:
            name = label.split(' ',1)[1]
            rows = self.读(res/label/f'年度未注明_{name}_科目余额表.xlsx')
            self.assertCountEqual([(r[3],r[6]) for r in rows],[(None,total),(customer,total)])
            journal=self.读(res/label/f'2026年_{name}_序时账.xlsx')[0]
            self.assertEqual(journal[9],customer)
            self.assertEqual(journal[13:],(None,customer))
            raw=self.读(res/label/f'年度未注明_{name}_科目余额表.xlsx','原始辅助余额')
            self.assertEqual([(r[4],r[6]) for r in raw],[(customer,total)])
        report, = res.glob('*_本批公司_清洗核对.xlsx')
        self.assertEqual(len(self.读(report,'集团控制数')),1)

    def test_集团金额对不上必须停止(self):
        b=self.余额([('','',22),('Z','白原',10)])
        self.跑(b,error='公司')

    def test_原表旁按年度和公司全称归档及重跑(self):
        company='溪岸技术服务有限公司'
        b=self.写('旧账.xlsx',[['账套编码：H009'],['编制单位：'+company],['会计年度：2023'],
                            ['科目编码','科目名称','期初余额','借方','贷方','期末余额'],
                            ['1001010101','库存现金-人民币',4,2,1,5]])
        root=self.目录/'账表清洗结果'
        newer=self.写('新账.xlsx',[['账套编码：H009'],['编制单位：'+company],['会计年度：2023'],
                            ['科目编码','科目名称','期初余额','借方','贷方','期末余额'],
                            ['1001010101','库存现金-人民币',4,5,1,8]])
        original={}
        for source,suffix,debit in [(b,'',2),(newer,'（2）',5)]:
            sys.path.insert(0, str(Path(__file__).resolve().parent))
            from 模拟模型确认 import 追加方案
            p=subprocess.run([sys.executable,str(入口),'--输入',str(source),*追加方案([source], ())],cwd=self.目录,
                             capture_output=True,encoding='utf8')
            self.assertEqual(p.returncode,0,p.stderr)
            result=Path(p.stdout.split('成果目录：')[-1].strip())
            self.assertEqual(result,root/('2023年'+suffix))
            self.assertEqual({f.name for f in result.iterdir()},
                             {f'2023年_{company}_科目余额表.xlsx',f'2023年_{company}_清洗核对.xlsx'})
            self.assertEqual(self.读(result/f'2023年_{company}_科目余额表.xlsx')[0][6],debit)
            if not suffix:
                original={f:sha256(f.read_bytes()).digest() for f in result.iterdir()}
        self.assertEqual(original,{f:sha256(f.read_bytes()).digest() for f in original})

    def test_跨年批次核对表和分户文件名(self):
        j=self.写('跨期流水.xlsx',[['公司编码','公司名称','日期','凭证号','科目编码','科目名称','借方','贷方'],
                                ['R1','新港实业','2023-12-02','001','1001010101','库存现金-人民币',1,0],
                                ['R1','新港实业','2024-01-02','001','1001010101','库存现金-人民币',2,0],
                                ['R2','嘉禾实业','2024-01-02','001','1001010101','库存现金-人民币',3,0]])
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from 模拟模型确认 import 追加方案
        p=subprocess.run([sys.executable,str(入口),'--输入',str(j),*追加方案([j], ('--输出目录',str(self.目录),'--批次名称','集团全部公司'))],
                         capture_output=True,encoding='utf8')
        self.assertEqual(p.returncode,0,p.stderr)
        result=self.目录/'2023-2024年'
        self.assertTrue((result/'2023-2024年_集团全部公司_清洗核对.xlsx').is_file())
        self.assertTrue((result/'R1 新港实业'/'2023-2024年_新港实业_序时账.xlsx').is_file())
        self.assertTrue((result/'R2 嘉禾实业'/'2024年_嘉禾实业_序时账.xlsx').is_file())

    def test_余额表按会计期间列命名(self):
        b=self.写('企业余额.xlsx',[['公司名称','科目编码','科目名称','会计期间','期初余额','借方','贷方','期末余额'],
                                ['春禾商贸','1001010101','库存现金-人民币','2022-06',10,2,0,12]])
        result=self.跑(b)
        self.assertTrue((result/'2022年_春禾商贸_科目余额表.xlsx').is_file())

    def test_旧版式指定本期时仍取本年累计(self):
        b=self.写('季度表.xlsx',[
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','本年累计借方金额','本年累计贷方金额','期末余额'],
            ['桥湾物流','1001010101','库存现金-人民币',20,3,1,13,4,29]])
        plan=self.目录/'版式.json'
        columns=dict(zip(['公司','科目编码','科目名称','期初','借方','贷方','期末'],'ABCDEFI'))
        plan.write_text(json.dumps({b.name:{'工作表':'Sheet','类型':'余额表','表头末行':1,'辅助维度':[],'列':columns}}),encoding='utf8')
        p=subprocess.run([sys.executable,str(入口),'--输入',str(b),'--输出目录',str(self.目录),'--版式方案',str(plan)],capture_output=True,encoding='utf8')
        self.assertEqual(p.returncode,0,p.stderr)
        result=Path(p.stdout.split('成果目录：')[-1].strip())
        self.assertEqual(self.读(next(result.glob('*_科目余额表.xlsx')))[0][6:8],(3,1))
        fields={r[3]:r[4] for r in self.读(next(result.glob('*_清洗核对.xlsx')),'字段定位')}
        self.assertEqual((fields['借方'],fields['贷方']),('E','F'))

    def test_年度和月份分列时按各户年度归档(self):
        b=self.写('分列.xlsx',[
            ['公司名称','科目编码','科目名称','会计年度','会计期间','期初余额','借方','贷方','期末余额'],
            ['海岚','1001010101','库存现金-人民币',2022,12,1,2,0,3],
            ['北屿','1001010101','库存现金-人民币',2023,1,5,1,0,6]])
        result=self.跑(b)
        self.assertEqual(result.name,'2022-2023年')
        for year,name in [(2022,'海岚'),(2023,'北屿')]:
            self.assertTrue((result/name/f'{year}年_{name}_科目余额表.xlsx').is_file())

    def test_累计列把借贷方向写在括号内(self):
        b=self.写('发生额.xlsx',[
            ['公司名称','科目编码','科目名称','期初余额','本期借方','本期贷方','本年累计发生额（贷方）','本年累计发生额（借方）','期末余额'],
            ['兰亭','1001010101','库存现金-人民币',3,2,1,6,12,9]])
        rows=self.读(next(self.跑(b).glob('*_科目余额表.xlsx')))
        self.assertEqual(rows[0][6:8],(12,6))

    def test_跨年标题保留起止年(self):
        b=self.写('两年.xlsx',[['2022年至2023年科目余额表'],['编制单位：嘉林'],
                    ['科目编码','科目名称','期初余额','借方','贷方','期末余额'],
                    ['1001010101','库存现金-人民币',4,2,0,6]])
        result=self.跑(b)
        self.assertTrue((result/'2022-2023年_嘉林_科目余额表.xlsx').is_file())

    def test_同户同科目两期余额不能相加(self):
        b=self.写('年度余额.xlsx',[
            ['公司名称','科目编码','科目名称','会计期间','期初余额','本年累计借方','本年累计贷方','期末余额'],
            ['东帆','1001010101','库存现金-人民币','2022-12',10,4,1,13],
            ['东帆','1001010101','库存现金-人民币','2023-12',13,6,2,17]])
        self.跑(b,error='不同期间的科目余额')

    def test_专用格式表头编码与行公司全称可归同户(self):
        n='泽川设计有限公司'
        b=self.写('专用余额.xlsx',[['账套编码：L05'],['编制单位：'+n],
              ['公司名称','科目编号','科目名称','借贷方向','是否明细科目','科目级次','账面期初数','账面借方发生额','账面贷方发生额','账面期末数'],
              [n,'1001','库存现金','借','是',1,10,2,0,12]])
        res=self.跑(self.流水([('L05','',2)]),b)
        self.assertTrue((res/f'年度未注明_{n}_科目余额表.xlsx').is_file())
        self.assertTrue((res/f'2026年_{n}_序时账.xlsx').is_file())

    def test_专用格式序时账保留跨自然年的原表期间(self):
        j=self.写('专用流水.xlsx',[['公司名称','记账时间','凭证种类','凭证号','会计期间','科目编号','科目名称','借方','贷方'],
              ['月川','2025-01-02','记','008','2024年13期','1001010101','库存现金-人民币',5,0]])
        res=self.跑(j)
        f=res/'2024年_月川_序时账.xlsx'
        self.assertTrue(f.is_file())
        self.assertEqual(self.读(f)[0][-1],'2024年13期')

    def test_没有集团行仍识别公司总额和辅助(self):
        b=self.写('企业期末.xlsx',[
            ['公司名称','会计科目编码','会计科目名称','辅助维度组合','期初余额','本年累计贷方金额','本期借方','本年累计借方金额','期末余额'],
            ['潮生','1122','应收账款','客户：小港',4,1,1,5,8],
            ['潮生','1122','应收账款','',4,1,1,5,8]])
        rows=self.读(self.跑(b)/'年度未注明_潮生_科目余额表.xlsx')
        self.assertEqual([(r[3],r[4],r[6:9]) for r in rows],
                         [(None,4,(5,1,8)),('小港',4,(5,1,8))])

    def test_原表未设辅助维度保留空单元格(self):
        j=self.写('记账.xlsx',[
            ['会计主体','日期','凭证号','科目编码','科目名称','借方','贷方','核算维度'],
            ['山泽','2026-01-02','001','9000','特别事项',10,0,None]])
        rows=self.读(self.跑(j)/'2026年_山泽_序时账.xlsx')
        self.assertEqual(rows[0][6:10],(10,0,None,None))

    def test_只有一侧的年累计不混用本期(self):
        b=self.写('缺一列.xlsx',[
            ['公司名称','科目编码','科目名称','期初余额','本年累计借方金额','本期贷方发生额','期末余额'],
            ['兰舟','1001010101','库存现金-人民币',5,10,1,14]])
        plan=self.目录/'缺一列方案.json'
        plan.write_text(json.dumps({b.name:{'类型':'余额表','工作表':'Sheet','表头末行':1,'辅助维度':[],
            '列':{'公司':'A','科目编码':'B','科目名称':'C','期初':'D','借方':'E','贷方':'F','期末':'G'}}},ensure_ascii=False),encoding='utf-8')
        p=subprocess.run([sys.executable,str(入口),'--输入',str(b),'--输出目录',str(self.目录),'--版式方案',str(plan)],
                         capture_output=True,encoding='utf8')
        self.assertEqual(p.returncode,0,p.stderr)
        result=Path(p.stdout.split('成果目录：')[-1].strip())
        self.assertEqual(self.读(next(result.glob('*_科目余额表.xlsx')))[0][6:8],(10,1))

    def test_专用格式余额也取年累计(self):
        b=self.写('原生余额.xlsx',[
            ['公司名称：溪源'],['科目编号','科目名称','借贷方向','是否明细科目','科目级次','账面期初数',
                         '账面借方发生额','账面贷方发生额','账面期末数','本年累计借方金额','本年累计贷方金额'],
            ['1001','库存现金','借','是',1,4,2,1,9,8,3]])
        rows=self.读(self.跑(b)/'年度未注明_溪源_科目余额表.xlsx')
        self.assertEqual(rows[0][6:9],(8,3,9))

if __name__=='__main__':
    unittest.main()
