"""用独立合成的原表检查主辅助约束和实际写出的金额。"""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest

from openpyxl import Workbook, load_workbook

入口 = Path(__file__).resolve().parents[1] / 'scripts' / '清洗账表.py'


class 批量判断(unittest.TestCase):
    def setUp(self):
        self.目录 = Path(tempfile.mkdtemp(prefix='批量判断验证-'))
        self.版式 = {}
        self.输出 = self.目录/'结果'
        self.交换 = self.目录/'交接'

    def 写入(self, 名, 内容):
        path = self.目录/名
        path.write_text(json.dumps(内容, ensure_ascii=False), encoding='utf-8-sig')
        return path

    def 原表(self, 类别, 各行, 公司列='公司'):
        wb = Workbook()
        ws = wb.active
        ws.title = '原始'
        列 = ['科目名称','科目编码','维度组合','借方','贷方']
        if 类别 == '序时账':
            列 += ['日期','凭证号',公司列]
        else:
            列 += ['期初','期末']
        ws.append(列)
        for row in 各行:
            ws.append(row)
        名 = 类别+'.xlsx'
        wb.save(self.目录/名)
        self.版式[名] = {'工作表':'原始','表头末行':1,'类型':类别,'辅助维度':['辅助记录'],
                         '列':dict(zip(列,'ABCDEFGH'))}
        if 类别 == '余额表':
            self.版式[名]['公司标识'] = '甲厂'

    def 命令(self, *args):
        return [sys.executable,'-B','-X','utf8',str(入口),'--输入',
                *(str(self.目录/k) for k in self.版式),'--版式方案',str(self.写入('版式.json',self.版式)),
                '--输出目录',str(self.输出),*map(str,args)]

    def 执行(self, *args):
        return subprocess.run(self.命令(*args), capture_output=True, encoding='utf-8',timeout=30)

    def 结果(self, 后缀, 页):
        wb = load_workbook(next(self.输出.rglob('*_'+后缀+'.xlsx')), read_only=True)
        try:
            return list(wb[页].values)
        finally:
            wb.close()


    def test_有原维度的空主辅助不得重复计入(self):
        self.原表('余额表',[
            ['税金及附加_附加费','2230',None,8,8,0,0],
            ['税金及附加_附加费','2230','计税依据:TS,应税对象',8,8,0,0]])
        p = self.执行('--判断目录',self.交换,'--等待秒数',0)
        self.assertEqual(p.returncode,0,p.stderr)
        rows = self.结果('科目余额表','余额表')[1:]
        self.assertEqual(len(rows),2)
        self.assertEqual([r for r in rows if not any(r[2:4])],[r for r in rows if r[10] is not None])
        self.assertEqual(rows[0][6:9],(8,8,0))
        self.assertEqual(rows[1][11:13],('TS','应税对象'))
        self.assertEqual(rows[1][2:4],('TS','应税对象'))
        self.assertIn('回读',p.stdout)

    def test_非批量预检遇到选择给出内置办理方法(self):
        self.疑点样本()
        r = self.执行('--预检')
        self.assertIn('--判断目录',r.stderr)
        self.assertIn('--查看判断',r.stderr)
        self.assertNotIn('写入科目规则',r.stderr)

    def test_可复核版禁作定稿(self):
        self.疑点样本()
        p = self.交接运行({'6110':'展览项目'},'--可复核版')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertIn('可复核版',next(self.输出.iterdir()).name)
        self.assertIn('可复核版',next(self.输出.rglob('*序时账.xlsx')).name)
        self.assertIn('主辅助待判断',str(self.结果('清洗核对','转换差异')))
        self.assertIn('展馆',self.结果('序时账','序时账')[3][13:])

    def test_定稿不能留空选择(self):
        self.疑点样本()
        p = self.交接运行({'6110':'展览项目'})
        self.assertNotEqual(p.returncode,0)
        self.assertFalse(self.输出.exists())

    def test_复用版式与规则并核实表头变更(self):
        self.疑点样本()
        p = self.交接运行({'6110':'展览项目','6888':'部门'})
        self.assertEqual(p.returncode,0,p.stderr)
        plan = self.交换/'已验证方案.json'
        self.assertTrue(plan.exists())
        summary = json.loads((self.交换/'账表特征.json').read_text(encoding='utf-8-sig'))
        self.assertEqual(summary[0]['行数'],3)
        self.assertEqual(summary[0]['科目数'],2)
        self.assertEqual(summary[0]['维度行数']['预算项目'],2)
        def 复用(名字,目录):
            return subprocess.run([sys.executable,'-B',str(入口),'--输入',str(self.目录/名字),
                    '--复用方案',str(plan),'--判断目录',str(self.目录/目录),'--等待秒数','0',
                    '--输出目录',str(self.目录/'复用成果')],capture_output=True,encoding='utf-8',timeout=30)
        wb = load_workbook(self.目录/'序时账.xlsx')
        wb.save(self.目录/'新账.xlsx')
        p = 复用('新账.xlsx','再次验证')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertIn('复用 2',p.stdout)
        self.assertIn('独立复核',p.stdout)
        wb.active['D2'] = 20
        wb.save(self.目录/'金额变化.xlsx')
        p = 复用('金额变化.xlsx','金额变化')
        self.assertIn('待判断',p.stderr)
        wb.active['D2'] = 10
        wb.active['C2'] = '项目组:P1,新场地;预算项目:B1,春季'
        wb.save(self.目录/'新候选.xlsx')
        p = 复用('新候选.xlsx','候选变化')
        self.assertIn('待判断',p.stderr)
        wb.active['E1'] = '其他金额'
        wb.save(self.目录/'换列.xlsx')
        p = 复用('换列.xlsx','表头变化')
        self.assertNotEqual(p.returncode,0)
        self.assertIn('表头',p.stderr)
        self.assertEqual(len(list((self.目录/'复用成果').iterdir())),1)

    def test_分录回读独立于写表预期(self):
        sys.path.insert(0,str(入口.parent))
        from 清洗账表 import _verify_output, 输入错误, 表头
        from 读取账表 import 行, 表, 位置
        from datetime import date
        src = 行(位置('来源','凭证',2),('甲','','','3801'),{4:'其他收入'},(0,100),
                日期=date(2024,1,1),凭证='1',期间='2024-01')
        original = 表('序时账','来源','凭证',1,{},[src],[],'',[],'分列')
        wrong = (src.日期,None,'1',None,'3801','其他收入',100,0,None,None,'3801',None,'2024-01')
        wb = Workbook()
        wb.active.title = '序时账'
        wb.active.append(表头['序时账'])
        wb.active.append((*wrong[:6],1,0,*wrong[8:]))
        path = self.目录/'错向.xlsx'
        wb.save(path)
        with self.assertRaisesRegex(输入错误,'原始分录'):
            _verify_output(path,'序时账',[wrong],2,original,'甲',表头['序时账'],[])

    def 双组(self, 年度名, 模式='通用', 年初名='年初余额', 期间='2024-01~2024-09'):
        wb = Workbook()
        ws = wb.active
        ws.title = '余额'
        ws.append(['科目编码','科目名称','期初余额','本期累计借方','本期累计贷方','期末余额',
                   年度名+'贷方金额',年初名,年度名+'借方金额'])
        ws.append(['1122','应收账款',12,6,4,14,16,5,25])
        wb.save(self.目录/'余额.xlsx')
        self.版式 = {'余额.xlsx':{'工作表':'余额','表头末行':1,'类型':'余额表','辅助维度':[],
                        '读取':模式,'公司标识':'甲厂','会计期间':期间,
                        '列':dict(zip(['科目编码','科目名称','期初','借方','贷方','期末'],'ABCDEF'))}}

    def test_年度发生额优先于本期累计(self):
        self.双组('本年发生额')
        p = self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(5,None,25,16,14))

    def test_年度同义表头与专用格式(self):
        self.双组('本年度累计','专用格式','年初数')
        self.版式['余额.xlsx']['列']['公司']='J'
        wb=load_workbook(self.目录/'余额.xlsx')
        wb.active['J1']='公司'
        wb.active['J2']='甲厂'
        self.版式['余额.xlsx']['列']['方向']='K'
        wb.active['K1']='方向'
        wb.active['K2']='借'
        wb.save(self.目录/'含公司.xlsx')
        self.版式['含公司.xlsx']=self.版式.pop('余额.xlsx')
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(5,None,25,16,14))

    def test_上年金额不能误当本年(self):
        self.双组('上年发生额',年初名='上年年初余额')
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(12,None,6,4,14))

    def test_不拿另一币种替换(self):
        self.双组('原币本年累计',年初名='原币年初余额')
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(12,None,6,4,14))


    def test_专用格式项目不得退到客户(self):
        sys.path.insert(0,str(入口.parent))
        from 清洗账表 import 专用格式规则
        rule = ('归属项目',7)
        for dims in [{'客户'},{'展览项目','预算项目','客户'}]:
            self.assertEqual(专用格式规则('主营业务收入',None,rule,dims),rule)

    def test_年度借贷分列不受本期顺序影响(self):
        wb = Workbook()
        ws = wb.active
        ws.title = '余额'
        ws.append(['科目编码','科目名称','期初余额',None,'本期发生额',None,'期末余额',None,'年初余额',None,'本年度发生额',None])
        for c in 'CEGIK':
            ws.merge_cells(start_row=1,start_column=ord(c)-64,end_row=1,end_column=ord(c)-63)
        ws.append([None,None]+['借方','贷方']*5)
        ws.append(['1122','应收账款',12,0,6,4,14,0,5,0,25,16])
        wb.save(self.目录/'余额.xlsx')
        self.版式 = {'余额.xlsx':{'工作表':'余额','表头末行':2,'类型':'余额表','辅助维度':[],
                      '公司标识':'甲厂','会计期间':'2025-09~2025-09',
                      '列':dict(zip(['科目编码','科目名称','期初借方','期初贷方','借方','贷方','期末借方','期末贷方'],'ABCDEFGH'))}}
        p = self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(5,None,25,16,14))

    def test_两个工作表错误一起报(self):
        self.原表('序时账',[['应付账款','2400',None,0,33,'2025-02-01','12','甲厂']])
        self.原表('余额表',[['应付账款','2400',None,0,33,0,-33]])
        for k,plan in self.版式.items():
            plan['工作表']=k+'错页'
        p = self.执行('--判断目录',self.交换)
        self.assertNotEqual(p.returncode,0)
        for k in self.版式:
            self.assertIn(k,p.stderr)

    def test_不输出跨表结果(self):
        self.原表('序时账',[['税金及附加_附加费','2230','计税依据:TS,应税对象',8,8,'2025-02-01','12','甲厂']])
        self.原表('余额表',[
            ['税金及附加_附加费','2230',None,8,8,0,0],
            ['税金及附加_附加费','2230','计税依据:TS,应税对象',8,8,0,0]])
        p = self.执行('--判断目录',self.交换)
        self.assertEqual(p.returncode,0,p.stderr)
        wb = load_workbook(next(self.输出.rglob('*_清洗核对.xlsx')), read_only=True)
        try:
            self.assertFalse(any(name.startswith('跨表') for name in wb.sheetnames), wb.sheetnames)
        finally:
            wb.close()
        self.assertNotIn('跨表科目差异',p.stdout)
        self.assertNotIn('跨表辅助差异',p.stdout)

    def test_明确年度列只说明累计勾稽(self):
        self.双组('本年累计')
        self.版式['余额.xlsx']['列'].update({'期初':'H','借方':'I','贷方':'G'})
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        evidence=str(self.结果('清洗核对','读取与取数说明')[-1])
        self.assertIn('累计式1/1',evidence)
        self.assertNotIn('本期式',evidence)
        self.assertNotIn('证据不足',evidence)

    def test_年度发生额同义列(self):
        self.双组('年度发生额')
        p=self.执行()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(self.结果('科目余额表','余额表')[1][4:9],(5,None,25,16,14))

    def test_分列项目缺失仅有客户时直取客户(self):
        self.原表('序时账',[
            ['主营业务收入_展览','6611','某客户',0,20,'2024-03-03','9','甲厂'],
            ['展台支出','6644','另一客户',20,0,'2024-03-03','9','甲厂']])
        plan=self.版式['序时账.xlsx']
        plan['辅助维度']=['客户']
        plan['列']['客户']=plan['列'].pop('维度组合')
        p=self.执行('--判断目录',self.交换)
        self.assertEqual(p.returncode,0,p.stderr)
        rows=self.结果('序时账','序时账')
        self.assertEqual(rows[1][8:10],(None,'某客户'))
        self.assertEqual(rows[1][6:8],(0,20))
        self.assertIn('某客户',rows[1][13:])
        self.assertEqual(rows[2][9],'另一客户')
        self.assertEqual(rows[2][6:8],(20,0))
        self.assertFalse([r for r in self.结果('清洗核对','转换差异')[1:] if r[2] in ('6611','6644')])

    def test_复用资料不全应说明原因(self):
        sys.path.insert(0,str(入口.parent))
        from 批量判断 import 复用版式,输入错误
        plan=self.写入('缺字段.json',{'版本':1,'原表':[{}]})
        with self.assertRaisesRegex(输入错误,'复用方案'):
            复用版式(plan,['甲.xlsx'])

    def test_后备标识与同名公司列(self):
        self.原表('序时账',[['应付账款','2400','供应商:S1,北厂',0,33,'2025-02-01','12','甲厂']])
        self.原表('余额表',[['应付账款','2400',None,0,33,0,-33]])
        p = self.执行('--预检')
        self.assertEqual(p.returncode,0,p.stderr)

    def test_批次规则不能用客户取代项目(self):
        self.原表('序时账',[['主营业务收入_设计','6123','客户:C5,东厂;业务项目:P2,展厅',0,33,'2025-02-01','12','甲厂']])
        rule = self.写入('规则.json',{'6123':['主营业务收入_设计','客户',8]})
        p = self.执行('--科目规则',rule)
        self.assertNotEqual(p.returncode,0)
        self.assertIn('已有规则',p.stderr)
        self.assertFalse(self.输出.exists())

    def 疑点样本(self):
        self.原表('序时账',[
            ['主营业务成本_展览','6110','展览项目:P1,服饰;预算项目:B1,春季;部门:D2,运营部',10,0,'2025-02-01','10','甲厂'],
            ['主营业务成本_展览','6110','预算项目:B2,秋季',15,0,'2025-02-02','11','甲厂'],
            ['策展支出','6888','场馆:H1,展馆;部门:D2,运营部',0,25,'2025-02-01','12','甲厂']])

    def 交接运行(self,选项, *args):
        p = subprocess.Popen(self.命令('--判断目录',self.交换,'--等待秒数','8',*args),
                             stdout=subprocess.PIPE,stderr=subprocess.PIPE,encoding='utf-8')
        path = self.交换/'待判断.json'
        end = time.monotonic()+10
        while not path.exists() and p.poll() is None and time.monotonic()<end:
            time.sleep(.05)
        if not path.exists():
            self.fail(str(p.communicate(timeout=12)))
        self.清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        答复 = {'批次':self.清单['批次'],'选择':{
            str(item['编号']):{'维度':选项.get(item['科目编码'],''),'依据':'按业务对象核实'}
            for item in self.清单['事项']}}
        if '过期' in 选项:
            答复['批次'] = '其他批次'
        if '变化' in 选项:
            self.写入('版式.json',{})
        self.写入('交接/判断.json',答复)
        out,err = p.communicate(timeout=20)
        return subprocess.CompletedProcess(p.args,p.returncode,out,err)

    def test_一批列全与同类精确匹配(self):
        self.疑点样本()
        p = self.交接运行({'6110':'展览项目','6888':'部门'})
        self.assertEqual(p.returncode,0,p.stderr)
        entries = {x['科目编码']:x for x in self.清单['事项']}
        self.assertEqual(set(entries),{'6110','6888'})
        self.assertEqual(set(entries['6110']['可选']),{'展览项目','预算项目','部门'})
        # 证据只汇总与候选组合并列的行；第二条仅预算项目的分录直接取，不进本组合。
        ev = entries['6110']['证据'][0]
        self.assertEqual(ev['总行数'],1)
        self.assertEqual(ev['维度']['展览项目']['行数'],1)
        self.assertEqual(ev['维度']['预算项目']['借方'],'10.00')
        self.assertEqual(ev['多候选行数'],1)
        rows = self.结果('序时账','序时账')
        self.assertEqual(rows[1][8:10],('P1','服饰'))
        self.assertEqual(rows[2][8:10],('B2','秋季'))
        self.assertEqual(rows[2][6:8],(15,0))
        self.assertEqual(rows[3][8:10],('D2','运营部'))
        self.assertIn('Agent',str(self.结果('清洗核对','转换规则')))
        self.assertIn('等待',p.stdout)

    def test_跨类别拒绝(self):
        self.疑点样本()
        p = self.交接运行({'6110':'客户','6888':'部门'})
        self.assertNotEqual(p.returncode,0)
        self.assertIn('可选',p.stderr)
        self.assertFalse(self.输出.exists())

    def test_过期判断拒绝(self):
        self.疑点样本()
        p = self.交接运行({'过期':True})
        self.assertIn('批次',p.stderr)
        self.assertFalse(self.输出.exists())

    def test_等待期间版式变更拒绝(self):
        self.疑点样本()
        p = self.交接运行({'变化':True,'6110':'展览项目','6888':'部门'})
        self.assertIn('变更',p.stderr)
        self.assertFalse(self.输出.exists())

    def test_分户不串候选(self):
        self.原表('序时账',[
            ['装配支出','4800','标段:A1,东区;班组:B1,乙组',10,0,'2024-03-03','9','甲厂'],
            ['装配支出','4800','车间:X1,一厂;班组:Y1,甲组',20,0,'2024-03-04','2','乙厂']])
        p = self.执行('--判断目录',self.交换,'--等待秒数',0)
        self.assertIn('待判断',p.stderr)
        items = json.loads((self.交换/'待判断.json').read_text(encoding='utf-8-sig'))['事项']
        self.assertEqual({x['公司']:set(x['可选']) for x in items},
                         {'甲厂':{'标段','班组'},'乙厂':{'车间','班组'}})
