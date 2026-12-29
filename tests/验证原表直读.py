"""从原始单元格和真实命令核验，无客户样本。"""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

目录 = Path(__file__).resolve().parents[1] / 'scripts'
sys.path.insert(0, str(目录))
import 读取账表 as 读


class 直读(unittest.TestCase):
    def setUp(self):
        self.root = Path(tempfile.mkdtemp(prefix='原表直读-'))

    def 表(self, name, *rows):
        path = self.root / name
        wb = Workbook()
        wb.active.title = '数据'
        for row in rows:
            wb.active.append(row)
        wb.save(path)
        return path

    def 调用(self, *args):
        return subprocess.run([sys.executable, '-B', '-X', 'utf8', 目录/'清洗账表.py', *args],
                              capture_output=True, encoding='utf-8', timeout=30)

    def test_尾部和金额异常样例(self):
        path = self.表('甲.xlsx', ['列'], ['- 12.00'], ['丙'], ['总计'])
        info = 读.查看结构(path, 1)['工作表'][0]
        self.assertEqual(info.get('尾行', [{}])[-1].get('行号'), 4)
        self.assertIn('- 12.00', str(info['格式样例']))

    def test_两表分别确认(self):
        a = self.表('甲.xlsx', list('ABCDEFGH'))
        b = self.表('乙.xlsx', list('ABCDEFGH'))
        out = self.root/'方案.json'
        one = '序时账|数据|1|日期=A 凭证号=B 科目编码=C 科目名称=D 借方=G 贷方=H 部门=E'
        two = '余额表|数据|1|科目编码=A 科目名称=B 期初=C 借方=D 贷方=E 期末=F +品类=G'
        def 生成(*items):
            return self.调用('--输入', a, b, '--生成版式', out, '--确认', *items)
        for bad in [(one,), (one, two.replace('贷方=E','贷方=D')), (one,two.replace('贷方=E','')),
                    (one, two.replace('+品类=G',''))]:
            self.assertNotEqual(生成(*bad).returncode, 0)
            self.assertFalse(out.exists())
        r = 生成(one,two)
        self.assertEqual(r.returncode, 0, r.stderr)
        data = json.loads(out.read_text(encoding='utf-8-sig'))
        self.assertEqual(data[a.name]['列']['借方'], 'G')
        self.assertEqual(data[a.name]['辅助维度'], ['部门'])
        self.assertEqual(data[b.name]['扩展辅助'], {'品类':{'名称':'G'}})
        self.assertNotIn('部门', data[b.name]['列'])

    def test_组合原文不可吞并(self):
        self.assertEqual(读.拆维度('【店号：001,甲】【区域：华南】【人员：~】','第8行'),
                         {'店号':('001','甲'),'区域':('','华南'),'人员':('','')})
        for v in ['【甲：一】丢失','【甲：二】【甲：三】','【甲：值','【：乙】']:
            with self.assertRaisesRegex(读.输入错误, '第8行'):
                读.拆维度(v, '第8行')

    def test_符号空格仅限开头(self):
        loc = 读.位置('甲.xlsx','表',7)
        try:
            self.assertEqual(读.金额('- 1,000.20',loc,2,2), -100020)
        except 读.输入错误 as e:
            self.fail(str(e))
        for v in ['- 1,00.20','- 1 2','- -1','- 0.001']:
            with self.assertRaisesRegex(读.输入错误,'C7'):
                读.金额(v,loc,2,2)

    def 余额(self, *rows):
        import 清洗账表 as 清
        path = self.表('余额.xlsx', ['期间：2025.02-2025.04'], ['单位','编号','名称','维度','方向','期初','借','贷','方向','期末'], *rows)
        entry = {'类型':'余额表','工作表':'数据','表头末行':2,'辅助维度':['辅助记录'],
                 '列':dict(zip('公司 科目编码 科目名称 维度组合 期初方向 期初 借方 贷方 期末方向 期末'.split(),'ABCDEFGHIJ'))}
        layout = 清.载入版式(None,[path.name],{path.name:entry})[path.name]
        book = 读.读表(path,layout=layout)
        清.识别分户余额(book)
        return book

    def test_末尾合计与双方向不串户(self):
        try:
            book = self.余额(['甲','001','001\\支出','【渠道：直销】','贷',5,6,0,'借',1],
                          ['乙','001','支出','','借',3,0,0,'借',3],
                          ['甲','001\\支出科目合计','','','贷',5,6,0,'借',1],
                          ['【财务】','打印人：甲','打印日期：2025-06-20',None,None,None,None,None,None,'第1页，共1页'])
        except 读.输入错误 as e:
            self.fail(str(e))
        self.assertEqual(book.期间,'2025-02~2025-04')
        self.assertEqual(len(book.行),3)
        parent = next(r for r in book.行 if r.位置.行==5)
        self.assertEqual((parent.编码[3],parent.名称[4],parent.行类型,parent.金额),
                         ('001','支出','科目汇总',(-500,600,0,100)))

    def test_伪页脚与合计差异(self):
        detail = ['甲','001','支出','【门店：西】','借',3,4,0,'借',7]
        for bad in [['甲','001\\支出科目合计','','','借',3,5,0,'借',8],
                    ['【财务】','打印人：甲','打印日期：2025-06-20',None,None,None,22,None,None,'第1页，共1页'],
                    ['甲','001','支出','','平',2,5,0,'借',7]]:
            with self.assertRaisesRegex(读.输入错误, '第[34]行'):
                self.余额(detail,bad)

    def test_科目合计不能产生虚构辅助(self):
        import 清洗账表 as 清
        book = self.余额(['甲','001','支出','【门店：西】','借',3,4,0,'借',7],
                       ['甲','001\\支出科目合计','','','借',3,4,0,'借',7])
        self.assertFalse(book.行[0].原始组合)
        self.assertFalse(清.原始维度(book.行[0]))

    def test_同科目两条显式合计拒绝重复(self):
        row = ['甲','001\\支出科目合计','','','借',3,4,0,'借',7]
        with self.assertRaisesRegex(读.输入错误,'第4行'):
            self.余额(row,row)

    def 测试批次(self):
        item = {'编号':7,'科目编码':'001','科目名称':'福利','公司':'甲','可选':['组别','人员'],
                '已有规则':None,'证据':[{'表种':'序时账','期间':'2025-01','总行数':55,'维度':{
                    '组别':{'对象数':1,'行数':55,'借方':'50.00','贷方':'0.00','未覆盖借方':'5.00'}}}],
                '分录':[{'序号':str(i),'候选':{'组别':['','一组'],'人员':['',str(i)]},
                       '摘要':'发放','位置':str(i+9)} for i in range(1,56)]}
        (self.root/'待判断.json').write_text(json.dumps({'批次':'本轮','事项':[item]}),encoding='utf-8-sig')

    def test_摘要和按序号查证(self):
        self.测试批次()
        r = self.调用('--判断目录',self.root,'--查看判断')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertIn('未覆盖借方',r.stdout)
        self.assertIn('5.00',r.stdout)
        self.assertIn('一组',r.stdout)
        self.assertIn('55',r.stdout)
        self.assertLess(len(r.stdout),1600)
        r = self.调用('--判断目录',self.root,'--查看判断','--事项','7','--起始','51','--条数','3')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertEqual([v['序号'] for v in json.loads(r.stdout)['分录']],['51','52','53'])

    def test_不能把有组合原文佐证的编码并入名称(self):
        import 清洗账表 as 清
        fields = dict(zip('科目编码 科目名称 期初 借方 贷方 期末 客户'.split(),'ABCDEFG'))
        entry = {'类型':'余额表','列':fields,'辅助维度':['客户'],'工作表':'数据','表头末行':1,'公司标识':'乙'}
        p = self.表('附件.xlsx',list(fields)+['核算维度'],['009','外部',0,9,9,0,'003,门店','客户:003,门店'])
        plan = 清.载入版式(None,[p.name],{p.name:entry})[p.name]
        with self.assertRaisesRegex(读.输入错误,'H2.*维度组合'):
            读.读表(p,layout=plan)
        q = self.表('名称.xlsx',list(fields)+['备注'],['009','外部',0,9,9,0,'003,门店','其他文字'])
        self.assertEqual(读.读表(q,layout=plan).行[0].原列['客户'][1],'003,门店')

    def test_逐项简表分开列出证据和逐笔明细(self):
        self.测试批次()
        p = self.调用('--判断目录',self.root,'--查看判断','--简表','--事项','7','--起始','4','--条数','2')
        for term in ('序时账 2025-01','对象数 1','未覆盖借方 5.00','分录 4 ','分录 5 '):
            self.assertIn(term,p.stdout)
        self.assertNotIn('分录 6 ',p.stdout)

    def test_表尾总计独立发现重复加总但不拿小计当全表(self):
        path = self.root/'版式.json'
        def run(label):
            p = self.表(label+'.xlsx',['科目编号','科目名称','年初','借方','贷方','期末'],
                     ['1','货币',0,8,8,0],['1.1','货币-库存',0,8,8,0],[None,label,0,8,8,0])
            spec = '余额表|数据|1|科目编码=A 科目名称=B 期初=C 借方=D 贷方=E 期末=F 公司标识=甲 无辅助=是'
            plan = path.with_name(label+'.json')
            self.assertEqual(self.调用('--输入',p,'--生成版式',plan,'--确认',spec).returncode,0)
            return self.调用('--输入',p,'--版式方案',plan,'--判断目录',self.root/label,'--预检')
        r = run('总计')
        self.assertIn('第4行',r.stderr)
        self.assertIn('借方发生额',r.stderr)
        self.assertEqual(run('小计').returncode,0)

    def test_按独立列统计不把空白认作零(self):
        path = self.表('档案.xlsx',['编号','人员','单位','类别'],[1,'甲',None,0],[2,'乙','',3])
        r = self.调用('--输入',path,'--查标签','数据','B:D','2')
        self.assertEqual(r.returncode,0,r.stderr)
        for word in ('B 非空 2','C 非空 0','D 非空 2','D2=0'):
            self.assertIn(word,r.stdout)

    def test_原表同格与分列能逐笔比较(self):
        path = self.表('原表.xlsx',['编号','组合','人员','单位'],[1,'人员:03,甲;单位:一','03,甲','一'],[2,'人员:02,乙','乙',None])
        r = self.调用('--输入',path,'--查标签','数据','C:D','2','--对照组合','B')
        self.assertIn('完整相符 1 行',r.stdout)
        self.assertIn('不一致 1 行',r.stdout)
        self.assertIn('第3行',r.stdout)
        self.assertIn('标签与编码对应 1 行',r.stdout)

    def test_同格和分列名称有别保留真实列义(self):
        p = self.表('模拟.xlsx',['组合','器材','厂商'],['器材:002,全称','002,简称',''])
        r = self.调用('--输入',p,'--查标签','数据','B:C','2','--对照组合','A')
        self.assertIn('标签与编码对应 1 行',r.stdout)
        self.assertIn('不一致 1 行',r.stdout)

    def test_按确认列汇总区分空值和不同标签(self):
        path = self.表('样例.xlsx',['列','辅助'],[1,'【商铺：北】【组别：一】'],[2,None],[3,'组别:007,东'],[4,'【商铺：~】'])
        r = self.调用('--输入',path,'--查标签','数据','B','2')
        self.assertEqual(r.returncode,0,r.stderr)
        for word in ('组别 2 行','商铺 1 行','未填 1 行','占位 1 行','007','B2'):
            self.assertIn(word,r.stdout)

    def test_答复错批重复越界拒绝且可重交(self):
        self.测试批次()
        def 提交(*args):
            return self.调用('--判断目录',self.root,'--提交判断',*args)
        default = '7=组别:按成本归属'
        out = self.root/'判断.json'
        for args in [('旧批',default),('本轮',default,default),('本轮','7=错:错误'),
                     ('本轮',default,'7.56=人员:例外'),('本轮','7.2=人员:例外')]:
            self.assertNotEqual(提交(*args).returncode,0)
            self.assertFalse(out.exists())
        r = 提交('本轮',default,'7.3=人员:按受益人')
        self.assertEqual(r.returncode,0,r.stderr)
        answer = json.loads(out.read_text(encoding='utf-8-sig'))
        self.assertEqual(answer['选择']['7']['逐笔']['3']['维度'],'人员')
        self.assertNotEqual(提交('本轮',default).returncode,0)

    def test_成组答复不能覆盖重复编号(self):
        self.测试批次()
        p = self.root/'待判断.json'
        batch = json.loads(p.read_text(encoding='utf-8-sig'))
        batch['事项'].append(dict(batch['事项'][0],编号=8))
        目录2 = self.root/'组'
        目录2.mkdir()
        (目录2/p.name).write_text(json.dumps(batch),encoding='utf-8-sig')
        for ids,ok in [('7-8,8',False),('7-9',False),('7-8',True)]:
            r = self.调用('--判断目录',目录2,'--提交判断','本轮',ids+'=组别:成本归属')
            self.assertEqual(r.returncode==0,ok,r.stderr)

    def test_原表生成版式清洗回读和复用(self):
        path = self.表('凭证.xlsx', ['日期','科目编码','科目名称','摘要','借方','贷方','凭证号','辅助项'],
                      ['2025-02-01','001','001\\房租','租入','- 1,000.20',None,'0001','【片区：南】'],
                      ['2025-02-01','002','002\\租金','租入',None,'- 1,000.20','0001','【片区：北】'])
        spec = '序时账|数据|1|公司标识=甲 日期=A 科目编码=B 科目名称=C 摘要=D 借方=E 贷方=F 凭证号=G 维度组合=H'
        plan = self.root/'版式.json'
        r = self.调用('--输入',path,'--生成版式',plan,'--确认',spec)
        self.assertEqual(r.returncode,0,r.stderr)
        for name,flag,source in [('首跑','--版式方案',plan),('复跑','--复用方案',self.root/'首跑'/'已验证方案.json')]:
            output = self.root/(name+'成果')
            r = self.调用('--输入',path,flag,source,'--判断目录',self.root/name,'--输出目录',output,'--等待秒数','0')
            self.assertEqual(r.returncode,0,r.stderr)
            self.assertIn('原表 2 行，结果 2 行',r.stdout)
            self.assertIn('借方=E',r.stdout)
            wb = load_workbook(next(output.rglob('*序时账.xlsx')),read_only=True)
            try:
                rows = list(wb.active.values)
                self.assertEqual(rows[1][2:7],('0001','租入','001','房租',-1000.20))
                self.assertEqual([x[-1] for x in rows[1:]],['南','北'])
            finally:
                wb.close()

    def test_数量不能替代本币且方向不能错配(self):
        grid = [['期初余额','累计借方发生','累计贷方发生','期末余额'],
                ['本币','数量','本币','本币']]
        with self.assertRaises(读.输入错误):
            读.年度优先(grid,{'期初':0,'借方':1,'贷方':2,'期末':3},'','原表')
        with self.assertRaises(读.输入错误):
            读.年度优先([grid[0],['原币','本币','本币','本币']],
                    {'期初':0,'借方':1,'贷方':2,'期末':3},'','原表')

    def test_独立查回原件应识别被改金额(self):
        path = self.表('凭证.xlsx', ['日期','科目编码','科目名称','摘要','借方','贷方','凭证号','辅助项'],
                      ['2025-02-01','001','房租','租入',8,None,'0001','【片区：南】'],
                      ['2025-02-01','002','租金','租入',None,8,'0001','【片区：北】'])
        spec = '序时账|数据|1|公司标识=甲 日期=A 科目编码=B 科目名称=C 摘要=D 借方=E 贷方=F 凭证号=G 维度组合=H'
        plan = self.root/'版式.json'
        self.assertEqual(self.调用('--输入',path,'--生成版式',plan,'--确认',spec).returncode,0)
        output = self.root/'成品'
        r = self.调用('--输入',path,'--版式方案',plan,'--判断目录',self.root/'交接','--输出目录',output)
        self.assertEqual(r.returncode,0,r.stderr)
        def 核实(folder):
            return subprocess.run([sys.executable,'-B','-X','utf8',目录.parent/'tests'/'原件核验.py',
                                   self.root, plan, folder],capture_output=True,encoding='utf-8')
        first = 核实(output)
        self.assertEqual(first.returncode,0,first.stderr)
        changed = self.root/'差异'
        changed.mkdir()
        for f in output.rglob('*.xlsx'):
            wb = load_workbook(f)
            if wb.active.title=='序时账':
                wb.active['G2']=80
            wb.save(changed/f.name)
            wb.close()
        self.assertNotEqual(核实(changed).returncode,0)

    def test_十段本行对象不随其他记录改名(self):
        import 清洗账表 as 清
        row = 读.行(读.位置('模拟','表',3),('甲','0','0','101','0','0','0','P','0','0'),{8:'门店原名'},(20,0))
        self.assertEqual(清.项目名称(row,8),('P','门店原名'))

    def test_不重复替换组合字段中的原值(self):
        import 批量判断 as 批
        row = 读.行(读.位置('模拟','表',1),('0',)*10,{},(0,0),维度项={'原值':('','-')})
        self.assertEqual(批.候选列(row),{'原值':('','-')})
        row.维度项['原值']=('002','第二对象')
        self.assertEqual(批.候选列(row),{'原值':('002','第二对象')})

    def test_带金额的重复表头不应跳过(self):
        with self.assertRaisesRegex(读.输入错误,'第4行'):
            self.余额(['甲','001','支出','','借',3,4,0,'借',7],
                    ['甲','科目编码','支出','','借',3,4,0,'借',7])

    def test_同格名称含括号保留原值(self):
        self.assertEqual(读.拆维度('【分店：商场【新馆】】【货号：002,乙】','第3行'),
                         {'分店':('','商场【新馆】'),'货号':('002','乙')})

    def test_合计和明细不平时保留定位(self):
        with self.assertRaisesRegex(读.输入错误,'第4行'):
            self.余额(['甲','001','支出','【门店：西】','借',3,4,0,'借',7],
                    ['甲','001\\支出科目合计','','','借',3,5,0,'借',8])

    def test_独立复核逐行检查其他辅助即使主辅助不变(self):
        from 原件核验 import 对照
        path = self.表('凭证.xlsx',['日期','科目','名称','摘要','借方','贷方','凭证号','维度','收付类别','调整项目'],
                      ['2025-02-01','001','房租','租入',8,None,'0001',None,'经营支出',None],
                      ['2025-02-01','002','租金','租入',None,8,'0001',None,None,'应付增加'])
        spec = '序时账|数据|1|公司标识=甲 日期=A 科目编码=B 科目名称=C 摘要=D 借方=E 贷方=F 凭证号=G 维度组合=H +收付类别=I +调整项目=J'
        plan = self.root/'版式.json'
        out = self.root/'成品'
        self.assertEqual(self.调用('--输入',path,'--生成版式',plan,'--确认',spec).returncode,0)
        r = self.调用('--输入',path,'--版式方案',plan,'--判断目录',self.root/'交接','--输出目录',out,'--等待秒数','0')
        self.assertEqual(r.returncode,0,r.stderr)
        对照(self.root,plan,out)
        f = next(out.rglob('*序时账.xlsx'))
        wb = load_workbook(f)
        h = [c.value for c in wb.active[1]]
        wb.active.cell(3,h.index('调整项目名称')+1).value = None
        wb.save(f)
        wb.close()
        with self.assertRaisesRegex(ValueError,'调整项目'):
            对照(self.root,plan,out)

    def test_一次核实多事项(self):
        self.测试批次()
        path = self.root/'待判断.json'
        first = json.loads(path.read_text(encoding='utf-8-sig'))['事项'][0]
        path.write_text(json.dumps({'批次':'多项','事项':[dict(first,编号=n) for n in (7,9,10)]}),encoding='utf-8-sig')
        args = ('--判断目录',self.root,'--查看判断','--简表','--起始','2','--条数','1','--事项')
        p = self.调用(*args,'9-10,7')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual([v.split()[3] for v in p.stdout.splitlines() if v.startswith('批次')],['9','10','7'])
        self.assertEqual(p.stdout.count('分录 2 '),3)
        for bad in ('7-9','10-7','7,7','7.2'):
            r = self.调用(*args,bad)
            self.assertNotEqual(r.returncode,0)
            self.assertFalse(r.stdout)

    def test_一次按原行查多段区域(self):
        p = self.表('样本.xlsx',['编号','内容'],['001','西'],['002','南'],['003','北'])
        r = self.调用('--输入',p,'--查原值','数据','B4,A2:B2,B2')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertEqual([json.loads(row) for row in r.stdout.splitlines()],
                         [['数据',2,{'A':'001','B':'西'}],['数据',4,{'B':'北'}]])
        self.assertNotEqual(self.调用('--输入',p,'--查原值','数据','A1:A200,B222').returncode,0)

    def test_混合维度版式列明已选角色(self):
        p = self.表('表.xlsx',['科目','辅助','单元','年初','借方','贷方','期末','名称'],['01','项目:甲','研发',0,1,1,0,'存货'])
        spec = '余额表|数据|1|科目编码=A 科目名称=H 维度组合=B +单元=C 期初=D 借方=E 贷方=F 期末=G 公司标识=乙'
        r = self.调用('--输入',p,'--生成版式',self.root/'版式.json','--确认',spec)
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertIn('维度组合=B',r.stdout)
        self.assertIn('单元=C',r.stdout)
        self.assertIn('现金流量',r.stdout)

    def test_按位置和科目查回原件(self):
        p = self.表('样本.xlsx',['编号','内容'],['001','西'],['002','南'])
        for args in [('--查原值','数据','A2:B2'),('--查科目','数据','A','001')]:
            out = self.调用('--输入',p,*args)
            self.assertEqual(out.returncode,0,out.stderr)
            self.assertIn('西',out.stdout)
            self.assertNotIn('南',out.stdout)

    def test_对比应发现对象互换和少行(self):
        old = self.表('旧_序时账.xlsx',['科目','辅助'],['甲','东'],['甲','西'])
        new = self.表('新_序时账.xlsx',['科目','辅助'],['甲','西'])
        for p in (old,new):
            p.with_suffix('').mkdir()
            (p.with_suffix('')/p.name).write_bytes(p.read_bytes())
        out = self.调用('--对比成果',old.with_suffix(''),new.with_suffix(''))
        self.assertIn('B2',out.stdout)
        self.assertIn('A3',out.stdout)
        self.assertNotEqual(out.returncode,0)

    def test_上级多行不凭前缀推断汇总关系(self):
        import 清洗账表 as 清
        from types import SimpleNamespace
        rows = [读.行(读.位置('模拟','表',i),('甲','0','0',c,'0','0','0','0','0','0'),{},(0,0,0,0),
                    行类型='科目汇总',科目级次=i) for i,c in enumerate(('1','1','1.1'),1)]
        清.校验科目级次(SimpleNamespace(行=rows,期间=''))
        self.assertEqual([r.科目级次 for r in rows],[1,2,3])

    def test_十段仅在同户同角色有唯一原名时补齐(self):
        import 清洗账表 as 清
        row = 读.行(读.位置('模拟','表',3),('甲','0','0','101','0','0','0','P','0','0'),{},(20,0))
        self.assertEqual(清.项目名称(row,8,{('甲',8,'P'):'原名'}),('P','原名'))
        self.assertEqual(清.项目名称(row,8,{('乙',8,'P'):'其他'}),('P',''))

    def test_按字段核验列序变化和对象互换(self):
        from 原件核验 import 对齐字段
        old = [('编码','门店','片区'),('001','西','北'),('001','东','南')]
        new = [('编码','片区','门店'),('001','北','西'),('001','南','东')]
        self.assertEqual(对齐字段(old,new)['差异数'],0)
        new[1],new[2] = new[2],new[1]
        self.assertEqual(对齐字段(old,new)['差异数'],4)

    def test_结构简表展示不同方向及多标签和合计(self):
        p = self.表('列空格.xlsx',['编号','方向','其他','数额'],['甲','借','【组：一】',7],
                  ['乙','贷','【组：二】【街道：东】',8],['乙\\设备科目合计','贷',None,8])
        out = self.调用('--输入',self.root/'列*.xlsx','--查看结构','--简表','--扩展探查','--样例行数','1')
        self.assertEqual(out.returncode,0,out.stderr)
        for word in ('A=编号','B=借','B=贷','街道','乙\\设备科目合计'):
            self.assertIn(word,out.stdout)
        self.assertNotIn('"单元格"',out.stdout)
        self.表('列二.xlsx',['列'])
        out = self.调用('--输入',self.root/'列*.xlsx','--查看结构','--简表')
        self.assertNotEqual(out.returncode,0)
        self.assertIn('匹配到 2 份',out.stderr)

    def test_查询合计同时列明细不能误带相似编码(self):
        p = self.表('明细.xlsx',['编号'],['001'],['001\\甲科目合计'],['0010'])
        r = self.调用('--输入',p,'--查科目','数据','A','001')
        self.assertIn('甲科目合计',r.stdout)
        self.assertNotIn('0010',r.stdout)

    def test_标签自身带括号不改变原有分隔写法(self):
        self.assertEqual(读.拆维度('【旧标签】：门店；区域：东','原表'),
                         {'【旧标签】':('','门店'),'区域':('','东')})

    def test_多条空维度按金额定位汇总而非第一行(self):
        book = self.余额(['甲','001','支出','','借',1,1,0,'借',2],
                        ['甲','001','支出','组:南','借',2,4,0,'借',6],
                        ['甲','001','支出','','借',3,5,0,'借',8])
        self.assertEqual([(r.位置.行,r.金额) for r in book.行 if r.行类型=='科目汇总'],[(5,(300,500,0,800))])

    def test_已有判断不会因简表截断而改变选项(self):
        self.测试批次()
        r = self.调用('--判断目录',self.root,'--查看判断','--简表')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertIn('一组',r.stdout)
        self.assertIn('人员',r.stdout)
        self.assertIn('55',r.stdout)
