"""独立复核回归。使用虚构账表检验对象、金额和交接。"""
import unittest
from dataclasses import replace
from 验证业务选择 import 源, 表, 规则, 实取, B, C, D, R


class 辅助证据(unittest.TestCase):
    def test_同码不同公司互不补全(self):
        x=源('其他应收款-供应商-押金','供应商 客户')
        y=replace(源('押金','供应商 客户',i=3),编码=('乙',*x.编码[1:]))
        for rows in ([y],[x,y],[y,x]):
            bs=[表(rows)]
            rs,ns,_=规则(bs)
            items=B.汇集疑点(bs,rs,ns,2)
            self.assertEqual([(i['公司'],i['科目名称']) for i in items],[('乙','押金')])

    def test_独立一级和路径一致(self):
        x=replace(源('办公费','部门 费用项目'),一级科目='管理费用',一级编码='Z')
        x.维度项['费用项目']=('F','办公费')
        for title in ('办公费','管理费用.办公费','管理费用：办公费','管理费用/办公费'):
            r=replace(x,名称={4:title})
            self.assertEqual(实取([r])[1]['序时账'][0][7],'部门')
        self.assertEqual(C.科目路径('','税率-3.5%')[-1],'3.5%')

    def test_单格多维不能吞掉后续对象(self):
        for split in ('；','|','\n'):
            got=R.拆维度('部门:D,运营'+split+'费用项目:F,文具','位置')
            self.assertEqual(got,{'部门':('D','运营'),'费用项目':('F','文具')})
        self.assertEqual(R.拆维度('名称:甲|乙','位置')['名称'][1],'甲|乙')

    def test_银行配对不受另列干扰(self):
        for labels in ('','部门'):
            x=源('银行存款',labels)
            x.原列={'银行':('','甲银行'),'银行账号':('007','007')}
            self.assertEqual(实取([x])[0]['序时账'][0][8:10],('007','甲银行 007'))

    def test_合同独立列按用途参与(self):
        x=源('租赁负债','部门')
        x.原列={'合同编码':('HT09','')}
        self.assertEqual(实取([x])[0]['序时账'][0][8],'HT09')

    def test_业务复合词不是角色声明(self):
        for title,want in [('应付账款-客户运营外包','供应商'),('应收账款-供应商平台服务','客户'),
                           ('其他应收款-供应商-押金','供应商'),('长期应付款-供应商-设备','供应商')]:
            x=源(title,'客户 供应商 合同')
            self.assertEqual(实取([x])[1]['序时账'][0][7],want)

    def test_重复分类不挡住业务对象(self):
        for title,label,other in [('管理费用-差旅费','费用项目','部门'),('销售费用-咨询费','收支项目','项目'),
                                  ('主营业务收入-学费','业务性质','班级'),('主营业务成本-运输费','业务性质','运单')]:
            x=源(title,label+' '+other)
            x.维度项[label]=('A',title.split('-')[-1])
            self.assertEqual(实取([x])[1]['序时账'][0][7],other)

    def test_经办人不是受益人(self):
        for title,want in [('研发支出-职工薪酬-工资','研发课题'),('管理费用-差旅费','费用项目'),
                           ('其他应付款-代扣个人所得税','往来')]:
            x=源(title,'经办人 '+want)
            self.assertEqual(实取([x])[1]['序时账'][0][7],want)

    def test_证据不足保留并列(self):
        for title,labels in [('主营业务收入-产品设计服务','产品 客户 合同'),('使用权资产','合同 资产卡片'),
                             ('研发支出-费用化支出','项目 费用项目'),('管理费用','收支项目 报销用途')]:
            x=源(title,labels)
            self.assertEqual(set(B.行候选(x,None,title)),set(labels.split()))

    def test_合同名不推定贷款行(self):
        x=源('短期借款','贷款行 合同名称','A')
        y=源('应付利息-借款','合同名称','B',3)
        x.维度项['合同名称']=y.维度项['合同名称']=('','普通流动资金合同')
        self.assertNotEqual(实取([x,y])[0]['序时账'][1][9],'贷款行甲')
        x.合同=y.合同='H1'
        y.维度项={'部门':('D','采购')}
        self.assertEqual(实取([x,y])[0]['序时账'][1][9],'贷款行甲')

    def test_配套顺序及实配金额(self):
        for names in [('其他','交通费'),('交通费','其他')]:
            x=源('管理费用','')
            x.配套候选={'部门':('D','甲部'),'费用项目':('F',names[0])}
            x.配套证据=tuple(('费用项目','F',n,(10,0)) for n in names)
            bs=[表([x])]
            rs,ns,_=规则(bs)
            items=B.汇集疑点(bs,rs,ns,2)
            self.assertEqual(len(items),1)
            self.assertEqual(items[0]['证据'][0]['维度']['费用项目']['借方'],'0.20')

    def test_同组分录允许相反答案且可复用(self):
        rows=[replace(源('其他应付款','客户 供应商',i=i),摘要=s) for i,s in [(2,'退给购方'),(3,'退给供方')]]
        bs=[表(rows)]
        rs,ns,_=规则(bs)
        item,=B.汇集疑点(bs,rs,ns,2)
        self.assertEqual([x['摘要'] for x in item['分录']],['退给购方','退给供方'])
        reply={'维度':'客户','依据':'购方押金','逐笔':{'2':{'维度':'供应商','依据':'供方押金'}}}
        rs[B._事项键(item)]=B.解析答复(item,reply,False)
        saved=B.已验证方案([], [item],rs)['判断']
        next_rules,_,_=规则(bs)
        self.assertFalse(B.复用判断([item],saved,next_rules))
        for rules in (rs,next_rules):
            self.assertEqual([B.行有效规则(x,rules)[0] for x in rows],['客户','供应商'])
        with self.assertRaises(R.输入错误):
            B.解析答复(item,dict(reply,逐笔={'3':reply['逐笔']['2']}),False)

    def test_上下级显示编码不能重复拼接(self):
        x=replace(源(r'Z9\银行存款','银行账户 部门'),一级编码='Z9',一级科目=r'Z9\银行存款')
        self.assertEqual(实取([x])[1]['序时账'][0][7],'银行账户')

    def test_同合同唯一确定时不再请求无效选择(self):
        x=replace(源('长期借款','贷款行','A'),合同='CT')
        y=replace(源('应付利息-借款','部门 合同编号','B',3),合同='CT')
        y.维度项['合同编号']=('CT','合同甲')
        bs=[表([x,y])]
        rs,ns,_=规则(bs)
        self.assertFalse(B.汇集疑点(bs,rs,ns,2))
        self.assertEqual(实取([x,y])[1]['序时账'][1][7],'贷款银行')

    def test_独立余额同一行带明细也应保留(self):
        base=replace(源('管理费用','部门 费用类别'),金额=(0,100,0,100),行类型='科目汇总',科目级次=1)
        book=表([base],kind='余额表')
        book.控制合计=base.金额
        rs,ns,cat=规则([book])
        out=C.准备输出([book],rs,ns,C.辅助规则([book],rs,cat),{})
        self.assertEqual([r[3] for r in out[0]['余额表']],[None,'费用类别甲'])

    def test_陌生项目不能靠后缀排除(self):
        x=源('管理费用','实报项目 支出项目 部门')
        self.assertEqual(set(B.行候选(x,None,'管理费用')),set(x.维度项))
        x.辅助角色={'实报项目':'费用性质','支出项目':'预算项'}
        self.assertEqual(B.行候选(x,None,'管理费用'),('实报项目',))

    def test_连写的费用明细仍能识别重复(self):
        x=源('管理费用办公费','费用项目 部门')
        x.维度项['费用项目']=('X','办公费')
        self.assertEqual(B.行候选(x,None,x.名称[4]),('部门',))

    def test_分项证据列明覆盖金额与原额(self):
        x=源('其他支出','')
        x.配套候选={'方案':('P','方案甲'),'片区':('F','南区')}
        x.配套证据=(('方案','P','方案甲',(25,0)),('片区','F','南区',(100,0)))
        bs=[表([x])]
        rs,ns,_=规则(bs)
        item,=B.汇集疑点(bs,rs,ns,2)
        stats=item['证据'][0]['维度']['方案']
        self.assertEqual((stats['借方'],stats['对应分录借方']),('0.25','1.00'))
        self.assertEqual(stats['未覆盖借方'],'0.75')

    def test_同一行辅助类型与实取角色分别记录(self):
        row=replace(源('管理费用','费用性质'),辅助记录=('部门','甲','行政部'),金额=(0,100,0,100),行类型='辅助明细')
        out=实取([row],kind='余额表')
        self.assertEqual(out[1]['余额表'][0][7:10],('费用性质','1','费用性质甲'))

    def test_配套多贷款行不得用首行补利息(self):
        x=replace(源('长期借款','','A'),合同='CT')
        x.配套候选={'贷款行':('A','甲银行')}
        x.配套证据=(('贷款行','A','甲银行',(50,0)),('贷款行','B','乙银行',(50,0)))
        y=replace(源('应付利息-借款','部门','B',3),合同='CT')
        规则([表([x,y])])
        self.assertFalse(y.本金匹配 and y.本金匹配[1])

    def test_配套多合同不按首个编号补银行(self):
        x=源('短期借款','贷款行')
        x.配套候选={'合同':('P','租约'),'贷款行':('A','甲银行')}
        x.配套证据=(('合同','P','租约',(60,0)),('合同','Q','租约',(40,0)))
        with self.assertRaises(R.输入错误):
            B.合同标识(x)

    def test_研发人员和课题都有实际意义(self):
        x=源('研发支出-职工薪酬','研发课题 职员 经办人')
        self.assertEqual(set(B.行候选(x,None,x.名称[4])),{'研发课题','职员'})
