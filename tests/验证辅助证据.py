"""独立复核回归。使用虚构账表检验对象、金额和交接。"""
import unittest
from dataclasses import replace
from 验证业务选择 import 源, 表, 规则, 实取, B, C, D, R


class 辅助证据(unittest.TestCase):
    def test_独立一级和路径一致(self):
        x=replace(源('办公费','部门 费用项目'),一级科目='管理费用',一级编码='Z')
        x.维度项['费用项目']=('F','办公费')
        for title in ('办公费','管理费用.办公费','管理费用：办公费','管理费用/办公费'):
            r=replace(x,名称={4:title})
            self.assertEqual(实取([r])[1]['序时账'][0][7],'费用项目')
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

    def test_上下级显示编码不能重复拼接(self):
        x=replace(源(r'Z9\银行存款','银行账户 部门'),一级编码='Z9',一级科目=r'Z9\银行存款')
        self.assertEqual(实取([x])[1]['序时账'][0][7],'银行账户')

    def test_独立余额同一行带明细也应保留(self):
        base=replace(源('管理费用','部门 费用类别'),金额=(0,100,0,100),行类型='科目汇总',科目级次=1)
        book=表([base],kind='余额表')
        book.控制合计=base.金额
        rs,ns=规则([book])
        out=C.准备输出([book],rs,ns,C.辅助规则([book],rs),{})
        self.assertEqual([r[3] for r in out[0]['余额表']],[None,'费用类别甲'])


    def test_同一角色两表别名仍按原值(self):
        x=源('应收账款','客户 部门')
        y=replace(源('应收账款','客户档案 部门',i=3),金额=(0,100,0,100))
        bs=[表([x]),表([y],kind='余额表')]
        rules,_=规则(bs)
        get=C.辅助规则(bs,rules)
        self.assertEqual(get(x)[:2],x.维度项['客户'])
        self.assertEqual(get(y)[:2],y.维度项['客户档案'])

    def test_相同角色两列不逐行换(self):
        x=源('管理费用','差旅项目 办公项目')
        y=源('管理费用','办公项目',i=3)
        z=源('管理费用','差旅项目',i=4)
        w=源('管理费用','办公项目',i=5)
        for row in [x,y,z,w]:
            row.辅助角色={'差旅项目':'费用性质','办公项目':'费用性质'}
        bs=[表([x,y,z,w])]
        rules,_=规则(bs)
        get=C.辅助规则(bs,rules)
        self.assertEqual(get(x)[:2],x.维度项['办公项目'])
        self.assertEqual(get(z)[:2],('',''))

    def test_相同合同不从其他分录补对象(self):
        a=源('长期借款','贷款行 借款合同')
        b=源('应付利息-长期借款','借款合同','012',3)
        a.合同=b.合同='002'
        b.维度项['借款合同']=a.维度项['借款合同']
        self.assertEqual(实取([a,b])[0]['序时账'][1][8:10],b.维度项['借款合同'])

    def test_数量按原行去重(self):
        x=源('自定义','项目')
        y=源('自定义','客户',i=3)
        z=源('自定义','客户',i=4)
        self.assertEqual(规则([表([x,x,x,y,z])])[0]['甲','Z9'][0],'客户')
