"""以不同列序、科目路径、月份、账套和缺值验证完整顺位。"""
import sys
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 验证业务选择 import 源,表,规则
import 清洗账表 as C
import 辅助选择 as A

class 优先级测试(unittest.TestCase):
    def test_按科目统一且缺行留空(self):
        x=源('财务费用-利息支出','银行账户 部门',i=2)
        y=源('财务费用-利息支出','费用类型 银行账户',i=3)
        y.期间='2025-08'
        books=[表([x,y])]
        rules,names=规则(books)
        choose=C.辅助规则(books,rules)
        self.assertEqual(choose(x)[:2],('',''))
        self.assertEqual(choose(y)[:2],y.维度项['费用类型'])
        self.assertEqual(规则([表([y,x])])[0],rules)

    def test_余额首选和数量并列(self):
        for name in ('自定义分类','主营业务收入'):
            x=源(name,'部门 业务项目 客户')
            y=源(name,'部门 业务项目',i=3)
            z=源(name,'客户 收入成本项目')
            z.金额=(0,0,0,0)
            books=[表([x,y]),表([z],kind='余额表')]
            rules,names=规则(books)
            choose=C.辅助规则(books,rules)
            self.assertEqual(choose(x)[:2],x.维度项['业务项目'] if name=='自定义分类' else ('',''))
            if name=='自定义分类':
                self.assertEqual(规则([表([x]),表([z],kind='余额表')])[0]['甲','Z9'][0],'客户')

    def test_全库可到达(self):
        self.assertEqual(len(A.顺位),166)
        self.assertEqual(len(set(v[0] for v in A.顺位.values())),82)
        for k,title in A.样例.items():
            with self.subTest(k=k):
                self.assertEqual(A.科目类别(title),k)

    def test_部门兜底和零(self):
        row=源('未分类','部门')
        row.维度项['自定义']=('0','')
        books=[表([row])]
        self.assertEqual(C.辅助规则(books,规则(books)[0])(row)[:2],('0',''))

    def test_费用与借款分开(self):
        for title,expected in [('财务费用/手续费','费用类型'),('短期借款','借款账号'),('银行存款','本方银行账号')]:
            r=源(title,'部门 借款账号 本方银行账号 费用类型')
            self.assertEqual(规则([表([r])])[0]['甲','Z9'][0],expected)

    def test_批量验收分开列示主辅助与其他差异(self):
        from 批量验收 import 比较
        h=('日期','凭证类型','凭证号','摘要','科目编码','科目名称','借方金额','贷方金额','辅助核算编码','辅助核算名称','一级编码','一级科目','期间','客户编码','客户名称')
        r=('2025',None,'1',None,'1','测试',9,0,'甲','原值',None,None,None,'01','乙')
        changed=(*r[:8],None,None,*r[10:])
        a=比较('序时账',[h,r],[h,changed],[])
        self.assertEqual(a['转为空白'],1)
        self.assertEqual(a['其他字段差异'],{})
        b=比较('序时账',[h,r],[h,(*r[:-1],'错')],[])
        self.assertEqual(b['其他字段差异'],{'客户名称':1})

    def test_同格辅助漏项和串项必须拦截(self):
        from 原表复核 import 核对同格
        for row in [('1','甲','2','丙'),('1','甲',None,None)]:
            with self.assertRaises(ValueError):
                核对同格('客户:1,甲；车辆:2,乙','测试',{'客户编码':0,'客户名称':1,'车辆编码':2,'车辆名称':3},row)
