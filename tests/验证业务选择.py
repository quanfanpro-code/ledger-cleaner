"""合成反例。只核对业务结果和可观察的交接行为。"""
from pathlib import Path
import sys
import unittest
from dataclasses import replace

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import 读取账表 as R
import 清洗账表 as C
import 批量判断 as B
import 接入专用格式 as D


def 源(t, labels, code='Z9', i=2):
    return R.行(R.位置('模拟','业务',i), ('甲','0','0',code,*('0',)*6), {4:t}, (100,0),
               期间='2025-03',年份='2025',分列=True,确认维度=['辅助记录'],
               维度项={k:(str(n),k+'甲') for n,k in enumerate(labels.split(),1)})


def 表(rows, special=False, kind='序时账'):
    return R.表(kind,'模拟','业务',1,{'维度组合':1} if not special else {},rows,[],
               '2025-03~2025-03',[],'模拟',[] if special else None)


精确,_=C.载入规则(None)


def 规则(books,overrides=None):
    return C.账户规则(books,精确,overrides or {},C.一级科目资料(books),D.维度资料(books,{}),True)


def 实取(rows,extra=(),answers=None,kind='序时账'):
    books=[表(rows,kind=kind),*extra]
    rules,names=规则(books)
    D.应用辅助(books,{},rules,names)
    return C.准备输出(books,rules,names,C.辅助规则(books,rules),{})


class 业务测试(unittest.TestCase):
    def test_往来冲突不得被直接取值绕过(self):
        x=源('应收账款','客户 往来')
        x.往来冲突='同一对象冲突'
        with self.assertRaisesRegex(R.输入错误,'冲突'):
            实取([x])

    def test_自定义角色列及位置冲突(self):
        data={'表':{'类型':'序时账','工作表':'明细','表头末行':1,'列':{'部门':'F'},
                   '辅助维度':['部门'],'扩展辅助':{'报销用途':{'名称':'H','编码':'G','角色':'费用性质'}}}}
        try:
            plan=C.载入版式(None,['表'],data)['表']
        except R.输入错误 as exc:
            self.fail(str(exc))
        r=源('管理费用','')
        cells={'F':'运营','G':'01','H':'印刷费'}
        def 读(k):
            return cells.get(chr(65+plan['列'][k]),'') if k in plan['列'] else ''
        R.记下确认维度(r,plan,读,读)
        self.assertEqual(实取([r])[0]['序时账'][0][8:10],('01','印刷费'))
        data['表']['扩展辅助']['报销用途']['名称']='F'
        with self.assertRaises(R.输入错误):
            C.载入版式(None,['表'],data)

    def test_有一级编码才按路径补名称(self):
        x=源(r'5001.03\制造费用\折旧费','部门','5001.03')
        x.一级编码='5001'
        self.assertEqual(C.一级科目资料([表([x])]).get('5001'),'制造费用')
        y=源('5001.02-销售费用-宣传费','部门','5001.02')
        y.一级编码='5001'
        self.assertNotIn('5001',C.一级科目资料([表([x,y])]))

    def test_组合与独立列冲突不能静默替换(self):
        x=源('应收账款','客户')
        x.原列={'客户':('B','不同对象')}
        with self.assertRaisesRegex(R.输入错误,'冲突'):
            实取([x])

    def test_配套维度不能遮住原组合(self):
        from unittest.mock import patch
        x=源('管理费用','费用性质')
        other=replace(x,辅助记录=('部门','5001','甲'),维度项={})
        bs=[表([x])]
        with patch.object(D,'匹配流水',return_value={id(x):[other]}):
            D.标注配套候选(bs[0],表([other]))
        self.assertEqual(规则(bs)[0]['甲','Z9'][0],'费用性质')

    def test_科目明细有供应商时通用往来核实供应商(self):
        fields={'客户':'甲客','供应商':'乙商','往来':'甲客'}
        val=lambda k:fields.get(k,'')
        self.assertIn('冲突',R.分列往来('其他应收款-供应商-押金',val,val,'例')[2])
        self.assertIn('冲突',R.分列往来('应收账款-供应商-押金',val,val,'例')[2])

    def test_列义和合并表头(self):
        from 辅助选择 import 角色名
        for label,expected in [('辅助核算（客户）名称','客户'),('核算项目-供应商编码','供应商'),
                               ('供应商/名称','供应商'),('Vendor_Code','供应商'),('收入成本项目编号','收入成本项目'),
                               ('对方银行账号','对方银行账户'),('借款银行账号','借款账户'),
                               ('客户类别编码','客户类别'),('辅助核算03名称','辅助核算03名称')]:
            with self.subTest(label=label):
                self.assertEqual(角色名(label),expected)
        for label in ('客户经理','客户存款账户','合同/客户/名称','辅助核算（客户经理）名称'):
            self.assertNotEqual(角色名(label),'客户')

    def test_科目优先级不能受编码影响(self):
        cases=[('应付账款','客户 供应商 部门','供应商'),('其他应付款-职员','项目 职员','职员'),
               ('主营业务成本-服务','部门 收入成本项目 业务项目','收入成本项目'),
               ('应交税费-应交增值税-进项税额转出','税率 转出原因','转出原因'),
               ('应交税费-应交增值税-进项税额','增值税项目 税率','税率'),
               ('长期借款','借款合同 借款银行账号 贷款银行','借款银行账号'),
               ('管理费用-差旅费','职工 出差人员 费用性质','费用性质'),
               ('应付职工薪酬-社保','职工 缴费机构','缴费机构'),
               ('财务费用-利息支出','利息类别 银行账户','利息类别'),
               ('财务费用-手续费','利息类别 银行账户','银行账户')]
        for title,labels,want in cases:
            for code in ('001.02','000011','1101000023'):
                row=源(title,labels,code)
                with self.subTest(title=title,code=code):
                    self.assertEqual(实取([row])[0]['序时账'][0][8:10],row.维度项[want])

    def test_跨月同一套账不按同码串公司(self):
        a=源('自设科目','甲分类 部门')
        b=replace(源('自设科目','客户 部门',i=3),编码=('乙',*a.编码[1:]))
        self.assertEqual([r[9] for r in 实取([a,b])[0]['序时账']],['甲分类甲','客户甲'])
