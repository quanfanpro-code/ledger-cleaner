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
    C.标注实有维度(books)
    return C.账户规则(books,精确,overrides or {},C.一级科目资料(books),D.维度资料(books,{}),True)


def 实取(rows,extra=(),answers=None,kind='序时账'):
    books=[表(rows,kind=kind),*extra]
    rules,names,cat=规则(books)
    for item in B.汇集疑点(books,rules,names,2):
        if answers and item['科目编码'] in answers:
            label=answers[item['科目编码']]
            assert label in item['可选']
            rules[B._事项键(item)]=(label,'维度:'+label,'本批决定')
    D.应用辅助(books,{},rules,names)
    return C.准备输出(books,rules,names,C.辅助规则(books,rules,cat),{})


class 业务测试(unittest.TestCase):
    def test_编码顺序和入口不改变明确身份(self):
        cases=[
            ('管理费用','部门 费用项目 人员档案','费用项目'),
            ('销售费用','营销项目 收支项目 客户','收支项目'),
            ('应付职工薪酬','薪资项目 部门 员工','薪资项目'),
            ('其他应付款-员工-费用报销','供应商 个人','个人'),
            ('其他应收款-供应商-保证金','客户 供应商','供应商'),
            ('其他应付款-客户-租赁押金','客户 供应商','客户'),
            ('银行存款','银行账户 客户','银行账户'),
            ('长期借款','贷款银行 供应商','贷款银行'),
            ('应付利息-借款','贷款银行 客户','贷款银行'),
            ('长期股权投资','被投资单位 客商','被投资单位'),
            ('股本','股东 供应商','股东'),
            ('应交税费-房产税','不动产地址 项目','不动产地址'),
            ('固定资产-机器设备','资产卡片 部门','资产卡片'),
            ('研发支出','费用项目 研发课题','研发课题'),
            ('开发成本','合同 开发项目 供应商','开发项目'),
            ('主营业务成本','部门 业务性质','业务性质'),
            ('主营业务收入-产品销售','产品 项目','产品'),
            ('生产成本-直接材料','生产订单 物料','生产订单'),
            ('管理费用-差旅费','费用项目 出差人员','出差人员'),
            ('租赁负债','出租方 租赁合同','租赁合同'),
            ('投资性房地产','资产卡片 开发项目','资产卡片'),
        ]
        for name,labels,want in cases:
            for title,seq in ((name,labels),('Z9\\'+name.replace('-','\\'),' '.join(reversed(labels.split())))):
                with self.subTest(title=title):
                    x=源(title,seq)
                    if '营销项目' in x.维度项:
                        # 已确认的项目和未经解释的陌生维度分别验证。
                        x.辅助角色={'营销项目':'项目'}
                    rs,ns,cat=规则([表([x])])
                    self.assertEqual(B.行候选(x,rs['Z9'],title),(want,))
                    self.assertEqual(C.辅助规则([表([x])],rs,cat)(x)[:2],x.维度项[want])
                    rows=[replace(x,辅助记录=(k,*v),维度项={},行类型='辅助明细',金额=(0,100,0,100))
                          for k,v in x.维度项.items()]
                    bs=[表(rows,True,'余额表')]
                    rs,ns,_=规则(bs)
                    self.assertEqual(D.余额维度选择(bs,rs,ns)['甲','Z9'][0],want)

    def test_精确规则与同名不同编码(self):
        for code,(title,*_) in 精确.items():
            with self.subTest(code=code):
                r=源(title,'部门 项目',code)
                other=源(title,'部门 项目','ALT')
                rs,ns,_=规则([表([r,other])])
                self.assertEqual(B.行候选(r,rs[code],title),B.行候选(other,rs['ALT'],title))
                for role in ('客户','供应商'):
                    if role in title:
                        pair=源(title,'客户 供应商',code)
                        self.assertEqual(B.行候选(pair,rs[code],title),(role,))

    def test_不把重复明细当作新增性质(self):
        x=源('管理费用-办公费-纸张费','部门 支出类别')
        x.维度项['支出类别']=('A','纸张费')
        self.assertEqual(实取([x])[1]['序时账'][0][7],'部门')

    def test_全称简称前缀(self):
        self.assertEqual([v[7] for v in 实取([源('押金','客户 供应商'),
            源('Z9\\其他应付款\\客户\\押金','供应商 客户',i=3)])[1]['序时账']],['客户','客户'])

    def test_混合入口保留判断(self):
        q=replace(源('原材料','','M'),金额=(0,100,0,100),行类型='科目汇总',确认维度=[])
        out=实取([源('未知','场馆 部门')],[表([q],True,'余额表')],{'Z9':'场馆'})
        self.assertEqual(out[1]['序时账'][0][7:10],('场馆','1','场馆甲'))

    def test_分列利息合同冲突(self):
        rows=[]
        for code,t,l in [('A','长期借款','甲银行'),('B','应付利息-借款','乙银行')]:
            rows.append(replace(源(t,'',code),确认维度=['贷款银行'],贷款行=('',l),合同='合同一',
                                原列={'贷款银行':('',l),'合同编码':('合同一','')}))
        with self.assertRaisesRegex(R.输入错误,'合同'):
            实取(rows)
        rows[1].贷款行=('','')
        rows[1].原列={'合同编码':('合同一',''),'部门':('001','车间')}
        self.assertEqual(实取(rows)[0]['序时账'][1][9],'甲银行')

    def test_往来冲突不得被直接取值绕过(self):
        x=源('应收账款','客户 往来')
        x.往来冲突='同一对象冲突'
        with self.assertRaisesRegex(R.输入错误,'冲突'):
            实取([x])

    def test_十段不能将供应商认作贷款行(self):
        x=源('短期借款','')
        x.分列=False
        x.名称.update({8:'设备供应商',9:'某银行'})
        x.编码=(*x.编码[:7],'S1','B1','0')
        x.原始组合='.'.join(x.编码)
        self.assertNotEqual(C.贷款银行(x,{}),('S1','设备供应商'))

    def test_归并保留角色(self):
        rows=[replace(源('其他应付款','',i=i),维度项={k:('Y','共享名称')},金额=(0,100,0,100))
              for i,k in enumerate(('客户','供应商'),2)]
        self.assertEqual(len(实取(rows,kind='余额表')[0]['余额表']),2)

    def test_后续对象变化不得复用(self):
        rows=[源('展务','展馆 片区',i=i) for i in (2,3)]
        bs=[表(rows)]
        rs,ns,_=规则(bs)
        items=B.汇集疑点(bs,rs,ns,2)
        old=B.判断条件(items[0]) | {'选择':'展馆','依据':'模拟'}
        rows[1].维度项['片区']=('Q','远郊')
        new=B.汇集疑点(bs,rs,ns,2)
        self.assertEqual(B.复用判断(new,[old],rs),new)
        self.assertIn('推荐依据',new[0])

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

    def test_汇总行无辅助不继承明细(self):
        base=replace(源('应收账款',''),确认维度=['客户','部门'],原列={'客户':('',''),'部门':('','')},
                     金额=(0,100,0,100),行类型='科目汇总',科目级次=1)
        line=replace(base,位置=R.位置('模拟','业务',3),原列={'客户':('A','客户甲'),'部门':('Y','业务部')},
                     行类型='辅助明细',科目级次=None)
        bs=[表([base,line],kind='余额表')]
        rs,_,cat=规则(bs)
        self.assertEqual(C.辅助规则(bs,rs,cat)(base),('','',''))

    def test_歧义时不排除陌生标签(self):
        x=源('销售费用','部门 项目 方案类别')
        bs=[表([x])]
        rs,ns,_=规则(bs)
        self.assertEqual(set(B.汇集疑点(bs,rs,ns,2)[0]['可选']),set(x.维度项))

    def test_本批覆盖过宽偏好(self):
        x=源('管理费用-办公费','部门 费用类别','6602020101')
        bs=[表([x])]
        rs,_,cat=规则(bs,{'6602020101':['管理费用-办公费','费用细分','专用格式:费用类别']})
        self.assertEqual(C.辅助规则(bs,rs,cat)(x)[:2],x.维度项['费用类别'])

    def test_同名角色冲突须复核(self):
        x=源('应收账款','客户 供应商')
        x.维度项={'客户':('A','甲'),'供应商':('A','甲')}
        bs=[表([x])]
        rs,_,_=规则(bs)
        import 辅助复核 as A
        snaps=A.保存快照(bs,rs,C.原始维度,D.维度来源)
        trace=('模拟','业务',2,None,'甲','Z9',None,'供应商','A','甲',None,2)
        A.关联实取角色(snaps,{'序时账':[trace]},rs,D.维度来源)
        self.assertTrue(A.主辅助异常核查(snaps,D.维度来源))

    def test_贷款机构与普通项目区分(self):
        x=源('短期借款','客户 金融机构')
        x.维度项['金融机构']=('X','示例合作银行')
        self.assertEqual(实取([x])[0]['序时账'][0][9],'示例合作银行')
        x=源('应付利息-借款','')
        x.原始组合='.'.join(x.编码)
        x.编码=(*x.编码[:6],'P1',*x.编码[7:])
        x.名称[7]='住宅项目'
        self.assertEqual(实取([x])[0]['序时账'][0][9],'住宅项目')

    def test_有一级编码才按路径补名称(self):
        x=源(r'X413\制造费用\折旧费','部门','X413')
        x.一级编码='X'
        self.assertEqual(C.一级科目资料([表([x])]).get('X'),'制造费用')
        y=源('X412-销售费用-宣传费','部门','X412')
        y.一级编码='X'
        self.assertNotIn('X',C.一级科目资料([表([x,y])]))

    def test_独立余额识别批次角色(self):
        rows=[replace(源('销售费用',''),辅助记录=(k,'01','甲'),行类型='辅助明细',
                      金额=(0,100,0,100)) for k in ('费用承担者','开支内容')]
        for x in rows:
            x.辅助角色={'费用承担者':'部门','开支内容':'费用性质'}
        bs=[表(rows,True,'余额表')]
        rs,ns,_=规则(bs)
        self.assertEqual(D.余额维度选择(bs,rs,ns)['甲','Z9'][0],'开支内容')

    def test_相同原标签不同含义不混用(self):
        rows=[源('其他支出','综合 项目',i=i) for i in (2,3)]
        rows[0].辅助角色={'综合':'人员'}
        rows[1].辅助角色={'综合':'部门'}
        bs=[表(rows)]
        rs,ns,_=规则(bs)
        self.assertEqual(len(B.汇集疑点(bs,rs,ns,2)),2)

    def test_本批规则不覆盖往来身份(self):
        x=源('其他应收款-供应商-押金','客户 供应商')
        bs=[表([x])]
        rule={'Z9':[x.名称[4],'客户','专用格式:客户']}
        with self.assertRaisesRegex(R.输入错误,'冲突|不得'):
            rs,_,cat=规则(bs,rule)
            C.辅助规则(bs,rs,cat)(x)

    def test_合同与贷款行通过扩展辅助匹配(self):
        rows=[]
        for code,title,lender in [('A','长期借款','甲行'),('B','应付利息-借款','乙行')]:
            x=源(title,'',code)
            x.原列={'放款人':('',lender),'借据号':('CT','')}
            x.辅助角色={'放款人':'贷款行','借据号':'合同'}
            x.确认维度=list(x.原列)
            rows.append(x)
        with self.assertRaisesRegex(R.输入错误,'合同'):
            实取(rows)

    def test_封闭角色不能用宽泛标签替换(self):
        for name in ['其他应收款','其他应付款']:
            self.assertEqual(set(B.行候选(源(name,'客户 供应商'),None,name)),{'客户','供应商'})
        x=源('管理费用','部门 核算项目')
        self.assertEqual(set(B.行候选(x,None,'管理费用')),{'部门','核算项目'})

    def test_候选完整性不依赖第一笔(self):
        rows=[源('展务','展馆 片区',i=i) for i in (2,3)]
        rows[1].维度项['片区']=('N','新区')
        bs=[表(rows)]
        rs,ns,_=规则(bs)
        item=B.汇集疑点(bs,rs,ns,2)[0]
        self.assertEqual(item['证据'][0]['维度']['片区']['对象数'],2)
        self.assertIn('片区',item['推荐依据'])

    def test_多个真实往来不等于同角色冲突(self):
        fields={'客户':'甲客','供应商':'乙商'}
        val=lambda k:fields.get(k,'')
        _,_,conflict=R.分列往来('其他应付款',val,val,'例')
        x=源('其他应付款','客户 供应商')
        x.往来冲突=conflict
        self.assertEqual(实取([x],answers={'Z9':'客户'})[0]['序时账'][0][9],'客户甲')

    def test_组合与独立列冲突不能静默替换(self):
        x=源('应收账款','客户')
        x.原列={'客户':('B','不同对象')}
        with self.assertRaisesRegex(R.输入错误,'冲突'):
            实取([x])

    def test_真实合同可作为独立辅助(self):
        x=源('租赁负债','')
        x.确认维度=['部门','合同']
        x.原列={'合同':('T0','办公租赁'),'部门':('D','办公室')}
        self.assertEqual(实取([x])[0]['序时账'][0][8:10],('T0','办公租赁'))

    def test_辅助列不能只凭标签判断费用性质(self):
        x=源('管理费用','部门 收支项目')
        x.维度项['收支项目']=('Y','其他')
        self.assertEqual(set(B.行候选(x,None,'管理费用')),{'部门','收支项目'})

    def test_薪酬细分但项目与部门都有不能猜(self):
        x=源('开发间接费用-职工薪酬-工资','部门 项目')
        self.assertEqual(set(B.行候选(x,None,x.名称[4])),{'部门','项目'})

    def test_十段多个对象银行与账号组合(self):
        x=源('银行存款','')
        x.分列=False
        x.原始组合='甲.0.0.Z9.0.0.0.0.F.0'
        x.名称[9]='甲银行'
        x.编码=(*x.编码[:8],'F','0')
        self.assertEqual(实取([x])[0]['序时账'][0][8:10],('F','甲银行'))

    def test_专用与普通分列均复核实取(self):
        import 辅助复核 as A
        x=源('管理费用','费用项目 部门')
        bs=[表([x],True)]
        rs,_,_=规则(bs)
        snaps=A.保存快照(bs,rs,C.原始维度,D.维度来源)
        trace=('模拟','业务',2,None,'甲','Z9',None,'部门','2','部门甲',None,2)
        A.关联实取角色(snaps,{'序时账':[trace]},rs,D.维度来源)
        self.assertTrue(A.主辅助异常核查(snaps,D.维度来源))

    def test_只改分项也不能复用(self):
        x=源('策展','')
        x.配套候选={'片区':('R','中区'),'方案':('P','方案甲')}
        x.配套证据=(('片区','R','中区',(100,0)),('方案','P','方案甲',(100,0)))
        bs=[表([x])]
        rs,ns,_=规则(bs)
        item=B.汇集疑点(bs,rs,ns,2)[0]
        old=B.判断条件(item) | {'选择':'片区','依据':'模拟'}
        x.配套证据=(*x.配套证据,('片区','S','东区',(20,0)))
        new=B.汇集疑点(bs,rs,ns,2)
        self.assertEqual(B.复用判断(new,[old],rs),new)

    def test_合同唯一匹配的贷款行按本金复核(self):
        import 辅助复核 as A
        first=replace(源('长期借款','贷款行','A'),合同='一')
        second=replace(源('应付利息-借款','部门','B',3),合同='一')
        bs=[表([first,second])]
        rs,ns,cat=规则(bs)
        snaps=A.保存快照(bs,rs,C.原始维度,D.维度来源)
        out=C.准备输出(bs,rs,ns,C.辅助规则(bs,rs,cat),{})
        self.assertEqual(out[1]['序时账'][1][7:10],('贷款银行','1','贷款行甲'))
        A.关联实取角色(snaps,out[1],rs,D.维度来源)
        self.assertFalse(A.主辅助异常核查(snaps,D.维度来源))
        bad=out[1]['序时账'][1]
        A.关联实取角色(snaps,{'序时账':[out[1]['序时账'][0],(*bad[:9],'另一家',*bad[10:])]},rs,D.维度来源)
        self.assertTrue(A.主辅助异常核查(snaps,D.维度来源))

    def test_选过的独立余额不将已知性质再列待核(self):
        base=replace(源('管理费用',''),金额=(0,100,0,100),行类型='科目汇总',末级=True)
        other=[replace(base,辅助记录=(k,'X',k+'甲'),行类型='辅助明细') for k in ('费用性质','薪酬性质')]
        bs=[表([base,*other],True,'余额表')]
        rs,ns,_=规则(bs)
        D.应用辅助(bs,{},rs,ns)
        self.assertEqual([r.行类型 for r in bs[0].行],['科目汇总','辅助明细'])

    def test_配套维度不能遮住原组合(self):
        from unittest.mock import patch
        x=源('管理费用','费用性质')
        other=replace(x,辅助记录=('部门','X','甲'),维度项={})
        bs=[表([x])]
        with patch.object(D,'匹配流水',return_value={id(x):[other]}):
            D.标注配套候选(bs[0],表([other]))
        self.assertEqual(B.行候选(x,None,'管理费用'),('费用性质',))

    def test_科目明细有供应商时通用往来核实供应商(self):
        fields={'客户':'甲客','供应商':'乙商','往来':'甲客'}
        val=lambda k:fields.get(k,'')
        self.assertIn('冲突',R.分列往来('其他应收款-供应商-押金',val,val,'例')[2])
        self.assertIn('冲突',R.分列往来('应收账款-供应商-押金',val,val,'例')[2])
