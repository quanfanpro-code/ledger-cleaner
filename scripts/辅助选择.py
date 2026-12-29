"""所有入口按业务含义选原标签。段号只描述旧格式的数据位置。"""
import re
from functools import lru_cache
from 读取账表 import 规范, 输入错误


@lru_cache(maxsize=8192)
def 科目路径(code, title):
    text = str(title or '').strip()
    if code:
        text = re.sub(r'^'+re.escape(str(code))+r'(?=[\s\\／/＞>_－.．:：-])[\s\\／/＞>_－.．:：-]+','',text)
    # 数字之间的点可能属于利率，不能拆成上下级。
    text = re.sub(r'(?<!\d)[.．]|[.．](?!\d)|[：:]', '/', text)
    text = re.sub(r'^重分类[_－-]', '', text)
    return tuple(s.strip() for s in re.split(r'[\\／/＞>_－-]',text) if s.strip()) or ('',)


_同义 = {
    '费用性质':'收支项目 费用项目 支出类别 费用类别 费用明细 费用类型 报销项目 费项 开支项目 支出项目 收支类别 成本项目',
    '薪酬性质':'薪资项目 薪酬项目 工资项目 工资类别 薪酬类别 薪资类别 薪酬类型',
    '业务性质':'业务类型 业务类别 服务类型 服务类别 收入类别 业务品种 业务板块',
    '项目':'业务项目 工程项目 开发项目 工程 项目编号 工程名称 楼盘',
    '课题':'研发项目 研发课题 科研课题 科研项目',
    '合同':'合同编号 合同编码 合同名称 租赁合同 借款合同 贷款合同',
    '人员':'职工 个人 职员 员工 人员档案 员工档案 出差人员 报销人',
    '经办人':'流程经手人',
    '部门':'成本中心 组织部门 归属部门 部门档案 项目部',
    '客户':'往来客户 客户档案 购货方',
    '供应商':'供货商 往来供应商 供应商档案 供货方',
    '往来':'客商 往来单位 往来对象 单位 合作方 对方单位 内部单位 关联单位',
    '被投资单位':'投资对象 被投企业 被投资企业',
    '股东':'出资人 投资人 出资单位',
    '银行账户':'账户 账号 银行账号 存款账户 结算账户',
    '银行':'开户行 银行名称 银行名',
    '贷款行':'贷款银行 借款银行 贷款机构 贷款人',
    '金融机构':'金融机构名称',
    '资产':'固定资产 资产卡片 固定资产卡片 资产编号 资产名称 资产编码 无形资产',
    '房产':'房产地址 不动产地址 房产编号 房屋 房产单元 房屋地址 物业单元',
    '土地':'地块 宗地 地块编号 土地编号',
    '产品':'商品 存货 存货类别 品名 产成品 产品名称',
    '物料':'原材料 材料 物料基本信息 物料名称',
    '订单':'生产订单 工单 生产批次 批次',
    '税率':'税率档 增值税率',
    '税种':'税目 税费种类',
    '金融工具':'证券 债券 理财产品',
}
_角色 = {s:k for k,v in _同义.items() for s in (k,*v.split())}


@lru_cache(maxsize=1024)
def 角色名(label):
    key = 规范(label)
    if key in _角色:
        return _角色[key]
    # 未知的“某某项目”可能是预算分类，不能按工程项目直接取值。
    return key


def 已知角色(row,label):
    return label in row.辅助角色 or 规范(label) in _角色


def 明确往来(text):
    # “客户服务”描述业务，只有独立层级才能证明往来身份。
    return sorted({角色名(s) for s in 科目路径('',text)
                   if 角色名(s) in ('客户','供应商','人员')})


def 本户(table,scope):
    return table.get(scope,table.get(scope[1]))


def 判断键(company,code,labels,roles):
    # 真实角色不同的同名列不能共用一次判断。默认标签仍与原版交接键兼容。
    extra = tuple((k,角色名(roles[k])) for k in labels if k in roles and 角色名(roles[k])!=角色名(k))
    key = (company,code,tuple(labels))
    return (*key,extra) if extra else key


def 选择标签(labels, title, rule, values=None, roles=None, objects=None):
    labels = set(labels)
    if len(labels) < 2:
        return tuple(labels)
    roles = roles or {}
    by = {}
    for k in sorted(labels):
        by.setdefault(角色名(roles.get(k) or k),[]).append(k)
    path = 科目路径('',title)
    root, leaf = path[0], path[-1]
    text = ''.join(path)
    def pick(*groups):
        for group in groups:
            hits = tuple(k for role in group.split() for k in by.get(role,()))
            if hits:
                return hits
        return tuple(sorted(labels))

    source = rule[1] if rule else None
    if source in ('loan','interest') or root.startswith(('长期借款','短期借款','应付长期借款利息','应付短期借款利息')):
        return pick('贷款行','金融机构','银行')
    if root.startswith(('银行存款','其他货币资金')):
        return pick('银行账户','银行')
    if rule and rule[-1]=='本批提供规则':
        if isinstance(source,str) and source.startswith(('维度:','专用格式:')):
            target=source.split(':',1)[1]
            if target in labels:
                natural = 选择标签(labels,title,None,values,roles,objects)
                if len(natural)==1 and target not in natural and (
                        明确往来(title) or root.startswith(('长期股权投资','股本','实收资本'))):
                    raise 输入错误(f'本批指定「{target}」与科目「{title}」的明确对象「{natural[0]}」冲突。')
                return (target,)
        if source in (3,6,7,8):
            return pick({3:'部门',6:'产品 物料',7:'项目 课题',8:'往来 客户 供应商 人员'}[source])
    # 先判断能否提供新信息。只在整组对象都重复时排除分类，避免首行决定整组。
    paths = {规范(s) for s in path}
    expenses = ('管理费用','销售费用','财务费用','制造费用','开发间接费用','营业费用')
    for prefix in expenses:
        if root.startswith(prefix) and root!=prefix:
            paths.add(规范(root[len(prefix):]))
    redundant = set(by.get('经办人',()))
    for role in ('费用性质','业务性质','薪酬性质'):
        for k in by.get(role,()):
            pairs = (objects or {}).get(k) or [(values or {}).get(k,('',''))]
            if all(n and 规范(n) in paths for _,n in pairs):
                redundant.add(k)
            elif any(规范(n) in ('其他','其它','其他费用','未分类','未指定') for _,n in pairs):
                return pick()
    if redundant and labels-redundant:
        labels -= redundant
        by = {role:[k for k in group if k in labels] for role,group in by.items() if labels.intersection(group)}
        if len(labels)==1:
            return tuple(labels)

    if root.startswith(('长期股权投资','应收股利')):
        return pick('被投资单位','往来')
    if root.startswith(('实收资本','股本','应付股利')):
        return pick('股东','往来')
    if root.startswith(('租赁负债','长期应收','长期应付','使用权资产')):
        explicit = 明确往来(title)
        if explicit:
            return pick(' '.join(explicit),'往来')
        return pick('合同 资产 房产 往来 客户 供应商')
    if root.startswith(('固定资产','累计折旧','无形资产','累计摊销','投资性房地产','长期待摊')):
        return pick('资产 房产 土地','合同')
    if root.startswith(('应交税费','税金及附加','营业税金','所得税费用')):
        if '房产税' in text:
            return pick('房产 资产')
        if '土地' in text:
            return pick('土地','房产')
        if '增值税' in text and '%' not in text and '％' not in text:
            return pick('税率')
        return pick('税种') if len(path)==1 else pick()
    if root.startswith(('研发','科研')):
        return pick('课题 人员') if '课题' in by else pick()
    if root.startswith(('应付职工薪酬','职工薪酬')) or '职工薪酬' in path:
        if leaf.endswith(('薪酬','工资总额')):
            return pick('薪酬性质','费用性质','人员')
        return pick('人员')
    if root.startswith(('应收','应付','预收','预付','其他应收','其他应付','合同资产','合同负债','坏账准备','内部往来','往来')):
        explicit = 明确往来(title)
        if explicit:
            return pick(' '.join(explicit),'往来')
        if root.startswith(('应收账款','应收票据','预收','合同负债','合同资产')):
            return pick('客户','往来','人员 供应商')
        if root.startswith(('应付账款','应付票据','预付')):
            return pick('供应商','往来','人员 客户')
        return pick('客户 供应商 人员 往来 股东 被投资单位')
    if root.startswith(expenses):
        if '利息' in text or '手续费' in text:
            return pick('贷款行 银行账户','金融机构 银行','往来')
        if '差旅' in text:
            return pick('人员','费用性质')
        if len(path)==1 or leaf in ('其他','其他费用','明细','费用'):
            if all(k in roles or 规范(k) in _角色 for k in labels):
                return pick('费用性质','薪酬性质')
        return pick()
    if root.startswith(('开发成本','开发产品','在建工程','专项应付款')):
        return pick('项目','资产 房产')
    if root.startswith(('主营业务','其他业务','营业收入','营业成本')):
        if any(s.endswith(('工程','建造','房产','施工','房产销售')) for s in path):
            return pick('项目 房产','合同')
        if any(s.endswith(('商品','产品','材料','产品销售','商品销售','材料销售')) for s in path):
            return pick('产品 物料')
        if any(s.endswith(('租赁','租赁收入','租赁成本')) for s in path):
            return pick('房产 资产','合同')
        if len(path)==1 and set(by) <= {'业务性质','部门'}:
            return pick('业务性质')
        return pick()
    if root.startswith(('生产成本','辅助生产成本')):
        return pick('订单','产品','费用性质')
    if root.startswith(('存货','库存商品','发出商品','原材料','周转材料','在途物资','委托加工物资')):
        return pick('物料' if root.startswith(('原材料','在途物资')) else '产品','产品 物料')
    if any(s in text for s in ('金融资产','金融负债','权益工具','债券','债权投资')):
        return pick('金融工具')
    return pick()
