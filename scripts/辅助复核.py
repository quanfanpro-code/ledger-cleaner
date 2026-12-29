"""应用辅助前的原始维度快照与成品主辅助取值核验，不反向引用清洗入口。"""

from collections import defaultdict

from 批量判断 import 行有效规则, _有效对, 合同标识
from 辅助选择 import 角色名

缺项展示词 = {'未列明辅助项目', '未列明项目', '未标明维度', '辅助维度待核'}
银行规则名 = {'银行账户（名称和账号）', '结算账户'}


def _组合标签(label):
    """原始全维中产品、存货类别为明确同义标签。"""
    return '产品' if label in ('产品', '存货类别') else label


def _角色键(label, 维度来源):
    source = 维度来源(label) if label else None
    if source == 8:
        for key, words in (('客户', ('客户',)), ('供应商', ('供应商',)),
                           ('个人', ('个人', '职员', '员工')), ('银行', ('银行', '贷款行', '金融机构'))):
            if any(w in label for w in words):
                return ('往来角色', key)
    return ('源', source) if source is not None else ('标签', label or '')



def 保存快照(books, rules, 取维度, 维度来源):
    """在应用辅助改写行类型、拆分行和金额前保存纯数据快照。"""
    snapshots = []
    本金 = defaultdict(set)
    利息 = []
    for book in books:
        if book.类别 != '序时账' and getattr(book, '补充核对', None) is not None:
            continue
        kind = book.类别
        items = []
        for row in book.行:
            company, code = row.编码[0], row.编码[3]
            rule = rules.get((company, code)) or rules.get(code)
            source = rule[1] if rule else None
            rule = 行有效规则(row, rules) or rule
            dims = {label: clean for label, pairs in 取维度(row).items()
                    if (clean := [(c or '', n or '') for c, n in pairs if _有效对((c, n))])}
            for label,c,n,_ in getattr(row,'配套证据',()):
                if _有效对((c,n)) and (c,n) not in dims.setdefault(label,[]):
                    dims[label].append((c,n))
            pos = row.位置
            items.append({
                '公司': company, '科目': code, '科目名称': row.名称.get(4, ''),
                '行类型': row.行类型 or '', 'dims': dims,
                '银行': bool(rule and (rule[0] in 银行规则名 or rule[1]=='维度:银行账户')),
                '真实维度组合': bool(getattr(row, '维度项', None)),
                '源键': (pos.文件, pos.页, pos.行),
                '期间': getattr(row, '期间', '') or book.期间 or '',
                '规则': tuple(rule) if rule else None,
                '位置全文': str(row.位置),
            })
            if source in ('loan','interest') and row.行类型 not in ('科目汇总','待核辅助'):
                contract = 合同标识(row)
                if not contract:
                    continue
                lenders = {pair for k,pairs in dims.items() if 角色名(row.辅助角色.get(k,k)) in ('贷款行','金融机构')
                           for pair in pairs if pair[1]}
                if source=='loan':
                    本金[company,contract].update(lenders)
                elif not lenders:
                    利息.append(((company,contract),items[-1]))
        snapshots.append({
            '类别': kind, '专用': False, '行': items,
        })
    for key,item in 利息:
        if len(本金[key])==1:
            item['本金贷款行'] = next(iter(本金[key]))
    return snapshots


def _清理组合(dims):
    """保留原始真实维度值（含名称恰似占位词的对象），仅合并同义标签并去重。"""
    result = {}
    for label, pairs in dims.items():
        bucket = result.setdefault(_组合标签(label), [])
        for c, n in pairs:
            if (c or n) and (c, n) not in bucket:
                bucket.append((c, n))
    return {label: pairs for label, pairs in result.items() if pairs}


def _是缺项名称(name):
    return not name or name in 缺项展示词 or name.endswith('未记录') or name.endswith('待核')


def 关联实取角色(snapshots, traces, rules, 维度来源):
    """按来源位置与生效规则，把成品 traces 的实取值关联回原始快照行，每行只关联一次。"""
    indexes = {}
    for kind, items in traces.items():
        idx = defaultdict(list)
        for t in items:
            if len(t) >= 12:
                idx[(t[0], t[1], t[2], t[4], t[5])].append(t)
        indexes[kind] = idx
    for book in snapshots:
        idx = indexes.get(book['类别'], {})
        for r in book['行']:
            key = (*r.get('源键', ()), r['公司'], r['科目'])
            cands = idx.get(key, []) if len(key) == 5 else []
            active = [t for t in cands if t[11] is not None]
            if active:
                cands = active
            r['实取维度'] = cands[0][7] if cands else None
            r['实取编码名称'] = (cands[0][8] or '', cands[0][9] or '') if cands else None


def 期望主辅助(dims, rule, 维度来源, 行类型=''):
    """独立从原始候选和生效规则提取应取编码名称；literal、无辅助、维度待核不混入。"""
    if not rule or len(rule) < 2 or 行类型 == '科目汇总':
        return None
    source = rule[1]
    if source in (None, '无辅助', '维度待核', 'literal', 'year', 'currency') or source == 5:
        return None
    if isinstance(source, str) and source.startswith('专用格式:'):
        return None

    def 有效对(pairs):
        seen = []
        for c, n in pairs:
            pair = (c or '', n or '')
            if (pair[0] or pair[1]) and pair not in seen:
                seen.append(pair)
        return seen

    label, pool = None, []
    if isinstance(source, str) and source.startswith('维度:'):
        label = source[3:]
        pool = 有效对(dims.get(label, ()))
    elif source in ('loan', 'interest'):
        found = [(k, 有效对(dims.get(k, ()))) for k in ('贷款行', '贷款银行', '借款银行') if dims.get(k)]
        if not found and dims.get('金融机构'):
            found = [('金融机构', 有效对(dims.get('金融机构', ())))]
        pairs = []
        for _, items in found:
            for pair in items:
                if pair not in pairs:
                    pairs.append(pair)
        labels = [k for k, items in found if items]
        if len(pairs) == 1 and labels:
            return pairs[0][0], pairs[0][1], labels[0]
        return None
    elif isinstance(source, int):
        labels = [k for k in dims if 维度来源(k) == source]
        preferred = {7: ('项目', '工程项目'), 8: ('往来单位', '客商', '往来对象', '客户'),
                     3: ('部门', '成本中心'), 6: ('产品', '物料', '商品')}.get(source, ())
        label = next((k for k in preferred if k in labels), labels[0] if len(labels) == 1 else None)
        pool = 有效对(dims.get(label, ())) if label else []
    else:
        return None
    if label and len(pool) == 1:
        return pool[0][0], pool[0][1], label
    return None


def _同对象(左, 右):
    return (左[0] or '') == (右[0] or '') and (左[1] or '') == (右[1] or '')


def _原维度文本(dims):
    clean = _清理组合(dims)
    if not clean:
        return '空项（无原始维度）'
    return '；'.join(f'{label}:{c},{n}' if c and n else f'{label}:{c or n}'
                     for label, pairs in sorted(clean.items()) for c, n in pairs)


def _直取银行账户(r):
    """普通维度组合中仅有唯一一对带真实编码名称的原始「银行账户」，无需银行映射换算。"""
    rule = r.get('规则') or ()
    if (len(rule) < 2 or r.get('行类型') in ('科目汇总', '待核辅助')
            or (r.get('银行') and not r.get('真实维度组合'))):
        return False
    source = rule[1]
    if source != 5 and rule[0] not in 银行规则名 and source != '维度:银行账户':
        return False
    dims = _清理组合(r.get('dims', {}))
    pairs = dims.get('银行账户', [])
    return (len(dims) == 1 and len(pairs) == 1 and bool(pairs[0][0])
            and bool(pairs[0][1]) and not _是缺项名称(pairs[0][1]))


def 主辅助异常核查(snapshots, 维度来源):
    """以实际 t[8:10] 为实取依据与独立应取值比对，只列有直接证据的漏取、错取、跨类替代。"""
    rows = []
    for book in snapshots:
        if book['专用']:
            continue
        for r in book['行']:
            rule = r.get('规则')
            if not rule or len(rule) < 2 or r.get('行类型') in ('科目汇总', '待核辅助'):
                continue
            source = rule[1]
            直取银行 = _直取银行账户(r)
            if (r.get('银行') or source in (5, 9) or rule[0] in 银行规则名) and not 直取银行:
                continue
            actual = r.get('实取编码名称')
            ac, an = (actual[0] or '', actual[1] or '') if actual is not None else ('', '')
            kind, code, name = book['类别'], r['科目'], r['科目名称']
            位置全文, dims = r['位置全文'], r.get('dims', {})
            期间 = r.get('期间', '')
            # 真实原名恰似占位词时按原名识别，不当作程序占位清空；实取只认实际 t[8:10]。
            原名称集 = {n for pairs in dims.values() for _, n in pairs if n}
            shown_an = '' if (_是缺项名称(an) and an not in 原名称集) else an
            actual_has = bool(ac or shown_an)
            expected = 期望主辅助(dims, rule, 维度来源, r.get('行类型', ''))
            if expected and expected[2]=='银行账号' and len(dims.get('银行',()))==1:
                number = expected[0] or expected[1]
                bank = dims['银行'][0][1]
                if bank and number:
                    from 读取账表 import 规范
                    shown = bank if 规范(bank).endswith(规范(number)) else f'{bank} {number}'
                    expected = number,shown,'银行账号'
            if r.get('本金贷款行'):
                expected = (*r['本金贷款行'],'贷款银行')
            if expected is None and 直取银行:
                expected = (*_清理组合(dims)['银行账户'][0], '银行账户')

            def 追加(类型, ec, en, 说明):
                rows.append((kind, r['公司'], code, name, 期间, 类型, ec, en, ac, an,
                             _原维度文本(dims), 位置全文, 说明))

            if expected is not None:
                ec, en, elabel = expected
                if not actual_has:
                    追加('有值漏取', ec, en, f'原表候选「{elabel}」有值，但实际输出主辅助为空')
                    continue
                actual_label = r.get('实取维度')
                if actual_label and actual_label != elabel and actual_label in dims and elabel in dims:
                    追加('跨类替代', ec, en, f'应取「{elabel}」，来源却是「{actual_label}」')
                    continue
                编码符合 = (str(ac) == str(ec)) if ec else not ac
                名称符合 = (str(shown_an) == str(en)) if en else True
                if (编码符合 and 名称符合
                        or (not ec and ac and 名称符合 and any('归并' in str(x) for x in rule))):
                    continue
                other = next((l for l, pairs in dims.items() if l != elabel
                              and any(_同对象(p, (ac, shown_an)) for p in pairs)
                              and _角色键(l, 维度来源) != _角色键(elabel, 维度来源)), None)
                if other:
                    追加('跨类替代', ec, en, f'规则要求「{elabel}」，实际取了另一类维度「{other}」的值')
                    continue
                if ec and not 编码符合:
                    追加('错误编码', ec, en, '原候选编码未保留或实际辅助编码与规则候选不一致')
                elif not ec and ac:
                    追加('错误编码', ec, en, '原候选无编码而实取新增编码，未见明确归并依据')
                else:
                    追加('错取', ec, en, '实取编码相同但名称与原表候选不一致' if 编码符合 else '实际辅助取值与原表候选不一致')
            elif actual_has and isinstance(source, int) and source != 5 or (
                    actual_has and isinstance(source, str) and source not in ('loan', 'interest')
                    and source not in ('无辅助', '维度待核', 'literal', 'year', 'currency')
                    and not source.startswith('专用格式:')):
                target_source = (维度来源(source[3:]) if isinstance(source, str) and source.startswith('维度:')
                                 else (source if isinstance(source, int) else None))
                if target_source is None:
                    continue
                if any(维度来源(l) == target_source
                       and any(_同对象(p, (ac, shown_an)) for p in pairs)
                       for l, pairs in dims.items()):
                    continue
                other = next((l for l, pairs in dims.items()
                              if 维度来源(l) != target_source and 维度来源(l) is not None
                              and any(_同对象(p, (ac, shown_an)) for p in pairs)), None)
                if other:
                    追加('跨类替代', '', '', f'本类候选无法唯一应取，实际取了另一类维度「{other}」的值')
    return rows


def 主辅助异常警示(rows):
    return [(r[0], r[11], r[2], f'主辅助异常：{r[5]}，应取 {r[6] or ""}/{r[7] or ""}，实取 {r[8] or ""}/{r[9] or ""}（{r[12]}）')
            for r in rows]
