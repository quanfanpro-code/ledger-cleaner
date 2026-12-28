"""应用辅助前的原始全维、单维金额与名称差异复核，不反向引用清洗入口。"""

import re
from collections import defaultdict
from decimal import Decimal

from 批量判断 import 行有效规则, _有效对

缺项展示词 = {'未列明辅助项目', '未列明项目', '未标明维度', '辅助维度待核'}
银行规则名 = {'银行账户（名称和账号）', '结算账户'}
分段字段 = ((3, '部门'), (5, '子科目'), (6, '产品'), (7, '项目'), (8, '往来'), (9, '银行'))
分段标签 = {label for _, label in 分段字段}


def _加(左, 右):
    return (左[0] + 右[0], 左[1] + 右[1])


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


def _主维度(dims, 辅助记录, 行类型, rule, 维度来源, 分列=()):
    """按规则与原始维度标签确定主角色；维度:指定标签只认本标签或成品分列同义映射。"""
    source = rule[1] if rule else None
    if 行类型 != '待核辅助' and source not in (None, '无辅助', '维度待核'):
        if isinstance(source, str) and source.startswith('维度:'):
            target = source[3:]
            if dims.get(target):
                return _角色键(target, 维度来源), target, dims[target][0]
            target_source = 维度来源(target)
            同义候选 = list(分列) + [(label, pairs[0]) for label, pairs in dims.items()
                                   if label in 分段标签 and pairs]
            if target_source is not None:
                for seg_label, pair in 同义候选:
                    if seg_label in 分段标签 and 维度来源(seg_label) == target_source and pair[0] and pair[1]:
                        return _角色键(target, 维度来源), target, pair
            return None, None, None
        candidates = [label for label in dims if 维度来源(label) == source]
        if source in ('loan', 'interest') and not candidates:
            candidates = [label for label in ('贷款行', '贷款银行', '借款银行', '金融机构') if label in dims]
        preferred = {7:('项目','工程项目'), 8:('往来单位','客商','往来对象','客户'),
                     3:('部门','成本中心'), 6:('产品','物料','商品'), 5:('银行账户','银行账号')}.get(source, ())
        label = next((k for k in preferred if k in candidates), candidates[0] if candidates else None)
        if label and dims.get(label):
            return _角色键(label, 维度来源), label, dims[label][0]
    if 辅助记录 and 辅助记录[0]:
        label, code, name = 辅助记录
        pair = next((p for p in dims.get(label, []) if p == (code or '', name or '')), (code or '', name or ''))
        return _角色键(label, 维度来源), label, pair
    return None, None, None


def 保存快照(books, rules, 取维度, 维度来源):
    """在应用辅助改写行类型、拆分行和金额前保存纯数据快照。"""
    专用代码 = {row.编码[3] for book in books if getattr(book, '补充核对', None) is not None for row in book.行}
    snapshots = []
    for book in books:
        kind = book.类别
        items = []
        for row in book.行:
            company, code = row.编码[0], row.编码[3]
            rule = rules.get((company, code)) or rules.get(code)
            rule = 行有效规则(row, rules, 专用代码) or rule
            dims = {label: clean for label, pairs in 取维度(row).items()
                    if (clean := [(c or '', n or '') for c, n in pairs if _有效对((c, n))])}
            分列 = [(label, (row.编码[seg - 1] if seg - 1 < len(row.编码) else '', row.名称.get(seg, '')))
                    for seg, label in 分段字段]
            role, main_label, pair = _主维度(dims, row.辅助记录, row.行类型, rule, 维度来源, 分列)
            if pair is None and rule and isinstance(rule[1], int) and row.行类型 != '科目汇总':
                seg = rule[1]
                raw_code = row.编码[seg - 1] if seg - 1 < len(row.编码) else ''
                token = '' if raw_code in ('', '0') else raw_code
                title = row.名称.get(seg, '') or (row.名称.get(9, '') if seg == 5 else '')
                if token or title:
                    role, main_label, pair = ('源', rule[1]), '', (token, title)
            if pair and not pair[0] and pair[1] in 缺项展示词:
                pair = None
            pos = row.位置
            items.append({
                '公司': company, '科目': code, '科目名称': row.名称.get(4, ''),
                '金额': tuple(row.金额) if kind == '序时账' else tuple(row.金额[1:3]),
                '行类型': row.行类型 or '', '末级': bool(row.末级),
                'dims': dims, '主角色': role, '主标签': main_label, '主对象': pair,
                '银行': bool(rule and rule[0] in 银行规则名),
                '真实维度组合': bool(getattr(row, '维度项', None)),
                '位置': f'{pos.文件}/{pos.页}第{pos.行}行',
                '源键': (pos.文件, pos.页, pos.行),
                '完整金额': tuple(row.金额),
                '期间': getattr(row, '期间', '') or book.期间 or '',
                '日期': str(getattr(row, '日期', '') or ''),
                '凭证类型': getattr(row, '类型', '') or '',
                '凭证': str(getattr(row, '凭证', '') or ''),
                '位置全文': str(row.位置),
                '规则': tuple(rule) if rule else None,
                '原始组合': getattr(row, '原始组合', '') or '',
                '分列': 分列,
                '辅助指定': getattr(row, '辅助指定', None),
            })
        snapshots.append({
            '类别': kind, '期间': book.期间 or '', '文件': book.文件,
            '专用': getattr(book, '补充核对', None) is not None, '行': items,
            '角色键': {label: _角色键(label, 维度来源) for item in items for label in item['dims']},
        })
    return snapshots


def _是余额明细(r):
    return r['行类型'] not in ('科目汇总', '') or bool(_清理组合(r['dims']))


def _余额选取(rows):
    """只看末级；同科目汇总明确非末级时忽略其子明细；有明细只取明细，无明细才取末级汇总。"""
    summaries = [r for r in rows if r['行类型'] == '科目汇总']
    if summaries and not any(r['末级'] for r in summaries):
        return []
    leaf = [r for r in rows if r['末级']]
    details = [r for r in leaf if _是余额明细(r)]
    return details if details else [r for r in leaf if r['行类型'] == '科目汇总']


def _清理组合(dims):
    """保留原始真实维度值（含名称恰似占位词的对象），仅合并同义标签并去重。"""
    result = {}
    for label, pairs in dims.items():
        bucket = result.setdefault(_组合标签(label), [])
        for c, n in pairs:
            if (c or n) and (c, n) not in bucket:
                bucket.append((c, n))
    return {label: pairs for label, pairs in result.items() if pairs}


def _全维显示(combo, name_map):
    if not combo:
        return '空项（无原始维度）'
    parts = []
    for label, kind, value in combo:
        names = [n for n in name_map.get((label, kind, value), ()) if n]
        title = sorted(names)[0] if names else ''
        parts.append(f'{label}:{value},{title}' if kind == '编码' and title else f'{label}:{value}')
    return '；'.join(parts)


def _位置汇总(locs):
    """来源全列不静默截断，过多时分行列示。"""
    ordered = sorted(set(locs))
    return '；'.join(ordered) if len(ordered) <= 8 else '\n'.join(ordered)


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
            rule = rules.get((r['公司'], r['科目'])) or rules.get(r['科目'])
            source = rule[1] if rule else None
            dims = r['dims']
            raw_pairs = [(label, pair) for label, pairs in dims.items() for pair in pairs]
            target = source[3:] if isinstance(source, str) and source.startswith('维度:') else None

            def 标签序(label):
                if target:
                    return (0 if label == target else 1, label)
                return (0 if 维度来源(label) == source else 1, label)

            def 追踪三元(t):
                code, name = t[8] or '', t[9] or ''
                matches = [(l, p) for l, p in raw_pairs if (code or name) and p == (code, name)]
                if not matches and code:
                    matches = [(l, p) for l, p in raw_pairs if p[0] == code]
                if not matches and name and not _是缺项名称(name):
                    matches = [(l, p) for l, p in raw_pairs if p[1] == name]
                if matches:
                    label, pair = min(matches, key=lambda x: 标签序(x[0]))
                    return _角色键(label, 维度来源), _组合标签(label), pair
                if code or (name and not _是缺项名称(name)):
                    compatible = [l for l in dims if 维度来源(l) == source]
                    if source in ('loan', 'interest'):
                        compatible = [l for l in dims if 维度来源(l) in (5, 8)]
                    label = target or (min(compatible, key=标签序) if compatible
                                       else (rule[0] if rule else ''))
                    return _角色键(label, 维度来源), _组合标签(label), (code, name)
                return ('空项', source), (rule[0] if rule else '主辅助'), None

            if cands:
                def 候选分(t):
                    tc, tn = t[8] or '', t[9] or ''
                    score = 0
                    if (tc or tn) and any(p == (tc, tn) for _, p in raw_pairs):
                        score += 4
                    elif tc and any(p[0] == tc for _, p in raw_pairs):
                        score += 3
                    if (r['行类型'] == '科目汇总') == (not tc and not tn):
                        score += 2
                    return score
                best = max(cands, key=候选分)
                rk, rl, obj = 追踪三元(best)
                r['实取编码名称'] = (best[8] or '', best[9] or '')
            else:
                obj = r.get('主对象')
                label = r.get('主标签') or (rule[0] if rule else '')
                rk = _角色键(label, 维度来源) if obj else ('空项', source)
                rl = _组合标签(label) if obj else (rule[0] if rule else '主辅助')
                r['实取编码名称'] = None
            r['实取角色键'], r['实取角色名'], r['实取对象'] = rk, rl, obj


def _名称差异(snapshots):
    by_code, by_name, by_cross = defaultdict(list), defaultdict(list), defaultdict(list)
    for book in snapshots:
        for r in book['行']:
            for label, pairs in r['dims'].items():
                role_key = book['角色键'][label]
                for c, n in pairs:
                    if not (c or n):
                        continue
                    item = (label, c, n, r['科目'], book['类别'], r['位置'], role_key)
                    if c and n:
                        by_code[(r['公司'], role_key, c)].append(item)
                        by_name[(r['公司'], role_key, n)].append(item)
                    if c:
                        by_cross[(r['公司'], c)].append(item)

    def 侧明细(occ, side):
        grouped = defaultdict(list)
        for x in occ:
            if x[4] == side:
                grouped[(x[1], x[2])].append(x)
        parts = []
        for (c, n), group in sorted(grouped.items()):
            locs = _位置汇总(x[5] for x in group)
            codes = '、'.join(sorted({x[1] for x in group if x[1]})) or '空'
            names = '、'.join(sorted({x[2] for x in group if x[2]})) or '空'
            subjects = '、'.join(sorted({x[3] for x in group}))
            parts.append(f'编码{codes}/名称{names}（科目{subjects}）：{locs}')
        return '；'.join(parts) if len(grouped) <= 8 else '\n'.join(parts)

    def 角色名(occ):
        return '、'.join(sorted({x[0] for x in occ if x[0]}))

    rows = []
    for (company, _, code), occ in sorted(by_code.items()):
        names = {x[2] for x in occ if x[2]}
        if len(names) > 1:
            rows.append(('同码异名', company, 角色名(occ), code, '；'.join(sorted(names)),
                         '、'.join(sorted({x[3] for x in occ})),
                         侧明细(occ, '序时账'), 侧明细(occ, '余额表'), _位置汇总(x[5] for x in occ)))
    for (company, _, name), occ in sorted(by_name.items()):
        codes = {x[1] for x in occ if x[1]}
        if name and len(codes) > 1:
            rows.append(('同名异码', company, 角色名(occ), '、'.join(sorted(codes)), name,
                         '、'.join(sorted({x[3] for x in occ})),
                         侧明细(occ, '序时账'), 侧明细(occ, '余额表'), _位置汇总(x[5] for x in occ)))
    for (company, code), occ in sorted(by_cross.items()):
        roles = {x[6] for x in occ if x[0] and x[0] != '未标明维度'}
        if len(roles) > 1:
            rows.append(('跨角色同码', company, 角色名(occ), code,
                         '、'.join(sorted({x[2] for x in occ if x[2]})),
                         '、'.join(sorted({x[3] for x in occ})),
                         侧明细(occ, '序时账'), 侧明细(occ, '余额表'), _位置汇总(x[5] for x in occ)))
    return rows


def _行实取(r):
    if '实取角色键' in r:
        return r['实取角色键'], r['实取角色名'], r['实取对象']
    obj = r.get('主对象')
    return (r.get('主角色') if obj else ('空项', '默认')), r.get('主标签', ''), obj


def 比较快照(snapshots, 原辅助差异=(), 有专用配套=False):
    journals = [b for b in snapshots if b['类别'] == '序时账']
    balances = [b for b in snapshots if b['类别'] == '余额表']
    single = len(snapshots) != 2 or len(journals) != 1 or len(balances) != 1
    journal, balance = (journals[0] if journals else None), (balances[0] if balances else None)
    companies_j = {r['公司'] for r in journal['行']} if journal else set()
    companies_b = {r['公司'] for r in balance['行']} if balance else set()
    same_company = bool(companies_j) and '本批账套' not in companies_j and companies_j == companies_b
    same_period = bool(balance and journal and journal['期间'] and journal['期间'] == balance['期间'])
    special = 有专用配套 or any(b['专用'] for b in snapshots)

    if single:
        overall = '单表运行：只有一类账表，不作跨表差异结论'
        pass_flag = '不适用'
    elif special:
        overall = ('专用配套无法证明原始组合对应，全维与单维组合不可比，仅标范围并保留原跨表辅助差异'
                   + ('' if same_company and same_period else '；公司或期间未确证，供参考'))
        pass_flag = '不声称通过'
    elif not (same_company and same_period):
        overall = '公司或会计期间未确证，跨表试算供参考，不声称通过'
        pass_flag = '不声称通过'
    else:
        overall = '公司、会计期间可对应，按原始维度及实取主辅助单维比较'
        pass_flag = '范围已对应（不等同导入放行）'

    full_diffs, aux_diffs, scope_rows = [], [], []
    name_rows = _名称差异(snapshots)
    if not single:
        j_groups, b_groups = defaultdict(list), defaultdict(list)
        for r in journal['行']:
            j_groups[(r['公司'], r['科目'])].append(r)
        for r in balance['行']:
            b_groups[(r['公司'], r['科目'])].append(r)
        bank_subjects = {(r['公司'], r['科目']) for b in snapshots for r in b['行'] if r['银行']}
        keep_orig_aux = set(bank_subjects)
        for company, code in sorted(j_groups.keys() | b_groups.keys()):
            j_sel = [r for r in j_groups.get((company, code), []) if r['末级']]
            b_sel = _余额选取(b_groups.get((company, code), []))
            j_details = [r for r in j_sel if r['行类型'] != '科目汇总']
            b_details = [r for r in b_sel if _是余额明细(r)]
            title = next((r['科目名称'] for r in (*j_sel, *b_sel) if r['科目名称']), '')
            j_labels = {label for r in j_details for label in _清理组合(r['dims'])}
            b_labels = {label for r in b_details for label in _清理组合(r['dims'])}
            label_disjoint = bool(j_labels and b_labels and j_labels.isdisjoint(b_labels))
            comparable = not special and bool(j_details) and bool(b_details) and not label_disjoint
            实取证据 = any('实取角色键' in r for r in (*j_details, *b_details))
            if label_disjoint and not special and not 实取证据:
                keep_orig_aux.add((company, code))

            if comparable:
                # 原始全维：汇总不重复计入；空组合作为真实空项参与借贷累计。
                j_full, b_full = defaultdict(lambda: [0, 0]), defaultdict(lambda: [0, 0])
                j_pos, b_pos = defaultdict(set), defaultdict(set)
                name_map = defaultdict(set)
                for side_rows, sums, pos_map in (
                        (j_details, j_full, j_pos), (b_details, b_full, b_pos)):
                    for r in side_rows:
                        clean = _清理组合(r['dims'])
                        combo = tuple(sorted({(label, '编码' if c else '名称', c or n)
                                              for label, pairs in clean.items() for c, n in pairs}))
                        sums[combo] = list(_加(tuple(sums[combo]), r['金额']))
                        pos_map[combo].add(r['位置'])
                        for label, pairs in clean.items():
                            for c, n in pairs:
                                name_map[(label, '编码' if c else '名称', c or n)].add(n)
                for combo in sorted(set(j_full) | set(b_full), key=repr):
                    jd, jc = j_full.get(combo, (0, 0))
                    bd, bc = b_full.get(combo, (0, 0))
                    if (jd, jc) != (bd, bc):
                        full_diffs.append((company, code, title, _全维显示(combo, name_map),
                                           jd, jc, bd, bc, jd - bd, jc - bc,
                                           _位置汇总(j_pos[combo]) if j_pos.get(combo) else '无对应原始组合',
                                           _位置汇总(b_pos[combo]) if b_pos.get(combo) else '无对应原始组合'))

            # 实取单维：每行只归入其实取角色一次，空项也只归一次；尾列附角色。
            # 独立于全维可比条件执行；无实取证据的合成互斥维度仍保留旧差异。
            if not special and (company, code) not in bank_subjects and (not label_disjoint or 实取证据):
                side_maps, name_choices, role_names = [], defaultdict(set), defaultdict(set)
                for side_rows in (j_details, b_details):
                    amounts = defaultdict(lambda: [0, 0])
                    for r in side_rows:
                        rk, rl, obj = _行实取(r)
                        pc, pn = obj if obj else ('', '')
                        key = ((rk, '编码', pc) if pc else
                               ((rk, '名称', pn) if pn else (rk, '空', '')))
                        amounts[key] = list(_加(tuple(amounts[key]), r['金额']))
                        role_names[rk].add(rl or str(rk))
                        if pn:
                            name_choices[key].add(pn)
                    side_maps.append(amounts)
                for key in sorted(set(side_maps[0]) | set(side_maps[1]), key=repr):
                    # 一侧仅有科目汇总等无明细行时，不凭空生成该侧未有的空对象差异。
                    if key[1] == '空' and ((not j_details and key not in side_maps[0])
                                          or (not b_details and key not in side_maps[1])):
                        continue
                    jd, jc = side_maps[0].get(key, (0, 0))
                    bd, bc = side_maps[1].get(key, (0, 0))
                    if (jd, jc) == (bd, bc):
                        continue
                    rk, kind, value = key
                    shown_code = value if kind == '编码' else None
                    shown_name = ('未列明辅助项目' if kind == '空'
                                  else (sorted(name_choices[key])[0] if name_choices[key] else value))
                    aux_diffs.append((company, code, title, shown_code, shown_name,
                                      jd, jc, bd, bc, jd - bd, jc - bc,
                                      '、'.join(sorted(role_names[rk]))))

            if special:
                note, scope_flag = '组合不可比：专用配套无法证明原始组合对应，仅标范围并保留原跨表辅助差异', '不声称通过'
            elif label_disjoint:
                note = ('组合不可比：两侧按不同维度独立列示，全维不判逐对象差异；'
                        '有实取证据时单维按实取角色列示供参考，无实取证据时保留原跨表辅助差异')
                scope_flag = '不声称通过'
            elif not j_details and not b_details:
                note, scope_flag = '仅科目：两表该科目均无明细，仅作科目级核对', pass_flag
            elif not comparable:
                note = '仅科目与不同粒度不可比：一侧仅有科目汇总或无明细行，全维不判逐对象差异，单维仅列单侧实取对象差异'
                scope_flag = '不声称通过'
            elif j_labels and b_labels and j_labels != b_labels:
                note = (f'两侧原始维度类别不完全一致，组合对应供参考（序时账：{"、".join(sorted(j_labels))}；'
                        f'余额表：{"、".join(sorted(b_labels))}）')
                scope_flag = pass_flag
            else:
                note, scope_flag = overall, pass_flag
            scope_rows.append(('公司科目范围', company, code, note, scope_flag, overall))

        if special:
            aux_diffs = [(*r[:11], r[11] if len(r) > 11 else '原跨表辅助') for r in 原辅助差异]
        else:
            for r in 原辅助差异:
                if (r[0], r[1]) in keep_orig_aux:
                    role_name = '银行' if (r[0], r[1]) in bank_subjects else '原跨表辅助'
                    aux_diffs.append((*r[:11], r[11] if len(r) > 11 else role_name))
            aux_diffs.sort(key=lambda r: (r[0], r[1], r[11] or '', r[3] or '', r[4] or ''))
    # 主辅助异常核查未覆盖部分如实列示，不宣称通过。
    未覆盖 = defaultdict(int)
    for book in snapshots:
        for r in book['行']:
            if r.get('行类型') in ('科目汇总', '待核辅助'):
                continue
            rule = r.get('规则') or ()
            source = rule[1] if len(rule) > 1 else None
            if book.get('专用'):
                未覆盖['专用格式'] += 1
            elif (r.get('银行') or source in (5, 9) or (rule and rule[0] in 银行规则名)) and not _直取银行账户(r):
                未覆盖['银行账号类'] += 1
            elif (not rule or len(rule) < 2 or source in ('维度待核', 'year', 'currency')
                  or (isinstance(source, str) and source.startswith('专用格式:'))):
                未覆盖['规则不可判定'] += 1
            elif r.get('实取编码名称') is None and '实取角色键' not in r and not r.get('主对象'):
                未覆盖['缺实取证据'] += 1
    if 未覆盖:
        明细 = '、'.join(f'{k}{v}行' for k, v in sorted(未覆盖.items()))
        scope_rows.append(('主辅助核查范围', '', '',
                           f'主辅助异常核查未覆盖：{明细}；该部分仅作原表核对，不宣称通过',
                           '不声称通过', overall))
    scope_rows.insert(0, ('总体范围', '', '', overall, pass_flag,
                          f'序时账期间：{(journal or {}).get("期间") or "未识别"}；余额表期间：{(balance or {}).get("期间") or "未识别"}'))
    return {'原始全维差异': full_diffs, '跨表辅助差异': aux_diffs,
            '名称差异': name_rows, '核对范围': scope_rows}


def 核对工作表(result):
    分类列 = ['分类说明', '表种类', '公司编码', '科目编码', '科目名称', '原位置',
              '金额', '原维度', '原原因', '影响与说明']
    return [
        ('原始全维差异',
         ['公司编码', '科目编码', '科目名称', '原始维度组合', '序时账借方', '序时账贷方',
          '余额表借方', '余额表贷方', '借方差额', '贷方差额', '序时账来源', '余额表来源'],
         result['原始全维差异'], range(4, 10), [14, 14, 26, 50, 17, 17, 17, 17, 17, 17, 40, 40]),
        ('核对范围',
         ['范围类型', '公司编码', '科目编码', '核对结论', '通过性说明', '范围依据'],
         result['核对范围'], (), [16, 14, 14, 60, 24, 60]),
        ('名称差异',
         ['差异类型', '公司编码', '维度角色', '辅助编码', '辅助名称', '科目编码',
          '序时账明细', '余额表明细', '来源位置'],
         result['名称差异'], (), [14, 14, 20, 22, 40, 20, 60, 60, 60]),
        ('来源说明', 分类列, result.get('来源说明', []), (), [22, 12, 14, 14, 24, 44, 28, 44, 46, 64]),
        ('分类未传对象', 分类列, result.get('分类未传对象', []), (), [22, 12, 14, 14, 24, 44, 28, 44, 46, 64]),
        ('历史转入说明',
         ['公司编码', '科目编码', '科目名称', '期间', '凭证类型', '凭证号', '空项借方', '空项贷方',
          '已取借方', '已取贷方', '原位置', '金额', '说明'],
         result.get('历史转入说明', []), (6, 7, 8, 9),
         [14, 14, 24, 14, 12, 12, 14, 14, 14, 14, 44, 28, 72]),
        ('待核汇总',
         ['公司编码', '科目编码', '原因', '连续期间', '行数', '来源位置'],
         result.get('待核汇总', []), (), [14, 14, 52, 28, 10, 64]),
        ('覆盖变化',
         ['公司编码', '科目编码', '首次出现原始辅助期间', '覆盖变化首次出现', '变化说明', '分期覆盖'],
         result.get('覆盖变化', []), (), [14, 14, 24, 24, 52, 72]),
        ('主辅助异常',
         ['表种类', '公司编码', '科目编码', '科目名称', '期间', '异常类型', '应取编码', '应取名称',
          '实取编码', '实取名称', '原始维度', '来源位置', '说明'],
         result.get('主辅助异常', []), (), [12, 14, 14, 24, 14, 16, 14, 24, 14, 24, 52, 44, 64]),
    ]


# ---------------------------------------------------------------------------
# 独立主辅助核查、choose 辅助待核分类与历史转入说明（不改动主表和原比较逻辑）
# ---------------------------------------------------------------------------

_choose精确原因 = {
    '主辅助待判断，未确定对象', '本行未填所选辅助维度，其他原始维度见右侧维度列',
    '原行缺少所选维度', '辅助组合无法唯一选定业务维度，原文保留在来源表',
    '重分类项目占位单独留痕', '会计期间无法确认', '原表缺币种',
    '同公司同合同未唯一匹配贷款银行', '未列明主辅助对象，保留原始维度和来源', '原行未填辅助名称',
}


def _是choose辅助原因(reason):
    """只认 choose 返回的辅助缺项原因，其它表内勾稽、级次、期初等警示一律不动。"""
    if not isinstance(reason, str):
        return False
    return (reason in _choose精确原因 or reason.startswith('原行缺少')
            or reason.startswith('原表辅助类型「') or reason.startswith('原辅助编码 ')
            or reason.endswith('缺值或同一编码名称有冲突') or reason.endswith('只有名称，按原行保留'))


def _是局部缺项原因(reason):
    return (reason.startswith('原行缺少') or reason == '本行未填所选辅助维度，其他原始维度见右侧维度列'
            or reason.endswith('缺值或同一编码名称有冲突'))


def _是待判断原因(reason, r):
    rule = r.get('规则')
    return (rule and len(rule) > 1 and rule[1] == '维度待核') or r.get('行类型') == '待核辅助' or (
        '待判断' in reason or '待核' in reason or reason.startswith('原辅助编码')
        or '不符，保留原行待核' in reason)


def _实取有值(r):
    actual = r.get('实取编码名称')
    if actual is not None:
        code, name = actual[0] or '', actual[1] or ''
        return bool(code or (name and not _是缺项名称(name)))
    return bool(r.get('实取对象'))


def _无原始维度(r):
    return not _清理组合(r.get('dims', {})) and not r.get('原始组合')


def 期望主辅助(dims, rule, 维度来源, 分列=(), 行类型=''):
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
            if (pair[0] or (pair[1] and not _是缺项名称(pair[1]))) and pair not in seen:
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
            if actual is None:
                continue
            ac, an = actual[0] or '', actual[1] or ''
            kind, code, name = book['类别'], r['科目'], r['科目名称']
            位置全文, dims = r['位置全文'], r.get('dims', {})
            期间 = r.get('期间', '')
            # 真实原名恰似占位词时按原名识别，不当作程序占位清空；实取只认实际 t[8:10]。
            原名称集 = {n for pairs in dims.values() for _, n in pairs if n}
            shown_an = '' if (_是缺项名称(an) and an not in 原名称集) else an
            actual_has = bool(ac or shown_an)
            expected = 期望主辅助(dims, rule, 维度来源, r.get('分列', ()), r.get('行类型', ''))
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
                other = next((l for l, pairs in dims.items() if l != elabel
                              and any(_同对象(p, (ac, shown_an)) for p in pairs)
                              and _角色键(l, 维度来源) != _角色键(elabel, 维度来源)), None)
                if other:
                    追加('跨类替代', ec, en, f'规则要求「{elabel}」，实际取了另一类维度「{other}」的值')
                    continue
                编码符合 = (str(ac) == str(ec)) if ec else not ac
                名称符合 = (str(shown_an) == str(en)) if en else True
                if 编码符合 and 名称符合:
                    continue
                if not ec and ac and 名称符合 and any('归并' in str(x) for x in rule):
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
                other = next((l for l, pairs in dims.items()
                              if 维度来源(l) != target_source and 维度来源(l) is not None
                              and any(_同对象(p, (ac, shown_an)) for p in pairs)), None)
                if other:
                    追加('跨类替代', '', '', f'本类候选无法唯一应取，实际取了另一类维度「{other}」的值')
    return rows


def 主辅助异常警示(rows):
    return [(r[0], r[11], r[2], f'主辅助异常：{r[5]}，应取 {r[6] or ""}/{r[7] or ""}，实取 {r[8] or ""}/{r[9] or ""}（{r[12]}）')
            for r in rows]


def _程序占位指定(r):
    """程序自动写入的空项或占位辅助指定，不等同人工明确强制。"""
    指定 = r.get('辅助指定')
    if 指定 is None:
        return True
    token, name = 指定[0], 指定[1]
    return not token and (not name or name == '未列明辅助项目' or str(name).endswith('未记录'))


def _显式强制(r, rules):
    rule = r.get('规则') or ()
    return ((r['公司'], r['科目']) in rules or '本批提供规则' in rule
            or not _程序占位指定(r))


def _格式金额(value, 金额小数位=2):
    return f'{Decimal(value) / (Decimal(10) ** 金额小数位):.{金额小数位}f}'


def _金额说明(r, 金额小数位=2):
    vals = r.get('完整金额', r.get('金额', ()))
    return '/'.join(_格式金额(v, 金额小数位) for v in vals)


def _符合转入角色(r, 维度来源):
    """转入对方须有原维度、确有实取且实取对象落在规则应取维度下。"""
    if _无原始维度(r) or not _实取有值(r):
        return False
    rule = r.get('规则') or ()
    source = rule[1] if len(rule) > 1 else None
    dims = _清理组合(r.get('dims', {}))
    if source is None or source in ('无辅助', '维度待核', 'literal', 'year', 'currency'):
        return bool(dims)
    if isinstance(source, str) and source.startswith('维度:'):
        target = source[3:]
        labels = [target] if target in dims else [l for l in dims if 维度来源(l) == 维度来源(target)]
    elif source in ('loan', 'interest'):
        labels = [l for l in dims if l in ('贷款行', '贷款银行', '借款银行', '金融机构')]
    elif isinstance(source, int):
        labels = [l for l in dims if 维度来源(l) == source]
    else:
        return bool(dims)
    if not labels:
        return False
    actual = r.get('实取编码名称')
    if actual is not None:
        ac, an = actual[0] or '', actual[1] or ''
        pairs = [p for l in labels for p in dims.get(l, ())]
        return any((ac and p[0] == ac) or (not ac and an and p[1] == an) for p in pairs)
    return r.get('实取角色键') in {_角色键(l, 维度来源) for l in labels}


def _单月键(p):
    """把 YYYY-MM、YYYY/M、YYYY年M期、YYYY年M月 统一为 YYYY-MM，其它返回空。"""
    m = re.fullmatch(r'\s*(\d{4})(?:-(\d{1,2})|/(\d{1,2})|年(\d{1,2})期|年(\d{1,2})月)\s*', p or '')
    if not m:
        return None
    y = int(m.group(1))
    mo = int(next(g for g in m.groups()[1:] if g is not None))
    return f'{y:04d}-{mo:02d}' if 1 <= mo <= 12 else None


def _日期序(r):
    """可比较的日期序 (年, 月, 日或0, 是否有具体日)；无日期时退回单月期间。"""
    text = str(r.get('日期') or '')
    m = re.search(r'(\d{4})[-/年](\d{1,2})(?:[-/月](\d{1,2})日?)?', text)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        d = int(m.group(3)) if m.group(3) else None
        if 1 <= mo <= 12 and (d is None or 1 <= d <= 31):
            return (y, mo, d or 0, 0 if d is None else 1)
    键 = _单月键(r.get('期间'))
    return (int(键[:4]), int(键[5:]), 0, 0) if 键 else None


def _历史转入证明(snapshots, 维度来源, 金额小数位=2):
    """一次索引凭证后核对空项与合规已取项目借贷抵平、余额空明细期末与累计，并验证历史空项时点。"""
    凭证全部 = defaultdict(list)
    凭证空组 = defaultdict(list)
    科目序空 = defaultdict(list)
    科目余空 = defaultdict(list)
    for book in snapshots:
        是序 = book['类别'] == '序时账'
        for r in book['行']:
            if r.get('行类型') in ('科目汇总', '待核辅助'):
                continue
            key = (r['公司'], r['科目'])
            if 是序:
                vkey = (*key, r.get('期间', ''), r.get('凭证类型', ''), r.get('凭证', ''))
                凭证全部[vkey].append(r)
                if _无原始维度(r) and not _实取有值(r):
                    科目序空[key].append(r)
                    vals = r.get('完整金额', (0, 0))
                    if len(vals) >= 2 and (vals[0] or vals[1]):
                        凭证空组[vkey].append(r)
            elif _无原始维度(r):
                科目余空[key].append(r)

    通过组 = defaultdict(list)
    for vkey, 空行 in 凭证空组.items():
        company, code, 期间, 凭证类型, 凭证 = vkey
        if not 凭证 or not 期间:
            continue
        空id = {id(r) for r in 空行}
        已取 = [r for r in 凭证全部[vkey] if id(r) not in 空id and _符合转入角色(r, 维度来源)]
        if not 已取:
            continue
        ed, ec = sum(r['完整金额'][0] for r in 空行), sum(r['完整金额'][1] for r in 空行)
        pd, pc = sum(r['完整金额'][0] for r in 已取), sum(r['完整金额'][1] for r in 已取)
        if ed + pd == 0 and ec + pc == 0 and (ed or ec):
            通过组[(company, code)].append((期间, 凭证类型, 凭证, 空行, 已取, ed, ec, pd, pc))

    通过ids, 说明 = set(), []
    for key, groups in sorted(通过组.items()):
        全空非零 = list({id(r): r for r in 科目序空[key] if any(r.get('完整金额', (0, 0))[:2])}.values())
        通过ids组 = {id(r) for _, _, _, 空行, _, _, _, _, _ in groups for r in 空行}
        if not 通过ids组:
            continue
        历史空行 = [(r, _日期序(r)) for r in 全空非零 if id(r) not in 通过ids组]
        最新日 = max(_日期序(x) or (0, 0, 0, 0) for _, _, _, 空行, _, _, _, _, _ in groups for x in 空行)
        # 非本转入凭证的历史空项须早于最近有据转入日（同日或同月仅知月份保守拒绝）且同一年。
        if any(not dt or dt[0] != 最新日[0] or dt >= 最新日
               or (dt[3] == 0 and dt[:2] == 最新日[:2]) for _, dt in 历史空行):
            continue
        余空 = 科目余空.get(key, [])
        if not 余空 or any(r['完整金额'][3] != 0 for r in 余空):
            continue
        j借 = sum(r['完整金额'][0] for r in 全空非零)
        j贷 = sum(r['完整金额'][1] for r in 全空非零)
        b借 = sum(r['完整金额'][1] for r in 余空)
        b贷 = sum(r['完整金额'][2] for r in 余空)
        if (j借, j贷) != (b借, b贷):
            continue
        通过ids |= {id(r) for r in 全空非零} | {id(r) for r in 余空}
        b借文, b贷文 = _格式金额(b借, 金额小数位), _格式金额(b贷, 金额小数位)
        余空金额 = _金额说明(余空[0], 金额小数位) if len(余空) == 1 else f'累计借{b借文}/贷{b贷文}/期末0'
        转入凭证文本 = '、'.join(sorted({f'{t}{p}' for _, t, p, _, _, _, _, _, _ in groups}))
        全部对象文本 = '；'.join(sorted({_原维度文本(x['dims']) for _, _, _, _, 已取, _, _, _, _ in groups for x in 已取}))
        for 期间, 凭证类型, 凭证, 空行, 已取, ed, ec, pd, pc in groups:
            来源 = _位置汇总(x['位置全文'] for x in 已取)
            对象文本 = '；'.join(sorted(set(_原维度文本(x['dims']) for x in 已取)))
            for i, r in enumerate(sorted(空行, key=lambda x: x['位置全文'])):
                说明.append((key[0], key[1], r['科目名称'], 期间, 凭证类型, 凭证,
                             r['完整金额'][0], r['完整金额'][1], pd if i == 0 else 0, pc if i == 0 else 0,
                             r['位置全文'], _金额说明(r, 金额小数位),
                             f'转入行：原维度：{_原维度文本(r["dims"])}；同凭证已取项目借贷分别转平；'
                             f'实际转入对象：{对象文本}；凭证：{凭证类型}{凭证}（{期间}）；'
                             f'对应余额空项明细累计借{b借文}/贷{b贷文}、期末为零；原值保留不倒填，转入来源：{来源}'))
        for r, _ in sorted(历史空行, key=lambda x: x[0]['位置全文']):
            说明.append((key[0], key[1], r['科目名称'], r.get('期间', ''), r.get('凭证类型', ''), r.get('凭证', ''),
                         r['完整金额'][0], r['完整金额'][1], 0, 0, r['位置全文'], _金额说明(r, 金额小数位),
                         f'历史行：转入前已有空项（日期{r.get("日期", "")}早于最近有据转入日且同年）；'
                         f'原维度：{_原维度文本(r["dims"])}；对应转入凭证：{转入凭证文本}；'
                         f'实际转入对象：{全部对象文本}；已由同一余额空项明细汇总核对（累计借{b借文}/贷{b贷文}、期末为零），'
                         f'不重复计入转入金额；原值保留不倒填'))
        for b in sorted(余空, key=lambda x: x['位置全文']):
            说明.append((key[0], key[1], b['科目名称'], b.get('期间', ''), '', '', 0, 0, 0, 0,
                         b['位置全文'], _金额说明(b, 金额小数位),
                         f'余额行：该空项明细期末为零、累计借贷与序时全部空项一致（{余空金额}）；'
                         f'对应历史序时位置：{_位置汇总(r["位置全文"] for r in 全空非零)}；'
                         f'对应转入凭证：{转入凭证文本}；余额金额不重复计入序时发生'))
    说明.sort(key=lambda r: (r[0], r[1], str(r[3]), str(r[5]), r[10]))
    return 通过ids, 说明


def _月文本(v):
    return f'{v // 12:04d}-{v % 12 + 1:02d}'


def _连续期间(periods):
    月份, 其它 = set(), set()
    for p in periods:
        p = p or ''
        键 = _单月键(p)
        if 键:
            月份.add(int(键[:4]) * 12 + int(键[5:]) - 1)
            continue
        m = re.fullmatch(r'\s*(\d{4})[-/年](\d{1,2})(?:月|期)?\s*[~～]\s*(\d{4})[-/年](\d{1,2})(?:月|期)?\s*', p)
        if m:
            y1, m1, y2, m2 = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
            跨度 = (y2 - y1) * 12 + m2 - m1
            if 1 <= m1 <= 12 and 1 <= m2 <= 12 and 0 <= 跨度 <= 120:
                月份.update(y1 * 12 + m1 - 1 + k for k in range(跨度 + 1))
            else:
                其它.add(p)
        elif p:
            其它.add(p)
    段, 起, 前 = [], None, None
    for v in sorted(月份):
        if 前 is None or v != 前 + 1:
            if 起 is not None:
                段.append(_月文本(起) if 起 == 前 else f'{_月文本(起)}~{_月文本(前)}')
            起 = v
        前 = v
    if 起 is not None:
        段.append(_月文本(起) if 起 == 前 else f'{_月文本(起)}~{_月文本(前)}')
    return '、'.join(段 + sorted(其它)) or '未识别期间'


def _分类行(标签, book_kind, r, 原原因, 影响, 金额小数位=2):
    return (标签, book_kind, r['公司'], r['科目'], r['科目名称'], r['位置全文'], _金额说明(r, 金额小数位),
            _原维度文本(r.get('dims', {})), 原原因, 影响)


def 整理辅助待核(snapshots, warnings, rules, 维度来源, 金额小数位=2):
    """把可证明的主辅助缺项警示分流到说明页，其余警示和未证明项原样留在待核。"""
    loc_index, loc_company = defaultdict(list), {}
    科目类别与空 = {}
    literal位置 = set()
    for book in snapshots:
        kind = book['类别']
        for r in book['行']:
            loc_index[(kind, r['位置全文'], str(r['科目']))].append(r)
            loc_company.setdefault((kind, r['位置全文']), r['公司'])
            k = (r['公司'], r['科目'])
            项 = 科目类别与空.setdefault(k, [set(), True])
            项[0].add(kind)
            if not _无原始维度(r):
                项[1] = False
            rule = r.get('规则')
            if (rule and len(rule) > 1 and rule[1] == 'literal' and r.get('行类型') != '科目汇总'
                    and not _无原始维度(r)
                    and not (kind == '余额表' and r.get('行类型') != '科目汇总'
                             and _是余额明细(r) and all(v == 0 for v in r.get('完整金额', (1,))))
                    and not _实取有值(r)):
                literal位置.add((kind, r['位置全文']))
    两表无辅助科目 = {k for k, (类别s, 全空) in 科目类别与空.items()
                     if 类别s == {'序时账', '余额表'} and 全空}

    转入ids, 历史行 = _历史转入证明(snapshots, 维度来源, 金额小数位)
    kept, 来源说明, 分类未传 = [], [], []
    未传已记 = set()

    def 记未传(kind, r, 原因):
        键 = (kind, r['位置全文'])
        if 键 not in 未传已记:
            未传已记.add(键)
            分类未传.append(_分类行('固定分类原对象未传', kind, r, 原因,
                                   '固定分类规则已有原对象，未传入主辅助列；原对象见原维度，主表取值未改动'))

    for w in warnings:
        kind, 位置全文, code, 原因 = w
        if not _是choose辅助原因(原因):
            kept.append(w)
            continue
        matched = loc_index.get((kind, 位置全文, str(code)), [])
        if not matched:
            kept.append(w)
            continue
        if any(id(r) in 转入ids for r in matched) and not any(
                _是待判断原因(原因, r) or not _程序占位指定(r) for r in matched):
            continue
        零行 = [r for r in matched if kind == '余额表' and r.get('行类型') != '科目汇总'
                and _是余额明细(r) and all(v == 0 for v in r.get('完整金额', (1,)))]
        if 零行:
            来源说明.append(_分类行('四项全零余额明细', kind, 零行[0], 原因,
                                  '余额明细期初、借贷发生与期末四项金额全为零，原行保留，仅作来源说明'))
            continue
        if any((kind, r['位置全文']) in literal位置 for r in matched):
            r = next(r for r in matched if (kind, r['位置全文']) in literal位置)
            记未传(kind, r, 原因)
            continue
        company = matched[0]['公司']
        两表无辅助 = (company, str(code)) in 两表无辅助科目
        if (两表无辅助 and _是局部缺项原因(原因)
                and not any(_显式强制(r, rules) or _是待判断原因(原因, r) for r in matched)):
            来源说明.append(_分类行('两表原表均未提供辅助', kind, matched[0], 原因,
                                  '两表该科目原表均未提供任何原始辅助，主辅助按空项保留；只说明原表未提供，不断言配置'))
            continue
        kept.append(w)

    for book in snapshots:
        for r in book['行']:
            if (book['类别'], r['位置全文']) in literal位置:
                记未传(book['类别'], r, '固定分类有原始对象但未传主辅助（原行未产生主辅助缺项警告）')

    汇总组 = defaultdict(lambda: [0, set(), set()])
    for kind, 位置全文, code, 原因 in kept:
        company = loc_company.get((kind, 位置全文), '')
        key = (company, str(code), kind, 原因)
        汇总组[key][0] += 1
        汇总组[key][1].add(位置全文)
        期间s = {r.get('期间', '') for r in loc_index.get((kind, 位置全文, str(code)), []) if r.get('期间')}
        汇总组[key][2].update(期间s)
    待核汇总 = [(company, code, 原因, f'{kind}：{_连续期间(期间s)}', 条数, _位置汇总(位置s))
                for (company, code, kind, 原因), (条数, 位置s, 期间s) in sorted(汇总组.items())]

    序科目 = {(r['公司'], r['科目']) for book in snapshots if book['类别'] == '序时账'
              for r in book['行'] if r.get('行类型') != '科目汇总'}
    覆盖组 = defaultdict(lambda: defaultdict(lambda: [set(), 0, 0]))
    for book in snapshots:
        for r in book['行']:
            if r.get('行类型') == '科目汇总':
                continue
            序账 = book['类别'] == '序时账'
            if not 序账 and (r['公司'], r['科目']) in 序科目:
                # 余额表多为累计期间，有对应序时账时不混入月份覆盖。
                continue
            if 序账:
                m = re.match(r'\s*(\d{4})[-/年](\d{1,2})', str(r.get('日期') or ''))
                if m:
                    期 = f'{int(m.group(1)):04d}-{int(m.group(2)):02d}'
                else:
                    期 = _单月键(r.get('期间')) or '未识别期间'
            else:
                期 = f'余额表期间({r.get("期间") or book.get("期间") or "未识别"})'
            项 = 覆盖组[(r['公司'], r['科目'])][期]
            labels = _清理组合(r.get('dims', {})).keys()
            项[0].update(labels)
            if labels:
                项[1] += 1
            项[2] += 1
    覆盖行 = []
    for (company, code), 分期 in sorted(覆盖组.items()):
        期列表 = sorted(分期, key=lambda p: (0, p) if re.fullmatch(r'\d{4}-\d{2}', p) else (1, p))
        首次 = next((p for p in 期列表 if 分期[p][0]), '各期均无原始辅助')
        变化首次, 变化说明, prev = '无覆盖变化', '各期原始辅助维度类别一致', None
        for p in 期列表:
            当前 = 分期[p][0]
            if prev is not None and 当前 != prev:
                增 = '、'.join(sorted(当前 - prev)) or '无'
                减 = '、'.join(sorted(prev - 当前)) or '无'
                变化首次, 变化说明 = p, f'新增维度：{增}；减少维度：{减}'
                break
            prev = 当前
        分期文本 = '；'.join(f'{p}：{"、".join(sorted(分期[p][0])) or "无原始辅助"}'
                            f'（维度有值{分期[p][1]}行，月总数{分期[p][2]}行）' for p in 期列表)
        覆盖行.append((company, code, 首次, 变化首次, 变化说明, 分期文本))

    return {'待核记录': kept, '来源说明': 来源说明, '分类未传对象': 分类未传,
            '历史转入说明': 历史行, '待核汇总': 待核汇总, '覆盖变化': 覆盖行}
