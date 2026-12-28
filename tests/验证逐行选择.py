"""逐行选择维度的集成测试：复用批量判断的夹具方法，不继承以免重复收集。"""
import json
from pathlib import Path
import subprocess
import sys
import time
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent))
import 验证批量判断 as f


class 逐行选择测试(unittest.TestCase):
    def setUp(self):
        self.夹具 = f.批量判断()
        self.夹具.setUp()
        self.目录 = self.夹具.目录
        self.交换 = self.夹具.交换
        self.输出 = self.夹具.输出

    def __getattr__(self, 名):
        夹具 = self.__dict__.get('夹具')
        if 夹具 is None:
            raise AttributeError(名)
        return getattr(夹具, 名)

    def 配平行(self, 编号, 借方):
        return ['银行存款', '1002', '', 0, 借方, '2025-03-01', str(编号), '甲厂']

    def 按凭证(self):
        rows = self.结果('序时账', '序时账')[1:]
        return {str(r[2]): r for r in rows if str(r[4]) != '1002'}

    def test_销售费用按原行逐行取维度(self):
        self.原表('序时账', [
            ['销售费用', '6601', '部门:D1,销售一部', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['销售费用', '6601', '部门:D2,销售二部;项目:P1,甲项目', 200, 0, '2025-03-01', '2', '甲厂'],
            self.配平行('2', 200),
            ['销售费用', '6601', '客户:C1,甲公司;项目:P2,乙项目;部门:D3,三部', 300, 0, '2025-03-01', '3', '甲厂'],
            self.配平行('3', 300),
            ['销售费用', '6601', '供应商:S1,乙公司', 400, 0, '2025-03-01', '4', '甲厂'],
            self.配平行('4', 400),
            ['销售费用', '6601', '客户:;部门:D5,五部', 500, 0, '2025-03-01', '5', '甲厂'],
            self.配平行('5', 500),
            ['销售费用', '6601', '税率:R13,13%;项目:P8,税项目', 60, 0, '2025-03-01', '6', '甲厂'],
            self.配平行('6', 60),
            ['其他应收款', '1221', '项目:P9,往来项目', 70, 0, '2025-03-01', '7', '甲厂'],
            self.配平行('7', 70),
            ['税金及附加_附加费', '2230', '税率:R14,13%', 80, 0, '2025-03-01', '8', '甲厂'],
            self.配平行('8', 80)])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        凭证 = self.按凭证()
        for 号, 码 in {'1': 'D1', '2': 'P1', '3': 'C1', '4': 'S1', '5': 'D5', '6': 'P8', '7': 'P9', '8': 'R14'}.items():
            self.assertIn(号, 凭证)
            self.assertEqual(凭证[号][8], 码, f'凭证{号}应取{码}，实际行：{凭证[号]}')

    def test_无规则并列候选交接两条分别答复并复用(self):
        self.原表('序时账', [
            ['零星支出', '6999', '场馆:H1,1号馆;展台:Z1,1号展台', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['零星支出', '6999', '展台:Z2,2号展台;任务:T2,布置任务', 200, 0, '2025-03-02', '2', '甲厂'],
            self.配平行('2', 200)])
        p = subprocess.Popen(self.命令('--判断目录', self.交换, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = self.交换/'待判断.json'
        end = time.monotonic()+10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(str(p.communicate(timeout=12)))
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if x['科目编码'] == '6999']
        self.assertEqual(len(items), 2, f'同一科目两种不同候选组应交接2条，实际：{清单["事项"]}')
        答复 = {'批次': 清单['批次'], '选择': {
            str(it['编号']): {'维度': '场馆' if '场馆' in it['可选'] else '任务', '依据': '逐行分别指定'}
            for it in items}}
        self.写入('交接/判断.json', 答复)
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8], 'H1')
        self.assertEqual(凭证['2'][8], 'T2')
        # 复用：用已验证方案配新判断目录、新输出目录再跑同一账表，结果应一致
        plan = self.交换/'已验证方案.json'
        self.assertTrue(plan.exists())
        复用输出 = self.目录/'复用成果'
        p2 = subprocess.run([sys.executable, '-B', '-X', 'utf8', str(f.入口), '--输入',
                             str(self.目录/'序时账.xlsx'), '--复用方案', str(plan),
                             '--判断目录', str(self.目录/'再次判断'), '--等待秒数', '0',
                             '--输出目录', str(复用输出)],
                            capture_output=True, encoding='utf-8', timeout=30)
        self.assertEqual(p2.returncode, 0, p2.stderr)
        wb = f.load_workbook(next(复用输出.rglob('*_序时账.xlsx')), read_only=True)
        try:
            rows = list(wb['序时账'].values)
        finally:
            wb.close()
        复用凭证 = {str(r[2]): r for r in rows if str(r[4]) != '1002'}
        self.assertEqual(复用凭证['1'][8], 'H1')
        self.assertEqual(复用凭证['2'][8], 'T2')

    def test_逐行选择特殊角色与空占位(self):
        self.原表('序时账', [
            ['银行存款-人民币', '100201', '部门:D1,财务部', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['短期借款', '2001', '客户:C1,甲客户;金融机构:海风农村信用社', 100, 0, '2025-03-01', '2', '甲厂'],
            self.配平行('2', 100),
            ['销售费用', '6601', '部门:-;项目:--', 100, 0, '2025-03-01', '3', '甲厂'],
            self.配平行('3', 100),
            ['其他应收款', '1221', '客户项目:CP1,项目甲;供应商:S1,乙供应商', 100, 0, '2025-03-01', '4', '甲厂'],
            self.配平行('4', 100),
            ['应付账款', '2202', '客户:C1,甲客户;供应商:S1,乙供应商', 100, 0, '2025-03-01', '5', '甲厂'],
            self.配平行('5', 100),
            ['应收账款', '1122', None, 100, 0, '2025-03-01', '6', '甲厂'],
            self.配平行('6', 100)])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8:10], ('D1', '财务部'))
        self.assertEqual(凭证['2'][8:10], ('C1', '甲客户'))
        self.assertEqual(凭证['3'][8:10], (None, None))
        self.assertEqual(凭证['4'][8:10], ('S1', '乙供应商'))
        self.assertEqual(凭证['5'][8:10], ('S1', '乙供应商'))
        self.assertEqual(凭证['6'][8:10], (None, None))
        待核 = self.结果('清洗核对', '待核记录')[1:]
        self.assertFalse([r for r in 待核 if str(r[2]) == '1122'], f'第6笔不应产生缺项提示：{待核}')

    def test_客户供应商中性科目仅两者可选(self):
        self.原表('序时账', [
            ['往来过渡', '3999', '客户:C1,甲客户;供应商:S1,乙供应商;部门:D1,一部', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100)])
        self.执行('--判断目录', self.交换, '--等待秒数', 0)
        清单 = json.loads((self.交换/'待判断.json').read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if x['科目编码'] == '3999']
        self.assertTrue(items, f'中性科目应进入交接：{清单}')
        self.assertEqual(set(items[0]['可选']), {'客户', '供应商'})


    def 十段表(self, 各行):
        wb = f.Workbook()
        ws = wb.active
        ws.title = '原始'
        列 = ['账户组合编码', '账户说明', '科目名称', '借方', '贷方', '日期', '凭证号']
        ws.append(列)
        for row in 各行:
            ws.append(row)
        wb.save(self.目录/'十段.xlsx')
        self.夹具.版式['十段.xlsx'] = {
            '工作表': '原始', '表头末行': 1, '类型': '序时账', '辅助维度': ['组合'], '公司标识': '001',
            '列': dict(zip(['组合','描述','科目名称','借方','贷方','日期','凭证号'], 'ABCDEFG'))}

    def test_十段段偏好与银行借款原路径(self):
        制造 = '001.0.D01.6601.0.0.0.0.0.0'
        项目 = '001.0.D02.6601.0.0.P09.0.0.0'
        预收 = '001.0.0.2203010101.0.0.009.0.0.0'
        self.十段表([
            [制造, '测试公司.缺省.制造部.销售费用.-.缺省.缺省.缺省.缺省.缺省', '销售费用', 100, 0, '2025-03-01', '1'],
            [项目, '测试公司.缺省.制造二部.销售费用.-.缺省.项目九.缺省.缺省.缺省', '销售费用', 200, 0, '2025-03-01', '2'],
            [预收, '测试公司.缺省.-.预收账款-预收房款.-.缺省.示例项目.缺省.缺省.缺省', '预收账款-预收房款', 0, 300, '2025-03-01', '3'],
            ['001.0.0.2501010107.0.0.009.S03.B01.0', '测试公司.缺省.-.长期借款-人民币-本金.-.缺省.合同利率5.25%.示例银行城东支行.示例银行.缺省',
             '长期借款-人民币-本金', 0, 100, '2025-03-01', '4'],
            ['001.0.0.1002010101.00005.0.0.001.B01.0', '测试公司.缺省.-.银行存款-人民币.示例银行城东支行00001234.缺省.-.测试公司.示例银行.缺省',
             '银行存款-人民币', 100, 0, '2025-03-01', '5']])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8:10], ('D01', '制造部'))
        self.assertEqual(凭证['2'][8:10], ('P09', '项目九'))
        self.assertEqual(凭证['3'][8:10], ('009', '示例项目'))
        self.assertEqual(凭证['4'][8:10], ('S03', '示例银行城东支行'))
        self.assertEqual(凭证['5'][8:10], ('00005', '示例银行城东支行00001234'))
        来源 = {r[6]: r for r in self.结果('清洗核对', '序时账来源')[1:] if r[6]}
        self.assertEqual(来源[制造][7], '部门')
        self.assertEqual(来源[预收][7], '项目')

    def test_十段无规则多候选交Agent且无辅助来源标签为空(self):
        self.十段表([
            ['001.0.D05.6999.0.H01.0.0.0.0', '测试公司.缺省.五部.零星支出.-.一产品.缺省.缺省.缺省.缺省', '零星支出', 100, 0, '2025-03-01', '1'],
            ['001.0.0.6602.0.0.0.0.0.0', '测试公司.缺省.-.管理费用.-.缺省.缺省.缺省.缺省.缺省', '管理费用', 50, 0, '2025-03-02', '2']])
        p = subprocess.Popen(self.命令('--判断目录', self.交换, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = self.交换/'待判断.json'
        end = time.monotonic() + 10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(f'应生成待判断清单：{p.communicate(timeout=5)}')
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = 清单['事项']
        可选 = [it for it in items if it['科目编码'] == '6999']
        self.assertEqual(len(可选), 1, f'无规则十段多候选应进批量：{items}')
        self.assertEqual(set(可选[0]['可选']), {'部门', '产品'})
        答复 = {str(it['编号']): {'维度': '部门', '依据': '测试指定部门'} for it in items}
        self.写入('交接/判断.json', {'批次': 清单['批次'], '选择': 答复})
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8:10], ('D05', '五部'))
        self.assertEqual(凭证['2'][8:10], (None, None))
        来源 = {r[5]: r for r in self.结果('清洗核对', '序时账来源')[1:]}
        self.assertIsNone(来源['6602'][7])
        self.assertEqual(来源['6999'][7], '部门')

    def test_维度项仅银行账号时来源用原标签(self):
        self.原表('序时账', [
            ['银行存款-人民币', '100201', '银行账号:B01,示例银行', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100)])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        来源 = [r for r in self.结果('清洗核对', '序时账来源')[1:] if r[5] == '100201']
        self.assertEqual(来源[0][7], '银行账号')

    def 专用辅助表(self, 序时行, 明细行, 余额行=(), 余额明细行=()):
        规格 = [
            ('序时账.xlsx', '序时账', ['日期','凭证类型','凭证号','行号','科目编码','科目名称','借方','贷方','公司'], 序时行, False),
            ('明细表.xlsx', '核算项目明细表', ['日期','凭证类型','凭证号','行号','科目编码','科目名称','借方','贷方','公司','辅助维度','辅助编码','辅助名称'], 明细行, True),
        ]
        if 余额行 or 余额明细行:
            规格 += [
                ('余额表.xlsx', '余额表', ['科目编码','科目名称','方向','末级','级次','期初','借方','贷方','期末','公司'], 余额行, False),
                ('余额明细.xlsx', '核算项目余额表', ['科目编码','科目名称','方向','末级','级次','期初','借方','贷方','期末','公司','辅助维度','辅助编码','辅助名称'], 余额明细行, True),
            ]
        for 文件名, 类型, 列, 行集, 是辅助 in 规格:
            wb = f.Workbook()
            ws = wb.active
            ws.title = '原始'
            ws.append(列)
            for 值 in 行集:
                ws.append(值)
            wb.save(self.目录/文件名)
            fields = dict(zip(列, 'ABCDEFGHIJKLM'))
            self.夹具.版式[文件名] = {
                '工作表': '原始', '表头末行': 1, '类型': 类型, '读取': '专用格式',
                '辅助维度': ['辅助记录'] if 是辅助 else [],
                '会计期间': '2025-03~2025-03', '列': fields}

    def test_专用单独明细销售费用按分录取客户或部门(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','6601','销售费用',100,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,100,'甲公司'],
            ['2025-03-02','记','2','3','6601','销售费用',200,0,'甲公司'],
            ['2025-03-02','记','2','4','1002','银行存款',0,200,'甲公司']],
            [['2025-03-01','记','1','1','6601','销售费用',100,0,'甲公司','客户','C1','甲客户'],
             ['2025-03-02','记','2','3','6601','销售费用',200,0,'甲公司','部门','D1','销售一部']])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertFalse((self.交换/'待判断.json').exists(), '单维度分录不应产生交接事项')
        行 = {str(r[2]): r for r in self.结果('序时账', '序时账')[1:] if str(r[4]) == '6601'}
        self.assertEqual(行['1'][8:10], ('C1', '甲客户'))
        self.assertEqual(行['2'][8:10], ('D1', '销售一部'))
        来源 = {str(r[3]): r for r in self.结果('清洗核对', '序时账来源')[1:] if r[5] == '6601'}
        self.assertEqual(来源['1'][7], '客户')
        self.assertEqual(来源['3'][7], '部门')

    def test_专用明细同笔多维度交接与无目录拦截(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,100,'甲公司']],
            [['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司','场馆','H1','一号馆'],
             ['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司','展台','Z1','一号展台']])
        p0 = self.执行()
        self.assertNotEqual(p0.returncode, 0, '确有多选无规则且没有判断目录时应按原方式拦截')
        p = subprocess.Popen(self.命令('--判断目录', self.交换, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = self.交换/'待判断.json'
        end = time.monotonic() + 10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(f'应生成交接清单：{p.communicate(timeout=5)}')
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if x['科目编码'] == '6999']
        self.assertEqual(len(清单['事项']), 1, f'配套明细原独立流水不应单独交接：{清单["事项"]}')
        self.assertEqual(len(items), 1)
        self.assertEqual(set(items[0]['可选']), {'场馆', '展台'})
        self.写入('交接/判断.json', {'批次': 清单['批次'], '选择': {
            str(items[0]['编号']): {'维度': '展台', '依据': '指定按展台核算'}}})
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        行 = [r for r in self.结果('序时账', '序时账')[1:] if str(r[4]) == '6999']
        self.assertEqual(行[0][8:10], ('Z1', '一号展台'))
        来源 = [r for r in self.结果('清洗核对', '序时账来源')[1:] if r[5] == '6999']
        self.assertEqual(来源[0][7], '展台')

    def test_专用余额多套明细优先客户且无偏好交接一套(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','6601','销售费用',300,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,300,'甲公司']],
            [['2025-03-01','记','1','1','6601','销售费用',300,0,'甲公司','客户','C1','甲客户']],
            [['6601','销售费用','借','是',1,0,300,0,300,'甲公司'],
             ['1002','银行存款','借','是',1,300,0,300,0,'甲公司']],
            [['6601','销售费用','借','是',1,0,300,0,300,'甲公司','客户','C1','甲客户'],
             ['6601','销售费用','借','是',1,0,300,0,300,'甲公司','部门','D1','销售一部'],
             ['1002','银行存款','借','是',1,300,0,300,0,'甲公司','银行账户','B1','示例银行B1']])
        p = self.执行()
        self.assertEqual(p.returncode, 0, p.stderr)
        rows = self.结果('科目余额表', '余额表')[1:]
        明细 = [r for r in rows if r[0] == '6601' and r[2]]
        self.assertEqual([(r[2], r[3]) for r in 明细], [('C1', '甲客户')], f'余额只应选一套明细不能双计：{rows}')
        self.assertEqual(sum(r[6] for r in 明细), 300)

    def test_专用余额无偏好交接一套(self):
        交换二 = self.目录/'余额交接'
        self.专用辅助表([
            ['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,100,'甲公司']],
            [['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司','部门','D1','一部']],
            [['6999','零星支出','借','是',1,0,100,0,100,'甲公司'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司']],
            [['6999','零星支出','借','是',1,0,100,0,100,'甲公司','部门','D1','一部'],
             ['6999','零星支出','借','是',1,0,100,0,100,'甲公司','项目','P1','项目一'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司','银行账户','B1','示例银行B1']])
        p = subprocess.Popen(self.命令('--判断目录', 交换二, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = 交换二/'待判断.json'
        end = time.monotonic() + 10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(f'余额多候选应生成交接清单：{p.communicate(timeout=5)}')
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if set(x['可选']) == {'部门', '项目'}]
        self.assertEqual(len(items), 1, f'余额无偏好多项应交接：{清单["事项"]}')
        self.写入('余额交接/判断.json', {'批次': 清单['批次'], '选择': {
            str(it['编号']): {'维度': '项目' if '项目' in it['可选'] else it['可选'][0], '依据': '余额指定一套'}
            for it in 清单['事项']}})
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        rows = self.结果('科目余额表', '余额表')[1:]
        明细 = [r for r in rows if r[0] == '6999' and r[2]]
        self.assertEqual([(r[2], r[3]) for r in 明细], [('P1', '项目一')], f'余额交接后只出一套：{rows}')

    def test_销售费用仅银行或合同原标签与空占位标签为空(self):
        self.原表('序时账', [
            ['销售费用', '6601', '银行账号:B01,乙行', 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['销售费用', '6601', '银行账户:B02,丙行', 200, 0, '2025-03-01', '2', '甲厂'],
            self.配平行('2', 200),
            ['销售费用', '6601', '银行:B03,甲行', 300, 0, '2025-03-01', '3', '甲厂'],
            self.配平行('3', 300),
            ['销售费用', '6601', '合同:T01,示例', 400, 0, '2025-03-01', '4', '甲厂'],
            self.配平行('4', 400),
            ['销售费用', '6601', '客户:;部门:—', 500, 0, '2025-03-01', '5', '甲厂'],
            self.配平行('5', 500)])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        行 = [r for r in self.结果('序时账', '序时账')[1:] if str(r[4]) == '6601']
        self.assertEqual([(r[8], r[9]) for r in 行], [
            ('B01', '乙行'), ('B02', '丙行'), ('B03', '甲行'), ('T01', '示例'), (None, None)])
        来源 = [r for r in self.结果('清洗核对', '序时账来源')[1:] if str(r[5]) == '6601']
        self.assertEqual([r[7] for r in 来源], ['银行账号', '银行账户', '银行', '合同', None])
        待核 = self.结果('清洗核对', '待核记录')[1:]
        self.assertFalse([r for r in 待核 if str(r[2]) == '6601'], f'仅空占位或原标签不应误报待核：{待核}')

    def test_十段项目占位跳过且借款仅部门不硬找贷款行(self):
        self.十段表([
            ['001.0.D08.6601.0.0.9999.0.0.0', '测试公司.缺省.部门八.销售费用.-.缺省.缺省.缺省.缺省.缺省', '销售费用', 100, 0, '2025-03-01', '1'],
            ['001.0.D09.6601.0.0.0099.0.0.0', '测试公司.缺省.部门九.销售费用.-.缺省.重分类-项目段.缺省.缺省.缺省', '销售费用', 200, 0, '2025-03-01', '2'],
            ['001.0.D10.2001.0.0.0.0.0.0', '测试公司.缺省.十部.短期借款.-.缺省.缺省.缺省.缺省.缺省', '短期借款', 300, 0, '2025-03-01', '3']])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8:10], ('D08', '部门八'))
        self.assertEqual(凭证['2'][8:10], ('D09', '部门九'))
        self.assertEqual(凭证['3'][8:10], ('D10', '十部'))
        来源 = {r[6]: r for r in self.结果('清洗核对', '序时账来源')[1:] if r[6]}
        self.assertEqual(来源['001.0.D10.2001.0.0.0.0.0.0'][7], '部门')

    def test_无实际维度年度币种利息分录三空且无待核(self):
        self.写入('规则.json', {'1001': ['库存现金', '币种', 'currency']})
        self.原表('序时账', [
            ['本年利润', '4103010101', None, 100, 0, '2025-03-01', '1', '甲厂'],
            self.配平行('1', 100),
            ['库存现金', '1001', None, 50, 0, '2025-03-01', '2', '甲厂'],
            self.配平行('2', 50),
            ['应付利息-长期借款利息-正常利息', '2231020101', None, 30, 0, '2025-03-01', '3', '甲厂'],
            self.配平行('3', 30)])
        p = self.执行('--科目规则', self.目录/'规则.json', '--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        codes = {'4103010101', '1001', '2231020101'}
        行 = [r for r in self.结果('序时账', '序时账')[1:] if str(r[4]) in codes]
        self.assertEqual(len(行), 3)
        for r in 行:
            self.assertEqual(r[8:10], (None, None), f'{r[4]}无实际维度不应填入年份币种或利息对象：{r}')
        来源 = [r for r in self.结果('清洗核对', '序时账来源')[1:] if str(r[5]) in codes]
        self.assertTrue(来源)
        self.assertTrue(all(r[7] is None for r in 来源), f'无实际维度来源标签应为空：{来源}')
        待核 = self.结果('清洗核对', '待核记录')[1:]
        self.assertEqual([(r[2],r[3]) for r in 待核 if str(r[2]) in codes], [('4103010101','源表未提供可确认的一级科目名称')])
        self.assertEqual(len(待核), 1)


    def test_专用余额客商优先与部门真实来源标签(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','6601','销售费用',300,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,300,'甲公司'],
            ['2025-03-02','记','2','3','2202','应付账款',0,200,'甲公司'],
            ['2025-03-02','记','2','4','1002','银行存款',200,0,'甲公司']],
            [['2025-03-01','记','1','1','6601','销售费用',300,0,'甲公司','客户','C1','甲客户'],
             ['2025-03-02','记','2','3','2202','应付账款',0,200,'甲公司','供应商','S1','甲供应商']],
            [['6601','销售费用','借','是',1,0,300,0,300,'甲公司'],
             ['2202','应付账款','贷','是',1,0,0,200,200,'甲公司'],
             ['1002','银行存款','借','是',1,500,200,300,400,'甲公司']],
            [['6601','销售费用','借','是',1,0,300,0,300,'甲公司','客户','C1','甲客户'],
             ['6601','销售费用','借','是',1,0,300,0,300,'甲公司','项目','P1','项目一'],
             ['6601','销售费用','借','是',1,0,300,0,300,'甲公司','部门','D1','部门一'],
             ['2202','应付账款','贷','是',1,0,0,200,200,'甲公司','客户','C9','客户九'],
             ['2202','应付账款','贷','是',1,0,0,200,200,'甲公司','供应商','S2','乙供应商'],
             ['2202','应付账款','贷','是',1,0,0,200,200,'甲公司','部门','D2','采购部'],
             ['1002','银行存款','借','是',1,500,200,300,400,'甲公司','银行账户','B1','示例银行']])
        p = self.执行()
        self.assertEqual(p.returncode, 0, p.stderr)
        rows = self.结果('科目余额表', '余额表')[1:]
        for code, expected in (('6601', ('C1', '甲客户')), ('2202', ('S2', '乙供应商'))):
            details = [(r[2], r[3]) for r in rows if r[0] == code and r[2]]
            self.assertEqual(details, [expected], f'{code}应只选优先客商一套：{rows}')
        来源 = [r for r in self.结果('清洗核对', '余额表来源')[1:] if r[5] in ('6601', '2202')]
        for code, label, name in (('6601', '客户', '甲客户'), ('2202', '供应商', '乙供应商')):
            hit = [r for r in 来源 if r[5] == code and r[9] == name]
            self.assertTrue(hit and all(r[7] == label for r in hit), f'{code}明细来源标签应为{label}：{来源}')
        汇总无对象 = [r for r in 来源 if r[8] is None and r[9] is None and r[11] is not None]
        self.assertTrue(汇总无对象)
        self.assertTrue(all(r[7] is None for r in 汇总无对象), f'科目汇总无对象来源不应填标签：{汇总无对象}')

    def test_专用余额中性客商并列交接且普通余额不混入(self):
        sys.path.insert(0, str(Path(f.入口).parent))
        from 读取账表 import 行 as 账行, 表 as 账表, 位置 as 账位置
        from 批量判断 import 汇集疑点
        def 余额簿(补充核对):
            rows = [账行(账位置('源', '余额', i), ('甲', '', '', '6999'), {4: '零星支出'}, (0, 0, 10, 10),
                         辅助记录=dim, 行类型='辅助明细')
                    for i, dim in enumerate((('部门', 'D1', '一部'), ('项目', 'P1', '项目一')), 2)]
            return 账表('余额表', '源', '余额', 1, {}, rows, [], '2025-03~2025-03', [], '专用格式', 补充核对)
        rules = {'6999': ('辅助维度待核', '维度待核')}
        names = {'6999': '零星支出'}
        self.assertEqual(汇集疑点([余额簿(None)], rules, names, 2), [], '普通余额表不应走专用余额维度选择交接')
        self.assertEqual(len(汇集疑点([余额簿([])], rules, names, 2)), 1, '专用余额多候选应进入交接')

        self.专用辅助表([
            ['2025-03-01','记','1','1','3999','往来过渡',100,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,100,'甲公司']],
            [],
            [['3999','往来过渡','借','是',1,0,100,0,100,'甲公司'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司']],
            [['3999','往来过渡','借','是',1,0,100,0,100,'甲公司','客户','C1','甲客户'],
             ['3999','往来过渡','借','是',1,0,100,0,100,'甲公司','供应商','S1','乙供应商'],
             ['3999','往来过渡','借','是',1,0,100,0,100,'甲公司','部门','D1','一部'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司','银行账户','B1','示例银行']])
        交换二 = self.目录/'中性余额交接'
        p = subprocess.Popen(self.命令('--判断目录', 交换二, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = 交换二/'待判断.json'
        end = time.monotonic() + 10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(f'中性余额客商并列应交接：{p.communicate(timeout=5)}')
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if x['科目编码'] == '3999']
        self.assertEqual(len(items), 1, f'中性科目客户供应商应合并为一条：{清单["事项"]}')
        self.assertEqual(set(items[0]['可选']), {'客户', '供应商'})
        self.写入('中性余额交接/判断.json', {'批次': 清单['批次'], '选择': {
            str(it['编号']): {'维度': '供应商', '依据': '指定供应商'} for it in items}})
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        明细 = [(r[2], r[3]) for r in self.结果('科目余额表', '余额表')[1:] if r[0] == '3999' and r[2]]
        self.assertEqual(明细, [('S1', '乙供应商')])

    def test_序时与余额相同候选元组合并一次交接(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','6999','零星支出',100,0,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',0,100,'甲公司']],
            [['2025-03-01','记','1','1','6999','零星支出',60,0,'甲公司','场馆','H1','一号馆'],
             ['2025-03-01','记','1','1','6999','零星支出',40,0,'甲公司','展台','Z1','一号展台']],
            [['6999','零星支出','借','是',1,0,100,0,100,'甲公司'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司']],
            [['6999','零星支出','借','是',1,0,60,0,60,'甲公司','场馆','H1','一号馆'],
             ['6999','零星支出','借','是',1,0,40,0,40,'甲公司','展台','Z1','一号展台'],
             ['1002','银行存款','借','是',1,100,0,100,0,'甲公司','银行账户','B1','示例银行']])
        p0 = self.执行()
        self.assertNotEqual(p0.returncode, 0, '未选定多候选且未给判断目录时必须报错')
        交换二 = self.目录/'合并交接'
        p = subprocess.Popen(self.命令('--判断目录', 交换二, '--等待秒数', '8'),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding='utf-8')
        path = 交换二/'待判断.json'
        end = time.monotonic() + 10
        while not path.exists() and p.poll() is None and time.monotonic() < end:
            time.sleep(.05)
        if not path.exists():
            self.fail(f'应生成交接清单：{p.communicate(timeout=5)}')
        清单 = json.loads(path.read_text(encoding='utf-8-sig'))
        items = [x for x in 清单['事项'] if x['科目编码'] == '6999']
        self.assertEqual(len(items), 1, f'序时与余额候选元组相同应只交接一次：{清单["事项"]}')
        self.assertEqual(set(items[0]['可选']), {'场馆', '展台'})
        表种 = {e['表种'] for e in items[0]['证据']}
        self.assertIn('序时账', 表种)
        self.assertTrue(any('余额表' in t for t in 表种), f'合并证据应包含余额：{表种}')
        self.写入('合并交接/判断.json', {'批次': 清单['批次'], '选择': {
            str(it['编号']): {'维度': '展台', '依据': '统一按展台'} for it in items}})
        out, err = p.communicate(timeout=20)
        self.assertEqual(p.returncode, 0, err or out)
        序时 = [r for r in self.结果('序时账', '序时账')[1:] if str(r[4]) == '6999']
        self.assertEqual(序时[0][8:10], ('Z1', '一号展台'))
        余额明细 = [(r[2], r[3]) for r in self.结果('科目余额表', '余额表')[1:] if r[0] == '6999' and r[2]]
        self.assertIn(('Z1', '一号展台'), 余额明细)
        self.assertNotIn(('H1', '一号馆'), 余额明细)

    def test_专用借款客户与部门候选不走loan且贷款行保留(self):
        self.专用辅助表([
            ['2025-03-01','记','1','1','2001','短期借款',0,100,'甲公司'],
            ['2025-03-01','记','1','2','1002','银行存款',100,0,'甲公司'],
            ['2025-03-02','记','2','3','2001','短期借款',0,200,'甲公司'],
            ['2025-03-02','记','2','4','1002','银行存款',200,0,'甲公司'],
            ['2025-03-03','记','3','5','2001','短期借款',0,300,'甲公司'],
            ['2025-03-03','记','3','6','1002','银行存款',300,0,'甲公司']],
            [['2025-03-01','记','1','1','2001','短期借款',0,100,'甲公司','客户','C1','甲客户'],
             ['2025-03-02','记','2','3','2001','短期借款',0,200,'甲公司','部门','D2','采购部'],
             ['2025-03-03','记','3','5','2001','短期借款',0,300,'甲公司','贷款银行','B3','示例银行']])
        p = self.执行('--判断目录', self.交换, '--等待秒数', 0)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertFalse((self.交换/'待判断.json').exists())
        凭证 = self.按凭证()
        self.assertEqual(凭证['1'][8:10], ('C1', '甲客户'))
        self.assertEqual(凭证['2'][8:10], ('D2', '采购部'))
        self.assertEqual(凭证['3'][8:10], ('B3', '示例银行'))
        来源 = {str(r[3]): r for r in self.结果('清洗核对', '序时账来源')[1:] if r[5] == '2001'}
        self.assertEqual([来源[k][7] for k in ('1', '3', '5')], ['客户', '部门', '贷款银行'])


if __name__ == '__main__':
    unittest.main()
