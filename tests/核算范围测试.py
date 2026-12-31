import sys,unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from 读取账表 import 行,表,输入错误
import 清洗账表 as cleaner

def item(k,title,d,aux=''):
    return 行(d,('户','','',k),{4:title},(0,d,0,d),维度原文=aux)

def read(rows,**rules):
    book=表('余额表','源','表',1,{'维度组合':1},rows,[],'2025',[],'')
    book.行规则=rules
    cleaner.识别分户余额(book)
    return book.行

class 科目与对象(unittest.TestCase):
    def test_空对象不能凭行序升级(self):
        with self.assertRaises(输入错误):
            read([item('A','甲',5),item('A','甲',5,'对象')])
    def test_同额同名明细保留次数(self):
        rows=read([item('X','甲',5),item('X','甲',5)],全为明细=True)
        self.assertEqual([x.金额[1] for x in rows],[10,5,5])
    def test_平行口径不能叠加(self):
        rows=read([item('X','甲',5,'甲'),item('X','甲',5,'乙'),item('X','甲',10,'丙')],
                  全为明细=True,分组={'部门':['甲','乙'],'客户':['丙']})
        self.assertEqual(rows[0].金额[1],10)
        self.assertEqual([r.维度组 for r in rows[1:]],['部门','部门','客户'])
    def test_同额无标志应当隔离(self):
        with self.assertRaises(输入错误):read([item('A','甲',5),item('A','甲',5)])
    def test_合成保留双边(self):
        rows=[item('x','借贷',500),item('x','借贷',500)]
        for r in rows:r.原始六列=(20,20,500,0,520,20)
        self.assertEqual(read(rows,全为明细=True)[0].原始六列,(40,40,1000,0,1040,40))
    def test_辅助表单行不猜(self):
        with self.assertRaises(输入错误):read([item('A','合计',5)])
    def test_非前缀和缺父(self):
        rows=[item('Z','现金',10),item('6','现金\\本币',10),item('D','应收\\其他',5)]
        for r in rows:r.行类型='科目汇总'
        cleaner.建立目录(rows[::-1])
        self.assertEqual(rows[1].直接上级,'Z')
        self.assertEqual(rows[2].父状态,'未知')
if __name__=='__main__':unittest.main()
