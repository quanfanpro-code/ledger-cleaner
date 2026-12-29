"""保留原验收命令，复用技能正式校验入口。"""
import argparse
import json
import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from 原表复核 import 对照, 对齐字段, 读页, 唯一, 分

if __name__=='__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    for key in ('原表目录','版式','成果目录'):
        cli.add_argument(key,type=Path)
    cli.add_argument('--对照目录',type=Path)
    args = cli.parse_args()
    print(json.dumps(对照(args.原表目录,args.版式,args.成果目录,args.对照目录),ensure_ascii=False,default=str))
