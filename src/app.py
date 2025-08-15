import argparse
from colorama import Fore, Style

from .info_db import InfoDB
from .inference import enrich_info
from .word_fill import fill_active_word_from_db
from .excel_fill import fill_active_excel_from_db


def cmd_init_db(_):
    db = InfoDB()
    db.init_schema()
    print(Fore.GREEN + '已初始化个人信息库 (SQLite).' + Style.RESET_ALL)


def cmd_seed_demo(_):
    db = InfoDB()
    db.init_schema()
    db.seed_demo()
    print(Fore.GREEN + '已写入演示数据.' + Style.RESET_ALL)


# def cmd_seed_phd(_):
#     db = InfoDB()
#     db.init_schema()
#     db.seed_phd_form_demo()
#     print(Fore.GREEN + '已写入博士登记表伪数据.' + Style.RESET_ALL)


def cmd_show_db(_):
    db = InfoDB()
    items = db.load_all()
    for k, v in items.items():
        print(f'{k}: {v}')


def cmd_set(args):
    db = InfoDB()
    db.init_schema()
    db.upsert(args.key, args.value)
    print(Fore.GREEN + f'已设置 {args.key} = {args.value}' + Style.RESET_ALL)


def cmd_fill_word(_):
    db = InfoDB()
    data = enrich_info(db.load_all())
    try:
        filled = fill_active_word_from_db(data)
        print(Fore.GREEN + f'Word 填充完成：{filled} 个字段' + Style.RESET_ALL)
    except RuntimeError as e:
        print(Fore.YELLOW + str(e) + Style.RESET_ALL)


def cmd_fill_excel(_):
    db = InfoDB()
    data = enrich_info(db.load_all())
    try:
        filled = fill_active_excel_from_db(data)
        print(Fore.GREEN + f'Excel 填充完成：{filled} 个字段' + Style.RESET_ALL)
    except RuntimeError as e:
        print(Fore.YELLOW + str(e) + Style.RESET_ALL)


def build_parser():
    parser = argparse.ArgumentParser(prog='autoform', description='PC端 Word/Excel 自动填写原型')
    sub = parser.add_subparsers(dest='cmd', required=True)

    p1 = sub.add_parser('init-db', help='初始化数据库')
    p1.set_defaults(func=cmd_init_db)

    p2 = sub.add_parser('seed-demo', help='写入演示数据')
    p2.set_defaults(func=cmd_seed_demo)

    p3 = sub.add_parser('show-db', help='查看所有字段')
    p3.set_defaults(func=cmd_show_db)

    p4 = sub.add_parser('set', help='设置一个字段')
    p4.add_argument('key')
    p4.add_argument('value')
    p4.set_defaults(func=cmd_set)

    p5 = sub.add_parser('fill-word', help='填充当前激活的 Word 文档')
    p5.set_defaults(func=cmd_fill_word)

    p6 = sub.add_parser('fill-excel', help='填充当前激活的 Excel 工作簿')
    p6.set_defaults(func=cmd_fill_excel)

    return parser


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    args.func(args)


if __name__ == '__main__':
    main()
