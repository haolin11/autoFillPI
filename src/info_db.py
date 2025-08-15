import os
import sqlite3
from typing import Dict, Optional


class InfoDB:
    def __init__(self, db_path: Optional[str] = None) -> None:
        base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
        data_dir = os.path.join(base_dir, 'data')
        os.makedirs(data_dir, exist_ok=True)
        self.db_path = db_path or os.path.join(data_dir, 'info.db')

    def _connect(self) -> sqlite3.Connection:
        return sqlite3.connect(self.db_path)

    def init_schema(self) -> None:
        with self._connect() as conn:
            conn.execute(
                'CREATE TABLE IF NOT EXISTS info (key TEXT PRIMARY KEY, value TEXT)'
            )
            conn.commit()

    def upsert(self, key: str, value: str) -> None:
        with self._connect() as conn:
            conn.execute(
                'INSERT INTO info(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
                (key, value),
            )
            conn.commit()

    def load_all(self) -> Dict[str, str]:
        with self._connect() as conn:
            cur = conn.execute('SELECT key, value FROM info')
            return {row[0]: row[1] for row in cur.fetchall()}

    def seed_demo(self) -> None:
        demo = {
            '姓名': '张三',
            '手机': '13800138000',
            '邮箱': 'zhangsan@example.com',
            '地址': '北京市朝阳区示例路99号示例大厦1001室',
            '省': '北京市',
            '市': '北京市',
            '公司': '示例科技有限公司',
            '职位': '研发工程师',
            # 基本信息
            '考生编号': '202599990001',
            '姓名': '张三',
            '性别': '男',
            '出生日期': '1997-02-02',
            '民族': '汉族',
            '婚姻状况': '未婚',
            '政治面貌': '共青团员',
            '籍贯': '天津市',
            '身份证': '11010119970202001X',

            # 学历学位（本科/学士）
            '学士学位单位': '天津大学',
            '本科毕业单位': '天津大学',
            '本科毕业专业': '计算机科学与技术',
            '本科毕业证书编号': 'B2021000123',
            '学士学位证书编号': 'X2021000456',

            # 学历学位（硕士）
            '硕士学位单位': '南开大学',
            '获得硕士学位年月': '2024-06',
            '硕士毕业单位': '南开大学',
            '硕士毕业专业': '软件工程',
            '硕士毕业证书编号': 'M2024000789',
            '硕士学位证书编号': 'SM2024000888',

            # 档案与通讯
            '人事档案单位': '天津市人才服务中心',
            '人事档案单位地址': '天津市和平区示例路88号',
            '现工作单位': '天津示例科技有限公司',
            '通讯地址': '天津市南开区科研街1号A座',
            '邮编': '300000',
            '联系电话': '13800138000',

            # 报考信息
            '报考学院': '智能与计算学部',
            '报考专业': '计算机科学与技术',
            '报考类别': '非定向就业',
            '导师': '李四',
            '考生来源': '应届硕士毕业生',

            # 其他
            '最高学历时间': '2024-06',
        }
        with self._connect() as conn:
            conn.executemany(
                'INSERT INTO info(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
                list(demo.items()),
            )
            conn.commit()
