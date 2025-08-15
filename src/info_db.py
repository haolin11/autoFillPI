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
        }
        with self._connect() as conn:
            conn.executemany(
                'INSERT INTO info(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
                list(demo.items()),
            )
            conn.commit()
