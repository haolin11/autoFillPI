## PC端自动表格填写原型（Windows）

本项目提供一个最小可运行原型：
- 基于 SQLite 的个人信息库
- 自动识别并填充 Word/Excel 表格（优先 Content Controls/书签/命名区域/表头或“标签-值”行）
- 同义词与模糊匹配的语义字段映射
- 简单的推理（例如：根据城市推断常见邮编占位）

### 环境要求
- Windows 10/11
- 已安装 Microsoft Office（用于 COM 自动化）
- Python 3.9+

### 安装
```bash
python -m venv .venv
.\.venv\Scripts\activate
.\.venv\Scripts\pip install -r requirements.txt
```

### 初始化与演示
```bash
.\.venv\Scripts\python -m src.app init-db
.\.venv\Scripts\python -m src.app seed-demo
.\.venv\Scripts\python -m src.app show-db
```

### 自动填充
- Word（请先打开目标文档并激活窗口）：
```bash
.\.venv\Scripts\python -m src.app fill-word
```
- Excel（请先打开目标工作簿并激活窗口）：
```bash
.\.venv\Scripts\python -m src.app fill-excel
```

### 字段识别策略
- Word：
  - 优先 Content Controls 的 `Title/Tag`
  - 其次 `书签名称`
  - 兜底：形如 `{{字段名}}` 的占位符
- Excel：
  - 优先命名区域（Named Range）
  - 其次首行表头（向第2行填充）
  - 或两列“标签-值”行（在值列填充）

### 自定义信息库
```bash
.\.venv\Scripts\python -m src.app set 姓名 张三
.\.venv\Scripts\python -m src.app set 手机 13800138000
```

### 重要说明
- 该原型直接通过 Windows COM 控制当前已打开的 Word/Excel。
- 语义映射通过同义词与模糊匹配（RapidFuzz），避免仅靠关键字。
- 邮编推断仅为占位逻辑，可按需扩展。
