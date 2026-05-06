# Agentic-Commerce-

Agentic-Commerce- 是一个基于 Flask 的智能采购与支付规则管理系统。用户可以用自然语言创建采购规则，系统通过 DeepSeek/OpenAI 兼容接口解析需求，并按照一次性、每日、每周、每月等计划执行采购模拟、记录交易、拒绝原因和日历事件。

## 功能特点

- 自然语言创建采购规则，例如“每个月15号在星巴克订购500g咖啡豆”
- 支持一次性、每日、每周、每月采购任务
- 支持商家白名单和商品库存管理
- 支持单次交易金额上限和用户自定义预算
- 自动选择符合条件的商家和商品
- 记录成功交易、拒绝交易和执行原因
- 提供日历视图查看计划任务与执行结果
- 数据双写到 MySQL 和 Excel，MySQL 不可用时可使用 Excel 兜底

## 技术栈

- Python
- Flask
- Bootstrap 5
- MySQL
- Excel / openpyxl
- schedule
- DeepSeek API / OpenAI SDK 兼容接口

## 项目结构

```text
.
├── app.py                         # Flask 主程序、路由、规则解析和调度逻辑
├── dual_store.py                  # MySQL + Excel 双写存储逻辑
├── cs.py                          # 日历写入测试脚本
├── html.py                        # 预留脚本文件
├── data/
│   ├── 01_merchants.xlsx          # 商家与库存数据
│   ├── 02_rules.xlsx              # 采购规则数据
│   ├── 03_transactions.xlsx       # 成功交易记录
│   ├── 04_rejected.xlsx           # 拒绝记录
│   └── 05_calendar.xlsx           # 日历事件记录
└── templates/
    ├── index.html                 # 首页 / 新增规则
    ├── dashboard.html             # 仪表盘
    ├── merchants.html             # 商家白名单
    ├── settings.html              # 系统设置
    ├── calendar.html              # 日历视图
    └── transaction_detail.html    # 交易详情
```

## 环境要求

- Python 3.9+
- MySQL 5.7+ 或 MySQL 8+
- 可访问 DeepSeek API

## 安装依赖

```bash
pip install flask schedule openai pymysql openpyxl
```

## 配置说明

### 1. 配置 DeepSeek API Key

建议使用环境变量，不要把真实密钥写死在代码里：

```bash
set DEEPSEEK_API_KEY=你的_API_KEY
```

PowerShell 可使用：

```powershell
$env:DEEPSEEK_API_KEY="你的_API_KEY"
```

### 2. 配置 MySQL

在 `dual_store.py` 中修改数据库连接信息：

```python
DB_CONFIG = {
    "host": "127.0.0.1",
    "port": 3306,
    "user": "root",
    "password": "你的数据库密码",
    "database": "agentic_db",
}
```

程序启动时会自动创建数据库和相关表。

## 启动项目

```bash
python app.py
```

启动后访问：

```text
http://127.0.0.1:5000
```

## 页面入口

- 首页：`/`
- 仪表盘：`/dashboard`
- 商家白名单：`/merchants`
- 系统设置：`/settings`
- 日历视图：`/calendar`

## 使用示例

可以在首页输入类似指令：

```text
每天帮我在星巴克买一杯咖啡豆，预算不超过500元
每周一在雀巢咖啡买速溶咖啡一盒，金额不超过100元
每月5号在蓝山咖啡采购咖啡礼盒，限额600元
明天和后天各买一份咖啡豆
```

系统会解析出商品、商家、数量、预算、执行时间和价格偏好，并生成对应规则。

## 数据存储机制

项目使用双写存储：

- 写入时同时写入 MySQL 和 Excel
- 读取时优先读取 MySQL
- 如果 MySQL 为空或不可用，会自动尝试从 Excel 读取
- 首次启动时会初始化 Excel 文件和 MySQL 表结构

## 注意事项

- 生产环境中不要把 API Key、数据库密码等敏感信息直接提交到 GitHub
- 当前项目适合课程演示、原型验证和本地测试
- 如果要部署到服务器，建议补充登录认证、权限控制、HTTPS 和更完善的异常处理

## GitHub

仓库地址：

```text
https://github.com/1609457965/Agentic-Commerce-
```
