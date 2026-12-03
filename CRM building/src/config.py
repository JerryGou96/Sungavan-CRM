# -*- coding: utf-8 -*-
"""集中配置：所有路径、外部程序、凭证都从这里取，不再写死个人目录。

优先级：环境变量 > 默认值（均相对于本交付包根目录）。
可通过 .env（见 .env.example）或 shell 环境变量覆盖。
"""
import os

SRC_DIR = os.path.dirname(os.path.abspath(__file__))
PKG_DIR = os.path.dirname(SRC_DIR)

SCHEMA_PATH = os.environ.get('CRM_SCHEMA_PATH',
                            os.path.join(PKG_DIR, 'schema', 'tables.json'))
DATA_DIR = os.environ.get('CRM_DATA_DIR', os.path.join(PKG_DIR, 'data'))
DB_PATH = os.environ.get('CRM_DB_PATH', os.path.join(DATA_DIR, 'crm.sqlite3'))
OUTPUT_DIR = os.environ.get('CRM_OUTPUT_DIR', os.path.join(DATA_DIR, 'output'))

# 报价基准价本地 CSV（列：产品名, SKU, EAN, 价格, 最低售价(内部,不用), 每箱数量, 类别）
# 交付包里只提供空模板 data/templates/quote_prices.example.csv，不含任何真实价格。
QUOTE_CSV = os.environ.get('CRM_QUOTE_CSV',
                           os.path.join(DATA_DIR, 'quote_prices.csv'))

CHROME = os.environ.get(
    'CRM_CHROME',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome')  # macOS 默认；Linux/Windows 自行覆盖

# local（默认，零外部依赖）| workbuddy（回迁到原 WorkBuddy 资料库插件）
DB_BACKEND = os.environ.get('CRM_DB_BACKEND', 'local')

# 在线刷新腾讯文档报价总表：默认关闭，只用本地 CSV
TDOC_ONLINE = os.environ.get('CRM_TDOC_ONLINE', '0') == '1'
TDOC_FILE_ID = os.environ.get('CRM_TDOC_FILE_ID', '')      # 填自己的腾讯文档 file_id
TDOC_SHEET_ID = os.environ.get('CRM_TDOC_SHEET_ID', '')   # 填自己的子表 id
TDOC_HEADER_ROW = int(os.environ.get('CRM_TDOC_HEADER_ROW', '4'))
TDOC_URL = os.environ.get('CRM_TDOC_URL', 'https://docs.qq.com/sheet/<your-file-id>')

# 《客户订单情况》Excel 的搜索位置（price_lib / unfulfilled_lib 自动找最新一份）
EXCEL_GLOBS = [
    os.environ.get('CRM_EXCEL_GLOB', os.path.join(DATA_DIR, '客户订单情况*.xlsx')),
]

# 企业微信（可选通道）。不提供任何默认值，避免把个人 UID 写进代码。
WECOM_SELF_UID = os.environ.get('WECOM_SELF_UID', '')
WECOM_ENABLED = os.environ.get('CRM_WECOM_ENABLED', '0') == '1'

# 本地 Web 服务
WEB_HOST = os.environ.get('CRM_WEB_HOST', '127.0.0.1')
WEB_PORT = int(os.environ.get('CRM_WEB_PORT', '8765'))


def ensure_dirs():
    for p in (DATA_DIR, OUTPUT_DIR):
        os.makedirs(p, exist_ok=True)
