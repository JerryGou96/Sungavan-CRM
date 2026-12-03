# 无人机销售 CRM · 独立可运行版

> 把原本跑在 **WorkBuddy 云端资料库 + 工作台发布页** 上的无人机销售 CRM，
> 完整改造成 **本地 SQLite + Python 标准库 Web 服务**。
> Clone 下来三条命令即可运行，页面、14 张表、全部同步/出图脚本都在。
>
> ⚠️ **本交付包不含任何真实业务数据**：没有客户名单、订单、成交价、回款金额、
> 联系人、地址，也没有任何账号凭证、私有文档 ID 或个人路径。所有客户名均为占位示例。

---

## 0. 这是什么 / 不是什么

| | 说明 |
|---|---|
| ✅ **是** | 一套**脱离 WorkBuddy 平台也能运行**的完整 CRM：14 张表、166KB 工作台页面、订单同步、历史成交价、基准报价、未履约订单、库存报价图、回款图、小勾问答。 |
| ✅ **是** | 一个**可复现的交接包**：代码 ↔ 表 ↔ 外部依赖的对应关系全部写在 `docs/`，表结构在 `schema/tables.json`，数据可一键导出/导入。 |
| ❌ **不是** | 一个纯前端静态站点。页面需要 `web/serve.py` 提供数据 API（已内置，零第三方 Web 框架）。 |
| ❌ **不是** | 原 WorkBuddy 云端系统的镜像。原系统的 14 张表在云端资料库、页面靠平台 SDK 注入；本版把这两层都换成了本地实现，**数据不互通**，需要按 §6 迁移。 |
| ❌ **不含** | 任何真实经营数据、腾讯文档在线授权、企业微信会话存档、macOS Vision OCR 的模型文件。这些是可选能力，见 §7。 |

**改造思路**：保留原有全部业务脚本与页面代码，**只替换数据访问层与外部依赖入口**。
`src/dbx.py` 保持和原版完全相同的函数签名，默认指向本地 SQLite；
`src/tdoc_local.py` 用本地 CSV 模拟腾讯文档 CLI 的入参/出参；
`web/sdk_shim.js` 复刻平台注入的 `window.__SMART_PAGE__.database`。
因此 15 个生产脚本里，绝大多数业务逻辑一行未改。

---

## 1. 快速开始（3 步）

环境：Python 3.9+（macOS / Linux / Windows 均可），无需数据库服务、无需 Node。

```bash
# ① 安装可选依赖（只用于 Excel 同步与出图；Web 服务和数据层零依赖）
pip install -r requirements.txt

# ② 初始化 14 张空表
python3 scripts/init_db.py

# ③ 启动本地服务
python3 web/serve.py
```

浏览器打开 **http://127.0.0.1:8765** —— 完整工作台页面即可使用。

验证安装：

```bash
python3 scripts/smoke_test.py      # 13 项检查，应全部 ✅
python3 scripts/export_data.py     # 导出当前全部表为 CSV
```

> 端口/主机/数据库路径都可以用环境变量覆盖，见 `.env.example`。

---

## 2. 目录结构

| 路径 | 内容 |
|---|---|
| `README.md` | 本文件，主入口 |
| `src/crm.html` | 工作台页面源码（166KB，纯自包含 HTML，零外部资源） |
| `src/*.py` | 19 个 Python 文件：15 个生产脚本 + 本地化新增的 `config.py` / `local_db.py` / `dbx.py` / `tdoc_local.py` |
| `web/serve.py` | 本地 Web 服务（Python 标准库 `http.server`） |
| `web/sdk_shim.js` | 页面 SDK 兼容层，复刻 `db.query/addRecord/updateRecord/getSchema/onUpdated` |
| `schema/tables.json` | **14 张表的权威定义**：ID、字段、类型、select 选项（已脱敏） |
| `config/customers.json` | 客户 sheet 名 / 别名映射（占位，改成你自己的） |
| `scripts/init_db.py` | 一键建空表 |
| `scripts/import_data.py` | 从 CSV 导入自有数据（`--templates` 先生成表头模板） |
| `scripts/export_data.py` | 全量导出 14 张表为 CSV |
| `scripts/smoke_test.py` | 端到端冒烟测试 |
| `data/templates/quote_prices.example.csv` | 报价基准价 CSV 模板（空数据） |
| `docs/01` ~ `docs/05` | 架构、表字典、代码↔表映射、SOP、限制与迁移 |
| `.env.example` / `requirements.txt` / `.gitignore` | 配置与依赖 |

运行后自动生成（已 gitignore，不会进仓库）：`data/crm.sqlite3`、`data/quote_prices.csv`、`data/output/`。

---

## 3. 数据怎么来（本包不含业务数据）

三种方式，任选：

**A. 直接在页面录入** —— 起服务后，用页面里的表单添加订单 / 回款 / 库存 / 售价 / 联系人，
保存即写入本地 SQLite。

**B. CSV 批量导入**

```bash
python3 scripts/import_data.py --templates     # 在 data/import/ 生成 14 个只有表头的 CSV
# 填入自有数据（首行 = 字段名，与 schema/tables.json 一致）
python3 scripts/import_data.py                # 导入全部
python3 scripts/import_data.py --table ord --replace   # 只导订单表，导入前清空
```

**C. 从原 WorkBuddy 系统迁移** —— 见 §6。

**报价基准价**（出库存报价图必需）：编辑 `data/quote_prices.csv`，
列顺序 `产品名 | SKU | EAN | 价格 | 最低售价 | 每箱数量 | 产品类别`，
第 5 行是表头、第 6 行起是数据（与腾讯文档导出结构一致）。
**E 列「最低售价」是内部参考，绝不进入任何客户物料**，脚本已按此规则处理。
首次运行 `quote-sync` 会自动从 `data/templates/` 复制空模板。

---

## 4. 架构一页速览

```
【数据源】                 【脚本层】                 【数据层】           【展示层】
报价基准价 CSV ─────┐                          ┌ 通用报价表 ───────┐
  (或可选腾讯文档)  ├─→ build_quote_image_v2 ──┤                    ├─→ crm.html
客户订单情况 Excel ─┘        .py                └ 报价图快照 ───────┘   (本地 serve.py
                            │ 写快照 + 回写价格                ↑        + sdk_shim.js)
                            ↓                                 │
                     daily_sync.py ──────→ 客户/订单/回款/库存/售价   │
                     price_lib.py ───────→ 客户历史成交价              │
                     unfulfilled_lib.py ─→ 未履约订单                  │
                     osd_ocr/osd_image.py → 待回款明细 → 回款图         │
                                                                      │
                     全部经 src/dbx.py ──→ src/local_db.py ──→ SQLite ─┘
```

**单一事实源原则**：凡是给客户看的东西（报价图、回款图）只有一份计算方。
报价图的唯一计算方是 `build_quote_image_v2.py`，页面**只读它写好的快照表**，不自己算。

详见 `docs/01_架构与数据流.md`。

---

## 5. 常用命令

所有命令在 `src/` 目录下执行（或把 `src/` 加入 PYTHONPATH）。

```bash
# --- 页面 ---
python3 ../web/serve.py                       # 起本地服务

# --- 数据 ---
python3 ../scripts/init_db.py                 # 建 14 张空表
python3 ../scripts/export_data.py             # 导出全表 CSV
python3 scripts/../scripts/smoke_test.py      # 冒烟测试

# --- 订单 Excel 同步（全套 CRM 更新）---
python3 crm_cli.py file "<Excel路径>"         # 一次文件 = 全套同步（自动出图）
python3 daily_sync.py <Excel路径> --recent 40            # dry-run，只报差异
printf 'y\n' | python3 daily_sync.py <Excel路径> --apply --recent 40   # 写入

# --- 查询 / 出图 ---
python3 crm_cli.py price <客户> <型号关键词>   # 客户历史最低价 / 价格时间线
python3 crm_cli.py quote <关键词>              # 产品基准价 / 箱规 / SKU / EAN
python3 crm_cli.py unf [客户|关键词]           # 未履约订单
python3 crm_cli.py offers [Excel]              # 生成库存报价图 PNG
python3 crm_cli.py osd [客户]                  # 生成回款图 PNG
python3 crm_cli.py ask                         # 小勾问答待办

# --- 刷新派生表 ---
python3 crm_cli.py price-sync                  # 重建历史成交价
python3 crm_cli.py unf-sync                   # 重建未履约订单
python3 crm_cli.py quote-sync                 # 从报价 CSV 刷新通用报价表
```

> `daily_sync.py` 必须管道喂 `y`（`printf 'y\n' |`），否则 stdin 判 tty 会卡住。

完整 SOP 与踩坑见 `docs/04_SOP_日常操作.md`。

---

## 6. 从原 WorkBuddy 系统迁移

原系统的 14 张表在 WorkBuddy 云端资料库，本版在本地 SQLite，**表 ID 沿用原值**
（仅为保持页面与脚本里的字面量引用一致，不指向任何云端资源）。

1. 在原环境用 `scripts/export_data.py` 的对应版本（或资料库导出）把 14 张表导成 CSV。
2. 把 CSV 放到本包 `data/import/<表key>.csv`（表 key 见 `schema/tables.json`）。
3. `python3 scripts/import_data.py --replace`。
4. `python3 scripts/smoke_test.py` 确认行数一致。
5. 起服务核对页面 KPI 与明细。

若仍想连回原云端资料库：`CRM_DB_BACKEND=workbuddy` 会让 `dbx.py` 走原插件 CLI
（需本机已登录 WorkBuddy），但**换机/换账号即失效**，不推荐新环境使用。

---

## 7. 已知限制

| 能力 | 本地版状态 |
|---|---|
| 14 张表 / 页面 / 订单同步 / 查询 / 报价图 / 回款图 | ✅ 完全可用 |
| 腾讯文档在线报价总表 | 默认关闭，改读本地 CSV；设 `CRM_TDOC_ONLINE=1` + 自己的文档 ID 可开启（需已登录 WorkBuddy 腾讯文档插件） |
| 企业微信自动收文件 / 发回执 | 可选通道，默认关闭。读消息需企业开通「会话存档」，一般环境不可用；`folder_watch.py` 的本地文件夹投递仍可用 |
| 回款截图 OCR（`osd_ocr.py`） | 依赖 macOS Vision（pyobjc），**仅 macOS**；其他平台请用 `osd_import.py` 走 Excel/CSV 导入 |
| 出图 HTML→PNG | 依赖本机 Chrome headless，路径可用 `CRM_CHROME` 覆盖 |
| 「小勾助手」的大模型推理 | 页面端本来就是「信箱」模式（查表类本地秒回、推理类写表等人工处理），本版保持一致 |
| 多人协同 / 权限 / 公网访问 | 无。默认只监听 `127.0.0.1`，是单用户本地工具 |

详见 `docs/05_已知限制与迁移.md`。

---

## 8. 安全与脱敏说明

- 所有客户名称在 `schema/tables.json`、`config/customers.json` 与代码注释中均为
  **示例客户A~G** 占位；`select` 选项里的真实客户名单已全部替换。
- 不写入任何真实金额、地址、联系人、电话、邮箱、PO/PI 号。
- 不含腾讯文档 `file_id` / `sheet_id`、企微用户 ID、任何 token 或密钥。
- 代码中不含 `/Users/<某人>/...` 之类的个人绝对路径；所有路径经 `src/config.py` 集中配置，默认相对包根目录。
- 使用者自己的数据落在 `data/crm.sqlite3` 与 `data/import|export/`，均已 `.gitignore`。
- ⚠️ **本地版默认无鉴权、只监听 127.0.0.1**。若改成监听公网或部署到服务器，
  请自行加访问控制；填入真实业务数据后，本目录等同于客户名单与价格库，请勿随意外发。

---

## 9. 文档索引

| 文档 | 内容 |
|---|---|
| `docs/01_架构与数据流.md` | 四层架构、单一事实源、SDK 契约、表之间的业务关系图 |
| `docs/02_数据表字典.md` | 14 张表逐字段定义、类型、select 选项、口径与写入方 |
| `docs/03_代码与表映射.md` | **代码 ↔ 表 ↔ 外部服务** 完整对应表、表 ID 索引、模块依赖 |
| `docs/04_SOP_日常操作.md` | 同步 / 出图 / 改页面 / 踩坑清单 |
| `docs/05_已知限制与迁移.md` | 平台差异、可选能力、迁移检查表 |
