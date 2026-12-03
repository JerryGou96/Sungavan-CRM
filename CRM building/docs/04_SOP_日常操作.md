# 04 · SOP 日常操作与踩坑清单

## 1. 每日订单 / 库存同步

**触发**：拿到新一份《客户订单情况》Excel。

```bash
cd src/

# ① 先 dry-run（必须，不写库）
python3 daily_sync.py <Excel路径> --recent 40 --dump

# ② 看差异摘要，确认新增/变更/单价异常
# ③ 确认后写入（必须管道喂 y，否则 stdin 判 tty 会卡住）
printf 'y\n' | python3 daily_sync.py <Excel路径> --apply --recent 40
```

或一条命令跑全套（小勾/微信通道用的就是这条）：

```bash
python3 crm_cli.py file "<Excel路径>"
```

它依次执行 ① 主表增量更新 → ② `price_lib` 重建历史成交价 →
③ `unfulfilled_lib` 重建未履约订单 → ④ 报价图快照 + 通用报价表回写 + 库存报价图 PNG，
末尾打印逐项 ✅/⚠️ 回执，**任一失败会点名报错**，主同步没写库则 ②③④ 全部跳过。

| 参数 | 作用 |
|---|---|
| （无 `--apply`） | dry-run，只报差异不写库 |
| `--recent N` | 只比对最近 N 笔**已存在**订单（默认 40）；新单无论日期新旧都录入 |
| `--all` | 关闭 recent 过滤，全量比对（隔一段时间跑一次兜底） |
| `--with-stamp` | 连「仅刷新更新时间」的库存行也写（默认关，开了曾白写 101 条） |
| `--dump` | 差异明细落 `last_diff.json` 供人工复核 |

**刻意不从订单 Excel 更新**（各有独立数据源，别自作主张）：
待回款明细、通用报价表的 SKU/EAN/类别/来源/备注与新产品、小勾问答、
客户/联系人/邮件模板等静态表。

### 1.1 同步后必做：过一遍图外异常

出图脚本会对「未匹配报价总表的产品 / 缺常规售价 / 别名指向不存在的产品」给出异常清单。
**不能直接忽视** —— 要么补进报价 CSV，要么确认是正常新产品，主动确认后再放行。

---

## 2. 生成库存报价图（给客户）

```bash
cd src/
python3 build_quote_image_v2.py <Excel路径>     # 不给路径时用 data/ 下的最新 Excel
python3 build_quote_image_v2.py --from-crm      # Excel 不在时从库存表兜底
# 或 python3 crm_cli.py offers [Excel]
```

规则硬要点（详见 `docs/01` 与脚本内注释）：

- 数据源 = Excel **倒数第二个 Sheet「美仓订单外库存」**，⚠️ **只认这一个 sheet**。
- 排除已售 / 已分配 / 零负库存 / 单独 Strap；不区分订单内外，按发货批次分行。
- 数量显示**件数(Units)/套装(Sets)**，不按箱；`*N` 实际件数 = 数量 × N。
- 售价权威源 = 报价 CSV 的价格列；**「最低售价」列绝不进客户图 / CRM**。
- 固定套装 `DJI Matrice 4TD + RC Plus 2 + Case Strap` = 整套 6,400 / Set，含背带不拆开。
- ETA：在美仓 `On Hand` / 清关 `3-5 Days` / 航班在途 `8-12 Days` /
  待确认航班 `12–15 Days`；「等待航班」优先于「发往美国」；同产品不同 ETA **必须分行**。
- 五列：`Product | Available Qty | Unit Price (USD) | ETA | Units / Carton (MOQ)`；
  长名换行；图内不得出现最低价 / 成本 / TBC / TBD / 内部备注。
- 日期按**北京时间**（`now_cst()`），不要直接用本机 `now()`。

---

## 3. 生成回款图（Outstanding Balance）

```bash
cd src/
python3 osd_import.py <Excel或CSV> --apply     # 非 macOS：导入待回款明细
python3 osd_ocr.py <截图> --apply              # macOS：OCR 回款截图后写库
python3 osd_image.py [客户名]                  # 出图（不带参数=全部客户）
# 或 python3 crm_cli.py osd [客户]
```

图规则硬要点：

1. **六列**：`PO | PI | Product | Qty | Unit Price (USD) | Outstanding Balance (USD)`（不是五列）。
2. `Qty` = 待回款数量；`Unit Price` = 该笔**实际成交单价**；金额两位小数 + 千分位；
   PO 缺失显示 `—`，不捏造、不拿 PI 顶替。
3. **合并策略（最易错）**：各行金额和 == 该 PI 待回款总额 → 逐行显示；
   不等（扣过款）→ 右侧 Outstanding 纵向合并一格。
4. 不写小计 / PI Balance 行，末尾只一行 `Total`（左侧 colspan）。
5. 样式：纯白底、浅蓝灰表头与 Total 行、细深色网格、**其余行白色无斑马纹**；
   Product 左对齐其余居中/右对齐，合并格垂直居中，长名不截断；Pillow 裁白边。
6. 图内**只有英文表格**，无中文 / 催款话术 / Logo / TBD / TBC / Pending；
   异常一律图外单独提醒。

⚠️ **待回款明细 = 整表以图为准的最新状态快照**：图里没出现的客户 = 已结清 → 整条清除；
有的全量替换。写前自动备份。底部空白 / 全 0 行跳过、旧明细被替换属正常结清，不翻旧账。

---

## 4. 查历史成交价 / 基准报价 / 未履约订单

```bash
cd src/
python3 crm_cli.py price <客户> <型号关键词>   # 客户维度：历史最低价 / 价格时间线
python3 crm_cli.py price <型号关键词>          # 单参数非客户名 = 全客户搜型号
python3 crm_cli.py price --list                # 列出可查客户
python3 crm_cli.py quote <关键词>              # 产品维度：基准价 / 箱规 / SKU / EAN
python3 crm_cli.py unf [客户|关键词]           # 未履约订单（带空格的客户名要加引号）
```

**quote 与 price 的区别**：`quote` = 产品维度统一基准价，`price` = 客户维度历史成交价。
两个写入方互不冲突（出图只回写价/MOQ，base_quote_lib 只补 SKU/EAN/类别/来源/备注）。
中文俗称映射在 Python `ZH_HINTS` 与页面 JS `BQ_ZH` 两份，**改要两边改**。

---

## 5. 改页面（本地版）

本地版页面是 `src/crm.html`，`web/serve.py` 会在返回时动态注入 `sdk_shim.js`，
**不需要改 HTML 就能换数据后端**。改页面内容时：

1. 直接编辑 `src/crm.html`。
2. `node --check` 无法直接检查 HTML 内嵌 JS，可把 `<script>` 段抽出检查；
   或起服务后用 Chrome headless `--dump-dom` 验证渲染。
3. ⚠️ **不要动 `data-page-node-id` / `<!--pnid:...-->` 标记**：
   原平台靠这些 DOM ID 关联表；本地版虽不依赖，但保持兼容才能把同一份 HTML 贴回 WorkBuddy。
4. ⚠️ **`databaseId` 必须是字面量**，不能收进变量（原平台扫描 HTML 字面量关联表）。
5. 改完跑 `python3 scripts/smoke_test.py` + 浏览器实测。

---

## 6. 踩坑清单（血泪版）

| # | 坑 | 正确做法 |
|---|---|---|
| 1 | **select 字段改「选项列表」会清空整列** | 只写「记录的值」；要调选项改 `schema/tables.json` 后重建 |
| 2 | 库存纯刷时间戳白写 101 条 | 默认跳过，`--with-stamp` 才开 |
| 3 | 空 `properties` 混进 batch_update → 整批失败 | 写前过滤空记录 |
| 4 | 页面新增 DOM 伪造 `data-page-node-id` | 让平台分配，别自己编 |
| 5 | 查询 `page_size:500` 只返回 200 | 按 `next_cursor` 翻页；用 `dbx.query_all()` |
| 6 | 写 `{'text':v}` 读回期望扁平值 | `local_db.normalize_props()` 已统一解包 |
| 7 | 主键用 `record_id` 调 `updateRecord` 失败 | 页面侧主键是 `_id`；本包两者都提供 |
| 8 | 本机时区（PST）比北京差一天 | 统一用 `now_cst()` |
| 9 | 报价图 Python 与页面 JS 两套实现口径漂移 | 改规则两边都改；页面只读快照 |
| 10 | `*N` 只按箱数报，或同时累加明细列与合计列 | 件数 = 数量 × N，明细/合计二选一 |
| 11 | 「含 strap 就排除」误杀固定套装 | `STRAP_KEEP` 白名单保护 |
| 12 | `daily_sync.py` 不带管道 `y` 卡十几分钟 | `printf 'y\n' \| ...` |
| 13 | 从 CRM 订单表反推历史成交价 | 必须从 Excel 逐行明细重建（订单表多为聚合组合型号） |
| 14 | 把「最低售价」写进客户物料 | 禁令：绝不写入、绝不显示 |
| 15 | 本地服务监听 `0.0.0.0` 且无鉴权 | 默认 `127.0.0.1`；改公网必须自行加访问控制 |
