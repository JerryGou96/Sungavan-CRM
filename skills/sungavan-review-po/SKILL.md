---
name: sungavan-review-po
description: Sungavan DJI 销售流程，适用于询价、报价与 PO 审核。例如“核对客户 PO 的单价、数量和箱规。”
---

# 询价、报价与 PO 审核

每次打开 https://docs.google.com/spreadsheets/d/10pCFJbYkbdCDPSvGFqbCYihaOL7RIGOOtMdXi9yjBno/edit 的报价总表。按 SKU、版本、配置、样机状态和计价单位精确对应；M4TD 单机、RC Plus 2、官方套装分别核价。D 列常规售价，F 列箱规；按表头确认，禁止用最低价。缺箱规默认 1 并内部备注。比较客户数量与整箱倍数、单独约定的 MOQ，以及 PO 价格与已确认的客户报价；特价明确记录依据。核对数量×单价及合计。涉及供货量和 ETA 时按 dji-sellable-inventory 取数。输出逐行差额、缺口或待确认项，客户版仅列核实的价格和交期。

## 数量核对

保留原单位、原数量及换算依据。订单外库存产品后缀 *N/＊N 表示每箱 N 件，库存列为箱数，逐行乘一次；无后缀按件，Zenmuse S1 Spotlight 始终按件。仓库发货明细按明示单位，例如 AL1*20 发2箱为40件，已写实际件数直接使用。不能用报价表 F 列再次乘已换算数量，单位冲突另列核实。
