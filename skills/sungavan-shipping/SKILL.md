---
name: sungavan-shipping
description: Sungavan DJI 销售流程，适用于发货核对与客户通知。例如“核对这两个 PO 是否发齐，写一段英文给客户。”
---

# 发货核对与客户通知

逐行匹配客户订单、仓库出库记录、BOL 和实际发货批次。按订单行比较累计发货与订购数量，列少发、超发或待核实。不同 PO、不同批次保留对应关系，合并 BOL 不重复计件。按客户生成英文表格或聊天消息，列 PO、PI、产品、数量、Tracking Number/PRO、原始完整 Tracking Link。BOL 单独标明，仅有 BOL 时写 live tracking unavailable。发出和签收分别依据记录判断。

## 数量核对

保留原单位、原数量及换算依据。订单外库存产品后缀 *N/＊N 表示每箱 N 件，库存列为箱数，逐行乘一次；无后缀按件，Zenmuse S1 Spotlight 始终按件。仓库发货明细按明示单位，例如 AL1*20 发2箱为40件，已写实际件数直接使用。不能用报价表 F 列再次乘已换算数量，单位冲突另列核实。
