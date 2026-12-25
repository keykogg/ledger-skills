# 增量输入

JSON使用UTF-8，图片路径相对于JSON文件或使用绝对路径。AI只填写从票据或用户说明中得到的内容。数额使用字符串，以元为单位，最多两位小数。

```json
{
  "check_id": "使用最新resume返回值",
  "documents": [
    {
      "id": "payment-1",
      "path": "pay.png",
      "kind": "payment",
      "date": "2026-12-25",
      "amount": "128.50",
      "currency": "CNY",
      "merchant": "票据所示商户",
      "status": "completed",
      "category": "出差",
      "purpose": "用户说明的出差事项",
      "transaction_id": "票据可见编号",
      "group": "用户这次活动的稳定标识"
    },
    {
      "id": "invoice-1",
      "path": "invoice.png",
      "kind": "invoice",
      "date": "2026-12-26",
      "amount": "128.50",
      "currency": "CNY",
      "merchant": "票据所示商户",
      "status": "completed",
      "category": "出差",
      "purpose": "对应付款的发票",
      "invoice_id": "发票号码",
      "match_input": "payment-1"
    }
  ]
}
```

以上为格式示意，禁止将示意内容记入真实账本。

## 字段含义

| 字段 | 规则 |
| --- | --- |
| `kind` | `payment` 付款，`invoice` 发票，`refund` 退款，`income` 收入，`other` 无法确定 |
| `date` | `YYYY-MM-DD`，付款/退款用实际完成日期，发票用开具日期 |
| `amount` | 实付或退款金额。发票用价税合计，部分或合并开票使用明确的分配关联 |
| `status` | 明确付款、退款完成或发票已开具时填 `completed`，否则留空或写实际状态 |
| `category` | 出差、耗材报销、软件会员之一，无法判断留空 |
| `transaction_id` | 支付交易编号，保留字符串和前导零 |
| `order_id` | 商户订单编号，未知留空 |
| `invoice_id` | 发票号码，未知留空 |
| `group` | 同一活动多笔付款归一行。活动不同应使用不同值。分类不同必须分行 |
| `record_id` | 追加到已经存在的活动行，由status/lookup取得 |
| `match_charge_id` | 补充到已经计数的某笔支付，取得真实charge_id后使用 |
| `match_input` | 补图对应本批次较早的图片id，目标须已成功入账 |
| `payment_confirmed` | 仅发票且用户已明确确认付款时可为true，否则不填 |
| `confirmed_distinct` | 已确认独立消费时可为true，仅用于解除疑似重复，不跳过字段校验 |
| `issues` | 存疑内容的字符串数组，存在任何项时暂存待核对 |

订单和支付补图须与原支付金额、方向一致。发票可部分或合并开票，按 [跨 Agent 与发票关联](cross-agent.md) 显式分配，不能再作为新支付累加。

`apply` 返回待核对的图片哈希、原因及候选记录。重提待核对记录时使用已存档图片路径或原附件路径，清除已解决的`issues`，补上明确的匹配字段，不重复识别已确认字段。

## 修正历史录入

用户提供明确金额后可单独提交。

```json
{
  "check_id": "使用最新resume返回值",
  "legacy_updates": [
    {"row": 3, "expense": "用户确认的金额"}
  ],
  "documents": []
}
```

可更新 `income`、`expense`、`category`、`note`。`null` 清空金额，`"0.00"` 为确认的零金额，二者含义不同。历史行以Excel实际行号标识，不会随增量更新排序移动。

## 跨 Agent 扩展

顶层 `check_id` 必填，使用提交前最新 `resume` 返回值。`register`、其他提交或队列恢复后需重新获取。图片路径可指向存档的 `<root>/receipts/` 文件。每批建议 5–10 张。

发票增加可选 `issuer_tax_id` 和 `allocations`，详见 [关联格式与批量补票](cross-agent.md)。`lookup`、`work` 和 `invoices` 返回分页对象，其中 `items` 为当前页，`next_offset` 非空时可继续。补票查真实稳定支付 ID，不用 Excel 行号。
