# 增量输入

JSON使用UTF-8，图片路径相对于JSON文件或使用绝对路径。AI只填写从票据或用户说明中得到的内容。数额使用字符串，以元为单位，最多两位小数。

```json
{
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
| `amount` | 实付或退款金额。发票用价税合计，与付款不符时待核对 |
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

补图时金额和收支方向必须与原支付一致。不同金额、部分开票、合并开票先待核对，不自动相加。

`apply` 返回待核对的图片哈希、原因及候选记录。重提待核对记录时使用已存档图片路径或原附件路径，清除已解决的`issues`，补上明确的匹配字段，不重复识别已确认字段。

## 修正历史录入

用户提供明确金额后可单独提交。

```json
{
  "legacy_updates": [
    {"row": 3, "expense": "用户确认的金额"}
  ],
  "documents": []
}
```

可更新 `income`、`expense`、`category`、`note`。`null` 清空金额，`"0.00"` 为确认的零金额，二者含义不同。历史行以Excel实际行号标识，不会随增量更新排序移动。
