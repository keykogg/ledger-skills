# CIMS增量输入

JSON使用UTF-8。图片路径相对JSON文件或为绝对路径。金额为以元计的字符串，最多两位小数。下列姓名、日期和金额仅演示格式，不录入真实账本。

```json
{
  "check_id": "使用最新resume返回值",
  "documents": [
    {
      "id": "pay-1",
      "path": "pay.png",
      "kind": "payment",
      "claimant": "张三",
      "date": "2027-01-02",
      "time": "09:20:00",
      "amount": "128.50",
      "currency": "CNY",
      "merchant": "票据所示商户",
      "status": "completed",
      "category": "出差",
      "transaction_id": "支付编号",
      "order_id": "订单编号"
    },
    {
      "id": "invoice-1",
      "path": "invoice.png",
      "kind": "invoice",
      "claimant": "张三",
      "date": "2027-01-03",
      "amount": "128.50",
      "currency": "CNY",
      "merchant": "票据所示商户",
      "status": "completed",
      "category": "出差",
      "invoice_id": "发票编号",
      "match_input": "pay-1"
    }
  ]
}
```

| 字段 | 规则 |
| --- | --- |
| `claimant` | 报销人。项目耗材同样必填，Excel只隐藏姓名显示。明确匹配补图可沿用原记录人名。新支付缺姓名待核对 |
| `category` | `出差`、`项目耗材报销`、`软件会员`。兼容将`项目耗材`和`耗材报销`映射为项目耗材报销 |
| `kind` | `payment`付款、`invoice`发票、`order`订单补图、`refund`退款、`income`收入、`other`无法确认 |
| `evidence_type` | 可选，默认与kind相同。已确认付款的订单用kind为payment，evidence_type为order |
| `date` | 完整年月日。支付、退款为实际完成日期，发票为开具日期，订单为可见订单日期。匹配补图沿用原支付日期归行 |
| `time` | 可选，凭证上的付款时间，HH:MM或HH:MM:SS。未知留空 |
| `amount` | 实付、退款或发票价税合计。部分和合并开票须明确分配 |
| `status` | 已明确付款、退款或开票完成时为completed，其他状态待核对 |
| `currency` | CNY，其他币种待核对 |
| `transaction_id`、`order_id`、`invoice_id` | 各保留对应编号，使用字符串，保留前导零。不同字段不能互相匹配 |
| `match_charge_id` | 已入账支付的稳定charge_id，由status或lookup取得。补图归原支付 |
| `match_input` | 本批次前面已成功入账图片的id，适合同批支付和发票配对 |
| `payment_confirmed` | 仅发票独立入账须用户确认已付款，填true |
| `payment_date` | 仅发票独立入账必填，由用户或其他可靠凭证确认的实际付款年月日 |
| `confirmed_distinct` | 明确是另外一次消费时填true，解除同商户同金额疑似重复，不绕过其他校验 |
| `purpose` | 可选，仅保存原始用途，不输出到备注 |
| `issues` | 待核对事项的字符串数组，存在任何问题时暂存 |

不需要提供`group`、`record_id`或Excel行号，引擎强制按付款日、报销人、类别分组。内部sequence和excel_row随排序重建，charge_id保持不变。

## 补图

订单图或发票用match_charge_id，或本批次match_input，或清楚可核实的同字段编号匹配。订单和支付补图的报销人、金额、方向和类别须与原支付一致。发票的部分或合并开票按明确分配处理，不新增支出。明确匹配可继承未知报销人，不能覆盖原报销人。

后补图片保存自身可见日期，行日期仍为原支付日。先发票后支付得到核实的付款日期时，会移动该笔支付到正确日期并重新合并或拆分原组，重建序号、图片锚点和余额。

重提待核对图片时复用缓存字段及原图路径或`<root>/receipts/`中的存档路径，清除已解决的issues。不重复识别已确认字段。

## 跨 Agent 扩展

顶层 `check_id` 必填，使用提交前最新 `resume` 返回值。`register`、其他提交或队列恢复后需重新获取。图片路径可指向存档的 `<root>/receipts/` 文件。每批建议 5–10 张。

发票增加可选 `issuer_tax_id` 和 `allocations`，详见 [关联格式与批量补票](cross-agent.md)。`lookup`、`work` 和 `invoices` 返回分页对象，其中 `items` 为当前页，`next_offset` 非空时可继续。补票查真实稳定支付 ID，不用 Excel 行号。
