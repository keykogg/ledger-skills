# 截图账本 Skills

将支付截图、订单和发票整理为带凭证图片、收支公式及余额的 Excel 账本。

| Skill | 适用方式 |
| --- | --- |
| [通用账单](skills/receipt-ledger/SKILL.md) | 按活动归组，使用出差、耗材报销、软件会员分类 |
| [CIMS账单](skills/cims-ledger/SKILL.md) | 同人同日同类合行，不同人分行，日期升序，备注留空，补图归原付款日 |

## 安装和使用

将所需 Skill 文件夹复制到工作区的 `.agents/skills/` 下，在新会话中使用 `$receipt-ledger` 或 `$cims-ledger`。上传新凭证，由调用 Skill 的 AI 识别，Python 脚本完成去重、归组、图片排版、计算和导出。

Python 依赖 `Pillow` 和 `lxml`。初始化命令、增量输入格式及注意事项见各自的 `SKILL.md`。脚本不内置 OCR 服务，不会在聊天结束后自动运行。

## 下载

- [通用账单压缩包](packages/截图记账通用模板.zip)
- [CIMS账单压缩包](packages/cims账单.zip)

仓库只包含可复用技能、空白模板及上述压缩包。实际账目、报销人记录、支付截图、发票、运行状态与历史备份均不在仓库内。
