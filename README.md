# 截图账本 Skills
本工作流用于记录项目资金去向记录，后续报销用。

将支付截图、订单和发票整理为带凭证图片、收支公式与余额的 Excel。包含两个独立 Skill，共用跨 Agent 接手协议。
通用账单约束较少，cims约束适用于cims实验室

| Skill | 记账规则 |
| --- | --- |
| [通用账单](skills/receipt-ledger/SKILL.md) | 按活动归组，出差、耗材报销、软件会员 |
| [CIMS 账单](skills/cims-ledger/SKILL.md) | 同人同日同类合行、不同人分行，日期升序，备注留空 |

## 开始使用

将所需技能目录放入工作区 `.agents/skills/`，或直接让支持本地文件和 Python 的 Agent 读取其 SKILL.md。依赖 Python 3.10+、Pillow、lxml。图片由 Agent 识别，脚本负责存档、去重、发票分配、计算和 Excel 排版，不内置付费 OCR 或模型调用。

新 Agent 先读取 [AGENTS.md](AGENTS.md) 和 [接手说明](START_HERE.md)，再运行 resume 检查已有数据。旧 Agent 无需产交接文档。逐批保存队列和识别缓存，重复提交不会重复记账。支持大量补票、一票多支付与一支付多发票。

## 下载

- [通用账单压缩包](packages/截图记账通用模板.zip)
- [CIMS 账单压缩包](packages/cims账单.zip)

跨平台入口覆盖 Codex、OpenCode、Cursor、Trae、WorkBuddy 的文件读取与 Python 工作流，尚未逐个平台实机验证。WorkBuddy 使用显式读取入口，不依赖专有规则目录。只支持图片，PDF 先转换为图片。

仓库只包含技能、空白模板及干净压缩包。真实账目、人员记录、支付截图、发票和运行状态均不上传。

## 版本发布

当前正式版本为 [v1.0.0](https://github.com/keykogg/ledger-skills/releases/tag/v1.0.0)。功能变化、升级步骤、测试和限制见 [CHANGELOG.md](CHANGELOG.md)，离线包内含 VERSION 与版本说明。
