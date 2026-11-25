---
name: wly-invoice-organization
description: >-
  整理本地文件夹中的订单截图、业务凭证图片和标准发票图片或 PDF，识别业务记录及金额，
  归档证据和待分类文件，并生成 Excel 明细及替票统计。
  当用户提出整理发票、汇总报销材料、整理订单截图、统计替票金额或检查这批材料的重复项时使用。
license: MIT
---

# 发票整理

接收用户指定的本地输入目录。输入始终只读。Agent 负责选择执行环境、识别工具和处理无法可靠识别的内容。本地 Python 脚本负责扫描、重复检测、证据归档、生成 Excel 和校验。

1. 阅读 [运行流程](references/workflow.md) 和 [异常处理](references/exception-rules.md)。从已加载的 `SKILL.md` 定位脚本，按需选择 Python 环境，在输入目录和 Skill 安装目录之外指定工作目录。通过绝对路径调用脚本。
2. 用 `scan` 生成输入清单及原件校验信息。按[运行流程](references/workflow.md#选择解析工具)选用解析能力，优先判断是否适用截图或标准发票规则。对明确含业务信息的其他受支持图片使用通用视觉识别。确定唯一去向后写入分类 JSON，再执行 `prepare`。图片重复检测使用扫描所得 SHA-256。
3. 独立解析每个已分类文件，包括重复文件。按[结构化输入](references/workflow.md#结构化输入)写入解析 JSON。只有可靠识别到的字段才填值，缺失值用 `null`。每条业务记录从[固定业务类型](references/business-types.md)选一项，不确定时填「待判断」。
   - 标准订单截图按[截图规则](references/screenshot-rules.md)确认平台和订单边界，再提取店铺、商品及实付。保留待核实金额和待拆分占位。
   - 确认为标准发票类输入后，按票面区分普通发票和机票行程单，再加载[对应发票规则和参考模板](references/invoice-rules.md)。同版式可复用本批次的定位经验。根据实际票面核对票据号、项目或行程、整票合计，写入 `number`、`items` 和 `amount`，统一进入「标准发票明细」。
   - 非标准图片按[通用视觉规则](references/nonstandard-image-rules.md)先定位独立业务事件，再逐条提取同一组图片字段。无有效业务的来源进入「待分类文件」。
4. 执行 `preview`，标记重复及冲突，复制每个来源的证据并生成五表 Excel 和双入口 HTML 审核工作台。标准截图和标准发票默认计入，非标准图片默认不计入。用户勾选后，非标准图片按截图规则参与统计。
5. 执行 `finish` 和 `verify`，核对原件、处理结果和工作簿。汇报工作簿路径、异常、图片及发票的重复组数、组内记录数和冲突组数。提醒用户筛选「重复标识」并复核勾选。

校验通过后，提供 `review_workbench` 的预载审核链接及 `review_workbench_import` 的独立 Excel 导入链接。默认五表工作台覆盖截图订单、标准发票和非标准图片。使用 Chrome 或 Edge 打开预载链接即可审核。业务类型和是否计入由用户在 Excel 或 WPS 中编辑。[审核工作台](references/workflow.md#审核工作台)

已确认截图订单默认「需要替票」，用户可在三元下拉框调整。发票的「是否为替票」按原始文件名初始化。重跑时按 [工作流](references/workflow.md#重跑并继承人工修改) 使用上一份已保存的工作簿继承人工选择、字段修正、备注和 Notes。发票、截图、工作簿和运行状态保存在本地，平台样本按 [平台索引](references/platforms/README.md) 维护。
