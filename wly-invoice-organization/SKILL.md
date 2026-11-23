---
name: wly-invoice-organization
description: >-
  整理本地文件夹中的订单截图和标准发票图片或 PDF，按订单和发票提取金额，
  隔离识别异常，独立归档待分类图片和 PDF，并生成含统计、业务明细及待分类记录的 Excel。
  当用户提出整理发票、汇总报销材料、整理订单截图、统计替票金额或检查这批材料的重复项时使用。
license: MIT
---

# 发票整理

接收用户指定的本地输入目录。输入始终只读。Agent 负责选择执行环境、识别工具和处理无法可靠识别的内容。本地 Python 脚本负责扫描、哈希、归档、统计、生成 Excel 和去重。

1. 阅读 [运行流程](references/workflow.md) 和 [异常处理](references/exception-rules.md)。从已加载的 `SKILL.md` 定位脚本，按需选择 Python 环境，在输入目录和 Skill 安装目录之外指定工作目录。通过绝对路径调用脚本。
2. 用 `scan` 生成输入清单及原件校验信息。判断每个候选是订单截图、标准发票还是待分类文件，把结果写入分类 JSON，再执行 `prepare`。已分类截图使用本次扫描的 SHA-256 识别重复来源。
3. 按 [运行流程中的解析工具顺序](references/workflow.md#选择解析工具) 选择可用能力，再按 [截图规则](references/screenshot-rules.md) 和 [发票规则](references/invoice-rules.md) 独立解析每个已分类文件，包括重复文件。根据 [结构化输入](references/workflow.md#结构化输入) 写入解析 JSON。只有明确读到的字段才填值，缺失值用 `null`。
   - 确认为订单截图后，优先用视觉能力查看整图，确认平台和各笔订单边界，再逐笔提取实付金额及可确认的店铺和商品名称。按截图规则保留待核实金额和待拆分占位。
   - 确认为标准发票后，先加载发票规则和[参考模板说明](assets/invoice-templates/electronic-ordinary-invoice/README.md)，首次遇到类似版式时查看脱敏 PDF。后续同版式可复用本次的定位理解，版式明显不同时重新分析实际发票。读取实际发票并核验发票号码、全部项目名称和价税合计小写金额，再写入 `number`、`items` 和 `amount`。
4. 执行 `preview` 复制证据并生成四张工作表。单文件解析失败时保留已确认的记录及对应占位行。待分类来源按原名独立归档，在“待分类文件”展示。存在重复组时，展示每组来源、关联记录数、冲突原因和预计可去除数量；有可安全去重的组时，询问用户是否去重。去重授权以本次清单为准，等待明确答复期间保留初步结果。
5. 根据用户的决定执行 `finish --decision deduplicate` 或 `finish --decision keep`。无可安全去重的组时直接执行 `keep`。用 `verify` 核对每个来源的结果、原件和工作簿，再交付工作簿路径、异常数量、重复组处理结果及替票金额完整性。

替票状态由用户在 Excel 中选择。冲突待核实组始终完整保留。发票、截图、工作簿和运行状态保存在本地，平台样本按 [平台索引](references/platforms/README.md) 维护。
