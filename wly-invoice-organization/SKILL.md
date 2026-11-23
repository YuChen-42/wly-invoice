---
name: wly-invoice-organization
description: >-
  整理本地文件夹中的订单截图和标准发票图片或 PDF，按订单和发票提取金额，
  标记重复和识别异常，归档证据并生成带统计和替票下拉框的发票汇总 Excel。
  当用户提出整理发票、汇总报销材料、整理订单截图、统计替票金额或检查这批材料的重复项时使用。
license: MIT
---

# 发票整理

接收用户指定的本地输入目录。输入始终只读。把识别与判断交给 Agent，把扫描、哈希、归档、统计、Excel 生成和去重交给本地脚本。从用户的工作目录执行命令，使用本 Skill 目录下的脚本。

1. 阅读 [运行流程](references/workflow.md) 和 [异常处理](references/exception-rules.md)。
2. 用 `scan` 生成输入清单。判断每个候选是订单截图、标准发票还是待分类文件，把结果写入分类 JSON，再执行 `prepare`。该步骤先对每张已分类截图计算一次 SHA-256。
3. 按 [截图规则](references/screenshot-rules.md) 和 [发票规则](references/invoice-rules.md) 独立解析每个已分类文件，包括重复文件。根据 [结构化输入](references/workflow.md#结构化输入) 写入解析 JSON。只有明确读到的字段才填值，缺失值用 `null`。
4. 执行 `preview` 复制证据并生成初步工作簿。读取命令返回的重复清单。存在重复组时，展示每组来源、关联记录数、冲突原因和预计可去除数量；有可安全去重的组时，询问用户是否去重。去重授权以本次清单为准，等待明确答复期间保留初步结果。
5. 根据用户的决定执行 `finish --decision deduplicate` 或 `finish --decision keep`。无可安全去重的组时直接执行 `keep`。完成后用 `verify` 校验产物，查阅最终报告，并向用户提供工作簿路径、处理与保留数量、重复和冲突处理结果、异常，以及替票金额完整性。

替票状态由用户在 Excel 中选择。冲突待核实组始终完整保留。发票、截图、工作簿和运行状态保存在本地，平台样本按 [平台索引](references/platforms/README.md) 维护。
