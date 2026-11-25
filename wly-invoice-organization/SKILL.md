---
name: wly-invoice-organization
description: >-
  整理本地文件夹中的订单截图、业务凭证图片和图片、PDF、OFD 发票，生成 Excel 明细、替票统计及审核页面。
  当用户提出整理发票、汇总报销材料、给完成表增量补录、统计替票金额或检查重复项时使用。
license: MIT
---

# 发票整理

接收用户指定的一个本地文件夹。普通文件夹的原件保留在原位。任务的 `B` 用于完整整理，`增量补录` 用于追加新记录。共享 Python 环境和结果路径由统一入口确定。

1. 阅读 [运行流程](references/workflow.md) 和 [异常处理](references/exception-rules.md)。从已加载的 `SKILL.md` 定位 `scripts/workspace.py`，传入用户的文件夹。入口返回 `requires_workspace_root` 时，询问用户选择全局根目录，再用 `--workspace-root` 重试。已有完成表且用户明确要求重做完整整理时，使用 `--replace-full`。
2. 使用入口返回的 `python`、`run` 和文件清单。从清单的 `input` 打开本批候选文件，按[运行流程](references/workflow.md#选择解析工具)选择解析能力。确定每个来源的唯一去向，将分类 JSON 写入运行目录，再执行 `prepare`。增量补录只识别清单里的新增文件。
3. 独立解析每个已分类文件，包括重复文件。按[结构化输入](references/workflow.md#结构化输入)写入解析 JSON。只有可靠识别到的字段才填值，缺失值用 `null`。每条业务记录从[固定业务类型](references/business-types.md)选一项，不确定时填「待判断」。
   - 标准订单截图按[截图规则](references/screenshot-rules.md)确认平台和订单边界，再提取店铺、商品及实付。保留待核实金额和待拆分占位。
   - 确认为标准发票类输入后，按票面区分普通发票和机票行程单，再加载[对应发票规则和参考模板](references/invoice-rules.md)。同版式可复用本批次的定位经验。根据实际票面核对票据号、项目或行程、整票合计，写入 `number`、`items` 和 `amount`，统一进入「标准发票明细」。
   - 非标准图片按[通用视觉规则](references/nonstandard-image-rules.md)先定位独立业务事件，再逐条提取同一组图片字段。无有效业务的来源进入「待分类文件」。
4. 执行 `commit`。脚本校验本批原件、Excel 和证据链接。补录先备份主表，再追加新记录并验证历史状态、样式和链接，随后更新审核页面并归档成功处理的增量原件。新记录默认「未审核」，等待核对。标准截图和标准发票默认计入，非标准图片由用户勾选后按截图规则参与统计。
5. 汇报主表、审核页面、版本备份及原件归档位置。区分输入文件数与业务记录行数，列出复制失败、解析失败、待分类、重复组和冲突。提醒用户筛选「重复标识」并复核勾选。

校验通过后，提供 `review_workbench` 的预载审核链接及 `review_workbench_import` 的独立 Excel 导入链接。默认五表工作台覆盖截图订单、标准发票和非标准图片。使用 Chrome 或 Edge 打开预载链接即可审核。业务类型和是否计入由用户在 Excel 或 WPS 中编辑。[审核工作台](references/workflow.md#审核工作台)

已确认截图订单默认「需要替票」，用户可在三元下拉框调整。发票的「是否为替票」按原始文件名初始化。补录以当前保存的完成表为准，历史审核结果随稳定记录编号保留。发票、截图及工作簿保存在本地，平台样本按 [平台索引](references/platforms/README.md) 维护。
