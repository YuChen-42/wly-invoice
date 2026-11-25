# 运行流程

## 工作区与入口

从本次实际加载的 `SKILL.md` 找到同一 Skill 目录下的 `scripts/workspace.py` 和 `scripts/invoice.py`。命令使用绝对路径。扫描范围限于入口返回的 `input` 和清单。确保用户输入未混入 Skill 的参考样本。

```text
全局根目录/
  .venv/
  任务名称/
    原始材料/
    增量补录/
      已处理/
    整理结果/
      完成表.xlsx
      .invoice-data.json
      版本备份/
      证据文件/
        截图/
        发票/
        待分类/
      审核页面/
```

| 用户提供的目录 | 执行方式 |
| --- | --- |
| 普通文件夹 | 用原文件夹名建立任务。重名时追加序号。按原名和子目录复制到 `原始材料`，逐文件校验副本，报告复制失败，再进入完整整理。 |
| 配置根目录下的 `任务/原始材料` | 完整整理。已有完成表时，经用户明确要求后用 `--replace-full` 重做，原结果作为一个版本完整备份。 |
| 配置根目录下的 `任务/增量补录` | 核对已有完成表及固定结构。只处理本目录中的待处理文件，跳过 `已处理`。 |

已有的 `B` 和 `B_整理结果` 任务可以继续使用原路径。

在 Windows 用 `python` 或 `py -3` 启动统一入口，在 macOS 和 Linux 用 `python3`。需要 Python 3.11 或更新版本。首次入口返回 `requires_workspace_root` 时，请用户指定根目录并添加 `--workspace-root "<全局根目录>"`。配置只保存 `workspace_root`，Windows 写入 `%APPDATA%/InvoiceOrganizer/config.json`，macOS 和 Linux 写入 `${XDG_CONFIG_HOME:-~/.config}/InvoiceOrganizer/config.json`。

入口创建并验证根目录下唯一的 `.venv`。以后复用该环境，按 `requirements.txt` 补齐缺失或版本不符的依赖，环境损坏时报告路径和错误。业务命令使用入口返回的绝对 `python` 路径。

## 选择解析工具

- 处理图片时，优先使用 Agent 自身的视觉能力。无法直接读取时，选用环境已有的图像工具。仍然无法读取时，标记待人工处理。
- 处理 PDF 时，优先使用 Agent 或环境已有的工具提取文本层。缺少文本层或内容顺序不可靠时，先尝试 Agent 自身的 PDF 页面视觉读取能力，再尝试环境已有的 PDF 渲染工具。仍然无法读取时，标记待人工处理。
- 处理 OFD 时，先运行 `invoice.py ofd-text "<文件>"` 并按 [发票规则](invoice-rules.md) 核验票面。遇到扫描型 OFD 时，追加 `--images-to "<run>/ofd-<来源编号>"` 提取页面引用的位图供视觉识别。复杂版式可用本机 OFD 阅读工具查看，无法确认时记录原因和待核实项。

将转换和渲染的临时文件保存到入口返回的运行目录。优先匹配标准订单截图和标准发票专用规则。受支持的其他图片可进入通用识别。无法读取、找不到有效业务或无法确认是业务材料时填 `unclassified` 并说明原因。该来源的证据归档到 `证据文件/待分类/<来源编号>/<原始文件名>`，在「待分类文件」展示。能确认业务场景且只有部分字段不清时，保留业务记录，将无法可靠读取的字段填为 `null` 并写明原因。[非标准图片通用识别](nonstandard-image-rules.md)

若本地环境已有符合要求的 `pypdf`，可用以下命令提取文本。

```text
"<有 pypdf 的 Python 绝对路径>" -B -X utf8 -c "import sys; from pypdf import PdfReader; print('\n'.join(page.extract_text(extraction_mode='layout') for page in PdfReader(sys.argv[1]).pages))" "<PDF 绝对路径>"
```

## 执行命令

将占位符替换为绝对路径。PowerShell 在带引号的解释器路径前加 `&`。

```text
python -B "<Skill>/scripts/workspace.py" "<用户提供的文件夹>"
"<python>" -B "<Skill>/scripts/invoice.py" prepare --run "<run>" --classification "<run>/classification.json"
"<python>" -B "<Skill>/scripts/invoice.py" commit --run "<run>" --parsed "<run>/parsed.json"
```

- 入口返回 `stage`、源文件 `id`、相对路径和候选标记。处于 `classify` 阶段时写 `classification.json` 并执行 `prepare`。处于 `parse` 阶段时根据 `prepared.json` 写 `parsed.json`。处于 `commit` 阶段时复用已验证的暂存结果，重试 `commit`。
- 识别期间原件或主表发生变化时，在生成暂存结果前可用 `--restart` 重新扫描。完整整理已有任务仍需遵守 `--replace-full` 的确认条件。
- 完整整理由 `.发票运行` 保存本次进度，独立生成完整成果和结构化快照。重新完整整理仍以本次识别结果为准。
- 补录由 `.发票补录运行` 保存本次进度。在 `batch` 中生成只含新增记录的 `本次补录.xlsx` 并独立验证。通过后合并结构化数据，按稳定记录编号和行匹配键继承当前完成表中的人工修改、Notes 和审核状态。
- 图片按 SHA-256 分组，发票按当前发票号码分组。发现跨批次重复时更新相关历史和新增记录的重复标识，记录及证据均继续保留。
- 新版完成表、快照、审核页面和证据一起在暂存目录校验。通过后作为一个目录发布，先前的完成表与快照保存在 `版本备份/<批次>_补录前/`。发布遇到文件锁或中断时，保留上一套成果和暂存结果。重新执行 `commit` 可恢复中断的发布。
- 补录成功后，成功处理的原件移入 `增量补录/已处理/<批次>/`，保留子目录。已进入完成表、仍留在增量目录的异常原件按原路径和 SHA-256 过滤，内容有变化时可作为新文件处理。证据复制失败时，补录保留正式成果和原件，并报告失败文件。

### 历史快照与旧任务

`.invoice-data.json` 随完成表保存历史业务数据、来源、证据链接、SHA-256、稳定记录 ID 和行匹配键。人工编辑 Excel 后，补录用快照校对来源和原始字段，再从当前完成表读取人工修改。

旧任务缺少快照时，补录尝试用完成表的隐藏原始字段和现有证据恢复历史数据。旧版若未记录输入子目录，则使用证据原文件名和稳定行键标识来源。恢复合格的历史数据会随首次补录保存。缺少必要字段、来源不全或证据无法核对时，补录停止，并报告原因。

在 WPS 桌面版打开工作簿并点击明细表中的表单复选框。控件关联独立的 Boolean 单元格。明细表保持可筛选、可排序，排序后控件仍属于原记录。

## 审核工作台

使用桌面 Chrome 或 Edge 打开 `commit` 返回的 `review_workbench`，即 `审核页面/发票审核.html`。五表工作簿中三张业务明细都有六项「人工审核情况」。新记录默认「未审核」。补录保持原有分组、搜索和筛选，并按稳定记录编号从同一浏览器迁移历史草稿。Excel 或 WPS 保存的历史字段和审核状态随完成表继承。

PDF、TIFF 和 HEIF 的转换预览保存在 `审核页面/preview/`。OFD 原件可通过 Excel 证据链接打开。`review_workbench_import` 指向独立的 `审核页面/index.html`，可导入带审核列的四表或五表工作簿。移动或打包结果时保留结果目录的相对结构。

## 旧版脚本兼容

旧批次可继续使用 `invoice.py scan`、`prepare`、`preview`、`finish`、`verify` 及其原有路径参数。

### 四表审核兼容模式

对无非标准图片业务记录的批次，在 `preview` 添加 `--review-compatible` 可生成保留旧列结构的四表工作簿和双入口工作台。存在非标准图片记录时，可用默认五表模式生成完整审核结果。已有四表结果按原格式继续使用，只有导入入口的批次仍返回该入口。[使用说明](../assets/review-workbench/README.md)

## 重跑并继承人工修改

使用新的运行和输出目录，并在 `preview` 命令中增加 `--previous-workbook "<上一份已保存的发票汇总.xlsx绝对路径>"`。既有结果可作为起点，原工作簿继续保留。

- 新版按原始相对路径和 SHA-256 匹配来源。两类图片在各自明细中优先按唯一视觉边界匹配业务单元。缺少唯一边界时，在数量相同的记录中按位置匹配。相同的来源生成一次证据副本，该来源的多行共享链接。
- 匹配行继承「是否计入」「业务类型」、发票「是否为替票」、图片替票状态、金额及其他人工修正、普通备注和 Notes。字段与初始值不同时，Excel 即时显示黄色。已有 Notes 随对应单元格保留，重跑时为缺少 Notes 的差异补记。
- 旧版系统生成的「统计计入」不用于继承，标准截图和发票按已计入初始化。迁移旧版中缺失的分类时，根据[业务类型规则](business-types.md)查看可用的原图或票面及已核实的字段，将能够确定的业务类型写入解析结果。无法判断时填「待判断」。确认订单中旧版空白替票状态初始化为「需要替票」，已有选择继续保留。缺少稳定键的旧记录使用可访问且可唯一匹配的证据。匹配不了时按新记录初始化。
- 新来源使用相同的初始规则。普通备注最初为空，待人工拆分占位的替票状态为空。

## 结构化输入

`classification.json` 以来源文件 ID 为键。PDF 和 OFD 支持 `invoice` 或 `unclassified`。图片另支持 `screenshot` 或 `nonstandard`。无法分类时填简短原因。缺少分类或分类条目无效时，该候选进入待分类归档。

普通发票和机票行程单统一分类为 `invoice`，再按[发票规则](invoice-rules.md)核验各自的 `number`、`items`、`amount`。

```json
{
  "SRC-001": {"kind": "screenshot"},
  "SRC-002": {"kind": "invoice"},
  "SRC-003": {"kind": "nonstandard"},
  "SRC-004": {"kind": "unclassified", "reason": "未发现可确认的业务信息"}
}
```

`parsed.json` 填入 `prepare` 中已分配解析通道的来源。标准截图和非标准图片提供 `platform`、`orders`，发票提供 `number`、`items`、`amount` 和 `business_type`。每个确定的业务单元提供 `amount`、`business_type` 和可辨认的 `boundary`。边界可以用原图像素范围，如 `80-244`。金额可以是 JSON 数字、十进制定点字符串或 `null`，发票号码用字符串保留前导零。未知字段填 `null`，可加 `reason`。业务明确但整张图无法确认拆分时用 `orders: null`，部分不清在数组对应位置用 `null` 占位。非标准图片读出零条临时使用 `orders: []` 和原因，脚本随后移入待分类。

已确认的截图订单可提供 `merchant`（卡片标题区的店铺或服务名称）和 `products`（按画面顺序排列的商品名称字符串列表）。可确认几个商品就填写几个。名称无法确认时将对应字段设为 `null` 或省略，工作簿留空。

缺少文件解析结果或单条数据不合法时，脚本记录原因并继续其他文件。缺少字段、数据类型错误、金额格式错误和订单结构错误分别报告。JSON 损坏、顶层结构无效或出现清单之外的 ID 时，先修正 JSON，然后重试该阶段。待分类 ID 不写入解析结果。

```json
{
  "SRC-001": {
    "platform": "淘宝",
    "orders": [
      {"amount": "38.50", "merchant": "示例店铺", "products": ["文件夹", "笔记本"], "business_type": "商品采购"},
      null,
      {"amount": null, "reason": "无法确认实付金额", "merchant": null, "products": null}
    ]
  },
  "SRC-002": {
    "number": "00123456789012345678",
    "items": ["文具", "办公耗材"],
    "amount": "125.30",
    "business_type": "商品采购"
  },
  "SRC-003": {
    "platform": null,
    "orders": [
      {"boundary": "80-244", "amount": null, "merchant": "示例设备租赁方", "business_type": "租赁",
       "reason": "未见付款凭证", "remark": "合同金额 800 元"}
    ]
  }
}
```

## 完成报告

交付工作簿和异常报告。区分输入文件数与三张业务表的行数。报告图片及发票各自的重复组数、组内记录行数、冲突待核实组数，以及待分类、解析失败、不支持格式和证据复制失败的逐文件原因。提醒用户在 Excel 筛选「重复标识」，用「是否计入」选择参与汇总的行。
