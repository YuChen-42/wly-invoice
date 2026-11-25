# 运行流程

## 定位目录

从 Agent 本次加载的 `SKILL.md` 来源路径取得绝对路径，其父目录就是 Skill 根目录。如果 Agent 只提供正文，使用它的 Skill 安装信息定位本次实际加载的文件，核对 `name: wly-invoice-organization` 以及同目录的 `scripts/invoice.py` 和 `requirements.txt`。脚本和依赖文件都从该根目录解析，适用于全局安装、项目级安装和独立安装。

| 目录 | 用途和约束 |
| --- | --- |
| Skill 目录 | 只读使用 `SKILL.md`、`references/`、`scripts/`、`requirements.txt`、`assets/invoice-templates/` 的脱敏参考模板和 `assets/review-workbench/` 的静态审核工作台。 |
| 工作目录 | 由 Agent 指定绝对路径的可写目录，用于保存运行状态、JSON、临时文件、Excel 和证据。终端可在其他目录执行命令。工作目录与输入目录互不包含，并位于 Skill 目录之外。 |
| 输入目录 | 用户提供的发票和截图。只读打开原始文件，保留其内容和位置。扫描前确认输入范围与 Skill 的参考模板目录互不包含，且输入中没有参考样本副本。 |

先解析绝对路径和符号链接等路径重定向，再检查工作目录与输入目录互不重叠。运行状态、临时文件、虚拟环境和输出都放在输入目录和 Skill 目录之外。为每次运行选择新的标识，例如用工作目录下的 `.state/<本次标识>` 作为运行目录，用 `output/<本次标识>` 作为输出父目录。`scan` 创建运行目录，`preview` 在输出父目录下创建 `发票整理结果/`。如果运行目录或该结果目录已存在，另选标识，保留已有结果。

## 选择 Python 环境

1. 检查当前可用的 Python，选用 Python 3.11 或更新版本。验证 `xlsxwriter`、`pypdfium2`、`PIL` 和 `pillow_heif` 可导入，版本符合 Skill 目录中 `requirements.txt` 的约束。满足时直接复用该解释器。
2. 当前环境的 Python 版本或必需依赖不符合要求时，优先检查已有的 Skill 专用虚拟环境。版本和依赖满足时直接复用。已有专用环境的 Python 版本符合要求时，仅补齐缺失或版本不符的依赖。
3. 找不到可用的专用环境时，用可用的 Python 3.11+ 在工作目录或 Agent 管理的可复用环境位置创建一个专用虚拟环境。选用稳定路径，后续运行继续复用。依赖安装限于选定的虚拟环境，并由该环境自己的 Python 执行。

`XlsxWriter` 用于生成和校验工作簿。`pypdfium2`、Pillow 和 `pillow-heif` 为预载工作台生成 PDF、TIFF 和 HEIF 的 PNG 预览。`pypdf` 供 Agent 选择提取 PDF 文本时使用。安装前按 Skill 根目录下 `requirements.txt` 的对应条目核对版本约束。

下面是检查解释器和必需依赖的示例。将占位符替换为实际绝对路径。Windows PowerShell 调用带引号的解释器路径时，在命令开头加 `&`，例如 `& "$pythonExe" -B --version`。

```text
"<Python 绝对路径>" -B -c "import sys; print(sys.executable); print(sys.version.split()[0])"
"<Python 绝对路径>" -B -c "from importlib.metadata import version; print({name: version(name) for name in ('XlsxWriter', 'pypdfium2', 'Pillow', 'pillow-heif')})"
```

需要创建专用环境时，可以使用以下命令。`venv` 创建的解释器位于 Windows 的 `Scripts\python.exe` 或 macOS 和 Linux 的 `bin/python`。如果 Python 发行版未附带 `venv` 或 `pip`，Agent 可用本机已有的环境管理工具，并使用该环境实际的解释器路径。

```text
"<基础 Python 绝对路径>" -B -m venv "<专用环境绝对路径>"
"<专用环境 Python 绝对路径>" -B -m pip install -r "<Skill 根目录>/requirements.txt"
```

## 选择解析工具

- 处理图片时，优先使用 Agent 自身的视觉能力。无法直接读取时，选用环境已有的图像工具。仍然无法读取时，标记待人工处理。
- 处理 PDF 时，优先使用 Agent 或环境已有的工具提取文本层。缺少文本层或内容顺序不可靠时，先尝试 Agent 自身的 PDF 页面视觉读取能力，再尝试环境已有的 PDF 渲染工具。仍然无法读取时，标记待人工处理。

将识别阶段的临时文件保存到工作目录。分类不明的图片和 PDF 填 `unclassified` 并说明原因。该来源归档到 `evidence/待分类/<来源编号>/<原始文件名>`，在第四张“待分类文件”工作表展示。类型已确认的文件继续保留记录，把无法可靠读取的字段填为 `null` 并写明原因。

若本地环境已有符合要求的 `pypdf`，可用以下命令提取文本。

```text
"<有 pypdf 的 Python 绝对路径>" -B -X utf8 -c "import sys; from pypdf import PdfReader; print('\n'.join(page.extract_text(extraction_mode='layout') for page in PdfReader(sys.argv[1]).pages))" "<PDF 绝对路径>"
```

## 执行命令

使用选定的解释器和绝对路径。即使终端当前目录变化，`--run` 和 `--output-parent` 仍指向同一批工作文件。`-B` 禁止导入时生成 Python 字节码缓存，可保持 Skill 安装目录干净。PowerShell 仍使用上述 `&` 调用形式。

```text
"<Python>" -B "<脚本>" scan "<输入目录>" --run "<运行目录>" --output-parent "<输出父目录>"
"<Python>" -B "<脚本>" prepare --run "<运行目录>" --classification "<运行目录>/classification.json"
"<Python>" -B "<脚本>" preview --run "<运行目录>" --parsed "<运行目录>/parsed.json"
"<Python>" -B "<脚本>" finish --run "<运行目录>"
"<Python>" -B "<脚本>" verify --run "<运行目录>"
```

- `scan` 返回来源 `id`、相对路径和候选标记，并记录可读原件的校验值。按相对路径从输入目录打开文件。先分类并写入 `classification.json`，然后执行 `prepare`，再逐个解析已确认类型的文件并写入 `parsed.json`。
- `preview` 按每个来源归档可读证据，识别重复与冲突，从同一份标准业务数据生成工作簿和预载 HTML。工作簿字节从生成过程直接嵌入预载入口。PDF、TIFF 和 HEIF 的 PNG 预览写入 `preview/`。新增业务记录在「是否计入」列默认选中。重复和冲突行使用同一规则。
- `finish` 校验原件、证据和工作簿后确认本次结果。已有新版审核列且尚无「审核工作台」目录的结果会补齐工作台。用户直接在 Excel 调整统计勾选。
- `verify` 再次对照扫描清单，核对所有原始输入、逐文件处理结果、四张表的字段、复选框结构、三元下拉框、条件格式、异常 Notes、重复标识和相对链接。较早的三表及四表结果也可按原布局校验。
- 交付 `发票汇总.xlsx`、`evidence/`、有转换预览时的 `preview/` 和 `审核工作台/`。移动或打包时保留完整结果目录及相对结构。
- `finish` 和 `verify` 成功后，`review_workbench` 指向本次结果的 `审核工作台/发票审核.html`，在 Chrome 或 Edge 打开即可直接审核。`review_workbench_import` 指向 `审核工作台/index.html`，用于选择任意受支持的 Excel 及证据。旧批次保留原有导入入口。详见 [审核工作台](../assets/review-workbench/README.md)。

在 WPS 桌面版打开工作簿并点击明细表中的表单复选框。控件关联独立的 Boolean 单元格。明细表保持可筛选、可排序，排序后控件仍属于原记录。

## 重跑并继承人工修改

使用新的运行和输出目录，并在 `preview` 命令中增加 `--previous-workbook "<上一份已保存的发票汇总.xlsx绝对路径>"`。既有结果可作为起点，原工作簿继续保留。

- 新版按原始相对路径和 SHA-256 匹配来源。截图在同一来源内优先按唯一订单边界匹配；缺少唯一边界时，在数量相同的记录中按订单位置匹配。
- 匹配行继承「是否计入」、发票「是否为替票」、截图替票状态、金额与其他可编辑字段的人工修正、普通备注和 Notes。人工字段和初始值不同时，Excel 即时显示黄色。已有 Notes 随对应单元格保留，重跑时为缺少 Notes 的差异补记。
- 旧版系统自动生成的「统计计入」不用于继承，新版复选框默认 TRUE。确认订单中旧版空白替票状态初始化为「需要替票」，已有选择继续保留。缺少稳定键的旧记录依赖可访问且能唯一匹配的证据。证据缺失或相同内容对应多个来源时，按新记录初始化无法安全匹配的值。
- 新来源使用相同的初始规则。普通备注最初为空，待人工拆分占位的替票状态为空。

## 结构化输入

`classification.json` 是以清单文件 ID 为键的对象。为每个候选填写分类。PDF 可归类为 `invoice` 或 `unclassified`，图片同时支持 `screenshot`。无法分类时填简短原因。缺少分类或分类条目无效时，该候选进入待分类归档。

普通发票和机票行程单统一分类为 `invoice`，再按[发票规则](invoice-rules.md)核验各自的 `number`、`items`、`amount`。

```json
{
  "SRC-001": {"kind": "screenshot"},
  "SRC-002": {"kind": "invoice"},
  "SRC-003": {"kind": "unclassified", "reason": "无法确认文件是订单截图还是发票"}
}
```

`parsed.json` 使用 `prepare` 中的截图和标准发票 ID。截图提供 `platform`、`orders`，发票提供 `number`、`items`、`amount`。已确认的订单按原顺序提供 `amount` 和可确认的 `boundary`。边界可用从顶部开始的像素纵坐标范围表示，例如 `80-244`。金额使用 JSON 数字、十进制定点字符串或 `null`，发票号码用字符串保留前导零。应明确填入未知字段的 `null` 值，可加 `reason` 说明原因。整张截图无法确认订单拆分时将 `orders` 设为 `null`；只有部分边界无法确认时，保留已确认订单，并在不确定位置用 `null` 表示待人工拆分片段。

已确认的截图订单可提供 `merchant`（卡片标题区的店铺或服务名称）和 `products`（按画面顺序排列的商品名称字符串列表）。可确认几个商品就填写几个。名称无法确认时将对应字段设为 `null` 或省略，工作簿留空。

缺少文件解析结果或单条数据不合法时，脚本记录原因并继续其他文件。缺少字段、数据类型错误、金额格式错误和订单结构错误分别报告。JSON 损坏、顶层结构无效或出现清单之外的 ID 时，先修正 JSON，然后重试该阶段。待分类 ID 不写入解析结果。

```json
{
  "SRC-001": {
    "platform": "淘宝",
    "orders": [
      {"amount": "38.50", "merchant": "示例店铺", "products": ["文件夹", "笔记本"]},
      null,
      {"amount": null, "reason": "无法确认实付金额", "merchant": null, "products": null}
    ]
  },
  "SRC-002": {
    "number": "00123456789012345678",
    "items": ["文具", "办公耗材"],
    "amount": "125.30"
  }
}
```

## 完成报告

交付工作簿和异常报告。区分输入文件数和 Excel 明细行数。报告截图及发票各自的重复组数、组内记录行数、冲突待核实组数，以及待分类、解析失败、不支持格式和证据复制失败的逐文件原因。提醒用户在 Excel 筛选「重复标识」，用「是否计入」选择参与汇总的行。金额缺失和拆分待核实的情况在总览中可见。
