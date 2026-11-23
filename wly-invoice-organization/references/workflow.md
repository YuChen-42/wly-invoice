# 运行流程

## 命令

使用 Python 3.11+。在工作目录创建虚拟环境，再用该环境的 Python 执行安装及运行命令。Windows 的虚拟环境解释器位于 `.venv\Scripts\python.exe`，macOS 和 Linux 位于 `.venv/bin/python`。以下命令以仓库根目录为工作目录。Skill 安装到别处时，把 `wly-invoice-organization/` 换成实际安装路径。

```text
python -m venv .venv
python -m pip install -r "wly-invoice-organization/requirements.txt"
python "wly-invoice-organization/scripts/invoice.py" scan "<输入目录>" --run ".state/<本次标识>"
python "wly-invoice-organization/scripts/invoice.py" prepare --run ".state/<本次标识>" --classification ".state/<本次标识>/classification.json"
python "wly-invoice-organization/scripts/invoice.py" preview --run ".state/<本次标识>" --parsed ".state/<本次标识>/parsed.json"
python "wly-invoice-organization/scripts/invoice.py" finish --run ".state/<本次标识>" --decision keep
python "wly-invoice-organization/scripts/invoice.py" verify --run ".state/<本次标识>"
```

- 使用新的本次标识。结果默认生成在工作目录的 `output/<本次标识>/发票整理结果`，也可在 `scan` 时用 `--output-parent` 指定父目录。状态和输出路径须在输入目录之外。已有的结果目录应保留，另选输出父目录。
- `scan` 返回候选文件的 `id`、相对路径与是否可分类。清单与后续阶段的结构化结果保存在运行目录。按相对路径在输入目录打开文件，使用环境提供的图像查看、PDF 文本提取、页面渲染或 OCR 工具。先分类，再按 `prepare` 结果逐个解析。分类和提取都以当前文件可读的内容为准。
- `preview` 和 `finish` 返回包含逐文件结果的报告。预览阶段默认保留所有可复制的证据；用户确认后，只有 `--decision deduplicate` 才会清理合格的多余副本。等流程结束再编辑预览工作簿。
- 业务产物是 `发票汇总.xlsx` 和 `证据文件/`。结果文件夹整体移动时保留相对结构，使 Excel 链接仍可打开。

标准发票 PDF 的本地文本提取命令如下。文本层缺失或内容顺序含混时，使用本地图像工具检查 PDF 页面，按可见标签确认字段。

```text
python -X utf8 -c "import sys; from pypdf import PdfReader; print('\n'.join(page.extract_text(extraction_mode='layout') for page in PdfReader(sys.argv[1]).pages))" "<标准发票 PDF>"
```

## 结构化输入

`classification.json` 是以清单文件 ID 为键的对象。所有标为候选的文件各填一次。PDF 可归类为 `invoice` 或 `unclassified`，图片同时支持 `screenshot`。无法分类时填简短原因。

```json
{
  "SRC-001": {"kind": "screenshot"},
  "SRC-002": {"kind": "invoice"},
  "SRC-003": {"kind": "unclassified", "reason": "无法确认文件是订单截图还是发票"}
}
```

`parsed.json` 仅填写 `prepare` 中的截图和标准发票 ID，全部各填一次。金额用 JSON 数字、十进制定点字符串或 `null`。发票号码始终填写字符串，保留前导零。缺失平台或发票字段用 `null`。已确认订单按其在图中的顺序填写 `orders`，每个订单提供 `amount` 和可确认的 `boundary`。边界用从顶部开始的订单区域像素纵坐标范围（如 `80-244`）表示，有助于识别同一截图的拆分冲突。无法确认订单数量或边界时，把整个 `orders` 设为 `null`。可在文件或订单上加 `reason` 说明待核实原因。

```json
{
  "SRC-001": {
    "platform": "淘宝",
    "orders": [{"amount": "38.50"}, {"amount": null, "reason": "无法确认实付金额"}]
  },
  "SRC-002": {
    "number": "00123456789012345678",
    "items": ["文具", "办公耗材"],
    "amount": "125.30"
  }
}
```

## 完成报告

引用报告中的工作簿路径。区分输入文件数、实际保留的工作表行数、按统计口径计入的订单数和唯一发票号码数。报告逐文件待核实或失败的原因，列出冲突组及去重数量。金额存在缺失、替票状态待选或冲突待核实时，说明金额会在人工处理后更新。
