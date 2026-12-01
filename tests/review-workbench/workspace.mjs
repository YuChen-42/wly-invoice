import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { chromium } from "playwright-core";

const root = await mkdtemp(join(tmpdir(), "wly-managed-review-"));
const scripts = fileURLToPath(new URL("../../wly-invoice-organization/scripts/", import.meta.url));
const recipe = String.raw`
from argparse import Namespace
from pathlib import Path
import sys
from PIL import Image
import shutil
sys.path.insert(0, sys.argv[1])
from invoice import prepare, save_json
from workspace import begin_run, commit_run, FULL, INCREMENTAL, INCREMENTAL_RUN, OUTPUT, RUN, WORKBOOK

root = Path(sys.argv[2]).resolve()
task = root / '本月报销'
if sys.argv[3] == 'historical':
    from historical_dedup import confirmation, generate

    other = root / '另一期'
    (other / FULL).mkdir(parents=True)
    first = task / OUTPUT / WORKBOOK
    second = other / OUTPUT / WORKBOOK
    shutil.copytree(first.parent / '证据文件', second.parent / '证据文件')
    shutil.copyfile(first, second)
    paths = [second, first]
    result = generate(paths, first, confirmation(paths))
    assert result['status'] == 'published', result
    print(result['output'])
    sys.exit(0)
full = sys.argv[3] == 'full'
mode = 'full' if full else 'incremental'
run = task / (RUN if full else INCREMENTAL_RUN)
source = task / (FULL if full else INCREMENTAL)
for folder in (root / '.venv', task / FULL, task / INCREMENTAL, task / OUTPUT):
    folder.mkdir(parents=True, exist_ok=True)
screen = {'platform': '淘宝', 'orders': [
    {'amount': 32, 'merchant': '旧店铺', 'products': ['旧订单'], 'boundary': '20-50'},
    {'amount': 29, 'merchant': '第二家店铺', 'products': ['旧订单二'], 'boundary': '60-90'},
]}
if full:
    Image.new('RGB', (70, 150), (50, 150, 210)).save(source / '订单.png')
else:
    sample = Path(sys.argv[1]).parent / 'assets/invoice-templates/electronic-ordinary-invoice/sample-redacted.pdf'
    shutil.copyfile(sample, source / '新增发票.pdf')
    shutil.copyfile(task / FULL / '订单.png', source / '重复.png')

manifest = begin_run(Namespace(mode=mode, input=source, run=run, workspace_root=root, replace_full=False))
classification = run / 'classification.json'
parsed = run / 'parsed.json'
files = manifest['files']
save_json(classification, {item['id']: {'kind': 'invoice' if item['ext'] == '.pdf' else 'screenshot'} for item in files})
prepare(Namespace(run=run, classification=classification))
invoice = {'number': '00012', 'items': ['办公用品'], 'amount': 105, 'buyer': '验收购买单位'}
save_json(parsed, {item['id']: invoice if item['ext'] == '.pdf' else screen for item in files})
print(commit_run(Namespace(run=run, parsed=parsed))['workbook'])
`;
function run(mode) {
  return execFileSync(process.env.WLY_PYTHON || "python", ["-B", "-X", "utf8", "-c", recipe, scripts, root, mode],
    { encoding: "utf8" }).trim();
}

let browser;
try {
  const workbook = run("full");
  const entry = pathToFileURL(join(root, "本月报销", "整理结果", "审核页面", "发票审核.html")).href;
  browser = await chromium.launch({ channel: process.env.WLY_BROWSER || "chrome" });
  const page = await browser.newPage({ offline: true });
  const errors = [];
  page.on("pageerror", error => errors.push(error.message));
  const waitText = (selector, expected) => page.waitForFunction(([selector, expected]) =>
    document.querySelector(selector)?.textContent.includes(expected), [selector, expected]);
  const progress = (total, passed, pending) => waitText("#progress", `共 ${total} · 已通过 ${passed} · 未通过 0 · 待审核 ${pending}`);

  await page.goto(entry);
  await progress(2, 0, 2);
  await page.locator("#confirm").click();
  await progress(2, 1, 1);
  await waitText("#record-id", "IMG-001-02");
  await page.locator("#field-merchant").fill("待提交草稿");
  await waitText("#save-status", "草稿已保存");

  assert.equal(run("incremental"), workbook);
  await page.reload();
  await progress(5, 1, 4);
  await waitText("#record-id", "IMG-001-02");
  assert.equal(await page.locator("#field-merchant").inputValue(), "待提交草稿");
  await page.locator("#search").fill("00012");
  await page.locator('[data-key="invoice:INV-002"]').click();
  await waitText("#record-state", "未审核");
  await page.waitForFunction(() => document.querySelector("#preview-media img")?.src.includes("/preview/SRC-002/"));
  await waitText("#fields", "录入批次 第2批");
  assert.equal(await page.locator("#field-buyer").inputValue(), "验收购买单位");
  await page.locator("#field-buyer").fill("复核购买单位");
  await waitText("#save-status", "草稿已保存");
  const selectRow = async id => {
    await page.locator("#search").fill(id);
    await page.locator(`[data-key="screenshot:${id}"]`).click();
    await waitText("#record-id", id);
  };
  await selectRow("IMG-003-01");
  const choice = page.locator("#duplicate-inclusion");
  assert.equal(await choice.inputValue(), "IMG-001-01");
  await choice.selectOption("IMG-003-01");
  await waitText("#save-status", "计入选择已保存");
  await selectRow("IMG-001-01");
  await waitText("#fields", "录入批次 第1批");
  assert.equal(await choice.inputValue(), "IMG-003-01");
  await selectRow("IMG-003-02");
  await choice.selectOption("全部不计入");
  await waitText("#save-status", "计入选择已保存");
  await page.reload();
  await progress(5, 1, 4);
  assert.equal(await choice.inputValue(), "全部不计入");
  assert.equal(run("incremental"), workbook);
  await page.reload();
  await progress(8, 1, 7);
  assert.equal(await choice.inputValue(), "全部不计入");
  await selectRow("IMG-005-01");
  await waitText("#fields", "录入批次 第3批");
  assert.equal(await choice.inputValue(), "IMG-003-01");
  for (let passed = 2; passed <= 8; passed++) {
    await page.locator("#confirm").click();
    await progress(8, passed, 8 - passed);
  }
  const exported = page.waitForEvent("download");
  await page.locator("#export").click();
  const copy = join(root, "审核结果.xlsx");
  await (await exported).saveAs(copy);
  const importer = await browser.newPage({ offline: true });
  await importer.goto(new URL("index.html", entry).href);
  await importer.locator("#workbook-input").setInputFiles(copy);
  await importer.waitForFunction(() => document.querySelector("#progress")?.textContent.includes("共 8 · 已通过 8"));
  await importer.locator("#search").fill("复核购买单位");
  await importer.locator('[data-key="invoice:INV-002"]').click();
  assert.equal(await importer.locator("#field-buyer").inputValue(), "复核购买单位");
  await importer.locator("#search").fill("IMG-003-01");
  await importer.locator('[data-key="screenshot:IMG-003-01"]').click();
  assert.equal(await importer.locator("#duplicate-inclusion").inputValue(), "IMG-003-01");
  assert.match(await importer.locator("#fields").textContent(), /第2批/);
  await importer.locator("#search").fill("IMG-001-02");
  await importer.locator('[data-key="screenshot:IMG-001-02"]').click();
  assert.equal(await importer.locator("#duplicate-inclusion").inputValue(), "全部不计入");
  assert.deepEqual(errors, []);
  console.log("通过：补录后继承审核和草稿，双入口显示录入批次，切换计入记录及全部排除可保存、导出并重新导入");

  const historical = run("historical");
  await importer.locator("#workbook-input").setInputFiles(historical);
  await importer.waitForFunction(() => document.querySelector("#progress")?.textContent.includes("共 4"));
  await importer.locator("#evidence-input").setInputFiles(root);
  await importer.locator("#preview-media canvas").waitFor();
  const historicalChoice = importer.locator("#duplicate-inclusion");
  assert.equal(await historicalChoice.inputValue(), "INV-001");
  await historicalChoice.selectOption("INV-003");
  for (let passed = 1; passed <= 4; passed++) {
    await importer.locator("#confirm").click();
    await importer.waitForFunction(expected => document.querySelector("#progress")?.textContent.includes(expected),
      `已通过 ${passed}`);
  }
  const historicalExport = importer.waitForEvent("download");
  await importer.locator("#export").click();
  const historicalCopy = join(root, "历史去重结果", "历史审核结果.xlsx");
  await (await historicalExport).saveAs(historicalCopy);
  const nativeCaches = await importer.evaluate(bytes => {
    const book = ReviewWorkbook.open(Uint8Array.from(bytes));
    const invoice = book.details.find(sheet => sheet.kind === "invoice");
    return ["INV-001", "INV-003"].map(id => {
      const { cells } = invoice.cellsById.get(id);
      const tag = (cell, name) => cell.getElementsByTagNameNS("*", name)[0]?.textContent;
      const position = Number(tag(cells.get(invoice.headers.get("控件序号")), "v")) + 1;
      const linked = invoice.storageCells.get(invoice.headers.get("是否计入控件值") + position);
      return [tag(cells.get(invoice.headers.get("是否计入")), "v"), tag(linked, "v"), Boolean(tag(linked, "f"))];
    });
  }, [...await readFile(historicalCopy)]);
  assert.deepEqual(nativeCaches, [["0", "0", true], ["1", "1", true]]);
  await importer.locator("#workbook-input").setInputFiles(historicalCopy);
  await importer.waitForFunction(() => document.querySelector("#progress")?.textContent.includes("共 4 · 已通过 4"));
  assert.equal(await historicalChoice.inputValue(), "INV-003");
  await importer.locator("#evidence-input").setInputFiles(root);
  await importer.locator("#preview-media canvas").waitFor();
  console.log("通过：历史汇总六表导入、跨任务 PDF 预览、审核及重复组选择导出后重新导入");
} finally {
  await browser?.close();
  await rm(root, { recursive: true, force: true });
}
