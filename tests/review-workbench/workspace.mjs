import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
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
from workspace import begin_run, commit_run, FULL, INCREMENTAL, INCREMENTAL_RUN, OUTPUT, RUN

root = Path(sys.argv[2]).resolve()
task = root / '本月报销'
full = sys.argv[3] == 'full'
mode = 'full' if full else 'incremental'
run = task / (RUN if full else INCREMENTAL_RUN)
source = task / (FULL if full else INCREMENTAL)
for folder in (root / '.venv', task / FULL, task / INCREMENTAL, task / OUTPUT):
    folder.mkdir(parents=True, exist_ok=True)
if full:
    Image.new('RGB', (70, 150), (50, 150, 210)).save(source / '订单.png')
    data = {'platform': '淘宝', 'orders': [
        {'amount': 32, 'merchant': '旧店铺', 'products': ['旧订单'], 'boundary': '20-50'},
        {'amount': 29, 'merchant': '第二家店铺', 'products': ['旧订单二'], 'boundary': '60-90'},
    ]}
    kind = 'screenshot'
else:
    sample = Path(sys.argv[1]).parent / 'assets/invoice-templates/electronic-ordinary-invoice/sample-redacted.pdf'
    shutil.copyfile(sample, source / '新增发票.pdf')
    data = {'number': '00012', 'items': ['办公用品'], 'amount': 105}
    kind = 'invoice'

manifest = begin_run(Namespace(mode=mode, input=source, run=run, workspace_root=root, replace_full=False))
source_id = manifest['files'][0]['id']
classification = run / 'classification.json'
parsed = run / 'parsed.json'
save_json(classification, {source_id: {'kind': kind}})
prepare(Namespace(run=run, classification=classification))
save_json(parsed, {source_id: data})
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
  await progress(3, 1, 2);
  await waitText("#record-id", "IMG-001-02");
  assert.equal(await page.locator("#field-merchant").inputValue(), "待提交草稿");
  await page.locator("#search").fill("00012");
  await page.locator('[data-key="invoice:INV-002"]').click();
  await waitText("#record-state", "未审核");
  await page.waitForFunction(() => document.querySelector("#preview-media img")?.src.includes("/preview/SRC-002/"));
  assert.deepEqual(errors, []);
  console.log("通过：增量补录后按记录 ID 继承本地审核结论及草稿，新增发票待审核并可搜索及离线预览");
} finally {
  await browser?.close();
  await rm(root, { recursive: true, force: true });
}
