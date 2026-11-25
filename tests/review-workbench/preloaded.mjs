import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { chromium } from "playwright-core";

const root = await mkdtemp(join(tmpdir(), "wly-review-preloaded-"));
const workbook = process.env.WLY_WORKBOOK || execFileSync(process.env.WLY_PYTHON || "python",
  ["-B", "-X", "utf8", fileURLToPath(new URL("fixture.py", import.meta.url)), root, "--business-review"],
  { encoding: "utf8" }).trim();
const bundle = join(dirname(workbook), "审核工作台");
const app = join(bundle, "发票审核.html");
const original = await readFile(workbook);
const html = await readFile(app, "utf8");
const payload = JSON.parse(html.match(/<script id="preloaded-review"[^>]*>([^<]+)<\/script>/)[1]);
assert.deepEqual(Buffer.from(html.match(/<script id="preloaded-xlsx"[^>]*>([^<]+)<\/script>/)[1], "base64"), original);

const browser = await chromium.launch({ channel: process.env.WLY_BROWSER || "chrome" });
const context = await browser.newContext({ viewport: { width: 1280, height: 800 }, offline: true });
const page = await context.newPage();
const errors = [], network = [];
page.on("pageerror", error => errors.push(error.message));
page.on("request", request => { if (/^https?:/.test(request.url())) network.push(request.url()); });
page.on("dialog", dialog => void dialog.accept());
const text = selector => page.locator(selector).textContent();
const waitText = (selector, expected) => page.waitForFunction(([selector, expected]) =>
  document.querySelector(selector)?.textContent.includes(expected), [selector, expected]);
const field = id => page.locator("#field-" + id);
const progress = (passed, rejected, pending) => waitText("#progress",
  `共 ${payload.records.length} · 已通过 ${passed} · 未通过 ${rejected} · 待审核 ${pending}`);
const state = () => text("#record-state");
const current = () => text("#record-id");
const preview = page.locator("#preview-media img");
async function select(record) {
  await page.waitForFunction(() => !document.getElementById("confirm").disabled);
  if (await current() === record.id) return;
  const row = page.locator(`[data-key="${record.key}"]`);
  if (!await row.count()) {
    const group = record.kind === "invoice" ? record.key : record.kind + ":" + record.source;
    await page.locator(`[data-focus="group:${group}"]`).click();
  }
  await row.click();
  await waitText("#record-id", record.id);
}
async function undo() {
  await page.locator("#reset").click();
  await page.locator('#reset-dialog button[value="undo"]').click();
  await waitText("#action-message", "已撤销本次修改");
}
async function download(selector, file) {
  const pending = page.waitForEvent("download");
  await page.locator(selector).click();
  await (await pending).saveAs(file);
}

try {
  // Any attempt to use the imported XLSX or invoke a picker during preload must fail the page.
  await page.addInitScript(() => {
    if (!decodeURIComponent(location.pathname).endsWith("/发票审核.html")) return;
    Object.defineProperty(window, "ReviewWorkbook", {
      set(book) {
        book.open = () => { throw new Error("预载启动解析了 XLSX"); };
        Object.defineProperty(window, "ReviewWorkbook", { value: book, configurable: true });
      },
      configurable: true,
    });
    window.showDirectoryPicker = () => { throw new Error("预载启动打开了目录选择器"); };
    window.showOpenFilePicker = () => { throw new Error("预载启动打开了文件选择器"); };
  });
  await page.goto(pathToFileURL(app).href);
  await progress(0, 0, payload.records.length);
  assert.ok(await page.locator("#welcome").isHidden());
  assert.ok(await page.locator("#export").isDisabled());

  const images = payload.records.filter(record => payload.sources[record.sourceId].pages?.[0].startsWith("evidence/"));
  const pdfs = payload.records.filter(record => {
    const asset = payload.sources[record.sourceId];
    return /\.pdf$/i.test(asset.path) && asset.pages?.length;
  });
  assert.ok(images.length && pdfs.length);
  const image = images[0];
  await select(image);
  await preview.waitFor();
  assert.match(decodeURIComponent(await preview.getAttribute("src")), /\/evidence\//);
  const overflow = () => page.locator("#preview-canvas").evaluate(node => ({
    x: node.scrollWidth - node.clientWidth, y: node.scrollHeight - node.clientHeight,
  }));
  if (!process.env.WLY_WORKBOOK) {
    assert.equal((await overflow()).x, 0);
    assert.ok((await overflow()).y > 0);
  }
  const pdf = pdfs.find(record => payload.sources[record.sourceId].pages.length > 1) || pdfs[0];
  await select(pdf);
  await page.waitForFunction(() => document.querySelector("#preview-media img")?.src.includes("/preview/"));
  const pageCount = payload.sources[pdf.sourceId].pages.length;
  await waitText("#page-number", `1 / ${pageCount}`);
  assert.deepEqual(await overflow(), { x: 0, y: 0 });
  if (pageCount > 1) {
    await page.locator("#next-page").click();
    await waitText("#page-number", `2 / ${pageCount}`);
    await page.locator("#previous-page").click();
    await waitText("#page-number", `1 / ${pageCount}`);
  }
  if (!process.env.WLY_WORKBOOK) {
    await page.locator("#evidence-input").setInputFiles(join(dirname(workbook), "evidence"));
    for (const [extension, count] of [[".tiff", 2], [".heic", 1]]) {
      const record = payload.records.find(record => payload.sources[record.sourceId].path.endsWith(extension));
      const asset = payload.sources[record.sourceId];
      assert.ok(asset.pages.length === count && asset.pages.every(path => /^preview\/.+\.png$/.test(path)));
      await select(record);
      await preview.waitFor();
      await waitText("#page-number", `1 / ${count}`);
      assert.match(decodeURIComponent(await preview.getAttribute("src")), /\/preview\/[^/]+\/1\.png$/);
      assert.deepEqual(await overflow(), { x: 0, y: 0 });
      if (count > 1) {
        await page.locator("#next-page").click();
        await waitText("#page-number", `2 / ${count}`);
      }
    }
    const orders = payload.records.filter(record => record.kind === "nonstandard");
    assert.equal(orders.length, 2);
    await select(orders[0]);
    await waitText("#record-type", "非标准图片");
    const group = page.locator(`[data-focus="group:nonstandard:${orders[0].source}"]`);
    assert.match(await group.textContent(), /2 条/);
    await select(orders[1]);
    assert.match(decodeURIComponent(await preview.getAttribute("src")), /\/preview\/[^/]+\/1\.png$/);
  }
  await select(image);
  await page.locator("#skip").click();
  await page.waitForFunction(original => document.querySelector("#record-id").textContent !== original, image.id);
  await progress(0, 0, payload.records.length);
  await select(image);
  assert.equal(await state(), "未审核");
  await field("merchant").fill("预载审核修改 </script>");
  await field("products").fill("本次核对的商品");
  await field("paid").fill("0.11");
  await page.locator("#confirm").click();
  await waitText("#save-status", "确认已保存");
  await progress(1, 0, payload.records.length - 1);
  await select(image);
  await field("merchant").fill("预载未确认草稿");
  await waitText("#save-status", "草稿已保存");
  await page.locator("#progress-tools summary").click();
  const backup = join(root, "progress.json");
  await download("#backup-progress", backup);
  await page.reload();
  await waitText("#record-id", image.id);
  assert.equal(await field("merchant").inputValue(), "预载未确认草稿");
  assert.equal(await state(), "未审核");
  await undo();
  assert.equal(await field("merchant").inputValue(), "预载审核修改 </script>");
  assert.equal(await state(), "修改后确认");
  await page.locator("#progress-input").setInputFiles(backup);
  await waitText("#save-status", "已恢复备份草稿");
  assert.equal(await field("merchant").inputValue(), "预载未确认草稿");
  await undo();

  // Review the remaining real records through the same controls without supplying invented values.
  const previewed = new Set([image.sourceId, pdf.sourceId]);
  for (const record of payload.records.filter(record => record.id !== image.id)) {
    await select(record);
    const asset = payload.sources[record.sourceId];
    if (!previewed.has(record.sourceId)) {
      if (asset.error) await waitText("#preview-message", asset.error);
      else {
        await page.waitForFunction(relative => {
          const img = document.querySelector("#preview-media img");
          return img?.naturalWidth && decodeURIComponent(img.src).endsWith("/" + relative);
        }, asset.pages[0]);
      }
      previewed.add(record.sourceId);
    }
    for (const id of Object.keys(record.values)) {
      const input = field(id);
      const value = await input.inputValue();
      if (!value.trim() || (["paid", "total"].includes(id)
          && !await page.evaluate(value => Review.validMoney(value), value))) {
        await input.locator("..").locator('input[type="checkbox"]').check();
      }
    }
    if (record.id === pdf.id) {
      await page.locator("#reject").click();
      await page.locator('#reject-dialog button[value="reject"]').click();
      await waitText("#save-status", "不通过结论已保存");
    } else {
      await page.locator("#confirm").click();
      await waitText("#save-status", "确认已保存");
    }
  }
  await progress(payload.records.length - 1, 1, 0);
  const exported = join(root, "reviewed.xlsx");
  await download("#export", exported);
  assert.deepEqual(await readFile(workbook), original);
  const result = await readFile(exported);

  // The separate Excel entry point still parses both the original and the exported copy.
  await page.goto(pathToFileURL(join(bundle, "index.html")).href);
  const equivalent = await page.evaluate(async ({ payload, base64 }) => {
    const imported = await ExcelImportAdapter(new File([Uint8Array.fromBase64(base64)], payload.workbookName), {});
    const embedded = await PreloadedDataAdapter(payload, base64);
    const data = ({ records, fingerprint }) => ({
      records: records.map(({ sourceId, ...record }) => record),
      fingerprint,
    });
    return [data(imported), data(embedded)];
  }, { payload, base64: original.toString("base64") });
  assert.deepEqual(...equivalent);
  const parts = await page.evaluate(([input, output]) => {
    const original = ReviewWorkbook.open(Uint8Array.from(input));
    const reviewed = ReviewWorkbook.open(Uint8Array.from(output));
    const compare = path => {
      const a = original.parts[path], b = reviewed.parts[path];
      return b && a.length === b.length && a.every((value, index) => value === b[index]);
    };
    return {
      changed: Object.keys(original.parts).filter(path => !compare(path)),
      reviewed: reviewed.records.length,
      metadata: reviewed.meta.state,
      visible: reviewed.sheets.filter(sheet => sheet.state === "visible").map(sheet => sheet.name),
    };
  }, [[...original], [...result]]);
  const allowed = new Set(["[Content_Types].xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels",
    "xl/sharedStrings.xml", "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"]);
  if (parts.visible.includes("非标准图片明细")) allowed.add("xl/worksheets/sheet5.xml");
  assert.ok(parts.changed.every(path => allowed.has(path)), parts.changed.join(", "));
  if (!process.env.WLY_WORKBOOK) {
    assert.equal(parts.visible.length, 5);
    assert.ok(parts.changed.includes("xl/worksheets/sheet5.xml"));
  }
  assert.equal(parts.reviewed, payload.records.length);
  assert.equal(parts.metadata, "hidden");
  await page.locator("#workbook-input").setInputFiles(workbook);
  await progress(payload.records.length - 1, 1, 0);
  await page.locator("#progress-input").setInputFiles(backup);
  await waitText("#save-status", "已恢复备份草稿");
  await progress(0, 0, payload.records.length);
  assert.equal(await field("merchant").inputValue(), "预载未确认草稿");
  await undo();
  assert.equal(await field("merchant").inputValue(), "预载审核修改 </script>");
  await page.locator("#workbook-input").setInputFiles(exported);
  await progress(payload.records.length - 1, 1, 0);
  await select(pdf);
  assert.equal(await state(), "审核不通过");
  await select(image);
  assert.equal(await field("merchant").inputValue(), "预载审核修改 </script>");
  if (!process.env.WLY_WORKBOOK) {
    const nonstandard = payload.records.filter(record => record.kind === "nonstandard");
    await select(nonstandard[0]);
    assert.equal(await state(), "核对无误");
    await select(nonstandard[1]);
    assert.equal(await state(), "核对完成（存在无法确定项）");
    assert.ok(await page.locator('#field-paid').locator("..").locator('input[type="checkbox"]').isChecked());
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(network, []);
  console.log(`通过：预载模式离线审核、相对图片及 PDF 预览、草稿备份恢复、双入口数据同源、${payload.records.length} 条记录导出重导入`);
  console.log("预载模式导出工作簿 " + exported);
} catch (error) {
  console.error(await page.locator("body").innerText());
  throw error;
} finally {
  await browser.close();
}
