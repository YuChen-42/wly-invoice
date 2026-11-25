import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { cp, mkdtemp, readFile, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { chromium } from "playwright-core";

const root = await mkdtemp(join(tmpdir(), "wly-review-regression-"));
const workbook = execFileSync(process.env.WLY_PYTHON || "python",
  ["-B", "-X", "utf8", fileURLToPath(new URL("fixture.py", import.meta.url)), root],
  { encoding: "utf8" }).trim();
const source = await readFile(workbook);
const bundle = join(dirname(workbook), "审核工作台");
const app = pathToFileURL(join(bundle, "index.html")).href;
const browser = await chromium.launch({ channel: process.env.WLY_BROWSER || "chrome" });
const context = await browser.newContext({ viewport: { width: 1280, height: 800 }, offline: true });
const page = await context.newPage();
const errors = [], external = [], workers = [];
page.on("pageerror", error => errors.push(error.message));
page.on("request", request => { if (/^https?:/.test(request.url())) external.push(request.url()); });
page.on("worker", worker => workers.push(worker.url()));
page.on("dialog", dialog => void dialog.accept());
const field = name => page.locator("#field-" + name);
const flags = () => page.locator('#fields input[type="checkbox"]');
const record = id => page.locator('[data-key$=":' + id + '"]');
const go = id => record(id).click();
const textIs = (selector, text) => page.waitForFunction(([selector, text]) =>
  document.querySelector(selector)?.textContent.includes(text), [selector, text]);
const saved = () => textIs("#save-status", "草稿已保存");
const chooseFolder = () => page.locator("#evidence-input").setInputFiles(dirname(workbook));
const state = () => page.locator("#record-state").textContent();
const confirm = async (next, status) => {
  const id = await page.locator("#record-id").textContent();
  await page.locator("#confirm").click();
  await textIs("#record-id", next);
  await textIs("#save-status", "确认已保存");
  assert.equal(await record(id).locator(".badge").textContent(), status);
};
const reset = async value => {
  await page.locator("#reset").click();
  await page.locator('#reset-dialog button[value="' + value + '"]').click();
};
const pickerId = async target => {
  await target.evaluate(() => {
    window.showDirectoryPicker = async ({ id }) => {
      window.observedPickerId = id;
      throw new DOMException("Picker closed by test", "AbortError");
    };
  });
  await target.locator("#choose-directory").click();
  return target.evaluate(() => window.observedPickerId);
};

try {
  await page.goto(app);
  assert.equal(await page.locator("#suggested-directory").inputValue(), dirname(workbook));
  const initialPickerId = await pickerId(page);
  assert.match(initialPickerId, /^wly-result-[a-f0-9]{20}$/);
  await page.evaluate(() => {
    navigator.clipboard.writeText = async () => { throw new Error("Clipboard unavailable in test"); };
  });
  await page.locator("#copy-directory").click();
  await textIs("#copy-status", "已选中目录路径");
  assert.ok(await page.locator("#suggested-directory").evaluate(input =>
    input.selectionStart === 0 && input.selectionEnd === input.value.length));
  const results = await page.evaluate(bytes => {
    const xlsx = new Uint8Array(bytes);
    const base = ReviewWorkbook.open(xlsx);
    const sheet = "xl/worksheets/sheet2.xml";
    const cell = (doc, address) => doc.querySelector('c[r="' + address + '"]');
    const edit = (parts, path, mutate) => {
      const doc = new DOMParser().parseFromString(fflate.strFromU8(parts[path]), "application/xml");
      mutate(doc);
      parts[path] = fflate.strToU8(new XMLSerializer().serializeToString(doc));
    };
    const rejection = mutate => {
      const parts = fflate.unzipSync(xlsx);
      edit(parts, sheet, mutate);
      try {
        ReviewWorkbook.open(fflate.zipSync(parts));
        return "未拒绝";
      } catch (error) {
        return error.message;
      }
    };
    const paths = base.records.map(record => ReviewFiles.evidencePath(record.target, "发票整理结果").join("/"));
    const invalidPaths = ["%2E%2E%2F外部.pdf", "https://example.test/a.pdf", "\\\\host\\doc.pdf",
      "C:/外部/无关/a.pdf", "C:外部.pdf", "证据文件/%ZZ.pdf", "证据文件/%2e%2e/外部.pdf"];
    const rejected = invalidPaths.map(path => {
      try { ReviewFiles.evidencePath(path, "发票整理结果"); return false; } catch { return true; }
    });
    const moved = fflate.unzipSync(xlsx);
    edit(moved, sheet, doc => {
      for (const row of [1, 2, 3]) {
        const a = cell(doc, "B" + row).querySelector("v");
        const b = cell(doc, "C" + row).querySelector("v");
        [a.textContent, b.textContent] = [b.textContent, a.textContent];
      }
    });
    edit(moved, "xl/tables/table1.xml", doc => {
      doc.querySelector('tableColumn[id="2"]').setAttribute("name", "商品名称");
      doc.querySelector('tableColumn[id="3"]').setAttribute("name", "店铺名称");
    });
    const movedBytes = fflate.zipSync(moved);
    const remapped = ReviewWorkbook.open(movedBytes);
    for (const record of remapped.records) {
      const money = Review.fields[record.kind].at(-1);
      if (!record.draft.values[money.id]) record.draft = Review.update(record, money, "", true);
      if (record.id === "IMG-001-01") record.draft = Review.update(record, Review.fields.screenshot[0], "验收店铺");
      record.draft = Review.confirm(record);
    }
    const remappedExport = ReviewWorkbook.open(ReviewWorkbook.exportCopy(movedBytes, remapped.records.reverse()));
    const clearing = base.records[2];
    clearing.draft = Review.update(clearing, Review.fields.invoice[2], "", true);
    const tail = base.records[3];
    const negativeTailWorkbook = fflate.unzipSync(xlsx);
    edit(negativeTailWorkbook, sheet, doc => {
      cell(doc, "H2").querySelector("v").textContent = "-6.899999999999999E-1";
    });
    const negativeTail = ReviewWorkbook.open(fflate.zipSync(negativeTailWorkbook));
    return {
      paths, rejected,
      remappedMerchant: remappedExport.records[0].draft.values.merchant,
      clearing: Review.confirm(clearing).status,
      invoiceTail: { initial: tail.original.total, visible: tail.draft.values.total, state: Review.confirm(tail).status },
      negativeTail: negativeTail.records[0].draft.values.paid,
      tooPrecise: rejection(doc => {
        cell(doc, "H2").querySelector("v").textContent = "0.071";
      }),
      invalidLarge: rejection(doc => {
        cell(doc, "H2").querySelector("v").textContent = "10000000000000.01";
      }),
      acceptsManualTail: Review.validMoney("0.07000000000000001"),
      absolute: ReviewFiles.evidencePath("file:///C:/旧目录/发票整理结果/证据文件/中文%20%23.pdf", "发票整理结果"),
      old: rejection(doc => cell(doc, "N1").remove()),
      noValidation: rejection(doc => doc.querySelector('dataValidation[sqref^="N2"]').remove()),
      badValidation: rejection(doc => {
        doc.querySelector('dataValidation[sqref^="N2"] formula1').textContent = '"未审核,核对无误"';
      }),
      noCoverage: rejection(doc => doc.querySelector('dataValidation[sqref^="N2"]').setAttribute("sqref", "N2")),
      badStatus: rejection(doc => { cell(doc, "N2").replaceChildren(); cell(doc, "N2").removeAttribute("t"); }),
      duplicated: rejection(doc => {
        cell(doc, "D3").querySelector("v").textContent = cell(doc, "D2").querySelector("v").textContent;
      }),
      missingId: rejection(doc => cell(doc, "D3").remove()),
      number: base.records[2].draft.values.number,
      original: base.records[0].original.products,
    };
  }, [...source]);
  assert.equal(results.paths[0], results.paths[1]);
  assert.match(results.paths[2], /中文 发票 #%&\.pdf$/);
  assert.match(results.paths[3], /\/SRC-\d+\/中文 发票 #%&\.pdf$/);
  assert.ok(results.rejected.every(Boolean));
  assert.equal(results.remappedMerchant, "验收店铺");
  assert.equal(results.clearing, "核对完成（存在无法确定项）");
  assert.deepEqual(results.invoiceTail, { initial: "0.07", visible: "0.07", state: "核对无误" });
  assert.equal(results.negativeTail, "-0.69");
  assert.match(results.tooPrecise, /有效的 Excel 数值金额/);
  assert.match(results.invalidLarge, /有效的 Excel 数值金额/);
  assert.equal(results.acceptsManualTail, false);
  assert.deepEqual(results.absolute, ["证据文件", "中文 #.pdf"]);
  for (const key of ["old", "badStatus"]) assert.match(results[key], /人工审核情况/);
  for (const key of ["noValidation", "badValidation", "noCoverage"]) assert.match(results[key], /五选项下拉框/);
  assert.match(results.duplicated, /重复记录编号/);
  assert.match(results.missingId, /缺少记录编号/);
  assert.equal(results.number, "00002");
  assert.equal(results.original, "笔记本\n办公用品");
  console.log("通过：真实 XLSX 接口、严格校验、隐藏 AI 值、相对及旧绝对路径");

  await chooseFolder();
  await textIs("#record-id", "IMG-001-01");
  assert.ok(await page.locator("#export").isVisible());
  assert.ok(await page.locator("#export").isDisabled());
  assert.equal(await page.locator("#export-help").textContent(), "还有 4 条待确认");
  await page.locator("#preview-media img").waitFor();
  const otherTab = await context.newPage();
  await otherTab.goto(app);
  await otherTab.waitForFunction(() => document.querySelector("#welcome-error").textContent.includes("另一个标签页"));
  await otherTab.close();
  const movedBundle = join(root, "另一个结果", "审核工作台");
  await cp(bundle, movedBundle, { recursive: true });
  const otherResult = await context.newPage();
  await otherResult.goto(pathToFileURL(join(movedBundle, "index.html")).href);
  await otherResult.waitForFunction(() => !document.querySelector("#welcome-open").disabled);
  assert.ok(await otherResult.locator("#welcome").isVisible());
  assert.equal(await otherResult.locator("#welcome-error").isVisible(), false);
  assert.equal(await otherResult.locator("#suggested-directory").inputValue(), dirname(movedBundle));
  assert.notEqual(await pickerId(otherResult), initialPickerId);
  await otherResult.close();
  assert.equal(await page.locator(".sidebar").evaluate(node => node.offsetWidth), 280);
  assert.equal(await page.locator(".editor").evaluate(node => node.offsetHeight), 300);
  await page.setViewportSize({ width: 1280, height: 475 });
  assert.equal(await page.locator(".editor").evaluate(node => node.offsetHeight), 300);
  assert.ok(await page.locator("main").evaluate(node => node.scrollHeight > node.clientHeight));
  await page.setViewportSize({ width: 1280, height: 800 });
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
  const area = await page.locator("#preview-canvas").boundingBox();
  const center = { x: area.x + area.width / 2, y: area.y + area.height / 2 };
  const cursor = { x: Math.round(center.x + 30), y: Math.round(center.y - 50) };
  const localPoint = () => page.locator("#preview-media").evaluate((node, point) => {
    const matrix = new DOMMatrix(getComputedStyle(node).transform);
    const area = node.parentElement.getBoundingClientRect();
    return [(point.x - area.left - matrix.e) / matrix.a, (point.y - area.top - matrix.f) / matrix.d];
  }, cursor);
  const before = await localPoint();
  await page.mouse.move(cursor.x, cursor.y);
  await page.mouse.wheel(0, -420);
  await page.waitForFunction(() => document.querySelector("#preview-canvas").classList.contains("pannable"));
  const transform = () => page.locator("#preview-media").evaluate(node => node.style.transform);
  const zoomed = await transform();
  const after = await localPoint();
  assert.ok(before.every((value, index) => Math.abs(value - after[index]) < 0.05));
  await page.mouse.down();
  await page.mouse.move(center.x + 70, center.y + 45);
  await page.mouse.up();
  const panned = await transform();
  assert.notEqual(zoomed, panned);
  await go("IMG-001-02");
  assert.equal(await transform(), panned);
  assert.equal(await field("paid").inputValue(), "");
  await go("IMG-001-01");
  await page.locator(".group-toggle").first().click();
  await textIs("#record-id", "IMG-001-01");
  assert.equal(await record("IMG-001-01").count(), 0);
  await page.locator("#search").fill("办公用品");
  assert.equal(await page.locator(".record").count(), 1);
  await page.locator("#search").clear();
  assert.equal(await page.locator(".record").count(), 0);
  await page.locator(".group-toggle").first().click();
  console.log("通过：分组、搜索、同源预览、图像缩放与平移、固定编辑面板");

  await field("merchant").fill("尚未确认的改动");
  await saved();
  await reset("undo");
  await textIs("#action-message", "已撤销");
  assert.equal(await field("merchant").inputValue(), "示例店铺");
  await field("paid").fill("0.10");
  await page.evaluate(() => {
    const transaction = IDBDatabase.prototype.transaction;
    IDBDatabase.prototype.transaction = function (...args) {
      const active = transaction.apply(this, args);
      if (Array.isArray(args[0]) && args[0].includes("confirmed") && args[1] === "readwrite") {
        IDBDatabase.prototype.transaction = transaction;
        queueMicrotask(() => active.abort());
      }
      return active;
    };
  });
  await page.locator("#confirm").click();
  await textIs("#action-message", "本地保存已中止");
  assert.equal(await state(), "未审核");
  await reset("undo");
  await textIs("#action-message", "已撤销");
  assert.equal(await state(), "未审核");
  assert.equal(await field("paid").inputValue(), "0.1");
  await field("paid").fill("0.10");
  await confirm("IMG-001-02", "核对无误");
  await page.locator("#confirm").click();
  await textIs("#action-message", "请填写");
  await flags().last().check();
  await saved();
  await field("paid").fill("0");
  assert.equal(await flags().last().isChecked(), false);
  await field("paid").clear();
  await flags().last().check();
  await saved();
  await page.locator("#skip").click();
  await textIs("#record-id", "INV-002");
  await page.locator("#preview-media canvas").waitFor();
  assert.match(workers[0], /^blob:/);
  await textIs("#page-number", "1 / 2");
  await page.locator("#next-page").click();
  await textIs("#page-number", "2 / 2");
  await page.locator("#previous-page").click();
  await textIs("#page-number", "1 / 2");
  assert.equal(await page.locator(".editor").evaluate(node => node.offsetHeight), 300);
  assert.equal(await field("number").inputValue(), "00002");
  await go("IMG-001-02");
  assert.equal(await state(), "未审核");
  assert.ok(await flags().last().isChecked());
  await confirm("INV-002", "核对完成（存在无法确定项）");
  await go("IMG-001-01");
  await field("merchant").fill("已修改的待审核草稿");
  await saved();
  assert.equal(await state(), "未审核");
  await page.reload();
  await textIs("#record-id", "IMG-001-01");
  assert.equal(await field("merchant").inputValue(), "已修改的待审核草稿");
  assert.match(await page.locator(".original").first().textContent(), /AI 原始值：示例店铺/);
  await reset("undo");
  await textIs("#record-state", "核对无误");
  assert.equal(await field("merchant").inputValue(), "示例店铺");
  await chooseFolder();

  // Search also expands the group after refresh.
  await page.locator("#search").fill("00002");
  await go("INV-002");
  await page.locator("#search").clear();
  await field("number").fill("000007");
  await field("items").fill("清单甲\n清单乙 _x0041_");
  await flags().last().check();
  await confirm("INV-003", "修改后确认（存在无法确定项）");
  await page.locator("#preview-media canvas").waitFor();
  assert.equal(await page.locator("#pages").isVisible(), false);
  await field("items").fill("更新的项目\n第二行");
  await confirm("INV-003", "修改后确认");
  assert.ok(await page.locator("#export").isVisible());
  assert.ok(await page.locator("#export").isEnabled());
  assert.equal(await page.locator("#export-help").isVisible(), false);
  await page.locator('[data-filter="pending"]').click();
  assert.equal(await page.locator(".record").count(), 0);
  await page.locator('[data-filter="confirmed"]').click();
  await page.locator("#search").fill("000007");
  assert.equal(await page.locator(".record").count(), 1);
  await go("INV-002");
  await page.locator("#search").clear();
  await page.locator('[data-filter="all"]').click();
  await reset("original");
  await page.locator('#original-dialog button[value="cancel"]').click();
  assert.equal(await state(), "修改后确认（存在无法确定项）");
  await reset("original");
  await page.locator('#original-dialog button[value="restore"]').click();
  await textIs("#record-state", "未审核");
  assert.ok(await page.locator("#export").isVisible());
  assert.ok(await page.locator("#export").isDisabled());
  assert.equal(await page.locator("#export-help").textContent(), "还有 1 条待确认");
  assert.equal(await field("number").inputValue(), "00002");
  assert.equal(await field("total").inputValue(), "125.3");
  assert.equal(await flags().last().isChecked(), false);
  await page.locator("#skip").click();
  await textIs("#action-message", "没有其他待核对");
  await reset("undo");
  await textIs("#record-state", "修改后确认（存在无法确定项）");
  assert.ok(await page.locator("#export").isEnabled());
  assert.equal(await field("number").inputValue(), "000007");
  assert.equal(await field("total").inputValue(), "");
  assert.ok(await flags().last().isChecked());
  console.log("通过：两类审核、五种状态、跳过、重置、重新编辑、快照隔离和刷新恢复");

  const downloadPromise = page.waitForEvent("download");
  await page.locator("#export").click();
  const exported = join(dirname(workbook), "发票汇总_审核完成.xlsx");
  await (await downloadPromise).saveAs(exported);
  assert.deepEqual(await readFile(workbook), source);
  const resultBytes = await readFile(exported);
  const parts = await page.evaluate(([input, output]) => {
    const base = ReviewWorkbook.open(new Uint8Array(input));
    const result = ReviewWorkbook.open(new Uint8Array(output));
    const differing = Object.keys(base.parts).filter(part => {
      const a = base.parts[part], b = result.parts[part];
      return !b || a.length !== b.length || a.some((byte, index) => byte !== b[index]);
    }).sort();
    return {
      differing,
      meta: result.meta.state,
      current: result.records[2].draft,
      ai: result.records[2].original,
    };
  }, [[...source], [...resultBytes]]);
  assert.deepEqual(parts.differing, [
    "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/sharedStrings.xml",
    "xl/workbook.xml", "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml",
  ]);
  assert.equal(parts.meta, "hidden");
  assert.equal(parts.ai.number, "00002");
  assert.equal(parts.current.values.items, "清单甲\n清单乙 _x0041_");
  assert.deepEqual(parts.current.unknown, ["total"]);

  await page.locator("#workbook-input").setInputFiles(exported);
  await textIs("#workbook-name", "审核完成");
  await textIs("#progress", "4 / 4");
  await page.locator("#search").fill("000007");
  await go("INV-002");
  assert.equal(await field("number").inputValue(), "000007");
  assert.ok(await flags().last().isChecked());
  await textIs("#preview-message", "请先选择");
  await chooseFolder();
  await page.locator("#preview-media canvas").waitFor();

  const altered = await page.evaluate(bytes => {
    const archive = fflate.unzipSync(new Uint8Array(bytes));
    const file = "docProps/core.xml";
    archive[file] = fflate.strToU8(fflate.strFromU8(archive[file]).replace("</cp:coreProperties>", "<!-- changed --></cp:coreProperties>"));
    return [...fflate.zipSync(archive)];
  }, [...source]);
  const other = join(root, "发票汇总.xlsx");
  await writeFile(other, new Uint8Array(altered));
  await page.locator("#workbook-input").setInputFiles(other);
  await page.locator('#changed-dialog button[value="start"]').click();
  await textIs("#progress", "0 / 4");
  assert.equal(await field("merchant").inputValue(), "示例店铺");
  await page.locator("#workbook-input").setInputFiles(workbook);
  await textIs("#progress", "4 / 4");
  const missingBytes = await page.evaluate(bytes => {
    const archive = fflate.unzipSync(new Uint8Array(bytes));
    const file = "xl/worksheets/_rels/sheet3.xml.rels";
    const doc = new DOMParser().parseFromString(fflate.strFromU8(archive[file]), "application/xml");
    const links = [...doc.documentElement.children].filter(rel => rel.getAttribute("Type").endsWith("/hyperlink"));
    links[0].setAttribute("Target", "证据文件/标准发票/缺失文件.pdf");
    archive[file] = fflate.strToU8(new XMLSerializer().serializeToString(doc));
    return [...fflate.zipSync(archive)];
  }, [...source]);
  const missing = join(root, "missing-evidence.xlsx");
  await writeFile(missing, new Uint8Array(missingBytes));
  await page.locator("#workbook-input").setInputFiles(missing);
  await textIs("#workbook-name", "missing-evidence.xlsx");
  await chooseFolder();
  await page.locator("#search").fill("00002");
  await go("INV-002");
  await textIs("#preview-message", "没有链接指向的文件");
  assert.equal(await field("number").inputValue(), "00002");
  await page.locator("#search").fill("00003");
  await go("INV-003");
  await page.locator("#preview-media canvas").waitFor();
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
  console.log("通过：离线真实 XLSX 导出、原件保留、结构对比、重新导入、草稿指纹隔离");
  console.log("原始工作簿 " + workbook + "\n导出工作簿 " + exported);
} catch (error) {
  console.error(await page.locator("body").innerText());
  throw error;
} finally {
  await browser.close();
}
