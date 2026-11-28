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
const context = await browser.newContext({ viewport: { width: 1776, height: 960 }, offline: true });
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
const progress = (passed, rejected, pending) =>
  textIs("#progress", `共 5 · 已通过 ${passed} · 未通过 ${rejected} · 待审核 ${pending}`);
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
const reject = async (value = "reject") => {
  await page.locator("#reject").click();
  const dialog = page.locator("#reject-dialog");
  assert.equal(await dialog.locator(":focus").getAttribute("value"), "cancel");
  await dialog.locator(`button[value="${value}"]`).click();
};
const abortNextConclusion = () => page.evaluate(() => {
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
  const results = await page.evaluate(async bytes => {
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
      const money = Review.recordFields(record).find(field => field.money);
      if (!record.draft.values[money.id]) record.draft = Review.update(record, money, "", true);
      if (record.id === "IMG-001-01") record.draft = Review.update(record, Review.fields.screenshot[0], "验收店铺");
      record.draft = Review.confirm(record);
    }
    const remappedExport = ReviewWorkbook.open(await ReviewWorkbook.exportCopy(movedBytes, remapped.records.reverse()));
    const clearing = base.records[2];
    clearing.draft = Review.update(clearing, Review.fields.invoice[2], "", true);
    const tail = base.records[3];
    const negativeTailWorkbook = fflate.unzipSync(xlsx);
    edit(negativeTailWorkbook, sheet, doc => {
      cell(doc, "H2").querySelector("v").textContent = "-6.899999999999999E-1";
    });
    const negativeTail = ReviewWorkbook.open(fflate.zipSync(negativeTailWorkbook));
    const legacy = fflate.unzipSync(xlsx);
    for (const [path, col] of [[sheet, "N"], ["xl/worksheets/sheet3.xml", "K"]]) {
      edit(legacy, path, doc => {
        const rule = doc.querySelector(`dataValidation[sqref^="${col}2"]`);
        rule.querySelector("formula1").textContent = `"${Review.legacyStates.join(",")}"`;
        rule.setAttribute("error", "请使用下拉列表中的五个选项。");
      });
    }
    const legacyBytes = fflate.zipSync(legacy);
    const legacyBook = ReviewWorkbook.open(legacyBytes);
    let blockedPending;
    try {
      await ReviewWorkbook.exportCopy(legacyBytes, legacyBook.records);
    } catch (error) {
      blockedPending = error.message;
    }
    for (const record of legacyBook.records) record.draft = Review.reject(record);
    const legacyExport = ReviewWorkbook.open(await ReviewWorkbook.exportCopy(legacyBytes, legacyBook.records));
    const textMoney = fflate.unzipSync(xlsx);
    edit(textMoney, sheet, doc => {
      const paid = cell(doc, "H2");
      paid.setAttribute("t", "str");
      paid.querySelector("v").textContent = "0.1";
    });
    const textMoneyBytes = fflate.zipSync(textMoney);
    const textMoneyBook = ReviewWorkbook.open(textMoneyBytes);
    for (const record of textMoneyBook.records) {
      const money = Review.recordFields(record).find(field => field.money);
      if (!record.draft.values[money.id]) record.draft = Review.update(record, money, "", true);
      record.draft = Review.confirm(record);
    }
    const textMoneyExport = ReviewWorkbook.open(await ReviewWorkbook.exportCopy(textMoneyBytes, textMoneyBook.records));
    return {
      paths, rejected,
      remappedMerchant: remappedExport.records[0].draft.values.merchant,
      clearing: Review.confirm(clearing).status,
      invoiceTail: { initial: tail.original.total, visible: tail.draft.values.total, state: Review.confirm(tail).status },
      negativeTail: negativeTail.records[0].draft.values.paid,
      blockedPending,
      legacyUpgrade: legacyExport.details.map(detail => detail.legacyValidations.length),
      legacyStatuses: legacyExport.records.map(record => record.draft.status),
      confirmedAmountType: textMoneyExport.details[0].doc.querySelector('c[r="H2"]').getAttribute("t"),
      newDropdowns: base.details.map(sheet => [...sheet.doc.querySelectorAll("dataValidation formula1")]
        .find(node => node.textContent.includes("未审核")).textContent),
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
  assert.match(results.blockedPending, /全部记录均需完成审核/);
  assert.deepEqual(results.legacyUpgrade, [0, 0]);
  assert.deepEqual(results.legacyStatuses, Array(5).fill("审核不通过"));
  assert.equal(results.confirmedAmountType, null);
  const sixOptions = '"未审核,核对无误,修改后确认,核对完成（存在无法确定项）,修改后确认（存在无法确定项）,审核不通过"';
  assert.deepEqual(results.newDropdowns, [sixOptions, sixOptions]);
  assert.match(results.tooPrecise, /有效的 Excel 数值金额/);
  assert.match(results.invalidLarge, /有效的 Excel 数值金额/);
  assert.equal(results.acceptsManualTail, false);
  assert.deepEqual(results.absolute, ["证据文件", "中文 #.pdf"]);
  for (const key of ["old", "badStatus"]) assert.match(results[key], /人工审核情况/);
  for (const key of ["noValidation", "badValidation", "noCoverage"]) assert.match(results[key], /有效的下拉框/);
  assert.match(results.duplicated, /重复记录编号/);
  assert.match(results.missingId, /缺少记录编号/);
  assert.equal(results.number, "00002");
  assert.equal(results.original, "笔记本\n办公用品");
  console.log("通过：真实 XLSX 接口、严格校验、隐藏 AI 值、相对及旧绝对路径");

  await chooseFolder();
  await textIs("#record-id", "IMG-001-01");
  assert.ok(await page.locator("#export").isVisible());
  assert.ok(await page.locator("#export").isDisabled());
  assert.equal(await page.locator("#export").getAttribute("title"), "还有 5 条待审核");
  await progress(0, 0, 5);
  assert.deepEqual(await page.locator(".toolbar > button").evaluateAll(buttons => buttons.map(button => button.id)),
    ["choose-directory", "choose-workbook", "choose-evidence", "export"]);
  assert.deepEqual(await page.locator(".actions > button").evaluateAll(buttons => buttons.map(button => button.id)),
    ["reset", "skip", "reject", "confirm"]);
  const size = (selector, property) => page.locator(selector).first().evaluate((node, property) =>
    parseInt(getComputedStyle(node)[property], 10), property);
  for (const [selector, property, expected] of [
    [".group-toggle", "height", 40], [".record-detail", "fontSize", 14], [".editor h2", "fontSize", 16],
    [".field-label", "fontSize", 15], ["#field-paid", "fontSize", 16], [".original", "fontSize", 13],
    ["#export", "height", 42],
    [".editor-content", "paddingLeft", 18],
  ]) assert.equal(await size(selector, property), expected, selector);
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
  const box = selector => page.locator(selector).boundingBox();
  async function assertActionRow() {
    const layout = await page.locator(".actions").evaluate(row => {
      const edges = row.getBoundingClientRect();
      return [...row.children].map(button => {
        const { width, height, left, right, top } = button.getBoundingClientRect();
        const range = document.createRange();
        range.selectNodeContents(button);
        const text = range.getBoundingClientRect();
        return { width, height, top, left: left - edges.left, right: edges.right - right,
          wholeLabel: range.getClientRects().length === 1 && text.left >= left && text.right <= right,
          font: getComputedStyle(button).fontSize };
      });
    });
    assert.equal(layout[0].left, 0);
    assert.equal(layout.at(-1).right, 0);
    for (const [index, button] of layout.entries()) {
      assert.equal(button.height, 48);
      assert.equal(button.font, "14px");
      assert.equal(button.top, layout[0].top);
      assert.ok(Math.abs(button.width - layout[0].width) < 0.05);
      assert.ok(button.wholeLabel);
      if (index) assert.equal(button.left - layout[index - 1].left - layout[index - 1].width, 8);
    }
  }
  const orderFields = { merchant: 48, products: 120, paid: 40 };
  const invoiceFields = { number: 48, items: 120, total: 40 };
  async function assertFieldRows(fields) {
    const form = await box("#fields");
    for (const [id, height] of Object.entries(fields)) {
      const row = `.field:has(#field-${id})`;
      const input = await box(`#field-${id}`);
      const label = await box(`${row} .field-label`);
      const flag = await box(`${row} .unknown`);
      const checkbox = await box(`${row} .unknown input`);
      const original = await box(`${row} .original`);
      assert.equal(input.x, form.x);
      assert.equal(input.width, form.width);
      assert.equal(input.height, height);
      assert.equal(label.x, input.x);
      assert.equal(checkbox.x - (label.x + label.width), 16);
      assert.ok(flag.x + flag.width < input.x + input.width);
      assert.ok(label.y < flag.y + flag.height && flag.y < label.y + label.height);
      assert.ok(input.y > flag.y + flag.height);
      assert.ok(original.y > input.y + input.height);
    }
  }
  const geometry = async () => ({ sidebar: await box(".sidebar"), preview: await box(".preview"), editor: await box(".editor") });
  const viewport = page.locator("#preview-canvas");
  const media = page.locator("#preview-media");
  const scroll = locator => locator.evaluate(node => node.scrollTop);
  const previewState = () => viewport.evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop,
    width: document.querySelector("#preview-media").getBoundingClientRect().width }));
  const noVerticalPageScroll = () => page.evaluate(() => [...document.querySelectorAll("html, body, main")]
    .every(node => node.scrollHeight === node.clientHeight));
  const desktop = await geometry();
  assert.equal(desktop.sidebar.width, 250);
  assert.equal(desktop.preview.y, desktop.editor.y);
  assert.equal(desktop.preview.height, desktop.editor.height);
  assert.equal(desktop.preview.x + desktop.preview.width, desktop.editor.x);
  assert.ok(Math.abs(desktop.preview.width - (1776 - 250) * 0.65) < 1);
  assert.ok(Math.abs(desktop.editor.width - (1776 - 250) * 0.35) < 1);
  assert.ok(await noVerticalPageScroll());
  await textIs("#record-type", "截图订单");
  assert.equal(await page.locator(".record-title").first().getAttribute("title"), "示例店铺");
  assert.equal(await page.locator(".record-detail").first().getAttribute("title"), "笔记本\n办公用品");
  await assertFieldRows(orderFields);
  await assertActionRow();

  await page.setViewportSize({ width: 1370, height: 780 });
  const minimum = await geometry();
  assert.equal(minimum.preview.width, 620);
  assert.equal(minimum.editor.width, 500);
  assert.equal(minimum.preview.y, minimum.editor.y);
  await assertFieldRows(orderFields);
  await assertActionRow();
  await page.setViewportSize({ width: 1369, height: 780 });
  const stacked = await geometry();
  assert.equal(stacked.sidebar.width, 250);
  assert.equal(stacked.preview.x, stacked.editor.x);
  assert.equal(stacked.preview.y + stacked.preview.height, stacked.editor.y);

  await page.setViewportSize({ width: 960, height: 475 });
  const narrow = await geometry();
  const footer = await box(".editor-footer");
  const editorHeader = await box(".editor .section-bar");
  const topbar = await box(".topbar");
  const narrowExport = await box("#export");
  assert.ok(narrow.editor.width >= 500);
  assert.ok(narrowExport.x + narrowExport.width <= 960);
  assert.equal(footer.y + footer.height, 475);
  assert.ok(await noVerticalPageScroll());
  const scrollOver = async (selector, distance) => {
    const { x, y, width, height } = await box(selector);
    await page.mouse.move(x + width / 2, y + height / 2);
    await page.mouse.wheel(0, distance);
    await page.waitForFunction(([selector, distance]) => distance > 0
      ? document.querySelector(selector).scrollTop > 0 : document.querySelector(selector).scrollTop === 0, [selector, distance]);
  };
  await scrollOver(".editor-content", 140);
  assert.equal(await scroll(viewport), 0);
  assert.equal(await scroll(page.locator("#records")), 0);
  assert.deepEqual(await box(".editor .section-bar"), editorHeader);
  assert.deepEqual(await box(".editor-footer"), footer);
  await assertActionRow();
  await page.locator(".editor-content").evaluate(node => { node.scrollTop = node.scrollHeight; });
  const lastOriginal = await page.locator(".original").last().boundingBox();
  assert.ok(lastOriginal.y + lastOriginal.height < footer.y);
  for (const selector of ["#reset", "#skip", "#reject", "#confirm"]) {
    const action = await box(selector);
    assert.ok(action.y + action.height <= 475 && action.x + action.width <= 960);
  }
  await scrollOver("#records", 130);
  assert.equal(await scroll(viewport), 0);
  assert.deepEqual(await box(".topbar"), topbar);
  await scrollOver("#records", -130);
  await scrollOver(".editor-content", -1000);
  await page.setViewportSize({ width: 960, height: 340 });
  const shortFooter = await box(".editor-footer");
  assert.equal(shortFooter.y + shortFooter.height, 340);
  await assertActionRow();
  assert.ok(await noVerticalPageScroll());
  await page.setViewportSize({ width: 700, height: 480 });
  assert.equal((await geometry()).editor.width, 500);
  const rightEdge = await page.locator("main").evaluate(node => {
    node.scrollLeft = node.scrollWidth;
    return node.scrollLeft;
  });
  assert.equal(rightEdge, 50);
  const compactConfirm = await box("#confirm");
  assert.ok(compactConfirm.x + compactConfirm.width <= 700 && compactConfirm.y + compactConfirm.height <= 480);
  assert.ok(await noVerticalPageScroll());
  await page.setViewportSize({ width: 1776, height: 960 });
  await page.waitForFunction(() => {
    const view = document.querySelector("#preview-canvas");
    return Math.abs(document.querySelector("#preview-media").getBoundingClientRect().width - (view.clientWidth - 24)) < 1;
  });
  const area = await box("#preview-canvas");
  const center = { x: area.x + area.width / 2, y: area.y + area.height / 2 };
  const cursor = { x: Math.round(center.x + 30), y: Math.round(center.y - 50) };
  const initial = await previewState();
  assert.equal(initial.y, 0);
  assert.equal(initial.x, 0);
  await scrollOver("#preview-canvas", 440);
  assert.equal((await previewState()).width, initial.width);
  assert.equal(await scroll(page.locator("#records")), 0);
  assert.equal(await scroll(page.locator(".editor-content")), 0);
  const localPoint = () => media.evaluate((node, point) => {
    const { left, top, width, height } = node.getBoundingClientRect();
    return [(point.x - left) / width, (point.y - top) / height];
  }, cursor);
  const before = await localPoint();
  await page.mouse.move(cursor.x, cursor.y);
  await page.keyboard.down("Control");
  await page.mouse.wheel(0, -420);
  await page.keyboard.up("Control");
  await page.waitForFunction(initial => document.querySelector("#preview-media").getBoundingClientRect().width > initial, initial.width);
  const zoomed = await previewState();
  const after = await localPoint();
  assert.ok(before.every((value, index) => Math.abs(value - after[index]) < 0.002));
  await page.mouse.down();
  await page.mouse.move(center.x + 70, center.y + 45);
  await page.mouse.up();
  const panned = await previewState();
  assert.notEqual(zoomed.x, panned.x);
  assert.notEqual(zoomed.y, panned.y);
  assert.equal(zoomed.width, panned.width);
  await go("IMG-001-02");
  await assertFieldRows(orderFields);
  assert.deepEqual(await previewState(), panned);
  assert.deepEqual(await geometry(), desktop);
  assert.equal(await field("paid").inputValue(), "");
  await page.locator("#zoom-actual").click();
  assert.equal((await previewState()).width, 360);
  await page.locator("#zoom-in").click();
  assert.equal((await previewState()).width, 450);
  await page.locator("#zoom-out").click();
  assert.equal((await previewState()).width, 360);
  await page.locator("#zoom-fit").click();
  const fitted = await previewState();
  assert.ok(fitted.width < 360);
  assert.equal(fitted.y, 0);
  await page.mouse.dblclick(center.x, center.y);
  assert.ok((await previewState()).width > fitted.width);
  await page.mouse.dblclick(center.x, center.y);
  assert.deepEqual(await previewState(), fitted);
  console.log("通过：1776px 三栏、1370px 最小宽度、窄窗独立滚动与固定操作栏、长截图滚动缩放及同源保留");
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
  const longProducts = Array.from({ length: 12 }, (_, index) => `商品 ${index + 1}`).join("\n");
  await field("products").fill(longProducts);
  await field("products").evaluate(node => { node.scrollTop = node.scrollHeight; });
  assert.equal(await size("#field-products", "height"), 120);
  assert.ok(await scroll(field("products")) > 0);
  assert.equal(await field("products").inputValue(), longProducts);
  await saved();
  await reset("undo");
  await textIs("#action-message", "已撤销");
  assert.equal(await field("merchant").inputValue(), "示例店铺");
  assert.equal(await field("products").inputValue(), "笔记本\n办公用品");
  await field("paid").fill("0.10");
  await abortNextConclusion();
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
  await page.locator(".unknown").last().click({ position: { x: 30, y: 12 } });
  assert.ok(await flags().last().isChecked());
  await saved();
  await field("paid").fill("0");
  assert.equal(await flags().last().isChecked(), false);
  await field("paid").clear();
  await flags().last().check();
  await saved();
  await page.locator("#skip").click();
  await textIs("#record-id", "INV-002");
  await page.locator("#preview-media canvas").waitFor();
  await textIs("#record-type", "标准发票");
  assert.equal(await viewport.evaluate(node => node.scrollHeight - node.clientHeight), 0);
  assert.equal(await viewport.evaluate(node => node.scrollWidth - node.clientWidth), 0);
  assert.match(workers[0], /^blob:/);
  await textIs("#page-number", "1 / 2");
  const fittedPdf = await previewState();
  const firstCanvas = await page.locator("#preview-media canvas").elementHandle();
  await page.locator("#zoom-in").click();
  await page.waitForFunction(canvas => {
    const updated = document.querySelector("#preview-media canvas");
    return updated && updated !== canvas;
  }, firstCanvas);
  await firstCanvas.dispose();
  assert.ok((await previewState()).width > fittedPdf.width);
  assert.deepEqual(await geometry(), desktop);
  await page.locator("#next-page").click();
  await textIs("#page-number", "2 / 2");
  await page.locator("#previous-page").click();
  await textIs("#page-number", "1 / 2");
  assert.deepEqual(await previewState(), fittedPdf);
  assert.deepEqual(await geometry(), desktop);
  assert.equal(await field("number").inputValue(), "00002");
  await assertFieldRows(invoiceFields);
  const originalInvoiceItems = await field("items").inputValue();
  assert.match(originalInvoiceItems, /^文具\n办公耗材\n货号/);
  const itemBaseline = page.locator(".field:has(#field-items) .original");
  const originalLayout = await itemBaseline.evaluate(node => ({
    content: node.firstChild.textContent, width: node.clientWidth, scrollWidth: node.scrollWidth,
    height: node.clientHeight, scrollHeight: node.scrollHeight, lineHeight: parseFloat(getComputedStyle(node).lineHeight),
  }));
  assert.equal(originalLayout.content, `AI 原始值：${originalInvoiceItems}`);
  assert.equal(originalLayout.width, originalLayout.scrollWidth);
  assert.equal(originalLayout.height, originalLayout.scrollHeight);
  assert.ok(originalLayout.height > originalInvoiceItems.split("\n").length * originalLayout.lineHeight);
  await field("items").evaluate(node => { node.scrollTop = node.scrollHeight; });
  assert.equal(await size("#field-items", "height"), 120);
  assert.ok(await scroll(field("items")) > 0);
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
  assert.equal(await size("#field-items", "height"), 120);
  const additionalItems = Array.from({ length: 5 }, (_, index) => `人工核对项目 ${index + 1}`);
  const editedItems = ["清单甲", "清单乙 _x0041_", ...additionalItems].join("\n");
  await field("items").fill(editedItems);
  assert.equal(await size("#field-items", "height"), 120);
  await saved();
  await page.reload();
  await textIs("#record-id", "INV-002");
  assert.equal(await field("items").inputValue(), editedItems);
  assert.equal(await size("#field-items", "height"), 120);
  assert.equal(await itemBaseline.evaluate(node => node.firstChild.textContent), originalLayout.content);
  await chooseFolder();
  await page.locator(".unknown").last().click({ position: { x: 30, y: 12 } });
  assert.ok(await flags().last().isChecked());
  await confirm("INV-003", "修改后确认（存在无法确定项）");
  await assertFieldRows(invoiceFields);
  console.log("通过：固定高度全宽字段、多行内部滚动、复选框文字切换、切换记录及多行草稿恢复");
  await page.locator("#search").fill("00004");
  await go("INV-004");
  await page.locator("#search").clear();
  await field("number").fill("000009");
  await field("total").fill("=1+2");
  await flags().nth(1).check();
  await saved();
  await reject("cancel");
  await page.locator("#reject-dialog").waitFor({ state: "hidden" });
  assert.equal(await state(), "未审核");
  assert.equal(await field("total").inputValue(), "=1+2");
  await abortNextConclusion();
  await reject();
  await textIs("#action-message", "本地保存已中止");
  assert.equal(await state(), "未审核");
  assert.equal(await field("number").inputValue(), "000009");
  await page.locator('[data-filter="pending"]').click();
  await reject();
  await textIs("#record-id", "INV-003");
  await textIs("#save-status", "不通过结论已保存");
  await progress(3, 1, 1);
  assert.equal(await record("INV-004").count(), 0);
  await page.locator("#preview-media canvas").waitFor();
  assert.equal(await page.locator("#pages").isVisible(), false);
  await field("items").fill("更新的项目\n第二行");
  await page.locator('[data-filter="all"]').click();
  await confirm("INV-003", "修改后确认");
  await progress(4, 1, 0);
  assert.ok(await page.locator("#export").isVisible());
  assert.ok(await page.locator("#export").isEnabled());
  assert.ok(await page.locator("#completion").isVisible());
  await page.locator('[data-filter="pending"]').click();
  assert.equal(await page.locator(".record").count(), 0);
  await page.locator('[data-filter="rejected"]').click();
  assert.equal(await page.locator(".record").count(), 1);
  assert.equal(await record("INV-004").locator(".badge").getAttribute("data-category"), "rejected");
  assert.equal(await page.locator(".group-count").last().textContent(), "1/1");
  await go("INV-004");
  await page.locator("#skip").click();
  await textIs("#action-message", "没有其他待审核");
  assert.equal(await state(), "审核不通过");
  await page.locator('[data-filter="passed"]').click();
  await page.locator("#search").fill("000009");
  assert.equal(await page.locator(".record").count(), 0);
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
  assert.equal(await page.locator("#export").getAttribute("title"), "还有 1 条待审核");
  assert.equal(await field("number").inputValue(), "00002");
  assert.equal(await field("total").inputValue(), "125.3");
  assert.equal(await flags().last().isChecked(), false);
  await page.locator("#skip").click();
  await textIs("#action-message", "没有其他待审核");
  await reset("undo");
  await textIs("#record-state", "修改后确认（存在无法确定项）");
  assert.ok(await page.locator("#export").isEnabled());
  assert.equal(await field("number").inputValue(), "000007");
  assert.equal(await field("total").inputValue(), "");
  assert.ok(await flags().last().isChecked());

  await go("INV-004");
  assert.equal(await state(), "审核不通过");
  assert.equal(await field("number").inputValue(), "000009");
  assert.equal(await field("total").inputValue(), "=1+2");
  assert.ok(await flags().nth(1).isChecked());
  await field("number").fill("不通过后的临时草稿");
  await saved();
  assert.equal(await state(), "未审核");
  await progress(4, 0, 1);
  assert.ok(await page.locator("#export").isDisabled());
  await page.reload();
  await textIs("#record-id", "INV-004");
  await progress(4, 0, 1);
  assert.equal(await state(), "未审核");
  assert.equal(await field("number").inputValue(), "不通过后的临时草稿");
  assert.match(await page.locator(".original").first().textContent(), /AI 原始值：00004/);
  await reset("original");
  await page.locator('#original-dialog button[value="restore"]').click();
  await textIs("#action-message", "已恢复 AI 原始识别值");
  assert.equal(await field("number").inputValue(), "00004");
  assert.equal(await field("total").inputValue(), "0.07");
  assert.equal(await flags().nth(1).isChecked(), false);
  await reset("undo");
  await textIs("#record-state", "审核不通过");
  assert.equal(await field("number").inputValue(), "000009");
  assert.equal(await field("total").inputValue(), "=1+2");
  assert.ok(await flags().nth(1).isChecked());
  await field("number").fill("临时变更");
  await field("number").fill("000009");
  await saved();
  assert.ok(await page.locator("#export").isDisabled());
  await reject();
  await textIs("#save-status", "不通过结论已保存");
  await progress(4, 1, 0);
  await page.waitForFunction(() => !document.getElementById("export").disabled);
  assert.equal(await state(), "审核不通过");
  console.log("通过：六种状态、通过与不通过、筛选、跳过、重置、事务中止及刷新恢复");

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
      statuses: result.records.map(record => record.draft.status),
      rejected: result.records[4],
      identities: result.records.map(({ key, target }) => [key, target]),
      baseIdentities: base.records.map(({ key, target }) => [key, target]),
      rejectedAmount: result.details[1].doc.querySelector('c[r="E4"]').getAttribute("t"),
    };
  }, [[...source], [...resultBytes]]);
  assert.deepEqual(parts.differing, [
    "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/sharedStrings.xml",
    "xl/workbook.xml", "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml",
  ]);
  assert.equal(parts.meta, "hidden");
  assert.equal(parts.ai.number, "00002");
  assert.equal(parts.current.values.items, editedItems);
  assert.equal(parts.ai.items, originalInvoiceItems);
  assert.deepEqual(parts.current.unknown, ["total"]);
  assert.deepEqual(parts.statuses, [
    "核对无误", "核对完成（存在无法确定项）", "修改后确认（存在无法确定项）", "修改后确认", "审核不通过",
  ]);
  assert.deepEqual(parts.identities, parts.baseIdentities);
  assert.deepEqual(parts.rejected.draft.values, { number: "000009", items: "", total: "=1+2" });
  assert.deepEqual(parts.rejected.draft.unknown, ["items"]);
  assert.equal(parts.rejected.original.number, "00004");
  assert.equal(parts.rejectedAmount, "inlineStr");

  await page.locator("#workbook-input").setInputFiles(exported);
  await textIs("#workbook-name", "审核完成");
  await progress(4, 1, 0);
  await page.locator("#search").fill("000009");
  await go("INV-004");
  assert.equal(await state(), "审核不通过");
  assert.ok(await flags().nth(1).isChecked());
  await field("total").fill("7");
  await reset("undo");
  await textIs("#record-state", "审核不通过");
  assert.equal(await field("total").inputValue(), "=1+2");
  await page.locator("#search").fill("000007");
  await go("INV-002");
  assert.equal(await field("number").inputValue(), "000007");
  assert.equal(await field("items").inputValue(), editedItems);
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
  await progress(0, 0, 5);
  assert.equal(await field("merchant").inputValue(), "示例店铺");
  await page.locator("#workbook-input").setInputFiles(workbook);
  await progress(4, 1, 0);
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
