"use strict";

globalThis.ReviewWorkbook = (() => {
  const M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const P = "http://schemas.openxmlformats.org/package/2006/relationships";
  const C = "http://schemas.openxmlformats.org/package/2006/content-types";
  const BOOK = "xl/workbook.xml";
  const CONTENT = "[Content_Types].xml";
  const META = "_HTML_Review";
  const META_VERSION = "1";
  const META_HEADERS = ["工作表类型", "记录编号", "无法确定字段"];
  const { statusHeader, states, legacyStates, pending, rejected, fields, recordFields, sheetNames, isImageOrder, groupKey } = Review;
  const names = ["统计总览", sheetNames.screenshot, sheetNames.invoice, "待分类文件"];
  const groupHeaderRow = 41;

  const elements = (node, name, ns = M) => node.getElementsByTagNameNS(ns, name);
  const children = (node, name, ns = M) => [...(node?.children || [])]
    .filter(child => child.namespaceURI === ns && child.localName === name);
  const child = (node, name, ns = M) => children(node, name, ns)[0];
  const serialize = node => new XMLSerializer().serializeToString(node);

  function check(condition, message) {
    if (!condition) throw new Error(message);
  }

  function xml(parts, path) {
    check(Object.hasOwn(parts, path), `工作簿缺少 ${path}。`);
    const doc = new DOMParser().parseFromString(fflate.strFromU8(parts[path]), "application/xml");
    check(!doc.doctype && !doc.getElementsByTagName("parsererror").length, `工作簿内的 ${path} 无效。`);
    return doc;
  }

  function relPath(part) {
    const slash = part.lastIndexOf("/");
    return part.slice(0, slash + 1) + "_rels/" + part.slice(slash + 1) + ".rels";
  }

  function relations(parts, part, required = true) {
    const path = relPath(part);
    if (!required && !Object.hasOwn(parts, path)) return new Map();
    const map = new Map();
    for (const rel of elements(xml(parts, path), "Relationship", P)) {
      const id = rel.getAttribute("Id");
      check(id && !map.has(id), `工作簿部件 ${part} 的关系编号无效。`);
      map.set(id, rel);
    }
    return map;
  }

  function partTarget(part, rel, type) {
    check(rel?.getAttribute("Type") === `${R}/${type}`
      && rel.getAttribute("TargetMode") !== "External", `工作簿缺少有效的 ${type} 关系。`);
    const target = decodeURIComponent(rel.getAttribute("Target"));
    const path = target.startsWith("/") ? [] : part.split("/").slice(0, -1);
    for (const segment of target.replace(/^\//, "").split("/")) {
      check(segment && !/[:\\?#\x00-\x1f]/.test(segment), "工作簿内部部件路径无效。");
      if (segment === "..") {
        check(path.length, "工作簿内部部件路径越界。");
        path.pop();
      } else if (segment !== ".") path.push(segment);
    }
    return path.join("/");
  }

  // OOXML encodes certain literal characters as _xHHHH_, including a literal escape prefix.
  const unescapeText = value => value.replace(/_x([0-9a-f]{4})_/gi,
    (_, hex) => String.fromCharCode(parseInt(hex, 16)));
  const escapeText = value => value.replace(/_x(?=[0-9a-f]{4}_)/gi, "_x005F_x")
    .replace(/[\x00-\x08\x0b-\x0d\x0e-\x1f\ufffe\uffff]/g,
      char => "_x" + char.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_");

  function richText(node) {
    if (!node) return "";
    return [...node.children].map(run => run.localName === "t" ? run.textContent
      : run.localName === "r" ? child(run, "t")?.textContent ?? "" : "").join("");
  }

  function readCell(cell, strings) {
    if (!cell) return { type: "n", value: "" };
    const type = cell.getAttribute("t") || "n";
    const value = child(cell, "v")?.textContent ?? "";
    if (type === "s") {
      check(/^\d+$/.test(value) && Number(value) < strings.length, "工作簿引用了无效的共享字符串。");
      return { type, value: strings[Number(value)] };
    }
    if (type === "inlineStr") return { type, value: unescapeText(richText(child(cell, "is"))) };
    return { type, value: type === "str" ? unescapeText(value) : value };
  }

  function excelMoney(value) {
    const normalized = Review.decimal(value);
    if (!normalized) return null;
    if (Review.validMoney(normalized)) return normalized;

    // XlsxWriter serializes binary64 values with 16 significant digits.
    // Accept a fractional tail only when that format reproduces it from a valid cent value.
    const [integer, fraction = ""] = normalized.replace(/^-/, "").split(".");
    if (integer.length > 13 || fraction.length < 3) return null;
    const cents = BigInt(integer + fraction.slice(0, 2)) + (fraction[2] >= "5" ? 1n : 0n);
    const digits = cents.toString().padStart(3, "0");
    const sign = normalized.startsWith("-") ? "-" : "";
    const candidate = Review.decimal(`${sign}${digits.slice(0, -2)}.${digits.slice(-2)}`);
    return Review.validMoney(candidate) && Review.decimal(Number(candidate).toPrecision(16)) === normalized
      ? candidate : null;
  }

  function cellValue(cell, strings, label, money = false, allowUnconfirmedText = false) {
    check(!cell || !child(cell, "f"), `「${label}」应为直接填入的值。`);
    const { type, value } = readCell(cell, strings);
    if (!value) return "";
    if (money && (!allowUnconfirmedText || type === "n")) {
      const normalized = type === "n" ? excelMoney(value) : null;
      check(normalized !== null, `「${label}」应为有效的 Excel 数值金额。`);
      return normalized;
    }
    check(["s", "inlineStr", "str"].includes(type), `「${label}」应为 Excel 文本。`);
    return Review.textValue(value);
  }

  function rowCells(row) {
    const number = row.getAttribute("r");
    check(/^[1-9]\d*$/.test(number), "工作簿存在无效的行号。");
    const result = new Map();
    for (const cell of children(row, "c")) {
      const address = cell.getAttribute("r")?.match(/^([A-Z]{1,3})([1-9]\d*)$/);
      check(address && address[2] === number && !result.has(address[1]), "工作簿存在无效或重复的单元格地址。");
      result.set(address[1], cell);
    }
    return result;
  }

  const colNumber = col => [...col].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);

  function range(ref) {
    const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/.exec(ref);
    if (!match) return null;
    const [, a, b, c = a, d = b] = match;
    return [colNumber(a), Number(b), colNumber(c), Number(d)];
  }

  function validateReviewColumn(parts, sheet, rows) {
    const { doc, headers, rels, path, name } = sheet;
    const column = colNumber(headers.get(statusHeader));
    const last = rows.reduce((highest, row) => Math.max(highest, row), 2);
    const hidden = [...elements(doc, "col")].some(col => col.getAttribute("hidden") === "1"
      && column >= Number(col.getAttribute("min")) && column <= Number(col.getAttribute("max")));
    const tableParts = [...elements(doc, "tablePart")];
    const inTable = tableParts.some(node => {
      const table = xml(parts, partTarget(path, rels.get(node.getAttributeNS(R, "id")), "table")).documentElement;
      const limits = range(table.getAttribute("ref"));
      const filter = child(table, "autoFilter");
      return limits && filter?.getAttribute("ref") === table.getAttribute("ref")
        && limits[1] === 1 && limits[3] >= last && limits[0] <= column && column <= limits[2]
        && elements(table, "tableColumn")[column - limits[0]]?.getAttribute("name") === statusHeader;
    });
    check(!hidden && inTable, `「${name}」的人工审核情况必须位于可见表格及其筛选范围内。`);
    const legacy = [];
    const validations = [...elements(doc, "dataValidation")].flatMap((node, index) => {
      const literal = /^"([^"]*)"$/.exec(child(node, "formula1")?.textContent ?? "");
      const options = literal?.[1].split(",");
      const refs = (node.getAttribute("sqref") || "").trim().split(/\s+/).map(range);
      const matches = choices => options?.length === choices.length && choices.every(state => options.includes(state));
      const supported = node.getAttribute("type") === "list" && node.getAttribute("showDropDown") !== "1";
      // The legacy rule can be upgraded in place only if it applies exclusively to the review column.
      const old = supported && matches(legacyStates) && refs.every(ref => ref && ref[0] === column && ref[2] === column);
      if (old) legacy.push({ node, index });
      const valid = old || (supported && matches(states));
      return refs
        .filter(limits => limits && limits[0] <= column && column <= limits[2])
        .map(limits => ({ first: limits[1], last: limits[3], valid }));
    });
    // Include the template data row of an empty table in the validation check.
    const reviewRows = rows.length ? rows : [2];
    check(reviewRows.every(row => {
      const covering = validations.filter(rule => rule.first <= row && rule.last >= row);
      return covering.length > 0 && covering.every(rule => rule.valid);
    }), `「${name}」的人工审核情况缺少有效的下拉框（六项，或 V1.1 的五项）。`);
    return legacy;
  }

  function readDetail(book, info, kind) {
    const { parts, strings } = book;
    const sheet = { ...info, kind, doc: xml(parts, info.path), rels: relations(parts, info.path, false) };
    const { doc, rels, name } = sheet;
    const rows = children(child(doc.documentElement, "sheetData"), "row");
    const headers = new Map();
    check(rows[0]?.getAttribute("r") === "1", `「${name}」缺少表头。`);
    for (const [col, cell] of rowCells(rows[0])) {
      const { value } = readCell(cell, strings);
      if (!value) continue;
      check(!headers.has(value), `「${name}」的表头「${value}」重复。`);
      headers.set(value, col);
    }
    const activeFields = fields[kind].filter(field => !field.optional || headers.has(field.header) || headers.has(field.baseline));
    const required = ["记录编号", "源文件", statusHeader, ...activeFields.flatMap(field => [field.header, field.baseline])];
    const imageOrder = isImageOrder(kind);
    if (imageOrder) required.push("来源文件编号", "订单拆分状态");
    for (const header of required) check(headers.has(header), `「${name}」缺少「${header}」列。`);
    sheet.headers = headers;
    const storageCells = headers.has("录入批次")
      ? new Map([...elements(doc, "c")].map(cell => [cell.getAttribute("r"), cell])) : null;
    const cellsById = new Map();
    const hyperlinks = new Map();
    for (const link of elements(doc, "hyperlink")) {
      const address = link.getAttribute("ref");
      check(!hyperlinks.has(address), `「${name}」的 ${address} 有重复的证据链接。`);
      const rel = rels.get(link.getAttributeNS(R, "id"));
      const valid = rel?.getAttribute("Type") === `${R}/hyperlink`
        && rel.getAttribute("TargetMode") === "External" && !link.getAttribute("location");
      hyperlinks.set(address, valid ? rel.getAttribute("Target") : "");
    }
    const records = [];
    const reviewRows = [];
    for (const row of rows.slice(1)) {
      const index = Number(row.getAttribute("r"));
      const cells = rowCells(row);
      const get = header => cells.get(headers.get(header));
      const value = (header, money) => cellValue(get(header), strings, header, money);
      const id = value("记录编号");
      const linkAddress = headers.get("源文件") + index;
      if (!id) {
        const business = [...required, "备注", "重复标识", "平台名称", "替票状态"]
          .some(header => readCell(get(header), strings).value);
        check(!business && !hyperlinks.has(linkAddress), `「${name}」第 ${index} 行缺少记录编号。`);
        continue;
      }
      check(!cellsById.has(id), `「${name}」有重复记录编号 ${id}。`);
      const status = value(statusHeader);
      check(states.includes(status), `「${name}」的 ${id} 有无效的人工审核情况。`);
      const original = {}, values = {};
      for (const field of activeFields) {
        original[field.id] = value(field.baseline, field.money);
        values[field.id] = cellValue(get(field.header), strings, field.header, field.money,
          status === pending || status === rejected);
      }
      const source = imageOrder ? value("来源文件编号") : id;
      check(source, `「${name}」的 ${id} 缺少来源文件编号。`);
      const key = `${kind}:${id}`;
      const batch = value("录入批次") || null;
      const duplicateGroup = value("重复记录组") || null;
      const duplicateIssue = value("重复核验") || null;
      let included = null;
      if (headers.has("录入批次")) {
        check(Review.batchPattern.test(batch), `记录 ${id} 的录入批次无效。`);
        const position = Number(readCell(get("控件序号"), strings).value) + 1;
        check(Number.isInteger(position) && position > 1 && position <= rows.length,
          `记录 ${id} 的计入控件序号无效。`);
        const raw = readCell(storageCells.get(headers.get("是否计入控件值") + position), strings);
        check(raw.type === "b" && ["0", "1"].includes(raw.value), `记录 ${id} 的计入值无效。`);
        included = raw.value === "1";
        if (duplicateGroup) {
          const selection = book.groupSelections.get(duplicateGroup);
          check(selection, `记录 ${id} 缺少重复记录组的计入选择。`);
          if (selection.value !== Review.historicalInclusion) included = selection.value === id;
        }
      }
      const targets = [...activeFields, { id: "status", header: statusHeader }, { id: "id", header: "记录编号" }];
      const excel = {
        sheet: name, row: index,
        cells: Object.fromEntries(targets.map(field => [field.id, headers.get(field.header) + index])),
      };
      records.push({
        details: {
          key, id, kind, source, target: hyperlinks.get(linkAddress) || "",
          displayName: value("源文件"),
          split: imageOrder && value("订单拆分状态") === "待人工拆分",
          batch, duplicateGroup, duplicateIssue, included,
          excel,
        },
        original, values, status,
      });
      reviewRows.push(index);
      cellsById.set(id, { cells, row, index });
    }
    const legacyValidations = validateReviewColumn(parts, sheet, reviewRows);
    return { ...sheet, records, cellsById, storageCells, legacyValidations };
  }

  function readMeta(book, meta, all) {
    if (!meta) return new Map();
    const rows = children(child(xml(book.parts, meta.path).documentElement, "sheetData"), "row");
    const read = (row, columns) => {
      const cells = rowCells(row);
      return columns.map(col => cellValue(cells.get(col), book.strings, "审核元数据"));
    };
    check(meta.state === "hidden" || meta.state === "veryHidden", "审核元数据工作表必须隐藏。");
    check(rows.length >= 2 && rows[0].getAttribute("r") === "1" && rows[1].getAttribute("r") === "2"
      && read(rows[0], ["A", "B"]).join(":") === "版本:" + META_VERSION
      && read(rows[1], ["A", "B", "C"]).join(":") === META_HEADERS.join(":"), "审核元数据版本或表头不受支持。");
    const unknowns = new Map();
    for (const row of rows.slice(2)) {
      const [kind, id, flags] = read(row, ["A", "B", "C"]);
      const key = `${kind}:${id}`;
      const record = all.get(key);
      const unknown = flags.split(",");
      check(record && !unknowns.has(key) && new Set(unknown).size === unknown.length
        && unknown.every(flag => Object.hasOwn(record.values, flag) && !record.values[flag]),
      `审核元数据中 ${id || "无编号记录"} 的无法确定标记无效。`);
      unknowns.set(key, unknown);
    }
    return unknowns;
  }

  function open(bytes) {
    let parts;
    try {
      parts = fflate.unzipSync(new Uint8Array(bytes));
    } catch {
      throw new Error("无法读取 XLSX 文件。请选择完整且未加密的发票工作簿。");
    }
    const doc = xml(parts, BOOK);
    const rels = relations(parts, BOOK);
    const sheets = [...elements(doc, "sheet")].map(node => ({
      node, name: node.getAttribute("name"), state: node.getAttribute("state") || "visible",
      path: partTarget(BOOK, rels.get(node.getAttributeNS(R, "id")), "worksheet"),
    }));
    const visible = sheets.filter(sheet => sheet.state === "visible").map(sheet => sheet.name);
    const historical = visible.length === 6 && visible.at(-1) === "汇总来源";
    const expected = visible.length >= 5 ? [...names, sheetNames.nonstandard] : names;
    if (historical) expected.push("汇总来源");
    check(sheets.length >= 4 && new Set(sheets.map(sheet => sheet.path)).size === sheets.length
      && new Set(sheets.map(sheet => sheet.name)).size === sheets.length
      && visible.length === expected.length && visible.every((name, index) => name === expected[index]),
    "工作簿必须保留 Skill 生成的明细、总览及原有顺序。");
    for (const sheet of sheets) check(Object.hasOwn(parts, sheet.path), `工作簿缺少「${sheet.name}」。`);
    const stringsRel = [...rels.values()].find(rel => rel.getAttribute("Type") === `${R}/sharedStrings`);
    const stringsPath = stringsRel ? partTarget(BOOK, stringsRel, "sharedStrings") : null;
    const strings = stringsPath ? [...elements(xml(parts, stringsPath), "si")]
      .map(node => unescapeText(richText(node))) : [];
    const summary = sheets.find(sheet => sheet.name === names[0]);
    const summaryDoc = xml(parts, summary.path);
    const groupSelections = new Map();
    const summaryRows = children(child(summaryDoc.documentElement, "sheetData"), "row");
    const groupHeader = summaryRows.find(row => Number(row.getAttribute("r")) === groupHeaderRow);
    if (groupHeader && readCell(rowCells(groupHeader).get("A"), strings).value === "重复记录组") {
      for (const row of summaryRows.filter(row => Number(row.getAttribute("r")) > groupHeaderRow)) {
        const cells = rowCells(row);
        const id = cellValue(cells.get("A"), strings, "重复记录组");
        if (!id) continue;
        const cell = cells.get("B");
        const value = cellValue(cell, strings, "计入记录") || Review.noInclusion;
        check(/^DUP-\d{3,}$/.test(id) && !groupSelections.has(id), "工作簿包含无效或重复的记录组编号。");
        groupSelections.set(id, {cell, value});
      }
    }
    const book = { parts, doc, sheets, stringsPath, strings, summary, summaryDoc, groupSelections, historical };
    const details = Object.entries(sheetNames).filter(([, name]) => visible.includes(name))
      .map(([kind, name]) => readDetail(book, sheets.find(sheet => sheet.name === name), kind));
    const all = new Map(details.flatMap(detail => detail.records.map(record => [record.details.key, record])));
    const meta = sheets.find(sheet => sheet.name === META);
    const unknowns = readMeta(book, meta, all);
    const records = [...all.values()].map(({ details, original, values, status }) =>
      Review.recordInfo(details, original, values, unknowns.get(details.key) || [], status));
    const groups = Review.duplicateGroups(records);
    check(groups.size === groupSelections.size && [...groups].every(([id, members]) => {
      const choice = groupSelections.get(id)?.value;
      return members.length > 1 && (choice === Review.noInclusion || choice === Review.historicalInclusion
        || members.some(record => record.id === choice));
    }), "工作簿内的重复记录组或计入选择无效。");
    const imageLinks = new Map();
    for (const record of records.filter(item => isImageOrder(item.kind))) {
      const key = groupKey(record);
      const previous = imageLinks.get(key);
      check(previous === undefined || previous === record.target,
        `同一图片来源 ${record.source} 指向不同的证据文件。`);
      imageLinks.set(key, record.target);
    }
    return { ...book, details, meta, records };
  }

  function writeCell(cell, value, money) {
    cell.removeAttribute("t");
    for (const name of ["v", "is"]) child(cell, name)?.remove();
    if (!value) return;
    const node = cell.ownerDocument.createElementNS(M, money ? "v" : "is");
    cell.insertBefore(node, child(cell, "extLst") || null);
    if (money) {
      node.textContent = value;
    } else {
      cell.setAttribute("t", "inlineStr");
      const text = cell.ownerDocument.createElementNS(M, "t");
      text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      text.textContent = escapeText(value);
      node.append(text);
    }
  }

  function writeMeta(book, parts, records, edits) {
    const worksheet = document.implementation.createDocument(M, "worksheet");
    const data = worksheet.createElementNS(M, "sheetData");
    worksheet.documentElement.append(data);
    const rows = [["版本", META_VERSION], META_HEADERS];
    for (const record of records) {
      const { unknown } = record.draft;
      if (unknown.length) rows.push([record.kind, record.id, unknown.join(",")]);
    }
    rows.forEach((values, index) => {
      const row = worksheet.createElementNS(M, "row");
      row.setAttribute("r", index + 1);
      data.append(row);
      values.forEach((value, col) => {
        const cell = worksheet.createElementNS(M, "c");
        cell.setAttribute("r", "ABC"[col] + (index + 1));
        row.append(cell);
        writeCell(cell, value, false);
      });
    });
    let path = book.meta?.path;
    if (!path) {
      path = "xl/worksheets/html-review.xml";
      for (let index = 2; Object.hasOwn(parts, path); index++) path = `xl/worksheets/html-review-${index}.xml`;
      const relsPath = relPath(BOOK);
      const rels = xml(parts, relsPath);
      const used = new Set([...elements(rels, "Relationship", P)].map(node => node.getAttribute("Id")));
      let id = "rIdHtmlReview";
      for (let index = 2; used.has(id); index++) id = `rIdHtmlReview${index}`;
      const relationship = rels.createElementNS(P, "Relationship");
      relationship.setAttribute("Id", id);
      relationship.setAttribute("Type", R + "/worksheet");
      relationship.setAttribute("Target", path.slice(3));
      rels.documentElement.append(relationship);
      edits.set(relsPath, serialize(rels));
      const wb = book.doc;
      const sheet = wb.createElementNS(M, "sheet");
      sheet.setAttribute("name", META);
      sheet.setAttribute("sheetId", Math.max(...book.sheets.map(item => Number(item.node.getAttribute("sheetId")))) + 1);
      sheet.setAttribute("state", "hidden");
      sheet.setAttributeNS(R, "r:id", id);
      elements(wb, "sheets")[0].append(sheet);
      edits.set(BOOK, serialize(wb));
      const content = xml(parts, CONTENT);
      const override = content.createElementNS(C, "Override");
      override.setAttribute("PartName", "/" + path);
      override.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
      content.documentElement.append(override);
      edits.set(CONTENT, serialize(content));
    }
    edits.set(path, serialize(worksheet));
    return path;
  }

  async function exportCopy(bytes, records) {
    // Resolve worksheet paths, headers and row IDs anew from the original workbook bytes.
    const book = open(bytes);
    const updates = new Map(records.map(record => [record.key, record]));
    check(updates.size === records.length && book.records.length === updates.size
      && book.records.every(record => updates.has(record.key)), "审核记录与原工作簿不匹配。");
    check(records.length && records.every(record => states.includes(record.draft.status) && record.draft.status !== pending),
      "全部记录均需完成审核后才可导出。");
    const edits = new Map();
    const changed = new Map();
    let sharedRemoved = 0;
    for (const [id, members] of Review.duplicateGroups(book.records)) {
      const selected = Review.inclusionChoice(members.map(record => updates.get(record.key)));
      const group = book.groupSelections.get(id);
      if (group.value === selected) {
        check(members.every(record => record.included === updates.get(record.key).included),
          "保留历史计入时不能改变组内选择。");
        continue;
      }
      check(selected !== Review.historicalInclusion, "重复记录组最多只能计入一条记录。");
      check(group.cell, `缺少 ${id} 的工作簿计入选择单元格。`);
      if (group.cell.getAttribute("t") === "s") sharedRemoved++;
      writeCell(group.cell, selected, false);
      edits.set(book.summary.path, serialize(book.summaryDoc));
    }
    for (const sheet of book.details) {
      const { kind } = sheet;
      const cellsChanged = [];
      for (const base of sheet.records) {
        const record = updates.get(base.details.key);
        const original = base.details.excel;
        const mapped = record.excel;
        check(mapped?.sheet === original.sheet && mapped.row === original.row
          && Object.entries(original.cells).every(([field, address]) => mapped.cells?.[field] === address)
          && recordFields(base.details).every(field => record.original[field.id] === base.original[field.id]),
        `记录 ${record.id} 的来源或 Excel 定位与原工作簿不匹配。`);
        const status = record.draft.status;
        if (status !== rejected && status !== Review.confirm(record).status) {
          throw new Error(`记录 ${record.id} 的人工审核情况需要重新确认。`);
        }
        const { row, cells, index: rowNumber } = sheet.cellsById.get(base.details.id);
        if (base.details.duplicateGroup && typeof record.included === "boolean") {
          const effective = sheet.headers.has("计入统计值");
          const boolean = record.included ? "1" : "0";
          const inclusion = cells.get(sheet.headers.get("是否计入"));
          const nativeGroup = book.historical && effective && inclusion?.getAttribute("t") === "b";
          const outputs = [effective && !nativeGroup ? [inclusion, "str", record.included ? "☑" : "☐"]
            : [inclusion, "b", boolean]];
          if (effective) outputs.push([cells.get(sheet.headers.get("计入统计值")), "b", boolean]);
          if (nativeGroup) {
            const position = Number(readCell(cells.get(sheet.headers.get("控件序号")), book.strings).value) + 1;
            const storage = sheet.storageCells.get(sheet.headers.get("是否计入控件值") + position);
            outputs.push([storage, "b", boolean]);
          }
          for (const [cell, type, value] of outputs) {
            const cache = child(cell, "v");
            check(child(cell, "f") && cache && cell.getAttribute("t") === type, "重复记录缺少计入公式。");
            if (cache.textContent !== value) {
              cellsChanged.push([cell.cloneNode(true), true]);
              cache.textContent = value;
            }
          }
        }
        const resultFields = [...recordFields(base.details), { id: "status", header: statusHeader }];
        for (const { id, header, money } of resultFields) {
          const value = id === "status" ? record.draft.status : record.draft.values[id];
          const column = sheet.headers.get(header);
          let cell = cells.get(column);
          const numeric = money && (status !== rejected || Review.validMoney(value));
          const needsNumericCell = status !== rejected && numeric && value
            && cell?.hasAttribute("t") && cell.getAttribute("t") !== "n";
          if (value === (id === "status" ? base.status : base.values[id]) && !needsNumericCell) continue;
          if (!cell) {
            cell = sheet.doc.createElementNS(M, "c");
            cell.setAttribute("r", column + rowNumber);
            const following = [...cells].find(([col]) => colNumber(col) > colNumber(column));
            row.insertBefore(cell, following?.[1] || child(row, "extLst") || null);
          }
          if (cell.getAttribute("t") === "s") sharedRemoved++;
          cellsChanged.push([cell.cloneNode(true)]);
          writeCell(cell, value, numeric);
        }
      }
      const upgradedRules = [];
      for (const { node: rule, index } of sheet.legacyValidations) {
        upgradedRules.push([index, rule.cloneNode(true)]);
        child(rule, "formula1").textContent = `"${states.join(",")}"`;
        if (rule.getAttribute("error") === "请使用下拉列表中的五个选项。") {
          rule.setAttribute("error", "请使用下拉列表中的六个选项。");
        }
      }
      if (cellsChanged.length || upgradedRules.length) {
        edits.set(sheet.path, serialize(sheet.doc));
        changed.set(sheet.path, { cellsChanged, upgradedRules });
      }
    }
    if (sharedRemoved && book.stringsPath) {
      const strings = xml(book.parts, book.stringsPath);
      const root = strings.documentElement;
      if (root.hasAttribute("count")) {
        const count = Number(root.getAttribute("count"));
        // Some editors omit the optional occurrence count. Keep the dictionary and all indices intact.
        if (Number.isSafeInteger(count) && count >= sharedRemoved) root.setAttribute("count", count - sharedRemoved);
        else root.removeAttribute("count");
        edits.set(book.stringsPath, serialize(strings));
      }
    }
    const metaPath = writeMeta(book, book.parts, records, edits);
    const output = { ...book.parts };
    for (const [path, source] of edits) output[path] = fflate.strToU8(source);
    const zip = new JSZip();
    for (const [path, content] of Object.entries(output)) zip.file(path, content, { createFolders: false });
    const result = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    const reopened = open(result);
    const same = (a, b) => a.length === b.length && a.every((value, index) => value === b[index]);
    check(Object.keys(output).length === Object.keys(reopened.parts).length
      && Object.entries(output).every(([path, content]) => reopened.parts[path] && same(content, reopened.parts[path])),
    "导出后的 XLSX 部件未通过完整性检查。");
    check(reopened.meta?.path === metaPath
      && reopened.sheets.filter(sheet => sheet.name !== META).map(sheet => sheet.name).join("\0")
        === book.sheets.filter(sheet => sheet.name !== META).map(sheet => sheet.name).join("\0")
      && reopened.records.length === records.length, "导出后的工作簿结构未通过完整性检查。");
    for (const sheet of reopened.details) {
      check(!sheet.legacyValidations.length, `「${sheet.name}」的审核下拉框未升级为六项。`);
      const changes = changed.get(sheet.path);
      if (!changes) continue;
      const { cellsChanged, upgradedRules } = changes;
      const originalXml = xml(book.parts, sheet.path);
      const existingCells = new Set([...elements(originalXml, "c")].map(cell => cell.getAttribute("r")));
      const exportedCells = new Map([...elements(sheet.doc, "c")].map(cell => [cell.getAttribute("r"), cell]));
      for (const [before, cachedFormula] of cellsChanged) {
        const cell = exportedCells.get(before.getAttribute("r"));
        check(cell && cell.getAttribute("s") === before.getAttribute("s")
          && (cachedFormula ? child(cell, "f")?.textContent === child(before, "f")?.textContent : !child(cell, "f")),
        "导出的识别字段样式或类型已变化。");
        if (existingCells.has(cell.getAttribute("r"))) cell.replaceWith(before);
        else cell.remove();
      }
      const rules = elements(sheet.doc, "dataValidation");
      for (const [index, before] of upgradedRules) {
        const rule = rules[index];
        check(rule?.getAttribute("sqref") === before.getAttribute("sqref")
          && child(rule, "formula1")?.textContent === `"${states.join(",")}"`, "升级后的审核下拉框范围已变化。");
        rule.replaceWith(before);
      }
      check(serialize(sheet.doc) === serialize(originalXml),
        `「${sheet.name}」的非审核单元格、公式或关键结构已变化。`);
    }
    const originals = new Map(book.records.map(record => [record.key, record]));
    for (const record of reopened.records) {
      const expected = updates.get(record.key);
      const original = originals.get(record.key);
      check(expected && original && record.target === original.target && record.source === original.source
        && record.batch === original.batch && record.duplicateGroup === original.duplicateGroup
        && record.duplicateIssue === original.duplicateIssue && record.included === expected.included
        && record.draft.status === expected.draft.status
        && same([...record.draft.unknown].sort(), [...expected.draft.unknown].sort())
        && recordFields(original).every(field => record.original[field.id] === original.original[field.id]
          && record.draft.values[field.id] === expected.draft.values[field.id]),
      `导出后的记录 ${record.id} 未通过完整性检查。`);
    }
    return result;
  }

  return { open, exportCopy };
})();
