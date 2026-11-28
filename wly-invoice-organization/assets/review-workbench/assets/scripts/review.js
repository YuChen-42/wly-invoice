"use strict";

globalThis.Review = (() => {
  const pending = "未审核";
  const rejected = "审核不通过";
  const passed = Object.freeze(["核对无误", "修改后确认", "核对完成（存在无法确定项）", "修改后确认（存在无法确定项）"]);
  const legacyStates = Object.freeze([pending, ...passed]);
  const states = Object.freeze([...legacyStates, rejected]);
  const category = status => status === pending ? "pending" : status === rejected ? "rejected" : "passed";
  const statusHeader = "人工审核情况";
  const imageFields = [
    { id: "merchant", header: "店铺名称", baseline: "初始店铺" },
    { id: "products", header: "商品名称", baseline: "初始商品", multiline: true },
    { id: "paid", header: "实际支付金额", baseline: "初始金额", money: true },
  ];
  const fields = {
    screenshot: imageFields,
    invoice: [
      { id: "number", header: "发票号码", baseline: "初始号码" },
      { id: "items", header: "项目名称", baseline: "初始项目", multiline: true },
      { id: "total", header: "价税合计（小写）", baseline: "初始合计", money: true },
      { id: "buyer", header: "购买方名称", baseline: "初始购买方名称", optional: true },
    ],
    nonstandard: imageFields,
  };
  const sheetNames = { screenshot: "截图订单明细", invoice: "标准发票明细", nonstandard: "非标准图片明细" };
  const isImageOrder = kind => fields[kind] === imageFields;
  const recordFields = ({ kind, excel }) => fields[kind].filter(field => !field.optional || excel?.cells?.[field.id]);
  const groupKey = record => isImageOrder(record.kind) ? `${record.kind}:${record.source}` : record.key;
  const noInclusion = "全部不计入";
  const historicalInclusion = "保留历史计入";
  const batchPattern = /^(?:第[1-9]\d*批|历史批次未知)$/;

  function duplicateGroups(records) {
    const groups = new Map();
    for (const record of records) {
      if (!record.duplicateGroup) continue;
      if (!groups.has(record.duplicateGroup)) groups.set(record.duplicateGroup, []);
      groups.get(record.duplicateGroup).push(record);
    }
    return groups;
  }

  function inclusionChoice(records) {
    const chosen = records.filter(record => record.included);
    return chosen.length > 1 ? historicalInclusion : chosen[0]?.id || noInclusion;
  }

  // Spreadsheet numbers can use exponent notation. Expand them without using a floating-point value.
  function decimal(value) {
    if (!value.trim()) return "";
    const match = /^([+-]?)(?:(\d+)(?:\.(\d*))?|\.(\d+))(?:[Ee]([+-]?\d{1,3}))?$/.exec(value.trim());
    if (!match) return null;
    const [, sign, integer = "", fraction = "", leadingFraction = "", exponent = "0"] = match;
    const digits = integer + (leadingFraction || fraction);
    const point = integer.length + Number(exponent);
    const whole = (point <= 0 ? "" : digits.slice(0, point).padEnd(point, "0")).replace(/^0+/, "");
    const tail = (point < 0 ? "0".repeat(-point) + digits : digits.slice(point)).replace(/0+$/, "");
    if (!whole && !tail) return "0";
    return (sign === "-" ? "-" : "") + (whole || "0") + (tail ? "." + tail : "");
  }

  function validMoney(value) {
    const normalized = decimal(value);
    if (normalized === null || normalized === "") return false;
    // Use the same cent-precision range as the Skill's Excel generation.
    return /^-?\d{1,13}(\.\d{1,2})?$/.test(normalized);
  }

  function textValue(value) {
    return value.trim() ? value.replace(/\r\n?/g, "\n") : "";
  }

  function snapshot(values, unknown = [], status = pending) {
    return Object.freeze({
      values: Object.freeze({ ...values }),
      unknown: Object.freeze([...unknown]),
      status,
    });
  }

  function recordInfo(details, original, values, unknown, status) {
    const draft = snapshot(values, unknown, status);
    return {
      ...details,
      original: Object.freeze({ ...original }),
      lastConfirmed: status === pending ? null : snapshot(values, unknown, status),
      draft,
    };
  }

  function update(record, field, value, unknown = false) {
    const normalized = field.money ? value.trim() : textValue(value);
    const marked = record.draft.unknown.includes(field.id);
    if (record.draft.values[field.id] === normalized && marked === unknown) return record.draft;
    const flags = new Set(record.draft.unknown);
    if (unknown) flags.add(field.id);
    else flags.delete(field.id);
    return snapshot({ ...record.draft.values, [field.id]: normalized }, flags);
  }

  function changed(record, field, values = record.draft.values) {
    const value = values[field.id];
    const original = record.original[field.id];
    if (!field.money) return textValue(value) !== textValue(original);
    const normalized = decimal(value);
    return normalized === null || normalized !== decimal(original);
  }

  function confirm(record) {
    const { values, unknown } = record.draft;
    const checked = {};
    let edited = false;
    for (const field of recordFields(record)) {
      const value = values[field.id];
      if (unknown.includes(field.id)) {
        checked[field.id] = "";
        continue;
      }
      if (!value && !field.optional) throw new Error(`请填写「${field.header}」，或标记为源文件无法确定。`);
      if (value.length > 32767) throw new Error(`「${field.header}」超过 Excel 的单元格字符上限。`);
      if (field.money && !validMoney(value)) {
        throw new Error(`「${field.header}」需为最多 13 位整数和两位小数的金额。`);
      }
      checked[field.id] = field.money ? decimal(value) : value;
      edited ||= changed(record, field);
    }
    const status = passed[(unknown.length ? 2 : 0) + Number(edited)];
    return snapshot(checked, unknown, status);
  }

  function reject(record) {
    const { values, unknown } = record.draft;
    const checked = { ...values };
    for (const field of recordFields(record)) {
      const value = values[field.id];
      if (value.length > 32767) throw new Error(`「${field.header}」超过 Excel 的单元格字符上限。`);
      if (field.money && validMoney(value)) checked[field.id] = decimal(value);
    }
    return snapshot(checked, unknown, rejected);
  }

  function reset(record, toOriginal) {
    const saved = record.lastConfirmed;
    return !toOriginal && saved
      ? snapshot(saved.values, saved.unknown, saved.status)
      : snapshot(record.original);
  }

  function next(records, current) {
    const index = records.findIndex(record => record.key === current);
    for (let offset = 1; offset < records.length; offset++) {
      const record = records[(index + offset) % records.length];
      if (record.draft.status === pending) return record.key;
    }
    return null;
  }

  return {
    states, legacyStates, pending, rejected, passed, category, statusHeader, fields, recordFields, sheetNames, isImageOrder, groupKey,
    decimal, validMoney, textValue,
    snapshot, recordInfo, update, changed, confirm, reject, reset, next,
    noInclusion, historicalInclusion, batchPattern, duplicateGroups, inclusionChoice,
  };
})();
