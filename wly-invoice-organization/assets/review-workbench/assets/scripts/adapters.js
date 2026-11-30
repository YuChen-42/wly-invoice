"use strict";

async function ExcelImportAdapter(file, context) {
  const bytes = await file.arrayBuffer();
  let records, historical;
  try {
    ({ records, historical } = ReviewWorkbook.open(bytes));
  } catch (error) {
    throw new Error(`${error.message} 请使用新版 Skill 重新生成，或选择有效的审核完成版。`, { cause: error });
  }
  return {
    bytes, records, context,
    fingerprint: await ReviewStorage.fingerprint(bytes),
    readEvidence: (record, folder) => ReviewFiles.evidence(record, context.directory, folder, historical),
  };
}

async function PreloadedDataAdapter(payload, workbook) {
  const check = condition => {
    if (!condition) throw new Error("预载审核数据不完整或版本不兼容。");
  };
  check(payload?.schema === 1 && [ReviewFiles.defaultName, "完成表.xlsx"].includes(payload.workbookName)
    && Array.isArray(payload.records) && payload.sources && /^[a-f0-9]{64}$/.test(payload.datasetId));
  const previousDatasets = payload.previousDatasets ?? [];
  check(Array.isArray(previousDatasets) && previousDatasets.every(id => /^[a-f0-9]{64}$/.test(id)));
  const bytes = (Uint8Array.fromBase64?.(workbook) ??
    Uint8Array.from(atob(workbook), character => character.charCodeAt(0))).buffer;
  const fingerprint = await ReviewStorage.fingerprint(bytes);
  if (fingerprint !== payload.datasetId) throw new Error("内嵌 XLSX 与本次预载数据集不匹配。");

  function localResource(path) {
    check(typeof path === "string" && /^(evidence|preview|证据文件|审核页面\/preview)\//.test(path));
    const segments = ReviewFiles.safeSegments(path);
    check(segments.every(segment => !segment.includes("\\")));
    return new URL("../" + segments.map(encodeURIComponent).join("/"), location.href).href;
  }

  const assets = new Map();
  for (const [id, source] of Object.entries(payload.sources)) {
    if (source.path) localResource(source.path);
    check(typeof source.name === "string"
      && (typeof source.error === "string" || (Array.isArray(source.pages) && source.pages.length)));
    assets.set(id, { ...source, pageUrls: source.pages?.map(localResource) });
  }
  const keys = new Set();
  const records = payload.records.map(item => {
    const { key, id, kind, source, sourceId, target, split, excel, status, unknown,
      batch = null, duplicateGroup = null, duplicateIssue = null, included = null } = item;
    const sourceFile = assets.get(sourceId);
    const fields = Object.hasOwn(Review.fields, kind) ? Review.recordFields({ kind, excel }) : null;
    check(fields && typeof id === "string" && id && key === `${kind}:${id}` && !keys.has(key)
      && typeof source === "string" && source && sourceFile && typeof target === "string"
      && Review.states.includes(status) && Array.isArray(unknown) && new Set(unknown).size === unknown.length
      && excel?.sheet === Review.sheetNames[kind]
      && Number.isInteger(excel.row) && excel.row >= 2 && excel.row <= 1048576
      && ["id", "status", ...fields.map(field => field.id)]
        .every(field => new RegExp(`^[A-Z]{1,3}${excel.row}$`).test(excel.cells?.[field] || "")));
    const normalize = values => Object.fromEntries(fields.map(({ id, money }) => {
      const value = values?.[id];
      check(value === null || typeof value === "string" || (money && Number.isFinite(value)));
      return [id, typeof value === "number" ? Review.decimal(String(value)) : Review.textValue(value ?? "")];
    }));
    const original = normalize(item.original);
    const values = normalize(item.values);
    check(unknown.every(flag => fields.some(field => field.id === flag) && !values[flag]));
    check(batch === null ? duplicateGroup === null && duplicateIssue === null && included === null
      : typeof batch === "string" && Review.batchPattern.test(batch) && typeof included === "boolean"
        && (duplicateGroup === null || /^DUP-\d{3,}$/.test(duplicateGroup))
        && (duplicateIssue === null || typeof duplicateIssue === "string"));
    keys.add(key);
    return Review.recordInfo({ key, id, kind, source, sourceId, target, split, excel,
      batch, duplicateGroup, duplicateIssue, included,
      displayName: sourceFile.name }, original, values, unknown, status);
  });
  check([...Review.duplicateGroups(records).values()].every(members => members.length > 1));
  return {
    bytes, records, fingerprint, previousDatasets,
    context: { name: payload.workbookName },
    readEvidence: async (record, folder) => {
      const asset = assets.get(record.sourceId);
      const file = (!asset.pages || asset.pages[0] === asset.path) && folder?.paths.get(asset.path);
      if (file) return file;
      if (asset.error) throw new Error(asset.error);
      return { pages: asset.pageUrls };
    },
  };
}
