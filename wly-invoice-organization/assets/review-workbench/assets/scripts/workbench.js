"use strict";

(() => {
  const $ = id => document.getElementById(id);
  const { passed, pending, fields, category } = Review;
  const { defaultName } = ReviewFiles;
  const directorySupported = typeof window.showDirectoryPicker === "function";
  const hint = bundledWorkbookPath() || new URLSearchParams(location.hash.slice(1)).get("workbook");
  const opened = new Set();
  const pendingWrites = new Set();
  const failedDrafts = new Set();
  const preview = ReviewPreview.create({
    area: $("preview-canvas"), stage: $("preview-stage"), media: $("preview-media"), message: $("preview-message"),
    filename: $("preview-name"), pages: $("pages"), pageNumber: $("page-number"),
    previous: $("previous-page"), next: $("next-page"),
    zoomOut: $("zoom-out"), zoomIn: $("zoom-in"), zoomFit: $("zoom-fit"), zoomActual: $("zoom-actual"),
  });
  const recordTypes = { screenshot: "截图订单", invoice: "标准发票", nonstandard: "非标准图片" };
  let storage, data, knownDirectory, savedDirectory, fallback;
  let pickerId = "wly-invoice-results";
  let selected = null;
  let filter = "all";
  let busy = true;
  let reviewComplete = false;

  function bundledWorkbookPath() {
    const folder = new URL(".", location.href);
    if (folder.protocol !== "file:" || !decodeURIComponent(folder.pathname).endsWith("/审核工作台/")) return null;
    const workbook = new URL(`../${defaultName}`, folder);
    const path = decodeURIComponent(workbook.pathname);
    return workbook.hostname ? `//${workbook.hostname}${path}` : path.replace(/^\/(?=[a-z]:\/)/i, "");
  }

  function resultDirectory(path) {
    const end = Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\"));
    if (end < 0) return "";
    const directory = path.slice(0, end) || "/";
    return /^(?:[a-z]:|[/\\]{2})/i.test(directory) ? directory.replaceAll("/", "\\") : directory;
  }

  function element(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function notice(id, text, error = false) {
    $(id).textContent = text;
    $(id).dataset.error = error;
  }

  function welcomeError(error) {
    if (data) {
      notice("action-message", error.message, true);
    } else {
      $("welcome-error").hidden = false;
      $("welcome-error").textContent = error.message;
    }
  }

  function choose(dialog) {
    return new Promise(resolve => {
      dialog.returnValue = "cancel";
      dialog.addEventListener("close", () => resolve(dialog.returnValue), { once: true });
      dialog.showModal();
    });
  }

  function setBusy(value) {
    busy = value;
    for (const id of ["choose-directory", "choose-workbook", "choose-evidence", "welcome-open",
      "reset", "skip", "reject", "confirm", "backup-progress", "restore-progress"]) $(id).disabled = value;
    $("export").disabled = value || !reviewComplete;
    $("fields").inert = value;
    $("records").inert = value;
  }

  function sourceNumber(value) {
    const match = /^(?:IMG|INV|SRC)-(\d+)$/.exec(value);
    return match ? Number(match[1]) : null;
  }

  function groupRecords(records) {
    const groups = new Map();
    for (const record of records) {
      const key = Review.groupKey(record);
      if (!groups.has(key)) {
        groups.set(key, {
          key, records: [], source: sourceNumber(record.source),
          name: record.displayName && record.displayName !== "证据不可用" ? record.displayName : record.source,
          pdf: /\.pdf$/i.test(record.displayName),
        });
      }
      const group = groups.get(key);
      group.records.push(record);
      record.group = group;
    }
    const ordered = [...groups.values()];
    if (ordered.every(group => group.source !== null) && new Set(ordered.map(group => group.source)).size === ordered.length) {
      ordered.sort((a, b) => a.source - b.source);
    }
    return ordered;
  }

  function badge(node, status) {
    node.textContent = status;
    node.dataset.category = category(status);
  }

  function renderList() {
    const list = $("records");
    const focused = list.contains(document.activeElement) ? document.activeElement.dataset.focus : null;
    const scroll = list.scrollTop;
    const query = $("search").value.trim().toLocaleLowerCase();
    const fragment = document.createDocumentFragment();
    for (const group of data.groups) {
      const matches = group.records.filter(record => {
        if (filter !== "all" && filter !== category(record.draft.status)) return false;
        const { merchant, products, number, items, buyer } = record.draft.values;
        return !query || [group.name, record.id, record.duplicateGroup, merchant, products, number, items, buyer]
          .some(text => text?.toLocaleLowerCase().includes(query));
      });
      if (!matches.length) continue;
      const expanded = Boolean(query) || opened.has(group.key);
      const wrapper = element("div", "file-group");
      const toggle = element("button", "group-toggle");
      toggle.type = "button";
      toggle.dataset.focus = "group:" + group.key;
      toggle.setAttribute("aria-expanded", String(expanded));
      toggle.title = group.name;
      const arrow = element("span", "", expanded ? "▾" : "▸");
      const icon = element("span", "", group.pdf ? "▤" : "▧");
      icon.title = group.pdf ? "PDF" : "图片";
      icon.setAttribute("aria-label", icon.title);
      const count = group.records.length;
      const reviewed = group.records.filter(record => record.draft.status !== pending).length;
      const summary = element("span", "group-count", `${reviewed}/${count}`);
      summary.setAttribute("aria-label", `已审核 ${reviewed} 条，共 ${count} 条`);
      toggle.append(arrow, icon, element("span", "filename", group.name),
        element("span", "group-count", `${count} 条`), summary);
      toggle.addEventListener("click", () => {
        if (query) {
          // Search expands matches by default. Let the user collapse a matching group for this search.
          const collapsed = group.searchCollapsed === query;
          group.searchCollapsed = collapsed ? null : query;
        } else if (opened.has(group.key)) opened.delete(group.key);
        else opened.add(group.key);
        renderList();
      });
      const visible = query ? group.searchCollapsed !== query : expanded;
      toggle.setAttribute("aria-expanded", String(visible));
      arrow.textContent = visible ? "▾" : "▸";
      wrapper.append(toggle);
      if (visible) {
        const items = element("div", "group-items");
        for (const record of matches) {
          const button = element("button", "record");
          button.type = "button";
          button.dataset.key = record.key;
          button.dataset.focus = record.key;
          button.setAttribute("aria-current", String(record.key === selected));
          const [first, second, amount] = fields[record.kind].map(field => record.draft.values[field.id]);
          const line = element("span", "record-line");
          const title = element("span", "record-title filename", first || "未识别");
          title.title = first || "";
          const price = element("span", "record-amount filename", amount || "未识别");
          price.title = amount || "";
          line.append(title, price);
          const detail = element("span", "record-detail filename", second || "未识别");
          detail.title = second || "";
          const status = element("span", "badge");
          badge(status, record.draft.status);
          button.append(line, detail, status);
          button.addEventListener("click", () => select(record.key));
          items.append(button);
        }
        wrapper.append(items);
      }
      fragment.append(wrapper);
    }
    if (!fragment.childNodes.length) fragment.append(element("p", "empty-list", "没有匹配的记录"));
    list.replaceChildren(fragment);
    list.scrollTop = scroll;
    if (focused) [...list.querySelectorAll("[data-focus]")]
      .find(button => button.dataset.focus === focused)?.focus({ preventScroll: true });
  }

  function renderProgress() {
    const { order } = data;
    const totals = { pending: 0, passed: 0, rejected: 0 };
    for (const record of order) totals[category(record.draft.status)]++;
    $("progress").textContent =
      `共 ${order.length} · 已通过 ${totals.passed} · 未通过 ${totals.rejected} · 待审核 ${totals.pending}`;
    reviewComplete = order.length > 0 && totals.pending === 0;
    $("completion").hidden = !reviewComplete;
    $("export").disabled = busy || !reviewComplete;
    $("export").title = totals.pending ? `还有 ${totals.pending} 条待审核`
      : order.length ? "导出全部记录及审核结论" : "没有可审核的记录";
    $("completion").textContent = "审核已完成。可从顶部工具栏导出 Excel。";
  }

  function track(promise, key) {
    pendingWrites.add(promise);
    notice("save-status", "正在保存草稿…");
    void promise.then(() => {
      if (key) failedDrafts.delete(key);
    }, error => {
      if (key) failedDrafts.add(key);
      notice("action-message", `本地保存失败：${error.message || error}`, true);
    }).finally(() => {
      pendingWrites.delete(promise);
      if (!pendingWrites.size) {
        notice("save-status", failedDrafts.size ? "有草稿保存失败" : "草稿已保存", Boolean(failedDrafts.size));
      }
    });
  }

  function fieldPresentation(record, field, input, flag, marker) {
    input.dataset.edited = Review.changed(record, field);
    marker.hidden = input.dataset.edited !== "true";
    flag.checked = record.draft.unknown.includes(field.id);
  }

  function saveEdit(record, field, value, unknown, input, flag, marker) {
    const draft = Review.update(record, field, value, unknown);
    if (draft !== record.draft) {
      record.draft = draft;
      notice("action-message", "");
      track(storage.saveDraft(data.fingerprint, record.key, draft), record.key);
      badge($("record-state"), draft.status);
      renderList();
      renderProgress();
    }
    fieldPresentation(record, field, input, flag, marker);
  }

  function renderFields(record) {
    const form = $("fields");
    form.replaceChildren();
    $("record-id").textContent = record?.id || "";
    $("record-type").textContent = record ? recordTypes[record.kind] : "";
    $("record-state").hidden = !record;
    $("split-warning").hidden = !record?.split;
    $("reset").hidden = $("skip").hidden = !record;
    $("reject").hidden = $("confirm").hidden = !record;
    if (!record) return;
    badge($("record-state"), record.draft.status);
    if (record.batch) form.append(element("p", "original", `录入批次 ${record.batch}`));
    if (record.duplicateIssue) form.append(element("p", "original", record.duplicateIssue));
    if (record.duplicateGroup) {
      const group = record.duplicateGroup;
      const members = data.duplicateGroups.get(group);
      const base = Review.inclusionChoice(members);
      const choice = data.inclusion.get(group)?.id || base;
      const label = element("label", "field-label", `${group} 计入记录 `);
      const menu = element("select");
      menu.id = "duplicate-inclusion";
      const options = [Review.noInclusion, ...members.map(member => member.id)];
      if (base === Review.historicalInclusion) options.unshift(base);
      for (const id of options) {
        const option = element("option", "", id);
        option.value = id;
        if (id === Review.historicalInclusion && choice !== id) option.disabled = true;
        menu.append(option);
      }
      menu.value = choice;
      menu.addEventListener("change", () => void doLoad(async () => {
        const next = new Map(data.inclusion);
        if (menu.value === base) next.delete(group);
        else next.set(group, { group, id: menu.value,
          base: members.filter(member => member.included).map(member => member.id).sort().join(",") });
        try {
          await storage.setPreference(`inclusion:${data.fingerprint}`, [...next.values()]);
          data.inclusion = next;
          notice("save-status", "计入选择已保存");
        } finally {
          renderFields(record);
        }
      }));
      label.append(menu);
      form.append(label);
    }
    for (const field of Review.recordFields(record)) {
      const row = element("div", "field");
      const label = element("label", "field-label", field.header);
      const input = element(field.multiline ? "textarea" : "input");
      input.id = "field-" + field.id;
      label.htmlFor = input.id;
      input.value = record.draft.values[field.id];
      input.placeholder = "未识别";
      input.maxLength = field.money ? 50 : 32767;
      if (field.money) input.inputMode = "decimal";
      const unknown = element("label", "unknown");
      const flag = element("input");
      flag.type = "checkbox";
      flag.setAttribute("aria-label", `${field.header}：源文件无法确定`);
      unknown.append(flag, "源文件无法确定");
      const original = element("div", "original");
      const originalText = `AI 原始值：${record.original[field.id] || "未识别"}`;
      original.title = originalText;
      original.append(originalText);
      const marker = element("span", "modified", "已修改");
      original.append(marker);
      fieldPresentation(record, field, input, flag, marker);
      input.addEventListener("input", () => {
        saveEdit(record, field, input.value, flag.checked && !input.value.trim(), input, flag, marker);
      });
      input.addEventListener("blur", () => { input.value = record.draft.values[field.id]; });
      flag.addEventListener("change", () => {
        if (flag.checked && input.value && !window.confirm(`清空「${field.header}」的当前值并标记为源文件无法确定？`)) {
          flag.checked = false;
          return;
        }
        if (flag.checked) input.value = "";
        saveEdit(record, field, input.value, flag.checked, input, flag, marker);
      });
      row.append(label, unknown, input, original);
      form.append(row);
    }
  }

  function showRecord(forcePreview = false) {
    const record = data.byKey.get(selected);
    renderList();
    renderFields(record);
    renderProgress();
    void preview.load(record?.group.key || "", record?.group.name || "",
      () => data.readEvidence(record, fallback), forcePreview);
  }

  function select(key, save = true) {
    selected = key;
    if (key) opened.add(data.byKey.get(key).group.key);
    if (save) track(storage.saveSelection(data.fingerprint, key), "selection");
    showRecord();
    const list = $("records");
    const active = list.querySelector('[aria-current="true"]');
    if (active) {
      const bounds = list.getBoundingClientRect();
      const row = active.getBoundingClientRect();
      list.scrollBy(0, Math.min(0, row.top - bounds.top) || Math.max(0, row.bottom - bounds.bottom));
    }
  }

  async function loadWorkbook(file, context, folder = null) {
    await activate(await ExcelImportAdapter(file, context), context, folder);
  }

  async function activate(dataset, rememberedSource, folder = null) {
    const { fingerprint, context, records } = dataset;
    if (data?.fingerprint && failedDrafts.size) {
      throw new Error("当前有未保存的草稿。请重试编辑、确认或重置后，再切换工作簿。");
    }
    const known = await storage.hasDataset(fingerprint);
    const prior = rememberedSource && await storage.fingerprintForName(context.name);
    if (!known && prior && prior !== fingerprint && await choose($("changed-dialog")) !== "start") return;
    const release = data?.fingerprint === fingerprint ? data.release : await ReviewStorage.claim(fingerprint);
    let restored, inclusion;
    const duplicateGroups = Review.duplicateGroups(records);
    try {
      await storage.activate(fingerprint, dataset, rememberedSource);
      restored = await storage.restore(fingerprint, dataset);
      const saved = await storage.preference(`inclusion:${fingerprint}`);
      inclusion = new Map(ReviewStorage.matchingInclusion(saved, duplicateGroups).map(choice => [choice.group, choice]));
    } catch (error) {
      if (release !== data?.release) release();
      throw error;
    }
    const groups = groupRecords(records);
    const order = groups.flatMap(group => group.records);
    const byKey = new Map(order.map(record => [record.key, record]));
    if (data && data.release !== release) data.release();
    data = { ...dataset, release, groups, order, byKey, duplicateGroups, inclusion };
    if (context.directory) knownDirectory = context.directory;
    ReviewStorage.tabFingerprint(fingerprint);
    failedDrafts.clear();
    fallback = folder;
    opened.clear();
    filter = "all";
    $("search").value = "";
    $("filters").querySelectorAll("button").forEach(button => {
      button.setAttribute("aria-pressed", String(button.dataset.filter === filter));
    });
    $("welcome").hidden = true;
    $("work-area").hidden = false;
    $("progress-tools").hidden = false;
    $("workbook-name").textContent = context.name;
    $("workbook-name").title = context.name;
    notice("save-status", known ? "已恢复本地草稿" : "工作簿已加载");
    const incompleteMetadata = order.filter(({ draft }) => category(draft.status) === "passed"
      && Boolean(draft.unknown.length) !== passed.slice(2).includes(draft.status));
    notice("action-message", incompleteMetadata.length
      ? `${incompleteMetadata.length} 条记录的审核状态与字段级无法确定标记不一致，请核对后重新确认。`
      : order.length ? "" : "工作簿没有可审核的明细记录。", Boolean(incompleteMetadata.length));
    const first = byKey.get(restored) || order.find(record => record.draft.status === pending) || order[0];
    if (first) opened.add(first.group.key);
    selected = first?.key || null;
    showRecord(true);
  }

  async function doLoad(action) {
    if (busy) return;
    setBusy(true);
    try {
      await Promise.allSettled([...pendingWrites]);
      await action();
    } catch (error) {
      welcomeError(error);
    } finally {
      setBusy(false);
    }
  }

  function openDirectory(reuseSaved) {
    if (!directorySupported) {
      $("evidence-input").click();
      return;
    }
    const directory = reuseSaved ? savedDirectory : null;
    const options = { id: pickerId, mode: "read" };
    if (knownDirectory) options.startIn = knownDirectory;
    // Invoke the picker or permission request within the click's user activation.
    const choosing = directory && !data
      ? directory.requestPermission({ mode: "read" }).then(permission => {
        savedDirectory = null;
        $("welcome-open").textContent = "打开结果目录";
        if (permission !== "granted") throw new Error("目录授权未恢复。可重新选择结果目录，或通过选择 Excel 和证据文件夹导入。");
        return directory;
      })
      : window.showDirectoryPicker(options);
    void doLoad(async () => {
      let handle;
      try {
        handle = await choosing;
        const file = await ReviewFiles.fileIn(handle, [defaultName]);
        await loadWorkbook(file, { kind: "directory", name: file.name, directory: handle, hint });
      } catch (error) {
        if (error.name === "AbortError") throw new Error("目录选择已取消或未获得授权。可重新选择，也可手动导入 Excel 和证据文件夹。");
        if (error.name === "NotFoundError") throw new Error(`所选目录没有 ${defaultName}，请选择「发票整理结果」目录。`);
        if (error.name === "NotAllowedError") throw new Error("目录授权不可用。可重新授权，或手动选择 Excel 和证据文件夹。");
        throw error;
      }
    });
  }

  $("choose-directory").addEventListener("click", () => openDirectory(false));
  $("welcome-open").addEventListener("click", () => openDirectory(true));
  $("copy-directory").addEventListener("click", async () => {
    const input = $("suggested-directory");
    try {
      await navigator.clipboard.writeText(input.value);
      $("copy-status").textContent = "目录路径已复制";
    } catch {
      input.focus();
      input.select();
      $("copy-status").textContent = "已选中目录路径，可以手动复制";
    }
  });
  $("choose-workbook").addEventListener("click", () => $("workbook-input").click());
  $("choose-evidence").addEventListener("click", () => $("evidence-input").click());
  $("backup-progress").addEventListener("click", () => void doLoad(async () => {
    $("progress-tools").open = false;
    const records = data.order.map(({ key, draft, lastConfirmed }) => ({ key, draft, lastConfirmed }));
    const backup = { schema: ReviewStorage.schema, fingerprint: data.fingerprint, selected, records,
      inclusion: [...data.inclusion.values()] };
    ReviewFiles.downloadFile(JSON.stringify(backup), "发票审核草稿.json", "application/json");
    notice("action-message", "已发起下载审核草稿备份。");
  }));
  $("restore-progress").addEventListener("click", () => {
    $("progress-tools").open = false;
    $("progress-input").click();
  });
  $("progress-input").addEventListener("change", event => {
    const file = event.target.files[0];
    event.target.value = "";
    if (!file) return;
    void doLoad(async () => {
      let backup;
      try {
        backup = JSON.parse(await file.text());
      } catch {
        throw new Error("无法读取审核草稿备份。请选择工作台导出的 JSON 文件。");
      }
      const snapshots = ReviewStorage.readBackup(backup, data.fingerprint, data.byKey);
      const inclusion = ReviewStorage.matchingInclusion(backup.inclusion, data.duplicateGroups);
      if (backup.inclusion !== undefined && (!Array.isArray(backup.inclusion) || inclusion.length !== backup.inclusion.length)) {
        throw new Error("审核草稿备份中的计入选择无效。");
      }
      if (!window.confirm("将用备份替换当前工作簿的本地审核草稿和最近确认结果。继续恢复？")) return;
      await storage.restoreBackup(data.fingerprint, backup.selected, snapshots, inclusion);
      data.inclusion = new Map(inclusion.map(choice => [choice.group, choice]));
      for (const [key, snapshot] of snapshots) Object.assign(data.byKey.get(key), snapshot);
      failedDrafts.clear();
      notice("save-status", "已恢复备份草稿");
      notice("action-message", "");
      select(backup.selected, false);
    });
  });
  $("workbook-input").addEventListener("change", event => {
    const file = event.target.files[0];
    event.target.value = "";
    // A file input does not reveal the workbook's parent directory to the browser.
    // Require a new folder choice when switching away from an already loaded workbook.
    if (file) void doLoad(() => loadWorkbook(file, { kind: "file", name: file.name, blob: file, hint }, data ? null : fallback));
  });
  $("evidence-input").addEventListener("change", event => {
    const folder = ReviewFiles.readFolder(event.target.files);
    event.target.value = "";
    if (!folder.name) return;
    const workbook = folder.paths.get(defaultName);
    if (!data && workbook) {
      void doLoad(() => loadWorkbook(workbook, { kind: "file", name: workbook.name, blob: workbook, hint }, folder));
      return;
    }
    if (!data) {
      fallback = folder;
      $("welcome-text").textContent = "已选择证据文件夹。请选择与其对应的 Excel。";
      return;
    }
    void doLoad(async () => {
      const matching = folder.paths.get(data.context.name);
      if (matching && await ReviewStorage.fingerprint(await matching.arrayBuffer()) !== data.fingerprint) {
        throw new Error("此目录中有一份内容不同的同名工作簿。请选择当前工作簿对应的证据文件夹。");
      }
      fallback = folder;
      notice("action-message", "");
      showRecord(true);
    });
  });

  $("fields").addEventListener("submit", event => event.preventDefault());
  $("search").addEventListener("input", () => {
    for (const group of data.groups) group.searchCollapsed = null;
    renderList();
  });
  $("filters").addEventListener("click", event => {
    const value = event.target.dataset.filter;
    if (!value) return;
    filter = value;
    for (const button of $("filters").querySelectorAll("button")) {
      button.setAttribute("aria-pressed", String(button.dataset.filter === filter));
    }
    renderList();
  });

  $("skip").addEventListener("click", () => {
    const next = Review.next(data.order, selected);
    notice("action-message", next ? "" : "没有其他待审核的记录。");
    if (next) select(next);
  });

  async function submitReview(record, conclusion, message) {
    const next = Review.next(data.order, selected) || selected;
    await storage.saveConfirmed(data.fingerprint, record.key, conclusion, next);
    record.lastConfirmed = Review.snapshot(conclusion.values, conclusion.unknown, conclusion.status);
    record.draft = conclusion;
    failedDrafts.delete(record.key);
    failedDrafts.delete("selection");
    notice("save-status", failedDrafts.size ? "有草稿保存失败" : message, Boolean(failedDrafts.size));
    notice("action-message", "");
    select(next, false);
  }

  $("confirm").addEventListener("click", () => void doLoad(async () => {
    const record = data.byKey.get(selected);
    await submitReview(record, Review.confirm(record), "确认已保存");
  }));

  $("reject").addEventListener("click", () => void doLoad(async () => {
    if (await choose($("reject-dialog")) !== "reject") return;
    const record = data.byKey.get(selected);
    await submitReview(record, Review.reject(record), "不通过结论已保存");
  }));

  $("reset").addEventListener("click", () => {
    void doLoad(async () => {
      const record = data.byKey.get(selected);
      const choice = await choose($("reset-dialog"));
      if (choice !== "undo" && choice !== "original") return;
      if (choice === "original" && await choose($("original-dialog")) !== "restore") return;
      const draft = Review.reset(record, choice === "original");
      await storage.saveDraft(data.fingerprint, record.key, draft);
      record.draft = draft;
      failedDrafts.delete(record.key);
      notice("save-status", failedDrafts.size ? "有草稿保存失败" : "草稿已保存", Boolean(failedDrafts.size));
      notice("action-message", choice === "original" ? "已恢复 AI 原始识别值。" : "已撤销本次修改。");
      showRecord();
    });
  });

  $("export").addEventListener("click", () => {
    if (busy || !reviewComplete) return;
    const directory = data.context.directory;
    const permission = ReviewFiles.ensureWrite(directory).catch(() => false);
    void doLoad(async () => {
      const canWrite = await permission;
      notice("action-message", "正在校验并生成审核完成版…");
      if (directory && await directory.queryPermission({ mode: "read" }) === "granted") {
        const onDisk = await ReviewFiles.fileIn(directory, [data.context.name]);
        if (await ReviewStorage.fingerprint(await onDisk.arrayBuffer()) !== data.fingerprint) {
          throw new Error("原工作簿在审核期间已变化。请重新导入当前工作簿；原数据集的草稿仍保存在本地。");
        }
      }
      await new Promise(resolve => setTimeout(resolve, 0));
      const records = data.order.map(record => {
        const choice = data.inclusion.get(record.duplicateGroup);
        return choice ? { ...record, included: choice.id === record.id } : record;
      });
      const result = await ReviewWorkbook.exportCopy(data.bytes, records);
      if (canWrite) {
        try {
          const name = await ReviewFiles.write(directory, result);
          notice("action-message", `已保存：${name}`);
          return;
        } catch (error) {
          notice("action-message", `目录写入失败（${error.message}），已发起下载。请将文件放回原结果目录。`, true);
        }
      } else {
        notice("action-message", directory
          ? "目录写入权限不可用，已发起下载。请将文件放回原结果目录。"
          : "已发起下载。请将文件放回原结果目录，以保留相对证据链接。");
      }
      ReviewFiles.download(result);
    });
  });

  window.addEventListener("beforeunload", event => {
    if (pendingWrites.size || failedDrafts.size) event.preventDefault();
  });

  async function initialize() {
    setBusy(true);
    const directory = hint ? resultDirectory(hint) : "";
    if (directory) {
      $("output-hint").hidden = false;
      $("suggested-directory").value = directory;
      $("suggested-directory").title = directory;
      $("choose-directory").title = directory;
    }
    if (!directorySupported) {
      $("choose-directory").hidden = true;
      $("welcome-open").textContent = "选择结果文件夹";
      $("welcome-text").textContent = "此浏览器无法保存目录授权。请选择结果文件夹，或分别导入 Excel 和证据文件夹。审核完成版通过下载保存。";
    }
    try {
      storage = await ReviewStorage.connect();
      const payload = $("preloaded-review").textContent;
      const workbook = $("preloaded-xlsx").textContent;
      if (payload || workbook) {
        await activate(await PreloadedDataAdapter(JSON.parse(payload), workbook), null);
        $("preloaded-review").remove();
        $("preloaded-xlsx").remove();
        return;
      }
      if (directorySupported && hint) {
        const key = await ReviewStorage.fingerprint(new TextEncoder().encode(hint));
        pickerId = `wly-result-${key.slice(0, 20)}`;
        knownDirectory = await storage.preference(`directory:${hint}`);
      }
      const tab = ReviewStorage.tabFingerprint();
      let context = await storage.preference(tab ? `source:${tab}` : "last");
      if (hint && context?.hint !== hint) context = await storage.preference(`location:${hint}`);
      if (!context) return;
      if (context.kind === "directory") {
        knownDirectory = context.directory;
        if (await context.directory.queryPermission({ mode: "read" }) !== "granted") {
          savedDirectory = context.directory;
          $("welcome-open").textContent = "重新授权结果目录";
          $("welcome-text").textContent = "上次使用的目录需要重新授权，也可通过顶部按钮另选工作簿。";
          return;
        }
        const file = await ReviewFiles.fileIn(context.directory, [context.name]);
        await loadWorkbook(file, context);
      } else if (context.blob) {
        await loadWorkbook(context.blob, context);
        if (data) notice("action-message", "已恢复上次导入的 Excel。请选择证据文件夹，或重新导入磁盘上的最新版本。");
      }
    } catch (error) {
      welcomeError(new Error(`无法自动恢复审核：${error.message || error}`));
    } finally {
      if (storage) setBusy(false);
    }
  }

  void initialize();
})();
