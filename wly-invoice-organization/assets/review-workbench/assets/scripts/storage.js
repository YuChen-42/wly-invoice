"use strict";

globalThis.ReviewStorage = (() => {
  // V1.2 adds a status value to the existing snapshot format. V1.1 datasets keep the same keys and schema.
  const SCHEMA = 1;
  const records = ["original", "confirmed", "draft"];
  const all = ["settings", "datasets", ...records];

  function request(operation) {
    return new Promise((resolve, reject) => {
      operation.onsuccess = () => resolve(operation.result);
      operation.onerror = () => reject(operation.error);
    });
  }

  function finished(transaction) {
    return new Promise((resolve, reject) => {
      transaction.oncomplete = resolve;
      transaction.onabort = () => reject(transaction.error || new Error("本地保存已中止。"));
    });
  }

  async function connect() {
    const opening = indexedDB.open("wly-invoice-review", SCHEMA);
    opening.onupgradeneeded = () => {
      for (const name of all) opening.result.createObjectStore(name);
    };
    const db = await Promise.race([
      request(opening),
      new Promise((_, reject) => {
        opening.onblocked = () => reject(new Error("本地草稿数据库正在升级。请关闭旧版工作台页面后重试。"));
      }),
    ]);
    db.onversionchange = () => db.close();

    function transaction(names, action) {
      const active = db.transaction(names, "readwrite", { durability: "strict" });
      const completion = finished(active);
      try {
        action(active);
      } catch (error) {
        active.abort();
        return completion.catch(() => { throw error; });
      }
      return completion;
    }

    const get = (store, key) => request(db.transaction(store).objectStore(store).get(key));
    const put = (store, key, value) => transaction([store], active => active.objectStore(store).put(value, key));
    const preference = name => get("settings", name);
    const setPreference = (name, value) => put("settings", name, value);

    async function activate(fingerprint, book, context) {
      // Existing datasets only update their source context and retain their independently stored snapshots.
      const existing = await get("datasets", fingerprint);
      if (!existing) {
        const prior = [];
        for (const id of book.previousDatasets ?? []) {
          if (id === fingerprint) continue;
          const dataset = await get("datasets", id);
          if (dataset?.schema === SCHEMA) prior.push([id, dataset]);
        }
        const inherited = await Promise.all(book.records.map(async record => {
          const fields = Review.recordFields(record);
          const equal = (left, right) => fields.every(({ id, optional }) =>
            left[id] === right[id] || (optional && (left[id] ?? "") === right[id]));
          const extend = saved => saved && Review.snapshot({ ...record.original, ...saved.values }, saved.unknown, saved.status);
          for (const [id] of prior) {
            const key = [id, record.key];
            const original = await get("original", key);
            if (!original || !equal(original, record.original)) continue;
            const base = original.__base;
            if (base && (base.status !== record.draft.status || !equal(base.values, record.draft.values))) return {};
            if (!base && record.draft.status !== Review.pending) return {};
            const [draft, confirmed] = await Promise.all([get("draft", key), get("confirmed", key)]);
            if (draft || confirmed) return { draft: extend(draft), confirmed: extend(confirmed) };
          }
          return {};
        }));
        const keys = new Set(book.records.map(record => record.key));
        const selected = prior.find(([, item]) => keys.has(item.selected))?.[1].selected ?? null;
        const groups = Review.duplicateGroups(book.records);
        const inclusion = new Map();
        for (const [id] of prior) {
          for (const choice of matchingInclusion(await preference(`inclusion:${id}`), groups)) {
            if (!inclusion.has(choice.group)) inclusion.set(choice.group, choice);
          }
        }
        await transaction(["datasets", "original", "confirmed", "draft", "settings"], active => {
          active.objectStore("datasets").add({ schema: SCHEMA, selected }, fingerprint);
          if (inclusion.size) active.objectStore("settings").put([...inclusion.values()], `inclusion:${fingerprint}`);
          for (const [index, record] of book.records.entries()) {
            const key = [fingerprint, record.key];
            const { draft, confirmed } = inherited[index];
            active.objectStore("original").add({ ...record.original, __base: record.draft }, key);
            if (draft) active.objectStore("draft").add(draft, key);
            if (confirmed || record.lastConfirmed) {
              active.objectStore("confirmed").add(confirmed || record.lastConfirmed, key);
            }
          }
        });
      }
      if (!context) return;
      await transaction(["settings"], active => {
        const settings = active.objectStore("settings");
        const source = { ...context, fingerprint };
        settings.put(fingerprint, `fingerprint:${context.name}`);
        settings.put(source, `source:${fingerprint}`);
        if (context.hint) {
          settings.put(source, `location:${context.hint}`);
          if (context.directory) settings.put(context.directory, `directory:${context.hint}`);
        }
        settings.put(source, "last");
      });
    }

    async function restore(fingerprint, book) {
      const active = db.transaction(["datasets", ...records]);
      const lookup = (store, key) => request(active.objectStore(store).get(key));
      const [dataset, ...restored] = await Promise.all([
        lookup("datasets", fingerprint),
        ...book.records.map(record => {
          const key = [fingerprint, record.key];
          return Promise.all(records.map(store => lookup(store, key)));
        }),
      ]);
      if (dataset?.schema !== SCHEMA) throw new Error("本地审核草稿版本不兼容。");
      restored.forEach(([original, confirmed, draft], index) => {
        const record = book.records[index];
        if (!original || Review.recordFields(record).some(field => original[field.id] !== record.original[field.id])) {
          throw new Error(`本地记录 ${record.id} 的 AI 原始快照与工作簿不一致。`);
        }
        const freeze = (value, requireConclusion = false) => {
          if (!Review.states.includes(value.status) || (requireConclusion && value.status === Review.pending)) {
            throw new Error(`本地记录 ${record.id} 的审核快照状态无效。`);
          }
          return Review.snapshot(value.values, value.unknown, value.status);
        };
        if (confirmed) record.lastConfirmed = freeze(confirmed, true);
        if (draft) record.draft = freeze(draft);
      });
      return dataset.selected;
    }

    function saveDraft(fingerprint, key, draft) {
      return put("draft", [fingerprint, key], draft);
    }

    function saveConfirmed(fingerprint, key, snapshot, selected) {
      return transaction(["draft", "confirmed", "datasets"], active => {
        active.objectStore("draft").put(snapshot, [fingerprint, key]);
        active.objectStore("confirmed").put(snapshot, [fingerprint, key]);
        active.objectStore("datasets").put({ schema: SCHEMA, selected }, fingerprint);
      });
    }

    function restoreBackup(fingerprint, selected, snapshots, inclusion) {
      return transaction(["datasets", "draft", "confirmed", "settings"], active => {
        const drafts = active.objectStore("draft");
        const confirmed = active.objectStore("confirmed");
        for (const [id, { draft, lastConfirmed }] of snapshots) {
          const key = [fingerprint, id];
          drafts.put(draft, key);
          if (lastConfirmed) confirmed.put(lastConfirmed, key);
          else confirmed.delete(key);
        }
        active.objectStore("datasets").put({ schema: SCHEMA, selected }, fingerprint);
        active.objectStore("settings").put(inclusion, `inclusion:${fingerprint}`);
      });
    }

    const saveSelection = (fingerprint, selected) => put("datasets", fingerprint, { schema: SCHEMA, selected });
    const fingerprintForName = name => preference(`fingerprint:${name}`);
    return {
      preference, setPreference, activate, restore, saveDraft, saveConfirmed, saveSelection, fingerprintForName, restoreBackup,
      hasDataset: async fingerprint => Boolean(await get("datasets", fingerprint)),
    };
  }

  function matchingInclusion(choices, groups) {
    const seen = new Set();
    return (Array.isArray(choices) ? choices : []).filter(choice => {
      const records = groups.get(choice?.group);
      if (!records || seen.has(choice.group)) return false;
      const included = records.filter(record => record.included).map(record => record.id).sort().join(",");
      if (choice.base !== included || !(choice.id === Review.noInclusion
        || records.some(record => record.id === choice.id))) return false;
      seen.add(choice.group);
      return true;
    });
  }

  function readBackup(backup, fingerprint, records) {
    if (backup?.schema !== SCHEMA || backup.fingerprint !== fingerprint) {
      throw new Error("备份版本不兼容或与当前工作簿不匹配。");
    }
    const invalid = () => { throw new Error("审核草稿备份中的记录或快照无效。"); };
    if (!Array.isArray(backup.records) || backup.records.length !== records.size
      || (records.size ? !records.has(backup.selected) : backup.selected !== null)) invalid();
    const snapshots = new Map();
    for (const row of backup.records) {
      const record = records.get(row?.key);
      if (!record || snapshots.has(row.key)) invalid();
      const fields = Review.recordFields(record);
      const read = (snapshot, allowed) => {
        if (!allowed.includes(snapshot?.status) || !snapshot.values || !Array.isArray(snapshot.unknown)
          || new Set(snapshot.unknown).size !== snapshot.unknown.length
          || !fields.every(({ id }) => Object.hasOwn(snapshot.values, id) && typeof snapshot.values[id] === "string")
          || !snapshot.unknown.every(id => fields.some(field => field.id === id) && !snapshot.values[id])) invalid();
        const values = Object.fromEntries(fields.map(({ id }) => [id, snapshot.values[id]]));
        return Review.snapshot(values, snapshot.unknown, snapshot.status);
      };
      snapshots.set(row.key, {
        draft: read(row.draft, Review.states),
        lastConfirmed: row.lastConfirmed === null ? null : read(row.lastConfirmed, Review.states.slice(1)),
      });
    }
    return snapshots;
  }

  async function fingerprint(bytes) {
    const hash = await crypto.subtle.digest("SHA-256", bytes);
    return Array.from(new Uint8Array(hash), byte => byte.toString(16).padStart(2, "0")).join("");
  }

  function claim(fingerprint) {
    if (!navigator.locks) return Promise.resolve(() => {});
    return new Promise((resolve, reject) => {
      navigator.locks.request(`wly-invoice-review:${fingerprint}`, { ifAvailable: true }, lock => {
        if (!lock) {
          reject(new Error("该工作簿正在另一个标签页审核。请关闭该标签页后重新打开。"));
          return;
        }
        return new Promise(release => resolve(release));
      }).catch(error => {
        if (error.name === "SecurityError" || error.name === "NotSupportedError") resolve(() => {});
        else reject(error);
      });
    });
  }

  function tabFingerprint(value) {
    const key = "wly-invoice-active-workbook";
    try {
      if (value) sessionStorage.setItem(key, value);
      return sessionStorage.getItem(key);
    } catch {
      return null;
    }
  }

  return { connect, fingerprint, claim, tabFingerprint, readBackup, matchingInclusion, schema: SCHEMA };
})();
