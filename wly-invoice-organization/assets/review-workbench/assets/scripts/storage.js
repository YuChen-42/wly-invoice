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
        await transaction(["datasets", "original", "confirmed"], active => {
          active.objectStore("datasets").add({ schema: SCHEMA, selected: null }, fingerprint);
          for (const record of book.records) {
            const key = [fingerprint, record.key];
            active.objectStore("original").add(record.original, key);
            if (record.lastConfirmed) active.objectStore("confirmed").add(record.lastConfirmed, key);
          }
        });
      }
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
        if (!original || Review.fields[record.kind].some(field => original[field.id] !== record.original[field.id])) {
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

    const saveSelection = (fingerprint, selected) => put("datasets", fingerprint, { schema: SCHEMA, selected });
    const fingerprintForName = name => preference(`fingerprint:${name}`);
    return {
      preference, setPreference, activate, restore, saveDraft, saveConfirmed, saveSelection, fingerprintForName,
      hasDataset: async fingerprint => Boolean(await get("datasets", fingerprint)),
    };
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

  return { connect, fingerprint, claim, tabFingerprint };
})();
