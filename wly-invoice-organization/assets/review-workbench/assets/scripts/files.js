"use strict";

globalThis.ReviewFiles = (() => {
  const defaultName = "发票汇总.xlsx";
  const finishedName = "发票汇总_审核完成";
  const evidenceDirs = ["证据文件", "evidence"];

  function safeSegments(path) {
    const segments = path.split("/");
    if (segments.some(segment => !segment || /^[. ]+$/.test(segment) || /[:\x00-\x1f]/.test(segment))) {
      throw new Error("证据链接包含无效或越界的路径片段。");
    }
    return segments;
  }

  function evidencePath(target, rootName, historical = false) {
    if (!target) throw new Error("工作簿没有指向此记录证据的有效文件超链接。");
    let path;
    try {
      path = decodeURIComponent(target).replaceAll("\\", "/");
    } catch {
      throw new Error("证据链接的 URI 转义无效。");
    }
    const localFile = /^file:\/\/\/(?!\/)/i.test(path);
    if (localFile) path = path.slice(7);
    if (path.startsWith("//") || /^(?![a-z]:\/)[a-z][a-z\d+.-]*:/i.test(path)) {
      throw new Error("证据链接指向网络或不受支持的绝对路径。");
    }
    if (path.startsWith("/") || /^[a-z]:\//i.test(path)) {
      const absolute = safeSegments(path.replace(/^(\/[a-z]:|[a-z]:)?\//i, ""));
      // A directory handle exposes its name, not its absolute path. Match the complete
      // evidence subtree beneath that named directory, never the basename alone.
      const root = absolute.lastIndexOf(rootName);
      if (historical && rootName && root >= 0 && root + 1 < absolute.length) {
        return absolute.slice(root + 1);
      }
      if (!rootName || root < 0 || !evidenceDirs.includes(absolute[root + 1]) || root + 2 >= absolute.length) {
        throw new Error("旧绝对链接无法映射到已授权结果目录。");
      }
      return absolute.slice(root + 1);
    }
    // Historical results are one level below the workspace. The chosen folder is the workspace.
    return safeSegments(historical && path.startsWith("../") ? path.slice(3) : path);
  }

  function readFolder(files) {
    const paths = new Map();
    let name = null;
    for (const file of files) {
      const [folder, ...rest] = file.webkitRelativePath.split("/");
      if (!folder || !rest.length || (name && folder !== name)) continue;
      name = folder;
      const path = rest.join("/");
      paths.set(evidenceDirs.includes(name) ? `${name}/${path}` : path, file);
    }
    return { name, paths };
  }

  async function fileIn(directory, path) {
    let folder = directory;
    for (const segment of path.slice(0, -1)) folder = await folder.getDirectoryHandle(segment);
    const handle = await folder.getFileHandle(path.at(-1));
    return handle.getFile();
  }

  async function evidence(record, directory, fallback, historical = false) {
    if (!directory && !fallback) throw new Error("请先选择结果目录或证据文件夹。");
    const path = evidencePath(record.target, directory?.name || fallback?.name, historical);
    const key = path.join("/");
    if (fallback?.paths.has(key)) return fallback.paths.get(key);
    if (!directory) throw new Error("所选证据文件夹中没有链接指向的文件。");
    try {
      return await fileIn(directory, path);
    } catch (error) {
      if (error.name === "NotAllowedError" || error.name === "SecurityError") {
        throw new Error("目录访问权限已失效。请重新授权结果目录。");
      }
      if (error.name === "NotFoundError" || error.name === "TypeMismatchError") {
        throw new Error("授权目录内找不到链接所指的证据文件。");
      }
      throw error;
    }
  }

  async function ensureWrite(directory) {
    if (!directory || typeof directory.requestPermission !== "function") return false;
    return (await directory.requestPermission({ mode: "readwrite" })) === "granted";
  }

  async function write(directory, bytes) {
    async function create() {
      for (let index = 1; ; index++) {
        const name = `${finishedName}${index === 1 ? "" : `_${index}`}.xlsx`;
        try {
          await directory.getFileHandle(name);
          continue;
        } catch (error) {
          if (error.name === "TypeMismatchError") continue;
          if (error.name !== "NotFoundError") throw error;
        }
        const handle = await directory.getFileHandle(name, { create: true });
        const created = await handle.getFile();
        if (created.size) continue;
        let stream;
        try {
          stream = await handle.createWritable({ mode: "exclusive" });
          if ((await handle.getFile()).size) {
            await stream.abort();
            continue;
          }
          await stream.write(bytes);
          await stream.close();
          return name;
        } catch (error) {
          await stream?.abort().catch(() => {});
          try {
            const current = await directory.getFileHandle(name);
            const file = await current.getFile();
            if (await current.isSameEntry(handle) && !file.size && file.lastModified === created.lastModified) {
              await directory.removeEntry(name);
            }
          } catch {
            throw new Error(`${error.message}。请检查是否留下空文件 ${name}。`, { cause: error });
          }
          throw error;
        }
      }
    }
    return navigator.locks ? navigator.locks.request("wly-invoice-review-export", create) : create();
  }

  function downloadFile(data, name, type) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    const link = document.createElement("a");
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 30_000);
  }

  function download(bytes) {
    downloadFile(bytes, `${finishedName}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  }

  return { defaultName, safeSegments, evidencePath, readFolder, fileIn, evidence, ensureWrite, write, download, downloadFile };
})();
