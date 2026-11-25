"use strict";

globalThis.ReviewPreview = (() => {
  let libraries;

  function vendor(name) {
    return new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = `assets/vendor/${name}.js`;
      script.onload = resolve;
      script.onerror = () => reject(new Error("无法加载本地 PDF.js 资源。请检查工作台文件是否完整。"));
      document.head.append(script);
    });
  }

  function pdfLibraries() {
    libraries ??= Promise.all(["pdf", "pdf-worker-source", "pdf-resources"].map(vendor));
    return libraries;
  }

  class OfflinePdfResources {
    async fetch({ kind, filename }) {
      const encoded = globalThis.reviewPdfResources[kind]?.[filename];
      if (typeof encoded !== "string") throw new Error(`PDF 本地资源不存在：${filename}`);
      return Uint8Array.from(atob(encoded), char => char.charCodeAt(0));
    }
  }

  function create({ area, media, message, filename, pages, pageNumber, previous, next }) {
    let selected = "";
    let generation = 0;
    let renderGeneration = 0;
    let imageUrl = null;
    let workerUrl = null;
    let worker = null;
    let pdfWorker = null;
    let task = null;
    let pdf = null;
    let rasterPages = null;
    let render = null;
    let frame = null;
    let page = 1;
    let view = null;
    let drag = null;

    function release() {
      generation++;
      renderGeneration++;
      drag = null;
      clearTimeout(frame);
      if (imageUrl) URL.revokeObjectURL(imageUrl);
      imageUrl = null;
      if (workerUrl) URL.revokeObjectURL(workerUrl);
      workerUrl = null;
      render?.cancel();
      render = null;
      const currentWorker = worker;
      const currentPdfWorker = pdfWorker;
      if (task) {
        void task.destroy().catch(() => {}).finally(() => {
          currentPdfWorker?.destroy();
          currentWorker?.terminate();
        });
      } else {
        currentPdfWorker?.destroy();
        currentWorker?.terminate();
      }
      worker = pdfWorker = task = pdf = null;
      rasterPages = null;
      view = null;
      media.replaceChildren();
      media.hidden = pages.hidden = true;
      area.classList.remove("pannable", "dragging");
    }

    function showMessage(text) {
      message.textContent = text;
      message.hidden = !text;
    }

    function position() {
      if (!view) return;
      media.style.transform = `translate(${view.x}px, ${view.y}px) scale(${view.scale})`;
      area.classList.toggle("pannable", view.scale > view.fit * 1.001);
    }

    function fit() {
      if (!view) return;
      const width = Math.max(1, area.clientWidth - 24);
      const height = Math.max(1, area.clientHeight - 24);
      const previousFit = view.fit;
      view.fit = Math.min(width / view.width, height / view.height);
      if (previousFit && Math.abs(view.scale - previousFit) > 0.0001) {
        view.scale = Math.max(view.fit, view.scale);
      } else {
        view.scale = view.fit;
        view.x = (area.clientWidth - view.width * view.scale) / 2;
        view.y = (area.clientHeight - view.height * view.scale) / 2;
      }
      position();
    }

    function display(node, width, height, keepView) {
      if (!keepView || view?.width !== width || view?.height !== height) view = { width, height };
      media.style.width = `${width}px`;
      media.style.height = `${height}px`;
      media.replaceChildren(node);
      media.hidden = false;
      showMessage("");
      if (!view.fit) fit();
    }

    async function renderPage(keepView = false) {
      const id = generation;
      const renderId = ++renderGeneration;
      if (rasterPages) {
        await displayImage(rasterPages[page - 1], filename.textContent, id, renderId);
        if (id === generation && renderId === renderGeneration) pageControls(rasterPages.length);
        return;
      }
      const current = pdf;
      render?.cancel();
      const pdfPage = await current.getPage(page);
      if (id !== generation || renderId !== renderGeneration) return;
      const original = pdfPage.getViewport({ scale: 1 });
      const fitScale = Math.min(area.clientWidth / original.width, area.clientHeight / original.height);
      const requested = (keepView ? view?.scale || fitScale : fitScale) * devicePixelRatio;
      const limit = Math.min(4096 / original.width, 4096 / original.height,
        Math.sqrt(10_000_000 / (original.width * original.height)));
      const viewport = pdfPage.getViewport({ scale: Math.min(limit, Math.max(1.5, requested)) });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      canvas.setAttribute("aria-label", `PDF 第 ${page} 页`);
      render = pdfPage.render({ canvas, viewport, annotationMode: pdfjsLib.AnnotationMode.DISABLE });
      await render.promise;
      if (id !== generation || renderId !== renderGeneration) return;
      render = null;
      display(canvas, original.width, original.height, keepView);
      pageControls(current.numPages);
    }

    function pageControls(count) {
      pages.hidden = count === 1;
      pageNumber.textContent = `${page} / ${count}`;
      previous.disabled = page <= 1;
      next.disabled = page >= count;
    }

    async function displayImage(source, title, id, renderId = renderGeneration) {
      const image = new Image();
      image.alt = title;
      image.draggable = false;
      image.src = source;
      await image.decode();
      if (id === generation && renderId === renderGeneration) {
        display(image, image.naturalWidth, image.naturalHeight, false);
      }
    }

    function pageFailed(error, id) {
      if (id !== generation || error?.name === "RenderingCancelledException") return;
      media.hidden = true;
      view = null;
      showMessage(`PDF 预览失败：${error.message || error}`);
    }

    async function load(key, title, readFile, force = false) {
      if (key === selected && !force) return;
      release();
      selected = key;
      filename.textContent = title;
      filename.title = title;
      if (!key) {
        showMessage("请选择一条记录以预览源文件。");
        return;
      }
      const id = generation;
      showMessage("正在读取源文件…");
      try {
        const file = await readFile();
        if (id !== generation) return;
        if (file.pages) {
          rasterPages = file.pages;
          page = 1;
          await renderPage();
        } else if (file.type === "application/pdf" || /\.pdf$/i.test(file.name)) {
          const [, bytes] = await Promise.all([pdfLibraries(), file.arrayBuffer()]);
          if (id !== generation) return;
          workerUrl = URL.createObjectURL(new Blob([globalThis.reviewPdfWorkerSource], { type: "text/javascript" }));
          worker = new Worker(workerUrl, { name: "invoice-pdf" });
          pdfWorker = new pdfjsLib.PDFWorker({ port: worker });
          task = pdfjsLib.getDocument({
            data: new Uint8Array(bytes),
            worker: pdfWorker,
            useWorkerFetch: false,
            BinaryDataFactory: OfflinePdfResources,
            cMapUrl: "local-cmaps/",
            cMapPacked: true,
            standardFontDataUrl: "local-fonts/",
            wasmUrl: "local-wasm/",
            isEvalSupported: false,
            enableXfa: false,
          });
          const loading = task;
          const document = await new Promise((resolve, reject) => {
            worker.addEventListener("error", () => reject(new Error("本地 PDF Worker 启动失败。")), { once: true });
            loading.onPassword = () => reject(new Error("此 PDF 受密码保护。"));
            loading.promise.then(resolve, reject);
          });
          if (id !== generation) return;
          pdf = document;
          page = 1;
          await renderPage();
        } else {
          imageUrl = URL.createObjectURL(file);
          await displayImage(imageUrl, title, id);
        }
      } catch (error) {
        if (id !== generation) return;
        release();
        showMessage(`无法预览「${title}」：${error.message || error}`);
      }
    }

    function changePage(offset) {
      const count = rasterPages?.length || pdf?.numPages || 0;
      if (page + offset < 1 || page + offset > count) return;
      page += offset;
      previous.disabled = next.disabled = true;
      const id = generation;
      void renderPage().catch(error => pageFailed(error, id));
    }

    area.addEventListener("wheel", event => {
      if (!view) return;
      event.preventDefault();
      const bounds = area.getBoundingClientRect();
      const x = event.clientX - bounds.left;
      const y = event.clientY - bounds.top;
      const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? area.clientHeight : 1);
      const scale = Math.min(view.fit * 12, Math.max(view.fit, view.scale * Math.exp(-delta * 0.002)));
      if (scale === view.scale) return;
      const ratio = scale / view.scale;
      view.x = x - (x - view.x) * ratio;
      view.y = y - (y - view.y) * ratio;
      view.scale = scale;
      position();
      if (pdf && !render) {
        const id = generation;
        clearTimeout(frame);
        frame = setTimeout(() => void renderPage(true).catch(error => pageFailed(error, id)), 140);
      }
    }, { passive: false });
    area.addEventListener("pointerdown", event => {
      if (!view || event.button !== 0 || view.scale <= view.fit * 1.001) return;
      area.setPointerCapture(event.pointerId);
      drag = { id: event.pointerId, dx: event.clientX - view.x, dy: event.clientY - view.y };
      area.classList.add("dragging");
    });
    area.addEventListener("pointermove", event => {
      if (drag?.id !== event.pointerId || !view) return;
      view.x = event.clientX - drag.dx;
      view.y = event.clientY - drag.dy;
      position();
    });
    area.addEventListener("lostpointercapture", () => {
      drag = null;
      area.classList.remove("dragging");
    });
    previous.addEventListener("click", () => changePage(-1));
    next.addEventListener("click", () => changePage(1));
    new ResizeObserver(fit).observe(area);
    return { load };
  }

  return { create };
})();
