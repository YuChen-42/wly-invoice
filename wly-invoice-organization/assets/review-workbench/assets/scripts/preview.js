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

  function create({ area, stage, media, message, filename, pages, pageNumber, previous, next,
    zoomOut, zoomIn, zoomFit, zoomActual }) {
    const zoomButtons = [zoomOut, zoomIn, zoomFit, zoomActual];
    const padding = 2 * parseFloat(getComputedStyle(area).getPropertyValue("--preview-padding"));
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
      clearView();
      pages.hidden = true;
    }

    function showMessage(text) {
      message.textContent = text;
      message.hidden = !text;
    }

    function stopDrag() {
      const id = drag?.id;
      drag = null;
      area.classList.remove("dragging");
      if (id !== undefined && area.hasPointerCapture(id)) area.releasePointerCapture(id);
    }

    function clearView() {
      clearTimeout(frame);
      stopDrag();
      view = null;
      media.replaceChildren();
      stage.hidden = true;
      for (const button of zoomButtons) button.disabled = true;
      area.classList.remove("pannable");
      area.scrollTo(0, 0);
    }

    function fitWidth(width) {
      return Math.max(1, area.clientWidth - padding) / width;
    }

    function fitWindow(width, height) {
      // Use the full height because fitting removes any horizontal scrollbar.
      return Math.min(fitWidth(width), Math.max(1, area.offsetHeight - padding) / height);
    }

    function layout() {
      if (view.mode === "width") view.scale = fitWidth(view.width);
      if (view.mode === "window") view.scale = fitWindow(view.width, view.height);
      media.style.width = `${view.width * view.scale}px`;
      media.style.height = `${view.height * view.scale}px`;
      area.classList.toggle("pannable", area.scrollWidth > area.clientWidth || area.scrollHeight > area.clientHeight);
    }

    function display(node, width, height, keepView, mode) {
      media.replaceChildren(node);
      stage.hidden = false;
      showMessage("");
      if (keepView) return;
      view = { width, height, mode, scale: 1 };
      layout();
      area.scrollTo(0, 0);
      for (const button of zoomButtons) button.disabled = false;
    }

    async function renderPage(keepView = false) {
      const id = generation;
      const renderId = ++renderGeneration;
      if (rasterPages) {
        await displayImage(rasterPages[page - 1], filename.textContent, id, renderId,
          /\.pdf$/i.test(filename.textContent));
        if (id === generation && renderId === renderGeneration) pageControls(rasterPages.length);
        return;
      }
      const current = pdf;
      render?.cancel();
      const pdfPage = await current.getPage(page);
      if (id !== generation || renderId !== renderGeneration) return;
      const original = pdfPage.getViewport({ scale: 1 });
      const requested = (keepView ? view.scale : fitWindow(original.width, original.height)) * devicePixelRatio;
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
      display(canvas, original.width, original.height, keepView, "window");
      pageControls(current.numPages);
    }

    function pageControls(count) {
      pages.hidden = count === 1;
      pageNumber.textContent = `${page} / ${count}`;
      previous.disabled = page <= 1;
      next.disabled = page >= count;
    }

    async function displayImage(source, title, id, renderId = renderGeneration, pdfPage = false) {
      const image = new Image();
      image.alt = title;
      image.draggable = false;
      image.src = source;
      await image.decode();
      if (id === generation && renderId === renderGeneration) {
        const { naturalWidth: width, naturalHeight: height } = image;
        const mode = !pdfPage && height >= width * 2.5 ? "width" : "window";
        display(image, width, height, false, mode);
      }
    }

    function pageFailed(error, id) {
      if (id !== generation || error?.name === "RenderingCancelledException") return;
      clearView();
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
      clearView();
      showMessage("正在读取源文件…");
      const id = generation;
      void renderPage().catch(error => pageFailed(error, id));
    }

    function refreshPdf() {
      if (!pdf) return;
      const id = generation;
      clearTimeout(frame);
      frame = setTimeout(() => void renderPage(true).catch(error => pageFailed(error, id)), 140);
    }

    function center() {
      const bounds = area.getBoundingClientRect();
      return { clientX: bounds.left + bounds.width / 2, clientY: bounds.top + area.clientHeight / 2 };
    }

    function zoom(scale, { clientX, clientY } = center()) {
      const fit = fitWindow(view.width, view.height);
      const target = Math.min(Math.max(1, fitWidth(view.width)) * 8, Math.max(Math.min(1, fit), scale));
      if (target === view.scale) return;
      const old = media.getBoundingClientRect();
      const ratio = target / view.scale;
      view.mode = "manual";
      view.scale = target;
      layout();
      const current = media.getBoundingClientRect();
      area.scrollBy(current.left + (clientX - old.left) * ratio - clientX,
        current.top + (clientY - old.top) * ratio - clientY);
      refreshPdf();
    }

    function fitToWindow() {
      view.mode = "window";
      layout();
      area.scrollTo(0, 0);
      refreshPdf();
    }

    zoomOut.addEventListener("click", () => zoom(view.scale / 1.25));
    zoomIn.addEventListener("click", () => zoom(view.scale * 1.25));
    zoomFit.addEventListener("click", fitToWindow);
    zoomActual.addEventListener("click", () => zoom(1));
    area.addEventListener("wheel", event => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      if (!view) return;
      const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? area.clientHeight : 1);
      zoom(view.scale * Math.exp(-delta * 0.002), event);
    }, { passive: false });
    area.addEventListener("dblclick", event => {
      if (!view) return;
      const fit = fitWindow(view.width, view.height);
      if (view.mode === "manual" && view.scale > fit * 1.001) fitToWindow();
      else zoom(Math.max(view.scale, fit) * 2, event);
    });
    area.addEventListener("pointerdown", event => {
      if (event.pointerType !== "mouse" || event.button !== 0 || !stage.contains(event.target)
        || !area.classList.contains("pannable")) return;
      area.setPointerCapture(event.pointerId);
      drag = { id: event.pointerId, x: event.clientX + area.scrollLeft, y: event.clientY + area.scrollTop };
      area.classList.add("dragging");
    });
    area.addEventListener("pointermove", event => {
      if (drag?.id === event.pointerId) area.scrollTo(drag.x - event.clientX, drag.y - event.clientY);
    });
    area.addEventListener("lostpointercapture", stopDrag);
    previous.addEventListener("click", () => changePage(-1));
    next.addEventListener("click", () => changePage(1));
    new ResizeObserver(() => {
      if (!view) return;
      const scale = view.scale;
      layout();
      if (view.scale !== scale) refreshPdf();
    }).observe(area, { box: "border-box" });
    return { load };
  }

  return { create };
})();
