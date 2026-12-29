const el = {
  input: document.getElementById("pdfJpgFile"),
  dropzone: document.getElementById("pdfJpgDropzone"),
  info: document.getElementById("pdfJpgFileInfo"),
  fileActions: document.getElementById("pdfJpgFileActions"),
  replace: document.getElementById("pdfJpgReplace"),
  remove: document.getElementById("pdfJpgRemove"),
  preview: document.getElementById("pdfJpgPreview"),
  viewer: document.getElementById("pdfJpgViewer"),
  stage: document.getElementById("pdfJpgCanvasStage"),
  canvas: document.getElementById("pdfJpgCanvas"),
  cropSelection: document.getElementById("pdfJpgCropSelection"),
  selectionSummary: document.getElementById("pdfJpgSelectionSummary"),
  pageLabel: document.getElementById("pdfJpgPageLabel"),
  includePage: document.getElementById("pdfJpgIncludePage"),
  previousPage: document.getElementById("pdfJpgPrev"),
  nextPage: document.getElementById("pdfJpgNext"),
  selectAll: document.getElementById("pdfJpgSelectAll"),
  selectNone: document.getElementById("pdfJpgSelectNone"),
  pageRange: document.getElementById("pdfJpgPageRange"),
  applyRange: document.getElementById("pdfJpgApplyRange"),
  zoomOut: document.getElementById("pdfJpgZoomOut"),
  zoomIn: document.getElementById("pdfJpgZoomIn"),
  zoomValue: document.getElementById("pdfJpgZoomValue"),
  scale: document.getElementById("pdfJpgScale"),
  quality: document.getElementById("pdfJpgQuality"),
  qualityValue: document.getElementById("pdfJpgQualityValue"),
  qualityControl: document.getElementById("pdfJpgQualityControl"),
  format: document.getElementById("pdfJpgFormat"),
  cropToggle: document.getElementById("pdfJpgCropToggle"),
  cropClear: document.getElementById("pdfJpgCropClear"),
  cropApplyAll: document.getElementById("pdfJpgCropApplyAll"),
  cropHint: document.getElementById("pdfJpgCropHint"),
  convert: document.getElementById("pdfJpgConvert"),
  progress: document.getElementById("pdfJpgProgress"),
  status: document.getElementById("pdfJpgStatus")
};

let selectedFile = null;
let pdfDocument = null;
let pageCount = 0;
let currentPage = 1;
let selectedPages = new Set();
let busy = false;
let loading = false;
let visible = false;
let zoom = 1;
let cropMode = false;
let cropStart = null;
let draftCrop = null;
const cropByPage = new Map();
let token = 0;
let resizeTimer = null;
let renderQueue = Promise.resolve();
let releaseTask = null;

function fileSize(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}

function safeName(name) {
  return name.replace(/\.pdf$/i, "").replace(/[\\/:*?"<>|]+/g, "-").trim() || "documento";
}

function status(message, type = "") {
  el.status.textContent = message;
  el.status.className = `pdf-status ${type}`.trim();
}

function progress(value) {
  el.progress.hidden = value === null;
  if (value !== null) el.progress.value = Math.max(0, Math.min(100, value));
}

function syncRange() {
  const pages = [...selectedPages].sort((a, b) => a - b);
  if (!pages.length) {
    el.pageRange.value = "ninguna";
    return;
  }
  const ranges = [];
  for (let index = 0; index < pages.length;) {
    const start = pages[index];
    let end = start;
    while (index + 1 < pages.length && pages[index + 1] === end + 1) end = pages[++index];
    ranges.push(start === end ? `${start}` : `${start}-${end}`);
    index += 1;
  }
  el.pageRange.value = ranges.join(", ");
}

function parseRange(value) {
  const input = value.trim();
  if (!input) return new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
  if (input.toLowerCase() === "ninguna") return new Set();
  const pages = new Set();
  for (const part of input.split(",")) {
    const item = part.trim();
    const range = item.match(/^(\d+)\s*-\s*(\d+)$/);
    if (range) {
      const start = Number(range[1]);
      const end = Number(range[2]);
      if (start < 1 || end < start || end > pageCount) throw new Error(`El rango ${item} no es válido. Usá páginas entre 1 y ${pageCount}.`);
      for (let page = start; page <= end; page += 1) pages.add(page);
    } else if (/^\d+$/.test(item)) {
      const page = Number(item);
      if (page < 1 || page > pageCount) throw new Error(`La página ${page} no existe. El documento tiene ${pageCount} páginas.`);
      pages.add(page);
    } else {
      throw new Error(`No se pudo interpretar “${item}”. Usá números, comas y rangos como 1-3, 6.`);
    }
  }
  return pages;
}

function showCrop(rect = cropByPage.get(currentPage)) {
  if (!rect || rect.width <= 0 || rect.height <= 0) {
    el.cropSelection.hidden = true;
    return;
  }
  el.cropSelection.hidden = false;
  el.cropSelection.style.left = `${rect.x * 100}%`;
  el.cropSelection.style.top = `${rect.y * 100}%`;
  el.cropSelection.style.width = `${rect.width * 100}%`;
  el.cropSelection.style.height = `${rect.height * 100}%`;
}

function selectedFormat() {
  const formats = {
    jpeg: { mime: "image/jpeg", extension: "jpg", label: "JPG" },
    png: { mime: "image/png", extension: "png", label: "PNG" },
    webp: { mime: "image/webp", extension: "webp", label: "WebP" }
  };
  return formats[el.format.value] || formats.jpeg;
}

function updateControls() {
  const blocked = busy || loading;
  el.includePage.disabled = blocked;
  el.selectAll.disabled = blocked;
  el.selectNone.disabled = blocked;
  el.pageRange.disabled = blocked;
  el.applyRange.disabled = blocked;
  el.zoomOut.disabled = blocked;
  el.zoomIn.disabled = blocked;
  el.scale.disabled = blocked;
  el.format.disabled = blocked;
  const lossless = el.format.value === "png";
  el.quality.disabled = blocked || lossless;
  el.qualityControl.hidden = lossless;
  el.cropToggle.disabled = blocked;
  el.cropClear.disabled = blocked || !cropByPage.has(currentPage);
  el.cropApplyAll.disabled = blocked || !cropByPage.has(currentPage) || selectedPages.size === 0;
  el.cropToggle.textContent = cropMode ? "Terminar recorte" : "Recortar márgenes";
  el.cropToggle.setAttribute("aria-pressed", String(cropMode));
  el.stage.classList.toggle("crop-active", cropMode && !blocked);
  el.previousPage.disabled = blocked || currentPage <= 1;
  el.nextPage.disabled = blocked || currentPage >= pageCount;
  el.replace.disabled = blocked;
  el.remove.disabled = blocked;
  el.convert.disabled = blocked || !selectedFile || selectedPages.size === 0;
  if (!selectedFile) el.selectionSummary.textContent = "";
  else if (selectedPages.size === 0) el.selectionSummary.textContent = `Ninguna de ${pageCount} páginas seleccionada.`;
  else if (selectedPages.size === pageCount) el.selectionSummary.textContent = `Todas las páginas seleccionadas (${pageCount}).`;
  else el.selectionSummary.textContent = `${selectedPages.size} de ${pageCount} páginas seleccionadas.`;
  const format = selectedFormat();
  el.convert.textContent = !selectedFile
    ? "Convertir y descargar imágenes"
    : selectedPages.size === 1
    ? `Convertir y descargar ${format.label}`
    : `Convertir y descargar ${selectedPages.size} imágenes ${format.label}`;
}

function queueRender() {
  const task = renderQueue.then(renderCurrentPage);
  renderQueue = task.catch(() => {});
  return task;
}

async function renderCurrentPage() {
  if (!pdfDocument || !selectedFile) return;
  el.pageLabel.textContent = `Página ${currentPage} de ${pageCount}`;
  el.includePage.checked = selectedPages.has(currentPage);
  el.zoomValue.textContent = `${Math.round(zoom * 100)}%`;
  updateControls();
  const page = await pdfDocument.getPage(currentPage);
  const base = page.getViewport({ scale: 1 });
  const width = Math.max(120, el.canvas.parentElement.clientWidth - 24);
  const fit = Math.min(1.3, width / base.width);
  const requested = Math.min(2.4, fit * zoom);
  const pixelCap = Math.sqrt(8_000_000 / (base.width * base.height));
  const viewport = page.getViewport({ scale: Math.min(requested, pixelCap) });
  el.canvas.width = Math.ceil(viewport.width);
  el.canvas.height = Math.ceil(viewport.height);
  el.stage.style.width = `${el.canvas.width}px`;
  el.stage.style.height = `${el.canvas.height}px`;
  try {
    await page.render({ canvasContext: el.canvas.getContext("2d", { alpha: false }), viewport }).promise;
  } finally {
    page.cleanup();
  }
  showCrop();
}

function releaseDocument() {
  if (releaseTask) return releaseTask;
  const oldDocument = pdfDocument;
  releaseTask = (async () => {
    await renderQueue;
    if (oldDocument && pdfDocument === oldDocument) {
      pdfDocument = null;
      el.canvas.width = 0;
      el.canvas.height = 0;
      await oldDocument.destroy();
    }
  })().finally(() => {
    releaseTask = null;
    if (visible && selectedFile && !pdfDocument) {
      actualizarVisibilidadPdfAJpg(true).catch(error => console.error("No se pudo restaurar la vista previa:", error));
    }
  });
  return releaseTask;
}

async function openFile(file) {
  if (!file) return;
  if (busy || loading) return;
  if (!(file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"))) {
    status("Seleccioná un archivo PDF válido.", "error");
    el.input.value = "";
    return;
  }
  if (!file.size) {
    status("El archivo está vacío.", "error");
    el.input.value = "";
    return;
  }
  if (!window.pdfjsLib) {
    status("No se pudo cargar PDF.js. Revisá tu conexión e intentá nuevamente.", "error");
    el.input.value = "";
    return;
  }

  const thisToken = ++token;
  loading = true;
  updateControls();
  status("Abriendo el PDF y preparando la vista previa…");
  let nextDocument;
  let previousDocument;
  try {
    nextDocument = await window.pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    if (thisToken !== token) {
      await nextDocument.destroy();
      return;
    }
    previousDocument = pdfDocument;
    pdfDocument = nextDocument;
    selectedFile = file;
    pageCount = nextDocument.numPages;
    currentPage = 1;
    selectedPages = new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
    cropByPage.clear();
    cropMode = false;
    el.cropHint.textContent = "El recorte actual solo se aplica a la exportación; el PDF original no cambia.";
    el.info.textContent = `${file.name} · ${fileSize(file.size)} · ${pageCount} páginas`;
    el.info.hidden = false;
    el.fileActions.hidden = false;
    el.preview.hidden = false;
    syncRange();
    await queueRender();
    if (previousDocument) {
      await previousDocument.destroy();
      previousDocument = null;
    }
    status("PDF listo. Elegí qué páginas y calidad querés exportar.", "success");
  } catch (error) {
    if (nextDocument && nextDocument !== pdfDocument) await nextDocument.destroy();
    status(`No se pudo abrir el PDF: ${error?.message || "el archivo puede estar dañado o protegido"}`, "error");
  } finally {
    if (previousDocument && previousDocument !== pdfDocument) await previousDocument.destroy();
    if (thisToken === token) {
      loading = false;
      updateControls();
      if (!visible) await releaseDocument();
    }
    el.input.value = "";
  }
}

async function applyRange() {
  try {
    selectedPages = parseRange(el.pageRange.value);
    if (selectedPages.size && !selectedPages.has(currentPage)) currentPage = Math.min(...selectedPages);
    syncRange();
    updateControls();
    await queueRender();
    status(selectedPages.size ? `Selección aplicada: ${selectedPages.size} página(s).` : "No hay páginas seleccionadas.", selectedPages.size ? "success" : "error");
  } catch (error) {
    status(error?.message || "No se pudo aplicar la selección.", "error");
  }
}

function pointOnCanvas(event) {
  const bounds = el.canvas.getBoundingClientRect();
  if (!bounds.width || !bounds.height) return null;
  return {
    x: Math.max(0, Math.min(1, (event.clientX - bounds.left) / bounds.width)),
    y: Math.max(0, Math.min(1, (event.clientY - bounds.top) / bounds.height))
  };
}

function startCrop(event) {
  if (!cropMode || busy || loading || event.button !== 0) return;
  const point = pointOnCanvas(event);
  if (!point) return;
  event.preventDefault();
  cropStart = point;
  draftCrop = { x: point.x, y: point.y, width: 0, height: 0 };
  el.stage.setPointerCapture(event.pointerId);
}

function moveCrop(event) {
  if (!cropStart) return;
  const point = pointOnCanvas(event);
  if (!point) return;
  draftCrop = {
    x: Math.min(cropStart.x, point.x),
    y: Math.min(cropStart.y, point.y),
    width: Math.abs(point.x - cropStart.x),
    height: Math.abs(point.y - cropStart.y)
  };
  showCrop(draftCrop);
}

function finishCrop(event, cancelled = false) {
  if (!cropStart) return;
  if (!cancelled) moveCrop(event);
  cropStart = null;
  if (!cancelled && draftCrop?.width >= 0.02 && draftCrop?.height >= 0.02) {
    cropByPage.set(currentPage, { ...draftCrop });
    el.cropHint.textContent = `Recorte aplicado a la página ${currentPage}. Podés copiarlo a las páginas seleccionadas.`;
    status(`Área de recorte definida para la página ${currentPage}.`, "success");
  } else {
    el.cropHint.textContent = "Área demasiado pequeña o recorte cancelado; se conserva el anterior.";
    status("El recorte debe incluir un área visible de la página.", "error");
  }
  draftCrop = null;
  showCrop();
  updateControls();
}

function clearCurrentCrop() {
  cropByPage.delete(currentPage);
  draftCrop = null;
  showCrop();
  el.cropHint.textContent = `Se quitó el recorte de la página ${currentPage}.`;
  updateControls();
}

function applyCropToSelectedPages() {
  const crop = cropByPage.get(currentPage);
  if (!crop) return;
  selectedPages.forEach(page => cropByPage.set(page, { ...crop }));
  el.cropHint.textContent = `Recorte aplicado a ${selectedPages.size} página(s) seleccionada(s).`;
  status(el.cropHint.textContent, "success");
  updateControls();
}

function toggleCropMode() {
  cropMode = !cropMode;
  cropStart = null;
  draftCrop = null;
  showCrop();
  el.cropHint.textContent = cropMode
    ? "Arrastrá sobre la página el área que querés conservar para quitar los márgenes exteriores."
    : "El recorte actual solo se aplica a la exportación; el PDF original no cambia.";
  updateControls();
}

function canvasBlob(canvas, mimeType, quality) {
  return new Promise((resolve, reject) => {
    canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error("El navegador no pudo generar la imagen.")), mimeType, quality);
  });
}

async function supportsFormat(mimeType, quality) {
  const canvas = document.createElement("canvas");
  canvas.width = 1;
  canvas.height = 1;
  try {
    const blob = await canvasBlob(canvas, mimeType, quality);
    return blob.type === mimeType;
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}

function download(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function convert() {
  if (!selectedFile || !pdfDocument || busy || !selectedPages.size) return;
  const pages = [...selectedPages].sort((a, b) => a - b);
  const format = selectedFormat();
  if (pages.length > 1 && typeof JSZip === "undefined") {
    status("No se pudo cargar JSZip, necesario para descargar varias páginas juntas.", "error");
    return;
  }
  const quality = Number(el.quality.value) / 100;
  if (!await supportsFormat(format.mime, quality)) {
    status(`Este navegador no admite la exportación ${format.label}. Elegí otro formato.`, "error");
    return;
  }
  busy = true;
  updateControls();
  progress(0);
  const outputScale = Number(el.scale.value);
  const baseName = safeName(selectedFile.name);
  const zip = pages.length > 1 ? new JSZip() : null;
  try {
    for (let index = 0; index < pages.length; index += 1) {
      const pageNumber = pages[index];
      status(`Convirtiendo página ${pageNumber} (${index + 1} de ${pages.length})…`);
      progress((index / pages.length) * 95);
      const page = await pdfDocument.getPage(pageNumber);
      const base = page.getViewport({ scale: 1 });
      const requested = outputScale;
      const pixelCap = Math.sqrt(12_000_000 / (base.width * base.height));
      const viewport = page.getViewport({ scale: Math.min(requested, pixelCap) });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      let croppedCanvas;
      try {
        const context = canvas.getContext("2d", { alpha: false });
        context.fillStyle = "#ffffff";
        context.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: context, viewport }).promise;
        const crop = cropByPage.get(pageNumber);
        let outputCanvas = canvas;
        if (crop) {
          const sourceX = Math.max(0, Math.min(canvas.width - 1, Math.floor(crop.x * canvas.width)));
          const sourceY = Math.max(0, Math.min(canvas.height - 1, Math.floor(crop.y * canvas.height)));
          const sourceWidth = Math.max(1, Math.min(canvas.width - sourceX, Math.round(crop.width * canvas.width)));
          const sourceHeight = Math.max(1, Math.min(canvas.height - sourceY, Math.round(crop.height * canvas.height)));
          croppedCanvas = document.createElement("canvas");
          croppedCanvas.width = sourceWidth;
          croppedCanvas.height = sourceHeight;
          const croppedContext = croppedCanvas.getContext("2d", { alpha: false });
          croppedContext.fillStyle = "#ffffff";
          croppedContext.fillRect(0, 0, sourceWidth, sourceHeight);
          croppedContext.drawImage(canvas, sourceX, sourceY, sourceWidth, sourceHeight, 0, 0, sourceWidth, sourceHeight);
          outputCanvas = croppedCanvas;
        }
        const blob = await canvasBlob(outputCanvas, format.mime, quality);
        if (blob.type !== format.mime) throw new Error(`El navegador no admite la exportación ${format.label}.`);
        const filename = `${baseName}-pagina-${String(pageNumber).padStart(3, "0")}.${format.extension}`;
        if (zip) zip.file(filename, blob);
        else download(blob, filename);
      } finally {
        if (croppedCanvas) {
          croppedCanvas.width = 0;
          croppedCanvas.height = 0;
        }
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup();
      }
      progress(((index + 1) / pages.length) * 95);
    }
    if (zip) {
      status("Empaquetando las imágenes en ZIP…");
      const blob = await zip.generateAsync({ type: "blob" }, metadata => progress(95 + metadata.percent * 0.05));
      download(blob, `${baseName}-${format.extension}.zip`);
    }
    progress(100);
    status(pages.length === 1
      ? `Conversión completada. Se descargó una imagen ${format.label}.`
      : `Conversión completada. Se descargaron ${pages.length} imágenes ${format.label} en un ZIP.`, "success");
  } catch (error) {
    console.error("Error al convertir PDF a imagen:", error);
    status(`No se pudo completar la conversión: ${error?.message || "error desconocido"}`, "error");
  } finally {
    busy = false;
    progress(null);
    updateControls();
    if (!visible) await releaseDocument();
  }
}

async function removeFile() {
  token += 1;
  loading = true;
  selectedFile = null;
  pageCount = 0;
  currentPage = 1;
  selectedPages.clear();
  cropByPage.clear();
  cropMode = false;
  cropStart = null;
  draftCrop = null;
  el.input.value = "";
  el.info.hidden = true;
  el.fileActions.hidden = true;
  el.preview.hidden = true;
  el.canvas.width = 0;
  el.canvas.height = 0;
  updateControls();
  status("Esperando un documento PDF.");
  await releaseDocument();
  loading = false;
  updateControls();
}

export async function actualizarVisibilidadPdfAJpg(isVisible) {
  visible = isVisible;
  if (!visible) {
    if (!busy && !loading) await releaseDocument();
    return;
  }
  if (!selectedFile || pdfDocument || busy || loading) return;
  const thisToken = ++token;
  loading = true;
  updateControls();
  try {
    const documentProxy = await window.pdfjsLib.getDocument({ data: new Uint8Array(await selectedFile.arrayBuffer()) }).promise;
    if (thisToken !== token || !visible) {
      await documentProxy.destroy();
      return;
    }
    pdfDocument = documentProxy;
    el.preview.hidden = false;
    await queueRender();
    status("Vista previa lista.", "success");
  } catch (error) {
    status(`No se pudo recuperar la vista previa: ${error?.message || "error desconocido"}`, "error");
  } finally {
    if (thisToken === token) {
      loading = false;
      updateControls();
      if (!visible) await releaseDocument();
    }
  }
}

export function iniciarPdfAJpg() {
  el.input.addEventListener("change", () => openFile(el.input.files[0]));
  el.replace.addEventListener("click", () => el.input.click());
  el.remove.addEventListener("click", removeFile);
  el.convert.addEventListener("click", convert);
  el.previousPage.addEventListener("click", () => {
    if (currentPage <= 1 || busy || loading) return;
    currentPage -= 1;
    queueRender().catch(error => status(`No se pudo mostrar la página: ${error.message}`, "error"));
  });
  el.nextPage.addEventListener("click", () => {
    if (currentPage >= pageCount || busy || loading) return;
    currentPage += 1;
    queueRender().catch(error => status(`No se pudo mostrar la página: ${error.message}`, "error"));
  });
  el.includePage.addEventListener("change", () => {
    if (el.includePage.checked) selectedPages.add(currentPage);
    else selectedPages.delete(currentPage);
    syncRange();
    updateControls();
  });
  el.selectAll.addEventListener("click", () => {
    selectedPages = new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
    syncRange();
    updateControls();
  });
  el.selectNone.addEventListener("click", () => {
    selectedPages.clear();
    syncRange();
    updateControls();
  });
  el.applyRange.addEventListener("click", applyRange);
  el.pageRange.addEventListener("keydown", event => {
    if (event.key === "Enter") {
      event.preventDefault();
      applyRange();
    }
  });
  el.zoomOut.addEventListener("click", () => {
    zoom = Math.max(0.6, Math.round((zoom - 0.2) * 10) / 10);
    queueRender().catch(error => status(`No se pudo ajustar la vista: ${error.message}`, "error"));
  });
  el.zoomIn.addEventListener("click", () => {
    zoom = Math.min(2, Math.round((zoom + 0.2) * 10) / 10);
    queueRender().catch(error => status(`No se pudo ajustar la vista: ${error.message}`, "error"));
  });
  el.format.addEventListener("change", updateControls);
  el.quality.addEventListener("input", () => { el.qualityValue.textContent = `${el.quality.value}%`; });
  el.cropToggle.addEventListener("click", toggleCropMode);
  el.cropClear.addEventListener("click", clearCurrentCrop);
  el.cropApplyAll.addEventListener("click", applyCropToSelectedPages);
  el.stage.addEventListener("pointerdown", startCrop);
  el.stage.addEventListener("pointermove", moveCrop);
  el.stage.addEventListener("pointerup", event => finishCrop(event));
  el.stage.addEventListener("pointercancel", event => finishCrop(event, true));
  el.viewer.addEventListener("keydown", event => {
    if (event.target !== el.viewer) return;
    const actions = { ArrowLeft: el.previousPage, ArrowRight: el.nextPage, "-": el.zoomOut, "+": el.zoomIn, "=": el.zoomIn };
    const button = actions[event.key];
    if (button && !button.disabled) {
      event.preventDefault();
      button.click();
    }
  });
  el.dropzone.addEventListener("dragenter", event => { event.preventDefault(); el.dropzone.classList.add("dragging"); });
  el.dropzone.addEventListener("dragover", event => event.preventDefault());
  el.dropzone.addEventListener("dragleave", () => el.dropzone.classList.remove("dragging"));
  el.dropzone.addEventListener("drop", event => {
    event.preventDefault();
    el.dropzone.classList.remove("dragging");
    openFile(event.dataTransfer.files[0]);
  });
  window.addEventListener("resize", () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (visible && pdfDocument) queueRender().catch(error => console.error("No se pudo ajustar la vista PDF:", error));
    }, 140);
  });
  el.qualityValue.textContent = `${el.quality.value}%`;
  updateControls();
}
