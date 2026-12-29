const elements = {
  input: document.getElementById("pdfWordFile"),
  dropzone: document.getElementById("pdfWordDropzone"),
  info: document.getElementById("pdfWordFileInfo"),
  fileActions: document.getElementById("pdfWordFileActions"),
  replace: document.getElementById("pdfWordReplace"),
  remove: document.getElementById("pdfWordRemove"),
  restoreDraft: document.getElementById("pdfWordRestoreDraft"),
  preview: document.getElementById("pdfWordPreview"),
  viewer: document.getElementById("pdfWordPageViewer"),
  canvas: document.getElementById("pdfWordCanvas"),
  pageLabel: document.getElementById("pdfWordPageLabel"),
  pageSelectionSummary: document.getElementById("pdfWordPageSelectionSummary"),
  includePage: document.getElementById("pdfWordIncludePage"),
  previousPage: document.getElementById("pdfWordPrevPage"),
  nextPage: document.getElementById("pdfWordNextPage"),
  selectAll: document.getElementById("pdfWordSelectAll"),
  selectNone: document.getElementById("pdfWordSelectNone"),
  pageRange: document.getElementById("pdfWordPageRange"),
  applyRange: document.getElementById("pdfWordApplyRange"),
  zoomOut: document.getElementById("pdfWordZoomOut"),
  zoomIn: document.getElementById("pdfWordZoomIn"),
  zoomValue: document.getElementById("pdfWordZoomValue"),
  editor: document.getElementById("pdfWordEditor"),
  text: document.getElementById("pdfWordText"),
  convert: document.getElementById("pdfWordConvert"),
  progress: document.getElementById("pdfWordProgress"),
  status: document.getElementById("pdfWordStatus")
};

let selectedFile = null;
let previewDocument = null;
let pageCount = 0;
let currentPage = 1;
let selectedPages = new Set();
let busy = false;
let loadingFile = false;
let textReady = false;
let tesseractLoadPromise = null;
let selectionToken = 0;
let zoomFactor = 1;
let toolVisible = false;
let resizeTimer = null;
let previewRenderQueue = Promise.resolve();
const savedDrafts = new Map();

function setStatus(message, type = "") {
  elements.status.textContent = message;
  elements.status.className = `pdf-status ${type}`.trim();
}

function setProgress(value) {
  elements.progress.hidden = value === null;
  if (value !== null) elements.progress.value = Math.max(0, Math.min(100, value));
}

function formatSize(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  return `${(bytes / 1024).toFixed(1)} KB`;
}

function fileKey(file = selectedFile) {
  return file ? `${file.name}:${file.size}:${file.lastModified}` : "";
}

function updateDraftButton() {
  elements.restoreDraft.hidden = !selectedFile || !savedDrafts.has(fileKey());
  elements.restoreDraft.disabled = busy || loadingFile;
}

function saveDraft() {
  if (!selectedFile || !textReady) return;
  savedDrafts.set(fileKey(), {
    text: elements.text.value,
    pages: [...selectedPages],
    currentPage
  });
  while (savedDrafts.size > 3) savedDrafts.delete(savedDrafts.keys().next().value);
  updateDraftButton();
}

function restoreDraft() {
  const key = fileKey();
  const draft = savedDrafts.get(key);
  if (!draft) return;
  selectedPages = new Set(draft.pages);
  currentPage = Math.min(Math.max(draft.currentPage, 1), pageCount);
  elements.text.value = draft.text;
  elements.editor.hidden = false;
  textReady = true;
  elements.convert.textContent = "Generar y descargar DOCX";
  savedDrafts.delete(key);
  elements.restoreDraft.hidden = true;
  syncPageRange();
  updatePageSelection();
  renderPreview().catch(error => console.error("No se pudo actualizar la vista previa:", error));
  setStatus("Se recuperó la edición guardada en esta sesión.", "success");
}

function syncPageRange() {
  const pages = [...selectedPages].sort((a, b) => a - b);
  if (!pages.length) {
    elements.pageRange.value = "ninguna";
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
  elements.pageRange.value = ranges.join(", ");
}

function parsePageRange(value) {
  const input = value.trim();
  if (!input) return new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
  if (input.toLowerCase() === "ninguna") return new Set();
  const pages = new Set();
  for (const part of input.split(",")) {
    const token = part.trim();
    const range = token.match(/^(\d+)\s*-\s*(\d+)$/);
    const single = token.match(/^\d+$/);
    if (range) {
      const start = Number(range[1]);
      const end = Number(range[2]);
      if (start < 1 || end < start || end > pageCount) throw new Error(`El rango ${token} no es válido. Usá páginas entre 1 y ${pageCount}.`);
      for (let page = start; page <= end; page += 1) pages.add(page);
    } else if (single) {
      const page = Number(token);
      if (page < 1 || page > pageCount) throw new Error(`La página ${page} no existe. El documento tiene ${pageCount} páginas.`);
      pages.add(page);
    } else {
      throw new Error(`No se pudo interpretar “${token}”. Usá números, comas y rangos como 1-3, 6.`);
    }
  }
  return pages;
}

function escapeXml(value) {
  return value.replace(/[&<>"']/g, character => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;"
  })[character]);
}

function safeFilename(name) {
  return name.replace(/\.pdf$/i, "").replace(/[\\/:*?"<>|]+/g, "-").trim() || "documento";
}

async function ensureTesseract() {
  if (window.Tesseract?.createWorker) return window.Tesseract;
  if (!tesseractLoadPromise) {
    tesseractLoadPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
      script.async = true;
      script.onload = () => window.Tesseract?.createWorker
        ? resolve(window.Tesseract)
        : reject(new Error("El motor OCR no se inicializó correctamente."));
      script.onerror = () => reject(new Error("No se pudo cargar el motor OCR. Revisá tu conexión e intentá nuevamente."));
      document.head.append(script);
    }).catch(error => {
      tesseractLoadPromise = null;
      throw error;
    });
  }
  return tesseractLoadPromise;
}

function linesFromTextContent(content) {
  const lines = [];
  for (const item of content.items) {
    if (!item.str || !item.str.trim()) continue;
    const y = item.transform[5];
    let line = lines.find(candidate => Math.abs(candidate.y - y) <= 3);
    if (!line) {
      line = { y, items: [] };
      lines.push(line);
    }
    line.items.push({ x: item.transform[4], text: item.str });
  }
  return lines
    .sort((a, b) => b.y - a.y)
    .map(line => line.items.sort((a, b) => a.x - b.x).map(item => item.text).join(" ").trim())
    .filter(Boolean);
}

async function extractPdfText(documentProxy, pages) {
  if (!window.pdfjsLib || typeof JSZip === "undefined") {
    throw new Error("No se pudieron cargar PDF.js o JSZip. Revisá tu conexión e intentá nuevamente.");
  }

  const pageLines = [];
  let extractedText = false;
  let ocrWorker = null;
  let activeOcrPageIndex = 0;
  let activeOcrPageNumber = 0;

  try {
    for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
      const pageNumber = pages[pageIndex];
      setProgress((pageIndex / pages.length) * 90);
      setStatus(`Extrayendo página ${pageNumber} (${pageIndex + 1} de ${pages.length})…`);
      const page = await documentProxy.getPage(pageNumber);
      try {
        const content = await page.getTextContent();
        let lines = linesFromTextContent(content);
        if (!lines.length) {
          activeOcrPageIndex = pageIndex;
          activeOcrPageNumber = pageNumber;
          if (!ocrWorker) {
            setStatus("Preparando OCR en español. La primera carga puede demorar porque se descargan el motor y los datos del idioma…");
            const tesseract = await ensureTesseract();
            ocrWorker = await tesseract.createWorker("spa", 1, {
              logger: message => {
                if (message.status === "recognizing text") {
                  const percent = Math.round((message.progress || 0) * 100);
                  setProgress(((activeOcrPageIndex + (message.progress || 0)) / pages.length) * 90);
                  setStatus(`OCR en página ${activeOcrPageNumber} de ${documentProxy.numPages}: ${percent}%`);
                }
              }
            });
          }
          const viewport = page.getViewport({ scale: 1.5 });
          const canvas = document.createElement("canvas");
          canvas.width = Math.ceil(viewport.width);
          canvas.height = Math.ceil(viewport.height);
          try {
            await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
            const result = await ocrWorker.recognize(canvas);
            lines = (result.data.text || "").split(/\r?\n/).map(line => line.trim()).filter(Boolean);
          } finally {
            canvas.width = 0;
            canvas.height = 0;
          }
        }
        if (lines.length) extractedText = true;

        pageLines.push(lines);
      } finally {
        page.cleanup();
      }
    }
  } finally {
    if (ocrWorker) await ocrWorker.terminate();
  }

  if (!extractedText) {
    throw new Error("Este PDF no contiene texto seleccionable. Los documentos escaneados requieren OCR.");
  }

  return pageLines.map(lines => lines.join("\n")).join("\n\n");
}

async function createDocx(text) {
  const body = text.split(/\n/).map(line => `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`);

  const zip = new JSZip();
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);

  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
}

async function convert() {
  if (!selectedFile || !previewDocument || busy) return;
  if (textReady && !elements.text.value.trim()) {
    setStatus("El contenido está vacío. Escribí o recuperá el texto antes de generar el DOCX.", "error");
    return;
  }
  if (!textReady && !selectedPages.size) {
    setStatus("Seleccioná al menos una página para convertir.", "error");
    return;
  }
  busy = true;
  setProgress(2);
  elements.convert.disabled = true;
  updatePageSelection();
  updateDraftButton();
  elements.replace.disabled = true;
  elements.remove.disabled = true;
  elements.convert.textContent = "Convirtiendo…";
  try {
    if (!textReady) {
      const pages = [...selectedPages].sort((a, b) => a - b);
      elements.text.value = await extractPdfText(previewDocument, pages);
      elements.editor.hidden = false;
      textReady = true;
      setProgress(100);
      setStatus("Texto extraído. Revisalo y corregilo antes de generar el DOCX.", "success");
      return;
    }
    setProgress(96);
    setStatus("Generando el documento DOCX…");
    const blob = await createDocx(elements.text.value);
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${safeFilename(selectedFile.name)}.docx`;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    setProgress(100);
    setStatus("Conversión completada. Se descargó un DOCX con el texto extraído; revisá el resultado, especialmente el texto reconocido por OCR.", "success");
  } catch (error) {
    console.error("Error al convertir PDF a Word:", error);
    setStatus(error?.message || "No se pudo convertir el PDF.", "error");
  } finally {
    busy = false;
    setProgress(null);
    elements.replace.disabled = false;
    elements.remove.disabled = false;
    updatePageSelection();
    updateDraftButton();
    elements.convert.textContent = textReady ? "Generar y descargar DOCX" : "Extraer texto del PDF";
    if (!toolVisible) await releasePreviewDocument();
  }
}

function updatePageSelection() {
  elements.includePage.checked = selectedPages.has(currentPage);
  elements.includePage.disabled = busy || loadingFile;
  elements.selectAll.disabled = busy || loadingFile;
  elements.selectNone.disabled = busy || loadingFile;
  elements.pageRange.disabled = busy || loadingFile;
  elements.applyRange.disabled = busy || loadingFile;
  elements.zoomOut.disabled = busy || loadingFile;
  elements.zoomIn.disabled = busy || loadingFile;
  elements.previousPage.disabled = currentPage <= 1 || busy || loadingFile;
  elements.nextPage.disabled = currentPage >= pageCount || busy || loadingFile;
  elements.pageSelectionSummary.textContent = selectedPages.size === 0
    ? `Ninguna de ${pageCount} páginas seleccionada.`
    : selectedPages.size === pageCount
      ? `Todas las páginas seleccionadas (${pageCount}).`
      : `${selectedPages.size} de ${pageCount} páginas seleccionadas.`;
  elements.convert.disabled = busy || loadingFile || !selectedFile || (!textReady && selectedPages.size === 0);
}

function preparePageSelectionChange() {
  if (!textReady) return true;
  if (!window.confirm("Cambiar las páginas guardará la edición anterior en esta sesión y volverá a extraer el texto. ¿Querés continuar?")) return false;
  saveDraft();
  textReady = false;
  elements.editor.hidden = true;
  elements.text.value = "";
  elements.convert.textContent = "Extraer texto de las páginas seleccionadas";
  updateDraftButton();
  setStatus("Se guardó la edición anterior en esta sesión. Extraé de nuevo para aplicar la selección actual.");
  return true;
}

async function applyPageRange() {
  try {
    const nextPages = parsePageRange(elements.pageRange.value);
    const changed = nextPages.size !== selectedPages.size || [...nextPages].some(page => !selectedPages.has(page));
    if (!changed) {
      setStatus(nextPages.size ? "La selección de páginas ya está aplicada." : "No hay páginas seleccionadas.", nextPages.size ? "success" : "error");
      return;
    }
    if (!preparePageSelectionChange()) return;
    selectedPages = nextPages;
    if (selectedPages.size && !selectedPages.has(currentPage)) currentPage = Math.min(...selectedPages);
    syncPageRange();
    updatePageSelection();
    await renderPreview();
    setStatus(selectedPages.size
      ? `Selección aplicada: ${selectedPages.size} de ${pageCount} páginas.`
      : "No hay páginas seleccionadas. Elegí al menos una para extraer texto.", selectedPages.size ? "success" : "error");
  } catch (error) {
    setStatus(error?.message || "No se pudo aplicar la selección de páginas.", "error");
  }
}

async function changeZoom(amount) {
  zoomFactor = Math.max(0.6, Math.min(2, Math.round((zoomFactor + amount) * 10) / 10));
  elements.zoomValue.textContent = `${Math.round(zoomFactor * 100)}%`;
  try { await renderPreview(); } catch (error) { console.error("No se pudo actualizar el zoom de la vista previa:", error); }
}

async function renderCurrentPreview() {
  if (!previewDocument) return;
  elements.pageLabel.textContent = `Página ${currentPage} de ${pageCount}`;
  elements.zoomValue.textContent = `${Math.round(zoomFactor * 100)}%`;
  elements.previousPage.disabled = currentPage <= 1 || busy || loadingFile;
  elements.nextPage.disabled = currentPage >= pageCount || busy || loadingFile;
  updatePageSelection();

  const page = await previewDocument.getPage(currentPage);
  const baseViewport = page.getViewport({ scale: 1 });
  const availableWidth = Math.max(120, elements.canvas.parentElement.clientWidth - 24);
  const requestedScale = Math.min(2.4, Math.min(1.35, availableWidth / baseViewport.width) * zoomFactor);
  const pixelScale = Math.sqrt(8_000_000 / (baseViewport.width * baseViewport.height));
  const scale = Math.min(requestedScale, pixelScale);
  const viewport = page.getViewport({ scale });
  const context = elements.canvas.getContext("2d", { alpha: false });
  elements.canvas.width = Math.ceil(viewport.width);
  elements.canvas.height = Math.ceil(viewport.height);
  try {
    await page.render({ canvasContext: context, viewport }).promise;
  } finally {
    page.cleanup();
  }
}

function renderPreview() {
  const pendingRender = previewRenderQueue.then(renderCurrentPreview);
  previewRenderQueue = pendingRender.catch(() => {});
  return pendingRender;
}

async function clearFile() {
  selectionToken += 1;
  loadingFile = false;
  const oldDocument = previewDocument;
  previewDocument = null;
  selectedFile = null;
  pageCount = 0;
  currentPage = 1;
  selectedPages.clear();
  textReady = false;
  elements.input.value = "";
  elements.info.hidden = true;
  elements.fileActions.hidden = true;
  elements.preview.hidden = true;
  elements.editor.hidden = true;
  elements.text.value = "";
  elements.canvas.width = 0;
  elements.canvas.height = 0;
  elements.convert.disabled = true;
  elements.convert.textContent = "Extraer texto del PDF";
  updateDraftButton();
  setStatus("Esperando un documento PDF.");
  if (oldDocument) await oldDocument.destroy();
}

async function releasePreviewDocument() {
  await previewRenderQueue;
  const documentToRelease = previewDocument;
  previewDocument = null;
  elements.canvas.width = 0;
  elements.canvas.height = 0;
  if (documentToRelease) await documentToRelease.destroy();
}

export async function actualizarVisibilidadPdfAWord(visible) {
  toolVisible = visible;
  if (!visible) {
    if (!busy && !loadingFile) await releasePreviewDocument();
    return;
  }
  if (!selectedFile || previewDocument || busy || loadingFile) return;

  const token = ++selectionToken;
  loadingFile = true;
  setStatus("Preparando nuevamente la vista previa…");
  updatePageSelection();
  try {
    const documentProxy = await window.pdfjsLib.getDocument({ data: new Uint8Array(await selectedFile.arrayBuffer()) }).promise;
    if (token !== selectionToken || !toolVisible) {
      await documentProxy.destroy();
      return;
    }
    previewDocument = documentProxy;
    elements.preview.hidden = false;
    await renderPreview();
    setStatus("Vista previa lista.", "success");
  } catch (error) {
    console.error("No se pudo recuperar la vista previa del PDF:", error);
    setStatus(`No se pudo recuperar la vista previa: ${error?.message || "error desconocido"}`, "error");
  } finally {
    if (token === selectionToken) {
      loadingFile = false;
      updatePageSelection();
      if (!toolVisible) await releasePreviewDocument();
    }
  }
}

async function selectFile(file) {
  if (!file) return;
  if (busy || loadingFile) {
    elements.input.value = "";
    return;
  }
  if (!(file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"))) {
    setStatus("Seleccioná un archivo PDF válido.", "error");
    elements.input.value = "";
    return;
  }
  if (!file.size) {
    setStatus("El archivo está vacío.", "error");
    elements.input.value = "";
    return;
  }
  if (textReady && !window.confirm("Cambiar el PDF borrará el texto extraído o editado. Podrás recuperarlo si volvés a cargar el mismo archivo. ¿Querés continuar?")) {
    elements.input.value = "";
    return;
  }

  const token = ++selectionToken;
  loadingFile = true;
  elements.convert.disabled = true;
  elements.replace.disabled = true;
  elements.remove.disabled = true;
  updatePageSelection();
  updateDraftButton();
  setStatus("Cargando vista previa del PDF…");
  let nextDocument;
  let previousDocument;
  try {
    nextDocument = await window.pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    if (token !== selectionToken) {
      await nextDocument.destroy();
      return;
    }
    saveDraft();
    previousDocument = previewDocument;
    previewDocument = nextDocument;
    selectedFile = file;
    pageCount = nextDocument.numPages;
    currentPage = 1;
    selectedPages = new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
    textReady = false;
    elements.editor.hidden = true;
    elements.text.value = "";
    elements.info.textContent = `${file.name} · ${formatSize(file.size)}`;
    elements.info.hidden = false;
    elements.fileActions.hidden = false;
    elements.preview.hidden = false;
    elements.convert.textContent = "Extraer texto de las páginas seleccionadas";
    syncPageRange();
    updateDraftButton();
    await renderPreview();
    if (previousDocument) {
      await previousDocument.destroy();
      previousDocument = null;
    }
    setStatus("PDF listo. Revisá la vista previa y elegí las páginas que querés convertir.", "success");
  } catch (error) {
    if (nextDocument && nextDocument !== previewDocument) await nextDocument.destroy();
    console.error("Error al abrir vista previa del PDF:", error);
    setStatus(`No se pudo abrir el PDF: ${error?.message || "el archivo puede estar dañado o protegido"}`, "error");
  } finally {
    if (previousDocument && previousDocument !== previewDocument) await previousDocument.destroy();
    if (token === selectionToken) {
      loadingFile = false;
      elements.replace.disabled = false;
      elements.remove.disabled = false;
      updatePageSelection();
      updateDraftButton();
      if (!toolVisible) await releasePreviewDocument();
    }
    elements.input.value = "";
  }
}

export function iniciarPdfAWord() {
  elements.input.addEventListener("change", () => selectFile(elements.input.files[0]));
  elements.convert.addEventListener("click", convert);
  elements.replace.addEventListener("click", () => elements.input.click());
  elements.remove.addEventListener("click", () => {
    if (textReady && !window.confirm("Quitar el PDF borrará el texto extraído o editado. Podrás recuperarlo si volvés a cargar el mismo archivo. ¿Querés continuar?")) return;
    saveDraft();
    clearFile();
  });
  elements.restoreDraft.addEventListener("click", restoreDraft);
  elements.applyRange.addEventListener("click", applyPageRange);
  elements.pageRange.addEventListener("keydown", event => {
    if (event.key === "Enter") {
      event.preventDefault();
      applyPageRange();
    }
  });
  elements.zoomOut.addEventListener("click", () => changeZoom(-0.2));
  elements.zoomIn.addEventListener("click", () => changeZoom(0.2));
  elements.viewer.addEventListener("keydown", event => {
    if (event.target !== elements.viewer) return;
    const actions = {
      ArrowLeft: elements.previousPage,
      ArrowRight: elements.nextPage,
      "-": elements.zoomOut,
      "+": elements.zoomIn,
      "=": elements.zoomIn
    };
    const action = actions[event.key];
    if (action && !action.disabled) {
      event.preventDefault();
      action.click();
    }
  });
  elements.previousPage.addEventListener("click", async () => {
    if (currentPage <= 1 || busy || loadingFile) return;
    currentPage -= 1;
    try { await renderPreview(); } catch (error) { console.error("No se pudo mostrar la página del PDF:", error); }
  });
  elements.nextPage.addEventListener("click", async () => {
    if (currentPage >= pageCount || busy || loadingFile) return;
    currentPage += 1;
    try { await renderPreview(); } catch (error) { console.error("No se pudo mostrar la página del PDF:", error); }
  });
  elements.includePage.addEventListener("change", () => {
    if (!preparePageSelectionChange()) {
      elements.includePage.checked = selectedPages.has(currentPage);
      return;
    }
    if (elements.includePage.checked) selectedPages.add(currentPage);
    else selectedPages.delete(currentPage);
    syncPageRange();
    updatePageSelection();
  });
  elements.selectAll.addEventListener("click", () => {
    if (!preparePageSelectionChange()) return;
    selectedPages = new Set(Array.from({ length: pageCount }, (_, index) => index + 1));
    syncPageRange();
    updatePageSelection();
  });
  elements.selectNone.addEventListener("click", () => {
    if (!preparePageSelectionChange()) return;
    selectedPages.clear();
    syncPageRange();
    updatePageSelection();
  });
  window.addEventListener("resize", () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (toolVisible && previewDocument) renderPreview().catch(error => console.error("No se pudo ajustar la vista previa:", error));
    }, 140);
  });
  ["dragenter", "dragover"].forEach(type => elements.dropzone.addEventListener(type, event => {
    event.preventDefault();
    elements.dropzone.classList.add("dragging");
  }));
  ["dragleave", "drop"].forEach(type => elements.dropzone.addEventListener(type, event => {
    event.preventDefault();
    elements.dropzone.classList.remove("dragging");
  }));
  elements.dropzone.addEventListener("drop", event => selectFile(event.dataTransfer.files[0]));
}
