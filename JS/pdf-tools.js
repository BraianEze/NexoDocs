const state = {
  mode: "jpgpdf", files: [], busy: false, completed: false, loadingPages: false, renderDocs: new Map(), previewFile: null, previewPage: 1, selectedImage: 0, selected: new Set(), settings: new Map(),
  customPages: false, pageOrder: [], pageOrderInitialized: false, hiddenPages: new Set(), pageHistory: [],
  pageOptions: { pageSize: "a4", orientation: "auto", margins: { top: 10, right: 10, bottom: 10, left: 10 }, fit: "contain", background: "#ffffff", perPage: "1", filename: "NexoDocs-imagenes" }
};
const el = {};
const byId = id => document.getElementById(id);
const fileKey = file => `${file.name}:${file.size}:${file.lastModified}`;
const imageSettings = file => {
  const key = fileKey(file);
  if (!state.settings.has(key)) state.settings.set(key, { rotation: 0, brightness: 100, contrast: 100, crop: 0, cropRatio: "free", filter: "none", flipX: false, flipY: false });
  return state.settings.get(key);
};
function formatSize(bytes) { return bytes < 1024 ? `${bytes} B` : bytes < 1048576 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1048576).toFixed(2)} MB`; }
function formatTotalSize(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}
function setStatus(message, type = "") { el.status.textContent = message; el.status.className = `pdf-status ${type}`.trim(); }
function getConfig(mode) {
  if (mode === "jpgpdf") return { title: "Imágenes a PDF", description: "Visualizá, editá y ordená tus imágenes antes de crear el PDF.", accept: "image/jpeg,image/png,.jpg,.jpeg,.png", multiple: true, processLabel: "Crear y descargar PDF", empty: "Seleccioná imágenes JPG o PNG", steps: ["Agregá imágenes", "Ordená y editá", "Creá el PDF"] };
  return { title: "Unir PDF", description: "Agregá tus PDF y unilos. Si necesitás elegir páginas específicas, usá la opción personalizada.", accept: "application/pdf,.pdf", multiple: true, processLabel: "Unir y descargar PDF", empty: "Seleccioná dos o más archivos PDF", steps: ["Agregá archivos PDF", "Ordená o elegí páginas", "Uní y descargá"] };
}
function renderWorkflowSteps() {
  if (!el.steps) return;
  const config = getConfig(state.mode);
  el.steps.replaceChildren();
  const readyForStepTwo = state.mode === "unir" ? state.files.length >= 2 || state.customPages : state.files.length > 0;
  const activeIndex = state.completed ? -1 : state.busy ? 2 : readyForStepTwo ? 1 : 0;
  config.steps.forEach((text, index) => {
    const item = document.createElement("li");
    item.className = state.completed || index < activeIndex ? "is-complete" : index === activeIndex ? "is-current" : "";
    if (index === activeIndex) item.setAttribute("aria-current", "step");
    const number = document.createElement("span"); number.textContent = String(index + 1);
    const label = document.createElement("strong"); label.textContent = text;
    item.append(number, label); el.steps.append(item);
  });
}
function moveFile(index, target) {
  if (target < 0 || target >= state.files.length || index === target) return;
  const [file] = state.files.splice(index, 1); state.files.splice(target, 0, file);
  if (state.selectedImage === index) state.selectedImage = target;
  else if (index < state.selectedImage && target >= state.selectedImage) state.selectedImage--;
  else if (index > state.selectedImage && target <= state.selectedImage) state.selectedImage++;
  updateList();
}
function updateList() {
  el.list.replaceChildren();
  const config = getConfig(state.mode);
  updateFileSummary();
  el.count.textContent = state.files.length ? (state.mode === "unir" ? `${state.files.length} documento(s) agregado(s)` : `${state.files.length} archivo(s) seleccionado(s)`) : "Todavía no seleccionaste archivos.";
  el.clear.hidden = state.files.length === 0;
  el.process.disabled = state.busy || state.loadingPages || state.files.length === 0 || (state.mode === "unir" && state.files.length < 2 && !state.customPages);
  el.process.textContent = config.processLabel;
  state.files.forEach((file, index) => {
    const li = document.createElement("li"); li.className = `pdf-file-item ${state.mode === "jpgpdf" && index === state.selectedImage ? "selected" : ""}`;
    if (state.mode === "jpgpdf" || state.mode === "unir") {
      li.draggable = !state.busy && !state.loadingPages;
      li.addEventListener("dragstart", e => { e.dataTransfer.setData("text/plain", String(index)); e.dataTransfer.effectAllowed = "move"; });
      li.addEventListener("dragover", e => { e.preventDefault(); li.classList.add("drag-target"); });
      li.addEventListener("dragleave", () => li.classList.remove("drag-target"));
      li.addEventListener("drop", e => { e.preventDefault(); li.classList.remove("drag-target"); moveFile(Number(e.dataTransfer.getData("text/plain")), index); });
    }
    const info = document.createElement("div"); info.className = "pdf-file-info";
    if (state.mode === "jpgpdf") {
      const check = document.createElement("input"); check.type = "checkbox"; check.checked = state.selected.has(fileKey(file)); check.setAttribute("aria-label", `Seleccionar ${file.name}`); check.addEventListener("change", () => { if (check.checked) state.selected.add(fileKey(file)); else state.selected.delete(fileKey(file)); updateSelectionToolbar(); }); info.append(check);
      const thumb = document.createElement("img"); thumb.className = "pdf-thumb"; thumb.src = URL.createObjectURL(file); thumb.alt = ""; info.append(thumb); thumb.onload = () => URL.revokeObjectURL(thumb.src);
    } else {
      const icon = document.createElement("span"); icon.className = "merge-file-icon"; icon.textContent = "📄"; icon.setAttribute("aria-hidden", "true"); info.append(icon);
    }
    const details = document.createElement("div"); details.className = "pdf-file-details";
    const name = document.createElement("strong"); name.textContent = file.name;
    const doc = state.renderDocs.get(fileKey(file));
    const size = document.createElement("small"); size.textContent = state.mode === "unir" ? `${doc ? `${doc.numPages} páginas` : "Preparando documento…"} · ${formatSize(file.size)}` : `${formatSize(file.size)} · Página ${index + 1}`;
    details.append(name, size); info.append(details);
    const controls = document.createElement("div"); controls.className = "pdf-file-controls";
    if (state.mode === "jpgpdf") { const edit = document.createElement("button"); edit.type = "button"; edit.className = "btn btn-light"; edit.textContent = index === state.selectedImage ? "Editando" : "Editar"; edit.disabled = state.busy; edit.addEventListener("click", () => { state.selectedImage = index; updateList(); renderEditor(); }); controls.append(edit); }
    else {
      const preview = document.createElement("button"); preview.type = "button"; preview.className = "btn btn-light"; preview.textContent = "Vista previa"; preview.disabled = !doc || state.busy; preview.addEventListener("click", () => showDocumentPreview(file)); controls.append(preview);
    }
    const up = document.createElement("button"); up.type = "button"; up.className = "btn btn-light"; up.textContent = "↑"; up.title = "Mover antes"; up.disabled = index === 0 || state.busy; up.addEventListener("click", () => moveFile(index, index - 1));
    const down = document.createElement("button"); down.type = "button"; down.className = "btn btn-light"; down.textContent = "↓"; down.title = "Mover después"; down.disabled = index === state.files.length - 1 || state.busy; down.addEventListener("click", () => moveFile(index, index + 1));
    const remove = document.createElement("button"); remove.type = "button"; remove.className = "btn btn-light"; remove.textContent = "Quitar"; remove.disabled = state.busy; remove.addEventListener("click", () => removeFiles([file]));
    controls.append(up, down, remove); li.append(info, controls); el.list.append(li);
  });
  if (state.mode === "unir") {
    if (el.customToggle) {
      el.customToggle.hidden = state.files.length < 1;
      el.customToggle.textContent = state.customPages ? "Volver al modo sencillo" : "Personalizar páginas (opcional)";
      el.customPanel.hidden = !state.customPages;
      if (state.customPages) renderCustomPagePicker();
    }
    if (state.files.length === 1 && !state.customPages) setStatus("Agregá al menos otro PDF para poder unirlos, o personalizá las páginas.");
  }
  if (state.mode === "jpgpdf") { updateSelectionToolbar(); renderEditor(); }
  renderWorkflowSteps();
}
function updateFileSummary() {
  if (!el.summaryCount || !el.summarySize) return;
  const count = state.files.length;
  const totalBytes = state.files.reduce((total, file) => total + file.size, 0);
  el.summaryCount.textContent = `${count} ${count === 1 ? "archivo seleccionado" : "archivos seleccionados"}`;
  el.summarySize.textContent = formatTotalSize(totalBytes);
}
function updateSelectionToolbar() {
  if (!el.selectionToolbar) return;
  el.selectionToolbar.hidden = state.mode !== "jpgpdf" || state.selected.size === 0;
  el.selectionCount.textContent = `${state.selected.size} seleccionada(s)`;
}
function removeFiles(files) {
  state.completed = false;
  const keys = new Set(files.map(fileKey)); state.files = state.files.filter(file => !keys.has(fileKey(file)));
  keys.forEach(key => { state.selected.delete(key); state.renderDocs.delete(key); });
  state.pageOrder = state.pageOrder.filter(item => !keys.has(item.key));
  state.hiddenPages = new Set([...state.hiddenPages].filter(id => ![...keys].some(key => id.startsWith(`${key}#`))));
  state.pageHistory = []; updatePageUndoButton();
  if (state.previewFile && keys.has(fileKey(state.previewFile))) closeDocumentPreview();
  state.selectedImage = Math.max(0, Math.min(state.selectedImage, state.files.length - 1)); updateList(); setStatus(`${files.length} documento(s) quitado(s) de la selección.`);
}
function validateFile(file) { return state.mode === "jpgpdf" ? (["image/jpeg", "image/png"].includes(file.type) || /\.(jpe?g|png)$/i.test(file.name)) : file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"); }
async function addFiles(fileList) {
  const incoming = Array.from(fileList || []); if (!incoming.length) return;
  const valid = incoming.filter(validateFile); const invalidCount = incoming.length - valid.length;
  const existing = new Set(state.files.map(fileKey));
  const added = valid.filter(file => !existing.has(fileKey(file)));
  if (added.length) state.completed = false;
  state.files.push(...added);
  el.input.value = "";
  updateList();
  if (state.mode === "unir" && added.length) {
    state.loadingPages = true; updateList(); setStatus("Preparando los documentos…");
    const failed = [];
    try {
      for (const file of added) {
        try { await loadMergeDocument(file); }
        catch (error) { console.error(`No se pudo leer ${file.name}:`, error); failed.push({ file, error }); }
      }
      if (failed.length) {
        const failedKeys = new Set(failed.map(item => fileKey(item.file)));
        state.files = state.files.filter(file => !failedKeys.has(fileKey(file)));
        setStatus(`${failed.length} PDF no se pudo abrir. Se quitó de la selección; verificá que no esté dañado o protegido.`, "error");
      } else setStatus("Documentos listos. Podés ordenarlos, revisar su contenido o quitar los que no necesites.", "success");
    } finally {
      state.loadingPages = false;
      if (state.customPages) {
        const existing = new Set(state.pageOrder.map(item => `${item.key}#${item.page}`));
        for (const file of added) {
          const doc = state.renderDocs.get(fileKey(file));
          if (!doc) continue;
          for (let page = 1; page <= doc.numPages; page++) {
            const id = `${fileKey(file)}#${page}`;
            if (!existing.has(id)) state.pageOrder.push({ key: fileKey(file), page, fileName: file.name });
          }
        }
      }
      updateList();
    }
  } else if (invalidCount) setStatus(`${invalidCount} archivo(s) no admitido(s). Usá JPG o PNG.`, "error");
  else if (state.mode === "jpgpdf") setStatus("Archivos listos. Podés editar, seleccionar y arrastrar para ordenar las imágenes.", "success");
  if (invalidCount && state.mode === "unir") setStatus(`${invalidCount} archivo(s) no admitido(s). Usá archivos PDF.`, "error");
}
async function loadMergeDocument(file) {
  if (!window.pdfjsLib) throw new Error("No se pudo cargar el visor PDF. Revisá tu conexión.");
  const key = fileKey(file);
  const data = new Uint8Array(await file.arrayBuffer());
  const doc = await window.pdfjsLib.getDocument({ data }).promise;
  state.renderDocs.set(key, doc);
}
async function getRenderDocument(file) {
  const key = fileKey(file);
  if (state.renderDocs.has(key)) return state.renderDocs.get(key);
  const doc = await window.pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
  state.renderDocs.set(key, doc); return doc;
}
async function showDocumentPreview(file, pageNumber = 1) {
  const doc = await getRenderDocument(file);
  state.previewFile = file; state.previewPage = Math.max(1, Math.min(pageNumber, doc.numPages));
  el.mergeModal.hidden = false; el.mergeModalTitle.textContent = file.name;
  el.previewPageLabel.textContent = `Página ${state.previewPage} de ${doc.numPages}`;
  el.previewPrev.disabled = state.previewPage <= 1; el.previewNext.disabled = state.previewPage >= doc.numPages;
  const page = await doc.getPage(state.previewPage);
  const viewport = page.getViewport({ scale: 1.15 }); const canvas = el.mergeModalCanvas; const ratio = window.devicePixelRatio || 1;
  canvas.width = Math.round(viewport.width * ratio); canvas.height = Math.round(viewport.height * ratio);
  canvas.style.width = `${Math.round(viewport.width)}px`; canvas.style.height = `${Math.round(viewport.height)}px`;
  await page.render({ canvasContext: canvas.getContext("2d"), viewport, transform: ratio === 1 ? null : [ratio, 0, 0, ratio, 0, 0] }).promise;
}
function closeDocumentPreview() { el.mergeModal.hidden = true; state.previewFile = null; }
function stepDocumentPreview(delta) {
  if (!state.previewFile) return;
  showDocumentPreview(state.previewFile, state.previewPage + delta).catch(error => setStatus(`No se pudo mostrar la página: ${error.message}`, "error"));
}

function savePageHistory() {
  state.pageHistory.push({
    pageOrder: state.pageOrder.map(item => ({ ...item })),
    hiddenPages: new Set(state.hiddenPages)
  });
  if (state.pageHistory.length > 30) state.pageHistory.shift();
  updatePageUndoButton();
}
function undoPageChange() {
  const previous = state.pageHistory.pop();
  if (!previous) return;
  state.pageOrder = previous.pageOrder.map(item => ({ ...item }));
  state.hiddenPages = new Set(previous.hiddenPages);
  renderCustomPagePicker();
  updatePageUndoButton();
  setStatus("Se deshizo el último cambio de páginas.", "success");
}
function updatePageUndoButton() {
  if (el.pageUndo) el.pageUndo.disabled = state.pageHistory.length === 0;
}
function getAllAvailablePages() {
  const available = [];
  for (const file of state.files) {
    const doc = state.renderDocs.get(fileKey(file));
    if (!doc) continue;
    for (let page = 1; page <= doc.numPages; page++) available.push({ key: fileKey(file), page, fileName: file.name });
  }
  return available;
}
function selectAllPages() {
  savePageHistory();
  const current = new Set(state.pageOrder.map(item => `${item.key}#${item.page}`));
  for (const item of getAllAvailablePages()) {
    const id = `${item.key}#${item.page}`;
    if (!state.hiddenPages.has(id) && !current.has(id)) state.pageOrder.push(item);
  }
  renderCustomPagePicker();
  setStatus("Se seleccionaron todas las páginas disponibles.", "success");
}
function clearPageSelection() {
  savePageHistory();
  state.pageOrder = [];
  renderCustomPagePicker();
  setStatus("Se quitó la selección de páginas.", "success");
}
function deleteUnselectedPages() {
  const selected = new Set(state.pageOrder.map(item => `${item.key}#${item.page}`));
  const unselected = getAllAvailablePages().filter(item => !selected.has(`${item.key}#${item.page}`) && !state.hiddenPages.has(`${item.key}#${item.page}`));
  if (!unselected.length) {
    setStatus("No hay páginas sin seleccionar para eliminar.", "error");
    return;
  }
  savePageHistory();
  unselected.forEach(item => state.hiddenPages.add(`${item.key}#${item.page}`));
  renderCustomPagePicker();
  setStatus(`${unselected.length} página(s) eliminada(s) de la selección de trabajo. Podés deshacer esta acción.`, "success");
}
function initializePageOrder() {
  state.hiddenPages = new Set();
  state.pageHistory = [];
  state.pageOrder = [];
  for (const file of state.files) {
    const doc = state.renderDocs.get(fileKey(file));
    if (!doc) continue;
    for (let page = 1; page <= doc.numPages; page++) state.pageOrder.push({ key: fileKey(file), page, fileName: file.name });
  }
  state.pageOrderInitialized = true;
}
function renderCustomPagePicker() {
  if (!el.customPanel || el.customPanel.hidden) return;
  const available = getAllAvailablePages().filter(item => !state.hiddenPages.has(`${item.key}#${item.page}`));
  const chosen = new Set(state.pageOrder.map(item => `${item.key}#${item.page}`));
  el.customPageGrid.replaceChildren();
  for (const item of available) {
    const card = document.createElement("div"); card.className = "custom-page-card";
    const check = document.createElement("input"); check.type = "checkbox"; check.checked = chosen.has(`${item.key}#${item.page}`);
    check.setAttribute("aria-label", `Incluir ${item.fileName}, página ${item.page}`);
    check.addEventListener("change", () => {
      savePageHistory();
      const id = `${item.key}#${item.page}`;
      if (check.checked) {
        if (!state.pageOrder.some(p => `${p.key}#${p.page}` === id)) state.pageOrder.push(item);
      } else state.pageOrder = state.pageOrder.filter(p => `${p.key}#${p.page}` !== id);
      renderCustomPagePicker();
    });
    const thumb = document.createElement("canvas"); thumb.className = "custom-page-thumb";
    const label = document.createElement("span"); label.textContent = `Página ${item.page}`;
    const filename = document.createElement("small"); filename.textContent = item.fileName;
    card.append(check, thumb, label, filename); el.customPageGrid.append(card);
    renderPageThumbnail(item, thumb);
  }
  renderPageQueue();
  updatePageUndoButton();
}
async function renderPageThumbnail(item, canvas) {
  try {
    const file = state.files.find(f => fileKey(f) === item.key); if (!file || !canvas.isConnected) return;
    const doc = await getRenderDocument(file); const page = await doc.getPage(item.page);
    const viewport = page.getViewport({ scale: 0.22 }); canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
  } catch (error) { console.warn("No se pudo generar miniatura:", error); }
}
function renderPageQueue() {
  if (!el.pageQueue) return;
  el.pageQueue.replaceChildren();
  el.pageQueueCount.textContent = `${state.pageOrder.length} página(s) seleccionada(s)`;
  state.pageOrder.forEach((item, index) => {
    const row = document.createElement("div"); row.className = "custom-page-order-item";
    const text = document.createElement("span"); text.textContent = `${index + 1}. ${item.fileName} · Página ${item.page}`;
    const controls = document.createElement("div"); controls.className = "pdf-file-controls";
    const up = document.createElement("button"); up.type = "button"; up.className = "btn btn-light"; up.textContent = "↑"; up.disabled = index === 0; up.title = "Mover antes";
    up.addEventListener("click", () => { savePageHistory(); [state.pageOrder[index - 1], state.pageOrder[index]] = [state.pageOrder[index], state.pageOrder[index - 1]]; renderPageQueue(); });
    const down = document.createElement("button"); down.type = "button"; down.className = "btn btn-light"; down.textContent = "↓"; down.disabled = index === state.pageOrder.length - 1; down.title = "Mover después";
    down.addEventListener("click", () => { savePageHistory(); [state.pageOrder[index + 1], state.pageOrder[index]] = [state.pageOrder[index], state.pageOrder[index + 1]]; renderPageQueue(); });
    const remove = document.createElement("button"); remove.type = "button"; remove.className = "btn btn-light"; remove.textContent = "Quitar"; remove.title = "Quitar esta página del PDF final";
    remove.addEventListener("click", () => { savePageHistory(); state.pageOrder.splice(index, 1); renderCustomPagePicker(); });
    controls.append(up, down, remove); row.append(text, controls); el.pageQueue.append(row);
  });
}
function toggleCustomPages() {
  if (!state.customPages && !state.pageOrderInitialized) initializePageOrder();
  state.customPages = !state.customPages;
  if (state.customPages && !state.pageOrderInitialized) initializePageOrder();
  updateList();
  if (state.customPages) setStatus("Marcá las páginas que querés incluir. Después podés cambiar su orden.", "success");
  else setStatus("Modo sencillo: se incluirán todos los PDF completos en el orden de la lista.");
}

function safeFilename(name) { return name.replace(/\.[^.]+$/, "").replace(/[\\/:*?"<>|]+/g, "-").trim() || "documento"; }
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob); const link = document.createElement("a"); link.href = url; link.download = filename; document.body.append(link); link.click(); link.remove(); setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function ensureMergeModal() {
  if (el.mergeModal) return;
  el.mergeModal = document.createElement("div"); el.mergeModal.className = "merge-modal"; el.mergeModal.hidden = true;
  const dialog = document.createElement("div"); dialog.className = "merge-modal-dialog"; dialog.setAttribute("role", "dialog"); dialog.setAttribute("aria-modal", "true");
  const header = document.createElement("div"); header.className = "merge-modal-header";
  el.mergeModalTitle = document.createElement("strong"); const close = document.createElement("button"); close.type = "button"; close.className = "btn btn-light"; close.textContent = "Cerrar"; close.addEventListener("click", closeDocumentPreview);
  header.append(el.mergeModalTitle, close);
  el.mergeModalCanvas = document.createElement("canvas"); el.mergeModalCanvas.className = "merge-modal-canvas";
  const navigation = document.createElement("div"); navigation.className = "merge-preview-navigation";
  el.previewPrev = document.createElement("button"); el.previewPrev.type = "button"; el.previewPrev.className = "btn btn-light"; el.previewPrev.textContent = "← Anterior"; el.previewPrev.addEventListener("click", () => stepDocumentPreview(-1));
  el.previewPageLabel = document.createElement("span");
  el.previewNext = document.createElement("button"); el.previewNext.type = "button"; el.previewNext.className = "btn btn-light"; el.previewNext.textContent = "Siguiente →"; el.previewNext.addEventListener("click", () => stepDocumentPreview(1));
  navigation.append(el.previewPrev, el.previewPageLabel, el.previewNext);
  dialog.append(header, el.mergeModalCanvas, navigation); el.mergeModal.append(dialog);
  el.mergeModal.addEventListener("click", event => { if (event.target === el.mergeModal) closeDocumentPreview(); }); document.body.append(el.mergeModal);
}
function ensureEditor() {
  if (el.editor) return;
  el.editor = document.createElement("section"); el.editor.className = "image-editor"; el.editor.id = "imageEditor";
  el.list.insertAdjacentElement("afterend", el.editor);
  el.selectionToolbar = document.createElement("div"); el.selectionToolbar.className = "selection-toolbar"; el.selectionToolbar.hidden = true;
  el.selectionCount = document.createElement("span"); const deleteSelected = document.createElement("button"); deleteSelected.type = "button"; deleteSelected.className = "btn btn-light"; deleteSelected.textContent = "Eliminar seleccionadas"; deleteSelected.addEventListener("click", () => removeFiles(state.files.filter(file => state.selected.has(fileKey(file)))));
  const selectAll = document.createElement("button"); selectAll.type = "button"; selectAll.className = "btn btn-light"; selectAll.textContent = "Seleccionar todas"; selectAll.addEventListener("click", () => { state.files.forEach(file => state.selected.add(fileKey(file))); updateList(); });
  el.selectionToolbar.append(el.selectionCount, selectAll, deleteSelected); el.editor.insertAdjacentElement("beforebegin", el.selectionToolbar);
}
function loadImage(file) {
  return new Promise((resolve, reject) => { const url = URL.createObjectURL(file); const img = new Image(); img.onload = () => { URL.revokeObjectURL(url); resolve(img); }; img.onerror = () => { URL.revokeObjectURL(url); reject(new Error(`No se pudo abrir ${file.name}`)); }; img.src = url; });
}
function getCropRect(width, height, settings) {
  let ratio = null;
  if (settings.cropRatio !== "free") { const parts = (settings.cropRatio === "A4" ? "210:297" : settings.cropRatio).split(":").map(Number); ratio = parts[0] / parts[1]; }
  const margin = settings.crop / 100; let w = width * (1 - margin * 2), h = height * (1 - margin * 2);
  if (ratio) { if (w / h > ratio) w = h * ratio; else h = w / ratio; }
  return { x: (width - w) / 2, y: (height - h) / 2, w, h };
}
async function drawEditedImage(file, settings, canvas) {
  const img = await loadImage(file); const quarterTurn = Math.abs(settings.rotation % 180) === 90;
  const rotated = document.createElement("canvas"); rotated.width = quarterTurn ? img.height : img.width; rotated.height = quarterTurn ? img.width : img.height;
  const rctx = rotated.getContext("2d");
  rctx.save();
  rctx.translate(rotated.width / 2, rotated.height / 2);
  rctx.rotate(settings.rotation * Math.PI / 180);
  // El volteo se aplica sobre los ejes de la imagen ya orientada.
  rctx.scale(settings.flipX ? -1 : 1, settings.flipY ? -1 : 1);
  rctx.drawImage(img, -img.width / 2, -img.height / 2);
  rctx.restore();
  const crop = getCropRect(rotated.width, rotated.height, settings); canvas.width = Math.max(1, Math.round(crop.w)); canvas.height = Math.max(1, Math.round(crop.h));
  const ctx = canvas.getContext("2d");
  const filters = { none: "none", grayscale: "grayscale(1)", sepia: "sepia(1)", warm: "sepia(.35) saturate(1.35)", vivid: "saturate(1.7)", invert: "invert(1)" };
  ctx.filter = `${filters[settings.filter] || "none"} brightness(${settings.brightness}%) contrast(${settings.contrast}%)`;
  ctx.drawImage(rotated, crop.x, crop.y, crop.w, crop.h, 0, 0, canvas.width, canvas.height); ctx.filter = "none";
  return { width: img.width, height: img.height, outputWidth: canvas.width, outputHeight: canvas.height };
}
function pageDimensions(imageW, imageH) {
  const size = state.pageOptions.pageSize; let w, h;
  if (size === "image") { w = imageW * 72 / 96; h = imageH * 72 / 96; }
  else [w, h] = size === "letter" ? [612, 792] : [595.28, 841.89];
  const landscape = state.pageOptions.orientation === "landscape" || (state.pageOptions.orientation === "auto" && imageW > imageH && size !== "image");
  if (landscape) [w, h] = [Math.max(w, h), Math.min(w, h)];
  else if (state.pageOptions.orientation === "portrait") [w, h] = [Math.min(w, h), Math.max(w, h)];
  return [w, h];
}
async function makeProcessedImage(file) {
  const canvas = document.createElement("canvas"); const dimensions = await drawEditedImage(file, imageSettings(file), canvas);
  const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error("No se pudo procesar una imagen.")), "image/png"));
  return { bytes: await blob.arrayBuffer(), width: canvas.width, height: canvas.height, originalWidth: dimensions.width, originalHeight: dimensions.height };
}
async function renderPagePreview() {
  if (!el.pagePreview || !state.files.length) return;
  const count = Number(state.pageOptions.perPage); const pageStart = Math.floor(state.selectedImage / count) * count;
  const batch = state.files.slice(pageStart, pageStart + count); const prepared = [];
  for (const file of batch) prepared.push(await makeProcessedImage(file));
  const sample = prepared[0]; const [pw, ph] = pageDimensions(sample.width, sample.height); const scale = Math.min(560 / pw, 560 / ph);
  const canvas = el.pagePreview; canvas.width = Math.round(pw * scale); canvas.height = Math.round(ph * scale);
  const ctx = canvas.getContext("2d"); ctx.fillStyle = state.pageOptions.background; ctx.fillRect(0, 0, canvas.width, canvas.height);
  const margins = Object.fromEntries(Object.entries(state.pageOptions.margins).map(([side, value]) => [side, Number(value) * 72 / 25.4 * scale])); const cols = count === 1 ? 1 : count === 2 ? 1 : 2; const rows = Math.ceil(count / cols); const cellW = (canvas.width - margins.left - margins.right) / cols; const cellH = (canvas.height - margins.top - margins.bottom) / rows;
  for (let index = 0; index < prepared.length; index++) {
    const item = prepared[index]; const blob = new Blob([item.bytes], { type: "image/png" }); const url = URL.createObjectURL(blob); const img = new Image();
    await new Promise((resolve, reject) => { img.onload = resolve; img.onerror = reject; img.src = url; });
    const col = index % cols, row = Math.floor(index / cols); const factor = state.pageOptions.fit === "cover" ? Math.max(cellW / img.width, cellH / img.height) : Math.min(cellW / img.width, cellH / img.height);
    const dw = img.width * factor, dh = img.height * factor;
    const x = margins.left + col * cellW + (cellW - dw) / 2;
    // Canvas usa coordenadas desde la esquina superior izquierda (a diferencia de PDF).
    const y = margins.top + row * cellH + (cellH - dh) / 2;
    ctx.save();
    if (state.pageOptions.fit === "cover") {
      ctx.beginPath(); ctx.rect(margins.left + col * cellW, margins.top + row * cellH, cellW, cellH); ctx.clip();
    }
    ctx.drawImage(img, x, y, dw, dh); ctx.restore(); URL.revokeObjectURL(url);
  }
}

async function renderEditor() {
  if (!el.editor || state.mode !== "jpgpdf") return;
  if (!state.files.length) { el.editor.hidden = true; return; }
  el.editor.hidden = false; const file = state.files[state.selectedImage]; const settings = imageSettings(file);
  el.editor.innerHTML = `<div class="editor-heading"><div><h3>Editor de imagen</h3><p>Los cambios se aplican únicamente al PDF; el archivo original permanece intacto.</p></div><span class="editor-page">Imagen ${state.selectedImage + 1} de ${state.files.length}</span></div>
  <div class="editor-workspace"><div class="editor-canvas-wrap"><canvas id="imageCanvas" aria-label="Vista previa de la imagen editada"></canvas></div><div class="editor-controls">
  <div class="editor-buttons"><button type="button" class="btn btn-light" id="rotateLeft">↶ Girar</button><button type="button" class="btn btn-light" id="rotateRight">↷ Girar</button><button type="button" class="btn btn-light" id="flipX">Voltear ↔</button><button type="button" class="btn btn-light" id="flipY">Voltear ↕</button><button type="button" class="btn btn-light" id="resetImage">Restablecer</button></div>
  <div class="image-meta" id="imageMeta">Leyendo dimensiones…</div>
  <label>Filtro<select id="imageFilter"><option value="none">Original</option><option value="grayscale">Blanco y negro</option><option value="sepia">Sepia</option><option value="warm">Cálido</option><option value="vivid">Vívido</option><option value="invert">Invertir colores</option></select></label>
  <label>Brillo <output id="brightnessValue">${settings.brightness}%</output><input id="brightness" type="range" min="30" max="170" value="${settings.brightness}"></label><label>Contraste <output id="contrastValue">${settings.contrast}%</output><input id="contrast" type="range" min="30" max="170" value="${settings.contrast}"></label>
  <label>Recorte <output id="cropValue">${settings.crop}%</output><input id="crop" type="range" min="0" max="35" value="${settings.crop}"></label><label>Proporción de recorte<select id="cropRatio"><option value="free">Libre / original</option><option value="1:1">Cuadrado 1:1</option><option value="4:3">4:3</option><option value="3:2">3:2</option><option value="16:9">16:9</option><option value="A4">A4</option></select></label><p class="editor-help">El recorte se centra automáticamente. Elegí una proporción o ajustá el porcentaje de recorte.</p></div></div>
  <div class="pdf-layout-options"><h3>Configuración del PDF</h3><label>Tamaño<select id="pageSize"><option value="a4">A4</option><option value="letter">Carta</option><option value="image">Ajustar a imagen</option></select></label><label>Orientación<select id="pageOrientation"><option value="auto">Automática</option><option value="portrait">Vertical</option><option value="landscape">Horizontal</option></select></label><fieldset class="margin-controls"><legend>Márgenes personalizados (mm)</legend><label>Superior<input id="marginTop" type="number" min="0" max="100" step="1" value="${state.pageOptions.margins.top}"></label><label>Derecho<input id="marginRight" type="number" min="0" max="100" step="1" value="${state.pageOptions.margins.right}"></label><label>Inferior<input id="marginBottom" type="number" min="0" max="100" step="1" value="${state.pageOptions.margins.bottom}"></label><label>Izquierdo<input id="marginLeft" type="number" min="0" max="100" step="1" value="${state.pageOptions.margins.left}"></label><button type="button" class="btn btn-light" id="sameMargins">Aplicar el mismo margen a todos</button></fieldset><label>Ajuste<select id="imageFit"><option value="contain">Contener (sin cortar)</option><option value="cover">Cubrir página</option></select></label>
  <label>Imágenes por página<select id="perPage"><option value="1">1 imagen</option><option value="2">2 imágenes</option><option value="4">4 imágenes</option><option value="6">6 imágenes</option></select></label><label>Fondo de página<input id="pageBackground" type="color" value="${state.pageOptions.background}"></label><label>Nombre del PDF<input id="pdfFilename" type="text" maxlength="80" value="${state.pageOptions.filename}" placeholder="Mi documento"></label></div>
  <div class="page-preview-panel"><div><h3>Vista previa de página completa</h3><p class="editor-help">Muestra la distribución de una página con la configuración actual.</p></div><canvas id="pagePreview" aria-label="Vista previa de página PDF"></canvas></div>`;
  byId("pageSize").value = state.pageOptions.pageSize; byId("pageOrientation").value = state.pageOptions.orientation; byId("imageFit").value = state.pageOptions.fit; byId("perPage").value = state.pageOptions.perPage; byId("imageFilter").value = settings.filter; byId("cropRatio").value = settings.cropRatio;
  // El editor reconstruye su HTML; actualizar la referencia cada vez evita que
  // la vista previa intente dibujar sobre un canvas inexistente o desactualizado.
  el.pagePreview = byId("pagePreview");
  const canvas = byId("imageCanvas");
  const redraw = async () => {
    settings.brightness = Number(byId("brightness").value); settings.contrast = Number(byId("contrast").value); settings.crop = Number(byId("crop").value); settings.filter = byId("imageFilter").value; settings.cropRatio = byId("cropRatio").value;
    byId("brightnessValue").value = `${settings.brightness}%`; byId("contrastValue").value = `${settings.contrast}%`; byId("cropValue").value = `${settings.crop}%`;
    await drawEditedImage(file, settings, canvas); await renderPagePreview();
  };
  await drawEditedImage(file, settings, canvas); const meta = await loadImage(file); byId("imageMeta").textContent = `${meta.naturalWidth} × ${meta.naturalHeight} px · ${formatSize(file.size)}`;
  ["brightness", "contrast", "crop"].forEach(id => byId(id).addEventListener("input", redraw)); ["imageFilter", "cropRatio"].forEach(id => byId(id).addEventListener("change", redraw));
  byId("rotateLeft").addEventListener("click", () => { settings.rotation = (settings.rotation + 270) % 360; redraw(); }); byId("rotateRight").addEventListener("click", () => { settings.rotation = (settings.rotation + 90) % 360; redraw(); });
  const updateFlipButtons = () => {
    const horizontal = byId("flipX");
    const vertical = byId("flipY");
    horizontal.setAttribute("aria-pressed", String(settings.flipX));
    vertical.setAttribute("aria-pressed", String(settings.flipY));
    horizontal.classList.toggle("active", settings.flipX);
    vertical.classList.toggle("active", settings.flipY);
    horizontal.textContent = settings.flipX ? "↔ Volteo activo" : "Voltear ↔";
    vertical.textContent = settings.flipY ? "↕ Volteo activo" : "Voltear ↕";
  };
  byId("flipX").onclick = async event => {
    event.preventDefault();
    settings.flipX = !settings.flipX;
    updateFlipButtons();
    await redraw();
  };
  byId("flipY").onclick = async event => {
    event.preventDefault();
    settings.flipY = !settings.flipY;
    updateFlipButtons();
    await redraw();
  };
  updateFlipButtons();
  byId("resetImage").addEventListener("click", () => { Object.assign(settings, { rotation: 0, brightness: 100, contrast: 100, crop: 0, cropRatio: "free", filter: "none", flipX: false, flipY: false }); renderEditor(); });
  const optionMap = { pageSize: "pageSize", pageOrientation: "orientation", imageFit: "fit", perPage: "perPage", pageBackground: "background", pdfFilename: "filename" };
  Object.entries(optionMap).forEach(([id, key]) => byId(id).addEventListener("change", async () => { state.pageOptions[key] = byId(id).value; await renderPagePreview(); }));
  const marginInputs = { marginTop: "top", marginRight: "right", marginBottom: "bottom", marginLeft: "left" };
  Object.entries(marginInputs).forEach(([id, side]) => byId(id).addEventListener("input", async () => {
    const value = Number(byId(id).value);
    state.pageOptions.margins[side] = Number.isFinite(value) ? Math.min(100, Math.max(0, value)) : 0;
    await renderPagePreview();
  }));
  byId("sameMargins").addEventListener("click", async () => {
    const value = Math.min(100, Math.max(0, Number(byId("marginTop").value) || 0));
    Object.keys(state.pageOptions.margins).forEach(side => state.pageOptions.margins[side] = value);
    Object.keys(marginInputs).forEach(id => byId(id).value = value);
    await renderPagePreview();
  });
  await renderPagePreview();
}
async function imagesToPdf() {
  const { PDFDocument } = window.PDFLib; const pdf = await PDFDocument.create(); const perPage = Number(state.pageOptions.perPage); const margins = Object.fromEntries(Object.entries(state.pageOptions.margins).map(([side, value]) => [side, Number(value) * 72 / 25.4]));
  const processed = [];
  for (let i = 0; i < state.files.length; i++) { setStatus(`Preparando imagen ${i + 1} de ${state.files.length}…`); const result = await makeProcessedImage(state.files[i]); processed.push({ image: await pdf.embedPng(result.bytes), width: result.width, height: result.height }); }
  for (let start = 0; start < processed.length; start += perPage) {
    const batch = processed.slice(start, start + perPage); const first = batch[0]; const [width, height] = pageDimensions(first.width, first.height); const page = pdf.addPage([width, height]); page.drawRectangle({ x: 0, y: 0, width, height, color: window.PDFLib.rgb(...hexToRgb(state.pageOptions.background)) });
    const cols = perPage === 1 ? 1 : perPage === 2 ? 1 : 2; const rows = Math.ceil(perPage / cols); const cellW = (width - margins.left - margins.right) / cols; const cellH = (height - margins.top - margins.bottom) / rows;
    batch.forEach((item, index) => { const col = index % cols; const row = Math.floor(index / cols); const availW = cellW - (perPage === 1 ? 0 : 12); const availH = cellH - (perPage === 1 ? 0 : 12); const scale = state.pageOptions.fit === "cover" ? Math.max(availW / item.width, availH / item.height) : Math.min(availW / item.width, availH / item.height); const drawW = item.width * scale, drawH = item.height * scale; const x = margins.left + col * cellW + (cellW - drawW) / 2; const yTop = height - margins.top - row * cellH; const y = yTop - (cellH + drawH) / 2; page.drawImage(item.image, { x, y, width: drawW, height: drawH }); });
  }
  const output = await pdf.save(); const filename = `${safeFilename(state.pageOptions.filename || "NexoDocs-imagenes")}.pdf`; downloadBlob(new Blob([output], { type: "application/pdf" }), filename);
}
function hexToRgb(hex) { const value = hex.replace("#", ""); return [0, 2, 4].map(index => parseInt(value.slice(index, index + 2), 16) / 255); }
async function mergePdfs() {
  const { PDFDocument } = window.PDFLib; const merged = await PDFDocument.create();
  let totalPages = 0;
  if (state.customPages) {
    if (!state.pageOrder.length) throw new Error("Seleccioná al menos una página para crear el PDF.");
    const sources = new Map();
    for (const item of state.pageOrder) {
      let source = sources.get(item.key);
      if (!source) {
        const file = state.files.find(f => fileKey(f) === item.key);
        if (!file) continue;
        source = await PDFDocument.load(await file.arrayBuffer());
        sources.set(item.key, source);
      }
      const pages = await merged.copyPages(source, [item.page - 1]);
      merged.addPage(pages[0]); totalPages++;
      setStatus(`Incorporando página ${item.page} de ${item.fileName}…`);
    }
  } else {
    for (const file of state.files) {
      const source = await PDFDocument.load(await file.arrayBuffer());
      const indices = source.getPageIndices(); totalPages += indices.length;
      setStatus(`Incorporando ${file.name}…`);
      const pages = await merged.copyPages(source, indices);
      pages.forEach(page => merged.addPage(page));
    }
  }
  if (!totalPages) throw new Error("No hay páginas para unir.");
  const output = await merged.save();
  const filename = state.customPages ? "NexoDocs-PDF-personalizado.pdf" : state.files.length === 2 ? `${safeFilename(state.files[0].name)}-unido.pdf` : "NexoDocs-PDF-unidos.pdf";
  downloadBlob(new Blob([output], { type: "application/pdf" }), filename);
}
async function processFiles() {
  if (state.busy || !state.files.length) return;
  if (state.mode === "unir" && state.files.length < 2 && !state.customPages) { setStatus("Agregá al menos dos archivos PDF para unirlos.", "error"); return; }
  if (!window.PDFLib?.PDFDocument) { setStatus("No se pudo cargar pdf-lib. Revisá tu conexión e intentá nuevamente.", "error"); return; }
  state.busy = true; state.completed = false; updateList(); el.process.textContent = "Procesando…";
  try { if (state.mode === "jpgpdf") await imagesToPdf(); else await mergePdfs(); state.completed = true; setStatus("✓ Operación completada. El archivo se descargó en tu dispositivo.", "success"); }
  catch (error) { console.error("Error en herramienta PDF:", error); setStatus(`No se pudo procesar el archivo. Verificá que no esté dañado o protegido. (${error?.message || "Error desconocido"})`, "error"); }
  finally { state.busy = false; updateList(); }
}
function setMode(mode) {
  state.mode = mode === "unir" ? "unir" : "jpgpdf"; state.files = []; state.completed = false; state.renderDocs.clear(); state.previewFile = null; if (el.mergeModal) el.mergeModal.hidden = true; state.loadingPages = false; state.selectedImage = 0; state.selected.clear(); state.customPages = false; state.pageOrder = []; state.pageOrderInitialized = false; state.hiddenPages = new Set(); state.pageHistory = [];
  const config = getConfig(state.mode); el.title.textContent = config.title; el.description.textContent = config.description; el.dropTitle.textContent = config.empty; el.dropHint.textContent = "O arrastrá tus archivos hasta acá."; el.input.accept = config.accept; el.input.multiple = config.multiple;
  if (el.editor) el.editor.hidden = state.mode !== "jpgpdf"; const orderHelp = byId("pdfOrderHelp"); if (orderHelp) orderHelp.hidden = state.mode !== "unir"; setStatus("Tus archivos se procesan localmente en este dispositivo."); updateList();
}
export function iniciarHerramientasPdf(mode) {
  if (!el.input) {
    el.input = byId("pdfFiles"); el.zone = byId("pdfDropzone"); el.title = byId("pdfToolTitle"); el.description = byId("pdfToolDescription"); el.dropTitle = byId("pdfDropTitle"); el.dropHint = byId("pdfDropHint"); el.count = byId("pdfFileCount"); el.list = byId("pdfFileList"); el.clear = byId("pdfClear"); el.process = byId("pdfProcess"); el.status = byId("pdfStatus"); el.summaryCount = byId("pdfSummaryCount"); el.summarySize = byId("pdfSummarySize");
    el.steps = byId("pdfToolSteps"); el.customToggle = byId("pdfCustomToggle"); el.customPanel = byId("pdfCustomPanel"); el.customPageGrid = byId("pdfCustomPageGrid"); el.pageQueue = byId("pdfPageQueue"); el.pageQueueCount = byId("pdfPageQueueCount");
    el.pageSelectAll = byId("pdfSelectAllPages"); el.pageClearSelection = byId("pdfClearPageSelection"); el.pageDelete = byId("pdfDeleteUnselectedPages"); el.pageUndo = byId("pdfUndoPageChange");
    el.customToggle?.addEventListener("click", toggleCustomPages);
    el.pageSelectAll?.addEventListener("click", selectAllPages);
    el.pageClearSelection?.addEventListener("click", clearPageSelection);
    el.pageDelete?.addEventListener("click", deleteUnselectedPages);
    el.pageUndo?.addEventListener("click", undoPageChange);
    ensureMergeModal(); ensureEditor(); el.input.addEventListener("change", () => addFiles(el.input.files));
    el.clear.addEventListener("click", () => { state.files = []; state.completed = false; state.renderDocs.clear(); state.previewFile = null; state.selected.clear(); state.selectedImage = 0; state.pageOrder = []; state.pageOrderInitialized = false; state.hiddenPages = new Set(); state.pageHistory = []; updateList(); setStatus("Selección vaciada."); }); el.process.addEventListener("click", processFiles);
    ["dragenter", "dragover"].forEach(type => el.zone.addEventListener(type, event => { event.preventDefault(); event.stopPropagation(); el.zone.classList.add("dragging"); }));
    ["dragleave", "drop"].forEach(type => el.zone.addEventListener(type, event => { event.preventDefault(); event.stopPropagation(); el.zone.classList.remove("dragging"); })); el.zone.addEventListener("drop", event => addFiles(event.dataTransfer.files));
  }
  if (mode) setMode(mode);
}
