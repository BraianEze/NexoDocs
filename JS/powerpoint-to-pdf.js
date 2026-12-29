const el = {
  input: document.getElementById("pptxFile"),
  dropzone: document.getElementById("pptxDropzone"),
  info: document.getElementById("pptxFileInfo"),
  fileActions: document.getElementById("pptxFileActions"),
  queue: document.getElementById("pptxQueue"),
  replace: document.getElementById("pptxReplace"),
  remove: document.getElementById("pptxRemove"),
  workspace: document.getElementById("pptxWorkspace"),
  steps: document.getElementById("pptxSteps"),
  summary: document.getElementById("pptxSelectionSummary"),
  slideSelector: document.querySelector(".pptx-slide-selector"),
  slideSelectorTitle: document.getElementById("pptxSlideSelectorTitle"),
  showAllSlides: document.getElementById("pptxShowAllSlides"),
  slideList: document.getElementById("pptxSlideList"),
  preview: document.getElementById("pptxSlidePreview"),
  previousSlide: document.getElementById("pptxPreviousSlide"),
  nextSlide: document.getElementById("pptxNextSlide"),
  slidePosition: document.getElementById("pptxSlidePosition"),
  selectAll: document.getElementById("pptxSelectAll"),
  selectNone: document.getElementById("pptxSelectNone"),
  pageSize: document.getElementById("pptxPageSize"),
  orientation: document.getElementById("pptxOrientation"),
  margins: document.getElementById("pptxMargins"),
  quality: document.getElementById("pptxQuality"),
  pageNumbers: document.getElementById("pptxPageNumbers"),
  cancel: document.getElementById("pptxCancel"),
  convert: document.getElementById("pptxConvert"),
  progress: document.getElementById("pptxProgress"),
  status: document.getElementById("pptxStatus")
};

let presentations = [];
let slides = [];
let selectedSlides = new Set();
let activeSlideKey = null;
let editingPresentationId = null;
let busy = false;
let loading = false;
let cancelRequested = false;
let rendererPromise = null;
let canvasPromise = null;
let previewResizeObserver = null;
let completed = false;
let nextPresentationId = 1;

const PPTX_RENDERER_URL = "https://cdn.jsdelivr.net/npm/@jvmr/pptx-to-html@1.1.3/+esm";
const HTML2CANVAS_URL = "https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js";

function status(message, type = "") {
  el.status.textContent = message;
  el.status.className = `pdf-status ${type}`.trim();
}

function progress(value) {
  el.progress.hidden = value === null;
  if (value !== null) el.progress.value = Math.max(0, Math.min(100, value));
}

function bytesText(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  return `${(bytes / 1024).toFixed(1)} KB`;
}

function updateSteps() {
  const steps = ["Agregá presentaciones", "Ordená y elegí diapositivas", "Generá el PDF combinado"];
  const active = completed ? -1 : busy ? 2 : presentations.length ? 1 : 0;
  el.steps.replaceChildren();
  steps.forEach((label, index) => {
    const item = document.createElement("li");
    item.className = completed || index < active ? "is-complete" : index === active ? "is-current" : "";
    if (index === active) item.setAttribute("aria-current", "step");
    const number = document.createElement("span");
    number.textContent = String(index + 1);
    const text = document.createElement("strong");
    text.textContent = label;
    item.append(number, text);
    el.steps.append(item);
  });
}

function updateControls() {
  const visibleSlides = getVisibleSlides();
  el.convert.disabled = busy || loading || selectedSlides.size === 0;
  el.convert.textContent = busy ? "Generando PDF…" : "Convertir y descargar PDF";
  el.selectAll.disabled = busy || loading || !visibleSlides.length;
  el.selectNone.disabled = busy || loading || !visibleSlides.length;
  const currentSlideIndex = visibleSlides.findIndex(slide => slide.key === activeSlideKey);
  el.previousSlide.disabled = busy || loading || currentSlideIndex <= 0;
  el.nextSlide.disabled = busy || loading || currentSlideIndex < 0 || currentSlideIndex >= visibleSlides.length - 1;
  el.pageSize.disabled = busy;
  el.orientation.disabled = busy || el.pageSize.value === "original";
  el.margins.disabled = busy;
  el.pageNumbers.disabled = busy;
  el.quality.disabled = busy;
  el.replace.disabled = busy || loading;
  el.remove.disabled = busy || loading || !presentations.length;
  el.showAllSlides.hidden = editingPresentationId === null;
  for (const control of el.slideList.querySelectorAll("input[type=checkbox],button")) control.disabled = busy || loading;
  for (const control of el.queue.querySelectorAll("button")) control.disabled = busy || loading;
  el.cancel.hidden = !busy;
  const selectedVisible = visibleSlides.filter(slide => selectedSlides.has(slide.key)).length;
  el.summary.textContent = visibleSlides.length
    ? `${selectedVisible} de ${visibleSlides.length} seleccionadas`
    : "";
  updateSteps();
}

function getVisibleSlides() {
  return editingPresentationId === null
    ? slides
    : slides.filter(slide => slide.deck.id === editingPresentationId);
}

async function loadRenderer() {
  if (!rendererPromise) {
    rendererPromise = import(PPTX_RENDERER_URL).then(module => {
      if (typeof module.pptxToHtml !== "function") throw new Error("No se encontró el conversor de presentaciones.");
      return module.pptxToHtml;
    }).catch(error => {
      rendererPromise = null;
      throw error;
    });
  }
  return rendererPromise;
}

async function loadHtml2Canvas() {
  if (window.html2canvas) return window.html2canvas;
  if (!canvasPromise) {
    canvasPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = HTML2CANVAS_URL;
      script.async = true;
      script.onload = () => window.html2canvas
        ? resolve(window.html2canvas)
        : reject(new Error("No se pudo iniciar el generador de imágenes."));
      script.onerror = () => reject(new Error("No se pudo cargar el generador visual. Revisá tu conexión e intentá nuevamente."));
      document.head.append(script);
    }).catch(error => {
      canvasPromise = null;
      throw error;
    });
  }
  return canvasPromise;
}

async function readSlideSize(buffer) {
  if (!window.JSZip?.loadAsync) return { width: 960, height: 540 };
  try {
    const zip = await window.JSZip.loadAsync(buffer);
    const presentation = await zip.file("ppt/presentation.xml")?.async("string");
    if (!presentation) return { width: 960, height: 540 };
    const tag = presentation.match(/<(?:[\w.-]+:)?sldSz\b[^>]*>/i)?.[0];
    if (!tag) return { width: 960, height: 540 };
    const cx = Number(tag.match(/\bcx=["'](\d+)["']/i)?.[1]);
    const cy = Number(tag.match(/\bcy=["'](\d+)["']/i)?.[1]);
    if (!Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0) return { width: 960, height: 540 };
    return { width: cx / 12700, height: cy / 12700 };
  } catch (error) {
    console.warn("No se pudo leer el tamaño original de la diapositiva:", error);
    return { width: 960, height: 540 };
  }
}

function slideHtmlConfig(size = { width: 960, height: 540 }) {
  const width = 1280;
  const height = Math.max(480, Math.round(width * size.height / size.width));
  return { width, height, scaleToFit: true, letterbox: true };
}

function makeSafeSlide(html) {
  const template = document.createElement("template");
  template.innerHTML = html;
  for (const element of template.content.querySelectorAll("script,iframe,object,embed,applet")) element.remove();
  for (const element of template.content.querySelectorAll("*")) {
    for (const attribute of [...element.attributes]) {
      const name = attribute.name.toLowerCase();
      const value = attribute.value.trim();
      if (name.startsWith("on")) element.removeAttribute(attribute.name);
      else if (["href", "xlink:href", "src"].includes(name) && /^\s*javascript:/i.test(value)) element.removeAttribute(attribute.name);
      else if (name === "style" && /(?:javascript\s*:|expression\s*\()/i.test(value)) element.removeAttribute(attribute.name);
    }
  }
  return template.content;
}

function fitSlidePreview() {
  const stage = el.preview.querySelector(".pptx-slide-stage");
  if (!stage) return;
  const current = slides.find(slide => slide.key === activeSlideKey);
  if (!current) return;
  const config = slideHtmlConfig(current.deck.slideSizePt);
  const scale = Math.min(1, el.preview.clientWidth / 1280);
  stage.style.transform = `translateX(-50%) scale(${scale})`;
  el.preview.style.height = `${Math.round(config.height * scale)}px`;
}

function showSlide(index, scrollToPreview = false) {
  const visibleSlides = getVisibleSlides();
  const current = visibleSlides[index];
  if (!current) return;
  activeSlideKey = current.key;
  const config = slideHtmlConfig(current.deck.slideSizePt);
  el.preview.replaceChildren();
  const stage = document.createElement("div");
  stage.className = "pptx-slide-stage";
  stage.style.width = `${config.width}px`;
  stage.style.height = `${config.height}px`;
  const content = document.createElement("div");
  content.className = "pptx-slide-render";
  content.style.width = `${config.width}px`;
  content.style.height = `${config.height}px`;
  content.append(makeSafeSlide(current.html));
  stage.append(content);
  el.preview.append(stage);
  fitSlidePreview();
  el.slidePosition.textContent = editingPresentationId === null
    ? `Presentación ${current.deckIndex + 1} de ${presentations.length} · Diapositiva ${current.slideIndex + 1} de ${current.deck.slidesHtml.length}`
    : `${current.deck.file.name} · Diapositiva ${current.slideIndex + 1} de ${current.deck.slidesHtml.length}`;
  el.previousSlide.disabled = busy || loading || index === 0;
  el.nextSlide.disabled = busy || loading || index === visibleSlides.length - 1;
  for (const [slideIndex, row] of [...el.slideList.children].entries()) {
    const active = slideIndex === index;
    row.classList.toggle("is-current", active);
    const button = row.querySelector(".pptx-slide-open");
    if (active) button?.setAttribute("aria-current", "true");
    else button?.removeAttribute("aria-current");
  }
  if (scrollToPreview) el.preview.scrollIntoView({ behavior: "smooth", block: "center" });
}

function rebuildSlides() {
  const previousKey = activeSlideKey;
  slides = presentations.flatMap((deck, deckIndex) => deck.slidesHtml.map((html, slideIndex) => ({
    key: `${deck.id}:${slideIndex}`,
    html,
    deck,
    deckIndex,
    slideIndex
  })));
  activeSlideKey = slides.some(slide => slide.key === previousKey) ? previousKey : slides[0]?.key || null;
}

function updateFileInfo() {
  const totalBytes = presentations.reduce((sum, deck) => sum + deck.file.size, 0);
  const totalSlides = presentations.reduce((sum, deck) => sum + deck.slidesHtml.length, 0);
  el.info.textContent = `${presentations.length} presentaciones · ${totalSlides} diapositivas · ${bytesText(totalBytes)}`;
  el.info.hidden = presentations.length === 0;
  el.fileActions.hidden = presentations.length === 0;
  el.workspace.hidden = presentations.length === 0;
}

function renderQueue() {
  el.queue.replaceChildren();
  presentations.forEach((deck, index) => {
    const item = document.createElement("div");
    item.className = "pptx-queue-item";
    const name = document.createElement("div");
    name.className = "pptx-queue-name";
    const title = document.createElement("strong");
    title.textContent = deck.file.name;
    const meta = document.createElement("small");
    meta.textContent = `${deck.slidesHtml.length} diapositivas · ${bytesText(deck.file.size)}`;
    name.append(title, meta);
    const actions = document.createElement("div");
    actions.className = "pptx-queue-actions";
    const edit = document.createElement("button");
    edit.type = "button";
    edit.className = "btn btn-light pptx-queue-edit";
    edit.textContent = "Editar diapositivas";
    edit.setAttribute("aria-label", `Editar diapositivas de ${deck.file.name}`);
    edit.disabled = busy || loading;
    edit.addEventListener("click", () => editPresentation(deck.id));
    const moveUp = document.createElement("button");
    moveUp.type = "button";
    moveUp.className = "btn btn-light";
    moveUp.textContent = "↑";
    moveUp.setAttribute("aria-label", `Mover ${deck.file.name} hacia arriba`);
    moveUp.disabled = index === 0 || busy || loading;
    moveUp.addEventListener("click", () => movePresentation(index, -1));
    const moveDown = document.createElement("button");
    moveDown.type = "button";
    moveDown.className = "btn btn-light";
    moveDown.textContent = "↓";
    moveDown.setAttribute("aria-label", `Mover ${deck.file.name} hacia abajo`);
    moveDown.disabled = index === presentations.length - 1 || busy || loading;
    moveDown.addEventListener("click", () => movePresentation(index, 1));
    const remove = document.createElement("button");
    remove.type = "button";
    remove.className = "btn btn-light";
    remove.textContent = "Quitar";
    remove.setAttribute("aria-label", `Quitar ${deck.file.name}`);
    remove.disabled = busy || loading;
    remove.addEventListener("click", () => removePresentation(deck.id));
    actions.append(edit, moveUp, moveDown, remove);
    item.append(name, actions);
    el.queue.append(item);
  });
}

function renderSlideChoices() {
  el.slideList.replaceChildren();
  const visibleSlides = getVisibleSlides();
  el.slideSelectorTitle.textContent = editingPresentationId === null
    ? "Elegir diapositivas"
    : `Editar: ${presentations.find(deck => deck.id === editingPresentationId)?.file.name || "presentación"}`;
  visibleSlides.forEach((slide, index) => {
    const row = document.createElement("div");
    row.className = "pptx-slide-choice";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = selectedSlides.has(slide.key);
    checkbox.setAttribute("aria-label", `Incluir ${slide.deck.file.name}, diapositiva ${slide.slideIndex + 1}, en el PDF`);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) selectedSlides.add(slide.key);
      else selectedSlides.delete(slide.key);
      completed = false;
      updateControls();
    });
    const openButton = document.createElement("button");
    openButton.type = "button";
    openButton.className = "pptx-slide-open";
    openButton.textContent = `${slide.deck.file.name} · diapositiva ${slide.slideIndex + 1}`;
    openButton.setAttribute("aria-label", `Ver ${slide.deck.file.name}, diapositiva ${slide.slideIndex + 1}`);
    openButton.addEventListener("click", () => showSlide(index, true));
    row.append(checkbox, openButton);
    el.slideList.append(row);
  });
  if (visibleSlides.length) showSlide(visibleSlides.findIndex(slide => slide.key === activeSlideKey));
  updateControls();
}

function editPresentation(id) {
  const deck = presentations.find(item => item.id === id);
  if (!deck || busy || loading) return;
  completed = false;
  editingPresentationId = id;
  activeSlideKey = `${id}:0`;
  el.slideSelector.open = true;
  renderSlideChoices();
  el.slideSelector.scrollIntoView({ behavior: "smooth", block: "start" });
}

function showAllSlides() {
  completed = false;
  editingPresentationId = null;
  renderSlideChoices();
}

async function addFiles(fileList) {
  const files = [...fileList];
  if (!files.length || busy || loading) return;
  loading = true;
  completed = false;
  progress(2);
  status(`Preparando ${files.length} archivo(s)…`);
  updateControls();
  const skipped = [];
  let added = 0;
  try {
    const pptxToHtml = await loadRenderer();
    for (const [index, file] of files.entries()) {
      if (!/\.pptx$/i.test(file.name) || !file.size) {
        skipped.push(`${file.name}: formato no válido o archivo vacío`);
        continue;
      }
      try {
        status(`Leyendo ${index + 1} de ${files.length}: ${file.name}`);
        const buffer = await file.arrayBuffer();
        const size = await readSlideSize(buffer);
        const deckSlides = await pptxToHtml(buffer, slideHtmlConfig(size));
        if (!deckSlides.length) throw new Error("no contiene diapositivas");
        const deck = { id: nextPresentationId++, file, slideSizePt: size, slidesHtml: deckSlides };
        presentations.push(deck);
        for (let slideIndex = 0; slideIndex < deckSlides.length; slideIndex += 1) {
          selectedSlides.add(`${deck.id}:${slideIndex}`);
        }
        added += 1;
      } catch (error) {
        skipped.push(`${file.name}: ${error?.message || "no se pudo leer"}`);
      }
      progress(5 + ((index + 1) / files.length) * 75);
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    rebuildSlides();
    renderQueue();
    renderSlideChoices();
    updateFileInfo();
    if (added) {
      status(skipped.length
        ? `Se agregaron ${added} presentación(es). ${skipped.length} archivo(s) no se pudieron cargar.`
        : `Se agregaron ${added} presentación(es). Podés moverlas para definir el orden del PDF.`, skipped.length ? "error" : "success");
    } else if (skipped.length) {
      status(`No se agregó ningún archivo. ${skipped.join("; ")}`, "error");
    }
    progress(100);
  } catch (error) {
    console.error("Error al cargar presentaciones:", error);
    status(`No se pudo cargar el lector de PowerPoint: ${error?.message || "revisá tu conexión"}`, "error");
  } finally {
    loading = false;
    progress(null);
    el.input.value = "";
    updateControls();
  }
}

function movePresentation(index, direction) {
  const target = index + direction;
  if (busy || loading || target < 0 || target >= presentations.length) return;
  completed = false;
  [presentations[index], presentations[target]] = [presentations[target], presentations[index]];
  rebuildSlides();
  renderQueue();
  renderSlideChoices();
}

function removePresentation(id) {
  if (busy || loading) return;
  completed = false;
  const removed = presentations.find(deck => deck.id === id);
  presentations = presentations.filter(deck => deck.id !== id);
  if (removed) {
    for (let index = 0; index < removed.slidesHtml.length; index += 1) selectedSlides.delete(`${removed.id}:${index}`);
  }
  if (editingPresentationId === id) editingPresentationId = null;
  rebuildSlides();
  renderQueue();
  renderSlideChoices();
  updateFileInfo();
  status(presentations.length ? "Presentación quitada de la cola." : "Agregá una o más presentaciones de PowerPoint.");
  updateControls();
}

function removeAllFiles() {
  if (busy || loading) return;
  presentations = [];
  slides = [];
  selectedSlides.clear();
  activeSlideKey = null;
  editingPresentationId = null;
  completed = false;
  el.input.value = "";
  updateFileInfo();
  renderQueue();
  el.slideList.replaceChildren();
  el.preview.replaceChildren();
  status("Agregá una o más presentaciones de PowerPoint.");
  updateControls();
}

function pageDimensions(size, orientation, slideSize) {
  if (size === "original") return [slideSize.width, slideSize.height];
  const dimensions = size === "letter" ? [612, 792] : [595.28, 841.89];
  if (orientation === "landscape") return [dimensions[1], dimensions[0]];
  if (orientation === "portrait") return dimensions;
  const slideLandscape = slideSize.width >= slideSize.height;
  return slideLandscape ? [dimensions[1], dimensions[0]] : dimensions;
}

function downloadPdf(bytes) {
  const requestedName = presentations.length === 1
    ? presentations[0].file.name.replace(/\.pptx$/i, "").replace(/[\\/:*?"<>|]+/g, "-").trim()
    : "presentaciones-combinadas";
  const baseName = requestedName || "presentacion";
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
  const link = document.createElement("a");
  link.href = url;
  link.download = `${baseName}.pdf`;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function canvasBlob(canvas) {
  const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error("No se pudo rasterizar una diapositiva.")), "image/png"));
  return new Uint8Array(await blob.arrayBuffer());
}

async function convert() {
  if (busy || loading || !presentations.length || !selectedSlides.size) return;
  if (!window.PDFLib?.PDFDocument) {
    status("No se pudo cargar pdf-lib. Revisá tu conexión e intentá nuevamente.", "error");
    return;
  }
  busy = true;
  completed = false;
  cancelRequested = false;
  updateControls();
  progress(2);
  status("Preparando la conversión…");
  try {
    const html2canvas = await loadHtml2Canvas();
    const PDFLib = window.PDFLib;
    const pdf = await PDFLib.PDFDocument.create();
    const font = await pdf.embedFont(PDFLib.StandardFonts.Helvetica);
    const slidesToExport = slides.filter(slide => selectedSlides.has(slide.key));
    const margin = Number(el.margins.value) * 72 / 25.4;
    let rendered = 0;
    for (const current of slidesToExport) {
      if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
      const config = slideHtmlConfig(current.deck.slideSizePt);
      const slide = document.createElement("div");
      slide.className = "pptx-slide-stage";
      slide.style.width = `${config.width}px`;
      slide.style.height = `${config.height}px`;
      slide.append(makeSafeSlide(current.html));
      slide.style.position = "fixed";
      slide.style.left = "-20000px";
      slide.style.top = "0";
      slide.style.transform = "none";
      slide.style.transformOrigin = "top left";
      document.body.append(slide);
      try {
        await document.fonts?.ready;
        await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
        const canvas = await html2canvas(slide, { width: config.width, height: config.height, scale: Number(el.quality.value), backgroundColor: "#ffffff", useCORS: true, allowTaint: false, logging: false });
        const imageBytes = await canvasBlob(canvas);
        canvas.width = 0;
        canvas.height = 0;
        const image = await pdf.embedPng(imageBytes);
        const [pageWidth, pageHeight] = pageDimensions(el.pageSize.value, el.orientation.value, current.deck.slideSizePt);
        const page = pdf.addPage([pageWidth, pageHeight]);
        const availableWidth = Math.max(1, pageWidth - margin * 2);
        const availableHeight = Math.max(1, pageHeight - margin * 2 - (el.pageNumbers.checked ? 18 : 0));
        const scale = Math.min(availableWidth / image.width, availableHeight / image.height);
        const width = image.width * scale;
        const height = image.height * scale;
        page.drawImage(image, { x: (pageWidth - width) / 2, y: margin + (availableHeight - height) / 2, width, height });
        if (el.pageNumbers.checked) page.drawText(`${rendered + 1} / ${slidesToExport.length}`, { x: pageWidth - margin - 48, y: Math.max(4, margin / 2), size: 8, font, color: PDFLib.rgb(0.42, 0.47, 0.54) });
      } finally {
        slide.remove();
      }
      rendered += 1;
      progress(5 + rendered / slidesToExport.length * 85);
      status(`Exportando diapositiva ${rendered} de ${slidesToExport.length}…`);
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
    progress(94);
    status("Generando el PDF…");
    const bytes = await pdf.save();
    if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
    downloadPdf(bytes);
    completed = true;
    progress(100);
    status(`Conversión completada. Se combinaron ${presentations.length} presentación(es) y se exportaron ${slidesToExport.length} diapositiva(s).`, "success");
  } catch (error) {
    if (error?.name === "AbortError") status("Conversión cancelada.");
    else {
      console.error("Error al convertir PowerPoint a PDF:", error);
      status(`No se pudo completar la conversión: ${error?.message || "error desconocido"}`, "error");
    }
  } finally {
    busy = false;
    cancelRequested = false;
    progress(null);
    updateControls();
  }
}

export function iniciarPowerPointAPdf() {
  el.input.addEventListener("change", () => addFiles(el.input.files));
  el.replace.addEventListener("click", () => el.input.click());
  el.remove.addEventListener("click", removeAllFiles);
  el.selectAll.addEventListener("click", () => {
    for (const slide of getVisibleSlides()) selectedSlides.add(slide.key);
    completed = false;
    renderSlideChoices();
  });
  el.selectNone.addEventListener("click", () => {
    for (const slide of getVisibleSlides()) selectedSlides.delete(slide.key);
    completed = false;
    renderSlideChoices();
  });
  el.previousSlide.addEventListener("click", () => showSlide(getVisibleSlides().findIndex(slide => slide.key === activeSlideKey) - 1));
  el.nextSlide.addEventListener("click", () => showSlide(getVisibleSlides().findIndex(slide => slide.key === activeSlideKey) + 1));
  el.showAllSlides.addEventListener("click", showAllSlides);
  document.addEventListener("keydown", event => {
    if (!document.getElementById("powerpointAPdf").classList.contains("active")) return;
    if (event.target?.closest?.("input,select,textarea,button,[contenteditable='true']")) return;
    const visibleSlides = getVisibleSlides();
    const currentSlideIndex = visibleSlides.findIndex(slide => slide.key === activeSlideKey);
    if (event.key === "ArrowLeft" && currentSlideIndex > 0) {
      event.preventDefault();
      showSlide(currentSlideIndex - 1);
    } else if (event.key === "ArrowRight" && currentSlideIndex >= 0 && currentSlideIndex < visibleSlides.length - 1) {
      event.preventDefault();
      showSlide(currentSlideIndex + 1);
    }
  });
  el.convert.addEventListener("click", convert);
  el.cancel.addEventListener("click", () => { cancelRequested = true; status("Cancelando conversión…"); });
  el.dropzone.addEventListener("dragenter", event => { event.preventDefault(); el.dropzone.classList.add("dragging"); });
  el.dropzone.addEventListener("dragover", event => event.preventDefault());
  el.dropzone.addEventListener("dragleave", () => el.dropzone.classList.remove("dragging"));
  el.dropzone.addEventListener("drop", event => {
    event.preventDefault();
    el.dropzone.classList.remove("dragging");
    addFiles(event.dataTransfer.files);
  });
  el.pageSize.addEventListener("change", updateControls);
  if (typeof ResizeObserver !== "undefined") {
    previewResizeObserver = new ResizeObserver(fitSlidePreview);
    previewResizeObserver.observe(el.preview);
  } else window.addEventListener("resize", fitSlidePreview);
  updateControls();
}
