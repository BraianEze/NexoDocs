const el = {
  input: document.getElementById("excelFile"),
  dropzone: document.getElementById("excelDropzone"),
  queuePanel: document.getElementById("excelQueuePanel"),
  fileList: document.getElementById("excelFileList"),
  clearFiles: document.getElementById("excelClearFiles"),
  workbookPanel: document.getElementById("excelWorkbookPanel"),
  sheetList: document.getElementById("excelSheetList"),
  selectionSummary: document.getElementById("excelSelectionSummary"),
  sheetSearch: document.getElementById("excelSheetSearch"),
  previewSheet: document.getElementById("excelPreviewSheet"),
  preview: document.getElementById("excelPreview"),
  selectAll: document.getElementById("excelSelectAll"),
  selectVisible: document.getElementById("excelSelectVisible"),
  selectNone: document.getElementById("excelSelectNone"),
  range: document.getElementById("excelRange"),
  pageSize: document.getElementById("excelPageSize"),
  orientation: document.getElementById("excelOrientation"),
  margins: document.getElementById("excelMargins"),
  fontSize: document.getElementById("excelFontSize"),
  rowsPerPage: document.getElementById("excelRowsPerPage"),
  breakRows: document.getElementById("excelBreakRows"),
  includeTitle: document.getElementById("excelIncludeTitle"),
  useHeader: document.getElementById("excelUseHeader"),
  fitWidth: document.getElementById("excelFitWidth"),
  wrapText: document.getElementById("excelWrapText"),
  repeatHeader: document.getElementById("excelRepeatHeader"),
  gridlines: document.getElementById("excelGridlines"),
  pageNumbers: document.getElementById("excelPageNumbers"),
  resetLayout: document.getElementById("excelResetLayout"),
  resetColumns: document.getElementById("excelResetColumns"),
  columnWidths: document.getElementById("excelColumnWidths"),
  exportQueuePanel: document.getElementById("excelExportQueuePanel"),
  exportQueue: document.getElementById("excelExportQueue"),
  exportQueueCount: document.getElementById("excelExportQueueCount"),
  cancel: document.getElementById("excelCancel"),
  previewPdfButton: document.getElementById("excelPreviewPdfButton"),
  pdfPreviewPanel: document.getElementById("excelPdfPreviewPanel"),
  pdfPreview: document.getElementById("excelPdfPreview"),
  convert: document.getElementById("excelConvert"),
  progress: document.getElementById("excelProgress"),
  status: document.getElementById("excelStatus")
};

let books = [];
let activeBookId = null;
let sheetOrder = [];
let busy = false;
let loading = false;
let cancelRequested = false;
let libraryPromise = null;
let nextBookId = 1;
let previewUrl = null;
const SHEETJS_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
// SheetJS Community Edition v0.20.3 (Apache License 2.0): https://docs.sheetjs.com/docs/miscellany/license/

function setStatus(message, type = "") {
  el.status.textContent = message;
  el.status.className = `pdf-status ${type}`.trim();
}

function setProgress(value) {
  el.progress.hidden = value === null;
  if (value !== null) el.progress.value = Math.max(0, Math.min(100, value));
}

function clearPdfPreview() {
  if (previewUrl) URL.revokeObjectURL(previewUrl);
  previewUrl = null;
  el.pdfPreview.removeAttribute("src");
  el.pdfPreviewPanel.hidden = true;
}

function formatBytes(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  return `${(bytes / 1024).toFixed(1)} KB`;
}

function safeName(name) {
  return name.replace(/\.(xlsx|xls|xlsm|xlsb|csv)$/i, "").replace(/[\\/:*?"<>|]+/g, "-").trim() || "libro";
}

async function ensureSheetJs() {
  if (window.XLSX?.read) return window.XLSX;
  if (!libraryPromise) {
    libraryPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = SHEETJS_URL;
      script.async = true;
      script.onload = () => window.XLSX?.read
        ? resolve(window.XLSX)
        : reject(new Error("El lector de Excel no se inicializó correctamente."));
      script.onerror = () => reject(new Error("No se pudo cargar SheetJS. Revisá tu conexión e intentá nuevamente."));
      document.head.append(script);
    }).catch(error => {
      libraryPromise = null;
      throw error;
    });
  }
  return libraryPromise;
}

function activeBook() {
  return books.find(book => book.id === activeBookId) || null;
}

function getLayout(book, sheetName) {
  if (!book.layouts.has(sheetName)) {
    book.layouts.set(sheetName, {
      range: "", pageSize: "a4", orientation: "auto", margin: 10,
      fontSize: 8, rowsPerPage: 0, fitWidth: true, wrapText: true,
      breakRows: new Set(), includeTitle: false, useHeader: true, repeatHeader: true,
      gridlines: true, pageNumbers: false, columnWidths: new Map()
    });
  }
  return book.layouts.get(sheetName);
}

function currentSheetName() {
  return el.previewSheet.value;
}

function selectedSheetKey(bookId, sheetName) {
  return `${bookId}::${sheetName}`;
}

function reconcileSheetOrder() {
  const wanted = new Set(books.flatMap(book => [...book.selected].map(name => selectedSheetKey(book.id, name))));
  sheetOrder = sheetOrder.filter(item => wanted.has(selectedSheetKey(item.bookId, item.sheetName)));
  for (const book of books) {
    for (const sheetName of book.selected) {
      if (!sheetOrder.some(item => item.bookId === book.id && item.sheetName === sheetName)) {
        sheetOrder.push({ bookId: book.id, sheetName });
      }
    }
  }
}

function updateControls() {
  reconcileSheetOrder();
  const selectedCount = sheetOrder.length;
  el.selectionSummary.textContent = `${activeBook()?.selected.size || 0} de ${activeBook()?.workbook.SheetNames.length || 0} hojas seleccionadas en este libro.`;
  el.convert.disabled = busy || selectedCount === 0;
  el.previewPdfButton.disabled = busy || selectedCount === 0;
  el.selectAll.disabled = busy || !activeBook();
  el.selectVisible.disabled = busy || !activeBook() || !el.sheetList.querySelector(".excel-sheet-option");
  el.selectNone.disabled = busy || !activeBook();
  el.sheetSearch.disabled = busy || !activeBook();
  el.previewSheet.disabled = busy || !activeBook();
  el.clearFiles.disabled = busy || books.length === 0;
  for (const control of [el.range, el.breakRows, el.pageSize, el.orientation, el.margins, el.fontSize, el.rowsPerPage, el.includeTitle, el.useHeader, el.fitWidth, el.wrapText, el.repeatHeader, el.gridlines, el.pageNumbers, el.resetLayout, el.resetColumns]) {
    control.disabled = busy || !activeBook();
  }
  el.repeatHeader.disabled = busy || !activeBook() || !el.useHeader.checked;
  el.cancel.hidden = !busy;
  el.convert.textContent = busy ? "Exportando PDF…" : "Convertir y descargar PDF";
  for (const input of el.sheetList.querySelectorAll("input[type=checkbox]")) input.disabled = busy;
  renderExportQueue();
}

function columnLetter(column, XLSX) {
  return XLSX.utils.encode_col(column);
}

function getDeclaredRange(book, sheetName) {
  const sheet = book.workbook.Sheets[sheetName];
  if (!sheet?.["!ref"]) return null;
  try { return book.XLSX.utils.decode_range(sheet["!ref"]); }
  catch { return null; }
}

function getEffectiveRange(book, sheetName, layout = getLayout(book, sheetName)) {
  if (!layout.range.trim()) return getDeclaredRange(book, sheetName);
  try {
    const range = book.XLSX.utils.decode_range(layout.range.trim().replace(/\$/g, ""));
    return range.e.r >= range.s.r && range.e.c >= range.s.c ? range : null;
  }
  catch { return null; }
}

function cellDisplay(book, sheetName, row, column) {
  const sheet = book.workbook.Sheets[sheetName];
  const cell = sheet[book.XLSX.utils.encode_cell({ r: row, c: column })];
  if (!cell) return "";
  try {
    if (cell.w !== undefined && cell.w !== null) return String(cell.w);
    if (cell.v !== undefined && cell.v !== null) return book.XLSX.utils.format_cell(cell);
    if (cell.f) return `=${cell.f}`;
  } catch (error) {
    console.warn("No se pudo formatear una celda de Excel:", error);
    return cell.v === undefined || cell.v === null ? "" : String(cell.v);
  }
  return "";
}

function nonEmptyCoordinates(book, sheetName, range) {
  if (!range) return { rows: [], columns: [] };
  const sheet = book.workbook.Sheets[sheetName];
  const rows = new Set();
  const columns = new Set();
  for (const address of Object.keys(sheet)) {
    if (address.startsWith("!")) continue;
    let point;
    try { point = book.XLSX.utils.decode_cell(address); }
    catch { continue; }
    if (point.r < range.s.r || point.r > range.e.r || point.c < range.s.c || point.c > range.e.c) continue;
    const cell = sheet[address];
    if ((cell?.v === undefined || cell.v === null || cell.v === "") && !cell?.f) continue;
    rows.add(point.r);
    columns.add(point.c);
  }
  return { rows: [...rows].sort((a, b) => a - b), columns: [...columns].sort((a, b) => a - b) };
}

function getAutoColumnWidth(book, sheetName, column, range) {
  const sheet = book.workbook.Sheets[sheetName];
  const descriptor = sheet["!cols"]?.[column];
  if (descriptor?.wpx) return Math.max(30, Math.min(240, descriptor.wpx * 0.75));
  if (descriptor?.wch) return Math.max(30, Math.min(240, (descriptor.wch * 7 + 5) * 0.75));
  let longest = 7;
  for (let row = range.s.r; row <= Math.min(range.e.r, range.s.r + 79); row += 1) {
    longest = Math.max(longest, cellDisplay(book, sheetName, row, column).length);
  }
  return Math.max(42, Math.min(170, longest * 4.1 + 16));
}

function renderPreview() {
  const book = activeBook();
  const sheetName = currentSheetName();
  if (!book || !sheetName) return;
  const range = getEffectiveRange(book, sheetName);
  el.preview.replaceChildren();
  if (!range) {
    el.preview.textContent = "El rango indicado no es válido o la hoja no contiene celdas.";
    return;
  }
  const table = document.createElement("table");
  const maxRow = Math.min(range.e.r, range.s.r + 11);
  const maxColumn = Math.min(range.e.c, range.s.c + 7);
  for (let row = range.s.r; row <= maxRow; row += 1) {
    const tr = document.createElement("tr");
    for (let column = range.s.c; column <= maxColumn; column += 1) {
      const cell = document.createElement(row === range.s.r ? "th" : "td");
      cell.textContent = cellDisplay(book, sheetName, row, column);
      tr.append(cell);
    }
    table.append(tr);
  }
  el.preview.append(table);
  const rowCount = range.e.r - range.s.r + 1;
  const columnCount = range.e.c - range.s.c + 1;
  if (rowCount > maxRow - range.s.r + 1 || columnCount > maxColumn - range.s.c + 1) {
    const hint = document.createElement("small");
    hint.className = "excel-preview-hint";
    hint.textContent = `Vista parcial: ${rowCount} filas × ${columnCount} columnas.`;
    el.preview.append(hint);
  }
}

function loadLayoutControls() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  const layout = getLayout(book, name);
  el.range.value = layout.range;
  el.pageSize.value = layout.pageSize;
  el.orientation.value = layout.orientation;
  el.margins.value = String(layout.margin);
  el.fontSize.value = String(layout.fontSize);
  el.rowsPerPage.value = String(layout.rowsPerPage);
  el.breakRows.value = [...layout.breakRows].sort((a, b) => a - b).join(", ");
  el.includeTitle.checked = layout.includeTitle;
  el.useHeader.checked = layout.useHeader;
  el.fitWidth.checked = layout.fitWidth;
  el.wrapText.checked = layout.wrapText;
  el.repeatHeader.checked = layout.repeatHeader;
  el.gridlines.checked = layout.gridlines;
  el.pageNumbers.checked = layout.pageNumbers;
  renderColumnEditors();
}

function renderColumnEditors() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  const layout = getLayout(book, name);
  const range = getEffectiveRange(book, name, layout);
  el.columnWidths.replaceChildren();
  if (!range) return;
  const maxColumns = Math.min(range.e.c - range.s.c + 1, 40);
  for (let offset = 0; offset < maxColumns; offset += 1) {
    const column = range.s.c + offset;
    const wrap = document.createElement("label");
    wrap.className = "excel-column-width-item";
    const title = document.createElement("span");
    title.textContent = columnLetter(column, book.XLSX);
    const input = document.createElement("input");
    input.type = "number";
    input.min = "10";
    input.max = "120";
    input.step = "1";
    input.setAttribute("aria-label", `Ancho en milímetros de la columna ${title.textContent}`);
    const autoPoints = getAutoColumnWidth(book, name, column, range);
    input.value = String(Math.round((layout.columnWidths.get(column) ?? autoPoints) * 25.4 / 72));
    input.addEventListener("change", () => {
      const mm = Number(input.value);
      if (!Number.isFinite(mm) || mm < 10 || mm > 120) return;
      layout.columnWidths.set(column, mm * 72 / 25.4);
      el.fitWidth.checked = false;
      layout.fitWidth = false;
      clearPdfPreview();
    });
    wrap.append(title, input);
    el.columnWidths.append(wrap);
  }
  if (range.e.c - range.s.c + 1 > maxColumns) {
    const hint = document.createElement("small");
    hint.textContent = `Se muestran las primeras ${maxColumns} columnas para mantener esta configuración manejable.`;
    el.columnWidths.append(hint);
  }
}

function renderSheets() {
  const book = activeBook();
  const previousPreviewSheet = el.previewSheet.value;
  el.sheetList.replaceChildren();
  el.previewSheet.replaceChildren();
  if (!book) return;
  const search = el.sheetSearch.value.trim().toLocaleLowerCase();
  for (const name of book.workbook.SheetNames) {
    const option = document.createElement("option");
    option.value = name;
    option.textContent = name;
    el.previewSheet.append(option);
    if (search && !name.toLocaleLowerCase().includes(search)) continue;
    const label = document.createElement("label");
    label.className = "excel-sheet-option";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = book.selected.has(name);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) book.selected.add(name);
      else book.selected.delete(name);
      clearPdfPreview();
      renderFileQueue();
      updateControls();
    });
    const title = document.createElement("span");
    title.textContent = name;
    label.append(checkbox, title);
    el.sheetList.append(label);
  }
  if (book.workbook.SheetNames.includes(previousPreviewSheet)) el.previewSheet.value = previousPreviewSheet;
  if (search && !el.sheetList.querySelector(".excel-sheet-option")) el.sheetList.textContent = "No hay hojas que coincidan con la búsqueda.";
  renderPreview();
  loadLayoutControls();
  updateControls();
}

function renderFileQueue() {
  el.fileList.replaceChildren();
  for (const book of books) {
    const item = document.createElement("div");
    item.className = "excel-file-item";
    item.classList.toggle("active", book.id === activeBookId);
    item.dataset.bookId = String(book.id);
    const details = document.createElement("button");
    details.type = "button";
    details.className = `excel-file-details${book.id === activeBookId ? " active" : ""}`;
    details.disabled = busy;
    const name = document.createElement("strong");
    name.textContent = book.file.name;
    const meta = document.createElement("small");
    meta.textContent = `${formatBytes(book.file.size)} · ${book.workbook.SheetNames.length} hojas · ${book.selected.size} seleccionadas`;
    details.append(name, meta);
    details.addEventListener("click", () => {
      activeBookId = book.id;
      renderSheets();
      renderFileQueue();
    });
    const actions = document.createElement("div");
    actions.className = "excel-file-actions";
    const remove = document.createElement("button");
    remove.type = "button";
    remove.className = "btn btn-light excel-order-button";
    remove.textContent = "×";
    remove.setAttribute("aria-label", `Quitar ${book.file.name}`);
    remove.disabled = busy;
    remove.addEventListener("click", () => removeBook(book.id));
    actions.append(remove);
    item.append(details, actions);
    el.fileList.append(item);
  }
  el.queuePanel.hidden = books.length === 0;
}

function renderExportQueue() {
  el.exportQueue.replaceChildren();
  el.exportQueuePanel.hidden = sheetOrder.length === 0;
  el.exportQueueCount.textContent = `${sheetOrder.length} hoja(s)`;
  sheetOrder.forEach((entry, index) => {
    const book = books.find(item => item.id === entry.bookId);
    if (!book) return;
    const item = document.createElement("li");
    item.className = "excel-export-item";
    const label = document.createElement("span");
    label.textContent = `${book.file.name} — ${entry.sheetName}`;
    const controls = document.createElement("span");
    controls.className = "excel-export-order-actions";
    for (const [text, delta] of [["↑", -1], ["↓", 1], ["Quitar", 0]]) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "btn btn-light";
      button.textContent = text;
      button.disabled = busy || (delta !== 0 && (index + delta < 0 || index + delta >= sheetOrder.length));
      button.setAttribute("aria-label", delta === 0 ? `Quitar hoja ${entry.sheetName} de la exportación` : `${text} hoja ${entry.sheetName}`);
      button.addEventListener("click", () => {
        if (delta === 0) {
          books.find(itemBook => itemBook.id === entry.bookId)?.selected.delete(entry.sheetName);
          clearPdfPreview();
          renderSheets();
          return;
        }
        [sheetOrder[index], sheetOrder[index + delta]] = [sheetOrder[index + delta], sheetOrder[index]];
        clearPdfPreview();
        renderExportQueue();
      });
      controls.append(button);
    }
    item.append(label, controls);
    el.exportQueue.append(item);
  });
}

async function addFiles(files) {
  const candidates = [...files];
  if (!candidates.length || busy) return;
  if (loading) {
    el.input.value = "";
    setStatus("Esperá a que termine de cargarse el lote actual de archivos.", "error");
    return;
  }
  const accepted = candidates.filter(file => /\.(xlsx|xls|xlsm|xlsb|csv)$/i.test(file.name) && file.size > 0);
  const rejected = candidates.length - accepted.length;
  if (rejected) setStatus(`${rejected} archivo(s) se omitieron: el formato no está admitido o están vacíos.`, "error");
  if (!accepted.length) {
    el.input.value = "";
    if (!rejected) setStatus("Seleccioná archivos XLSX, XLS, XLSM, XLSB o CSV.", "error");
    return;
  }
  loading = true;
  try {
    clearPdfPreview();
    const XLSX = await ensureSheetJs();
    for (const file of accepted) {
      setStatus(`Abriendo ${file.name}…`);
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: "array", cellDates: true, cellNF: true });
      if (!workbook.SheetNames.length) throw new Error(`${file.name}: no contiene hojas para exportar.`);
      const book = { id: nextBookId++, file, workbook, XLSX, selected: new Set(), layouts: new Map() };
      books.push(book);
      if (activeBookId === null) activeBookId = book.id;
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    renderFileQueue();
    el.workbookPanel.hidden = false;
    renderSheets();
    setStatus(`${accepted.length} libro(s) cargado(s). Elegí las hojas que querés incluir.`, "success");
  } catch (error) {
    console.error("Error al abrir libros de Excel:", error);
    setStatus(`No se pudo abrir el archivo: ${error?.message || "verificá que no esté dañado o protegido"}`, "error");
  } finally {
    loading = false;
    el.input.value = "";
    setProgress(null);
    if (books.length) {
      renderFileQueue();
      el.workbookPanel.hidden = false;
      renderSheets();
    }
  }
}

function removeBook(id) {
  if (busy || loading) return;
  books = books.filter(book => book.id !== id);
  clearPdfPreview();
  sheetOrder = sheetOrder.filter(entry => entry.bookId !== id);
  if (activeBookId === id) activeBookId = books[0]?.id ?? null;
  el.workbookPanel.hidden = books.length === 0;
  renderFileQueue();
  renderSheets();
  updateControls();
  if (!books.length) setStatus("Esperando libros de Excel.");
}

function clearBooks() {
  if (busy || loading) return;
  books = [];
  clearPdfPreview();
  sheetOrder = [];
  activeBookId = null;
  el.workbookPanel.hidden = true;
  el.fileList.replaceChildren();
  el.queuePanel.hidden = true;
  el.exportQueuePanel.hidden = true;
  el.sheetList.replaceChildren();
  el.preview.replaceChildren();
  el.previewSheet.replaceChildren();
  el.columnWidths.replaceChildren();
  setStatus("Esperando libros de Excel.");
  updateControls();
}

function saveLayoutFromControls() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  const layout = getLayout(book, name);
  layout.pageSize = el.pageSize.value;
  layout.orientation = el.orientation.value;
  layout.margin = Number(el.margins.value);
  layout.fontSize = Number(el.fontSize.value);
  layout.rowsPerPage = Math.min(500, Math.max(0, Number(el.rowsPerPage.value) || 0));
  layout.breakRows = new Set(el.breakRows.value.split(/[\s,;]+/).filter(Boolean).map(Number).filter(value => Number.isInteger(value) && value > 0));
  layout.includeTitle = el.includeTitle.checked;
  layout.useHeader = el.useHeader.checked;
  layout.fitWidth = el.fitWidth.checked;
  layout.wrapText = el.wrapText.checked;
  layout.repeatHeader = el.repeatHeader.checked;
  layout.gridlines = el.gridlines.checked;
  layout.pageNumbers = el.pageNumbers.checked;
}

function updateRange() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  const value = el.range.value.trim();
  if (value) {
    try { book.XLSX.utils.decode_range(value.replace(/\$/g, "")); }
    catch {
      setStatus("El rango no tiene un formato válido. Usá por ejemplo A1:H40.", "error");
      return;
    }
  }
  getLayout(book, name).range = value;
  clearPdfPreview();
  renderPreview();
  renderColumnEditors();
  setStatus("Rango de impresión actualizado.", "success");
}

function updateManualBreaks() {
  const raw = el.breakRows.value.trim();
  const values = raw ? raw.split(/[\s,;]+/).filter(Boolean) : [];
  if (values.some(value => !/^\d+$/.test(value) || Number(value) < 1)) {
    setStatus("Los saltos deben ser números de fila positivos separados por coma.", "error");
    return;
  }
  saveLayoutFromControls();
  clearPdfPreview();
  setStatus(values.length ? "Saltos de página actualizados." : "Saltos manuales quitados.", "success");
}

function resetLayout() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  book.layouts.delete(name);
  clearPdfPreview();
  loadLayoutControls();
  renderPreview();
}

function resetColumns() {
  const book = activeBook();
  const name = currentSheetName();
  if (!book || !name) return;
  getLayout(book, name).columnWidths.clear();
  clearPdfPreview();
  el.fitWidth.checked = true;
  getLayout(book, name).fitWidth = true;
  renderColumnEditors();
}

function normalizePdfText(value) {
  const replacements = {
    "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
    "\u2013": "-", "\u2014": "-", "\u2026": "...", "\u2022": "*", "\u20ac": "EUR"
  };
  return String(value ?? "")
    .replace(/[\u2018\u2019\u201c\u201d\u2013\u2014\u2026\u2022\u20ac]/g, character => replacements[character])
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f]/g, " ")
    .replace(/[^\u0000-\u00ff]/g, "?");
}

function wrapCellText(value, font, fontSize, maxWidth, shouldWrap) {
  const text = normalizePdfText(value).replace(/\s+/g, " ").trim();
  if (!text) return [""];
  if (!shouldWrap) {
    if (font.widthOfTextAtSize(text, fontSize) <= maxWidth) return [text];
    let shortened = text;
    while (shortened.length > 1 && font.widthOfTextAtSize(`${shortened}…`, fontSize) > maxWidth) shortened = shortened.slice(0, -1);
    return [`${shortened}…`];
  }
  const lines = [];
  let line = "";
  for (const word of text.split(" ")) {
    let piece = word;
    while (piece && font.widthOfTextAtSize(piece, fontSize) > maxWidth) {
      const splitAt = Math.max(1, Math.floor(piece.length * maxWidth / font.widthOfTextAtSize(piece, fontSize)));
      lines.push(piece.slice(0, splitAt));
      piece = piece.slice(splitAt);
      if (lines.length >= 4) return [`${lines[0]}…`, ...lines.slice(1, 3)];
    }
    const candidate = line ? `${line} ${piece}` : piece;
    if (line && font.widthOfTextAtSize(candidate, fontSize) > maxWidth) {
      lines.push(line);
      line = piece;
      if (lines.length >= 3) return [...lines.slice(0, 2), `${lines[2] || line}…`];
    } else line = candidate;
  }
  if (line) lines.push(line);
  if (lines.length > 3) return [...lines.slice(0, 2), `${lines[2]}…`];
  return lines.length ? lines : [""];
}

function resolvePageSize(size, orientation) {
  const dimensions = size === "letter" ? [612, 792] : [595.28, 841.89];
  return orientation === "landscape" ? [dimensions[1], dimensions[0]] : dimensions;
}

function addPage(pdf, book, sheetName, dimensions, margin, fonts, colors, includeTitle) {
  const page = pdf.addPage(dimensions);
  const [width, height] = dimensions;
  if (includeTitle) {
    page.drawText(normalizePdfText(sheetName), { x: margin, y: height - margin - 13, size: 13, font: fonts.bold, color: colors.text });
    page.drawText(normalizePdfText(book.file.name), { x: margin, y: height - margin - 28, size: 8, font: fonts.regular, color: colors.muted });
  }
  return { page, x: margin, y: height - margin - (includeTitle ? 44 : 0), width, height };
}

function drawRow(page, values, widths, y, height, font, bold, fontSize, colors, header, xStart, gridlines) {
  let x = xStart;
  values.forEach((lines, index) => {
    const width = widths[index];
    if (gridlines) {
      page.drawRectangle({ x, y: y - height, width, height, color: header ? colors.header : colors.white, borderColor: colors.border, borderWidth: 0.4 });
    } else if (header) {
      page.drawRectangle({ x, y: y - height, width, height, color: colors.header });
    }
    const lineHeight = fontSize * 1.18;
    const top = Math.max(3, (height - lines.length * lineHeight) / 2);
    lines.slice(0, 4).forEach((line, lineIndex) => page.drawText(line, {
      x: x + 3, y: y - top - fontSize - lineIndex * lineHeight, size: fontSize,
      font: header ? bold : font, color: colors.text, maxWidth: Math.max(1, width - 6)
    }));
    x += width;
  });
  return y - height;
}

function makeCellLines(book, sheetName, row, columns, widths, font, fontSize, layout) {
  return columns.map((column, index) => wrapCellText(
    cellDisplay(book, sheetName, row, column), font, fontSize, Math.max(8, widths[index] - 8), layout.wrapText
  ));
}

async function exportSheet(pdf, entry, fonts) {
  const book = books.find(item => item.id === entry.bookId);
  if (!book) return;
  const { sheetName } = entry;
  const layout = getLayout(book, sheetName);
  const range = getEffectiveRange(book, sheetName, layout);
  const bounds = nonEmptyCoordinates(book, sheetName, range);
  const margin = layout.margin * 72 / 25.4;
  const orientation = layout.orientation;
  const portrait = resolvePageSize(layout.pageSize, "portrait");
  const initialWidths = bounds.columns.map(column => layout.columnWidths.get(column) ?? getAutoColumnWidth(book, sheetName, column, range));
  const landscape = orientation === "auto" && initialWidths.reduce((sum, width) => sum + width, 0) > portrait[0] - margin * 2;
  const dimensions = resolvePageSize(layout.pageSize, orientation === "auto" ? (landscape ? "landscape" : "portrait") : orientation);
  const availableWidth = dimensions[0] - margin * 2;
  const baseWidths = initialWidths.map(width => Math.min(width, availableWidth));
  const fitScale = layout.fitWidth && baseWidths.length
    ? Math.min(1, availableWidth / baseWidths.reduce((sum, width) => sum + width, 0))
    : 1;
  const automaticSplit = layout.fitWidth && layout.fontSize * fitScale < 7;
  const splitColumns = !layout.fitWidth || automaticSplit;
  const widths = splitColumns ? baseWidths : baseWidths.map(width => width * fitScale);
  const fontSize = layout.fitWidth && !splitColumns ? layout.fontSize * fitScale : layout.fontSize;
  const colors = {
    text: window.PDFLib.rgb(0.12, 0.16, 0.23), muted: window.PDFLib.rgb(0.42, 0.47, 0.54),
    header: window.PDFLib.rgb(0.91, 0.93, 0.97), border: window.PDFLib.rgb(0.78, 0.81, 0.86), white: window.PDFLib.rgb(1, 1, 1)
  };
  if (!range || !bounds.rows.length || !bounds.columns.length) {
    const frame = addPage(pdf, book, sheetName, dimensions, margin, fonts, colors, layout.includeTitle);
    frame.page.drawText("La hoja no contiene datos en el rango seleccionado.", { x: margin, y: frame.y, size: 9, font: fonts.regular, color: colors.muted });
    return false;
  }
  const groups = [];
  let current = [];
  let groupWidth = 0;
  for (let index = 0; index < bounds.columns.length; index += 1) {
    const width = widths[index];
    if (splitColumns && current.length && groupWidth + width > availableWidth) {
      groups.push(current);
      current = [];
      groupWidth = 0;
    }
    current.push(index);
    groupWidth += width;
  }
  if (current.length) groups.push(current);
  const rows = bounds.rows;
  const hasHeader = layout.useHeader && rows.length > 1;
  const headerRow = rows[0];
  const dataRows = hasHeader ? rows.slice(1) : rows;
  const rowLimit = layout.rowsPerPage > 0 ? layout.rowsPerPage : Infinity;
  const rowPad = Math.max(4, fontSize * 0.75);

  for (const group of groups) {
    const columns = group.map(index => bounds.columns[index]);
    const groupWidths = group.map(index => widths[index]);
    let frame = addPage(pdf, book, sheetName, dimensions, margin, fonts, colors, layout.includeTitle);
    const headerLines = hasHeader ? makeCellLines(book, sheetName, headerRow, columns, groupWidths, fonts.bold, fontSize, layout) : null;
    const headerHeight = Math.max(18, (headerLines ? Math.max(...headerLines.map(lines => lines.length)) : 1) * fontSize * 1.18 + rowPad);
    if (headerLines) frame.y = drawRow(frame.page, headerLines, groupWidths, frame.y, headerHeight, fonts.regular, fonts.bold, fontSize, colors, true, frame.x, layout.gridlines);
    let pageRows = 0;
    for (const rowIndex of dataRows) {
      if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
      const lines = makeCellLines(book, sheetName, rowIndex, columns, groupWidths, fonts.regular, fontSize, layout);
      const rowHeight = Math.max(17, Math.max(...lines.map(items => items.length)) * fontSize * 1.18 + rowPad);
      const bottomGuard = layout.pageNumbers ? 18 : margin;
      const manualBreak = pageRows > 0 && layout.breakRows.has(rowIndex + 1);
      if (manualBreak || pageRows >= rowLimit || frame.y - rowHeight < bottomGuard) {
        frame = addPage(pdf, book, sheetName, dimensions, margin, fonts, colors, layout.includeTitle);
        if (headerLines && layout.repeatHeader) frame.y = drawRow(frame.page, headerLines, groupWidths, frame.y, headerHeight, fonts.regular, fonts.bold, fontSize, colors, true, frame.x, layout.gridlines);
        pageRows = 0;
      }
      frame.y = drawRow(frame.page, lines, groupWidths, frame.y, rowHeight, fonts.regular, fonts.bold, fontSize, colors, false, frame.x, layout.gridlines);
      pageRows += 1;
      if (pageRows % 30 === 0) {
        await new Promise(resolve => setTimeout(resolve, 0));
      }
    }
  }
  return automaticSplit;
}

function downloadPdf(bytes) {
  const blob = new Blob([bytes], { type: "application/pdf" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = books.length === 1 ? `${safeName(books[0].file.name)}.pdf` : "Excel-combinado.pdf";
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function convert(previewOnly = false) {
  if (busy || !sheetOrder.length) return;
  if (!window.PDFLib?.PDFDocument) {
    setStatus("No se pudo cargar pdf-lib. Revisá tu conexión e intentá nuevamente.", "error");
    return;
  }
  busy = true;
  cancelRequested = false;
  updateControls();
  setProgress(2);
  setStatus("Preparando el PDF combinado…");
  try {
    const PDFLib = window.PDFLib;
    const pdf = await PDFLib.PDFDocument.create();
    const fonts = {
      regular: await pdf.embedFont(PDFLib.StandardFonts.Helvetica),
      bold: await pdf.embedFont(PDFLib.StandardFonts.HelveticaBold)
    };
    const numberedRanges = [];
    const automaticallySplitSheets = [];
    for (let index = 0; index < sheetOrder.length; index += 1) {
      if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
      const book = books.find(item => item.id === sheetOrder[index].bookId);
      const firstPage = pdf.getPageCount();
      setStatus(`Exportando hoja ${index + 1} de ${sheetOrder.length}: ${book?.file.name} — ${sheetOrder[index].sheetName}…`);
      const automaticallySplit = await exportSheet(pdf, sheetOrder[index], fonts);
      if (automaticallySplit) automaticallySplitSheets.push(sheetOrder[index].sheetName);
      const lastPage = pdf.getPageCount();
      if (getLayout(book, sheetOrder[index].sheetName).pageNumbers) numberedRanges.push([firstPage, lastPage]);
      setProgress(5 + ((index + 1) / sheetOrder.length) * 80);
    }
    if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
    const pages = pdf.getPages();
    if (numberedRanges.length) {
      for (const [start, end] of numberedRanges) {
        for (let index = start; index < end; index += 1) {
          const page = pages[index];
          if (!page) continue;
          const { width } = page.getSize();
          page.drawText(`${index + 1} / ${pages.length}`, {
            x: width - 65, y: 12, size: 8, font: fonts.regular, color: PDFLib.rgb(0.42, 0.47, 0.54)
          });
        }
      }
    }
    setProgress(92);
    setStatus("Generando el archivo PDF…");
    const bytes = await pdf.save();
    if (cancelRequested) throw new DOMException("Cancelado por el usuario.", "AbortError");
    if (previewOnly) {
      clearPdfPreview();
      previewUrl = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
      el.pdfPreview.src = previewUrl;
      el.pdfPreviewPanel.hidden = false;
    } else downloadPdf(bytes);
    setProgress(100);
    const splitNote = automaticallySplitSheets.length
      ? ` Las columnas de ${automaticallySplitSheets.join(", ")} se repartieron en páginas para mantener legible el texto.`
      : "";
    setStatus(`${previewOnly ? "Vista previa de impresión generada." : `Conversión completada. ${sheetOrder.length} hoja(s) se combinaron en un PDF.`}${splitNote}`, "success");
  } catch (error) {
    if (error?.name === "AbortError") setStatus("Exportación cancelada.");
    else {
      console.error("Error al convertir Excel a PDF:", error);
      setStatus(`No se pudo completar la conversión: ${error?.message || "error desconocido"}`, "error");
    }
  } finally {
    busy = false;
    cancelRequested = false;
    setProgress(null);
    renderFileQueue();
    updateControls();
  }
}

export function iniciarExcelAPdf() {
  el.input.addEventListener("change", () => addFiles(el.input.files));
  el.clearFiles.addEventListener("click", clearBooks);
  el.previewSheet.addEventListener("change", () => {
    renderPreview();
    loadLayoutControls();
  });
  el.selectAll.addEventListener("click", () => {
    const book = activeBook();
    if (!book) return;
    book.selected = new Set(book.workbook.SheetNames);
    clearPdfPreview();
    renderSheets();
    renderFileQueue();
  });
  el.selectVisible.addEventListener("click", () => {
    const book = activeBook();
    if (!book) return;
    for (const input of el.sheetList.querySelectorAll(".excel-sheet-option input[type=checkbox]")) {
      const name = input.closest(".excel-sheet-option")?.querySelector("span")?.textContent;
      if (name) book.selected.add(name);
    }
    clearPdfPreview();
    renderSheets();
    renderFileQueue();
  });
  el.selectNone.addEventListener("click", () => {
    const book = activeBook();
    if (!book) return;
    book.selected.clear();
    clearPdfPreview();
    renderSheets();
    renderFileQueue();
  });
  el.range.addEventListener("change", updateRange);
  el.breakRows.addEventListener("change", updateManualBreaks);
  el.sheetSearch.addEventListener("input", renderSheets);
  for (const control of [el.pageSize, el.orientation, el.margins, el.fontSize, el.rowsPerPage, el.includeTitle, el.useHeader, el.fitWidth, el.wrapText, el.repeatHeader, el.gridlines, el.pageNumbers]) {
    control.addEventListener("change", () => {
      saveLayoutFromControls();
      renderColumnEditors();
      clearPdfPreview();
      el.repeatHeader.disabled = busy || !activeBook() || !el.useHeader.checked;
    });
  }
  el.resetLayout.addEventListener("click", resetLayout);
  el.resetColumns.addEventListener("click", resetColumns);
  el.convert.addEventListener("click", () => convert(false));
  el.previewPdfButton.addEventListener("click", () => convert(true));
  el.cancel.addEventListener("click", () => { cancelRequested = true; setStatus("Cancelando…"); });
  el.dropzone.addEventListener("dragenter", event => { event.preventDefault(); el.dropzone.classList.add("dragging"); });
  el.dropzone.addEventListener("dragover", event => event.preventDefault());
  el.dropzone.addEventListener("dragleave", () => el.dropzone.classList.remove("dragging"));
  el.dropzone.addEventListener("drop", event => {
    event.preventDefault();
    el.dropzone.classList.remove("dragging");
    addFiles(event.dataTransfer.files);
  });
  updateControls();
}
