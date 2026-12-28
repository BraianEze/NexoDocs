let archivoSeleccionado = null;
let versionCarga = 0;
let nombreDocumento = "";
let documentoCargado = false;
let modoEdicion = false;
let seleccionEdicion = null;
let zoomDocumento = 1;

const elementos = {
  archivo: document.getElementById("archivo"),
  zona: document.getElementById("zona"),
  vista: document.getElementById("vista"),
  estado: document.getElementById("estado"),
  convertir: document.getElementById("convertir"),
  convertirEditado: document.getElementById("convertirEditado"),
  activarEditor: document.getElementById("activarEditor"),
  editor: document.getElementById("wordEditor"),
  acciones: document.getElementById("wordActions"),
  exportOptions: document.getElementById("wordExportOptions"),
  nombrePdf: document.getElementById("nombrePdf"),
  fontSize: document.getElementById("wordFontSize"),
  textColor: document.getElementById("wordTextColor"),
  quitar: document.getElementById("quitar"),
  fileInfo: document.getElementById("fileInfo"),
  preview: document.getElementById("preview")
};
elementos.zoomMenos = document.getElementById("wordZoomOut");
elementos.zoomMas = document.getElementById("wordZoomIn");
elementos.zoomValor = document.getElementById("wordZoomValue");
elementos.editorToggle = document.getElementById("wordEditorToggle");

function mostrarEstado(texto, tipo = "") {
  elementos.estado.textContent = texto;
  elementos.estado.className = tipo;
}

function cambiarModoEdicion(activo) {
  modoEdicion = activo;
  elementos.editor.hidden = !activo;
  elementos.convertir.hidden = activo;
  elementos.convertirEditado.hidden = !activo;
  elementos.activarEditor.textContent = activo ? "✓ Editor activado" : "✏️ Editar documento";

  elementos.vista.querySelectorAll("section.docx").forEach(pagina => {
    pagina.contentEditable = activo ? "true" : "false";
    pagina.classList.toggle("docx-editable", activo);
    pagina.setAttribute("aria-label", activo ? "Documento editable" : "Vista previa del documento");
  });

  elementos.preview.classList.toggle("word-editing", activo);
  if (activo) {
    mostrarEstado("Modo edición activado. Editá directamente el texto sobre la hoja.", "success");
  } else if (documentoCargado) {
    mostrarEstado("Los cambios se mantienen. Ya podés generar el PDF.", "success");
  }
}

function limpiarDocumento() {
  versionCarga++;
  archivoSeleccionado = null;
  documentoCargado = false;
  nombreDocumento = "";
  modoEdicion = false;
  zoomDocumento = 1;

  elementos.archivo.value = "";
  elementos.vista.innerHTML = "";
  elementos.convertir.disabled = true;
  elementos.convertirEditado.disabled = true;
  elementos.convertirEditado.hidden = true;
  elementos.convertir.hidden = false;
  elementos.editor.hidden = true;
  elementos.acciones.hidden = true;
  elementos.exportOptions.hidden = true;
  elementos.quitar.hidden = true;
  elementos.fileInfo.style.display = "none";
  elementos.preview.style.display = "none";
  actualizarZoom();
  mostrarEstado("Esperando documento...");
}

function actualizarZoom() {
  if (!elementos.vista || !elementos.zoomValor) return;
  elementos.zoomValor.value = `${Math.round(zoomDocumento * 100)}%`;
  elementos.zoomValor.textContent = elementos.zoomValor.value;
  elementos.vista.style.zoom = String(zoomDocumento);
}

function cambiarZoom(delta) {
  zoomDocumento = Math.min(1.5, Math.max(0.6, Math.round((zoomDocumento + delta) * 100) / 100));
  actualizarZoom();
}

function formatearPeso(bytes) {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / 1048576).toFixed(2) + " MB";
}

async function cargarDocumento(file) {
  const versionActual = ++versionCarga;
  documentoCargado = false;
  archivoSeleccionado = null;
  elementos.convertir.disabled = true;
  elementos.convertirEditado.disabled = true;
  elementos.vista.innerHTML = "";
  elementos.preview.style.display = "none";
  elementos.quitar.hidden = false;
  elementos.acciones.hidden = true;
  elementos.exportOptions.hidden = true;
  elementos.editor.hidden = true;

  if (!file) return limpiarDocumento();

  if (!file.name.toLowerCase().endsWith(".docx")) {
    elementos.fileInfo.style.display = "none";
    elementos.quitar.hidden = true;
    mostrarEstado("Seleccioná un documento DOCX válido.", "error");
    return;
  }
  if (file.size === 0) {
    elementos.quitar.hidden = true;
    mostrarEstado("El archivo está vacío.", "error");
    return;
  }
  if (typeof JSZip === "undefined" || typeof docx === "undefined" || typeof docx.renderAsync !== "function") {
    mostrarEstado("No se pudieron cargar las librerías. Revisá tu conexión.", "error");
    return;
  }

  elementos.fileInfo.style.display = "block";
  elementos.fileInfo.textContent = "📄 " + file.name + " · " + formatearPeso(file.size);
  mostrarEstado("Procesando documento...");

  try {
    await docx.renderAsync(file, elementos.vista, null, {
      ignoreLastRenderedPageBreak: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true
    });

    if (versionActual !== versionCarga) return;
    const paginas = elementos.vista.querySelectorAll("section.docx");
    if (!paginas.length) throw new Error("No se generaron páginas.");

    archivoSeleccionado = file;
    nombreDocumento = file.name.replace(/\.docx$/i, "");
    elementos.nombrePdf.value = nombreDocumento;
    documentoCargado = true;
    document.title = nombreDocumento + " - NexoDocs";
    elementos.preview.style.display = "block";
    elementos.acciones.hidden = false;
    elementos.exportOptions.hidden = false;
    elementos.convertir.disabled = false;
    elementos.convertirEditado.disabled = false;
    cambiarModoEdicion(false);
    mostrarEstado("✓ Documento listo. Podés convertirlo directamente o editarlo primero.", "success");
  } catch (error) {
    if (versionActual !== versionCarga) return;
    console.error("Error al procesar DOCX:", error);
    elementos.vista.innerHTML = "";
    documentoCargado = false;
    archivoSeleccionado = null;
    elementos.convertir.disabled = true;
    elementos.convertirEditado.disabled = true;
    mostrarEstado("No se pudo abrir el documento. Verificá que sea un DOCX válido.", "error");
  }
}

function nombreSalida() {
  const valor = (elementos.nombrePdf.value || nombreDocumento || "documento").trim();
  const limpio = valor.replace(/[\\/:*?"<>|]+/g, "-").replace(/\.pdf$/i, "").trim();
  return limpio || "documento";
}

function imprimirPDF() {
  if (!documentoCargado || !archivoSeleccionado) {
    mostrarEstado("Primero tenés que cargar un documento.", "error");
    return;
  }

  const tituloAnterior = document.title;
  const restaurarTitulo = () => {
    document.title = tituloAnterior;
    window.removeEventListener("afterprint", restaurarTitulo);
  };
  document.title = nombreSalida();
  window.addEventListener("afterprint", restaurarTitulo, { once: true });
  mostrarEstado("Elegí ‘Guardar como PDF’ en la ventana de impresión.", "success");
  window.print();
  setTimeout(restaurarTitulo, 3000);
}

function guardarSeleccionEdicion() {
  const seleccion = window.getSelection();
  if (!seleccion || seleccion.rangeCount === 0) return;
  const rango = seleccion.getRangeAt(0);
  // Guardar únicamente selecciones que pertenezcan al documento editable.
  if (elementos.vista.contains(rango.commonAncestorContainer)) {
    seleccionEdicion = rango.cloneRange();
  }
}

function restaurarSeleccionEdicion() {
  if (!seleccionEdicion || !elementos.vista.contains(seleccionEdicion.commonAncestorContainer)) return false;
  const seleccion = window.getSelection();
  if (!seleccion) return false;
  seleccion.removeAllRanges();
  seleccion.addRange(seleccionEdicion);
  return true;
}

function ejecutarFormato(comando, valor = null) {
  if (!modoEdicion) return;
  // No enfocar la primera hoja: eso provocaba saltos al comienzo del documento.
  restaurarSeleccionEdicion();
  document.execCommand(comando, false, valor);
  guardarSeleccionEdicion();
}

export function iniciarConvertidor() {
  const { archivo, zona, convertir, convertirEditado, activarEditor, quitar } = elementos;
  elementos.zoomMenos.addEventListener("click", () => cambiarZoom(-0.1));
  elementos.zoomMas.addEventListener("click", () => cambiarZoom(0.1));
  elementos.editorToggle.addEventListener("click", () => {
    const minimizado = elementos.editor.classList.toggle("collapsed");
    elementos.editorToggle.textContent = minimizado ? "Expandir" : "Minimizar";
    elementos.editorToggle.setAttribute("aria-expanded", String(!minimizado));
  });
  actualizarZoom();

  // La barra de edición vive junto a la hoja, no en un panel separado.
  const areaVista = elementos.preview.querySelector(".preview-area");
  if (areaVista && elementos.editor.parentElement !== elementos.preview) {
    areaVista.parentElement.insertBefore(elementos.editor, areaVista);
  }

  archivo.addEventListener("change", () => cargarDocumento(archivo.files[0]));

  // Conservar la selección exacta de texto mientras se interactúa con la barra.
  elementos.vista.addEventListener("mouseup", guardarSeleccionEdicion);
  elementos.vista.addEventListener("keyup", guardarSeleccionEdicion);
  elementos.vista.addEventListener("input", guardarSeleccionEdicion);
  document.addEventListener("selectionchange", guardarSeleccionEdicion);

  ["dragenter", "dragover"].forEach(evento => zona.addEventListener(evento, e => {
    e.preventDefault(); e.stopPropagation(); zona.classList.add("dragging");
  }));
  ["dragleave", "drop"].forEach(evento => zona.addEventListener(evento, e => {
    e.preventDefault(); e.stopPropagation(); zona.classList.remove("dragging");
  }));
  zona.addEventListener("drop", e => {
    const file = e.dataTransfer.files[0];
    if (!file) return;
    const transfer = new DataTransfer();
    transfer.items.add(file);
    archivo.files = transfer.files;
    cargarDocumento(file);
  });

  convertir.addEventListener("click", imprimirPDF);
  convertirEditado.addEventListener("click", imprimirPDF);
  activarEditor.addEventListener("click", () => cambiarModoEdicion(!modoEdicion));

  elementos.editor.querySelectorAll("[data-command]").forEach(boton => {
    boton.addEventListener("mousedown", e => e.preventDefault());
    boton.addEventListener("click", () => ejecutarFormato(boton.dataset.command));
  });
  elementos.fontSize.addEventListener("mousedown", guardarSeleccionEdicion);
  elementos.fontSize.addEventListener("change", () => ejecutarFormato("fontSize", elementos.fontSize.value));
  elementos.textColor.addEventListener("mousedown", guardarSeleccionEdicion);
  elementos.textColor.addEventListener("input", () => ejecutarFormato("foreColor", elementos.textColor.value));

  quitar.addEventListener("click", () => {
    limpiarDocumento();
    document.title = "NexoDocs | Herramientas documentales";
  });
}
