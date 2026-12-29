const elements = {
  input: document.getElementById("pdfWordFile"),
  dropzone: document.getElementById("pdfWordDropzone"),
  info: document.getElementById("pdfWordFileInfo"),
  editor: document.getElementById("pdfWordEditor"),
  text: document.getElementById("pdfWordText"),
  convert: document.getElementById("pdfWordConvert"),
  status: document.getElementById("pdfWordStatus")
};

let selectedFile = null;
let busy = false;
let textReady = false;
let tesseractLoadPromise = null;

function setStatus(message, type = "") {
  elements.status.textContent = message;
  elements.status.className = `pdf-status ${type}`.trim();
}

function formatSize(bytes) {
  if (bytes >= 1024 ** 3) return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
  if (bytes >= 1024 ** 2) return `${(bytes / 1024 ** 2).toFixed(2)} MB`;
  return `${(bytes / 1024).toFixed(1)} KB`;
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

async function extractPdfText(file) {
  if (!window.pdfjsLib || typeof JSZip === "undefined") {
    throw new Error("No se pudieron cargar PDF.js o JSZip. Revisá tu conexión e intentá nuevamente.");
  }

  const documentProxy = await window.pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
  const pageLines = [];
  let extractedText = false;
  let ocrWorker = null;

  try {
    for (let pageNumber = 1; pageNumber <= documentProxy.numPages; pageNumber++) {
      setStatus(`Extrayendo texto de la página ${pageNumber} de ${documentProxy.numPages}…`);
      const page = await documentProxy.getPage(pageNumber);
      const content = await page.getTextContent();
      let lines = linesFromTextContent(content);
      if (!lines.length) {
        if (!ocrWorker) {
          setStatus("Preparando OCR en español. La primera carga puede demorar porque se descargan el motor y los datos del idioma…");
          const tesseract = await ensureTesseract();
          ocrWorker = await tesseract.createWorker("spa", 1, {
            logger: message => {
              if (message.status === "recognizing text") {
                const percent = Math.round((message.progress || 0) * 100);
                setStatus(`OCR en página ${pageNumber} de ${documentProxy.numPages}: ${percent}%`);
              }
            }
          });
        }
        const viewport = page.getViewport({ scale: 1.5 });
        const canvas = document.createElement("canvas");
        canvas.width = Math.ceil(viewport.width);
        canvas.height = Math.ceil(viewport.height);
        await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
        const result = await ocrWorker.recognize(canvas);
        lines = (result.data.text || "").split(/\r?\n/).map(line => line.trim()).filter(Boolean);
        canvas.width = 0;
        canvas.height = 0;
      }
      if (lines.length) extractedText = true;

      pageLines.push(lines);
      page.cleanup();
    }
  } finally {
    if (ocrWorker) await ocrWorker.terminate();
    await documentProxy.destroy();
  }

  if (!extractedText) {
    throw new Error("Este PDF no contiene texto seleccionable. Los documentos escaneados requieren OCR.");
  }

  return pageLines.map(lines => lines.join("\n")).join("\n\n");
}

async function createDocx(text) {
  const body = text.split(/\n{2,}/).flatMap((paragraph, index, paragraphs) => {
    const result = paragraph.split(/\n/).map(line => `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`);
    if (index < paragraphs.length - 1) result.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    return result;
  });

  const zip = new JSZip();
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);

  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
}

async function convert() {
  if (!selectedFile || busy) return;
  busy = true;
  elements.convert.disabled = true;
  elements.convert.textContent = "Convirtiendo…";
  try {
    if (!textReady) {
      elements.text.value = await extractPdfText(selectedFile);
      elements.editor.hidden = false;
      textReady = true;
      setStatus("Texto extraído. Revisalo y corregilo antes de generar el DOCX.", "success");
      return;
    }
    const blob = await createDocx(elements.text.value);
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${safeFilename(selectedFile.name)}.docx`;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    setStatus("Conversión completada. Se descargó un DOCX con el texto extraído; revisá el resultado, especialmente el texto reconocido por OCR.", "success");
  } catch (error) {
    console.error("Error al convertir PDF a Word:", error);
    setStatus(error?.message || "No se pudo convertir el PDF.", "error");
  } finally {
    busy = false;
    elements.convert.disabled = !selectedFile;
    elements.convert.textContent = textReady ? "Generar y descargar DOCX" : "Extraer texto del PDF";
  }
}

function selectFile(file) {
  if (!file) return;
  if (!(file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"))) {
    selectedFile = null;
    textReady = false;
    elements.info.hidden = true;
    elements.editor.hidden = true;
    elements.convert.disabled = true;
    setStatus("Seleccioná un archivo PDF válido.", "error");
    return;
  }
  if (!file.size) {
    selectedFile = null;
    textReady = false;
    elements.info.hidden = true;
    elements.editor.hidden = true;
    elements.convert.disabled = true;
    setStatus("El archivo está vacío.", "error");
    return;
  }
  selectedFile = file;
  textReady = false;
  elements.editor.hidden = true;
  elements.text.value = "";
  elements.info.textContent = `${file.name} · ${formatSize(file.size)}`;
  elements.info.hidden = false;
  elements.convert.disabled = false;
  elements.convert.textContent = "Extraer texto del PDF";
  setStatus("PDF listo. La extracción puede incluir OCR en páginas escaneadas.", "success");
}

export function iniciarPdfAWord() {
  elements.input.addEventListener("change", () => selectFile(elements.input.files[0]));
  elements.convert.addEventListener("click", convert);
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
