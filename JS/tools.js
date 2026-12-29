
export const herramientas = [
  {
    id: "word",
    icon: "📄",
    nombre: "Word a PDF",
    descripcion: "Convertí documentos DOCX a PDF.",
    creditos: 1,
    activo: true,
    pagina: "convertidor"
  },
  {
    id: "pdfword",
    icon: "📝",
    nombre: "PDF a Word",
    descripcion: "Extraé el texto de un PDF y guardalo como Word editable.",
    creditos: 2,
    activo: true,
    pagina: "pdfAWord"
  },
  {
    id: "jpgpdf",
    icon: "🖼️",
    nombre: "Imágenes a PDF",
    descripcion: "Editá y convertí imágenes JPG o PNG a PDF.",
    creditos: 0,
    activo: true,
    pagina: "jpgpdf"
  },
  {
    id: "pdfjpg",
    icon: "🌄",
    nombre: "PDF a Imagen",
    descripcion: "Convertí páginas de un PDF en imágenes JPG, PNG o WebP.",
    creditos: 1,
    activo: true,
    pagina: "pdfAJpg"
  },
  {
    id: "excel",
    icon: "📊",
    nombre: "Excel a PDF",
    descripcion: "Exportá las hojas de un libro de Excel a PDF.",
    creditos: 0,
    activo: true,
    pagina: "excelAPdf"
  },
  {
    id: "powerpoint",
    icon: "📽️",
    nombre: "PowerPoint a PDF",
    descripcion: "Revisá y exportá diapositivas de PowerPoint a PDF.",
    creditos: 1,
    activo: true,
    pagina: "powerpointAPdf"
  },
  {
    id: "unir",
    icon: "📚",
    nombre: "Unir PDF",
    descripcion: "Combiná varios archivos PDF.",
    creditos: 0,
    activo: true,
    pagina: "unir"
  },
  {
    id: "dividir",
    icon: "✂️",
    nombre: "Dividir PDF",
    descripcion: "Separá páginas de un documento.",
    creditos: 1,
    activo: false
  },
  {
    id: "comprimir",
    icon: "📦",
    nombre: "Comprimir PDF",
    descripcion: "Reducí el tamaño de tus archivos.",
    creditos: 1,
    activo: false
  },
  {
    id: "rotar",
    icon: "🔄",
    nombre: "Rotar PDF",
    descripcion: "Modificá la orientación de páginas.",
    creditos: 1,
    activo: false
  },
  {
    id: "proteger",
    icon: "🔐",
    nombre: "Proteger PDF",
    descripcion: "Protegé documentos con contraseña.",
    creditos: 1,
    activo: false
  },
  {
    id: "ocr",
    icon: "🔎",
    nombre: "OCR",
    descripcion: "Reconocé texto en documentos escaneados.",
    creditos: 3,
    activo: false
  }
];

export function crearTarjeta(herramienta) {
  return `
    <article class="tool-card" data-tool="${herramienta.id}">

      <div class="tool-icon">
        ${herramienta.icon}
      </div>

      <h3>${herramienta.nombre}</h3>

      <p>${herramienta.descripcion}</p>

      <div class="tool-bottom">

        <span class="credits">
          ${herramienta.activo && herramienta.creditos === 0 ? "Gratis · local" : `${herramienta.creditos} créditos`}
        </span>

        <span class="status ${herramienta.activo ? "" : "soon"}">
          ${herramienta.activo ? "Disponible" : "Próximamente"}
        </span>

      </div>

    </article>
  `;
}
