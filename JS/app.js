
import {
  herramientas,
  crearTarjeta
} from "./tools.js";

import {
  iniciarConvertidor
} from "./converter.js";

import { iniciarHerramientasPdf } from "./pdf-tools.js";
import { iniciarPdfAWord, actualizarVisibilidadPdfAWord } from "./pdf-to-word.js";
import { iniciarPdfAJpg, actualizarVisibilidadPdfAJpg } from "./pdf-to-jpg.js";
import { iniciarExcelAPdf } from "./excel-to-pdf.js";
import { iniciarPowerPointAPdf } from "./powerpoint-to-pdf.js";

/* =================================
   NAVEGACIÓN
================================= */

const paginas = {
  inicio: "Inicio",
  herramientas: "Herramientas",
  convertidor: "Word a PDF",
  pdfAWord: "PDF a Word",
  pdfAJpg: "PDF a Imagen",
  excelAPdf: "Excel a PDF",
  powerpointAPdf: "PowerPoint a PDF",
  herramientaPdf: "Herramientas PDF",
  billetera: "Mi billetera",
  ajustes: "Personalización",
  proximamente: "Herramienta"
};

export function irPagina(id) {

  const destino = document.getElementById(id);

  if (!destino) return;

  document.querySelectorAll(".page").forEach(pagina => {
    pagina.classList.remove("active");
  });

  destino.classList.add("active");
  actualizarVisibilidadPdfAWord(id === "pdfAWord").catch(error => {
    console.error("No se pudieron actualizar los recursos de PDF a Word:", error);
  });
  actualizarVisibilidadPdfAJpg(id === "pdfAJpg").catch(error => {
    console.error("No se pudieron actualizar los recursos de PDF a Imagen:", error);
  });

  document.getElementById("pageTitle").textContent =
    paginas[id] || id;

  document.querySelectorAll(".nav-btn").forEach(boton => {

    boton.classList.toggle(
      "active",
      boton.dataset.page === id
    );

  });

  document.getElementById("sidebar").classList.remove("open");

  window.scrollTo({
    top: 0,
    behavior: "smooth"
  });

}

/* =================================
   CARGAR HERRAMIENTAS
================================= */

function cargarHerramientas() {

  const lista = document.getElementById("listaHerramientas");
  const destacadas = document.getElementById("destacadas");

  lista.innerHTML = herramientas.map(crearTarjeta).join("");

  destacadas.innerHTML = herramientas
    .slice(0, 6)
    .map(crearTarjeta)
    .join("");

}

/* =================================
   ABRIR HERRAMIENTAS
================================= */

function configurarHerramientas() {

  document.addEventListener("click", e => {

    const tarjeta = e.target.closest("[data-tool]");

    if (!tarjeta) return;

    const herramienta = herramientas.find(
      item => item.id === tarjeta.dataset.tool
    );

    if (!herramienta) return;

    if (herramienta.activo) {

      if (herramienta.pagina === "convertidor") {
        irPagina("convertidor");
      } else if (herramienta.pagina === "pdfAWord") {
        irPagina("pdfAWord");
      } else if (herramienta.pagina === "pdfAJpg") {
        irPagina("pdfAJpg");
      } else if (herramienta.pagina === "excelAPdf") {
        irPagina("excelAPdf");
      } else if (herramienta.pagina === "powerpointAPdf") {
        irPagina("powerpointAPdf");
      } else {
        iniciarHerramientasPdf(herramienta.pagina);
        irPagina("herramientaPdf");
      }

    } else {

      document.getElementById("proximoTitulo").textContent =
        herramienta.nombre;

      document.getElementById("proximoDescripcion").textContent =
        herramienta.descripcion +
        " Estamos preparando esta función para futuras versiones.";

      irPagina("proximamente");

    }

  });

}

/* =================================
   NAVEGACIÓN GENERAL
================================= */

function configurarNavegacion() {

  document.addEventListener("click", e => {

    const boton = e.target.closest("[data-page]");

    if (!boton) return;

    irPagina(boton.dataset.page);

  });

  const menu = document.getElementById("menuMobile");
  const sidebar = document.getElementById("sidebar");
  const backdrop = document.getElementById("sidebarBackdrop");

  menu.addEventListener("click", () => {
    const abierto = sidebar.classList.toggle("open");
    backdrop.classList.toggle("visible", abierto);
    menu.setAttribute("aria-expanded", String(abierto));
  });

  backdrop.addEventListener("click", () => {
    sidebar.classList.remove("open");
    backdrop.classList.remove("visible");
    menu.setAttribute("aria-expanded", "false");
  });

  document.querySelectorAll(".sidebar [data-page]").forEach(boton => {
    boton.addEventListener("click", () => {
      sidebar.classList.remove("open");
      backdrop.classList.remove("visible");
      menu.setAttribute("aria-expanded", "false");
    });
  });

}

/* =================================
   PERSONALIZACIÓN
================================= */

function aplicarColor(color) {

  document.documentElement.style.setProperty(
    "--primary",
    color
  );

  localStorage.setItem("nexodocs_color", color);

}

function configurarColores() {

  const colorGuardado = localStorage.getItem("nexodocs_color");

  if (colorGuardado) {
    aplicarColor(colorGuardado);
  }

  document.querySelectorAll("[data-color]").forEach(boton => {

    boton.addEventListener("click", () => {

      aplicarColor(boton.dataset.color);

    });

  });

  document.getElementById("restablecer").addEventListener("click", () => {

    localStorage.removeItem("nexodocs_color");

    aplicarColor("#5268db");

  });

}

/* =================================
   MODO OSCURO
================================= */

function configurarTema() {

  const boton = document.getElementById("tema");

  let oscuro = localStorage.getItem("nexodocs_tema") === "oscuro";

  function actualizarTema() {

    const root = document.documentElement;

    root.style.setProperty(
      "--bg",
      oscuro ? "#101827" : "#f4f6fb"
    );

    root.style.setProperty(
      "--surface",
      oscuro ? "#1b2940" : "#ffffff"
    );

    root.style.setProperty(
      "--text",
      oscuro ? "#f1f5f9" : "#202b3c"
    );

    root.style.setProperty(
      "--muted",
      oscuro ? "#aab6c8" : "#718096"
    );

    root.style.setProperty(
      "--border",
      oscuro ? "#344258" : "#e5e9f2"
    );

    boton.textContent = oscuro
      ? "Cambiar a modo claro"
      : "Cambiar a modo oscuro";

    localStorage.setItem(
      "nexodocs_tema",
      oscuro ? "oscuro" : "claro"
    );

  }

  boton.addEventListener("click", () => {

    oscuro = !oscuro;

    actualizarTema();

  });

  actualizarTema();

}

/* =================================
   BILLETERA
================================= */

function configurarBilletera() {

  // El saldo real deberá obtenerse de un backend.
  // No utilizar localStorage para acreditar créditos.

  const elementos = [
    "saldoTop",
    "saldoInicio",
    "saldoWallet"
  ];

  elementos.forEach(id => {

    document.getElementById(id).textContent =
      "No conectado";

  });

}

/* =================================
   INICIALIZACIÓN
================================= */

function iniciarAplicacion() {

  cargarHerramientas();

  configurarNavegacion();

  configurarHerramientas();

  configurarColores();

  configurarTema();

  configurarBilletera();

  iniciarConvertidor();

  iniciarHerramientasPdf();
  iniciarPdfAWord();
  iniciarPdfAJpg();
  iniciarExcelAPdf();
  iniciarPowerPointAPdf();

  console.log("NexoDocs iniciado correctamente.");

}

iniciarAplicacion();
