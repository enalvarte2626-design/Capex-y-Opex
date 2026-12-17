import * as XLSX from "xlsx";
import type { FacturaCapex, ItemConMeses, ProyectoCapex } from "./capex";
import { TIPO_CAMBIO_POR_DEFECTO } from "./opex-constantes";
import { detectarAdvertencias } from "./validacionPresupuesto";

/**
 * Índices de columna (0-based) dentro de "Control de Facturas-Capex 25fEB".
 *
 * `moneda`, `montoSoles`, `tipoCambio` y `ruc` se agregaron después, mismo criterio que
 * ya usa OPEX: `monto` (columna F) siempre queda en USD — es lo único que de verdad
 * suma al Gasto Real — y estas 4 columnas nuevas van al final de la fila para no correr
 * ninguna columna existente. Las facturas registradas antes de este cambio simplemente
 * quedan con esas celdas vacías.
 */
export const COL_FACTURAS = {
  periodoFacturado: 0, // A
  recurso: 1, // B
  proveedor: 2, // C
  responsable: 3, // D: Resp.
  proyecto: 4, // E
  monto: 5, // F: Monto Final (sin IGV) — siempre en USD
  numeroFactura: 6, // G: N° Factura
  registrado: 7, // H
  comentarios: 8, // I
  moneda: 9, // J: "PEN" o "USD" — en qué moneda se ingresó originalmente el monto
  montoSoles: 10, // K: Monto en Soles sin IGV — solo cuando se ingresó en Soles
  tipoCambio: 11, // L: Tipo de cambio usado para convertir esta factura en particular
  ruc: 12, // M: RUC del proveedor (solo aplica a proveedores peruanos) — opcional
  // N: Mes Real (1-12) — el mes al que de verdad pertenece el gasto para el presupuesto,
  // que puede ser distinto al mes de la Fecha de emisión (ej. factura emitida en agosto
  // por un servicio de julio). Antes esta información solo vivía como texto "Periodo X"
  // dentro de Comentarios; ahora es su propia columna, más fácil de leer y de corregir.
  mesReal: 13, // N
  // O y P: mismo criterio que montoSoles/tipoCambio, pero para facturas en Euros. Van
  // aparte de esas dos (y no las reemplazan) porque `tipoCambio` (columna L) siempre
  // guarda el tipo de cambio Soles↔Dólar — se sigue usando tal cual para mostrar el
  // equivalente en Soles de CUALQUIER factura (incluida una en Euros); el tipo de
  // cambio Euro↔Dólar es un dato aparte, solo aplica a facturas ingresadas en Euros.
  montoEuros: 14, // O: Monto en Euros — solo cuando se ingresó en Euros
  tipoCambioEur: 15, // P: Tipo de cambio Euro→Dólar usado para convertir esta factura
  // Q: fila de BD_CAPEX guardada de forma directa al registrar la factura (igual que ya
  // hace OPEX con "Fila Presupuesto") — para no tener que adivinar por texto si
  // Proyecto/Detalle de esa fila se editan después. Facturas de antes de esta columna
  // quedan sin este dato, y se resuelven por el criterio viejo (texto) como respaldo.
  filaProyecto: 16, // Q
} as const;

export const ENCABEZADOS_NUEVOS_FACTURAS = [
  "Moneda ingresada",
  "Monto Soles (sin IGV)",
  "Tipo de Cambio",
  "RUC",
  "Mes Real",
];

/** Encabezados agregados después de los anteriores (columnas O-P) — para facturas en
 *  Euros. Se agregan por separado (mismo criterio: si la celda O1 ya tiene algo, no se
 *  vuelve a escribir) porque este soporte se sumó en un cambio posterior. */
export const ENCABEZADOS_MONTO_EUROS = ["Monto Euros", "Tipo de Cambio Euro"];

/** Encabezado de la columna Q (filaProyecto) — se agrega por separado, mismo criterio
 *  que las anteriores (si Q1 ya tiene algo, no se vuelve a escribir). */
export const ENCABEZADOS_FILA_PROYECTO = ["Fila BD_CAPEX"];

const NOMBRES_MES_MIN = [
  "enero",
  "febrero",
  "marzo",
  "abril",
  "mayo",
  "junio",
  "julio",
  "agosto",
  "septiembre",
  "octubre",
  "noviembre",
  "diciembre",
];

/** Extrae el mes (1-12) del viejo texto "Periodo {Mes}" dentro de Comentarios — solo
 *  como respaldo para facturas de antes de que existiera la columna "Mes Real" (o que la
 *  migración todavía no haya corregido). */
export function mesDesdeComentario(comentarios: string): number | null {
  const match = comentarios.match(/Periodo\s+([A-Za-zÀ-ÿ]+)/i);
  if (!match) return null;
  const indice = NOMBRES_MES_MIN.indexOf(match[1].toLowerCase());
  return indice === -1 ? null : indice + 1;
}

/** Índices de columna (0-based) dentro de BD_CAPEX, según el layout confirmado del archivo. */
export const COL_BD = {
  proyecto: 0,
  subNegocio: 1,
  grupoNegocio: 2,
  detalle: 3,
  avancePct: 4, // E: %
  avance: 5, // F: Avance
  categoria: 6,
  prioridad: 7,
  status: 8,
  opex: 9, // J: OPEX
  recurso: 10, // K: Recurso
  responsable: 11,
  tiempo: 12, // M: TIEMPO
  primerMesReal: 13, // N: Gasto Real Enero-26 (luego alternan Real, Proyectado x 12 meses)
  presupuestoAprobado: 37, // AL
} as const;

/** Índices de columna (0-based) dentro de "Proyeccion 2026_vm". Encabezado en la fila 2 (índice 1). */
const COL_VM = {
  proyecto: 0,
  grupoNegocio: 2,
  // Cada "Proyecto" trae varias filas — una por Detalle (ej. una por sub-tarea/línea de
  // costo), y cada una puede tener su propia Prioridad. No son filas duplicadas: hay que
  // cruzarlas contra BD_CAPEX por Proyecto+Detalle, nunca agrupar solo por Proyecto.
  detalle: 3,
  prioridad: 5,
  primerMes: 12, // M: Gasto Proyectado Enero-26 … 12 columnas seguidas hasta Diciembre (X)
  totalUsd: 26, // AA: TOTAL USD (fuente de verdad en dólares; el total en soles se deriva de este)
} as const;

const FILA_ENCABEZADO_VM = 1; // 0-based: la fila 2 del Excel

function aNumero(valor: unknown): number {
  if (typeof valor === "number") return valor;
  if (valor == null) return 0;
  const texto = String(valor).trim();
  if (!texto || texto === "-") return 0;
  const negativo = /^\(.*\)$/.test(texto) || texto.startsWith("-");
  const limpio = texto.replace(/[^0-9.,-]/g, "").replace(/,/g, "");
  const numero = parseFloat(limpio);
  if (Number.isNaN(numero)) return 0;
  return negativo ? -Math.abs(numero) : numero;
}

function aTexto(valor: unknown): string {
  return String(valor ?? "").trim();
}

/** Lee el workbook una sola vez; se reutiliza para extraer varias hojas sin descargar de nuevo. */
export function leerWorkbook(bufer: Buffer): XLSX.WorkBook {
  return XLSX.read(bufer, { type: "buffer", cellDates: true });
}

/**
 * Encuentra el nombre EXACTO de la hoja tal cual está en el archivo, sin importar
 * mayúsculas/minúsculas — Excel no distingue nombres de hoja por may/min ("BD_CAPEX" y
 * "bd_capex" son la misma hoja para Excel), pero el objeto de SheetJS sí busca por clave
 * exacta. Sin esto, un nombre de hoja configurado con una capitalización distinta a la
 * real (ej. la variable de entorno dice "Proyeccion 2026_vm" pero la hoja real se llama
 * "PROYECCION 2026_VM") hacía fallar la carga entera del dashboard con "no se encontró
 * la hoja", aunque la hoja sí estuviera ahí. Exportada para que opex-parse.ts la reuse.
 */
export function resolverNombreHoja(wb: XLSX.WorkBook, nombreHoja: string): string {
  if (wb.Sheets[nombreHoja]) return nombreHoja;
  const real = wb.SheetNames.find((n) => n.toLowerCase() === nombreHoja.trim().toLowerCase());
  return real ?? nombreHoja;
}

function filasDeHoja(wb: XLSX.WorkBook, nombreHojaPedida: string): unknown[][] {
  const nombreHoja = resolverNombreHoja(wb, nombreHojaPedida);
  const hoja = wb.Sheets[nombreHoja];
  if (!hoja) {
    const disponibles = wb.SheetNames.join(", ");
    throw new Error(`No se encontró la hoja "${nombreHojaPedida}" en el archivo. Hojas disponibles: ${disponibles}.`);
  }
  return XLSX.utils.sheet_to_json(hoja, { header: 1, raw: true, defval: "" });
}

/** Última fila (1-based) con datos en la hoja, según el rango usado del Excel. */
export function ultimaFilaConDatos(wb: XLSX.WorkBook, nombreHojaPedida: string): number {
  const hoja = wb.Sheets[resolverNombreHoja(wb, nombreHojaPedida)];
  if (!hoja || !hoja["!ref"]) return 1;
  const rango = XLSX.utils.decode_range(hoja["!ref"]);
  return rango.e.r + 1; // decode_range es 0-based
}

/**
 * Última fila (1-based) con datos reales, escaneando celda por celda — a diferencia de
 * `ultimaFilaConDatos`, no confía en "!ref" (en hojas donde alguna vez se seleccionó o
 * dio formato a toda la columna, "!ref" queda marcando la última fila de la hoja
 * completa, no la última con contenido real).
 */
export function ultimaFilaConDatosEscaneada(wb: XLSX.WorkBook, nombreHoja: string): number {
  const filas = filasDeHoja(wb, nombreHoja);
  let ultima = 0;
  for (let i = 0; i < filas.length; i++) {
    if (filas[i].some((c) => String(c ?? "").trim() !== "")) ultima = i + 1;
  }
  return ultima;
}

/** Convierte una fecha a serial de Excel (días desde 1899-12-30), como ya se guardan las fechas en el archivo. */
export function fechaAExcelSerial(fecha: Date): number {
  const epoca = Date.UTC(1899, 11, 30);
  const dia = Date.UTC(fecha.getFullYear(), fecha.getMonth(), fecha.getDate());
  return Math.round((dia - epoca) / 86_400_000);
}

/** Extrae las filas de "Control de Facturas-Capex 25fEB" ya cargadas. */
export function extraerFacturas(wb: XLSX.WorkBook, nombreHoja: string): FacturaCapex[] {
  const filas = filasDeHoja(wb, nombreHoja);
  const facturas: FacturaCapex[] = [];
  for (let i = 1; i < filas.length; i++) {
    const fila = filas[i];
    const numeroFactura = aTexto(fila[COL_FACTURAS.numeroFactura]);
    const proyecto = aTexto(fila[COL_FACTURAS.proyecto]);
    if (!numeroFactura && !proyecto) continue;

    const fechaCruda = fila[COL_FACTURAS.periodoFacturado];
    let periodoTexto = "";
    let periodoISO = "";
    if (fechaCruda instanceof Date) {
      periodoTexto = fechaCruda.toLocaleDateString("es-PE", { year: "numeric", month: "2-digit", day: "2-digit" });
      periodoISO = fechaCruda.toISOString().slice(0, 10);
    } else {
      periodoTexto = aTexto(fechaCruda);
    }

    const montoSolesTxt = fila[COL_FACTURAS.montoSoles];
    const tipoCambioTxt = fila[COL_FACTURAS.tipoCambio];
    const montoSolesGuardado = montoSolesTxt !== "" && montoSolesTxt != null ? aNumero(montoSolesTxt) : null;
    const tipoCambioNum = tipoCambioTxt !== "" && tipoCambioTxt != null ? aNumero(tipoCambioTxt) : null;
    const monto = aNumero(fila[COL_FACTURAS.monto]);

    // Si la factura se ingresó directo en Dólares (o es de antes de que existiera este
    // campo), "Monto Soles" queda vacío en el Excel. Para que el reporte y la pantalla
    // siempre muestren ambas monedas, se calcula acá con el tipo de cambio GUARDADO EN
    // ESA MISMA FILA (nunca el actual) — así una factura vieja no cambia de valor si el
    // tipo de cambio por defecto de la app cambia más adelante (hoy 3.4).
    let montoSoles = montoSolesGuardado;
    let montoSolesEsCalculado = false;
    if (montoSoles == null && monto > 0) {
      montoSoles = Math.round(monto * (tipoCambioNum || TIPO_CAMBIO_POR_DEFECTO) * 100) / 100;
      montoSolesEsCalculado = true;
    }

    const comentarios = aTexto(fila[COL_FACTURAS.comentarios]);
    const mesRealTxt = fila[COL_FACTURAS.mesReal];
    const mesReal = mesRealTxt !== "" && mesRealTxt != null ? aNumero(mesRealTxt) || null : mesDesdeComentario(comentarios);

    const montoEurosTxt = fila[COL_FACTURAS.montoEuros];
    const tipoCambioEurTxt = fila[COL_FACTURAS.tipoCambioEur];
    const montoEuros = montoEurosTxt !== "" && montoEurosTxt != null ? aNumero(montoEurosTxt) : null;
    const tipoCambioEur = tipoCambioEurTxt !== "" && tipoCambioEurTxt != null ? aNumero(tipoCambioEurTxt) : null;

    const filaProyectoTxt = fila[COL_FACTURAS.filaProyecto];
    const filaProyecto = filaProyectoTxt !== "" && filaProyectoTxt != null ? aNumero(filaProyectoTxt) || null : null;

    facturas.push({
      filaExcel: i + 1,
      periodoFacturado: periodoTexto,
      periodoFacturadoISO: periodoISO,
      recurso: aTexto(fila[COL_FACTURAS.recurso]),
      proveedor: aTexto(fila[COL_FACTURAS.proveedor]),
      responsable: aTexto(fila[COL_FACTURAS.responsable]),
      proyecto,
      monto,
      numeroFactura,
      registrado: aTexto(fila[COL_FACTURAS.registrado]),
      comentarios,
      moneda: (aTexto(fila[COL_FACTURAS.moneda]) as "PEN" | "USD" | "EUR" | ""),
      montoSoles,
      montoSolesEsCalculado,
      tipoCambio: tipoCambioNum,
      ruc: aTexto(fila[COL_FACTURAS.ruc]),
      mesReal,
      montoEuros,
      tipoCambioEur,
      filaProyecto,
    });
  }
  return facturas;
}

/** Lee una celda cruda tal cual está (fórmula con "=" adelante, o su valor literal). */
export function leerCeldaCruda(wb: XLSX.WorkBook, nombreHoja: string, direccion: string): string | number {
  const hoja = wb.Sheets[resolverNombreHoja(wb, nombreHoja)];
  const celda = hoja?.[direccion];
  if (!celda) return "";
  if (celda.f) return `=${celda.f}`;
  return typeof celda.v === "number" ? celda.v : String(celda.v ?? "");
}

/** Extrae las filas de detalle de BD_CAPEX (lo que se está gastando/ejecutando actualmente). */
export function extraerProyectos(wb: XLSX.WorkBook, nombreHoja: string): ProyectoCapex[] {
  const filas = filasDeHoja(wb, nombreHoja);

  const proyectos: ProyectoCapex[] = [];
  for (let i = 1; i < filas.length; i++) {
    const fila = filas[i];
    const proyecto = aTexto(fila[COL_BD.proyecto]);
    const grupoNegocio = aTexto(fila[COL_BD.grupoNegocio]).toUpperCase();
    // Sin Grupo de Negocio no es un proyecto real: descarta filas vacías y también
    // subtotales sueltos que a veces quedan pegados dentro del rango de datos (ej. una
    // fila "TOTAL USD" sin grupo, con los montos del grupo anterior ya sumados).
    if (!grupoNegocio) continue;

    const real: number[] = [];
    const proyectado: number[] = [];
    const realCrudo: unknown[] = [];
    const proyectadoCrudo: unknown[] = [];
    for (let m = 0; m < 12; m++) {
      const colReal = COL_BD.primerMesReal + m * 2;
      const colProy = colReal + 1;
      realCrudo.push(fila[colReal]);
      proyectadoCrudo.push(fila[colProy]);
      real.push(aNumero(fila[colReal]));
      proyectado.push(aNumero(fila[colProy]));
    }
    const presupuestoAprobadoCrudo = fila[COL_BD.presupuestoAprobado];
    const presupuestoAprobado = aNumero(presupuestoAprobadoCrudo);

    proyectos.push({
      filaExcel: i + 1, // filas[i] es la fila (i+1) de la hoja (1-based, header en la fila 1)
      proyecto,
      subNegocio: aTexto(fila[COL_BD.subNegocio]),
      grupoNegocio,
      detalle: aTexto(fila[COL_BD.detalle]),
      avancePct: aTexto(fila[COL_BD.avancePct]),
      avance: aTexto(fila[COL_BD.avance]),
      categoria: aTexto(fila[COL_BD.categoria]),
      prioridad: aTexto(fila[COL_BD.prioridad]),
      status: aTexto(fila[COL_BD.status]),
      opex: aTexto(fila[COL_BD.opex]),
      recurso: aTexto(fila[COL_BD.recurso]),
      responsable: aTexto(fila[COL_BD.responsable]),
      tiempo: aTexto(fila[COL_BD.tiempo]),
      real,
      proyectado,
      presupuestoAprobado,
      advertencias: detectarAdvertencias({
        realCrudo,
        proyectadoCrudo,
        presupuestoAprobadoCrudo,
        real,
        proyectado,
        presupuestoAprobado,
      }),
    });
  }
  return proyectos;
}

/**
 * Extrae la proyección original de línea base ("Proyeccion 2026_vm"): el presupuesto
 * completo del año tal como se planificó al inicio, mes a mes.
 *
 * Los montos mensuales (columnas "Gasto Proyectado …") ya están en dólares — aunque la
 * celda los muestre con formato "S/", la propia hoja lo confirma: "Sub x Mes" (suma de
 * los 12 meses) es idéntico a "TOTAL USD" en cada fila, y la columna "TOTAL S/." se
 * calcula multiplicando ese total en USD por el tipo de cambio (celda A1), no al revés.
 * No hay que dividir nada.
 */
export function extraerProyeccionVM(wb: XLSX.WorkBook, nombreHoja: string): ItemConMeses[] {
  const filas = filasDeHoja(wb, nombreHoja);

  const items: ItemConMeses[] = [];
  for (let i = FILA_ENCABEZADO_VM + 1; i < filas.length; i++) {
    const fila = filas[i];
    const grupoNegocio = aTexto(fila[COL_VM.grupoNegocio]).toUpperCase();
    // Sin Grupo de Negocio no es una fila real: descarta encabezados/subtotales sueltos
    // que quedan pegados dentro del rango de datos (mismo criterio que en BD_CAPEX).
    if (!grupoNegocio) continue;

    const meses: number[] = [];
    for (let m = 0; m < 12; m++) {
      meses.push(aNumero(fila[COL_VM.primerMes + m]));
    }

    items.push({
      proyecto: aTexto(fila[COL_VM.proyecto]),
      detalle: aTexto(fila[COL_VM.detalle]),
      grupoNegocio,
      prioridad: aTexto(fila[COL_VM.prioridad]),
      meses,
    });
  }
  return items;
}
