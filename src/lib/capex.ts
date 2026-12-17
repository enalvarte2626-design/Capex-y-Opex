/** Una fila de BD_CAPEX ya tipada y con los montos convertidos a número (USD) — todas las
 *  columnas de la hoja, para el módulo de detalle. Los datos mensuales quedan crudos
 *  (real y proyectado por separado): el "mes de cierre" que decide dónde empieza el
 *  Forecast se aplica después, en `resolverProyecto`, para poder cambiarlo sin releer
 *  el Excel. */
export interface ProyectoCapex {
  /** Número de fila en la hoja de Excel (1-based), para poder editar esta fila puntual. */
  filaExcel: number;
  proyecto: string;
  subNegocio: string;
  grupoNegocio: string;
  detalle: string;
  avancePct: string;
  avance: string;
  categoria: string;
  prioridad: string;
  status: string;
  opex: string;
  recurso: string;
  responsable: string;
  tiempo: string;
  /** Gasto real por mes, en USD (índice 0 = enero … 11 = diciembre). */
  real: number[];
  /** Gasto proyectado por mes, en USD (índice 0 = enero … 11 = diciembre). */
  proyectado: number[];
  presupuestoAprobado: number;
  /** Problemas detectados en los datos crudos de esta línea (celdas con error de fórmula
   *  en el Excel, o un mes desproporcionado frente al Presupuesto Aprobado) — vacío si no
   *  hay nada raro. Ver lib/validacionPresupuesto.ts para el criterio exacto. */
  advertencias: string[];
}

/** ProyectoCapex ya resuelto para un mes de cierre concreto: real+proyectado combinados
 *  mes a mes, y Gasto real/Forecast/Diferencia calculados con ese corte. */
export interface ProyectoResuelto extends ProyectoCapex {
  meses: number[];
  gastoReal: number;
  forecast: number;
  diferencia: number;
}

/** Una fila de la hoja "Control de Facturas-Capex 25fEB". */
export interface FacturaCapex {
  filaExcel: number;
  periodoFacturado: string; // texto ya formateado (dd/mm/aaaa) para mostrar
  periodoFacturadoISO: string; // "aaaa-mm-dd", para poder editarlo con un <input type="date">
  recurso: string;
  proveedor: string;
  responsable: string;
  proyecto: string;
  /** Monto en USD — el que de verdad mueve el Gasto Real, sin importar en qué moneda se
   *  haya ingresado la factura (mismo criterio que OPEX). */
  monto: number;
  numeroFactura: string;
  registrado: string;
  comentarios: string;
  /** "PEN", "USD" o "EUR": en qué moneda ingresó la persona el monto — vacío en
   *  facturas registradas antes de que existiera el selector de moneda (esas siempre
   *  fueron el monto ya en USD, tal como pedía el formulario anterior). */
  moneda: "PEN" | "USD" | "EUR" | "";
  /** Equivalente en Soles sin IGV — si la factura se ingresó en Soles, es el valor real
   *  que escribió la persona; si se ingresó en Dólares o Euros, es un cálculo de
   *  referencia (monto USD × tipoCambio DE ESA FILA) para que el reporte siempre muestre
   *  ambas monedas. `null` en facturas de antes de este campo. */
  montoSoles: number | null;
  /** true si `montoSoles` es un cálculo de referencia (factura ingresada en USD o
   *  Euros), no el valor que la persona realmente escribió. */
  montoSolesEsCalculado: boolean;
  /** Tipo de cambio Soles↔Dólar usado para el equivalente en Soles de ESTA factura en
   *  particular — se guarda por fila para que el historial sea fiel aunque el tipo de
   *  cambio por defecto cambie después. Aplica a cualquier factura (PEN, USD o EUR). */
  tipoCambio: number | null;
  /** RUC del proveedor — opcional, solo aplica a proveedores peruanos. */
  ruc: string;
  /** Monto en Euros tal como lo escribió la persona — solo cuando la factura se
   *  ingresó en Euros; `null` en cualquier otro caso. */
  montoEuros: number | null;
  /** Tipo de cambio Euro→Dólar usado para convertir ESTA factura en particular — solo
   *  cuando se ingresó en Euros; `null` en cualquier otro caso. */
  tipoCambioEur: number | null;
  /** Mes (1-12) al que de verdad pertenece el gasto para el presupuesto — puede ser
   *  distinto al mes de `periodoFacturado` (ej. factura emitida en agosto por un
   *  servicio de julio). `null` solo si ni la columna "Mes Real" ni el viejo texto
   *  "Periodo X" en Comentarios (facturas de antes de esta columna) traen un mes válido. */
  mesReal: number | null;
  /** Fila de BD_CAPEX guardada de forma directa al registrar la factura (igual que
   *  "Fila Presupuesto" en OPEX) — `null` en facturas registradas antes de que existiera
   *  esta columna, que se siguen resolviendo por texto (ver resolverFacturaABDCapex). */
  filaProyecto: number | null;
}

export const NOMBRES_MES_CIERRE = [
  "Enero",
  "Febrero",
  "Marzo",
  "Abril",
  "Mayo",
  "Junio",
  "Julio",
  "Agosto",
  "Septiembre",
  "Octubre",
  "Noviembre",
  "Diciembre",
];

/**
 * Aplica el "mes de cierre" (1-12: último mes con Gasto Real cerrado) a un proyecto: de
 * ahí para atrás cuenta el Real, de ahí en adelante el Proyectado (Forecast) —
 * exclusivo, nunca los dos juntos. Un mes TODAVÍA ABIERTO ignora por completo cualquier
 * Real que ya tenga esa celda (ej. una factura vieja que sumó antes de que existiera
 * este corte, o algo escrito a mano en el Excel): mientras ese mes no se cierre de
 * verdad, para el Dashboard/Presupuesto sigue siendo 100% Forecast — nunca se mezcla
 * Real y Proyectado del mismo mes, ni se cuenta un Real que todavía no es definitivo.
 */
export function resolverProyecto(p: ProyectoCapex, mesCierre: number): ProyectoResuelto {
  const meses = p.real.map((real, i) => (i < mesCierre ? real : p.proyectado[i]));
  const gastoReal = p.real.slice(0, mesCierre).reduce((a, b) => a + b, 0);
  const forecast = p.proyectado.slice(mesCierre).reduce((a, b) => a + b, 0);
  const diferencia = p.presupuestoAprobado - gastoReal - forecast;
  return { ...p, meses, gastoReal, forecast, diferencia };
}

export function resolverProyectos(proyectos: ProyectoCapex[], mesCierre: number): ProyectoResuelto[] {
  return proyectos.map((p) => resolverProyecto(p, mesCierre));
}

/**
 * Encuentra a qué fila de BD_CAPEX (y qué mes) corresponde una factura.
 *
 * Primero intenta con `factura.filaProyecto` (la fila que la propia factura ya guarda de
 * forma directa desde que se registró, mismo criterio que usa OPEX) — si esa fila sigue
 * existiendo en BD_CAPEX, se usa tal cual, sin adivinar nada por texto. Esto es lo único
 * confiable cuando alguien edita el Proyecto/Detalle de esa fila DESPUÉS de haber
 * registrado la factura (algo que ya pasó en la práctica): el texto guardado en la
 * factura queda desactualizado, pero la fila sigue siendo la misma.
 *
 * Si la factura no tiene `filaProyecto` guardado (registrada antes de que existiera esa
 * columna), cae al criterio viejo: "Proyecto" = Detalle exacto de esa fila, y el mes de
 * "Mes Real" — o, para facturas más viejas todavía, el texto "Periodo {Mes}…" dentro de
 * Comentarios. Si no hay una coincidencia única, devuelve null — esas facturas no
 * permiten editar el Monto porque no se puede ajustar el Gasto Real con certeza.
 */
export function resolverFacturaABDCapex(
  factura: { proyecto: string; comentarios: string; mesReal: number | null; filaProyecto?: number | null },
  proyectos: ProyectoCapex[]
): { filaProyecto: number; mes: number } | null {
  let mes = factura.mesReal;
  if (mes == null) {
    const mesMatch = factura.comentarios.match(/Periodo\s+([A-Za-zÀ-ÿ]+)/i);
    if (!mesMatch) return null;
    const mesTexto = mesMatch[1].toLowerCase();
    const indiceMes = NOMBRES_MES_CIERRE.findIndex((n) => n.toLowerCase() === mesTexto);
    if (indiceMes === -1) return null;
    mes = indiceMes + 1;
  }
  if (mes < 1 || mes > 12) return null;

  if (factura.filaProyecto != null) {
    const existe = proyectos.some((p) => p.filaExcel === factura.filaProyecto);
    if (existe) return { filaProyecto: factura.filaProyecto, mes };
    // La fila guardada ya no existe (se borró esa fila de BD_CAPEX) — cae al criterio
    // por texto como último intento, en vez de rendirse directo.
  }

  const textoProyecto = factura.proyecto.trim().toLowerCase();
  if (!textoProyecto) return null;

  const coincidencias = proyectos.filter((p) => {
    const detalle = p.detalle.trim().toLowerCase();
    const nombre = p.proyecto.trim().toLowerCase();
    return (detalle && detalle === textoProyecto) || (!detalle && nombre === textoProyecto);
  });
  if (coincidencias.length !== 1) return null;

  return { filaProyecto: coincidencias[0].filaExcel, mes };
}

/** Lo mínimo que necesitan los cálculos de grupo/prioridad/trimestre — BD_CAPEX y la
 *  proyección de línea base (Proyeccion 2026_vm) comparten esta forma. */
export interface ItemConMeses {
  /** Nombre del proyecto, si la hoja lo trae (Proyeccion 2026_vm sí) — para poder
   *  identificar proyectos puntuales, ej. cuáles se corrieron de trimestre. */
  proyecto?: string;
  /** Detalle de la línea (Proyeccion 2026_vm trae varias filas por proyecto, una por
   *  Detalle/sub-tarea) — hace falta junto con `proyecto` para no mezclar líneas distintas
   *  del mismo proyecto al cruzarlas contra BD_CAPEX. */
  detalle?: string;
  grupoNegocio: string;
  prioridad: string;
  /** Gasto por mes en USD (índice 0 = enero … 11 = diciembre). */
  meses: number[];
}

export const NOMBRES_MES = [
  "Ene",
  "Feb",
  "Mar",
  "Abr",
  "May",
  "Jun",
  "Jul",
  "Ago",
  "Sep",
  "Oct",
  "Nov",
  "Dic",
];

export interface TotalesCapex {
  presupuestoAprobado: number;
  gastoReal: number;
  forecast: number;
  diferencia: number;
}

function sumarTotales(proyectos: ProyectoResuelto[]): TotalesCapex {
  return proyectos.reduce(
    (acc, p) => ({
      presupuestoAprobado: acc.presupuestoAprobado + p.presupuestoAprobado,
      gastoReal: acc.gastoReal + p.gastoReal,
      forecast: acc.forecast + p.forecast,
      diferencia: acc.diferencia + p.diferencia,
    }),
    { presupuestoAprobado: 0, gastoReal: 0, forecast: 0, diferencia: 0 }
  );
}

export interface GastoPorGrupo extends TotalesCapex {
  grupoNegocio: string;
}

/** Gasto agrupado por Grupo de Negocio (Emisivo/Receptivo/Transversal), ya filtrado por prioridad. */
export function gastoPorGrupoNegocio(proyectos: ProyectoResuelto[]): GastoPorGrupo[] {
  const grupos = new Map<string, ProyectoResuelto[]>();
  for (const p of proyectos) {
    const clave = p.grupoNegocio || "SIN GRUPO";
    if (!grupos.has(clave)) grupos.set(clave, []);
    grupos.get(clave)!.push(p);
  }
  return Array.from(grupos.entries())
    .map(([grupoNegocio, filas]) => ({ grupoNegocio, ...sumarTotales(filas) }))
    .sort((a, b) => b.presupuestoAprobado - a.presupuestoAprobado);
}

/**
 * Regla fija de Avance: el % solo toma 4 valores posibles en BD_CAPEX (selección, no un
 * número libre) — igual que la columna "Avance" del Excel (=IF(E=0%,"No iniciado",...)).
 * Se centraliza aquí porque tanto el detalle de BD_CAPEX como el indicador del Dashboard
 * necesitan el mismo criterio para contar/filtrar por avance.
 */
/** Redondea cualquier valor libre al bucket fijo más cercano (0 / 0.3 / 0.8 / 1). */
export function valorAvance(avancePct: string): number | null {
  const valor = parseFloat(String(avancePct).replace(",", "."));
  if (Number.isNaN(valor)) return null;
  if (valor >= 1) return 1;
  if (valor >= 0.8) return 0.8;
  if (valor >= 0.3) return 0.3;
  return 0;
}

/** "Suspendido" no es un % de avance — se guarda en la columna Status (para no tocar el
 *  número de Avance ni romper fórmulas del Excel que puedan leer ese % en 0-1). */
export const MARCA_SUSPENDIDO = "Suspendido";

export function estaSuspendido(status: string): boolean {
  return status.trim().toLowerCase() === MARCA_SUSPENDIDO.toLowerCase();
}

/** Clave fija de avance de una fila: "0" / "0.3" / "0.8" / "1" / "suspendido" — o
 *  "sin_dato" cuando el % no cae en ningún bucket reconocido (vacío, texto libre, etc.). */
export function claveAvance(p: { avancePct: string; status: string }): string {
  if (estaSuspendido(p.status)) return "suspendido";
  const valor = valorAvance(p.avancePct);
  return valor === null ? "sin_dato" : String(valor);
}

export const ORDEN_AVANCE = ["0", "0.3", "0.8", "1", "suspendido", "sin_dato"] as const;

/** Mismas claves/orden que ORDEN_AVANCE — un solo lugar para el texto de cada bucket. */
export const ETIQUETAS_AVANCE: Record<string, string> = {
  "0": "0% · No iniciado",
  "0.3": "30% · Iniciado",
  "0.8": "80% · Por culminar",
  "1": "100% · Culminado",
  suspendido: "Suspendido",
  sin_dato: "Sin dato",
};

/** Mismo color por bucket en todas partes (badge de fila en BD_CAPEX, indicador del
 *  Dashboard) — así "Culminado" siempre se ve verde, "Suspendido" siempre rosa, etc. */
export const COLORES_AVANCE: Record<string, { bg: string; color: string }> = {
  "0": { bg: "var(--bg)", color: "var(--texto-suave)" },
  "0.3": { bg: "#e3edfa", color: "#0f6cbd" },
  "0.8": { bg: "#fdecdc", color: "var(--alerta)" },
  "1": { bg: "#e3f3e3", color: "var(--exito)" },
  suspendido: { bg: "#f3f2f1", color: "var(--peligro)" },
  sin_dato: { bg: "var(--bg)", color: "var(--texto-suave)" },
};

export interface AvancePorGrupo {
  grupoNegocio: string;
  /** Cantidad de líneas (Proyecto+Detalle) por clave de avance — ver claveAvance. */
  conteos: Record<string, number>;
  total: number;
}

/** Cuenta cuántas líneas de BD_CAPEX, por Grupo de Negocio, caen en cada estado de Avance
 *  (No iniciado/Iniciado/Por culminar/Culminado/Suspendido/Sin dato) — para el indicador
 *  del Dashboard. Cuenta líneas (Proyecto+Detalle), el mismo criterio que ya usa el resto
 *  del dashboard (ej. gastoPorGrupoNegocio), no proyectos únicos. */
export function avancePorGrupoNegocio<T extends { grupoNegocio: string; avancePct: string; status: string }>(
  items: T[]
): AvancePorGrupo[] {
  const grupos = new Map<string, Record<string, number>>();
  for (const p of items) {
    const grupo = p.grupoNegocio || "SIN GRUPO";
    if (!grupos.has(grupo)) grupos.set(grupo, {});
    const conteos = grupos.get(grupo)!;
    const clave = claveAvance(p);
    conteos[clave] = (conteos[clave] ?? 0) + 1;
  }
  return Array.from(grupos.entries())
    .map(([grupoNegocio, conteos]) => ({
      grupoNegocio,
      conteos,
      total: Object.values(conteos).reduce((a, b) => a + b, 0),
    }))
    .sort((a, b) => b.total - a.total);
}

export interface PrioridadDisponible {
  valor: string;
  cantidad: number;
}

/** Lista las prioridades presentes en los datos, para armar el filtro dinámicamente. */
export function prioridadesDisponibles<T extends { prioridad: string }>(items: T[]): PrioridadDisponible[] {
  const conteo = new Map<string, number>();
  for (const p of items) {
    const clave = p.prioridad || "Sin prioridad";
    conteo.set(clave, (conteo.get(clave) ?? 0) + 1);
  }
  return Array.from(conteo.entries())
    .map(([valor, cantidad]) => ({ valor, cantidad }))
    .sort((a, b) => a.valor.localeCompare(b.valor, "es", { numeric: true }));
}

export function filtrarPorPrioridad<T extends { prioridad: string }>(items: T[], prioridades: string[]): T[] {
  if (prioridades.length === 0) return items;
  const set = new Set(prioridades);
  return items.filter((p) => set.has(p.prioridad || "Sin prioridad"));
}

const TRIMESTRES = [
  [0, 1, 2],
  [3, 4, 5],
  [6, 7, 8],
  [9, 10, 11],
] as const;

export interface FilaTrimestral {
  prioridad: string;
  t: [number, number, number, number];
  total: number;
  /** Mismo gasto pero mes a mes (índice 0 = enero … 11 = diciembre) — para poder abrir
   *  el detalle de un trimestre que todavía mezcla meses reales con proyectados. */
  meses: number[];
}

export interface GrupoTrimestral {
  grupoNegocio: string;
  filas: FilaTrimestral[];
  subtotal: FilaTrimestral;
}

export interface PanoramaTrimestral {
  grupos: GrupoTrimestral[];
  total: FilaTrimestral;
}

export function mesesATrimestres(meses: number[]): [number, number, number, number] {
  return TRIMESTRES.map((idx) => idx.reduce<number>((suma, i) => suma + (meses[i] ?? 0), 0)) as [
    number,
    number,
    number,
    number,
  ];
}

function sumarFilas(filas: FilaTrimestral[]): FilaTrimestral {
  const t: [number, number, number, number] = [0, 0, 0, 0];
  const meses = Array(12).fill(0) as number[];
  let total = 0;
  for (const f of filas) {
    for (let i = 0; i < 4; i++) t[i] += f.t[i];
    f.meses.forEach((v, i) => {
      meses[i] += v;
    });
    total += f.total;
  }
  return { prioridad: "", t, total, meses };
}

/**
 * Panorama por Grupo de Negocio × Prioridad × Trimestre, igual a como se ve en la hoja
 * "RESUMEN CAPEX" (tablas "RESUMEN PANORAMA PROYECTADO/ACTUAL 2026"). Sirve tanto para la
 * proyección de línea base (Proyeccion 2026_vm) como para lo que se está gastando ahora
 * (BD_CAPEX) — ambas comparten la forma `ItemConMeses`.
 */
export function panoramaTrimestral(items: ItemConMeses[]): PanoramaTrimestral {
  const porGrupo = new Map<string, Map<string, ItemConMeses[]>>();
  for (const item of items) {
    const grupo = item.grupoNegocio || "SIN GRUPO";
    const prioridad = item.prioridad || "Sin prioridad";
    if (!porGrupo.has(grupo)) porGrupo.set(grupo, new Map());
    const porPrioridad = porGrupo.get(grupo)!;
    if (!porPrioridad.has(prioridad)) porPrioridad.set(prioridad, []);
    porPrioridad.get(prioridad)!.push(item);
  }

  const grupos: GrupoTrimestral[] = Array.from(porGrupo.entries())
    .map(([grupoNegocio, porPrioridad]) => {
      const filas: FilaTrimestral[] = Array.from(porPrioridad.entries())
        .map(([prioridad, filasItems]) => {
          const meses = Array(12).fill(0) as number[];
          for (const item of filasItems) {
            item.meses.forEach((v, i) => {
              meses[i] += v;
            });
          }
          const t = mesesATrimestres(meses);
          return { prioridad, t, total: t.reduce((a, b) => a + b, 0), meses };
        })
        .sort((a, b) => a.prioridad.localeCompare(b.prioridad, "es", { numeric: true }));
      return { grupoNegocio, filas, subtotal: { ...sumarFilas(filas), prioridad: "" } };
    })
    .sort((a, b) => b.subtotal.total - a.subtotal.total);

  const total = sumarFilas(grupos.map((g) => g.subtotal));
  return { grupos, total };
}

/** T1 = Ene-Mar, T2 = Abr-Jun, T3 = Jul-Sep, T4 = Oct-Dic. */
export function trimestreDeMes(indiceMes: number): number {
  return Math.floor(indiceMes / 3) + 1;
}

/** De los meses que todavía son Forecast (desde `mesCierre` en adelante), cuáles
 *  concretamente tienen algo proyectado (>0) — y en qué trimestre(s) caen. Una línea
 *  puede repartir su Forecast en varios meses/trimestres a la vez. */
export function mesesConForecast(p: { proyectado: number[] }, mesCierre: number): { meses: string; trimestres: string } {
  const indices: number[] = [];
  for (let m = mesCierre; m < 12; m++) {
    if (p.proyectado[m] > 0.005) indices.push(m);
  }
  const meses = indices.map((m) => NOMBRES_MES[m]).join(", ");
  const trimestres = Array.from(new Set(indices.map(trimestreDeMes)))
    .sort((a, b) => a - b)
    .map((t) => `T${t}`)
    .join(", ");
  return { meses: meses || "—", trimestres: trimestres || "—" };
}
