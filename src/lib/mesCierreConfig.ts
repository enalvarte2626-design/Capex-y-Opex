import type { ArchivoResuelto, ConfiguracionSharePoint } from "./sharepoint";
import {
  ErrorSharePoint,
  crearArchivo,
  crearHojaSiNoExiste,
  descargarContenido,
  escribirCelda,
  escribirColumna,
  leerCelda,
  listarNombresCarpeta,
} from "./sharepoint";
import { MES_CIERRE_POR_DEFECTO } from "./opex-constantes";
import { COL_FACTURAS_OPEX, COL_PPTO_OPEX, extraerFacturasOpex, extraerPresupuestoOpex } from "./opex-parse";
import { COL_BD, COL_FACTURAS, extraerFacturas, extraerProyectos, leerCeldaCruda, leerWorkbook, ultimaFilaConDatos } from "./capex-parse";
import { columnaALetra } from "./capex-editable";
import { NOMBRES_MES_CIERRE, resolverFacturaABDCapex } from "./capex";

/**
 * "Mes de cierre" (1-12) guardado EN EL PROPIO EXCEL — no en localStorage ni en código —
 * para que sea un solo valor real, compartido por cualquiera que use la app: el mismo
 * que separa Real de Forecast en el Dashboard, y el que decide si una factura nueva
 * suma o no al Gasto Real al registrarla (ver /api/opex/facturas/registrar).
 *
 * Antes esto era una constante fija en el código (MES_CIERRE_POR_DEFECTO) que solo yo
 * podía cambiar editando y desplegando. Ahora vive en una hoja chica del Excel
 * ("Config App"), así que el usuario lo cierra él mismo desde un botón en Presupuesto
 * OPEX, sin depender de un cambio de código para cada mes que se cierre.
 */
const HOJA_CONFIG = "Config App";
const CELDA_ETIQUETA = "A1";
const CELDA_VALOR = "B1";

/** Mes de cierre actual — si la hoja "Config App" todavía no existe (nadie cerró ningún
 *  mes desde el botón todavía), usa `valorPorDefecto` como punto de partida (OPEX pasa
 *  MES_CIERRE_POR_DEFECTO; CAPEX pasa lo que sugiera el nombre del archivo actual, ver
 *  /api/capex/mes-cierre, para no "perder" de golpe los meses que ya estaban cerrados
 *  según el patrón "N+M" del archivo). */
export async function leerMesCierre(
  config: ConfiguracionSharePoint,
  archivo: ArchivoResuelto,
  valorPorDefecto: number = MES_CIERRE_POR_DEFECTO
): Promise<number> {
  try {
    const valor = await leerCelda(config, archivo, HOJA_CONFIG, CELDA_VALOR);
    if (Number.isInteger(valor) && valor >= 1 && valor <= 12) return valor;
  } catch {
    // La hoja "Config App" todavía no existe — nadie cerró ningún mes desde el botón.
  }
  return valorPorDefecto;
}

/** "Control Capex Forecast 8+4.xlsm" → 8 — el patrón "N+M" del nombre del archivo en
 *  vivo de CAPEX, usado como valor de arranque de `leerMesCierre` la primera vez (antes
 *  de que exista la hoja "Config App" en ese archivo). Un archivo sin ese patrón se
 *  trata como 0 meses cerrados. */
export function mesesCerradosPorNombreArchivo(nombre: string): number {
  const m = nombre.match(/(\d+)\s*\+\s*(\d+)/);
  return m ? Number(m[1]) : 0;
}

/** Guarda un nuevo mes de cierre — crea la hoja "Config App" la primera vez que hace falta. */
export async function escribirMesCierre(config: ConfiguracionSharePoint, archivo: ArchivoResuelto, mes: number): Promise<void> {
  await crearHojaSiNoExiste(config, archivo, HOJA_CONFIG);
  await escribirCelda(
    config,
    archivo,
    HOJA_CONFIG,
    CELDA_ETIQUETA,
    "Mes de cierre (1-12) — el último mes con Gasto Real ya cerrado. Se edita solo desde el botón \"Cerrar mes\" en Presupuesto OPEX, no a mano acá."
  );
  await escribirCelda(config, archivo, HOJA_CONFIG, CELDA_VALOR, mes);
}

/** "Presupuesto 2026.xlsx" + cerrados=8 → "Presupuesto 2026 8+4.xlsx" — mismo patrón
 *  "N+M" que ya usa CAPEX para sus archivos de cierre (N meses cerrados, M restantes en
 *  el año). Usada por `generarArchivoDeCierreOpex` para nombrar la copia nueva. */
export function construirNombreCierre(nombreActual: string, cerrados: number): string {
  const restantes = 12 - cerrados;
  const patronNM = /\d+\s*\+\s*\d+/;
  if (patronNM.test(nombreActual)) {
    return nombreActual.replace(patronNM, `${cerrados}+${restantes}`);
  }
  const punto = nombreActual.lastIndexOf(".");
  const base = punto === -1 ? nombreActual : nombreActual.slice(0, punto);
  const extension = punto === -1 ? "" : nombreActual.slice(punto);
  return `${base} ${cerrados}+${restantes}${extension}`;
}

/**
 * Reescribe la fórmula de FORECAST (columna AK de "Presupuesto 2026", con referencias de
 * Tabla de Excel `[@[Gasto Proyectado <Mes>]]`) para que sume solo los meses que de
 * verdad quedan por delante de `mesCorte` — en el ARCHIVO que se le pase (puede ser el
 * archivo en vivo, para mantenerlo al día apenas cambia el mes de cierre, o una copia
 * recién creada, como hace `generarArchivoDeCierreOpex`).
 *
 * Por qué hace falta: esa fórmula es fija — suma los meses que estaban por delante del
 * cierre EN EL MOMENTO en que se escribió, y nunca se actualiza sola cuando cambia el
 * mes de cierre (que vive en otra hoja, "Config App", que ninguna fórmula de Excel
 * conoce) — ni al cerrar un mes más NI AL REABRIR UNO — por eso tanto "Cerrar mes" como
 * "Reabrir mes" llaman a esta función sobre el archivo en vivo, no solo
 * "Generar archivo de cierre".
 */
async function reescribirFormulaForecastOpex(config: ConfiguracionSharePoint, archivo: ArchivoResuelto, mesCorte: number): Promise<void> {
  const hoja = process.env.SP_OPEX_HOJA_PRESUPUESTO?.trim() || "Presupuesto 2026";
  const contenido = await descargarContenido(config, archivo);
  const wb = leerWorkbook(contenido);
  const lineas = extraerPresupuestoOpex(wb, hoja);
  const filasLinea = new Set(lineas.map((l) => l.filaExcel));
  const ultimaFila = ultimaFilaConDatos(wb, hoja);

  const colForecast = columnaALetra(COL_PPTO_OPEX.presupuestoAprobado + 2); // AK — dos después de AI (Presupuesto Aprobado)
  // Meses que quedan POR DELANTE de mesCorte (ej. cerrado Octubre -> Noviembre y
  // Diciembre) — esos son los únicos que la fórmula de Forecast debe seguir sumando.
  const mesesRestantes = Array.from({ length: 12 - mesCorte }, (_, i) => mesCorte + i + 1);
  // Columnas de "Gasto Proyectado <mes>" (ej. Noviembre=AE, Diciembre=AG) por número de
  // columna — para armar la fórmula con referencias de celda normales ("=SUMA(AE2+AG2)"),
  // NO con referencias de Tabla de Excel ("[@[Gasto Proyectado Diciembre]]"): esas
  // últimas se rompen con "#¿NOMBRE?" al escribirse por esta misma API (funcionan bien
  // si alguien las teclea a mano en Excel, pero no si se escriben así por Graph) — esto
  // es justo lo que pasó la primera vez que se armó este arreglo.
  const columnasProyectadoRestantes = mesesRestantes.map((m) => columnaALetra(COL_PPTO_OPEX.primerMesProyectado + (m - 1) * 2));

  const valoresColumna: Array<string | number> = [];
  for (let fila = 2; fila <= ultimaFila; fila++) {
    if (!filasLinea.has(fila)) {
      // Filas que no son una línea de gasto (vacías, o algún subtotal suelto): se
      // preservan tal cual, igual que ya hace CAPEX en su propio cierre.
      valoresColumna.push(leerCeldaCruda(wb, hoja, `${colForecast}${fila}`));
      continue;
    }
    valoresColumna.push(
      columnasProyectadoRestantes.length > 0
        ? `=SUMA(${columnasProyectadoRestantes.map((c) => `${c}${fila}`).join("+")})`
        : 0
    );
  }

  await escribirColumna(config, archivo, hoja, colForecast, 2, ultimaFila, valoresColumna);
}

/**
 * Suma de golpe, al Gasto Real de "Presupuesto 2026", TODAS las facturas de OPEX del mes
 * `mes` que quedaron "pendiente de cierre" al registrarlas (ver
 * /api/opex/facturas/registrar) — se llama justo al CERRAR ese mes, nunca al reabrirlo.
 * Agrupa por línea presupuestal (ya guardada en cada factura, sin ambigüedad) y hace una
 * sola suma por línea, no una escritura por factura. Cada factura aplicada pasa a
 * "ok (sumado al cerrar <mes>)" — así, si el mes se reabre y se cierra de nuevo más
 * adelante, esta misma función solo vuelve a sumar las facturas NUEVAS que se hayan
 * registrado mientras tanto, nunca las que ya se aplicaron antes (evita sumar dos veces).
 */
async function aplicarFacturasPendientesOpex(config: ConfiguracionSharePoint, archivo: ArchivoResuelto, mes: number): Promise<void> {
  const hojaPresupuesto = process.env.SP_OPEX_HOJA_PRESUPUESTO?.trim() || "Presupuesto 2026";
  const hojaFacturas = process.env.SP_OPEX_HOJA_FACTURAS?.trim() || "Facturas Opex - App";

  const contenido = await descargarContenido(config, archivo);
  const wb = leerWorkbook(contenido);
  const facturas = extraerFacturasOpex(wb, hojaFacturas).filter((f) => f.mes === mes && f.registrado === "pendiente de cierre");
  if (facturas.length === 0) return;

  const porLinea = new Map<number, number>();
  const facturasSinLinea: number[] = [];
  for (const f of facturas) {
    if (!f.filaPresupuesto) {
      facturasSinLinea.push(f.filaExcel);
      continue;
    }
    porLinea.set(f.filaPresupuesto, (porLinea.get(f.filaPresupuesto) ?? 0) + f.monto);
  }

  const colReal = columnaALetra(COL_PPTO_OPEX.primerMesReal + (mes - 1) * 2);
  for (const [filaPresupuesto, suma] of porLinea) {
    const direccionReal = `${colReal}${filaPresupuesto}`;
    const valorActual = await leerCelda(config, archivo, hojaPresupuesto, direccionReal);
    await escribirCelda(config, archivo, hojaPresupuesto, direccionReal, valorActual + suma);
  }

  const colRegistrado = columnaALetra(COL_FACTURAS_OPEX.registrado);
  const nombreMes = NOMBRES_MES_CIERRE[mes - 1];
  for (const f of facturas) {
    if (facturasSinLinea.includes(f.filaExcel)) continue; // se avisan aparte, quedan "pendiente" para revisar a mano
    await escribirCelda(config, archivo, hojaFacturas, `${colRegistrado}${f.filaExcel}`, `ok (sumado al cerrar ${nombreMes})`);
  }

  if (facturasSinLinea.length > 0) {
    throw new ErrorSharePoint(
      `${nombreMes} se cerró y se sumaron las facturas con línea de gasto guardada, pero ${facturasSinLinea.length} factura(s) (fila ${facturasSinLinea.join(", fila ")}) no tienen guardada la línea de gasto — revísalas a mano, quedaron en el historial sin sumar.`
    );
  }
}

/** Cierra o reabre un mes (ver `escribirMesCierre`) Y mantiene al día la fórmula de
 *  FORECAST del archivo en vivo — así nunca queda desincronizada, ni al avanzar ni al
 *  retroceder el marcador. Al CERRAR (nunca al reabrir) también aplica de golpe todas
 *  las facturas de ese mes que quedaron "pendiente de cierre" al registrarlas. Reemplaza
 *  llamar a `escribirMesCierre` directo desde las rutas de la API.
 */
export async function escribirMesCierreYActualizarForecast(
  config: ConfiguracionSharePoint,
  archivo: ArchivoResuelto,
  mes: number,
  /** true = este cambio CIERRA un mes (avanza el marcador) — aplica las facturas
   *  pendientes de ese mes. false = lo REABRE (retrocede) — no toca ninguna factura. */
  esCierre: boolean
): Promise<void> {
  await escribirMesCierre(config, archivo, mes);
  await reescribirFormulaForecastOpex(config, archivo, mes);
  if (esCierre) {
    await aplicarFacturasPendientesOpex(config, archivo, mes);
  }
}

const HOJA_FACTURAS_CAPEX = "Control de Facturas-Capex 25fEB";

/**
 * Igual que `aplicarFacturasPendientesOpex`, pero para CAPEX: suma de golpe, al Gasto
 * Real de BD_CAPEX, todas las facturas del mes `mes` que quedaron "pendiente de cierre"
 * al registrarlas (ver /api/facturas/registrar) — se llama justo al CERRAR ese mes. A
 * diferencia de OPEX, una factura de CAPEX no guarda la fila de BD_CAPEX de forma
 * directa — hay que resolverla por texto (mismo criterio que ya usa `editar-monto`,
 * `resolverFacturaABDCapex`); si no se puede resolver con certeza, esa factura queda
 * "pendiente" para revisar a mano, nunca se adivina.
 */
async function aplicarFacturasPendientesCapex(config: ConfiguracionSharePoint, archivo: ArchivoResuelto, mes: number): Promise<void> {
  const hojaProyectos = process.env.SP_CAPEX_HOJA?.trim() || "BD_CAPEX";

  const contenido = await descargarContenido(config, archivo);
  const wb = leerWorkbook(contenido);
  const proyectos = extraerProyectos(wb, hojaProyectos);
  const facturas = extraerFacturas(wb, HOJA_FACTURAS_CAPEX).filter((f) => f.mesReal === mes && f.registrado === "pendiente de cierre");
  if (facturas.length === 0) return;

  const porProyecto = new Map<number, number>();
  const facturasSinResolver: number[] = [];
  for (const f of facturas) {
    const resolucion = resolverFacturaABDCapex(f, proyectos);
    if (!resolucion) {
      facturasSinResolver.push(f.filaExcel);
      continue;
    }
    porProyecto.set(resolucion.filaProyecto, (porProyecto.get(resolucion.filaProyecto) ?? 0) + f.monto);
  }

  const colReal = columnaALetra(COL_BD.primerMesReal + (mes - 1) * 2);
  for (const [filaProyecto, suma] of porProyecto) {
    const direccionReal = `${colReal}${filaProyecto}`;
    const valorActual = await leerCelda(config, archivo, hojaProyectos, direccionReal);
    await escribirCelda(config, archivo, hojaProyectos, direccionReal, valorActual + suma);
  }

  const colRegistrado = columnaALetra(COL_FACTURAS.registrado);
  const nombreMes = NOMBRES_MES_CIERRE[mes - 1];
  for (const f of facturas) {
    if (facturasSinResolver.includes(f.filaExcel)) continue; // se avisan aparte, quedan "pendiente" para revisar a mano
    await escribirCelda(config, archivo, HOJA_FACTURAS_CAPEX, `${colRegistrado}${f.filaExcel}`, `ok (sumado al cerrar ${nombreMes})`);
  }

  if (facturasSinResolver.length > 0) {
    throw new ErrorSharePoint(
      `${nombreMes} se cerró y se sumaron las facturas que se pudieron identificar, pero ${facturasSinResolver.length} factura(s) (fila ${facturasSinResolver.join(", fila ")}) no se pueden emparejar con certeza a un proyecto/mes de BD_CAPEX — revísalas a mano, quedaron en el historial sin sumar.`
    );
  }
}

/** Igual que `escribirMesCierreYActualizarForecast`, pero para CAPEX — CAPEX no
 *  mantiene al día ninguna fórmula de Forecast desde acá (eso sigue siendo responsabilidad
 *  de "Generar archivo de cierre" en /api/capex/cerrar-mes, sin cambios). */
export async function escribirMesCierreCapexYAplicarPendientes(
  config: ConfiguracionSharePoint,
  archivo: ArchivoResuelto,
  mes: number,
  /** true = este cambio CIERRA un mes (avanza el marcador) — aplica las facturas
   *  pendientes de ese mes. false = lo REABRE (retrocede) — no toca ninguna factura. */
  esCierre: boolean
): Promise<void> {
  await escribirMesCierre(config, archivo, mes);
  if (esCierre) {
    await aplicarFacturasPendientesCapex(config, archivo, mes);
  }
}

/**
 * Genera el archivo del siguiente cierre de OPEX: una COPIA del archivo en vivo, con el
 * nombre que sigue en la numeración "N+M" (ej. "8+4" → "9+3") — mismo criterio que
 * "Generar archivo de cierre" en CAPEX. El archivo actual NO se toca (nunca se renombra
 * ni se modifica), así que queda protegido tal como se presentó; el nuevo archivo pasa a
 * ser "el vivo" en cuanto la app lo detecta (mayor N en la carpeta). Esto ya no es
 * necesario para que la fórmula de Forecast quede bien (eso lo mantiene al día
 * `escribirMesCierreYActualizarForecast` en cada cierre/reapertura) — generar el archivo
 * ahora es solo para quedarse con una copia archivada del momento del cierre.
 */
export async function generarArchivoDeCierreOpex(
  config: ConfiguracionSharePoint,
  archivo: ArchivoResuelto
): Promise<{ archivo: string }> {
  const mesCierreActual = await leerMesCierre(config, archivo);
  if (mesCierreActual >= 12) {
    throw new ErrorSharePoint("Ya no quedan meses por cerrar este año.");
  }
  const nuevoNombre = construirNombreCierre(archivo.nombre, mesCierreActual + 1);
  if (nuevoNombre.toLowerCase() === archivo.nombre.toLowerCase()) {
    throw new ErrorSharePoint(`El archivo ya se llama "${nuevoNombre}".`);
  }

  const existentes = await listarNombresCarpeta(config, archivo.driveId, archivo.carpetaId);
  if (existentes.some((n) => n.toLowerCase() === nuevoNombre.toLowerCase())) {
    throw new ErrorSharePoint(`Ya existe un archivo llamado "${nuevoNombre}" en esa carpeta.`);
  }

  const contenido = await descargarContenido(config, archivo);
  const nuevoArchivo = await crearArchivo(config, archivo.driveId, archivo.carpetaId, nuevoNombre, contenido);
  // El archivo nuevo es una copia exacta del en vivo — si ese ya tenía la fórmula de
  // Forecast al día (ahora siempre la tiene), no haría falta tocar nada más; se
  // reescribe igual para no depender de eso.
  await reescribirFormulaForecastOpex(config, nuevoArchivo, mesCierreActual);
  return { archivo: nuevoArchivo.nombre };
}
