import { NextResponse } from "next/server";
import {
  ErrorSharePoint,
  agregarFilaTabla,
  asegurarTablaEnHoja,
  camposFaltantesOpex,
  crearHojaSiNoExiste,
  descargarContenido,
  escribirFila,
  obtenerConfiguracionOpex,
  resolverArchivoPorShareUrl,
} from "@/lib/sharepoint";
import {
  ENCABEZADOS_FACTURAS_OPEX,
  ENCABEZADOS_MONTO_EUROS_OPEX,
  extraerFacturasOpex,
  extraerPresupuestoOpex,
} from "@/lib/opex-parse";
import { fechaAExcelSerial, leerWorkbook } from "@/lib/capex-parse";
import { columnaALetra } from "@/lib/capex-editable";
import { TIPO_CAMBIO_EUR_POR_DEFECTO, TIPO_CAMBIO_POR_DEFECTO } from "@/lib/opex-constantes";
import { leerMesCierre } from "@/lib/mesCierreConfig";

/** Encabezados completos de la hoja de facturas, incluido el soporte de Euros agregado
 *  después — se usan juntos para crear/ensanchar la Tabla de Excel de una sola vez. */
const ENCABEZADOS_FACTURAS_OPEX_COMPLETO = [...ENCABEZADOS_FACTURAS_OPEX, ...ENCABEZADOS_MONTO_EUROS_OPEX];

export const dynamic = "force-dynamic";

export async function GET() {
  const config = obtenerConfiguracionOpex();
  const faltantes = camposFaltantesOpex(config);
  if (faltantes.length > 0) {
    return NextResponse.json({ error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` }, { status: 500 });
  }

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const contenido = await descargarContenido(config, archivo);
    const wb = leerWorkbook(contenido);

    const hojaPresupuesto = process.env.SP_OPEX_HOJA_PRESUPUESTO?.trim() || "Presupuesto 2026";
    const hojaFacturas = process.env.SP_OPEX_HOJA_FACTURAS?.trim() || "Facturas Opex - App";

    const lineas = extraerPresupuestoOpex(wb, hojaPresupuesto);
    const facturas = extraerFacturasOpex(wb, hojaFacturas).sort((a, b) => b.filaExcel - a.filaExcel);

    return NextResponse.json({
      lineas: lineas.map((l) => ({
        filaExcel: l.filaExcel,
        grupoGasto: l.grupoNegocio,
        subgrupoGasto: l.prioridad,
        lineaGasto: l.proyecto,
        responsable: l.responsable,
      })),
      facturas,
      actualizadoEn: new Date().toISOString(),
    });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}

interface CuerpoRegistro {
  filaPresupuesto: number;
  mes: number; // 1-12
  /** En qué moneda ingresó la persona `monto` — "PEN" (Soles sin IGV, se convierte acá
   *  a USD), "USD" (ya viene en dólares, se usa tal cual) o "EUR" (se convierte con el
   *  tipo de cambio Euro→Dólar de la app). */
  moneda: "PEN" | "USD" | "EUR";
  /** El valor tal cual lo escribió la persona, en la moneda indicada por `moneda`. */
  monto: number;
  proveedor: string;
  numeroComprobante: string;
  comentario?: string;
  /** RUC del proveedor — opcional, solo aplica a proveedores peruanos. */
  ruc?: string;
}

/**
 * Registra una factura de OPEX desde cero (la hoja "Facturas Opex - App" no existía
 * antes de este módulo — se crea sola la primera vez que hace falta, con encabezados).
 * La línea de gasto se elige de antemano (Grupo→Subgrupo→Línea, ya resuelta a una fila
 * puntual de "Presupuesto 2026") — nunca se adivina por texto.
 *
 * NUNCA suma al Gasto Real acá mismo — solo queda en el historial, marcada "pendiente de
 * cierre" (o "mes pasado" si el mes ya estaba cerrado). El Gasto Real del mes se actualiza
 * de una sola vez, con el total de todas las facturas pendientes de ese mes, recién
 * cuando el mes se cierra (ver /api/opex/mes-cierre) — así el Dashboard nunca mezcla
 * gasto todavía corregible con el gasto ya definitivo de un mes cerrado.
 *
 * El monto se puede ingresar en Soles SIN IGV (así llegan la mayoría de las facturas
 * locales) o directo en Dólares (para proveedores extranjeros que ya facturan en USD).
 * Cuando es en Soles, se convierte acá a USD con el tipo de cambio fijo de la app
 * (`TIPO_CAMBIO_POR_DEFECTO`, hoy 3.4) — ese USD es el que de verdad se suma al Gasto
 * Real; nunca se confía en un monto en USD calculado del lado del navegador.
 */
export async function POST(request: Request) {
  const config = obtenerConfiguracionOpex();
  const faltantes = camposFaltantesOpex(config);
  if (faltantes.length > 0) {
    return NextResponse.json({ error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` }, { status: 500 });
  }

  const cuerpo = (await request.json().catch(() => null)) as CuerpoRegistro | null;
  if (!cuerpo) return NextResponse.json({ error: "Cuerpo inválido." }, { status: 400 });

  const { filaPresupuesto, mes, moneda, monto: montoIngresado, proveedor, numeroComprobante, comentario, ruc } = cuerpo;

  if (!Number.isInteger(filaPresupuesto) || filaPresupuesto < 2) {
    return NextResponse.json({ error: "Línea de gasto inválida." }, { status: 400 });
  }
  if (!Number.isInteger(mes) || mes < 1 || mes > 12) {
    return NextResponse.json({ error: "Mes inválido." }, { status: 400 });
  }
  if (moneda !== "PEN" && moneda !== "USD" && moneda !== "EUR") {
    return NextResponse.json({ error: "Moneda inválida." }, { status: 400 });
  }
  // Negativo se permite a propósito: es como se registra un descuento o nota de crédito
  // (resta del Gasto Real en vez de sumar, más abajo). Solo 0 no tiene sentido.
  if (!Number.isFinite(montoIngresado) || montoIngresado === 0) {
    const nombreMoneda = moneda === "PEN" ? "en Soles" : moneda === "EUR" ? "en Euros" : "en dólares";
    return NextResponse.json(
      { error: `El monto ${nombreMoneda} no puede ser 0 (usa negativo para un descuento o nota de crédito).` },
      { status: 400 }
    );
  }
  if (!proveedor?.trim()) {
    return NextResponse.json({ error: "Falta el Proveedor." }, { status: 400 });
  }

  const tipoCambio = TIPO_CAMBIO_POR_DEFECTO; // Soles↔Dólar — aplica siempre, sin importar la moneda ingresada
  const tipoCambioEur = TIPO_CAMBIO_EUR_POR_DEFECTO; // Euro↔Dólar — solo aplica si moneda === "EUR"
  if (!Number.isFinite(tipoCambio) || tipoCambio <= 0 || !Number.isFinite(tipoCambioEur) || tipoCambioEur <= 0) {
    // No debería pasar nunca (son constantes fijas), pero si algún día vuelven a
    // resolverse mal en el bundle del servidor, mejor fallar fuerte acá que guardar un
    // Monto (USD) en null/0 sin que nadie se entere.
    return NextResponse.json({ error: "Tipo de cambio inválido en el servidor." }, { status: 500 });
  }
  // El USD es siempre lo que de verdad mueve el Gasto Real. Si la persona ya ingresó en
  // dólares, se usa tal cual; en Soles se divide por el tipo de cambio Soles↔Dólar; en
  // Euros se multiplica por el tipo de cambio Euro↔Dólar (1 EUR vale más que 1 USD).
  // "Monto Soles"/"Monto Euros" solo se guardan cuando la factura de verdad se originó
  // en esa moneda — no tiene sentido inventar un equivalente para una que ya vino en USD.
  const monto =
    moneda === "USD"
      ? Math.round(montoIngresado * 100) / 100
      : moneda === "EUR"
        ? Math.round(montoIngresado * tipoCambioEur * 100) / 100
        : Math.round((montoIngresado / tipoCambio) * 100) / 100;
  const montoSoles = moneda === "PEN" ? montoIngresado : null;
  const montoEuros = moneda === "EUR" ? montoIngresado : null;

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const hojaPresupuesto = process.env.SP_OPEX_HOJA_PRESUPUESTO?.trim() || "Presupuesto 2026";
    const hojaFacturas = process.env.SP_OPEX_HOJA_FACTURAS?.trim() || "Facturas Opex - App";

    // Una factura NUNCA suma al Gasto Real de Presupuesto 2026 al registrarla — ni
    // siquiera la de un mes todavía abierto. Queda en el historial de "Facturas Opex -
    // App" como "pendiente de cierre", y recién se suma TODA DE GOLPE cuando ese mes se
    // cierra de verdad (ver /api/opex/mes-cierre) — así el Dashboard nunca mezcla gasto
    // "provisional" de un mes que todavía se puede seguir corrigiendo con el gasto ya
    // definitivo. Un mes YA cerrado (`esMesPasado`) sigue frozen para siempre: la factura
    // queda en el historial pero nunca se suma (ni ahora ni después), porque ese
    // presupuesto ya se presentó como cerrado.
    const mesCierre = await leerMesCierre(config, archivo);
    const esMesPasado = mes <= mesCierre;

    const contenido = await descargarContenido(config, archivo);
    const wb = leerWorkbook(contenido);
    const lineas = extraerPresupuestoOpex(wb, hojaPresupuesto);
    const linea = lineas.find((l) => l.filaExcel === filaPresupuesto);
    if (!linea) {
      return NextResponse.json({ error: `No se encontró esa línea de gasto en ${hojaPresupuesto}.` }, { status: 404 });
    }

    await crearHojaSiNoExiste(config, archivo, hojaFacturas);
    const contenidoActualizado = await descargarContenido(config, archivo);
    const wbActualizado = leerWorkbook(contenidoActualizado);
    const hojaExisteConDatos = wbActualizado.Sheets[hojaFacturas]?.["!ref"] != null;
    if (!hojaExisteConDatos) {
      await escribirFila(
        config,
        archivo,
        hojaFacturas,
        1,
        "A",
        columnaALetra(ENCABEZADOS_FACTURAS_OPEX_COMPLETO.length - 1),
        ENCABEZADOS_FACTURAS_OPEX_COMPLETO
      );
    }
    // Asegura que la hoja tenga una Tabla de Excel real antes de agregar la fila — ver
    // el comentario de `agregarFilaTabla` en sharepoint.ts sobre por qué esto reemplaza
    // el cálculo manual de "última fila + 1" (tenía una condición de carrera real: dos
    // facturas registradas seguidas podían pisarse entre sí en la misma fila).
    await asegurarTablaEnHoja(config, archivo, hojaFacturas, ENCABEZADOS_FACTURAS_OPEX_COMPLETO);
    await agregarFilaTabla(config, archivo, hojaFacturas, [
      fechaAExcelSerial(new Date()),
      linea.grupoNegocio,
      linea.prioridad,
      linea.proyecto,
      filaPresupuesto,
      mes,
      monto,
      proveedor.trim(),
      numeroComprobante?.trim() ?? "",
      linea.responsable,
      comentario?.trim() ?? "",
      esMesPasado ? "ok (mes pasado, no afecta presupuesto)" : "pendiente de cierre",
      montoSoles ?? "",
      tipoCambio,
      linea.subNegocio,
      moneda,
      ruc?.trim() ?? "",
      montoEuros ?? "",
      moneda === "EUR" ? tipoCambioEur : "",
    ]);

    // Nunca se suma acá — ni mes pasado (frozen para siempre) ni mes abierto (queda
    // "pendiente de cierre", se suma de golpe recién cuando ese mes se cierre).
    return NextResponse.json({
      ok: true,
      monto,
      montoSoles,
      tipoCambio,
      presupuestoActualizado: false,
      aviso: esMesPasado
        ? `Mes pasado: la factura quedó registrada en el historial, pero no se sumó al Gasto Real de ${hojaPresupuesto}.`
        : `Queda pendiente de cierre — se va a sumar al Gasto Real de ${hojaPresupuesto} recién cuando se cierre ese mes.`,
    });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}
