import { NextResponse } from "next/server";
import {
  ErrorSharePoint,
  camposFaltantesOpex,
  descargarContenido,
  escribirCelda,
  leerCelda,
  obtenerConfiguracionOpex,
  resolverArchivoPorShareUrl,
} from "@/lib/sharepoint";
import { COL_FACTURAS_OPEX, COL_PPTO_OPEX, extraerFacturasOpex } from "@/lib/opex-parse";
import { leerWorkbook } from "@/lib/capex-parse";
import { columnaALetra } from "@/lib/capex-editable";

export const dynamic = "force-dynamic";

const HOJA_FACTURAS = () => process.env.SP_OPEX_HOJA_FACTURAS?.trim() || "Facturas Opex - App";

/**
 * Anula una factura de OPEX que no debía registrarse — nunca borra la fila (queda el
 * historial completo), solo marca "Registrado" como "anulada" y, si el monto ya se
 * había sumado al Gasto Real de "Presupuesto 2026" ("ok" u "ok (sumado al cerrar
 * ...)"), lo revierte restando exactamente ese monto. Si el estado dice que nunca se
 * sumó ("pendiente de cierre" o "mes pasado"), solo se marca, sin tocar el presupuesto.
 * A diferencia de CAPEX, no hace falta resolver a qué línea/mes corresponde por
 * texto — cada factura ya guarda `filaPresupuesto`/`mes` de forma directa.
 */
export async function POST(request: Request) {
  const config = obtenerConfiguracionOpex();
  const faltantes = camposFaltantesOpex(config);
  if (faltantes.length > 0) {
    return NextResponse.json({ error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` }, { status: 500 });
  }

  const cuerpo = await request.json().catch(() => null);
  const filaFactura = Number(cuerpo?.filaFactura);
  if (!Number.isInteger(filaFactura) || filaFactura < 2) {
    return NextResponse.json({ error: "Fila inválida." }, { status: 400 });
  }

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const hojaPresupuesto = process.env.SP_OPEX_HOJA_PRESUPUESTO?.trim() || "Presupuesto 2026";
    const hojaFacturas = HOJA_FACTURAS();

    const contenido = await descargarContenido(config, archivo);
    const wb = leerWorkbook(contenido);
    const factura = extraerFacturasOpex(wb, hojaFacturas).find((f) => f.filaExcel === filaFactura);
    if (!factura) {
      return NextResponse.json({ error: "No se encontró esa factura." }, { status: 404 });
    }
    if (factura.registrado.trim().toLowerCase().startsWith("anulada")) {
      return NextResponse.json({ error: "Esta factura ya está anulada." }, { status: 409 });
    }

    const estado = factura.registrado.trim().toLowerCase();
    const yaSeSumo = estado.startsWith("ok") && !estado.includes("mes pasado");

    let gastoRealAnterior: number | null = null;
    let gastoRealNuevo: number | null = null;

    if (yaSeSumo) {
      if (!factura.filaPresupuesto || !factura.mes) {
        return NextResponse.json(
          {
            error:
              "Esta factura ya se había sumado al Gasto Real, pero no tiene guardada la línea de gasto o el mes, así que no se puede revertir de forma segura. Ajusta el Gasto Real a mano en Excel y después anúlala.",
          },
          { status: 409 }
        );
      }
      const colReal = columnaALetra(COL_PPTO_OPEX.primerMesReal + (factura.mes - 1) * 2);
      const direccionReal = `${colReal}${factura.filaPresupuesto}`;
      gastoRealAnterior = await leerCelda(config, archivo, hojaPresupuesto, direccionReal);
      gastoRealNuevo = gastoRealAnterior - factura.monto;
      await escribirCelda(config, archivo, hojaPresupuesto, direccionReal, gastoRealNuevo);
    }

    await escribirCelda(
      config,
      archivo,
      hojaFacturas,
      `${columnaALetra(COL_FACTURAS_OPEX.registrado)}${filaFactura}`,
      `anulada (estaba: ${factura.registrado})`
    );

    return NextResponse.json({
      ok: true,
      gastoRealRevertido: yaSeSumo,
      gastoRealAnterior,
      gastoRealNuevo,
    });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}
