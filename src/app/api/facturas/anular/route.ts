import { NextResponse } from "next/server";
import {
  ErrorSharePoint,
  camposFaltantes,
  descargarContenido,
  escribirCelda,
  leerCelda,
  obtenerConfiguracionSharePoint,
  resolverArchivoPorShareUrl,
} from "@/lib/sharepoint";
import { COL_BD, COL_FACTURAS, extraerFacturas, extraerProyectos, leerWorkbook } from "@/lib/capex-parse";
import { columnaALetra } from "@/lib/capex-editable";
import { resolverFacturaABDCapex } from "@/lib/capex";

export const dynamic = "force-dynamic";

const HOJA_FACTURAS = "Control de Facturas-Capex 25fEB";

/**
 * Anula una factura que no debía registrarse — nunca borra la fila (queda el historial
 * completo), solo marca "Registrado" como "anulada" y, si el monto ya se había sumado al
 * Gasto Real de BD_CAPEX, lo revierte restando exactamente ese monto. Si el estado dice
 * que NUNCA se sumó (`pendiente de cierre` — nunca llegó a aplicarse — o `mes pasado` —
 * frozen desde que se registró), no toca BD_CAPEX, solo marca la factura.
 */
export async function POST(request: Request) {
  const config = obtenerConfiguracionSharePoint();
  const faltantes = camposFaltantes(config);
  if (faltantes.length > 0) {
    return NextResponse.json(
      { error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` },
      { status: 500 }
    );
  }

  const cuerpo = await request.json().catch(() => null);
  const filaFactura = Number(cuerpo?.filaFactura);
  if (!Number.isInteger(filaFactura) || filaFactura < 2) {
    return NextResponse.json({ error: "Fila inválida." }, { status: 400 });
  }

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const hojaProyectos = process.env.SP_CAPEX_HOJA?.trim() || "BD_CAPEX";

    const contenido = await descargarContenido(config, archivo);
    const wb = leerWorkbook(contenido);
    const factura = extraerFacturas(wb, HOJA_FACTURAS).find((f) => f.filaExcel === filaFactura);
    if (!factura) {
      return NextResponse.json({ error: "No se encontró esa factura." }, { status: 404 });
    }
    if (factura.registrado.trim().toLowerCase().startsWith("anulada")) {
      return NextResponse.json({ error: "Esta factura ya está anulada." }, { status: 409 });
    }

    // Solo se revierte el Gasto Real si de verdad se llegó a sumar: "ok" a secas (se
    // sumó al registrarla) u "ok (sumado al cerrar ...)" (se sumó de golpe al cerrar un
    // mes, factura que quedó pendiente bajo el esquema anterior). "pendiente de cierre"
    // (todavía no se aplicó) y "...mes pasado..." (frozen, nunca se sumó) no tocan nada.
    const estado = factura.registrado.trim().toLowerCase();
    const yaSeSumo = estado.startsWith("ok") && !estado.includes("mes pasado");

    let gastoRealAnterior: number | null = null;
    let gastoRealNuevo: number | null = null;

    if (yaSeSumo) {
      const proyectos = extraerProyectos(wb, hojaProyectos);
      const resolucion = resolverFacturaABDCapex(factura, proyectos);
      if (!resolucion) {
        return NextResponse.json(
          {
            error:
              "Esta factura ya se había sumado al Gasto Real, pero no se puede identificar con certeza a qué fila/mes de BD_CAPEX corresponde, así que no se puede revertir de forma segura. Ajusta el Gasto Real a mano en Excel y después anúlala.",
          },
          { status: 409 }
        );
      }
      const colReal = columnaALetra(COL_BD.primerMesReal + (resolucion.mes - 1) * 2);
      const direccionReal = `${colReal}${resolucion.filaProyecto}`;
      gastoRealAnterior = await leerCelda(config, archivo, hojaProyectos, direccionReal);
      gastoRealNuevo = gastoRealAnterior - factura.monto;
      await escribirCelda(config, archivo, hojaProyectos, direccionReal, gastoRealNuevo);
    }

    await escribirCelda(
      config,
      archivo,
      HOJA_FACTURAS,
      `${columnaALetra(COL_FACTURAS.registrado)}${filaFactura}`,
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
