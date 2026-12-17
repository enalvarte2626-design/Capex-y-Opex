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
 * Repara una factura cuyo monto quedó sumado en un mes de BD_CAPEX distinto al que
 * dice su etiqueta "Mes" — esto pasa porque editar el campo "Mes" de una factura ya
 * registrada (ver /api/facturas/editar-campo, campo "mesReal") solo corrige la
 * etiqueta, nunca mueve el monto ya sumado. `mesOrigen` es el mes donde el monto está
 * sumado DE VERDAD ahora mismo en BD_CAPEX (no necesariamente el que dice la etiqueta
 * actual) — hay que confirmarlo a mano comparando contra el Excel antes de llamar a
 * esta ruta. Resta el monto de `mesOrigen`, lo suma a `mesDestino`, y deja la etiqueta
 * "Mes" de la factura en `mesDestino`.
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
  const mesOrigen = Number(cuerpo?.mesOrigen);
  const mesDestino = Number(cuerpo?.mesDestino);

  if (!Number.isInteger(filaFactura) || filaFactura < 2) {
    return NextResponse.json({ error: "Fila inválida." }, { status: 400 });
  }
  if (!Number.isInteger(mesOrigen) || mesOrigen < 1 || mesOrigen > 12) {
    return NextResponse.json({ error: "Mes de origen inválido." }, { status: 400 });
  }
  if (!Number.isInteger(mesDestino) || mesDestino < 1 || mesDestino > 12) {
    return NextResponse.json({ error: "Mes de destino inválido." }, { status: 400 });
  }
  if (mesOrigen === mesDestino) {
    return NextResponse.json({ error: "El mes de origen y destino no pueden ser el mismo." }, { status: 400 });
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

    const proyectos = extraerProyectos(wb, hojaProyectos);
    const resolucion = resolverFacturaABDCapex(factura, proyectos);
    if (!resolucion) {
      return NextResponse.json(
        { error: "No se puede identificar con certeza a qué fila de BD_CAPEX corresponde esta factura." },
        { status: 409 }
      );
    }

    const colOrigen = columnaALetra(COL_BD.primerMesReal + (mesOrigen - 1) * 2);
    const colDestino = columnaALetra(COL_BD.primerMesReal + (mesDestino - 1) * 2);
    const direccionOrigen = `${colOrigen}${resolucion.filaProyecto}`;
    const direccionDestino = `${colDestino}${resolucion.filaProyecto}`;

    const origenAnterior = await leerCelda(config, archivo, hojaProyectos, direccionOrigen);
    const origenNuevo = origenAnterior - factura.monto;
    await escribirCelda(config, archivo, hojaProyectos, direccionOrigen, origenNuevo);

    const destinoAnterior = await leerCelda(config, archivo, hojaProyectos, direccionDestino);
    const destinoNuevo = destinoAnterior + factura.monto;
    await escribirCelda(config, archivo, hojaProyectos, direccionDestino, destinoNuevo);

    await escribirCelda(config, archivo, HOJA_FACTURAS, `${columnaALetra(COL_FACTURAS.mesReal)}${filaFactura}`, mesDestino);

    return NextResponse.json({
      ok: true,
      origenAnterior,
      origenNuevo,
      destinoAnterior,
      destinoNuevo,
    });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}
