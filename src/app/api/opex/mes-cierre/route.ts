import { NextResponse } from "next/server";
import { ErrorSharePoint, camposFaltantesOpex, obtenerConfiguracionOpex, resolverArchivoPorShareUrl } from "@/lib/sharepoint";
import { leerMesCierre, escribirMesCierreYActualizarForecast } from "@/lib/mesCierreConfig";
import { NOMBRES_MES_CIERRE } from "@/lib/capex";

export const dynamic = "force-dynamic";

export async function GET() {
  const config = obtenerConfiguracionOpex();
  const faltantes = camposFaltantesOpex(config);
  if (faltantes.length > 0) {
    return NextResponse.json({ error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` }, { status: 500 });
  }

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const mesCierre = await leerMesCierre(config, archivo);
    return NextResponse.json({ mesCierre, nombreMesCierre: NOMBRES_MES_CIERRE[mesCierre - 1] });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}

/**
 * Mueve el mes de cierre un paso — hacia adelante (cerrar) o hacia atrás (reabrir el
 * último mes cerrado), siempre de a un mes a la vez para que no se salte ninguno por
 * error: cerrar Agosto exige que el mes de cierre actual sea Julio; reabrir Agosto exige
 * que el mes de cierre actual sea, justamente, Agosto.
 *
 * Cerrar un mes también suma de golpe, al Gasto Real, todas las facturas de ese mes que
 * quedaron "pendiente de cierre" al registrarlas (nunca suman solas al registrarlas, ver
 * /api/opex/facturas/registrar). Reabrir un mes NO deshace esa suma — solo permite que
 * las facturas NUEVAS de ese mes vuelvan a quedar "pendiente de cierre" en vez de
 * frozen, para sumarse en el próximo cierre.
 */
export async function POST(request: Request) {
  const config = obtenerConfiguracionOpex();
  const faltantes = camposFaltantesOpex(config);
  if (faltantes.length > 0) {
    return NextResponse.json({ error: `Falta configurar en .env.local: ${faltantes.join(", ")}.` }, { status: 500 });
  }

  const cuerpo = await request.json().catch(() => null);
  const mesNuevo = Number(cuerpo?.mes);
  if (!Number.isInteger(mesNuevo) || mesNuevo < 0 || mesNuevo > 12) {
    return NextResponse.json({ error: "Mes inválido." }, { status: 400 });
  }

  try {
    const archivo = await resolverArchivoPorShareUrl(config);
    const mesCierreActual = await leerMesCierre(config, archivo);

    if (mesNuevo === mesCierreActual - 1) {
      // Reabrir: retrocede exactamente el último mes cerrado, nunca más de uno de un
      // salto. De acá en adelante una factura nueva de ese mes vuelve a quedar
      // "pendiente de cierre" en vez de frozen — tal como era antes de haberlo cerrado.
      await escribirMesCierreYActualizarForecast(config, archivo, mesNuevo, false);
      return NextResponse.json({
        ok: true,
        mesCierre: mesNuevo,
        nombreMesCierre: mesNuevo > 0 ? NOMBRES_MES_CIERRE[mesNuevo - 1] : null,
      });
    }

    if (mesNuevo <= mesCierreActual) {
      return NextResponse.json(
        { error: `${NOMBRES_MES_CIERRE[mesNuevo - 1]} ya está cerrado (o antes del cierre actual).` },
        { status: 400 }
      );
    }
    if (mesNuevo > mesCierreActual + 1) {
      return NextResponse.json(
        {
          error: `No se puede saltar directo a ${NOMBRES_MES_CIERRE[mesNuevo - 1]} — primero hay que cerrar ${NOMBRES_MES_CIERRE[mesCierreActual]}.`,
        },
        { status: 400 }
      );
    }

    await escribirMesCierreYActualizarForecast(config, archivo, mesNuevo, true);
    return NextResponse.json({
      ok: true,
      mesCierre: mesNuevo,
      nombreMesCierre: NOMBRES_MES_CIERRE[mesNuevo - 1],
    });
  } catch (e) {
    const mensaje = e instanceof ErrorSharePoint ? e.message : `Error inesperado: ${(e as Error).message}`;
    return NextResponse.json({ error: mensaje }, { status: 502 });
  }
}
