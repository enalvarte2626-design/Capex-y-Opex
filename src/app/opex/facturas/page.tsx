"use client";

import { useEffect, useMemo, useState } from "react";
import { NOMBRES_MES_CIERRE } from "@/lib/capex";
import { moneda2 } from "@/lib/format";
import { TIPO_CAMBIO_EUR_POR_DEFECTO, TIPO_CAMBIO_POR_DEFECTO } from "@/lib/useTipoCambio";
import { MES_CIERRE_POR_DEFECTO } from "@/lib/useMesCierre";
import { useNivelAcceso } from "@/lib/useNivelAcceso";
import { agruparProveedores, claveNormalizada, mapaRucPorProveedor, normalizarBusqueda } from "@/lib/proveedores";
import CampoEditable from "@/components/CampoEditable";
import { useAnios } from "@/components/AnioProvider";
import type { FacturaOpex } from "@/lib/opex-parse";

interface LineaOpcion {
  filaExcel: number;
  empresa: string;
  grupoGasto: string;
  subgrupoGasto: string;
  lineaGasto: string;
  responsable: string;
}

interface Respuesta {
  lineas: LineaOpcion[];
  facturas: FacturaOpex[];
  actualizadoEn: string;
}

/** true si esta factura de verdad llegó a sumar su monto al Gasto Real de "Presupuesto
 *  2026" — "ok" a secas (se sumó al registrarla) u "ok (sumado al cerrar ...)" (se sumó
 *  de golpe al cerrar un mes, bajo el esquema anterior). "pendiente de cierre" y "...mes
 *  pasado..." nunca llegaron a sumar nada. */
function yaSeSumoAlGastoReal(f: { registrado: string }): boolean {
  const estado = f.registrado.trim().toLowerCase();
  return estado.startsWith("ok") && !estado.includes("mes pasado");
}

/** Mismo formulario "en blanco" tanto para el estado inicial como para limpiarlo por
 *  completo después de cada registro — así no queda ningún campo pegado de la factura
 *  anterior. */
function formularioVacio() {
  return {
    mes: String(new Date().getMonth() + 1),
    // Por defecto en Soles SIN IGV (así llegan la mayoría de las facturas locales) — se
    // puede cambiar a Dólares (proveedores que ya facturan en USD) o Euros.
    moneda: "PEN" as "PEN" | "USD" | "EUR",
    monto: "",
    proveedor: "",
    numeroComprobante: "",
    // Solo aplica a proveedores peruanos (el RUC es un identificador tributario de Perú)
    // — se deja vacío sin problema para proveedores extranjeros.
    ruc: "",
    comentario: "",
  };
}

export default function FacturasOpex() {
  const nivelAcceso = useNivelAcceso();
  const puedeEditar = nivelAcceso === "completo";
  const anio = useAnios().opex;
  const [datos, setDatos] = useState<Respuesta | null>(null);
  const [cargando, setCargando] = useState(true);
  const [error, setError] = useState<string | null>(null);
  // Mes de cierre REAL, leído del Excel (hoja "Config App") — el que de verdad usa el
  // servidor al registrar una factura, no una copia fija en el código. Mientras carga,
  // se usa MES_CIERRE_POR_DEFECTO solo como valor inicial para no dejar la pantalla en
  // blanco un instante.
  const [mesCierre, setMesCierre] = useState(MES_CIERRE_POR_DEFECTO);
  const [empresaSel, setEmpresaSel] = useState("");
  const [grupoSel, setGrupoSel] = useState("");
  const [subgrupoSel, setSubgrupoSel] = useState("");
  const [lineaSel, setLineaSel] = useState("");
  // Busca entre TODAS las facturas ya registradas (no solo las últimas 25 que se
  // muestran por defecto) — por Proveedor, RUC o N° de Comprobante, sin importar
  // mayúsculas/tildes.
  const [busquedaFactura, setBusquedaFactura] = useState("");

  const [form, setForm] = useState(formularioVacio);
  const [guardando, setGuardando] = useState(false);
  const [mensaje, setMensaje] = useState<{ tipo: "ok" | "error"; texto: string } | null>(null);

  // Solo para mostrar el equivalente en pantalla mientras se escribe — el backend hace
  // su propio cálculo con el mismo tipo de cambio, así que esto es únicamente una vista
  // previa, nunca lo que de verdad se guarda. Si ya se ingresó en USD, el "equivalente"
  // que se muestra es el de Soles (al revés que cuando se ingresa en Soles).
  const montoNum = Number(form.monto);
  const hayMontoValido = Number.isFinite(montoNum) && montoNum !== 0;
  // El equivalente en USD solo aplica cuando se ingresó en Soles o en Euros (si ya se
  // ingresó en Dólares, el propio monto ya es eso).
  const montoUsdPrevio = !hayMontoValido
    ? null
    : form.moneda === "PEN"
      ? Math.round((montoNum / TIPO_CAMBIO_POR_DEFECTO) * 100) / 100
      : form.moneda === "EUR"
        ? Math.round(montoNum * TIPO_CAMBIO_EUR_POR_DEFECTO * 100) / 100
        : null;
  // El equivalente en Soles es siempre sobre el USD ya convertido (para Euros, encadena
  // Euro→Dólar→Soles) — así se puede ver de un vistazo cómo queda en las 3 monedas.
  const montoSolesPrevio = !hayMontoValido
    ? null
    : form.moneda === "USD"
      ? Math.round(montoNum * TIPO_CAMBIO_POR_DEFECTO * 100) / 100
      : form.moneda === "EUR" && montoUsdPrevio != null
        ? Math.round(montoUsdPrevio * TIPO_CAMBIO_POR_DEFECTO * 100) / 100
        : null;

  function actualizarFacturaLocal(filaExcel: number, cambios: Partial<FacturaOpex>) {
    setDatos((prev) =>
      prev ? { ...prev, facturas: prev.facturas.map((f) => (f.filaExcel === filaExcel ? { ...f, ...cambios } : f)) } : prev
    );
  }

  const [anulando, setAnulando] = useState<number | null>(null);

  /** Anula una factura que no debía registrarse — revierte el Gasto Real si ya se había
   *  sumado (ver /api/opex/facturas/anular), nunca borra la fila. */
  async function anularFactura(f: FacturaOpex) {
    const confirmado = window.confirm(
      `¿Anular esta factura de ${f.proveedor} por ${moneda2(f.monto)}? ` +
        (yaSeSumoAlGastoReal(f)
          ? "Ya se había sumado al Gasto Real de Presupuesto 2026 — se va a revertir ese monto."
          : "Todavía no se había sumado al Gasto Real, así que no hace falta tocar el presupuesto.")
    );
    if (!confirmado) return;

    setAnulando(f.filaExcel);
    try {
      const res = await fetch("/api/opex/facturas/anular", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ filaFactura: f.filaExcel }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo anular la factura.");
      actualizarFacturaLocal(f.filaExcel, { registrado: `anulada (estaba: ${f.registrado})` });
      setMensaje({
        tipo: "ok",
        texto: json.gastoRealRevertido
          ? `Factura anulada. Gasto Real: ${moneda2(json.gastoRealAnterior)} → ${moneda2(json.gastoRealNuevo)}.`
          : "Factura anulada (no afectaba el Gasto Real).",
      });
    } catch (e) {
      setMensaje({ tipo: "error", texto: (e as Error).message });
    } finally {
      setAnulando(null);
    }
  }

  async function cargar() {
    setCargando(true);
    setError(null);
    try {
      const res = await fetch("/api/opex/facturas", { cache: "no-store" });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo cargar.");
      setDatos(json);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setCargando(false);
    }
  }

  useEffect(() => {
    cargar();
    fetch("/api/opex/mes-cierre", { cache: "no-store" })
      .then((r) => r.json())
      .then((j) => {
        if (Number.isInteger(j?.mesCierre)) setMesCierre(j.mesCierre);
      })
      .catch(() => {
        /* si falla, se queda con MES_CIERRE_POR_DEFECTO — el servidor igual valida bien */
      });
  }, []);

  // Proveedores que ya aparecen en facturas registradas — para sugerirlos en el
  // desplegable y no tener que volver a tipear el nombre cada mes. `agruparProveedores`
  // junta variaciones de escritura del mismo proveedor: mayúsculas/espacios distintos
  // ("Go daddy" = "Go Daddy") y también razón social con/sin sufijo ("Metrica" =
  // "Metrica Sac") — ver el comentario en lib/proveedores.ts para el criterio exacto.
  const proveedoresConocidos = useMemo(
    () => agruparProveedores((datos?.facturas ?? []).map((f) => f.proveedor)),
    [datos]
  );

  // RUC más usado con cada proveedor ya registrado — para autocompletarlo apenas se
  // elige un proveedor conocido. Uno nuevo (o sin RUC en ningún registro anterior) no
  // aparece acá, así que el campo queda vacío para completarlo a mano.
  const rucPorProveedor = useMemo(
    () => mapaRucPorProveedor((datos?.facturas ?? []).map((f) => ({ proveedor: f.proveedor, ruc: f.ruc }))),
    [datos]
  );

  // Facturas que coinciden con la búsqueda (Proveedor, RUC o N° de Comprobante) — sobre
  // TODAS las facturas cargadas, no solo las que se muestran por defecto en la tabla.
  const facturasFiltradas = useMemo(() => {
    const todas = datos?.facturas ?? [];
    const q = normalizarBusqueda(busquedaFactura);
    if (!q) return todas;
    return todas.filter(
      (f) =>
        normalizarBusqueda(f.proveedor || "").includes(q) ||
        normalizarBusqueda(f.ruc || "").includes(q) ||
        normalizarBusqueda(f.numeroComprobante || "").includes(q)
    );
  }, [datos, busquedaFactura]);

  const empresas = useMemo(() => Array.from(new Set((datos?.lineas ?? []).map((l) => l.empresa).filter(Boolean))).sort(), [datos]);

  const grupos = useMemo(() => {
    const lista = (datos?.lineas ?? []).filter((l) => !empresaSel || l.empresa === empresaSel);
    return Array.from(new Set(lista.map((l) => l.grupoGasto))).sort();
  }, [datos, empresaSel]);

  const subgrupos = useMemo(() => {
    const lista = (datos?.lineas ?? []).filter(
      (l) => (!empresaSel || l.empresa === empresaSel) && (!grupoSel || l.grupoGasto === grupoSel)
    );
    return Array.from(new Set(lista.map((l) => l.subgrupoGasto))).sort();
  }, [datos, empresaSel, grupoSel]);

  const lineasDisponibles = useMemo(() => {
    return (datos?.lineas ?? []).filter(
      (l) =>
        (!empresaSel || l.empresa === empresaSel) &&
        (!grupoSel || l.grupoGasto === grupoSel) &&
        (!subgrupoSel || l.subgrupoGasto === subgrupoSel)
    );
  }, [datos, empresaSel, grupoSel, subgrupoSel]);

  // Al cambiar Empresa/Grupo, las opciones elegidas antes en los filtros dependientes
  // pueden ya no aplicar.
  useEffect(() => {
    setGrupoSel("");
  }, [empresaSel]);
  useEffect(() => {
    setSubgrupoSel("");
    setLineaSel("");
  }, [grupoSel]);
  useEffect(() => {
    setLineaSel("");
  }, [subgrupoSel]);

  const lineaElegida = datos?.lineas.find((l) => String(l.filaExcel) === lineaSel);

  // Al elegir (o terminar de escribir) un Proveedor ya usado antes, autocompleta el RUC
  // con el que más veces se registró para ese mismo proveedor. Un proveedor nuevo (o que
  // nunca se registró con RUC) simplemente no tiene coincidencia — el campo queda vacío
  // para completarlo a mano.
  function cambiarProveedor(valor: string) {
    const rucSugerido = rucPorProveedor.get(claveNormalizada(valor));
    setForm((prev) => ({
      ...prev,
      proveedor: valor,
      ruc: rucSugerido ?? prev.ruc,
    }));
  }

  async function registrar(e: React.FormEvent) {
    e.preventDefault();
    if (!lineaElegida) {
      setMensaje({ tipo: "error", texto: "Elige una línea de gasto." });
      return;
    }
    const monto = Number(form.monto);
    // Negativo se permite a propósito: es como se registra un descuento o nota de
    // crédito (resta del Gasto Real en vez de sumar). Solo 0 no tiene sentido.
    if (!Number.isFinite(monto) || monto === 0) {
      const nombreMoneda = form.moneda === "PEN" ? "en Soles" : form.moneda === "EUR" ? "en Euros" : "en dólares";
      setMensaje({
        tipo: "error",
        texto: `El monto ${nombreMoneda} no puede ser 0 (usa negativo para un descuento o nota de crédito).`,
      });
      return;
    }
    if (!form.proveedor.trim()) {
      setMensaje({ tipo: "error", texto: "Falta el Proveedor." });
      return;
    }

    const mesTexto = NOMBRES_MES_CIERRE[Number(form.mes) - 1];
    const montoUsd =
      form.moneda === "USD"
        ? monto
        : form.moneda === "EUR"
          ? Math.round(monto * TIPO_CAMBIO_EUR_POR_DEFECTO * 100) / 100
          : Math.round((monto / TIPO_CAMBIO_POR_DEFECTO) * 100) / 100;
    const esMesPasado = Number(form.mes) <= mesCierre;
    const esDescuento = monto < 0;
    const descripcionMonto =
      form.moneda === "PEN"
        ? `S/ ${monto.toFixed(2)} (sin IGV) — equivale a ${moneda2(montoUsd)} al tipo de cambio ${TIPO_CAMBIO_POR_DEFECTO}`
        : form.moneda === "EUR"
          ? `€ ${monto.toFixed(2)} — equivale a ${moneda2(montoUsd)} al tipo de cambio ${TIPO_CAMBIO_EUR_POR_DEFECTO}`
          : `${moneda2(monto)}`;
    const confirmado = window.confirm(
      `¿Registrar ${esDescuento ? "un descuento/nota de crédito" : "factura"} de ${descripcionMonto} para "${lineaElegida.lineaGasto}", período ${mesTexto}? ` +
        (esMesPasado
          ? `${mesTexto} ya está cerrado: esto NO va a sumar al Gasto Real de Presupuesto ${anio}, solo queda en el historial.`
          : `Esto ${esDescuento ? "resta" : "suma"} ${moneda2(Math.abs(montoUsd))} al Gasto Real de ${mesTexto} en Presupuesto ${anio}.`)
    );
    if (!confirmado) return;

    setGuardando(true);
    setMensaje(null);
    try {
      const res = await fetch("/api/opex/facturas/registrar", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          filaPresupuesto: lineaElegida.filaExcel,
          mes: Number(form.mes),
          moneda: form.moneda,
          monto,
          proveedor: form.proveedor,
          numeroComprobante: form.numeroComprobante,
          ruc: form.ruc || undefined,
          comentario: form.comentario || undefined,
        }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo registrar la factura.");
      setMensaje({
        tipo: "ok",
        texto: json.presupuestoActualizado
          ? `Factura registrada (${moneda2(json.monto)} al tipo de cambio ${json.tipoCambio}). Gasto Real de ${mesTexto}: ${moneda2(json.gastoRealAnterior)} → ${moneda2(json.gastoRealNuevo)}.`
          : `Factura registrada en el historial (${moneda2(json.monto)} al tipo de cambio ${json.tipoCambio}). ${json.aviso ?? `No se modificó el Presupuesto ${anio}.`}`,
      });
      // Limpia todo el formulario para el siguiente registro — nada debe quedar pegado
      // de esta factura (Empresa/Grupo/Subgrupo/Línea, Proveedor, RUC, etc.).
      setForm(formularioVacio());
      setEmpresaSel("");
      setGrupoSel("");
      setSubgrupoSel("");
      setLineaSel("");
      await cargar();
    } catch (e) {
      setMensaje({ tipo: "error", texto: (e as Error).message });
    } finally {
      setGuardando(false);
    }
  }

  if (cargando && !datos) {
    return <p style={{ color: "var(--texto-suave)" }}>Cargando datos desde SharePoint…</p>;
  }
  if (error) {
    return (
      <div className="card p-6">
        <p className="font-semibold mb-1" style={{ color: "var(--peligro)" }}>
          No se pudo cargar
        </p>
        <p className="text-sm mb-4" style={{ color: "var(--texto-suave)" }}>
          {error}
        </p>
        <button className="boton-primario" onClick={cargar}>
          Reintentar
        </button>
      </div>
    );
  }

  return (
    <div className="flex flex-col gap-4">
      <div>
        <h2 className="text-lg font-semibold">Facturas OPEX</h2>
      </div>

      {!puedeEditar && (
        <div className="card p-4 text-sm" style={{ color: "var(--texto-suave)" }}>
          Estás viendo Facturas en modo de solo lectura — puedes ver y descargar el reporte, pero no registrar ni
          editar facturas.
        </div>
      )}

      {puedeEditar && (
      <form onSubmit={registrar} className="card p-4 flex flex-col gap-3">
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div>
            <label className="etiqueta">Empresa</label>
            <select className="campo" value={empresaSel} onChange={(e) => setEmpresaSel(e.target.value)} required>
              <option value="">Selecciona…</option>
              {empresas.map((e) => (
                <option key={e} value={e}>
                  {e}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="etiqueta">Grupo de Gasto</label>
            <select
              className="campo"
              value={grupoSel}
              onChange={(e) => setGrupoSel(e.target.value)}
              disabled={!empresaSel}
              required
            >
              <option value="">{empresaSel ? "Selecciona…" : "Primero elige una empresa"}</option>
              {grupos.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="etiqueta">Subgrupo de Gasto</label>
            <select
              className="campo"
              value={subgrupoSel}
              onChange={(e) => setSubgrupoSel(e.target.value)}
              disabled={!grupoSel}
              required
            >
              <option value="">{grupoSel ? "Selecciona…" : "Primero elige un grupo"}</option>
              {subgrupos.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="etiqueta">Línea de Gasto</label>
            <select
              className="campo"
              value={lineaSel}
              onChange={(e) => setLineaSel(e.target.value)}
              disabled={!subgrupoSel}
              required
            >
              <option value="">{subgrupoSel ? "Selecciona…" : "Primero elige un subgrupo"}</option>
              {lineasDisponibles.map((l) => (
                <option key={l.filaExcel} value={l.filaExcel}>
                  {l.lineaGasto}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="etiqueta">Mes (período real del gasto)</label>
            <select className="campo" value={form.mes} onChange={(e) => setForm((p) => ({ ...p, mes: e.target.value }))} required>
              {NOMBRES_MES_CIERRE.map((nombre, i) => (
                <option key={nombre} value={i + 1}>
                  {nombre}
                </option>
              ))}
            </select>
            {Number(form.mes) <= mesCierre && (
              <p className="text-xs mt-1" style={{ color: "var(--alerta)" }}>
                Mes ya cerrado: la factura queda en el historial pero NO se suma al
                Presupuesto {anio} de ese mes.
              </p>
            )}
          </div>
          <div>
            <label className="etiqueta">Moneda</label>
            <select
              className="campo"
              value={form.moneda}
              onChange={(e) => setForm((p) => ({ ...p, moneda: e.target.value as "PEN" | "USD" | "EUR" }))}
            >
              <option value="PEN">Soles (sin IGV)</option>
              <option value="USD">Dólares (USD)</option>
              <option value="EUR">Euros (EUR)</option>
            </select>
          </div>
          <div>
            <label className="etiqueta">
              {form.moneda === "PEN" ? "Monto en Soles (sin IGV)" : form.moneda === "EUR" ? "Monto en Euros (EUR)" : "Monto en Dólares (USD)"}
            </label>
            <input
              type="number"
              step="0.01"
              className="campo"
              value={form.monto}
              onChange={(e) => setForm((p) => ({ ...p, monto: e.target.value }))}
              placeholder="Negativo = descuento o nota de crédito"
              required
            />
            {montoUsdPrevio != null && (
              <p className="text-xs mt-1" style={{ color: "var(--texto-suave)" }}>
                ≈ {moneda2(montoUsdPrevio)} al tipo de cambio {form.moneda === "EUR" ? TIPO_CAMBIO_EUR_POR_DEFECTO : TIPO_CAMBIO_POR_DEFECTO}
              </p>
            )}
            {montoSolesPrevio != null && (
              <p className="text-xs mt-1" style={{ color: "var(--texto-suave)" }}>
                ≈ S/ {montoSolesPrevio.toLocaleString("es-PE", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} al tipo de
                cambio {TIPO_CAMBIO_POR_DEFECTO}
              </p>
            )}
          </div>
          <div>
            <label className="etiqueta">Proveedor</label>
            <input
              type="text"
              list="proveedores-conocidos"
              className="campo"
              value={form.proveedor}
              onChange={(e) => cambiarProveedor(e.target.value)}
              placeholder="Elige uno ya usado o escribe uno nuevo"
              required
            />
            <datalist id="proveedores-conocidos">
              {proveedoresConocidos.map((p) => (
                <option key={p} value={p} />
              ))}
            </datalist>
          </div>

          <div>
            <label className="etiqueta">N° Comprobante</label>
            <input
              type="text"
              className="campo"
              value={form.numeroComprobante}
              onChange={(e) => setForm((p) => ({ ...p, numeroComprobante: e.target.value }))}
            />
          </div>
          <div>
            <label className="etiqueta">RUC (opcional, solo proveedores peruanos)</label>
            <input
              type="text"
              className="campo"
              value={form.ruc}
              onChange={(e) => setForm((p) => ({ ...p, ruc: e.target.value }))}
            />
          </div>
          <div className="sm:col-span-2">
            <label className="etiqueta">Comentario (opcional)</label>
            <input
              type="text"
              className="campo"
              value={form.comentario}
              onChange={(e) => setForm((p) => ({ ...p, comentario: e.target.value }))}
            />
          </div>
        </div>

        <div className="flex items-center gap-3">
          <button type="submit" className="boton-primario" disabled={guardando}>
            {guardando ? "Registrando…" : "Registrar factura"}
          </button>
          {mensaje && (
            <span className="text-sm" style={{ color: mensaje.tipo === "error" ? "var(--peligro)" : "var(--exito)" }}>
              {mensaje.texto}
            </span>
          )}
        </div>
      </form>
      )}

      <div className="card p-0 overflow-hidden">
        <div className="p-4 pb-0 flex items-center justify-between gap-3 flex-wrap">
          <h3 className="font-semibold">Últimas facturas registradas</h3>
          <a href="/api/opex/facturas/exportar" className="boton-secundario" download>
            Descargar reporte (Excel)
          </a>
        </div>
        <div className="px-4 pt-3">
          <input
            type="text"
            className="campo"
            style={{ maxWidth: 320 }}
            placeholder="Buscar por Proveedor, RUC o N° de Comprobante…"
            value={busquedaFactura}
            onChange={(e) => setBusquedaFactura(e.target.value)}
          />
        </div>
        <p className="px-4 pt-1 text-xs" style={{ color: "var(--texto-suave)" }}>
          {busquedaFactura
            ? `${facturasFiltradas.length} factura(s) encontrada(s) con "${busquedaFactura}".`
            : "El Excel descargado trae todas las columnas completas y viene ordenado por Línea de Gasto — la tabla de abajo muestra las más recientes primero. Busca por Proveedor, RUC o N° de Comprobante para encontrar cualquier otra."}
        </p>
        <div className="overflow-x-auto p-4">
          <table className="border-collapse" style={{ tableLayout: "fixed", width: "100%", minWidth: 1850 }}>
            <colgroup>
              <col style={{ width: 100 }} />
              <col style={{ width: 130 }} />
              <col style={{ width: 150 }} />
              <col style={{ width: 150 }} />
              <col style={{ width: 220 }} />
              <col style={{ width: 90 }} />
              <col style={{ width: 160 }} />
              <col style={{ width: 110 }} />
              <col style={{ width: 110 }} />
              <col style={{ width: 150 }} />
              <col style={{ width: 110 }} />
              <col style={{ width: 250 }} />
              <col style={{ width: 120 }} />
            </colgroup>
            <thead>
              <tr className="text-left" style={{ color: "var(--texto-suave)" }}>
                <th className="py-2 pr-3 text-xs font-semibold">Fecha</th>
                <th className="py-2 pr-3 text-xs font-semibold">Empresa</th>
                <th className="py-2 pr-3 text-xs font-semibold">Grupo de Gasto</th>
                <th className="py-2 pr-3 text-xs font-semibold">Subgrupo de Gasto</th>
                <th className="py-2 pr-3 text-xs font-semibold">Línea de Gasto</th>
                <th className="py-2 pr-3 text-xs font-semibold">Mes</th>
                <th className="py-2 pr-3 text-xs font-semibold">Proveedor</th>
                <th className="py-2 pr-3 text-xs font-semibold text-right">Monto (USD)</th>
                <th className="py-2 pr-3 text-xs font-semibold text-right">Soles (sin IGV)</th>
                <th className="py-2 pr-3 text-xs font-semibold">N° Comprobante</th>
                <th className="py-2 pr-3 text-xs font-semibold">RUC</th>
                <th className="py-2 pr-3 text-xs font-semibold">Comentario</th>
                <th className="py-2 pr-3 text-xs font-semibold">Estado</th>
              </tr>
            </thead>
            <tbody>
              {(busquedaFactura ? facturasFiltradas : facturasFiltradas.slice(0, 25)).map((f) => (
                <tr key={f.filaExcel} style={{ borderTop: "1px solid var(--borde)" }}>
                  <td className="py-1.5 pr-3">
                    <CampoFechaOpex factura={f} onGuardado={(cambios) => actualizarFacturaLocal(f.filaExcel, cambios)} soloLectura={!puedeEditar} />
                  </td>
                  <td className="py-1.5 pr-3 truncate text-xs" style={{ color: "var(--texto-suave)" }} title={f.empresa}>
                    {f.empresa || "—"}
                  </td>
                  <td className="py-1.5 pr-3 truncate text-xs" style={{ color: "var(--texto-suave)" }} title={f.grupoGasto}>
                    {f.grupoGasto || "—"}
                  </td>
                  <td className="py-1.5 pr-3 truncate text-xs" style={{ color: "var(--texto-suave)" }} title={f.subgrupoGasto}>
                    {f.subgrupoGasto || "—"}
                  </td>
                  <td className="py-1.5 pr-3 truncate" style={{ color: "var(--texto-suave)" }} title={f.lineaGasto}>
                    {f.lineaGasto}
                  </td>
                  <td className="py-1.5 pr-3">
                    <CampoMesOpex factura={f} onGuardado={(cambios) => actualizarFacturaLocal(f.filaExcel, cambios)} soloLectura={!puedeEditar} />
                  </td>
                  <td className="py-1.5 pr-3">
                    <CampoEditable
                      fila={f.filaExcel}
                      campo="proveedor"
                      tipo="texto"
                      valor={f.proveedor}
                      endpoint="/api/opex/facturas/editar-campo"
                      soloLectura={!puedeEditar}
                      className="text-xs"
                      onGuardado={(v) => actualizarFacturaLocal(f.filaExcel, { proveedor: String(v) })}
                    />
                  </td>
                  <td className="py-1.5 pr-3">
                    <MontoFactura
                      factura={f}
                      onGuardado={(cambios) => actualizarFacturaLocal(f.filaExcel, cambios)}
                      soloLectura={!puedeEditar}
                    />
                  </td>
                  <td className="py-1.5 pr-3 text-right text-xs" style={{ color: "var(--texto-suave)" }}>
                    <CampoMontoSoles factura={f} onGuardado={(cambios) => actualizarFacturaLocal(f.filaExcel, cambios)} soloLectura={!puedeEditar} />
                    {f.moneda === "EUR" && f.montoEuros != null && (
                      <div>
                        € {f.montoEuros.toLocaleString("es-PE", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                        {f.tipoCambioEur ? ` (TC ${f.tipoCambioEur})` : ""}
                      </div>
                    )}
                  </td>
                  <td className="py-1.5 pr-3">
                    <CampoEditable
                      fila={f.filaExcel}
                      campo="numeroComprobante"
                      tipo="texto"
                      valor={f.numeroComprobante}
                      endpoint="/api/opex/facturas/editar-campo"
                      soloLectura={!puedeEditar}
                      className="text-xs"
                      onGuardado={(v) => actualizarFacturaLocal(f.filaExcel, { numeroComprobante: String(v) })}
                    />
                  </td>
                  <td className="py-1.5 pr-3">
                    <CampoEditable
                      fila={f.filaExcel}
                      campo="ruc"
                      tipo="texto"
                      valor={f.ruc}
                      endpoint="/api/opex/facturas/editar-campo"
                      soloLectura={!puedeEditar}
                      className="text-xs"
                      onGuardado={(v) => actualizarFacturaLocal(f.filaExcel, { ruc: String(v) })}
                    />
                  </td>
                  <td className="py-1.5 pr-3">
                    <CampoEditable
                      fila={f.filaExcel}
                      campo="comentario"
                      tipo="texto"
                      valor={f.comentario}
                      endpoint="/api/opex/facturas/editar-campo"
                      soloLectura={!puedeEditar}
                      className="text-xs"
                      onGuardado={(v) => actualizarFacturaLocal(f.filaExcel, { comentario: String(v) })}
                    />
                  </td>
                  <td className="py-1.5 pr-3 text-xs">
                    {f.registrado.trim().toLowerCase().startsWith("anulada") ? (
                      <span style={{ color: "var(--peligro)" }} title={f.registrado}>
                        Anulada
                      </span>
                    ) : puedeEditar ? (
                      <button
                        type="button"
                        className="boton-secundario text-xs"
                        onClick={() => anularFactura(f)}
                        disabled={anulando === f.filaExcel}
                      >
                        {anulando === f.filaExcel ? "Anulando…" : "Anular"}
                      </button>
                    ) : (
                      <span style={{ color: "var(--texto-suave)" }}>{f.registrado}</span>
                    )}
                  </td>
                </tr>
              ))}
              {(datos?.facturas ?? []).length === 0 && (
                <tr>
                  <td colSpan={13} className="py-4 text-center text-sm" style={{ color: "var(--texto-suave)" }}>
                    Todavía no hay facturas registradas desde la app.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/** Corrige la Fecha de emisión de una factura ya registrada — mismo criterio que CAPEX. */
function CampoFechaOpex({
  factura,
  onGuardado,
  soloLectura,
}: {
  factura: FacturaOpex;
  onGuardado: (cambios: Partial<FacturaOpex>) => void;
  soloLectura?: boolean;
}) {
  const [valor, setValor] = useState(factura.fechaISO);
  const [guardando, setGuardando] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => setValor(factura.fechaISO), [factura.fechaISO]);

  if (soloLectura) {
    return <span className="text-xs">{factura.fecha || "—"}</span>;
  }

  async function guardar() {
    if (!valor || valor === factura.fechaISO) return;
    setError(null);
    setGuardando(true);
    try {
      const res = await fetch("/api/opex/facturas/editar-campo", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fila: factura.filaExcel, campo: "fecha", valor }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo guardar.");
      const fecha = new Date(valor);
      onGuardado({ fechaISO: valor, fecha: fecha.toLocaleDateString("es-PE") });
    } catch (e) {
      setValor(factura.fechaISO);
      setError((e as Error).message);
    } finally {
      setGuardando(false);
    }
  }

  return (
    <div>
      <input
        type="date"
        className="text-xs"
        style={{ background: "transparent", border: "1px solid transparent", width: "100%", opacity: guardando ? 0.6 : 1 }}
        value={valor}
        disabled={guardando}
        onChange={(e) => setValor(e.target.value)}
        onBlur={guardar}
      />
      {error && (
        <p className="text-xs mt-0.5" style={{ color: "var(--peligro)" }}>
          {error}
        </p>
      )}
    </div>
  );
}

/** Corrige el Mes al que pertenece el gasto (independiente de la Fecha de emisión) —
 *  solo cambia esta etiqueta/dato; NUNCA vuelve a sumar ni restar del Gasto Real de
 *  Presupuesto 2026 (ese ajuste, si hiciera falta, se hace aparte con el campo Monto). */
function CampoMesOpex({
  factura,
  onGuardado,
  soloLectura,
}: {
  factura: FacturaOpex;
  onGuardado: (cambios: Partial<FacturaOpex>) => void;
  soloLectura?: boolean;
}) {
  const [guardando, setGuardando] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (soloLectura) {
    return <span className="text-xs">{factura.mes ? NOMBRES_MES_CIERRE[factura.mes - 1] : "—"}</span>;
  }

  async function guardar(valor: string) {
    const mes = Number(valor);
    if (!Number.isInteger(mes) || mes === factura.mes) return;
    setError(null);
    setGuardando(true);
    try {
      const res = await fetch("/api/opex/facturas/editar-campo", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fila: factura.filaExcel, campo: "mes", valor: mes }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo guardar.");
      onGuardado({ mes });
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setGuardando(false);
    }
  }

  return (
    <div>
      <select
        className="text-xs"
        style={{ background: "transparent", border: "1px solid transparent", width: "100%", opacity: guardando ? 0.6 : 1 }}
        value={factura.mes ?? ""}
        disabled={guardando}
        onChange={(e) => guardar(e.target.value)}
      >
        <option value="" disabled>
          —
        </option>
        {NOMBRES_MES_CIERRE.map((nombre, i) => (
          <option key={nombre} value={i + 1}>
            {nombre}
          </option>
        ))}
      </select>
      {error && (
        <p className="text-xs mt-0.5" style={{ color: "var(--peligro)" }}>
          {error}
        </p>
      )}
    </div>
  );
}

/** Edita el Monto (USD) — siempre resoluble aquí porque cada factura ya guarda su línea
 *  de gasto y mes de forma directa al registrarla (a diferencia de CAPEX, no hace falta
 *  adivinar por texto). Esta edición sigue siendo directo en USD — a propósito no se
 *  tocó, el cambio de Soles/IGV es solo para el registro inicial. */
/** Corrige el Monto en Soles sin IGV (ej. se ingresó CON IGV por error) — solo aplica a
 *  facturas ingresadas en Soles (el valor real guardado, no un cálculo de referencia).
 *  NUNCA toca el Monto (USD) ni el Gasto Real; eso se corrige aparte con el campo Monto. */
function CampoMontoSoles({
  factura,
  onGuardado,
  soloLectura,
}: {
  factura: FacturaOpex;
  onGuardado: (cambios: Partial<FacturaOpex>) => void;
  soloLectura?: boolean;
}) {
  const [valorLocal, setValorLocal] = useState(String(factura.montoSoles ?? ""));
  const [enfocado, setEnfocado] = useState(false);
  const [guardando, setGuardando] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!enfocado) setValorLocal(String(factura.montoSoles ?? ""));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [factura.montoSoles]);

  // Ni editable ni hay nada que corregir: es un cálculo de referencia (factura
  // ingresada en USD/EUR), no un valor real guardado en esa celda.
  if (soloLectura || factura.montoSoles == null || factura.montoSolesEsCalculado) {
    return (
      <span title={factura.montoSolesEsCalculado ? "Factura ingresada en otra moneda — equivalente en Soles solo de referencia" : undefined}>
        {factura.montoSoles != null
          ? `${factura.montoSolesEsCalculado ? "≈ " : ""}S/ ${factura.montoSoles.toLocaleString("es-PE", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}${factura.tipoCambio ? ` (TC ${factura.tipoCambio})` : ""}`
          : "—"}
      </span>
    );
  }

  async function guardar() {
    setEnfocado(false);
    const nuevo = Number(valorLocal);
    if (!Number.isFinite(nuevo) || nuevo <= 0 || nuevo === factura.montoSoles) {
      setValorLocal(String(factura.montoSoles));
      return;
    }
    setError(null);
    setGuardando(true);
    try {
      const res = await fetch("/api/opex/facturas/editar-campo", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fila: factura.filaExcel, campo: "montoSoles", valor: nuevo }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo guardar.");
      onGuardado({ montoSoles: nuevo, monto: json.montoNuevo ?? factura.monto });
      if (json.avisoGastoReal) setError(json.avisoGastoReal);
    } catch (e) {
      setValorLocal(String(factura.montoSoles));
      setError((e as Error).message);
    } finally {
      setGuardando(false);
    }
  }

  return (
    <div>
      <div className="flex items-center justify-end gap-0.5">
        <span>S/</span>
        <input
          type="text"
          inputMode="decimal"
          className="text-right text-xs"
          style={{ background: "transparent", border: "1px solid transparent", width: "100%", opacity: guardando ? 0.6 : 1 }}
          value={valorLocal}
          disabled={guardando}
          onChange={(e) => setValorLocal(e.target.value)}
          onFocus={() => setEnfocado(true)}
          onBlur={guardar}
          onKeyDown={(e) => {
            if (e.key === "Enter") (e.target as HTMLInputElement).blur();
          }}
        />
      </div>
      {factura.tipoCambio && <div>TC {factura.tipoCambio}</div>}
      {error && (
        <p className="text-xs mt-0.5" style={{ color: "var(--peligro)" }}>
          {error}
        </p>
      )}
    </div>
  );
}

function MontoFactura({
  factura,
  onGuardado,
  soloLectura,
}: {
  factura: FacturaOpex;
  onGuardado: (cambios: Partial<FacturaOpex>) => void;
  soloLectura?: boolean;
}) {
  const [valorLocal, setValorLocal] = useState(String(factura.monto));
  const [enfocado, setEnfocado] = useState(false);
  const [guardando, setGuardando] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!enfocado) setValorLocal(String(factura.monto));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [factura.monto]);

  if (soloLectura) {
    return <span className="text-right block text-xs">{moneda2(factura.monto)}</span>;
  }

  if (!factura.filaPresupuesto || !factura.mes) {
    return (
      <span
        className="text-right block text-xs"
        style={{ color: "var(--texto-suave)" }}
        title="Esta factura no tiene guardada la línea de gasto o el mes, así que el monto no se puede corregir aquí."
      >
        {moneda2(factura.monto)} 🔒
      </span>
    );
  }

  async function guardar() {
    setEnfocado(false);
    const nuevo = Number(valorLocal);
    if (!Number.isFinite(nuevo) || nuevo === 0 || nuevo === factura.monto) {
      setValorLocal(String(factura.monto));
      return;
    }
    setError(null);
    setGuardando(true);
    try {
      const res = await fetch("/api/opex/facturas/editar-monto", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ filaFactura: factura.filaExcel, montoNuevo: nuevo }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "No se pudo guardar.");
      onGuardado({ monto: nuevo });
    } catch (e) {
      setValorLocal(String(factura.monto));
      setError((e as Error).message);
    } finally {
      setGuardando(false);
    }
  }

  return (
    <div>
      <input
        type="text"
        inputMode="decimal"
        className="text-right text-xs"
        style={{ background: "transparent", border: "1px solid transparent", width: "100%", opacity: guardando ? 0.6 : 1 }}
        value={enfocado ? valorLocal : moneda2(Number(valorLocal) || 0)}
        disabled={guardando}
        onChange={(e) => setValorLocal(e.target.value)}
        onBlur={guardar}
        onKeyDown={(e) => {
          if (e.key === "Enter") (e.target as HTMLInputElement).blur();
        }}
        onFocus={(e) => {
          setEnfocado(true);
          e.target.style.border = "1px solid var(--acento)";
        }}
      />
      {error && (
        <p className="text-xs mt-0.5" style={{ color: "var(--peligro)" }}>
          {error}
        </p>
      )}
    </div>
  );
}
