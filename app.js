/* Utilidades de registro – panel lateral para Excel (Office.js).
   Usa la hoja REGISTRO del libro como motor de cálculo: escribe las entradas en sus celdas
   amarillas, lee los resultados y escribe las filas directamente en las tablas. */
"use strict";

const HOJA = "REGISTRO";
const C = {
  // 1. Registrar pago
  prestamo: "C6", fecha: "C7", monto: "C8", detalle: "C9",
  info1: "E6:F16", res1: "B11:C17", aviso1: "G10", rev1: "C19",
  filasPago: "B23:G24", listo1: "J17", filaPagos: "J14",
  // 2. Distribuir
  pago: "C29", pendientes: "F29", siguiente: "F30",
  info2: "B31:C36", estado2: "E31:F33", rev2: "C38", nota2: "C39",
  ayudas2: "J29:J48", bloque1: "B42:G81", bloque2: "B86:G115",
  // 3. Socio
  socio: "C120", socioIzq: "B122:C125", socioDer: "E122:F125", partic: "B129:G168", nPartic: "J122"
};
const LISTAS = { prestamos: "A2:A151", pagos: "B2:B201", socios: "C2:C51" };

/* ---------- utilidades ---------- */
const $ = (s) => document.querySelector(s);
const fmt = (v) => (typeof v === "number" ? v.toLocaleString("es-CO", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : (v ?? ""));
const fmtEntero = (v) => (typeof v === "number" ? v.toLocaleString("es-CO", { maximumFractionDigits: 0 }) : (v ?? ""));
const fmtPct = (v) => (typeof v === "number" ? (v * 100).toLocaleString("es-CO", { maximumFractionDigits: 2 }) + " %" : (v ?? ""));
const serialAFecha = (n) => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000); return d.toISOString().slice(0, 10); };
const fmtFecha = (n) => { if (typeof n !== "number" || !n) return n ?? ""; const [y, m, d] = serialAFecha(n).split("-"); return `${d}/${m}/${y}`; };
const fechaASerial = (iso) => { const [y, m, d] = iso.split("-").map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
const sinTildes = (s) => String(s).normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function mensaje(el, texto, tipo) {
  el.className = "msg " + (tipo || "");
  el.textContent = texto || "";
  el.hidden = !texto;
}
function ocupado(on, texto) {
  $("#ocupado").hidden = !on;
  if (texto) $("#ocupadoTxt").textContent = texto;
  document.querySelectorAll("button").forEach((b) => (b.disabled = on || b.dataset.bloqueado === "1"));
}
function bloquear(btn, si) { btn.dataset.bloqueado = si ? "1" : "0"; btn.disabled = si; }

async function recalcular(ctx) {
  try { ctx.workbook.application.calculate(Excel.CalculationType.recalculate); await ctx.sync(); } catch (e) { /* algunos entornos no lo permiten; el cálculo automático basta */ }
}
function hoja(ctx) { return ctx.workbook.worksheets.getItem(HOJA); }
async function leer(ctx, ...dirs) {
  const s = hoja(ctx);
  const rs = dirs.map((d) => { const r = s.getRange(d); r.load("values"); return r; });
  await ctx.sync();
  return rs.map((r) => r.values);
}

/* ---------- buscador (lista con búsqueda) ---------- */
function crearBuscador(contenedor, { placeholder, alElegir }) {
  contenedor.innerHTML = `<input type="text" class="buscar" placeholder="${esc(placeholder)}" autocomplete="off"><div class="opciones" hidden></div>`;
  const input = contenedor.querySelector("input");
  const lista = contenedor.querySelector(".opciones");
  let opciones = [], activa = -1, elegido = "";
  function pintar() {
    const palabras = sinTildes(input.value.trim()).split(/\s+/).filter(Boolean);
    const filtradas = opciones.filter((o) => { const t = sinTildes(o); return palabras.every((p) => t.includes(p)); }).slice(0, 60);
    lista.innerHTML = filtradas.map((o, i) => `<div class="opcion${i === activa ? " activa" : ""}" data-v="${esc(o)}">${esc(o)}</div>`).join("") ||
      `<div class="vacia">Sin coincidencias</div>`;
    lista.hidden = false;
  }
  function elegir(v) { elegido = v; input.value = v; lista.hidden = true; activa = -1; alElegir(v); }
  input.addEventListener("focus", () => { activa = -1; pintar(); });
  input.addEventListener("input", () => { activa = -1; elegido = ""; pintar(); });
  input.addEventListener("keydown", (e) => {
    const items = [...lista.querySelectorAll(".opcion")];
    if (e.key === "ArrowDown") { activa = Math.min(activa + 1, items.length - 1); pintar(); e.preventDefault(); }
    else if (e.key === "ArrowUp") { activa = Math.max(activa - 1, 0); pintar(); e.preventDefault(); }
    else if (e.key === "Enter") { const it = items[activa >= 0 ? activa : 0]; if (it) elegir(it.dataset.v); e.preventDefault(); }
    else if (e.key === "Escape") { lista.hidden = true; }
  });
  lista.addEventListener("mousedown", (e) => { const it = e.target.closest(".opcion"); if (it) { e.preventDefault(); elegir(it.dataset.v); } });
  input.addEventListener("blur", () => setTimeout(() => { lista.hidden = true; if (elegido) input.value = elegido; }, 150));
  return {
    set opciones(v) { opciones = v; },
    get valor() { return elegido; },
    poner(v) { elegido = v; input.value = v; },
    limpiar() { elegido = ""; input.value = ""; },
  };
}

/* ---------- carga de listas ---------- */
async function cargarListas() {
  return Excel.run(async (ctx) => {
    const s = ctx.workbook.worksheets.getItem("LISTAS");
    const r = Object.fromEntries(Object.entries(LISTAS).map(([k, d]) => { const x = s.getRange(d); x.load("values"); return [k, x]; }));
    await ctx.sync();
    const lim = (x) => x.values.map((f) => f[0]).filter((v) => v !== "" && v != null).map(String);
    return { prestamos: lim(r.prestamos), pagos: lim(r.pagos), socios: lim(r.socios) };
  });
}

/* ================= 1. REGISTRAR PAGO ================= */
let bPrestamo, bPago, bSocio, ultimoIdCalculo = null, tPrev = null;

function programarVistaPrevia() { clearTimeout(tPrev); tPrev = setTimeout(vistaPrevia, 350); }

async function escribirEntradasPago(ctx) {
  const s = hoja(ctx);
  const fecha = $("#fecha").value, monto = $("#monto").value, det = $("#detalle").value.trim();
  s.getRange(C.prestamo).values = [[bPrestamo.valor || ""]];
  s.getRange(C.fecha).values = [[fecha ? fechaASerial(fecha) : ""]];
  s.getRange(C.monto).values = [[monto === "" ? "" : Number(monto)]];
  s.getRange(C.detalle).values = [[det]];
  await ctx.sync();
  await recalcular(ctx);
}

async function vistaPrevia() {
  const caja = $("#prevPago"), msg = $("#msgPago"), btn = $("#guardarPago");
  if (!bPrestamo.valor) { caja.hidden = true; mensaje(msg, "Elige un préstamo.", "info"); bloquear(btn, true); return; }
  try {
    await Excel.run(async (ctx) => {
      await escribirEntradasPago(ctx);
      const [info, res, aviso, rev, listo, filas] = await leer(ctx, C.info1, C.res1, C.aviso1, C.rev1, C.listo1, C.filasPago);
      const v = Object.fromEntries(info.map((f) => [f[0], f[1]]));
      const r = Object.fromEntries(res.map((f) => [f[0], f[1]]));
      $("#pCliente").textContent = v["Cliente"];
      $("#pEstado").textContent = v["Estado del préstamo"];
      $("#pSaldo").textContent = fmt(v["Saldo antes del pago"]);
      $("#pTasa").textContent = fmtPct(v["Tasa por cuota"]);
      $("#pDia").textContent = v["Día de pago pactado"];
      $("#pAviso").textContent = aviso[0][0] || "";
      $("#pCuota").textContent = v["Cuota número"];
      $("#pVence").textContent = fmtFecha(v["Vencimiento de esta cuota"]);
      $("#pFechaReg").textContent = fmtFecha(v["Fecha que se registrará"]);
      $("#pMoraDias").textContent = v["Días de mora"];
      $("#pUltimo").textContent = v["Último pago registrado"];
      $("#pSinDist").textContent = v["Pagos sin distribuir de este préstamo"];
      $("#pInteres").textContent = fmt(r["Interés de la cuota"]);
      $("#pMora").textContent = fmt(r["Interés por mora (para ASAI)"]);
      $("#pPend").textContent = fmt(r["Intereses pendientes de antes"]);
      $("#pAInt").textContent = fmt(r["Va a intereses"]);
      $("#pACap").textContent = fmt(r["Va a capital"]);
      $("#pSaldoDesp").textContent = fmt(r["Saldo después del pago"]);
      $("#pDetalle").textContent = filas[0][4] || "";
      caja.hidden = false;
      const ok = listo[0][0] === true;
      mensaje(msg, rev[0][0], ok ? "ok" : "alerta");
      bloquear(btn, !ok);
    });
  } catch (e) { mensaje(msg, "No pude calcular: " + e.message, "error"); bloquear(btn, true); }
}

async function guardarPago() {
  const msg = $("#msgPago");
  ocupado(true, "Guardando el pago…");
  try {
    await Excel.run(async (ctx) => {
      await escribirEntradasPago(ctx);
      const [listo, filas, filaPagos, rev] = await leer(ctx, C.listo1, C.filasPago, C.filaPagos, C.rev1);
      if (listo[0][0] !== true) throw new Error(rev[0][0]);
      const f = filaPagos[0][0];
      const pagos = ctx.workbook.worksheets.getItem("PAGOS_PRESTAMOS");
      const tabla = ctx.workbook.tables.getItem("TablaPagosPrestamos");
      const cuerpo = tabla.getDataBodyRange(); cuerpo.load("rowCount");
      const destino = pagos.getRange(`A${f}:F${f + 1}`); destino.load("values");
      await ctx.sync();
      const ultimaFila = cuerpo.rowCount + 1;
      for (let i = 0; i < f + 1 - ultimaFila; i++) tabla.rows.add();
      if (destino.values.some((row) => String(row[1] ?? "").trim() !== "")) throw new Error(`La fila ${f} de PAGOS_PRESTAMOS ya tiene datos. Revisa la tabla antes de guardar.`);
      const valores = filas.map((row) => row.map((x) => (x === null ? "" : x)));
      valores[0][5] = "";                                 // el cálculo de interés no lleva monto
      pagos.getRange(`A${f}:F${f + 1}`).values = valores;
      await ctx.sync();
      await recalcular(ctx);
      // resultado ya calculado por las fórmulas de la tabla
      const hdr = pagos.getRange("A1:P1"); hdr.load("values");
      const res = pagos.getRange(`A${f}:P${f + 1}`); res.load("values");
      await ctx.sync();
      const H = hdr.values[0], fila = (i, n) => res.values[i][H.indexOf(n)];
      ultimoIdCalculo = fila(0, "ID Transacción Préstamo");
      $("#resPago").innerHTML = `
        <h3>Pago guardado ✓</h3>
        <table class="datos">
          <tr><td>IDs</td><td>${ultimoIdCalculo} y ${ultimoIdCalculo + 1}</td></tr>
          <tr><td>Vencimiento</td><td>${fmtFecha(fila(0, "Fecha de Vencimiento"))}</td></tr>
          <tr><td>Interés de la cuota</td><td>${fmt(fila(0, "Interés Generado"))}</td></tr>
          <tr><td>Mora (${fila(0, "Días de Mora")} días, ASAI)</td><td>${fmt(fila(0, "Interés por Mora (ASAI)"))}</td></tr>
          <tr><td>Aplicado a intereses</td><td>${fmt(fila(1, "Aplicado a Intereses"))}</td></tr>
          <tr><td>Aplicado a capital</td><td>${fmt(fila(1, "Aplicado a Capital"))}</td></tr>
          <tr><td>Saldo después del pago</td><td>${fmt(fila(1, "Saldo de Capital (Después de Trans.)"))}</td></tr>
        </table>`;
      $("#resPago").hidden = false; $("#irDistribuir").hidden = false;
      mensaje(msg, "", "");
    });
    await refrescarListas();
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

function nuevoPago() {
  bPrestamo.limpiar(); ["#fecha", "#monto", "#detalle"].forEach((s) => ($(s).value = ""));
  $("#prevPago").hidden = true; $("#resPago").hidden = true; $("#irDistribuir").hidden = true;
  mensaje($("#msgPago"), "Elige un préstamo.", "info"); bloquear($("#guardarPago"), true);
}

/* ================= 2. DISTRIBUIR PAGO ================= */
async function ponerPago(ctx, valor) {
  const id = parseInt(String(valor).split(" ")[0], 10);
  ctx.workbook.names.getItem("Dist_Pago").getRange().values = [[isNaN(id) ? "" : id]];
  await ctx.sync();
  await recalcular(ctx);
}
const ayuda = (vals, celda) => vals[parseInt(celda.slice(1), 10) - 29][0];   // J29..J48

async function vistaDistribucion() {
  const msg = $("#msgDist"), btn = $("#distribuir"), caja = $("#prevDist");
  if (!bPago.valor) { caja.hidden = true; bloquear(btn, true); mensaje(msg, "Elige un pago pendiente.", "info"); return; }
  try {
    await Excel.run(async (ctx) => {
      await ponerPago(ctx, bPago.valor);
      const [info, est, rev, nota, ay, b1, b2] = await leer(ctx, C.info2, C.estado2, C.rev2, C.nota2, C.ayudas2, C.bloque1, C.bloque2);
      const v = Object.fromEntries(info.map((f) => [f[0], f[1]]));
      const e = Object.fromEntries(est.map((f) => [f[0], f[1]]));
      $("#dPrestamo").textContent = v["Préstamo"]; $("#dCliente").textContent = v["Cliente"];
      $("#dFecha").textContent = fmtFecha(v["Fecha del pago"]); $("#dInteres").textContent = fmt(v["Interés para los socios"]);
      $("#dCapital").textContent = fmt(v["Capital a devolver (ahorros)"]); $("#dConc").textContent = e["Conciliación del préstamo"];
      const filas1 = b1.filter((f) => f[3] !== ""), filas2 = b2.filter((f) => f[2] !== "");
      $("#dTabla").innerHTML = filas1.length
        ? `<tr><th>Socio</th><th>Interés</th><th>Tipo</th></tr>` + filas1.map((f) => `<tr><td>${esc(f[3])}</td><td class="num">${fmt(f[4])}</td><td>${esc(f[5])}</td></tr>`).join("")
        : "";
      $("#dTablaCap").innerHTML = filas2.length
        ? `<tr><th>Socio</th><th>Capital</th></tr>` + filas2.map((f) => `<tr><td>${esc(f[2])}</td><td class="num">${fmt(f[3])}</td></tr>`).join("")
        : "";
      $("#dNota").textContent = nota[0][0] || "";
      caja.hidden = false;
      const puede = ayuda(ay, "J45") === true || ayuda(ay, "J46") === true;
      mensaje(msg, rev[0][0], puede ? "ok" : (String(rev[0][0]).startsWith("Pago distribuido") ? "ok" : "alerta"));
      bloquear(btn, !puede);
    });
  } catch (e) { mensaje(msg, "No pude preparar la distribución: " + e.message, "error"); bloquear(btn, true); }
}

async function escribirBloque(ctx, nombreTabla, hojaNombre, filaInicio, filas, prefijo) {
  if (!filas.length) return;
  const tabla = ctx.workbook.tables.getItem(nombreTabla);
  const cuerpo = tabla.getDataBodyRange(); cuerpo.load("rowCount");
  const h = ctx.workbook.worksheets.getItem(hojaNombre);
  const destino = h.getRange(`A${filaInicio}:G${filaInicio + filas.length - 1}`); destino.load("values");
  const ids = tabla.columns.getItemAt(0).getDataBodyRange(); ids.load("values");
  await ctx.sync();
  if (destino.values.some((r) => r.slice(1).some((x) => String(x ?? "").trim() !== "")))
    throw new Error(`Las filas desde la ${filaInicio} de ${hojaNombre} ya tienen datos.`);
  const ultimaFila = cuerpo.rowCount + 1, faltan = filaInicio + filas.length - 1 - ultimaFila;
  for (let i = 0; i < faltan; i++) tabla.rows.add();
  h.getRange(`B${filaInicio}:G${filaInicio + filas.length - 1}`).values = filas;
  // ID de la fila (columna A) si viene vacío
  let max = 0;
  ids.values.forEach(([x]) => { const m = String(x).match(new RegExp("^" + prefijo + "(\\d+)$")); if (m) max = Math.max(max, +m[1]); });
  const colA = destino.values.map((r, i) => [String(r[0] ?? "").trim() !== "" ? r[0] : prefijo + String(++max).padStart(4, "0")]);
  h.getRange(`A${filaInicio}:A${filaInicio + filas.length - 1}`).values = colA;
  await ctx.sync();
}

async function distribuir() {
  const msg = $("#msgDist");
  ocupado(true, "Distribuyendo…");
  try {
    let resumen = [];
    await Excel.run(async (ctx) => {
      await ponerPago(ctx, bPago.valor);
      // Paso 1: intereses (todo se lee antes de escribir)
      let [ay, b1] = await leer(ctx, C.ayudas2, C.bloque1);
      if (ayuda(ay, "J45") === true) {
        const n = Math.max(1, ayuda(ay, "J41"));
        if (n > 40) throw new Error("El préstamo tiene más de 40 filas de interés; distribúyelo desde la hoja REGISTRO.");
        const filas = b1.slice(0, n);
        await escribirBloque(ctx, "TablaDistribucionIntereses", "DISTRIBUCION_INTERESES", ayuda(ay, "J47"), filas, "DI");
        resumen.push(`Intereses: ${filas.length} filas por ${fmt(filas.reduce((a, f) => a + (+f[4] || 0), 0))}`);
        await recalcular(ctx);
      }
      // Paso 2: capital
      let b2; [ay, b2] = await leer(ctx, C.ayudas2, C.bloque2);
      if (ayuda(ay, "J46") === true) {
        const n = ayuda(ay, "J42");
        if (n > 30) throw new Error("El préstamo tiene más de 30 filas de capital; distribúyelo desde la hoja REGISTRO.");
        const filas = b2.slice(0, n);
        await escribirBloque(ctx, "TablaDevolucionCapital", "DEVOLUCION_CAPITAL_SOCIOS", ayuda(ay, "J48"), filas, "DC");
        resumen.push(`Capital: ${filas.length} filas por ${fmt(filas.reduce((a, f) => a + (+f[3] || 0), 0))}`);
        await recalcular(ctx);
      }
      const [est, rev] = await leer(ctx, C.estado2, C.rev2);
      const e = Object.fromEntries(est.map((f) => [f[0], f[1]]));
      resumen.push(`Conciliación del préstamo: ${e["Conciliación del préstamo"]}`);
      mensaje(msg, rev[0][0] + "  " + resumen.join(" · "), e["Conciliación del préstamo"] === "OK" ? "ok" : "alerta");
    });
    await refrescarListas();
    bPago.limpiar(); $("#prevDist").hidden = true; bloquear($("#distribuir"), true);
  } catch (e) { mensaje(msg, "No se completó: " + e.message, "error"); }
  finally { ocupado(false); }
}

/* ================= 3. CONSULTAR SOCIO ================= */
async function vistaSocio() {
  const caja = $("#prevSocio");
  if (!bSocio.valor) { caja.hidden = true; return; }
  try {
    await Excel.run(async (ctx) => {
      hoja(ctx).getRange(C.socio).values = [[bSocio.valor]];
      await ctx.sync(); await recalcular(ctx);
      const [izq, der, part] = await leer(ctx, C.socioIzq, C.socioDer, C.partic);
      $("#sDatos").innerHTML = [...izq, ...der].map((f) => `<tr><td>${esc(f[0])}</td><td class="num">${fmt(f[1])}</td></tr>`).join("");
      const filas = part.filter((f) => f[0] !== "");
      $("#sPart").innerHTML = filas.length
        ? `<tr><th>Préstamo</th><th>Cliente</th><th>Ahorros</th><th>Extra</th><th>%</th></tr>` +
          filas.map((f) => `<tr><td>${esc(f[0])}</td><td>${esc(f[1])}${f[2] !== "Activo" ? " (" + esc(f[2]) + ")" : ""}</td><td class="num">${fmtEntero(f[3])}</td><td class="num">${fmtEntero(f[4])}</td><td class="num">${fmtPct(f[5])}</td></tr>`).join("")
        : `<tr><td>No participa en préstamos vigentes.</td></tr>`;
      caja.hidden = false;
    });
  } catch (e) { $("#sDatos").innerHTML = `<tr><td>Error: ${esc(e.message)}</td></tr>`; caja.hidden = false; }
}

/* ================= arranque ================= */
async function refrescarListas() {
  const l = await cargarListas();
  bPrestamo.opciones = l.prestamos; bPago.opciones = l.pagos; bSocio.opciones = l.socios;
  $("#nPend").textContent = l.pagos.length ? `${l.pagos.length} pendiente(s). El siguiente: ${l.pagos[0]}` : "No hay pagos pendientes.";
}

function mostrarVista(v) {
  document.querySelectorAll(".vista").forEach((x) => (x.hidden = x.id !== "v-" + v));
  document.querySelectorAll(".pestanas button").forEach((b) => b.classList.toggle("activa", b.dataset.v === v));
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) { $("#error").textContent = "Este complemento funciona en Excel."; $("#error").hidden = false; return; }
  bPrestamo = crearBuscador($("#bPrestamo"), { placeholder: "Escribe el cliente o el código…", alElegir: () => programarVistaPrevia() });
  bPago = crearBuscador($("#bPago"), { placeholder: "Escribe el ID o el cliente…", alElegir: () => vistaDistribucion() });
  bSocio = crearBuscador($("#bSocio"), { placeholder: "Escribe el nombre o el código…", alElegir: () => vistaSocio() });
  ["#fecha", "#monto", "#detalle"].forEach((s) => $(s).addEventListener("input", () => { if (bPrestamo.valor) programarVistaPrevia(); }));
  $("#guardarPago").addEventListener("click", guardarPago);
  $("#nuevoPago").addEventListener("click", nuevoPago);
  $("#irDistribuir").addEventListener("click", async () => {
    mostrarVista("distribuir");
    const op = (await cargarListas()).pagos.find((p) => p.startsWith(String(ultimoIdCalculo) + " "));
    if (op) { bPago.poner(op); vistaDistribucion(); }
  });
  $("#distribuir").addEventListener("click", distribuir);
  document.querySelectorAll(".pestanas button").forEach((b) => b.addEventListener("click", () => mostrarVista(b.dataset.v)));
  bloquear($("#guardarPago"), true); bloquear($("#distribuir"), true);
  mostrarVista(new URLSearchParams(location.search).get("vista") || "pago");
  try {
    await Excel.run(async (ctx) => { const s = ctx.workbook.worksheets.getItemOrNullObject(HOJA); s.load("isNullObject"); await ctx.sync(); if (s.isNullObject) throw new Error("sin hoja"); });
    await refrescarListas();
    mensaje($("#msgPago"), "Elige un préstamo.", "info");
    mensaje($("#msgDist"), "Elige un pago pendiente.", "info");
  } catch (e) {
    $("#error").textContent = "Abre el libro del balance (versión con la hoja REGISTRO) para usar estas herramientas.";
    $("#error").hidden = false;
  }
});
