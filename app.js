/* Utilidades de registro – panel lateral para Excel (Office.js).
   Usa la hoja REGISTRO del libro como motor de cálculo: escribe las entradas en sus celdas
   amarillas, lee los resultados y escribe las filas directamente en las tablas. */
"use strict";
const VERSION = "1.3.0";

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
/* dinero: «$ 1.234.567» y, si hay centavos, «$ 1.234.567,89» */
const fmtNum = (v, dec) => v.toLocaleString("es-CO", { minimumFractionDigits: dec, maximumFractionDigits: dec });
const conCentavos = (v) => Math.abs(v - Math.round(v)) >= 0.005;
const fmt = (v) => (typeof v === "number" && isFinite(v) ? (v < 0 ? "-$ " : "$ ") + fmtNum(Math.abs(v), conCentavos(v) ? 2 : 0) : (v ?? ""));
const fmtEntero = (v) => (typeof v === "number" && isFinite(v) ? (v < 0 ? "-$ " : "$ ") + fmtNum(Math.abs(Math.round(v)), 0) : (v ?? ""));
/* casillas de dinero: se escriben con $ y puntos de miles mientras se teclea */
const aNumero = (t) => { const x = String(t ?? "").replace(/[^\d,.-]/g, "").replace(/\./g, "").replace(",", "."); return x === "" || x === "-" ? NaN : Number(x); };
function textoDinero(v) { if (v === "" || v === null || v === undefined || isNaN(v)) return ""; const r = Math.round(v * 100) / 100; return "$ " + fmtNum(r, conCentavos(r) ? 2 : 0); }
function formatearCasilla(el) {
  const crudo = el.value.replace(/[^\d,]/g, ""); if (crudo === "") { el.value = ""; return; }
  const [ent, ...resto] = crudo.split(","); const dec = resto.join("").slice(0, 2);
  const n = ent.replace(/^0+(?=\d)/, "");
  el.value = "$ " + (n === "" ? "0" : Number(n).toLocaleString("es-CO", { maximumFractionDigits: 0 })) + (crudo.includes(",") ? "," + dec : "");
}
document.addEventListener("input", (e) => { if (e.target.classList && e.target.classList.contains("dinero")) formatearCasilla(e.target); }, true);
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
  s.getRange(C.monto).values = [[isNaN(aNumero(monto)) ? "" : aNumero(monto)]];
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
      let ok = listo[0][0] === true, texto = rev[0][0];
      const deuda = num(v["Saldo antes del pago"]) + num(r["Total de intereses a cobrar"]), monto = aNumero($("#monto").value);
      if (monto > deuda + 1) { ok = false; texto = `El monto supera lo que debe el cliente: máximo ${fmt(deuda)} (saldo más intereses).`; }
      mensaje(msg, texto, ok ? "ok" : "alerta");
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

/* ================= tablas del libro (lectura y escritura directa) ================= */
const T = {
  socios:    { tabla: "TablaSocios", hoja: "SOCIOS" },
  ahorros:   { tabla: "TablaAhorros", hoja: "AHORROS", clave: "ID Socio", id: "ID Transacción Ahorro", prefijo: "AH" },
  mov:       { tabla: "TablaCapitalMov", hoja: "CAPITAL_SOCIOS_MOV", clave: "ID Socio", id: "ID Movimiento", prefijo: " MOV" },
  ieg:       { tabla: "TablaIngresosEgresosGral", hoja: "INGRESOS_EGRESOS_GRAL", clave: "Tipo (Ingreso/Egreso)", id: "ID Transacción IEG", prefijo: "IEG" },
  prestamos: { tabla: "TablaPrestamos", hoja: "PRESTAMOS", clave: "Nombre del Deudor (Cliente)", id: "ID Préstamo", prefijo: "P" },
  partic:    { tabla: "TablaParticipacionPrestamos", hoja: "PARTICIPACION_PRESTAMOS", clave: "ID Préstamo", id: "ID Participación", prefijo: "PART" },
  pagos:     { tabla: "TablaPagosPrestamos", hoja: "PAGOS_PRESTAMOS" },
};
const MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
const MULTAS = { "": 0, "Multa Inasistencia": 10000, "Multa Llegada Tarde": 5000 };
const colLetra = (i) => { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
const vacio = (x) => x === null || x === undefined || String(x).trim() === "";
const num = (x) => (typeof x === "number" && isFinite(x) ? x : 0);
const hoyISO = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; };
const mesDe = (iso) => { const [y, m] = iso.split("-").map(Number); return { mes: MESES[m - 1], anio: y, m }; };
const titulo = (s) => String(s).toLowerCase().replace(/(^|\s)(\p{L})/gu, (a, b, c) => b + c.toUpperCase());
const leerNumero = (el) => aNumero(el.value);

function vistaTabla(def, values, address) {
  const m = String(address).match(/!\$?([A-Z]+)\$?(\d+)/);
  if (!m || m[1] !== "A") throw new Error(`La tabla ${def.tabla} no empieza en la columna A.`);
  const hdr = values[0].map((h) => sinTildes(String(h ?? "").trim()));
  const idx = (n) => { const i = hdr.indexOf(sinTildes(n)); if (i < 0) throw new Error(`No encuentro la columna "${n}" en ${def.hoja}.`); return i; };
  const filas = values.slice(1);
  return { def, filaEnc: +m[2], filas, idx, v: (f, n) => f[idx(n)], usadas: () => filas.filter((f) => !vacio(f[idx(def.clave || def.id || hdr[0])])) };
}

async function leerTablas(ctx, ...defs) {
  const rs = defs.map((d) => { const r = ctx.workbook.tables.getItem(d.tabla).getRange(); r.load("values,address"); return r; });
  await ctx.sync();
  return rs.map((r, i) => vistaTabla(defs[i], r.values, r.address));
}

/* Escribe registros nuevos ({"Nombre de columna": valor}) al final de la tabla, solo en las columnas indicadas:
   las columnas con fórmula se calculan solas. Usa el ID que ya esté en la fila o genera el siguiente. */
async function agregarFilas(ctx, vista, registros) {
  const { def, filas, idx, filaEnc } = vista;
  const largoOriginal = filas.length;
  const kc = idx(def.clave), ic = idx(def.id);
  let ultima = -1;
  filas.forEach((f, i) => { if (!vacio(f[kc])) ultima = i; });
  const desde = ultima + 1, n = registros.length;
  const cols = [...new Set(registros.flatMap((r) => Object.keys(r)))];
  for (let i = desde; i < Math.min(filas.length, desde + n); i++)
    for (const c of cols) if (!vacio(filas[i][idx(c)])) throw new Error(`La fila ${filaEnc + 1 + i} de ${def.hoja} ya tiene datos en "${c}". Revísala antes de continuar.`);
  const tabla = ctx.workbook.tables.getItem(def.tabla);
  for (let i = 0; i < desde + n - filas.length; i++) tabla.rows.add();
  let max = 0;
  const re = new RegExp("^\\s*" + def.prefijo.trim() + "(\\d+)\\s*$");
  filas.forEach((f) => { const m = String(f[ic] ?? "").match(re); if (m) max = Math.max(max, +m[1]); });
  const ids = registros.map((_, k) => { const i = desde + k; const ex = i < filas.length ? filas[i][ic] : ""; return !vacio(ex) ? String(ex) : def.prefijo + String(++max).padStart(4, "0"); });
  const h = ctx.workbook.worksheets.getItem(def.hoja);
  const r1 = filaEnc + 1 + desde, r2 = r1 + n - 1;
  const escribir = (ci, vals) => {
    const rg = h.getRange(`${colLetra(ci)}${r1}:${colLetra(ci)}${r2}`);
    if (vals.some((x) => typeof x === "string" && x.startsWith("="))) rg.formulas = vals.map((x) => [x]); else rg.values = vals.map((x) => [x]);
  };
  escribir(ic, ids);
  for (const c of cols) escribir(idx(c), registros.map((r) => (r[c] === undefined || r[c] === null ? "" : r[c])));
  // actualiza la copia local para que una segunda escritura en la misma tabla siga después
  registros.forEach((r, k) => { const i = desde + k; const f = filas[i] || (filas[i] = new Array(filas[0]?.length || cols.length).fill("")); f[ic] = ids[k]; for (const c of cols) f[idx(c)] = r[c] ?? ""; });
  // si hubo que agrandar la tabla, se asegura de que las filas nuevas tengan las fórmulas de la fila anterior
  if (desde + n > largoOriginal && largoOriginal > 0) {
    const ancho = colLetra(filas[0].length - 1), plantillaFila = filaEnc + largoOriginal;
    const pr1 = Math.max(r1, plantillaFila + 1);
    await ctx.sync();
    const tpl = h.getRange(`A${plantillaFila}:${ancho}${plantillaFila}`); tpl.load("formulasR1C1");
    const nuevas = h.getRange(`A${pr1}:${ancho}${r2}`); nuevas.load("formulasR1C1");
    await ctx.sync();
    tpl.formulasR1C1[0].forEach((fx, j) => {
      if (typeof fx !== "string" || !fx.startsWith("=")) return;
      nuevas.formulasR1C1.forEach((fila, k) => { if (vacio(fila[j])) h.getRange(`${colLetra(j)}${pr1 + k}`).formulasR1C1 = [[fx]]; });
    });
  }
  return { ids, filas: [r1, r2] };
}

async function leerLista(ctx, nombre) {
  const r = ctx.workbook.names.getItem(nombre).getRange(); r.load("values"); await ctx.sync();
  return r.values.map((f) => f[0]).filter((v) => !vacio(v)).map(String);
}

/* datos de socios */
function sociosDe(vs) {
  return vs.usadas().map((f) => ({
    id: String(vs.v(f, "ID Socio")).trim(), nombre: String(vs.v(f, "Nombre Socio") ?? "").replace(/\s+/g, " ").trim(),
    fondo: num(vs.v(f, "Fondo de Ahorro Neto")), disp: num(vs.v(f, "Ahorros Disponibles del Socio")),
    extraInv: num(vs.v(f, "Capital Extra Invertido")), intAhorro: num(vs.v(f, "Total Intereses de Ahorros")),
    intExtra: num(vs.v(f, "Intereses de Aporte Extra por Pagar")), capExtra: num(vs.v(f, "Capital de Aporte Extra por Pagar")),
    liquidez: num(vs.v(f, "Capital Disponible (Liquidez Retirable)")), patrimonio: num(vs.v(f, "Patrimonio Total del Socio")),
  }));
}
function nombreCorto(nombre) {
  const p = nombre.split(" ").filter(Boolean);
  if (p.length >= 3) return titulo(`${p[2]} ${p[0]}`);
  return titulo(nombre);
}
const socioActivo = (s) => s.id !== "S001" && s.fondo > 1;

/* ================= 4. NUEVO PRÉSTAMO ================= */
let datosPrestamo = null;   // { socios, siguienteId }

async function prepararPrestamo() {
  const msg = $("#msgNp");
  try {
    await Excel.run(async (ctx) => {
      const [vs, vp] = await leerTablas(ctx, T.socios, T.prestamos);
      const socios = sociosDe(vs);
      let max = 0; vp.filas.forEach((f) => { const m = String(vp.v(f, "ID Préstamo") ?? "").match(/^P(\d+)$/); if (m) max = Math.max(max, +m[1]); });
      const clientes = [...new Set(vp.usadas().map((f) => String(vp.v(f, "Nombre del Deudor (Cliente)")).trim()))].sort();
      $("#npClientes").innerHTML = clientes.map((c) => `<option value="${esc(c)}">`).join("");
      datosPrestamo = { socios, siguienteId: "P" + String(max + 1).padStart(4, "0") };
    });
    if (!$("#npFecha").value) $("#npFecha").value = hoyISO();
    if (!$("#npDia").value) $("#npDia").value = Number($("#npFecha").value.slice(8, 10));
    calcularPrestamo(true);
  } catch (e) { mensaje(msg, "No pude leer los datos: " + e.message, "error"); }
}

function montosPrestamo() {
  const neto = leerNumero($("#npMonto")), modo = $("#npRetModo").value;
  $("#npRetPctCaja").hidden = modo !== "pct"; $("#npRetValCaja").hidden = modo !== "valor";
  let bruto = neto, formula = null;
  if (!isNaN(neto) && modo === "pct") {
    const p = leerNumero($("#npRetPct")) / 100;
    if (p > 0 && p < 1) { const factor = Math.round((1 - p) * 10000) / 10000; bruto = neto / factor; formula = `=${neto}/${factor}`; }
  } else if (!isNaN(neto) && modo === "valor") {
    const v = leerNumero($("#npRetValor"));
    if (v > 0) { bruto = neto + v; formula = `=${neto}+${v}`; }
  }
  const retencion = isNaN(bruto) ? NaN : bruto - neto;
  return { neto, ret: retencion > 0.004, bruto, retencion, formula };
}

/* Reparto sugerido: los aportes extra que escribas primero; el resto, proporcional a los ahorros disponibles
   de cada socio (sin pasar de lo disponible). Lo que falte lo pone ASAI (S001). */
function calcularPrestamo(repartir) {
  const msg = $("#msgNp"), btn = $("#guardarNp");
  if (!datosPrestamo) return;
  const { neto, ret, bruto, retencion } = montosPrestamo();
  const disp = (s) => Math.max(0, s.disp);
  $("#npId").textContent = datosPrestamo.siguienteId;
  $("#npBruto").textContent = isNaN(bruto) ? "—" : fmt(bruto);
  $("#npRetencion").textContent = isNaN(bruto) || !ret ? "—" : fmt(retencion);
  const socios = datosPrestamo.socios.filter((s) => s.id === "S001" || socioActivo(s));
  const tb = $("#npFondeo");
  if (repartir || !tb.children.length) {
    const extras = Object.fromEntries([...tb.querySelectorAll("input.extra")].map((i) => [i.dataset.s, aNumero(i.value) || 0]));
    const totalExtra = Object.values(extras).reduce((a, b) => a + b, 0);
    const resto = isNaN(bruto) ? 0 : Math.max(0, bruto - totalExtra);
    const otros = socios.filter((s) => s.id !== "S001");
    const sumaDisp = otros.reduce((a, s) => a + Math.max(0, s.disp), 0);
    const ahorro = {};
    otros.forEach((s) => { const d = Math.max(0, s.disp); ahorro[s.id] = sumaDisp > 0 ? (sumaDisp >= resto ? resto * d / sumaDisp : d) : 0; });
    const asai0 = socios.find((s) => s.id === "S001");
    ahorro.S001 = Math.min(asai0 ? disp(asai0) : 0, Math.max(0, resto - Object.values(ahorro).reduce((a, b) => a + b, 0)));
    tb.innerHTML = `<tr><th>Socio</th><th class="num">Disponible</th><th class="num">De ahorros</th><th class="num">Extra</th></tr>` +
      socios.map((s) => `<tr class="${s.id !== "S001" && s.disp <= 0.5 && !extras[s.id] ? "sinDisp" : ""}"><td title="${esc(s.nombre)}">${s.id} ${esc(nombreCorto(s.nombre))}</td><td class="num">${fmtEntero(Math.max(0, s.disp))}</td>
        <td><input class="ahorro num dinero" type="text" inputmode="decimal" data-s="${s.id}" value="${textoDinero(ahorro[s.id])}" placeholder="$ 0"></td>
        <td><input class="extra num dinero" type="text" inputmode="decimal" data-s="${s.id}" value="${textoDinero(extras[s.id] || "")}" placeholder="$ 0"></td></tr>`).join("");
    tb.querySelectorAll("input").forEach((i) => i.addEventListener("input", () => calcularPrestamo(false)));
    const ocultos = tb.querySelectorAll("tr.sinDisp").length;
    $("#npTodos").parentElement.hidden = !ocultos;
    $("#npTodosN").textContent = ocultos;
    tb.classList.toggle("todos", $("#npTodos").checked);
  }
  // totales y validación
  const suma = (cl) => [...tb.querySelectorAll("input." + cl)].reduce((a, i) => a + (aNumero(i.value) || 0), 0);
  const sAh = suma("ahorro"), sEx = suma("extra"), dif = (isNaN(bruto) ? 0 : bruto) - sAh - sEx;
  $("#npTotales").innerHTML = `Ahorros ${fmt(sAh)} + extra ${fmt(sEx)} = <b>${fmt(sAh + sEx)}</b>` + (Math.abs(dif) > 1 ? ` · <span class="rojo">faltan ${fmt(dif)}</span>` : " ✓");
  const sobre = [...tb.querySelectorAll("input.ahorro")].map((i) => ({ i, s: datosPrestamo.socios.find((x) => x.id === i.dataset.s) })).filter(({ i, s }) => (aNumero(i.value) || 0) > disp(s) + 1);
  tb.querySelectorAll("input.ahorro").forEach((i) => i.classList.toggle("excede", sobre.some((x) => x.i === i)));
  const totalDisp = socios.reduce((a, s) => a + disp(s), 0);
  const cliente = $("#npCliente").value.trim();
  let error = "", aviso = "";
  if (!cliente) error = "Escribe el nombre del cliente.";
  else if (isNaN(neto) || neto <= 0) error = "Escribe el monto que recibe el cliente.";
  else if (!$("#npFecha").value) error = "Elige la fecha de entrega.";
  else if (sobre.length) error = "Nadie puede poner más ahorro del que tiene disponible: " + sobre.map(({ s }) => `${s.id} máximo ${fmt(disp(s))}`).join(", ") + ".";
  else if (bruto > totalDisp + sEx + 1) error = `No alcanza: los ahorros disponibles suman ${fmt(totalDisp)}${sEx ? " y los aportes extra " + fmt(sEx) : ""}; faltan ${fmt(bruto - totalDisp - sEx)}. Agrega aportes extra o reduce el monto.`;
  else if (Math.abs(dif) > 1) error = "El reparto entre socios debe sumar el monto del préstamo. Usa «Repartir de nuevo» o ajusta las casillas.";
  mensaje(msg, error || aviso || `Listo para guardar ${datosPrestamo.siguienteId}.`, error ? "alerta" : aviso ? "alerta" : "ok");
  bloquear(btn, !!error);
}

async function guardarPrestamo() {
  const msg = $("#msgNp");
  ocupado(true, "Guardando el préstamo…");
  try {
    const { neto, ret, bruto, retencion, formula } = montosPrestamo();
    const cliente = $("#npCliente").value.trim(), fecha = fechaASerial($("#npFecha").value);
    const tasa = leerNumero($("#npTasa")) / 100, dia = leerNumero($("#npDia"));
    const aportes = [...$("#npFondeo").querySelectorAll("tr")].slice(1).map((tr) => ({
      socio: tr.querySelector("input.ahorro").dataset.s, ah: aNumero(tr.querySelector("input.ahorro").value) || 0, ex: aNumero(tr.querySelector("input.extra").value) || 0,
    }));
    // el redondeo de las casillas se corrige en ASAI para que la suma sea exacta
    const dif = bruto - aportes.reduce((a, x) => a + x.ah + x.ex, 0);
    if (Math.abs(dif) > 1) throw new Error("el reparto no suma el monto del préstamo.");
    aportes.find((x) => x.socio === "S001").ah += dif;
    let id;
    await Excel.run(async (ctx) => {
      const [vp, vi, va] = await leerTablas(ctx, T.prestamos, T.ieg, T.partic);
      const r = await agregarFilas(ctx, vp, [{
        "Fecha de Entrega del Préstamo": fecha, "Nombre del Deudor (Cliente)": cliente,
        "Monto Original Prestado": ret && formula ? formula : neto,
        "Tasa de Interés Anual (%)": tasa, "Frecuencia de Cálculo de Interés": "Anual", "Estado": "Activo",
        "Día de Pago Pactado": isNaN(dia) ? "" : dia,
      }]);
      id = r.ids[0];
      if (ret) await agregarFilas(ctx, vi, [{ "Fecha": fecha, "Tipo (Ingreso/Egreso)": "Ingreso", "Categoría": "Garantía Préstamo", "Subcategoría": "Retencion", "Descripción": `Retención ${cliente}`, "Monto": retencion }]);
      await agregarFilas(ctx, va, aportes.map((x) => ({ "Fecha": fecha, "ID Préstamo": id, "ID Socio": x.socio, "Aporte desde Ahorros Inicial": x.ah, "Aporte Extra (Adicional)": x.ex || "" })));
      await ctx.sync();
      await recalcular(ctx);
      const [vp2] = await leerTablas(ctx, T.prestamos);
      const f = vp2.filas.find((x) => String(vp2.v(x, "ID Préstamo")) === id);
      const conc = f ? vp2.v(f, "Estado de Conciliación de Capital") : "?";
      $("#resNp").innerHTML = `<h3>Préstamo ${esc(id)} guardado ✓</h3><table class="datos">
        <tr><td>Cliente</td><td>${esc(cliente)}</td></tr><tr><td>Monto del préstamo</td><td>${fmt(bruto)}</td></tr>
        ${ret ? `<tr><td>Retención (ingreso ${esc("IEG")})</td><td>${fmt(retencion)}</td></tr>` : ""}
        <tr><td>Socios que participan</td><td>${aportes.filter((x) => x.ah + x.ex > 0).length}</td></tr>
        <tr><td>Conciliación</td><td>${esc(conc)}</td></tr></table>`;
      $("#resNp").hidden = false;
      mensaje(msg, conc === "OK" ? "" : "Revisa la conciliación del préstamo en la hoja PRESTAMOS.", conc === "OK" ? "" : "alerta");
    });
    await refrescarListas();
    ["#npCliente", "#npMonto"].forEach((s) => ($(s).value = ""));
    $("#npFondeo").innerHTML = ""; datosPrestamo = null; bloquear($("#guardarNp"), true);
    await prepararPrestamo();
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

/* ================= 5. AHORROS DEL MES ================= */
let datosAhorro = null;

async function prepararAhorros() {
  const msg = $("#msgAh");
  try {
    if (!$("#ahFecha").value) { const h = hoyISO(); $("#ahFecha").value = h.slice(0, 8) + "01"; }
    await Excel.run(async (ctx) => {
      const [vs, va] = await leerTablas(ctx, T.socios, T.ahorros);
      const filas = va.usadas();
      // cuota más común en los últimos registros
      const recientes = filas.slice(-60), cuenta = {};
      recientes.forEach((f) => { const k = num(va.v(f, "Monto Ahorro")) - num(va.v(f, "Cuota Admin. Aplicada")) + "|" + num(va.v(f, "Cuota Admin. Aplicada")); cuenta[k] = (cuenta[k] || 0) + 1; });
      const [base, admin] = (Object.entries(cuenta).sort((a, b) => b[1] - a[1])[0]?.[0] || "100000|10000").split("|").map(Number);
      if (!$("#ahBase").value) $("#ahBase").value = textoDinero(base);
      if (!$("#ahAdmin").value) $("#ahAdmin").value = textoDinero(admin);
      datosAhorro = { socios: sociosDe(vs).filter(socioActivo), registros: filas.map((f) => ({ socio: String(va.v(f, "ID Socio")).trim(), desc: String(va.v(f, "Descripción") ?? "") })) };
    });
    $("#ahTabla").innerHTML = "";
    pintarAhorros();
  } catch (e) { mensaje(msg, "No pude leer los datos: " + e.message, "error"); }
}

function descAhorro() { const { mes, anio } = mesDe($("#ahFecha").value || hoyISO()); return `Cuota ${mes} ${anio}`; }

function pintarAhorros() {
  if (!datosAhorro) return;
  const d = descAhorro(); $("#ahDesc").textContent = d;
  const base = leerNumero($("#ahBase")) || 0, admin = leerNumero($("#ahAdmin")) || 0;
  const previo = Object.fromEntries([...$("#ahTabla").querySelectorAll("tr[data-s]")].map((tr) => [tr.dataset.s, { m: tr.querySelector("select").value, ok: tr.querySelector("input[type=checkbox]").checked }]));
  $("#ahTabla").innerHTML = `<tr><th></th><th>Socio</th><th>Multa</th><th class="num">Paga</th></tr>` + datosAhorro.socios.map((s) => {
    const ya = datosAhorro.registros.some((r) => r.socio === s.id && sinTildes(r.desc).startsWith(sinTildes(d)));
    const p = previo[s.id] || { m: "", ok: true };
    return `<tr data-s="${s.id}" class="${ya ? "hecho" : ""}"><td><input type="checkbox" ${ya ? "disabled" : p.ok ? "checked" : ""}></td>
      <td title="${esc(s.nombre)}">${s.id} ${esc(nombreCorto(s.nombre))}${ya ? " <small>(ya registrado)</small>" : ""}</td>
      <td><select ${ya ? "disabled" : ""}>${Object.keys(MULTAS).map((k) => `<option value="${esc(k)}" ${k === p.m ? "selected" : ""}>${k ? k.replace("Multa ", "") + " +" + fmtEntero(MULTAS[k]) : "—"}</option>`).join("")}</select></td>
      <td class="num">${ya ? "" : fmtEntero(base + admin + MULTAS[p.m])}</td></tr>`;
  }).join("");
  $("#ahTabla").querySelectorAll("input,select").forEach((x) => x.addEventListener("change", pintarAhorros));
  const sel = filasAhorro();
  const total = sel.reduce((a, r) => a + r["Monto Ahorro"], 0);
  $("#ahTotal").textContent = `${sel.length} cuota(s) · ${fmtEntero(total)}`;
  bloquear($("#guardarAh"), !sel.length || !base);
  mensaje($("#msgAh"), sel.length ? "" : "No hay cuotas marcadas para registrar.", sel.length ? "" : "info");
}

function filasAhorro() {
  const base = leerNumero($("#ahBase")) || 0, admin = leerNumero($("#ahAdmin")) || 0, d = descAhorro(), fecha = fechaASerial($("#ahFecha").value);
  return [...$("#ahTabla").querySelectorAll("tr[data-s]")].filter((tr) => { const c = tr.querySelector("input[type=checkbox]"); return c.checked && !c.disabled; }).map((tr) => {
    const m = tr.querySelector("select").value;
    return { "Fecha Ahorro": fecha, "ID Socio": tr.dataset.s, "Monto Ahorro": base + admin + MULTAS[m], "Cuota Admin. Aplicada": admin + MULTAS[m], "Confirmado": "Sí", "Descripción": m ? `${d} + ${m}` : d };
  });
}

async function guardarAhorros() {
  const msg = $("#msgAh"), regs = filasAhorro();
  if (!regs.length) return;
  ocupado(true, "Registrando cuotas…");
  try {
    let r;
    await Excel.run(async (ctx) => {
      const [va] = await leerTablas(ctx, T.ahorros);
      r = await agregarFilas(ctx, va, regs);
      await ctx.sync(); await recalcular(ctx);
    });
    mensaje(msg, `Registradas ${regs.length} cuota(s): ${r.ids[0]} a ${r.ids[r.ids.length - 1]}.`, "ok");
    datosAhorro = null; await prepararAhorros(); mensaje(msg, `Registradas ${regs.length} cuota(s): ${r.ids[0]} a ${r.ids[r.ids.length - 1]}.`, "ok");
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

/* ================= 6. MOVIMIENTOS DE SOCIO ================= */
let datosMov = null, bSocioMov;

async function prepararMov() {
  const msg = $("#msgMov");
  try {
    await Excel.run(async (ctx) => {
      const [vs, vm] = await leerTablas(ctx, T.socios, T.mov);
      const tipos = await leerLista(ctx, "Lista_TiposMovCapital");
      const movs = vm.usadas().map((f) => ({ socio: String(vm.v(f, "ID Socio")).trim(), tipo: String(vm.v(f, "Tipo Movimiento")), monto: num(vm.v(f, "Monto")), desc: String(vm.v(f, "Descripción/Referencia") ?? "") }));
      datosMov = { socios: sociosDe(vs), movs, tipos };
    });
    const selT = $("#movTipo");
    if (!selT.options.length) selT.innerHTML = datosMov.tipos.map((t) => `<option>${esc(t)}</option>`).join("");
    if (!$("#movFecha").value) $("#movFecha").value = hoyISO();
    if (!$("#loteFecha").value) $("#loteFecha").value = hoyISO();
    bSocioMov.opciones = datosMov.socios.map((s) => `${s.id} · ${s.nombre}`);
    // mes del lote: el siguiente al último lote de retiros de intereses
    const ult = [...datosMov.movs].reverse().find((m) => m.tipo === "Retiro de Interes de Socio" && /Intereses\s+(\p{L}+)/u.test(m.desc));
    const mesUlt = ult ? MESES.findIndex((x) => sinTildes(x) === sinTildes(ult.desc.match(/Intereses\s+(\p{L}+)/u)[1])) : -1;
    const sel = $("#loteMes");
    if (!sel.options.length) { sel.innerHTML = MESES.map((m) => `<option>${m}</option>`).join(""); sel.selectedIndex = mesUlt >= 0 ? (mesUlt + 1) % 12 : new Date().getMonth(); }
    $("#loteTabla").innerHTML = "";
    pintarMov(); pintarLote();
  } catch (e) { mensaje(msg, "No pude leer los datos: " + e.message, "error"); }
}

const corto = (s) => { const m = datosMov && [...datosMov.movs].reverse().find((x) => x.socio === s.id && x.desc.includes(" - ")); return m ? m.desc.split(" - ").pop().replace(/\s+/g, " ").trim() : nombreCorto(s.nombre); };

function limiteMov(s, tipo) {
  if (tipo === "Retiro de Interes de Socio") return { max: s.intExtra, txt: "intereses de aporte extra por retirar" };
  if (tipo === "Retiro de Ahorros de Socio") return { max: Math.max(0, s.disp), txt: "ahorros disponibles; lo demás está prestado" };
  if (tipo === "Retiro de Capital de Socio") return { max: Math.max(0, s.capExtra), txt: "capital extra ya devuelto y sin retirar" };
  return null;
}

function pintarMov() {
  const msg = $("#msgMov"), btn = $("#guardarMov");
  const s = datosMov && datosMov.socios.find((x) => bSocioMov.valor.startsWith(x.id + " "));
  $("#movSaldos").hidden = !s;
  if (!s) { mensaje(msg, "Elige un socio.", "info"); bloquear(btn, true); return; }
  $("#movSaldos").innerHTML = `<table class="datos">
    <tr><td>Fondo de ahorro</td><td>${fmt(s.fondo)}</td></tr>
    <tr><td>Ahorros disponibles (no prestados)</td><td>${fmt(Math.max(0, s.disp))}</td></tr>
    <tr><td>Capital extra invertido</td><td>${fmt(s.extraInv)}</td></tr>
    <tr><td>Capital extra devuelto por retirar</td><td>${fmt(s.capExtra)}</td></tr>
    <tr><td>Intereses de aporte extra por retirar</td><td>${fmt(s.intExtra)}</td></tr>
    <tr class="fuerte"><td>Patrimonio</td><td>${fmt(s.patrimonio)}</td></tr></table>`;
  const tipo = $("#movTipo").value, monto = leerNumero($("#movMonto"));
  const desc = $("#movDesc");
  if (!desc.dataset.editado) {
    const { mes } = mesDe($("#movFecha").value || hoyISO());
    const base = { "Retiro de Interes de Socio": `Retiro Intereses ${mes}`, "Retiro de Ahorros de Socio": "Retiro Ahorro", "Retiro de Capital de Socio": "Retiro Capital", "Ingreso Adicional (Socio)": "Aporte Extra", "Gasto Asumido por Socio": "Gasto asumido", "Ajuste por Capitalización de Intereses": "Ajuste capitalización" }[tipo] || tipo;
    desc.value = `${base} - ${corto(s)}`;
  }
  const lim = limiteMov(s, tipo);
  $("#movMax").innerHTML = lim ? `Máximo: <b>${fmt(lim.max)}</b> <a href="#" id="usarMax">usar el máximo</a>` : "";
  if (lim) $("#usarMax").addEventListener("click", (e) => { e.preventDefault(); $("#movMonto").value = textoDinero(Math.floor(lim.max * 100) / 100); pintarMov(); });
  if (isNaN(monto) || monto <= 0) { mensaje(msg, "Escribe el monto.", "info"); bloquear(btn, true); return; }
  if (lim && monto > lim.max + 0.5) {
    const extra = tipo === "Retiro de Capital de Socio" ? " El resto está dentro de préstamos: retirarlo sería una «compra de cartera», que aún no está definida." : "";
    mensaje(msg, `No alcanza: el máximo es ${fmt(lim.max)} — ${lim.txt}.${extra}`, "alerta"); bloquear(btn, true); return;
  }
  mensaje(msg, `Se registrará: ${tipo}, ${fmt(monto)} para ${s.id}.`, "ok"); bloquear(btn, false);
}

async function guardarMov() {
  const msg = $("#msgMov");
  const s = datosMov.socios.find((x) => bSocioMov.valor.startsWith(x.id + " "));
  ocupado(true, "Guardando…");
  try {
    let r;
    await Excel.run(async (ctx) => {
      const [vm] = await leerTablas(ctx, T.mov);
      r = await agregarFilas(ctx, vm, [{ "Fecha": fechaASerial($("#movFecha").value), "ID Socio": s.id, "Tipo Movimiento": $("#movTipo").value, "Monto": leerNumero($("#movMonto")), "Descripción/Referencia": $("#movDesc").value.trim() }]);
      await ctx.sync(); await recalcular(ctx);
    });
    const txt = `Guardado ${r.ids[0].trim()}.`;
    $("#movMonto").value = ""; delete $("#movDesc").dataset.editado;
    await prepararMov(); mensaje(msg, txt, "ok");
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

function pintarLote() {
  if (!datosMov) return;
  const previo = Object.fromEntries([...$("#loteTabla").querySelectorAll("tr[data-s]")].map((tr) => [tr.dataset.s, { ok: tr.querySelector("input[type=checkbox]").checked, v: tr.querySelector("input.monto").value }]));
  const mes = $("#loteMes").value;
  const socios = datosMov.socios.filter((s) => s.id !== "S001" && (s.intExtra > 0.5 || s.extraInv > 0));
  $("#loteTabla").innerHTML = `<tr><th></th><th>Socio</th><th class="num">Por retirar</th><th class="num">Retira</th></tr>` + socios.map((s) => {
    const ya = datosMov.movs.some((m) => m.socio === s.id && m.tipo === "Retiro de Interes de Socio" && sinTildes(m.desc).includes(sinTildes("Intereses " + mes + " ")));
    const p = previo[s.id] || { ok: s.intExtra > 0.5, v: s.intExtra > 0.5 ? String(Math.floor(s.intExtra * 100) / 100).replace(".", ",") : "" };
    return `<tr data-s="${s.id}" class="${ya ? "hecho" : ""}"><td><input type="checkbox" ${ya ? "disabled" : p.ok ? "checked" : ""}></td>
      <td>${s.id} ${esc(corto(s))}${ya ? " <small>(ya retiró " + esc(mes) + ")</small>" : ""}</td><td class="num">${fmtEntero(s.intExtra)}</td>
      <td><input class="monto num dinero" type="text" inputmode="decimal" value="${ya ? "" : textoDinero(aNumero(p.v))}" ${ya ? "disabled" : ""} title="Máximo ${fmt(s.intExtra)}"></td></tr>`;
  }).join("");
  $("#loteTabla").querySelectorAll("input").forEach((x) => x.addEventListener("change", pintarLote));
  const regs = filasLote(), malos = regs.filter((r) => r._exceso);
  $("#loteTotal").textContent = `${regs.length} retiro(s) · ${fmt(regs.reduce((a, r) => a + r["Monto"], 0))}`;
  const msg = $("#msgLote");
  if (malos.length) mensaje(msg, `Superan lo disponible: ${malos.map((r) => r["ID Socio"]).join(", ")}. Corrige el monto.`, "alerta");
  else mensaje(msg, regs.length ? "" : "Nadie tiene intereses de aporte extra por retirar. Distribuye primero los pagos del mes.", regs.length ? "" : "info");
  bloquear($("#guardarLote"), !regs.length || malos.length > 0);
}

function filasLote() {
  const mes = $("#loteMes").value, fecha = $("#loteFecha").value ? fechaASerial($("#loteFecha").value) : "";
  return [...$("#loteTabla").querySelectorAll("tr[data-s]")].filter((tr) => { const c = tr.querySelector("input[type=checkbox]"); return c.checked && !c.disabled && aNumero(tr.querySelector("input.monto").value) > 0; }).map((tr) => {
    const s = datosMov.socios.find((x) => x.id === tr.dataset.s), monto = aNumero(tr.querySelector("input.monto").value);
    const r = { "Fecha": fecha, "ID Socio": s.id, "Tipo Movimiento": "Retiro de Interes de Socio", "Monto": monto, "Descripción/Referencia": `Retiro Intereses ${mes} - ${corto(s)}` };
    Object.defineProperty(r, "_exceso", { value: monto > s.intExtra + 0.5, enumerable: false });
    return r;
  });
}

async function guardarLote() {
  const msg = $("#msgLote"), regs = filasLote();
  if (!regs.length) return;
  ocupado(true, "Registrando retiros…");
  try {
    let r;
    await Excel.run(async (ctx) => { const [vm] = await leerTablas(ctx, T.mov); r = await agregarFilas(ctx, vm, regs); await ctx.sync(); await recalcular(ctx); });
    const txt = `Registrados ${regs.length} retiro(s): ${r.ids[0].trim()} a ${r.ids[r.ids.length - 1].trim()}.`;
    await prepararMov(); mensaje(msg, txt, "ok");
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

/* ================= 7. INGRESOS Y EGRESOS ================= */
let datosIeg = null;

async function prepararIeg() {
  const msg = $("#msgIeg");
  try {
    await Excel.run(async (ctx) => {
      const [vi] = await leerTablas(ctx, T.ieg);
      const cats = await leerLista(ctx, "Lista_CategoriasGral");
      const filas = vi.usadas().map((f) => ({ id: vi.v(f, "ID Transacción IEG"), fecha: vi.v(f, "Fecha"), tipo: String(vi.v(f, "Tipo (Ingreso/Egreso)")), cat: String(vi.v(f, "Categoría") ?? ""), sub: String(vi.v(f, "Subcategoría") ?? ""), desc: String(vi.v(f, "Descripción") ?? ""), monto: num(vi.v(f, "Monto")) }));
      datosIeg = { cats, filas };
    });
    const sel = $("#iegCat");
    if (!sel.options.length) sel.innerHTML = datosIeg.cats.map((c) => `<option>${esc(c)}</option>`).join("");
    if (!$("#iegFecha").value) $("#iegFecha").value = hoyISO();
    pintarIeg();
  } catch (e) { mensaje(msg, "No pude leer los datos: " + e.message, "error"); }
}

function pintarIeg() {
  if (!datosIeg) return;
  const tipo = document.querySelector("input[name=iegTipo]:checked").value, cat = $("#iegCat").value;
  const subs = [...new Set(datosIeg.filas.filter((f) => f.cat === cat && f.tipo === tipo).map((f) => f.sub.trim()).filter(Boolean))];
  $("#iegSubs").innerHTML = subs.map((s) => `<option value="${esc(s)}">`).join("");
  $("#iegUltimos").innerHTML = `<tr><th>Fecha</th><th>Detalle</th><th class="num">Monto</th></tr>` + datosIeg.filas.slice(-6).reverse().map((f) =>
    `<tr><td>${fmtFecha(f.fecha)}</td><td>${esc(f.tipo === "Egreso" ? "− " : "+ ")}${esc(f.sub.trim())}: ${esc(f.desc)}</td><td class="num">${fmtEntero(f.monto)}</td></tr>`).join("");
  const monto = leerNumero($("#iegMonto")), ok = monto > 0 && $("#iegDesc").value.trim() && $("#iegFecha").value;
  mensaje($("#msgIeg"), ok ? `Se registrará un ${tipo.toLowerCase()} de ${fmt(monto)} en «${cat}».` : "Completa descripción y monto.", ok ? "ok" : "info");
  bloquear($("#guardarIeg"), !ok);
}

async function guardarIeg() {
  const msg = $("#msgIeg");
  ocupado(true, "Guardando…");
  try {
    let r;
    await Excel.run(async (ctx) => {
      const [vi] = await leerTablas(ctx, T.ieg);
      r = await agregarFilas(ctx, vi, [{ "Fecha": fechaASerial($("#iegFecha").value), "Tipo (Ingreso/Egreso)": document.querySelector("input[name=iegTipo]:checked").value, "Categoría": $("#iegCat").value, "Subcategoría": $("#iegSub").value.trim(), "Descripción": $("#iegDesc").value.trim(), "Monto": leerNumero($("#iegMonto")) }]);
      await ctx.sync(); await recalcular(ctx);
    });
    ["#iegSub", "#iegDesc", "#iegMonto"].forEach((s) => ($(s).value = ""));
    await prepararIeg(); mensaje(msg, `Guardado ${r.ids[0]}.`, "ok");
  } catch (e) { mensaje(msg, "No se guardó: " + e.message, "error"); }
  finally { ocupado(false); }
}

/* ================= 8. RESUMEN ================= */
async function prepararResumen() {
  const caja = $("#resumen");
  caja.innerHTML = `<p class="nota">Leyendo el libro…</p>`;
  try {
    await Excel.run(async (ctx) => {
      const [vs, vp, va] = await leerTablas(ctx, T.socios, T.prestamos, T.ahorros);
      const pend = (await cargarListasCtx(ctx)).pagos;
      const socios = sociosDe(vs), hoy = fechaASerial(hoyISO());
      const prest = vp.usadas().map((f) => ({ id: String(vp.v(f, "ID Préstamo")), cliente: String(vp.v(f, "Nombre del Deudor (Cliente)")), entrega: num(vp.v(f, "Fecha de Entrega del Préstamo")),
        saldo: num(vp.v(f, "Capital Pendiente Actual")), estado: String(vp.v(f, "Estado") ?? "").trim(), conc: String(vp.v(f, "Estado de Conciliación de Capital") ?? ""),
        ultimo: num(vp.v(f, "Última Fecha de Pago Registrada")), dia: vp.v(f, "Día de Pago Pactado") }));
      const activos = prest.filter((p) => p.estado === "Activo" || p.estado === "Mora" || (!p.estado && p.saldo > 1));
      const { mes, anio } = mesDe(hoyISO()), cuota = sinTildes(`Cuota ${mes} ${anio}`);
      const pagaron = new Set(va.usadas().filter((f) => sinTildes(String(va.v(f, "Descripción") ?? "")).startsWith(cuota)).map((f) => String(va.v(f, "ID Socio")).trim()));
      const faltanCuota = socios.filter((s) => socioActivo(s) && !pagaron.has(s.id));
      const atrasados = activos.filter((p) => hoy - (p.ultimo > 1 ? p.ultimo : p.entrega) > 35).sort((a, b) => (a.ultimo || a.entrega) - (b.ultimo || b.entrega));
      const alertas = [
        ...prest.filter((p) => !p.estado).map((p) => `${p.id} ${p.cliente}: no tiene <b>Estado</b> (debería ser «Activo»).`),
        ...prest.filter((p) => p.conc && p.conc !== "OK").map((p) => `${p.id} ${p.cliente}: la conciliación de capital dice «${esc(p.conc)}».`),
        ...prest.filter((p) => p.estado === "Pagado" && p.saldo > 1).map((p) => `${p.id} ${p.cliente}: está «Pagado» pero tiene saldo ${fmt(p.saldo)}.`),
        ...activos.filter((p) => p.saldo <= 1 && p.estado).map((p) => `${p.id} ${p.cliente}: saldo en cero; puedes marcarlo «Pagado».`),
      ];
      const sinDia = activos.filter((p) => vacio(p.dia)).length;
      const tarj = (t, v, n) => `<div class="kpi"><span>${t}</span><b>${v}</b>${n ? `<small>${n}</small>` : ""}</div>`;
      caja.innerHTML = `<div class="kpis">
          ${tarj("Préstamos activos", activos.length, "capital " + fmtEntero(activos.reduce((a, p) => a + p.saldo, 0)))}
          ${tarj("Pagos sin distribuir", pend.length, pend.length ? "usa «Distribuir»" : "al día")}
          ${tarj("Disponible para prestar", fmtEntero(socios.reduce((a, s) => a + Math.max(0, s.disp), 0)), "ahorros no prestados")}
          ${tarj("Intereses extra por retirar", fmtEntero(socios.reduce((a, s) => a + s.intExtra, 0)), "")}
        </div>
        <h4>Sin pago registrado hace más de 35 días (${atrasados.length})</h4>
        ${atrasados.length ? `<details ${atrasados.length <= 8 ? "open" : ""}><summary>${atrasados.length <= 8 ? "Ver" : "Ver la lista"} · clic en uno para registrar su pago</summary><table class="lista">${atrasados.map((p) => `<tr><td><a href="#" data-p="${esc(p.id)}">${esc(p.id)} ${esc(p.cliente)}</a></td><td class="num">${p.ultimo > 1 ? "último " + fmtFecha(p.ultimo) : "sin pagos"}</td></tr>`).join("")}</table></details>` : `<p class="nota">Ninguno.</p>`}
        <h4>Cuota de ${mes} pendiente (${faltanCuota.length})</h4>
        <p class="nota">${faltanCuota.length ? faltanCuota.map((s) => `${s.id} ${esc(nombreCorto(s.nombre))}`).join(", ") : "Todos pagaron."}</p>
        <h4>Para revisar (${alertas.length + (sinDia ? 1 : 0)})</h4>
        ${alertas.length || sinDia ? `<ul class="alertas">${alertas.map((a) => `<li>${a}</li>`).join("")}${sinDia ? `<li>${sinDia} préstamo(s) activo(s) sin <b>Día de Pago Pactado</b>: se usa el día de entrega.</li>` : ""}</ul>` : `<p class="nota">Todo en orden.</p>`}`;
      caja.querySelectorAll("a[data-p]").forEach((a) => a.addEventListener("click", (e) => { e.preventDefault(); irAPago(a.dataset.p); }));
    });
  } catch (e) { caja.innerHTML = `<div class="msg error">No pude leer el libro: ${esc(e.message)}</div>`; }
}

function irAPago(idPrestamo) {
  mostrarVista("pago");
  const op = listasActuales.prestamos.find((p) => p.startsWith(idPrestamo + " "));
  if (op) { bPrestamo.poner(op); programarVistaPrevia(); }
}

/* ================= arranque ================= */
let listasActuales = { prestamos: [], pagos: [], socios: [] };
async function cargarListasCtx(ctx) {
  const s = ctx.workbook.worksheets.getItem("LISTAS");
  const r = Object.fromEntries(Object.entries(LISTAS).map(([k, d]) => { const x = s.getRange(d); x.load("values"); return [k, x]; }));
  await ctx.sync();
  const lim = (x) => x.values.map((f) => f[0]).filter((v) => v !== "" && v != null).map(String);
  return { prestamos: lim(r.prestamos), pagos: lim(r.pagos), socios: lim(r.socios) };
}
async function refrescarListas() {
  const l = await cargarListas();
  listasActuales = l;
  bPrestamo.opciones = l.prestamos; bPago.opciones = l.pagos; bSocio.opciones = l.socios;
  $("#nPend").textContent = l.pagos.length ? `${l.pagos.length} pendiente(s). El siguiente: ${l.pagos[0]}` : "No hay pagos pendientes.";
}

const PREPARAR = { prestamo: prepararPrestamo, ahorros: prepararAhorros, mov: prepararMov, caja: prepararIeg, resumen: prepararResumen };
let libroListo = false;
function mostrarVista(v) {
  if (!document.getElementById("v-" + v)) v = "pago";
  document.querySelectorAll(".vista").forEach((x) => (x.hidden = x.id !== "v-" + v));
  document.querySelectorAll(".menu button").forEach((b) => b.classList.toggle("activa", b.dataset.v === v));
  if (libroListo && PREPARAR[v]) PREPARAR[v]();
}

/* La hoja REGISTRO (y LISTAS) siguen siendo el motor de cálculo: se ocultan, no se borran. */
async function ocultarHojasMotor() {
  try {
    await Excel.run(async (ctx) => {
      const hojas = ["REGISTRO", "LISTAS"].map((n) => { const h = ctx.workbook.worksheets.getItemOrNullObject(n); h.load("isNullObject,visibility,name"); return h; });
      const activa = ctx.workbook.worksheets.getActiveWorksheet(); activa.load("name");
      await ctx.sync();
      for (const h of hojas) {
        if (h.isNullObject || h.visibility !== "Visible") continue;
        if (activa.name === h.name) ctx.workbook.worksheets.getItem("PRESTAMOS").activate();
        h.visibility = "Hidden";
      }
      await ctx.sync();
    });
  } catch (e) { /* si no se puede ocultar, no afecta el resto */ }
}


/* ================= preparar un libro que aún no tiene la estructura ================= */
const TABLAS_BASE = ["TablaSocios", "TablaAhorros", "TablaPrestamos", "TablaParticipacionPrestamos", "TablaPagosPrestamos", "TablaDistribucionIntereses", "TablaDevolucionCapital", "TablaCapitalMov", "TablaIngresosEgresosGral"];
const COLS_CLAVE = { TablaPagosPrestamos: ["Fecha de Vencimiento", "Días de Mora", "Interés por Mora (ASAI)", "Estado Distribución"], TablaPrestamos: ["Día de Pago Pactado"] };
let vistaInicial = "pago";

async function diagnosticar() {
  return Excel.run(async (ctx) => {
    const tablas = TABLAS_BASE.map((n) => { const t = ctx.workbook.tables.getItemOrNullObject(n); t.load("isNullObject"); return [n, t]; });
    const hojas = ["REGISTRO", "LISTAS"].map((n) => { const h = ctx.workbook.worksheets.getItemOrNullObject(n); h.load("isNullObject"); return [n, h]; });
    await ctx.sync();
    const faltanTablas = tablas.filter(([, t]) => t.isNullObject).map(([n]) => n);
    if (faltanTablas.length) return { esBalance: false, faltanTablas };
    const enc = Object.keys(COLS_CLAVE).map((n) => { const r = ctx.workbook.tables.getItem(n).getHeaderRowRange(); r.load("values"); return [n, r]; });
    await ctx.sync();
    const encSoc = ctx.workbook.tables.getItem("TablaSocios").getHeaderRowRange(); encSoc.load("values");
    await ctx.sync();
    const faltan = [];
    hojas.forEach(([n, h]) => { if (h.isNullObject) faltan.push(`hoja interna ${n}`); });
    enc.forEach(([n, r]) => COLS_CLAVE[n].forEach((c) => { if (!r.values[0].map((x) => String(x).trim()).includes(c)) faltan.push(`columna «${c}»`); }));
    if (String(encSoc.values[0][0]).trim() !== "ID Socio") faltan.push("encabezado «ID Socio» en SOCIOS");
    // que las hojas internas tengan sus fórmulas (una preparación interrumpida las deja incompletas)
    if (!faltan.length) {
      const muestras = [["LISTAS", "A2"], ["LISTAS", "C51"], ["REGISTRO", "J121"], ["REGISTRO", "G168"], ["PARTICIPACION_PRESTAMOS", "T1"]]
        .map(([h, a]) => { const r = ctx.workbook.worksheets.getItem(h).getRange(a); r.load("formulas"); return [h + "!" + a, r]; });
      await ctx.sync();
      const sinF = muestras.filter(([, r]) => !String(r.formulas[0][0]).startsWith("=")).map(([a]) => a);
      if (sinF.length) faltan.push("fórmulas en " + sinF.join(", ") + " (la preparación anterior quedó incompleta)");
    }
    return { esBalance: true, listo: faltan.length === 0, faltan };
  });
}

async function revisarLibro() {
  let d;
  try { d = await diagnosticar(); }
  catch (e) { $("#error").textContent = "No pude leer el libro: " + e.message; $("#error").hidden = false; return; }
  if (!d.esBalance) {
    $("#error").textContent = "Este libro no parece ser el balance: no encuentro las tablas " + d.faltanTablas.join(", ") + ".";
    $("#error").hidden = false; document.querySelector(".menu").hidden = true;
    document.querySelectorAll(".vista").forEach((x) => (x.hidden = true));
    return;
  }
  if (!d.listo) {
    document.querySelector(".menu").hidden = true;
    document.querySelectorAll(".vista").forEach((x) => (x.hidden = x.id !== "v-preparar"));
    $("#prepFaltan").textContent = "Falta: " + d.faltan.join(", ") + ".";
    return;
  }
  document.querySelector(".menu").hidden = false; $("#v-preparar").hidden = true;
  libroListo = true;
  await ocultarHojasMotor();
  await refrescarListas();
  mensaje($("#msgPago"), "Elige un préstamo.", "info");
  mensaje($("#msgDist"), "Elige un pago pendiente.", "info");
  mostrarVista(vistaInicial);
}

function cargarMotor() {
  if (window.MOTOR) return Promise.resolve();
  return new Promise((ok, mal) => {
    const sc = document.createElement("script"); sc.src = "motor.js?v=" + VERSION;
    sc.onload = ok; sc.onerror = () => mal(new Error("no pude descargar la estructura (¿hay internet?)"));
    document.head.appendChild(sc);
  });
}

async function escribirHoja(ctx, h, nombre, rango, celdas) {
  // por bloques de 20 filas; si un bloque falla, celda por celda para decir cuál
  const { r1, c1 } = (() => { const m = rango.match(/^([A-Z]+)(\d+)/); return { r1: +m[2], c1: m[1] }; })();
  const ancho = celdas[0].length;
  for (let i = 0; i < celdas.length; i += 20) {
    const bloque = celdas.slice(i, i + 20);
    try {
      h.getRange(`${c1}${r1 + i}:${colLetra(ancho - 1)}${r1 + i + bloque.length - 1}`).formulas = bloque;
      await ctx.sync();
    } catch (e) {
      for (let k = 0; k < bloque.length; k++) for (let j = 0; j < ancho; j++) {
        if (bloque[k][j] === "") continue;
        try { h.getRange(`${colLetra(j)}${r1 + i + k}`).formulas = [[bloque[k][j]]]; await ctx.sync(); }
        catch (e2) { throw new Error(`no aceptó la fórmula de ${nombre}!${colLetra(j)}${r1 + i + k}: ${e2.message}`); }
      }
    }
  }
}

async function prepararLibro() {
  const msg = $("#msgPrep");
  ocupado(true, "Descargando la estructura…");
  let paso = "";
  try {
    await cargarMotor();
    const M = window.MOTOR;
    await Excel.run(async (ctx) => {
      const wb = ctx.workbook;
      // cálculo manual mientras se escriben las fórmulas (si la versión de Excel lo permite)
      let modo = null;
      try { wb.application.load("calculationMode"); await ctx.sync(); modo = wb.application.calculationMode; wb.application.calculationMode = "Manual"; await ctx.sync(); } catch (e) { modo = null; }
      // 0. verificación previa: que existan todas las columnas que usan las fórmulas (antes de tocar nada)
      paso = "revisando las tablas";
      const tablasUsadas = [...new Set([...M.referencias.map((x) => x[0]), ...M.tablas.map((x) => x.tabla)])];
      const encab = Object.fromEntries(tablasUsadas.map((t) => { const r = wb.tables.getItem(t).getHeaderRowRange(); r.load("values"); return [t, r]; }));
      await ctx.sync();
      const cols = (t) => encab[t].values[0].map((x) => String(x).trim());
      // SOCIOS con el encabezado de la primera columna en blanco: se le devuelve su nombre (Excel actualiza las fórmulas)
      if (cols("TablaSocios")[0] === "") {
        paso = "nombrando la columna ID Socio";
        wb.tables.getItem("TablaSocios").columns.getItemAt(0).name = "ID Socio";
        await ctx.sync();
        encab.TablaSocios.values[0][0] = "ID Socio";
      }
      const faltanCols = [...M.referencias, ...M.tablas.filter((x) => !x.nueva).map((x) => [x.tabla, x.col])].filter(([t, c]) => !cols(t).includes(c));
      if (faltanCols.length) throw new Error("al libro le faltan estas columnas: " + [...new Set(faltanCols.map(([t, c]) => `«${c}» (${t})`))].join(", ") + ". No se modificó nada más");
      // 1. hojas internas (vacías por ahora)
      paso = "creando las hojas internas";
      const hojas = {};
      for (const n of Object.keys(M.hojas)) { const h = wb.worksheets.getItemOrNullObject(n); h.load("isNullObject"); hojas[n] = h; }
      await ctx.sync();
      for (const n of Object.keys(hojas)) if (hojas[n].isNullObject) hojas[n] = wb.worksheets.add(n);
      await ctx.sync();
      // 2. CONFIG: tipo «Retiro de Ahorros de Socio» y Mora_Desde_ID
      paso = "ajustando CONFIG";
      const cfg = wb.worksheets.getItem("CONFIG");
      const tipos = cfg.getRange("A3:A30"); tipos.load("values");
      const k8 = cfg.getRange("J8:K8"); k8.load("values");
      const pagosCuerpo = wb.tables.getItem("TablaPagosPrestamos").getDataBodyRange(); pagosCuerpo.load("values");
      await ctx.sync();
      const lista = tipos.values.map((f) => String(f[0] ?? "").trim());
      let nTipos = lista.findIndex((x) => x === ""); if (nTipos < 0) nTipos = lista.length;
      if (!lista.slice(0, nTipos).includes("Retiro de Ahorros de Socio")) {
        cfg.getRange(`A${3 + nTipos}`).values = [["Retiro de Ahorros de Socio"]]; nTipos++;
        const ref = `=CONFIG!$A$3:$A$${2 + nTipos}`;
        const nm = wb.names.getItemOrNullObject("Lista_TiposMovCapital"); nm.load("isNullObject"); await ctx.sync();
        if (nm.isNullObject) wb.names.add("Lista_TiposMovCapital", ref);
        else { try { nm.formula = ref; await ctx.sync(); } catch (e) { nm.delete(); wb.names.add("Lista_TiposMovCapital", ref); } }
      }
      if (vacio(k8.values[0][1])) {
        // último ID con datos (las filas vacías de la tabla ya traen el ID escrito)
        const max = pagosCuerpo.values.reduce((a, f) => (typeof f[0] === "number" && !vacio(f[1]) && f[0] > a ? f[0] : a), 0);
        cfg.getRange("J8:K8").values = [["Mora desde ID (transacción)", max + 1]];
      }
      await ctx.sync();
      // 3. nombres
      paso = "creando los nombres";
      // se crean siempre de nuevo y apuntando a un rango (una versión anterior los dejó dañados)
      for (const [n, [h, a]] of Object.entries(M.nombres)) {
        const nm = wb.names.getItemOrNullObject(n); nm.load("isNullObject,value"); await ctx.sync();
        const esperado = ("=" + h + "!" + a.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")).toUpperCase();
        if (!nm.isNullObject && String(nm.value).replace(/['\s]/g, "").toUpperCase() === esperado) continue;
        if (!nm.isNullObject) { nm.delete(); await ctx.sync(); }
        wb.names.add(n, wb.worksheets.getItem(h).getRange(a));
      }
      await ctx.sync();
      // 4. columnas nuevas en las tablas
      paso = "agregando columnas";
      const encs = {};
      for (const t of [...new Set(M.tablas.filter((x) => x.nueva).map((x) => x.tabla))]) { const r = wb.tables.getItem(t).getHeaderRowRange(); r.load("values"); encs[t] = r; }
      await ctx.sync();
      for (const x of M.tablas.filter((y) => y.nueva)) {
        if (!encs[x.tabla].values[0].map((v) => String(v).trim()).includes(x.col)) wb.tables.getItem(x.tabla).columns.add(null, null, x.col);
      }
      await ctx.sync();
      for (const [t, cols] of Object.entries(M.formatos)) for (const [c, f] of Object.entries(cols)) {
        const r = wb.tables.getItem(t).columns.getItem(c).getDataBodyRange(); r.load("rowCount"); await ctx.sync();
        r.numberFormat = Array.from({ length: r.rowCount }, () => [f]);
      }
      await ctx.sync();
      // 5. hojas internas con sus fórmulas
      for (const [n, d] of Object.entries(M.hojas)) {
        paso = `escribiendo la hoja ${n}`; ocupado(true, `Preparando la hoja ${n}…`);
        await escribirHoja(ctx, wb.worksheets.getItem(n), n, d.rango, d.celdas);
      }
      // 6. fórmulas de las columnas calculadas (versión revisada: mora, devoluciones, saldos)
      const conF = M.tablas.filter((x) => x.formula);
      for (let i = 0; i < conF.length; i++) {
        const x = conF[i]; paso = `actualizando la columna «${x.col}» de ${x.tabla}`;
        ocupado(true, `Actualizando fórmulas (${i + 1} de ${conF.length})…`);
        const r = wb.tables.getItem(x.tabla).columns.getItem(x.col).getDataBodyRange(); r.load("rowCount"); await ctx.sync();
        r.formulas = Array.from({ length: r.rowCount }, () => [x.formula]);
        try { await ctx.sync(); } catch (e) { throw new Error(`Excel no aceptó la fórmula de «${x.col}» (${x.tabla}): ${e.message}`); }
      }
      // 7. ID del pago a distribuir
      paso = "enlazando la distribución";
      wb.worksheets.getItem("PARTICIPACION_PRESTAMOS").getRange("T1").formulas = [[M.participacionT1]];
      await ctx.sync();
      ocupado(true, "Recalculando…");
      if (modo) { try { wb.application.calculationMode = modo; await ctx.sync(); } catch (e) { /* sigue */ } }
      try { wb.application.calculate("Full"); await ctx.sync(); } catch (e) { await recalcular(ctx); }
    });
    ocupado(false);
    mensaje(msg, "Libro preparado ✓", "ok");
    await revisarLibro();
  } catch (e) {
    try { await Excel.run(async (ctx) => { ctx.workbook.application.calculationMode = "Automatic"; await ctx.sync(); }); } catch (e2) { /* sin soporte */ }
    mensaje(msg, `No se completó (${paso}): ${e.message}. Si quedó a medias, cierra el libro sin guardar o recupera la versión anterior y vuelve a intentarlo.`, "error");
  } finally { ocupado(false); }
}

Office.onReady(async (info) => {
  $("#version").textContent = "v" + VERSION;
  if (info.host !== Office.HostType.Excel) { $("#error").textContent = "Este complemento funciona en Excel."; $("#error").hidden = false; return; }
  ocupado(false);
  bPrestamo = crearBuscador($("#bPrestamo"), { placeholder: "Escribe el cliente o el código…", alElegir: () => programarVistaPrevia() });
  bPago = crearBuscador($("#bPago"), { placeholder: "Escribe el ID o el cliente…", alElegir: () => vistaDistribucion() });
  bSocio = crearBuscador($("#bSocio"), { placeholder: "Escribe el nombre o el código…", alElegir: () => vistaSocio() });
  bSocioMov = crearBuscador($("#bSocioMov"), { placeholder: "Escribe el nombre o el código…", alElegir: () => { delete $("#movDesc").dataset.editado; pintarMov(); } });
  ["#fecha", "#monto", "#detalle"].forEach((s) => $(s).addEventListener("input", () => { if (bPrestamo.valor) programarVistaPrevia(); }));
  $("#guardarPago").addEventListener("click", guardarPago);
  $("#nuevoPago").addEventListener("click", nuevoPago);
  $("#irDistribuir").addEventListener("click", async () => {
    mostrarVista("distribuir");
    const op = (await cargarListas()).pagos.find((p) => p.startsWith(String(ultimoIdCalculo) + " "));
    if (op) { bPago.poner(op); vistaDistribucion(); }
  });
  $("#distribuir").addEventListener("click", distribuir);
  // nuevo préstamo
  ["#npCliente", "#npTasa", "#npDia"].forEach((s) => $(s).addEventListener("input", () => calcularPrestamo(false)));
  ["#npMonto", "#npRetPct", "#npRetValor"].forEach((s) => $(s).addEventListener("input", () => calcularPrestamo(true)));
  $("#npRetModo").addEventListener("change", () => calcularPrestamo(true));
  $("#npFecha").addEventListener("change", () => { $("#npDia").value = Number($("#npFecha").value.slice(8, 10)) || ""; calcularPrestamo(false); });
  $("#npRepartir").addEventListener("click", () => calcularPrestamo(true));
  $("#npTodos").addEventListener("change", () => $("#npFondeo").classList.toggle("todos", $("#npTodos").checked));
  $("#guardarNp").addEventListener("click", guardarPrestamo);
  // ahorros
  ["#ahFecha", "#ahBase", "#ahAdmin"].forEach((s) => $(s).addEventListener("input", pintarAhorros));
  $("#todosAh").addEventListener("click", (e) => { e.preventDefault(); const cs = [...$("#ahTabla").querySelectorAll("input[type=checkbox]:not(:disabled)")]; const on = !cs.every((c) => c.checked); cs.forEach((c) => (c.checked = on)); pintarAhorros(); });
  $("#guardarAh").addEventListener("click", guardarAhorros);
  // movimientos
  ["#movTipo", "#movFecha"].forEach((s) => $(s).addEventListener("change", () => { delete $("#movDesc").dataset.editado; pintarMov(); }));
  $("#movMonto").addEventListener("input", pintarMov);
  $("#movDesc").addEventListener("input", () => ($("#movDesc").dataset.editado = "1"));
  $("#guardarMov").addEventListener("click", guardarMov);
  document.querySelectorAll("input[name=movModo]").forEach((r) => r.addEventListener("change", () => { const lote = document.querySelector("input[name=movModo]:checked").value === "lote"; $("#movUno").hidden = lote; $("#movLote").hidden = !lote; }));
  ["#loteMes", "#loteFecha"].forEach((s) => $(s).addEventListener("change", pintarLote));
  $("#guardarLote").addEventListener("click", guardarLote);
  // ingresos y egresos
  document.querySelectorAll("input[name=iegTipo]").forEach((r) => r.addEventListener("change", pintarIeg));
  ["#iegCat", "#iegFecha"].forEach((s) => $(s).addEventListener("change", pintarIeg));
  ["#iegDesc", "#iegMonto"].forEach((s) => $(s).addEventListener("input", pintarIeg));
  $("#guardarIeg").addEventListener("click", guardarIeg);
  $("#actResumen").addEventListener("click", prepararResumen);

  document.querySelectorAll(".menu button").forEach((b) => b.addEventListener("click", () => mostrarVista(b.dataset.v)));
  ["#guardarPago", "#distribuir", "#guardarNp", "#guardarAh", "#guardarMov", "#guardarLote", "#guardarIeg"].forEach((s) => bloquear($(s), true));
  const inicial = new URLSearchParams(location.search).get("vista") || "pago";
  vistaInicial = inicial;
  mostrarVista(inicial);
  $("#prepararLibro").addEventListener("click", prepararLibro);
  await revisarLibro();
});
