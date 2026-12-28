/*
 * Genera la PPT ejecutiva de Cierre QAQC desde los datos ya calculados:
 * datos_desaladora.json, datos_talabre.json, estatus_datos.json (Arqueros) e
 * historial_cierre.json. No contiene cifras escritas a mano.
 *
 * Estructura: 3 láminas consolidadas + 6 por proyecto, las mismas y en el mismo
 * orden para los tres: portada · resumen · estado por área · carpetas y
 * caminatas · detalles P1 y P2 · foco.
 *
 * Reglas que aplica (ver CLAUDE.md):
 *   · P1 y P2 van SIEMPRE por separado, en todas las láminas.
 *   · P3 y P4 no se proponen como trabajo: no se abordan mientras el cliente no
 *     formalice su ejecución (Mauricio Rocha, 31-07-2026). Se declaran aparte.
 *   · Toda cifra de carpetas dice cuántas están terminadas y cuántas faltan.
 *   · Ningún titular afirma ritmo sin compararlo con el corte anterior.
 *
 * Uso:  node gen_ppt.js     (siempre DESPUÉS de los scripts de Python)
 */
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const K = require("../ppt_comun.js");
const { C, nf, pctN, pct, pc, plural, signo, lista, z, lectura, BARRAS, soloSi, minimoVisible, X0, ANCHO, colorAvance } = K;

const AQUI = __dirname;
const leer = (f) => { const r = path.join(AQUI, f); return fs.existsSync(r) ? JSON.parse(fs.readFileSync(r, "utf8")) : null; };
const D = leer("estatus_datos.json"), X = leer("datos_desaladora.json"), Y = leer("datos_talabre.json");
const HIST = leer("historial_cierre.json") || [];

const p = new pptxgen();
p.defineLayout({ name: "W", width: 13.333, height: 7.5 });
p.layout = "W";
p.author = "Control de Proyecto";
p.title = "Control de Cierre QAQC — Carpetas · Caminatas · Detalles P1 y P2";
const B = K.crear(p, { aqui: AQUI, logos: AQUI, cap: "" });

const CERO = { total: 0, cerrados: 0, abiertos: 0, atrasados: 0 };
const hom = (v) => (v ? { ...v, atrasados: v.atrasados ?? v.vencidos ?? 0 } : { ...CERO });
/** Abiertos dentro de su fecha que requieren trabajo de Besalco. */
const enPlazo = (v) => v.enPlazoPorTrabajar ?? Math.max(v.abiertos - v.atrasados, 0);
const mapa = (o) => Object.fromEntries(Object.entries(o || {}).map(([k, v]) => [k, hom(v)]));
const suma = (...vs) => vs.reduce((o, v) => { for (const k of ["total", "cerrados", "abiertos", "atrasados", "esperandoCliente", "vencidosEnCliente", "noAceptados", "sinFechaPorEjecutar"]) o[k] = (o[k] || 0) + (v[k] || 0); return o; }, { ...CERO });
// Lo abierto se separa según de quién depende: por ejecutar (Besalco) y ya hecho,
// en revisión del cliente. Hoy solo Arqueros lo declara; en los otros da cero.
const enCli = (v) => v.esperandoCliente || 0, porEj = (v) => v.abiertos - enCli(v), atrEj = (v) => v.atrasados - (v.vencidosEnCliente || 0);
const iso = (t) => { const [d, m, a] = String(t || "").split("-"); return a ? `${a}-${m}-${d}` : ""; };
const ddmm = (i) => (i ? `${i.slice(8, 10)}-${i.slice(5, 7)}` : "");
const DISC = { "Instrumentación y Control": "Instr. y Control" };
const dcorta = (d) => DISC[d] || d;
/** Los que más pesan, en texto: «Piping 53, Eléctrica 40». */
const top = (o, campo, n = 3) => Object.entries(o || {}).filter(([, v]) => v[campo] > 0)
  .sort((a, b) => b[1][campo] - a[1][campo]).slice(0, n).map(([k, v]) => `${dcorta(k)}: ${nf(v[campo])}`).join(" · ");
/** «283 P1 y 219 P2», sin nombrar la que está en cero. */
const p12 = (q, campo) => ["P1", "P2"].filter((k) => q.P[k][campo]).map((k) => `${nf(q.P[k][campo])} ${k}`).join(" y ");

/** Un grupo de abiertos partido por quién lo tiene; lo de BSMT, por su plazo. */
function vT(v) { const sf = v.sinFechaPorEjecutar || 0, atr = atrEj(v); return { abiertos: v.abiertos, cli: enCli(v), atr, sf, plazo: porEj(v) - atr - sf }; }
/** «16 en poder de BSMT: 10 atrasados y 158 sin fecha», sin nombrar lo que está en cero. */
const bsmtTxt = (v) => { const x = vT(v); return `En poder de BSMT: ${lista([x.plazo ? `${nf(x.plazo)} en plazo` : "", x.atr ? plural(x.atr, "atrasado", "atrasados") : "", x.sf ? `${nf(x.sf)} sin fecha comprometida` : ""].filter(Boolean))}.`; };
const titTen = (k, v) => `${nf(v.abiertos)} ${k} ${v.abiertos === 1 ? "abierto" : "abiertos"}: ` + (enCli(v) && porEj(v) ? `${nf(enCli(v))} en revisión y ${nf(porEj(v))} en poder de BSMT` : enCli(v) ? "todos en revisión del cliente" : "todos en poder de BSMT");
/** Una lámina con las dos prioridades si caben; si no, una por prioridad. */
function laminasTen(nombre, P, grupos, bajada, pie, seccion) {
  const juntas = B.cabenJuntas(Object.values(grupos), 1.92), ks = Object.keys(grupos);
  (juntas ? [ks] : ks.map((k) => [k])).forEach((sel) => {
    const v = sel.length > 1 ? suma(P.P1, P.P2) : P[sel[0]];
    s = p.addSlide(); B.lienzo(s, false);
    const y = B.cabeza(s, `${nombre} · ${sel.join(" y ")} abiertos: quién los tiene`, titTen(sel.length > 1 ? "P1 y P2" : sel[0], v), `${v.abiertos ? bsmtTxt(v) : ""} ${bajada(sel, v)}`.trim());
    B.tenencia(s, sel.map((k) => grupos[k]), y);
    B.footer(s, false, pie, seccion);
  });
}
/** Filas de una prioridad para «quién lo tiene»: áreas, y en Desaladora las
 *  áreas del punch dentro de cada zona, con el resto sumado en una fila. */
const filaT = (n, v, nivel) => ({ n, nivel, ...vT(v) });
function filasTen(q, k, max) {
  return q.areas.flatMap((a) => {
    const v = (q.porArea[k] || {})[a]; if (!v || !v.abiertos) return [];
    const nom = q.nomArea(a), hijos = q.subAreas ? Object.entries(q.subAreas(a, k)).filter(([, w]) => w.abiertos).sort((x, w) => w[1].abiertos - x[1].abiertos) : [];
    if (hijos.length === max + 1) max += 1;   // «Otras 1 áreas» ocupa lo mismo que nombrarla
    const r = hijos.slice(max);
    return [filaT(q.subAreas ? `Zona ${a}` : `${a}${nom ? ` · ${nom}` : ""}`, v, 0),
      ...hijos.slice(0, max).map(([c, w]) => filaT(`${c} · ${q.nomSub[c] || ""}`.replace(/ · $/, ""), w, 1)),
      ...(r.length ? [filaT(`Otras ${r.length} áreas`, suma(...r.map(([, w]) => w)), 1)] : [])];
  });
}
/** Por qué cambió el atraso cuando no fue por cierres (Desaladora, 28-12-2026). */
function porQueAtraso(q) {
  const m = q.movItem; if (!m) return null;
  const s = (c) => m.P1.deAtrasados[c] + m.P2.deAtrasados[c], ant = m.P1.atrasadosAntes + m.P2.atrasadosAntes, f = m.fechaMasUsada;
  return s("refechados") > s("cerrados") ? { ant, ref: s("refechados"), cer: s("cerrados"),
    txt: `De los ${nf(ant)} atrasados del ${ddmm(m.desde)}, a ${nf(s("refechados"))} se les cambió la fecha requerida${f ? ` (${nf(f.items)} al ${f.fecha})` : ""} y ${nf(s("cerrados"))} se cerraron.` } : null;
}

// =====================================================================
// Los tres proyectos con los mismos nombres de campo.
// `faltan`: por qué no está terminada cada carpeta y en manos de quién está.
// =====================================================================
const PROY = [];
if (X) {
  const cp = X.carpetas, q = X.punch.porCategoria, zs = Object.keys(X.subsistemas.porZona);
  PROY.push({
    id: "DESALADORA", num: "01", cod: X.meta.codigo, nombre: "Desaladora", cliente: X.meta.cliente,
    desc: X.meta.descripcion, contrato: X.meta.contrato, corte: X.meta.corteTexto, hoy: X.meta.hoy,
    cap: `Fuente: REPORTE_GERENCIAL (corte ${X.meta.corteTexto}) + Listado de Puntos Punch (corte ${X.meta.cortePunchTexto || X.meta.hoy}) · Atrasos al ${X.meta.hoy}`,
    detalleUni: `${nf(X.subsistemas.total)} subsistemas (${Object.entries(X.subsistemas.porTipo).map(([k, v]) => `${nf(v)} ${k}`).join(" · ")}) en ${lista(zs)}.` +
      (X.componentes && X.componentes.total ? `\n${nf(X.componentes.total)} componentes ya entregados no suman al universo: son entregas parciales de un subsistema ya contado.` : ""),
    sus: ["ítem de punch", "ítems de punch"], area: "zona", areas: zs, subs: X.subsistemas.total,
    cams: Object.entries(X.caminatasPorTipo).filter(([, v]) => v[v.vigente] && v[v.vigente].aplica)
      .map(([t, v]) => ({ t: `Caminata ${v.vigente} · ${t === "Operable" ? "Operables" : t}`, r: v[v.vigente].realizada, n: v[v.vigente].aplica })),
    camArea: (a) => { const v = X.caminatasPorZona[a].vigente; return { r: v.realizada, n: v.aplica }; },
    subsArea: (a) => X.caminatasPorZona[a].subs, nomArea: (a) => (X.subsistemas.zonaNombres || {})[a],
    carp: { modo: "estado", term: cp.aprobadas, total: cp.total, entregadas: cp.entregadas },
    estados: [["Aprobada", "terminada", C.goodD], ["En revisión", "cliente", C.blue], ["Rechazada", "besalco", C.crit],
              ["En preparación", "besalco", C.warnD], ["Sin entregar", "besalco", C.neutral]],
    carpArea: (a) => cp.porZona[a], carpTot: cp.estados,
    P: { P0: hom(q.P0), P1: hom(q.P1), P2: hom(q.P2), P3: hom(q.P3) },
    disc: { P1: mapa(X.punch.p1PorDisciplina), P2: mapa(X.punch.p2PorDisciplina) },
    porArea: { P1: Object.fromEntries(zs.map((k) => [k, hom(X.punch.porZona[k].P1)])), P2: Object.fromEntries(zs.map((k) => [k, hom(X.punch.porZona[k].P2)])) },
    subAreas: (a, k) => Object.fromEntries(Object.entries(X.punch.porZona[a].porArea || {}).map(([c, v]) => [c, hom(v[k])])), nomSub: X.punch.areasNombre || {},
    movItem: X.punch.movimiento, declaraRevision: X.punch.declaraRevision,
    ant: X.punch.antiguedadPorPrioridad, sem: X.semaforo,
    reingreso: (cp.enRevisionDesde || {}).Aprobada || 0,
  });
}
if (Y) {
  const cp = Y.carpetas, q = Y.dt.porPrioridad, AV = Y.dt.abiertosVivos;
  const tramos = (v) => ({ "Al 100%": v.en100, "95% a 99,9%": v.sobre95 - v.en100, "80% a 95%": v.sobre80 - v.sobre95, "Bajo 80%": v.bajo80 });
  const p2a = Y.dt.p2PorArea;
  PROY.push({
    id: "TALABRE", num: "02", cod: Y.meta.codigo, nombre: "Talabre", cliente: Y.meta.cliente,
    desc: Y.meta.descripcion, contrato: Y.meta.contrato, corte: Y.meta.corteTexto, hoy: Y.meta.hoy,
    cap: `Fuente: STATUS_PROTOCOLIZACIÓN (corte ${Y.meta.corteTexto})` +
      (Y.control.dtConservado ? ` · Registro de DT del ${Y.meta.corteDT}, contrastado con los pendientes de este corte` : " + Detalle_de_Terminaciones") + ` · Atrasos al ${Y.meta.hoy}`,
    detalleUni: `${nf(Y.subsistemas.total)} subsistemas en ${Y.areas.length} áreas · ${nf(Y.dt.global.total)} detalles de terminación levantados.`,
    sus: ["DT", "DT"], area: "área", areas: Y.areas, subs: Y.subsistemas.total,
    cams: ["1", "2"].map((k) => ({ t: `Caminata ${k}`, r: Y.caminatas[k].realizada, n: Y.caminatas[k].exigible, extra: Y.caminatas[k].programada })),
    camArea: (a) => { const v = Y.caminatasPorArea[a]["2"]; return { r: v.realizada, n: v.exigible ?? v.total }; },
    subsArea: (a) => Y.caminatasPorArea[a].subs, nomArea: () => null,
    carp: { modo: "avance", term: cp.en100, total: cp.total, promedio: cp.promedio, revCliente: cp.enRevisionCliente, de: cp.porCerrarDe || null, deArea: cp.porCerrarDeArea || {} },
    estados: [["Al 100%", "terminada", C.goodD], ["95% a 99,9%", "avance", C.blue], ["80% a 95%", "avance", C.warnD], ["Bajo 80%", "avance", C.crit]],
    carpArea: (a) => tramos(cp.porArea[a]), carpTot: tramos(cp), pec: (a) => cp.porArea[a].promedio,
    P: { P1: hom(q.P1), P2: hom(q.P2), P3: hom(q.P3), P4: hom(q.P4) },
    disc: { P1: mapa(Y.dt.p1PorDisciplina), P2: mapa(Y.dt.p2PorDisciplina), todas: mapa(Y.dt.porDisciplina) },
    porArea: { P1: mapa(Y.dt.p1PorArea), P2: p2a ? mapa(p2a) : null },
    abiertosArea: AV ? AV.porArea : null, llaves: Y.llaves,
    antTodas: Y.dt.antiguedad, sem: Y.semaforo,
  });
}
if (D) {
  const t = D.ctop.global, q = D.dt.tipos, cg = D.cam.global;
  const est = (v) => ({ "Aprobada": v.aprob, "En revisión": v.rev, "Observada": v.obs, "Rechazada": v.rech, "Sin entregar": v.total - v.aprob - v.rev - v.obs - v.rech });
  PROY.push({
    id: "ARQUEROS", num: "03", cod: "P2342", nombre: "Arqueros", cliente: "MASA",
    desc: (D.meta && D.meta.proyecto) || "Contrato Electromecánico Planta Concentradora y de Espesado", corte: D.meta.corteGeneral || D.meta.corte_texto, hoy: D.meta.corte_texto, docCorte: "estatus general",
    cap: `Fuente: Estatus_Resumen_General_QAQC (corte ${D.meta.corteGeneral || D.meta.corte_texto})` + (D.pendientes ? ` + listado de P1 y P2 abiertos (${D.meta.corte_texto})` : "") + ` · Atrasos al ${D.meta.corte_texto}`,
    detalleUni: `${nf(cg.subs)} subsistemas en ${D.areas.length} áreas (${D.areas.join(" · ")}) · ${nf(D.dt.global.total)} detalles de terminación levantados.`,
    sus: ["detalle", "detalles"], area: "área", areas: D.areas, subs: cg.subs,
    cams: [{ t: "Caminata 80%", r: cg.c80, n: cg.subs }, { t: "Caminata 100%", r: cg.c100, n: cg.subs }],
    camArea: (a) => ({ r: D.cam.byArea[a].c100, n: D.cam.byArea[a].subs }),
    subsArea: (a) => D.cam.byArea[a].subs, nomArea: (a) => D.areaNames[a],
    carp: { modo: "estado", term: t.aprob, total: t.total, entregadas: t.entregadas },
    estados: [["Aprobada", "terminada", C.goodD], ["En revisión", "cliente", C.blue], ["Observada", "besalco", C.warnD],
              ["Rechazada", "besalco", C.crit], ["Sin entregar", "besalco", C.neutral]],
    carpArea: (a) => est(D.ctop.byArea[a]), carpTot: est(t),
    P: { P1: hom(q.P1), P2: hom(q.P2), P3: hom(q.P3) },
    disc: { P1: mapa(D.dt.p1Esp), P2: mapa(D.dt.p2Esp) }, porArea: { P1: mapa(D.dt.p1Area), P2: mapa(D.dt.p2Area) },
    ant: D.dt.antiguedadPorPrioridad, sem: D.semaforo, nuevos: D.pendientes,
  });
}

// ---------- derivados comunes ----------
const lunes = (i) => { const d = new Date(i + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + ((8 - d.getUTCDay()) % 7)); return d.toISOString().slice(0, 10); };
PROY.forEach((q) => {
  q.g = suma(q.P.P1, q.P.P2);
  q.g0 = (c) => (q.P.P1[c] || 0) + (q.P.P2[c] || 0);
  q.serie = HIST.filter((h) => h.proyecto === q.id && h.corte <= iso(q.hoy));
  q.prev = q.serie.length > 1 ? q.serie[q.serie.length - 2] : null;
  q.falta = q.carp.total - q.carp.term;
  q.cam = q.cams.length && q.id === "DESALADORA" ? { r: q.cams.reduce((a, c) => a + c.r, 0), n: q.cams.reduce((a, c) => a + c.n, 0) } : q.cams[q.cams.length - 1];
  q.camFalta = q.cam.n - q.cam.r;
  const de = (quien) => q.estados.filter(([, m]) => m === quien).reduce((a, [e]) => a + (q.carpTot[e] || 0), 0);
  q.enCliente = de("cliente"); q.enBesalco = de("besalco");
});
/** Movimiento de una prioridad —o de P1+P2— contra el corte anterior. */
const mov = (q, k) => {
  if (!q.prev || !q.prev.P1) return null;
  const a = k === "g" ? suma(q.prev.P1, q.prev.P2) : hom(q.prev[k]), b = k === "g" ? q.g : q.P[k];
  // Cruzado ítem a ítem no lo ensucia un cambio de prioridad: el 28-12 ocho P1
  // pasaron a P2 y la resta de totales decía «0 P1 cerrados» cuando fueron 5.
  const e = q.movItem && q.movItem.desde === q.prev.corte ? (k === "g" ? ["P1", "P2"] : [k]).reduce((o, c) => ({ lev: o.lev + q.movItem[c].nuevos, cer: o.cer + q.movItem[c].cerrados }), { lev: 0, cer: 0 }) : null;
  return { lev: e ? e.lev : b.total - a.total, cer: e ? e.cer : b.cerrados - a.cerrados, ab: b.abiertos - a.abiertos, atr: b.atrasados - a.atrasados, antes: a.abiertos };
};
/** ¿El proyecto trae corte de ESTA semana? Los archivos llegan de a uno: sumar el
 *  movimiento del que todavía conserva el corte anterior lo informaba dos veces. */
const alDia = (q) => q.serie.length > 0 && lunes(q.serie[q.serie.length - 1].corte) === lunes(iso(CORTE));
const desde = (q) => (q.prev ? `vs. ${ddmm(q.prev.corte)}` : "");
/** Variación escrita, con el color de si es buena o mala. */
const delta = (d, q, unidad, subirEsBueno) => d === null || d === undefined ? null : {
  txt: d === 0 ? `= sin cambio ${desde(q)}` : `${d > 0 ? "▲" : "▼"} ${signo(d)} ${unidad} ${desde(q)}`,
  color: d === 0 ? C.ink2 : (d > 0) === subirEsBueno ? C.goodD : C.crit };
const estilo = (v) => colorAvance(pctN(v.cerrados, v.total), v.atrasados);
const faltanTxt = (q) => q.estados.slice(1).map(([e]) => [e, q.carpTot[e] || 0]).filter(([, v]) => v)
  .map(([e, v]) => q.carp.modo === "avance" ? `${nf(v)} ${e === "Bajo 80%" ? "bajo 80%" : "entre " + e.replace(" a ", " y ")}` : `${nf(v)} ${v === 1 ? e.toLowerCase() : e.toLowerCase().replace(/ada$/, "adas")}`).join(" · ");

/** De qué caminata salen los detalles nuevos, si vienen casi todos de una. */
function deDonde(q) {
  const o = Object.entries((q.nuevos && q.nuevos.origen) || {}).sort((a, b) => b[1] - a[1]), n = o.reduce((a, [, v]) => a + v, 0);
  return n && o[0][1] > n * 0.8 ? ` ${o[0][1] === n ? "Todos los nuevos" : `${nf(o[0][1])} de los nuevos`} son de la «${o[0][0]}».` : "";
}
function lecturaDetalles(q) {
  const m = mov(q, "g"), ab = p12(q, "abiertos");
  if (!q.g.abiertos) return [`P1 y P2 están cerrados al 100%.`,
    `${nf(q.P.P1.total)} P1 y ${nf(q.P.P2.total)} P2 levantados, ninguno abierto.` +
    (["P3", "P4"].some((k) => q.P[k] && q.P[k].abiertos) ? ` Quedan ${lista(["P3", "P4"].filter((k) => q.P[k] && q.P[k].abiertos).map((k) => `${nf(q.P[k].abiertos)} ${k}`))}, fuera de gestión hasta que el cliente formalice su ejecución.` : "")];
  if (!m) return [`P1 va en ${pct(q.P.P1.cerrados, q.P.P1.total)} de cierre y P2 en ${pct(q.P.P2.cerrados, q.P.P2.total)}.`, `Quedan abiertos ${ab}.`];
  // Siete cierres sobre 502 abiertos no son «se está cerrando trabajo»: bajo el
  // 5% del pendiente, lo que hay que decir es que la semana casi no se movió.
  const poco = Math.max(m.cer, 0) + Math.max(m.lev, 0) < m.antes * 0.05, dA = m.atr;
  const atr = dA && !porQueAtraso(q) ? ` Los atrasados ${dA > 0 ? "suben" : "bajan"} de ${nf(q.g.atrasados - dA)} a ${nf(q.g.atrasados)}.` : "";
  const semana = `En la semana se cerraron ${nf(Math.max(m.cer, 0))} y se levantaron ${nf(Math.max(m.lev, 0))}`;
  return lectura([
    { cuando: poco && (m.cer > 0 || m.lev > 0), h: "La semana casi no se movió.", d: `${semana}: los P1+P2 abiertos ${m.ab ? `pasan de ${nf(m.antes)} a ${nf(q.g.abiertos)}` : `siguen en ${nf(q.g.abiertos)}`} (${ab}).${atr}` },
    { cuando: m.ab > 0 && m.cer > 0, h: "Se cerró trabajo, pero entró más del que se cerró.", d: `${semana}: los P1+P2 abiertos suben de ${nf(m.antes)} a ${nf(q.g.abiertos)} (${ab}).${deDonde(q)}` },
    { cuando: m.ab > 0, h: "El pendiente crece y no hubo cierres.", d: `Los P1+P2 abiertos suben de ${nf(m.antes)} a ${nf(q.g.abiertos)} (${ab}).` },
    { cuando: m.ab < 0 && m.cer > 0, h: "El pendiente baja porque se está cerrando trabajo.", d: `${semana}: los P1+P2 abiertos bajan de ${nf(m.antes)} a ${nf(q.g.abiertos)} (${ab}).` },
    { cuando: m.ab === 0 && m.cer > 0, h: "Lo que se cerró se compensó con lo que entró.", d: `${semana}: siguen ${nf(q.g.abiertos)} P1+P2 abiertos (${ab}).` },
    { cuando: true, h: "P1 y P2 no se movieron en la semana.", d: `Siguen ${nf(q.g.abiertos)} abiertos (${ab}).` },
  ]);
}
/** Lo que ya está hecho y lo que falta: solo si el proyecto lo distingue. */
function lecturaCliente(q) {
  const c = enCli(q.g), e = porEj(q.g), por = (f) => lista(["P1", "P2"].filter((k) => f(q.P[k])).map((k) => `${nf(f(q.P[k]))} ${k}`));
  if (!c) return null;
  return [`${nf(c)} de los ${nf(q.g.abiertos)} abiertos ya están hechos y en revisión del cliente.`, `Son ${por(enCli)}. En poder de BSMT ${e === 1 ? "queda 1" : `quedan ${nf(e)}`}: ${por(porEj)}` +
    (q.g.noAceptados ? `, incluidos ${nf(q.g.noAceptados)} que el cliente devolvió como no aceptados.` : ".")];
}
function lecturaAtraso(q) {
  const a = q.g.atrasados, pq = porQueAtraso(q);
  if (!q.g.abiertos) return null;
  if (pq) return [`El atraso baja de ${nf(pq.ant)} a ${nf(a)}, pero no por cierres.`, pq.txt];
  if (!a) return ["Nada de lo abierto está vencido.", `Los ${nf(q.g.abiertos)} P1+P2 abiertos siguen dentro de su fecha comprometida.`];
  const por = Object.fromEntries(q.areas.map((k) => [k, suma(hom(q.porArea.P1[k]), hom((q.porArea.P2 || {})[k]))]));
  const discs = {}; ["P1", "P2"].forEach((k) => Object.entries(q.disc[k]).forEach(([d, v]) => { discs[d] = suma(discs[d] || CERO, v); }));
  return [`${nf(a)} de los ${nf(q.g.abiertos)} abiertos ya vencieron (${pct(a, q.g.abiertos)}).`,
    `${a === 1 ? "Es" : "Son"} ${p12(q, "atrasados")}. Por ${q.area}, ${top(por, "atrasados")}. Por disciplina, ${top(discs, "atrasados")}.` +
    (q.g0("sinFecha") ? ` Otros ${nf(q.g0("sinFecha"))} no tienen fecha comprometida: así no pueden figurar como atrasados.` : "")];
}
function lecturaCarpetas(q) {
  const f = q.falta, dT = q.prev && q.prev.terminadas != null ? q.carp.term - q.prev.terminadas : null;
  if (!f) return ["Todas las carpetas están terminadas.", `${nf(q.carp.total)} de ${nf(q.carp.total)}.`];
  if (q.carp.modo === "avance") {
    const cerca = q.carpTot["95% a 99,9%"], v = Object.fromEntries(q.areas.map((a) => [a, { n: q.carpArea(a)["95% a 99,9%"] }]));
    const de = q.carp.de, todas = cerca === f;
    return [cerca ? `Faltan ${nf(f)} carpetas y ${todas ? "todas" : nf(cerca)} están a menos de 5 puntos del 100%.` : `Faltan ${nf(f)} carpetas por cerrar.`,
      (todas ? "" : `${faltanTxt(q)}. `) + (de ? `${nf(de.besalco)} dependen de Besalco y ${nf(de.cliente)} están en revisión del cliente.` : "") +
      (cerca && !todas ? ` Las más cercanas están en ${top(v, "n")}.` : "") +
      (dT ? ` ${signo(dT)} terminadas en la semana.` : dT === 0 ? " Ninguna se terminó en la semana." : "")];
  }
  return lectura([
    { cuando: q.enBesalco > q.enCliente, h: `Faltan ${nf(f)} carpetas y ${nf(q.enBesalco)} dependen de Besalco.`, d: "" },
    { cuando: q.enCliente > q.enBesalco, h: `Faltan ${nf(f)} carpetas y ${nf(q.enCliente)} esperan respuesta del cliente.`, d: "" },
    { cuando: true, h: `Faltan ${nf(f)} carpetas por cerrar.`, d: "" },
  ]).map((s, i) => i === 0 ? s : `${faltanTxt(q)}.` +
    (dT > 0 ? ` El cliente aprobó ${nf(dT)} en la semana.` : dT < 0 ? ` Las terminadas bajan de ${nf(q.prev.terminadas)} a ${nf(q.carp.term)}` +
      (q.reingreso ? `: ${nf(q.reingreso)} de las que están en revisión ya tenían una versión aprobada.` : ".") : dT === 0 ? " Sin aprobaciones nuevas en la semana." : ""));
}
function lecturaCaminatas(q) {
  if (!q.camFalta) return ["Las caminatas están completas.", q.cams.map((c) => `${c.t}: ${nf(c.r)}/${nf(c.n)}`).join(" · ") + "."];
  const v = Object.fromEntries(q.areas.map((a) => { const c = q.camArea(a); return [a, { n: c.n - c.r }]; }));
  return [`${q.camFalta === 1 ? "Queda" : "Quedan"} ${plural(q.camFalta, "subsistema", "subsistemas")} por caminar.`, `${q.cams.map((c) => `${c.t}: ${nf(c.r)}/${nf(c.n)}`).join(" · ")}. Están en ${top(v, "n")}.`];
}

// =====================================================================
// CONSOLIDADO
// =====================================================================
const cortes = [...new Set(PROY.map((q) => q.hoy))].sort((a, b) => iso(a).localeCompare(iso(b)));
const CORTE = cortes[cortes.length - 1];
const sumar = (f) => PROY.reduce((a, q) => a + f(q), 0);
const T3 = { P1: suma(...PROY.map((q) => q.P.P1)), P2: suma(...PROY.map((q) => q.P.P2)),
  subs: sumar((q) => q.subs), term: sumar((q) => q.carp.term), carp: sumar((q) => q.carp.total),
  camR: sumar((q) => q.cam.r), camN: sumar((q) => q.cam.n) };
T3.g = suma(T3.P1, T3.P2);
const CAP3 = `Fuente: reportes de los ${PROY.length} proyectos · ` + PROY.map((q) => `${q.nombre} ${q.hoy}`).join(" · ");
/** Las dos celdas de una prioridad: cierre con su fracción, abiertos con su atraso. */
const celdasP = (v) => [
  { txt: pct(v.cerrados, v.total), sub: `${nf(v.cerrados)}/${nf(v.total)}`, bold: true, color: estilo(v) },
  { txt: nf(v.abiertos), sub: v.abiertos ? plural(v.atrasados, "atrasado", "atrasados") : "",
    color: v.atrasados ? C.crit : C.ink, subColor: v.atrasados ? C.crit : C.ink2 }];
let s;

if (PROY.length > 1) {
  s = p.addSlide();
  B.portada(s, "CONTROL DE CALIDAD", "Cierre QAQC", `Carpetas, caminatas y detalles de terminación · ${PROY.length} proyectos`,
    `${nf(T3.subs)} subsistemas (${PROY.map((q) => `${q.nombre} ${nf(q.subs)}`).join(" · ")}).\n` +
    `Los detalles se miden sobre P1 y P2, por separado: P3 y P4 no se abordan mientras el cliente no formalice su ejecución.`,
    [[pct(T3.camR, T3.camN), "Caminata vigente realizada"],
     [`${nf(T3.term)}/${nf(T3.carp)}`, `Carpetas terminadas · faltan ${nf(T3.carp - T3.term)}`],
     [pct(T3.P1.cerrados, T3.P1.total), `Cierre de P1 · ${nf(T3.P1.abiertos)} abiertos`],
     [pct(T3.P2.cerrados, T3.P2.total), `Cierre de P2 · ${nf(T3.P2.abiertos)} abiertos`]],
    `Corte: ${CORTE}`, CAP3);

  // ---------------- los tres proyectos ----------------
  s = p.addSlide(); B.lienzo(s, false);
  const y0 = B.cabeza(s, "Consolidado", "Los tres proyectos, cifra a cifra",
    "Terminada es la carpeta aprobada por el cliente en Desaladora y Arqueros, y la que está al 100% de avance (PEC) en Talabre.");
  const filas3 = PROY.map((q) => [
    { txt: q.nombre, sub: `${q.cod} · ${q.cliente}`, bold: true, size: 13 }, nf(q.subs),
    { txt: pct(q.cam.r, q.cam.n), sub: `${nf(q.cam.r)}/${nf(q.cam.n)}` },
    { txt: `${nf(q.carp.term)}/${nf(q.carp.total)}`, sub: pct(q.carp.term, q.carp.total), bold: true },
    { txt: nf(q.falta), color: C.copperT, bold: true },
    celdasP(q.P.P1)[0], celdasP(q.P.P2)[0]]);
  const tot = [{ txt: `Los ${PROY.length} proyectos`, size: 13 }, nf(T3.subs), { txt: pct(T3.camR, T3.camN), sub: `${nf(T3.camR)}/${nf(T3.camN)}` },
    { txt: `${nf(T3.term)}/${nf(T3.carp)}`, sub: pct(T3.term, T3.carp) }, { txt: nf(T3.carp - T3.term), color: C.copperT },
    celdasP(T3.P1)[0], celdasP(T3.P2)[0]];
  tot.total = true; filas3.push(tot);
  const y1 = B.tabla(s, [{ t: "PROYECTO", w: 2.3, al: "left" }, { t: "SUBSISTEMAS", w: 1.0 }, { t: "VIGENTE", w: 1.0 },
    { t: "TERMINADAS", w: 1.1 }, { t: "FALTAN", w: 0.9 }, { t: "CIERRE DE P1", w: 1.1 }, { t: "CIERRE DE P2", w: 1.1 }], filas3, y0, { rh: 0.6, pt: 13, ptSub: 10, y1: 5.0,
    grupos: [{ n: 1 }, { n: 2, t: "CAMINATAS", color: C.goodD }, { n: 2, t: "CARPETAS · CRP", color: C.copperT }, { n: 2, t: "DETALLES · DT", color: C.blue }] });
  const peor = PROY.slice().sort((a, b) => b.g.atrasados - a.g.atrasados)[0];
  const masF = PROY.slice().sort((a, b) => b.falta - a.falta)[0];
  const sinAb = PROY.filter((q) => !q.g.abiertos);
  B.lecturas(s, "Lectura del corte", [
    ...PROY.map((q) => [q, porQueAtraso(q)]).filter(([, x]) => x).map(([q, x]) => [`En ${q.nombre} el atraso baja de ${nf(x.ant)} a ${nf(q.g.atrasados)}, pero no por cierres.`, x.txt]),
    PROY.some(porQueAtraso) ? null : T3.g.atrasados
      ? [`${peor.nombre} concentra el atraso.`, `${nf(peor.g.atrasados)} de los ${nf(T3.g.atrasados)} P1+P2 atrasados (${pct(peor.g.atrasados, T3.g.atrasados)}): ${nf(peor.P.P1.atrasados)} P1 y ${nf(peor.P.P2.atrasados)} P2.` +
         (sinAb.length ? ` ${lista(sinAb.map((q) => q.nombre))} no ${sinAb.length > 1 ? "tienen" : "tiene"} P1 ni P2 abiertos.` : "")]
      : ["No hay P1 ni P2 atrasados.", "Ningún proyecto tiene detalles vencidos en las dos prioridades que se gestionan."],
    T3.carp - T3.term
      ? [`Faltan ${nf(T3.carp - T3.term)} de ${nf(T3.carp)} carpetas por cerrar.`, `${masF.nombre} tiene ${nf(masF.falta)} de ellas; ` + PROY.filter((q) => q !== masF).map((q) => `${q.nombre}, ${nf(q.falta)}`).join("; ") + "."]
      : ["Todas las carpetas están terminadas.", `${nf(T3.carp)} de ${nf(T3.carp)}.`],
    ...PROY.filter((q) => enCli(q.g)).map((q) => [`En ${q.nombre}, ${nf(enCli(q.g))} de los ${nf(q.g.abiertos)} abiertos los revisa el cliente.`,
      `Ya están hechos. En poder de BSMT quedan ${nf(porEj(q.g))}: ${lista(["P1", "P2"].filter((k) => porEj(q.P[k])).map((k) => `${nf(porEj(q.P[k]))} ${k}`))}.`]),
    T3.camN - T3.camR ? [`${T3.camN - T3.camR === 1 ? "Queda" : "Quedan"} ${plural(T3.camN - T3.camR, "subsistema", "subsistemas")} por caminar.`, PROY.filter((q) => q.camFalta).map((q) => `${q.nombre}: ${nf(q.camFalta)}`).join(" · ") + "."] : null,
  ].filter(Boolean), y1 + 0.22, 6.88);
  B.footer(s, false, CAP3, "consolidado");

  // ---------------- P1 y P2 abiertos: quién los tiene ----------------
  laminasTen("Consolidado", T3, Object.fromEntries(["P1", "P2"].map((k) => { const sin = PROY.filter((q) => !q.P[k].abiertos).map((q) => q.nombre); return [k, { t: `${k} abiertos`, v: vT(T3[k]), unidad: "Proyecto y área", conPlazo: true, conSf: !!(T3.P1.sinFechaPorEjecutar || T3.P2.sinFechaPorEjecutar),
    cero: `Los ${nf(T3[k].total)} ${k} levantados están cerrados.`,
    filas: PROY.filter((q) => q.P[k].abiertos).flatMap((q) => [filaT(q.nombre, q.P[k], 0), ...filasTen(q, k, 0).filter((f) => !f.nivel).sort((a, b) => b.abiertos - a.abiertos).map((f) => ({ ...f, nivel: 1, n: q.area === "área" ? `Área ${f.n}` : f.n }))]),
    pie: sin.length ? `Sin ${k} abiertos: ${sin.join(" · ")}.` : "" }]; })),
    () => "En revisión del cliente están los ya ejecutados y enviados.", CAP3, "consolidado");

  // ---------------- evolución ----------------
  // Los cortes de los tres no caen el mismo día (Arqueros declaró el 04-12 en la
  // semana del 07-12): se alinean por el lunes en que se armó el informe.
  const sem = [...new Set(HIST.map((h) => lunes(h.corte)))].filter((d) => d <= lunes(iso(CORTE))).sort();
  if (sem.length > 2) {
    s = p.addSlide(); B.lienzo(s, false);
    const m = PROY.map((q) => alDia(q) ? [q, mov(q, "P1"), mov(q, "P2")] : [q, null, null]), falta = PROY.filter((q) => !alDia(q)).map((q) => q.nombre);
    const dAb = m.reduce((a, [, x, w]) => a + (x ? x.ab : 0) + (w ? w.ab : 0), 0);
    const y2 = B.cabeza(s, "Consolidado · Evolución",
      `P1+P2 abiertos: ${dAb < 0 ? `bajan ${nf(-dAb)}` : dAb > 0 ? `suben ${nf(dAb)}` : "sin cambio"} en la semana`,
      m.filter(([q]) => alDia(q)).map(([q, a, b]) => { const v = (a ? a.ab : 0) + (b ? b.ab : 0); return `${q.nombre} ${v > 0 ? `sube ${nf(v)}` : v < 0 ? `baja ${nf(-v)}` : "no se mueve"}`; }).join(" · ") +
      (falta.length ? `. ${lista(falta)} todavía sin corte nuevo` : "") + `. La curva cubre ${sem.length} cortes, desde el ${ddmm(sem[0])}.` +
      PROY.map((q) => { const x = porQueAtraso(q); return x ? ` En ${q.nombre} los atrasados bajan porque ${nf(x.ref)} cambiaron de fecha, no porque se cerraran.` : ""; }).join(""));
    // Un proyecto sin corte esa semana conserva su último valor.
    const val = (q, k) => { let u = null; return sem.map((d) => { const h = q.serie.filter((v) => lunes(v.corte) === d).pop(); if (h && h[k]) u = h[k].abiertos; return u; }); };
    ["P1", "P2"].forEach((k, i) => s.addChart(p.ChartType.line, PROY.map((q) => ({ name: q.nombre, labels: sem.map((d) => ddmm(d).replace("-", "/")), values: val(q, k) })), {
      x: X0 + i * 6.235, y: y2, w: 6.095, h: 2.5, chartColors: [C.crit, C.blue, C.warnD], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 5,
      showTitle: true, title: `${k} abiertos por corte`, titleFontFace: K.FT, titleFontSize: 13, titleColor: C.ink,
      showLegend: true, legendPos: "b", legendFontFace: K.FT, legendFontSize: 11, legendColor: C.ink2,
      catAxisLabelFontFace: K.FT, catAxisLabelFontSize: 9, catAxisLabelColor: C.ink2, catAxisLabelFrequency: Math.ceil(sem.length / 8),
      valAxisLabelFontFace: K.FT, valAxisLabelFontSize: 9, valAxisLabelColor: C.ink2, valAxisLabelFormatCode: "#,##0", valAxisMinVal: 0,
      valAxisLineShow: false, valGridLine: { color: "E4E9EF", style: "solid", size: 0.75 }, catGridLine: { style: "none" }, chartArea: { fill: { color: C.white } } }));
    const d = (v) => ({ txt: v === 0 ? "=" : signo(v), color: v === 0 ? C.ink2 : v < 0 ? C.goodD : C.crit, bold: v !== 0 });
    // El atraso que baja por cambio de fechas no se pinta de verde: no es un logro.
    const neutro = (c, si) => (si && c.txt !== "=" ? { ...c, color: C.ink2 } : c);
    const fila = (n, a, b, mv) => [{ txt: n, bold: true }, ...[a, b].flatMap((w) => w ? [nf(Math.max(w.lev, 0)), nf(Math.max(w.cer, 0)), d(w.ab), neutro(d(w.atr), mv)] : ["—", "—", "—", "—"])];
    const tt = (j) => m.reduce((o, r) => { if (r[j]) for (const c of ["lev", "cer", "ab", "atr"]) o[c] += r[j][c]; return o; }, { lev: 0, cer: 0, ab: 0, atr: 0 });
    const ft = fila(falta.length ? "Suma de los informados" : `Los ${PROY.length} proyectos`, tt(1), tt(2), PROY.some(porQueAtraso)); ft.total = true;
    B.tabla(s, [{ t: "MOVIMIENTO DE LA SEMANA", w: 2.5, al: "left" }, ...["P1", "P2"].flatMap((k) => [{ t: "LEVANTADOS", w: 1.2 }, { t: "CERRADOS", w: 1.2 }, { t: "ABIERTOS", w: 1.2 }, { t: "ATRASADOS", w: 1.2 }])],
      m.map(([q, a, b]) => fila(`${q.nombre} · ${alDia(q) ? desde(q) : "sin corte nuevo"}`, a, b, !!porQueAtraso(q))).concat([ft]), y2 + 2.62, { rh: 0.36, pt: 12, y1: 6.9, grupos: [{ n: 1 }, { n: 4, t: "P1", color: C.blue }, { n: 4, t: "P2", color: C.copperT }] });
    B.footer(s, false, CAP3, "consolidado");
  }
}

// =====================================================================
// POR PROYECTO — las mismas seis láminas para los tres
// =====================================================================
PROY.forEach((q) => {
  const { P1, P2 } = q.P, av = q.carp.modo === "avance", LA = q.area === "zona" ? "La zona" : "El área", entT = q.carp.entregadas;
  const nCarp = (e) => Object.values(e).reduce((x, w) => x + w, 0), term = (e) => e[q.estados[0][0]] || 0;

  // ---------------- portada ----------------
  s = p.addSlide();
  B.portada(s, `PROYECTO ${q.num} · ${q.cod}`, q.nombre, `${q.desc} · ${q.cliente}`, (q.contrato ? `Contrato ${q.contrato} · ` : "") + q.detalleUni,
    [[pct(q.cam.r, q.cam.n), "Caminata vigente realizada"],
     [`${nf(q.carp.term)}/${nf(q.carp.total)}`, `Carpetas terminadas · faltan ${nf(q.falta)}`],
     [pct(P1.cerrados, P1.total), `Cierre de P1 · ${plural(P1.abiertos, "abierto", "abiertos")}`],
     [pct(P2.cerrados, P2.total), `Cierre de P2 · ${plural(P2.abiertos, "abierto", "abiertos")}`]],
    `Corte: ${q.hoy}` + (q.corte !== q.hoy ? ` (${q.docCorte || "reporte gerencial"} del ${q.corte})` : "") + (q.prev ? `   ·   Corte anterior: ${q.prev.corte.split("-").reverse().join("-")}` : ""), q.cap);

  // ---------------- resumen ejecutivo ----------------
  s = p.addSlide(); B.lienzo(s, false);
  B.cabeza(s, `${q.nombre} · Resumen ejecutivo`, "Estado global de los tres frentes");
  const tarj = (k) => { const v = q.P[k], m = mov(q, k); return {
    t: `Cierre de ${k}`, p: pct(v.cerrados, v.total), v: `${nf(v.cerrados)}/${nf(v.total)}`, color: estilo(v), barra: { pct: pctN(v.cerrados, v.total) },
    d: v.abiertos ? plural(v.abiertos, "abierto", "abiertos") + ` · ${plural(v.atrasados, "atrasado", "atrasados")}` + (v.sinFecha ? ` · ${nf(v.sinFecha)} sin fecha` : "") + (v.tramite ? ` · ${nf(v.tramite)} en trámite` : "") : "Ninguno abierto",
    delta: m && delta(m.ab, q, "abiertos", false) }; };
  const dT = q.prev && q.prev.terminadas != null ? q.carp.term - q.prev.terminadas : null;
  const yc = B.tarjetas(s, [
    ...q.cams.map((c) => ({ t: c.t, p: pct(c.r, c.n), v: `${nf(c.r)}/${nf(c.n)}`, color: colorAvance(pctN(c.r, c.n), 0), barra: { pct: pctN(c.r, c.n) },
      d: (c.n - c.r ? `${plural(c.n - c.r, "subsistema", "subsistemas")} por caminar` : "Completa") + (c.extra ? ` · ${nf(c.extra)} agendadas en plazo` : "") })),
    { t: "Carpetas terminadas", p: pct(q.carp.term, q.carp.total), v: `${nf(q.carp.term)}/${nf(q.carp.total)}`, color: q.falta ? C.copperT : C.goodD,
      barra: { pct: pctN(q.carp.term, q.carp.total) }, d: q.falta ? `Faltan ${nf(q.falta)}: ${faltanTxt(q)}` : "Todas terminadas", delta: delta(dT, q, "terminadas", true) },
    tarj("P1"), tarj("P2")]);
  B.lecturas(s, "Lectura del período", [lecturaDetalles(q), lecturaCliente(q), lecturaAtraso(q), lecturaCarpetas(q),
    // Con cinco lecturas no cabe holgado: la que sobra es «las caminatas están completas».
    enCli(q.g) && !q.camFalta ? null : lecturaCaminatas(q)].filter(Boolean), yc + 0.2, 6.88);
  B.footer(s, false, q.cap, q.nombre);

  // ---------------- P1 y P2 abiertos: quién los tiene ----------------
  const de = q.carp.de;
  if (q.g.abiertos) {
    const sf = q.g0("sinFechaPorEjecutar") > 0, deCli = (ks) => ks.reduce((x, k) => x + (q.P[k].vencidosEnCliente || 0), 0), dev = (ks) => ks.reduce((x, k) => x + (q.P[k].noAceptados || 0), 0);
    laminasTen(q.nombre, q.P, Object.fromEntries(["P1", "P2"].map((k) => { const v = q.P[k], sin = q.areas.filter((a) => !(((q.porArea[k] || {})[a] || CERO).abiertos));
      return [k, { t: `${k} abiertos`, v: vT(v), unidad: q.subAreas ? "Zona y área" : "Área", conPlazo: true, conSf: sf, cero: `Los ${nf(v.total)} ${k} levantados están cerrados.`, filas: filasTen(q, k, 5),
        pie: sin.length ? `Sin ${k} abiertos: ${sin.join(" · ")}.` : "" }]; })),
      (ks) => [!enCli(q.g) ? (q.declaraRevision ? "Ninguno tiene «Fecha Cierre Contratista»: no hay nada enviado que espere al cliente." : "El listado no declara cuáles ya se enviaron a revisión.") : "",
        dev(ks) ? `El cliente devolvió ${nf(dev(ks))} de los que tiene BSMT.` : "", deCli(ks) ? `De los que revisa el cliente, ${nf(deCli(ks))} ya tienen la fecha cumplida.` : ""].filter(Boolean).join(" "), q.cap, q.nombre);
  } else if (de) {
    s = p.addSlide(); B.lienzo(s, false);
    const yT = B.cabeza(s, `${q.nombre} · Carpetas por cerrar: quién las tiene`, `${nf(q.falta)} carpetas por cerrar: ${nf(de.cliente)} en revisión y ${nf(q.falta - de.cliente)} en poder de BSMT`, "P1 y P2 no tienen nada abierto. Las carpetas se separan según el «Responsable Revisión» del libro, que no declara plazos.");
    B.tenencia(s, [{ t: "P1 y P2 abiertos", v: vT(CERO), cero: `Los ${nf(P1.total)} P1 y los ${nf(P2.total)} P2 levantados están cerrados.` },
      { t: "Carpetas (CRP)", titulo: "POR CERRAR", v: { abiertos: q.falta, cli: de.cliente }, unidad: "Área",
        filas: q.areas.map((a) => ({ n: a, nivel: 0, abiertos: nCarp(q.carpArea(a)) - term(q.carpArea(a)), cli: (q.carp.deArea[a] || {}).cliente || 0 })).filter((f) => f.abiertos).sort((a, b) => b.abiertos - a.abiertos),
        pie: ((x) => x.length ? `Con todas sus carpetas al 100%: ${x.join(" · ")}.` : "")(q.areas.filter((a) => nCarp(q.carpArea(a)) === term(q.carpArea(a)))) }], yT);
    B.footer(s, false, q.cap, q.nombre);
  }

  // ---------------- avance por área ----------------
  s = p.addSlide(); B.lienzo(s, false);
  const cie = ["P1", "P2"].flatMap((k) => q.areas.map((a) => [a, k, (q.porArea[k] || {})[a]]).filter(([, , v]) => v && v.total >= 10 && v.abiertos)).map(([a, k, v]) => [a, k, pctN(v.cerrados, v.total)]).sort((x, w) => x[2] - w[2])[0];
  const yA = B.cabeza(s, `${q.nombre} · Avance por ${q.area}`,
    cie ? `${LA} ${cie[0]} tiene el cierre más bajo: ${pc(cie[2])} de ${cie[1]}` : q.falta ? `Lo que falta son carpetas: ${nf(q.falta)} por cerrar` : `Todas las ${q.area}s están completas`,
    `Caminatas, carpetas y cierre de P1 y P2 de cada ${q.area}. Bajo cada porcentaje va su fracción.`);
  // Sin desglose por área pero con cero abiertos en el proyecto, el área también
  // está cerrada: no es un dato supuesto, es lo que implica el total.
  const celA = (k, a) => { const v = (q.porArea[k] || {})[a];
    return v && v.total ? celdasP(v)[0] : !q.P[k].abiertos || (v && !v.abiertos) ? { txt: "100%", sub: "sin abiertos", bold: true, color: C.goodD } : { txt: "—", color: C.ink2 }; };
  const filasA = q.areas.map((a) => {
    const c = q.camArea(a), e = q.carpArea(a), n = nCarp(e), t = term(e);
    const ent = n - (e["Sin entregar"] || 0) - (e["En preparación"] || 0), o = q.abiertosArea ? (q.abiertosArea[a] || {}) : null;
    return [{ txt: a, sub: q.nomArea(a) || undefined, bold: true, size: av ? 12 : 14 }, nf(q.subsArea(a)),
      { txt: c.n ? pct(c.r, c.n) : "—", sub: `${nf(c.r)}/${nf(c.n)}`, color: c.n && c.r >= c.n ? C.goodD : C.ink },
      { txt: `${nf(t)}/${nf(n)}`, sub: pct(t, n), bold: true, color: t >= n ? C.goodD : C.ink },
      { txt: nf(n - t), bold: true, color: n - t ? C.copperT : C.ink2 },
      av ? { txt: pc(q.pec(a)), sub: e["Bajo 80%"] ? `${nf(e["Bajo 80%"])} bajo 80%` : "", subColor: C.crit } : { txt: `${nf(ent)}/${nf(n)}`, sub: pct(ent, n) },
      celA("P1", a), celA("P2", a), ...(o ? [{ txt: nf((o.P3 || 0) + (o.P4 || 0)), color: C.ink2 }] : [])];
  });
  const tA = ["Total proyecto", nf(q.subs), { txt: pct(q.cam.r, q.cam.n), sub: `${nf(q.cam.r)}/${nf(q.cam.n)}` },
    { txt: `${nf(q.carp.term)}/${nf(q.carp.total)}`, sub: pct(q.carp.term, q.carp.total) }, { txt: nf(q.falta), color: C.copperT },
    av ? pc(q.carp.promedio) : { txt: `${nf(entT)}/${nf(q.carp.total)}`, sub: pct(entT, q.carp.total) }, celdasP(P1)[0], celdasP(P2)[0],
    ...(q.abiertosArea ? [{ txt: nf((q.P.P3 || CERO).abiertos + (q.P.P4 || CERO).abiertos), color: C.ink2 }] : [])];
  tA.total = true; filasA.push(tA);
  const yf = B.tabla(s, [{ t: q.area.toUpperCase(), w: 2.6, al: "left" }, { t: "SUBSISTEMAS", w: 1.0 }, { t: "REALIZADA", w: 1.0 }, { t: "TERMINADAS", w: 1.1 },
    { t: "FALTAN", w: 0.8 }, { t: av ? "AVANCE PEC" : "ENTREGADAS", w: 1.1 }, { t: "CIERRE DE P1", w: 1.1 }, { t: "CIERRE DE P2", w: 1.1 }, ...(q.abiertosArea ? [{ t: "P3+P4 ABIERTOS", w: 1.05 }] : [])],
    filasA, yA, { rh: 0.8, pt: av ? 12 : 14, ptSub: av ? 9.5 : 11, y1: 6.85,
      grupos: [{ n: 1 }, { n: 2, t: "CAMINATAS", color: C.goodD }, { n: 3, t: "CARPETAS · CRP", color: C.copperT }, { n: q.abiertosArea ? 3 : 2, t: "DETALLES · DT", color: C.blue }] });
  // Con pocas áreas sobra lámina: se usa para decir qué pesa en cada una.
  if (6.85 - yf > 1.3) {
    const abA = (a, k) => ((q.porArea[k] || {})[a] || CERO);
    const pes = q.areas.map((a) => [a, suma(abA(a, "P1"), abA(a, "P2"))]).filter(([, v]) => v.abiertos).sort((a, b) => b[1].abiertos - a[1].abiertos);
    if (pes.length) B.lecturas(s, `Qué pesa en cada ${q.area}`, pes.slice(0, 3).map(([a, v]) => {
      const e = q.carpArea(a), pz = pctN(q.subsArea(a), q.subs), pa1 = pctN(abA(a, "P1").abiertos, P1.abiertos), pa2 = pctN(abA(a, "P2").abiertos, P2.abiertos);
      return [`${a}: ${nf(v.abiertos)} P1+P2 abiertos en ${plural(q.subsArea(a), "subsistema", "subsistemas")}.`,
        `Con ${pc(pz)} de los subsistemas tiene ` + lista([P1.abiertos ? `${pc(pa1)} de los P1 abiertos` : "", P2.abiertos ? `${pc(pa2)} de los P2` : ""].filter(Boolean)) +
        `. ${v.atrasados ? `Hay ${nf(v.atrasados)} atrasados` : "Nada atrasado"} y faltan ${nf(nCarp(e) - term(e))} carpetas por cerrar.`];
    }), yf + 0.2, 6.85);
  }
  B.footer(s, false, q.cap, q.nombre);

  // ---------------- carpetas y caminatas ----------------
  s = p.addSlide(); B.lienzo(s, false);
  const yC = B.cabeza(s, `${q.nombre} · Frentes 1 y 2 · Carpetas y caminatas`,
    q.falta ? `Faltan ${nf(q.falta)} de ${nf(q.carp.total)} carpetas por cerrar` : "Todas las carpetas están terminadas",
    av ? `Talabre mide la carpeta por su avance (PEC): terminada es la que está al 100%. El promedio es ${pc(q.carp.promedio)}, pero solo ${pct(q.carp.term, q.carp.total)} está terminada.`
       : `Terminada es la carpeta aprobada por el cliente. ${nf(entT)} de ${nf(q.carp.total)} ya fueron entregadas (${pct(entT, q.carp.total)}).`);
  const areasC = q.areas.slice().sort((a, b) => { const f = (k) => nCarp(q.carpArea(k)) - term(q.carpArea(k)); return f(b) - f(a); });
  const vivos = q.estados.filter(([e]) => q.carpTot[e] > 0);
  s.addChart(p.ChartType.bar, vivos.map(([e]) => ({ name: e, labels: areasC.map((a) => `${a}  (${nf(nCarp(q.carpArea(a)))})`), values: areasC.map((a) => z(q.carpArea(a)[e] || 0)) })), {
    ...BARRAS, barGrouping: "percentStacked", x: X0, y: yC, w: 8.0, h: 6.88 - yC, chartColors: vivos.map(([, , c]) => c),
    title: `Carpetas por ${q.area} y ${av ? "tramo de avance" : "estado"} · cada barra es el 100% de su ${q.area}`,
    catAxisLabelFontSize: av ? 10.5 : 13, barGapWidthPct: q.areas.length > 5 ? 35 : 60 });
  const xp = 8.7, wp = 12.83 - xp, hp = 6.88 - yC;
  B.caja(s, xp, yC, wp, hp, C.white, { linea: "E1E7EE" });
  B.T(s, av ? "AVANCE DE LAS CARPETAS" : "ESTADO Y DE QUIÉN DEPENDE", { x: xp + 0.25, y: yC + 0.16, w: wp - 0.5, h: 0.24, fontSize: 11, bold: true, color: C.copperT, charSpacing: 1 });
  const QUIEN = { cliente: "en manos del cliente", besalco: "en manos de Besalco" };
  const re = Math.min(0.54, (hp - 1.07 - 0.36 * q.cams.length - (q.carp.revCliente ? 0.46 : 0)) / Math.max(vivos.length, 1));
  let ye = yC + 0.5;
  vivos.forEach(([e, m, c]) => {
    const h = re - 0.07;
    B.caja(s, xp + 0.25, ye, wp - 0.5, h, C.paper, { radio: 0 }); B.caja(s, xp + 0.25, ye, 0.06, h, c, { radio: 0 });
    B.T(s, [{ text: e, options: { bold: true, color: C.ink, fontSize: 12 } }, ...(QUIEN[m] ? [{ text: `  ${QUIEN[m]}`, options: { color: C.ink2, fontSize: 9 } }] : [])], { x: xp + 0.4, y: ye, w: 2.35, h, valign: "middle" });
    B.T(s, pct(q.carpTot[e], q.carp.total), { x: xp + 2.72, y: ye, w: 0.56, h, fontSize: 10.5, color: C.ink2, align: "right", valign: "middle" });
    B.T(s, nf(q.carpTot[e]), { x: xp + 3.26, y: ye, w: 0.54, h, fontFace: K.FH, fontSize: 17, bold: true, color: c, align: "right", valign: "middle" });
    ye += re;
  });
  if (q.carp.revCliente) {
    B.T(s, q.carp.de ? `De las ${nf(q.falta)} por cerrar, ${nf(q.carp.de.besalco)} dependen de Besalco y ${nf(q.carp.de.cliente)} están en revisión del cliente.` : `El proyecto declara ${nf(q.carp.revCliente)} carpetas en revisión del cliente.`, { x: xp + 0.25, y: ye + 0.02, w: wp - 0.5, h: 0.4, fontSize: 10.5, italic: true, color: C.ink2, valign: "top" });
    ye += 0.42;
  }
  B.raya(s, xp + 0.25, ye + 0.05, wp - 0.5, C.linea, 1);
  B.T(s, "CAMINATAS", { x: xp + 0.25, y: ye + 0.13, w: wp - 0.5, h: 0.22, fontSize: 11, bold: true, color: C.copperT, charSpacing: 1 });
  ye += 0.4;
  q.cams.forEach((c) => {
    const f = c.n - c.r, w = wp - 0.5;
    B.T(s, c.t, { x: xp + 0.25, y: ye, w: 2.0, h: 0.22, fontSize: 11, color: C.ink, valign: "middle" });
    B.T(s, `${nf(c.r)}/${nf(c.n)}${f ? ` · ${f === 1 ? "falta" : "faltan"} ${nf(f)}` : ""}`, { x: xp + 2.2, y: ye, w: wp - 2.45, h: 0.22, fontSize: 11, bold: true, color: f ? C.copperT : C.goodD, align: "right", valign: "middle" });
    B.caja(s, xp + 0.25, ye + 0.24, w, 0.06, C.track, { radio: 0 });
    if (c.r) B.caja(s, xp + 0.25, ye + 0.24, w * c.r / c.n, 0.06, f ? C.blue : C.goodD, { radio: 0 });
    ye += 0.36;
  });
  B.footer(s, false, q.cap, q.nombre);

  // ---------------- detalles P1 y P2 ----------------
  s = p.addSlide(); B.lienzo(s, false);
  const nom = { DESALADORA: "Punch", TALABRE: "DT", ARQUEROS: "Detalles" }[q.id];
  const yD = B.cabeza(s, `${q.nombre} · Frente 3 · ${nom} P1 y P2`,
    !q.g.abiertos ? "P1 y P2 cerrados al 100%" : !P1.abiertos ? `P1 cerrado al 100%; quedan ${nf(P2.abiertos)} P2 abiertos`
      : `${nf(P1.abiertos)} P1 y ${nf(P2.abiertos)} P2 abiertos` + (enCli(q.g) ? `; ${nf(enCli(q.g))} los revisa el cliente` : q.g.atrasados ? `, ${nf(q.g.atrasados)} atrasados` : ""),
    (q.g.abiertos ? `Atrasado es el abierto con su fecha comprometida ya cumplida al ${q.hoy}.` : "Lo que queda abierto es P3 y P4, que no se aborda mientras el cliente no formalice su ejecución.") +
    (enCli(q.g) ? ` En revisión del cliente van los ya hechos: son ${lista(["P1", "P2"].filter((k) => enCli(q.P[k])).map((k) => `${nf(enCli(q.P[k]))} ${k}`))}${q.g.vencidosEnCliente ? `, ${nf(q.g.vencidosEnCliente)} de ellos con la fecha cumplida` : ""}.` : "") +
    (q.g0("sinFecha") ? ` ${nf(q.g0("sinFecha"))} no tienen fecha comprometida.` : ""));
  const hD = 6.88 - yD, wG = 4.0;
  const barra = (tit, o, x, w, tope) => {
    const f = Object.entries(o).filter(([, v]) => v.abiertos > 0).sort((a, b) => b[1].abiertos - a[1].abiertos), mx = tope || Math.max(...f.map(([, v]) => v.abiertos));
    const lbl = f.map(([d, v]) => `${dcorta(d)}  ${nf(v.abiertos)}`), min = minimoVisible(mx, w - 1.75);
    if (enCli(q.g)) {
      // «En revisión» lleva el mismo azul que en las carpetas: manos del cliente.
      s.addChart(p.ChartType.bar, [["En BSMT, atrasados", atrEj], ["En BSMT, sin atraso", (v) => porEj(v) - atrEj(v)], ["En revisión del cliente", enCli]].map(([n, g]) => ({ name: n, labels: lbl, values: f.map(([, v]) => z(g(v))) })),
        { ...BARRAS, x, y: yD, w, h: hD, chartColors: [C.crit, C.warnD, C.blue], title: tit, titleFontSize: 12.5, catAxisLabelFontSize: 10.5, legendFontSize: 9.5, barGapWidthPct: 45, valAxisMaxVal: mx, valAxisMinVal: 0, dataLabelFormatCode: soloSi(min) });
      return;
    }
    s.addChart(p.ChartType.bar, [{ name: "Atrasados", labels: lbl, values: f.map(([, v]) => z(v.atrasados)) }, { name: q.g0("sinFecha") ? "En plazo o sin fecha" : "En plazo", labels: lbl, values: f.map(([, v]) => z(v.abiertos - v.atrasados)) }],
      { ...BARRAS, x, y: yD, w, h: hD, chartColors: [C.crit, C.blue], title: tit, titleFontSize: 12.5, catAxisLabelFontSize: 10.5, barGapWidthPct: 45, valAxisMaxVal: mx, valAxisMinVal: 0, dataLabelFormatCode: soloSi(min) });
  };
  if (P1.abiertos && P2.abiertos) {
    // Misma escala en los dos: si cada uno usara la suya, 101 P2 se verían igual
    // de largos que 114 P1.
    const mx = Math.max(...["P1", "P2"].flatMap((k) => Object.values(q.disc[k]).map((v) => v.abiertos)));
    barra("P1 abiertos por disciplina", q.disc.P1, X0, wG, mx); barra("P2 abiertos por disciplina", q.disc.P2, X0 + wG + 0.15, wG, mx);
  } else if (q.g.abiertos) {
    const k = P1.abiertos ? "P1" : "P2";
    barra(`${k} abiertos por disciplina`, q.disc[k], X0, wG); barra(`${k} abiertos por ${q.area}`, q.porArea[k], X0 + wG + 0.15, wG);
  } else if (q.abiertosArea) {
    const ks = ["P3", "P4"], f = Object.entries(q.abiertosArea).map(([a, v]) => [a, v, ks.reduce((x, k) => x + (v[k] || 0), 0)]).filter((r) => r[2]).sort((a, b) => b[2] - a[2]);
    if (f.length) s.addChart(p.ChartType.bar, ks.map((k) => ({ name: `${k} · fuera de gestión`, labels: f.map(([a, , n]) => `${a}  ${nf(n)}`), values: f.map(([, v]) => z(v[k] || 0)) })),
      { ...BARRAS, x: X0, y: yD, w: 8.15, h: hD, chartColors: [C.neutral, C.copperD], title: "P3 y P4 abiertos por área, según el libro del corte", catAxisLabelFontSize: 11, barGapWidthPct: 40, dataLabelFormatCode: soloSi(minimoVisible(f[0][2], 5.6)) });
  }
  const antg = (k) => { const a = (q.ant || {})[k]; return a && a.max ? `${k}: mediana de ${plural(a.mediana, "día", "días")}; el más antiguo, ${nf(a.max)}.` : ""; };
  const aT = q.antTodas, atrO = ["P3", "P4"].reduce((x, k) => x + (q.P[k] || CERO).atrasados, 0);
  B.prioridades(s, 8.83, yD, 4.0, hD, Object.entries(q.P).map(([k, v]) => ({ k, v, gestion: k === "P1" || k === "P2" })), [["Antigüedad del atraso",
    q.g.atrasados ? [antg("P1"), antg("P2")].filter(Boolean).join(" ")
      : aT && aT.max && atrO ? `P1 y P2 sin atraso. ${atrO === 1 ? "El único atrasado es" : `Los ${nf(atrO)} atrasados son`} de P3 y P4: mediana de ${nf(aT.mediana)} días; el más antiguo, ${nf(aT.max)}.`
        : "Ningún P1 ni P2 atrasado al corte."],
    q.prev ? [`Movimiento de la semana (${desde(q)})`, ["P1", "P2"].map((k) => { const w = mov(q, k);
      return w.lev || w.cer || w.ab ? `${k}: ${nf(Math.max(w.lev, 0))} levantados y ${nf(Math.max(w.cer, 0))} cerrados.` : `${k}: sin movimiento.`; }).join(" ")] : null]);
  B.footer(s, false, q.cap, q.nombre);

  // ---------------- foco ----------------
  s = p.addSlide(); B.lienzo(s, true);
  const yF = B.cabeza(s, `${q.nombre} · Foco de gestión`, "Dónde poner el esfuerzo esta semana", null, true);
  const donde = (f) => {   // si la lista se recorta, dice cuánto queda fuera: tiene que sumar la cifra de la fila
    const o = q.areas.map((a) => [a, f(a)]).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1]), r = o.slice(5).reduce((x, [, v]) => x + v, 0);
    return o.slice(0, 5).map(([a, v]) => `${a}: ${nf(v)}`).concat(r ? [`otras: ${nf(r)}`] : []).join(" · ");
  };
  const pa = (k, c) => donde((a) => { const v = (q.porArea[k] || {})[a] || CERO; return c === "plazo" ? enPlazo(v) : v[c]; });
  const topF = (o, g) => Object.entries(o).map(([d, v]) => [d, g(v)]).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([d, v]) => `${dcorta(d)}: ${nf(v)}`).join(" · ");
  const topE = (o) => Object.entries(o).map(([d, v]) => [d, enPlazo(v)]).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([d, v]) => `${dcorta(d)}: ${nf(v)}`).join(" · ");
  const ca = (...es) => donde((a) => es.reduce((x, e) => x + (q.carpArea(a)[e] || 0), 0));
  const e = q.carpTot, it = [];
  ["P1", "P2"].forEach((k, i) => {
    const v = q.P[k], a = (q.ant || {})[k], plazo = enPlazo(v);
    // Los grupos de esta lámina no se pisan: lo atrasado que ya revisa el cliente
    // va en su propia fila y no se pide ejecutarlo otra vez.
    if (enCli(v)) it.push({ n: atrEj(v), orden: 1 + i, color: k === "P1" ? C.critL : C.warnL, t: `${k} atrasados en poder de BSMT`,
      d: `Su fecha ya venció.` + (v.vencidosEnCliente ? ` Otros ${nf(v.vencidosEnCliente)} atrasados ya están en revisión del cliente.` : ""),
      donde: `${donde((a) => atrEj((q.porArea[k] || {})[a] || CERO))}\n${topF(q.disc[k], atrEj)}` });
    else it.push({ n: v.atrasados, orden: 1 + i, color: k === "P1" ? C.critL : C.warnL, t: `${k} atrasados por recuperar`,
      d: `${pct(v.atrasados, v.abiertos)} de los ${nf(v.abiertos)} abiertos` + (a && a.max ? `; la mitad lleva ${nf(a.mediana)} días o más.` : ".") +
        (v.porVencer ? ` Otros ${nf(v.porVencer)} vencen en 7 días.` : "") +
        (v.vencidosEnCliente ? ` ${nf(v.vencidosEnCliente)} ya ${v.vencidosEnCliente === 1 ? "está hecho y espera" : "están hechos y esperan"} al cliente.` : ""),
      donde: `${pa(k, "atrasados")}\n${top(q.disc[k], "atrasados")}` });
    // Sin fecha comprometida un detalle no se atrasa nunca: no está «en plazo»,
    // está sin compromiso, y la acción es ejecutarlo y ponerle fecha.
    const sinF = (v.sinFecha || 0) > v.abiertos / 2, eC = enCli(v);
    // Lo que vence antes del próximo corte se atiende ahora, no al final de la lista.
    it.push({ n: plazo, orden: sinF ? 1.2 + i : v.porVencer ? 2.2 + i / 10 : 6 + i, color: sinF ? (i ? C.warnL : C.critL) : C.blueL, t: sinF ? `${k} por ejecutar y comprometer con fecha` : `${k} en plazo por cerrar antes de que venzan`,
      d: sinF ? (v.sinFecha === v.abiertos ? "Ninguno tiene fecha comprometida." : `${nf(v.sinFecha)} de los ${nf(v.abiertos)} abiertos no tienen fecha.`) + (eC ? ` Otros ${nf(eC)} ya están en revisión.` : "")
        : (v.porVencer ? `${nf(v.porVencer)} vencen en 7 días. ` : "") + (q.movItem && q.movItem[k].deAtrasados.refechados > q.movItem[k].deAtrasados.cerrados
          ? `A ${nf(q.movItem[k].deAtrasados.refechados)} ya atrasados se les movió la fecha.` : `De los ${nf(v.abiertos)} abiertos, ${v.atrasados ? `${nf(v.atrasados)} ya vencieron` : "ninguno venció"}` +  (eC ? ` y otros ${nf(eC)} están en revisión del cliente.` : ".")), donde: `${pa(k, "plazo")}\n${topE(q.disc[k])}` });
  });
  // Lo hecho que espera la revisión del cliente sigue abierto: se cierra pidiéndola.
  it.push({ n: q.g0("esperandoCliente"), orden: 2.4, color: C.blueL, t: "detalles en revisión del cliente: pedir respuesta",
    d: `${lista(["P1", "P2"].filter((k) => q.P[k].esperandoCliente).map((k) => `${nf(q.P[k].esperandoCliente)} ${k}`))} ya hechos.` + (q.carpTot["En revisión"] ? ` También hay ${nf(q.carpTot["En revisión"])} carpetas en revisión.` : ""),
    donde: donde((a) => ["P1", "P2"].reduce((x, k) => x + (((q.porArea[k] || {})[a] || CERO).esperandoCliente || 0), 0)) });
  it.push({ n: q.camFalta, orden: 2.5, color: C.copperL, t: q.camFalta === 1 ? "subsistema por caminar" : "subsistemas por caminar",
    d: "Sin caminata no se levanta el punch final ni se habilita la entrega de la carpeta.", donde: donde((a) => { const c = q.camArea(a); return c.n - c.r; }) });
  if (av && q.carp.de) {
    // El libro dice quién tiene cada carpeta: lo que revisa el cliente no se pide
    // terminar otra vez, se le pide respuesta.
    const de = q.carp.de, por = (k) => donde((a) => (q.carp.deArea[a] || {})[k] || 0);
    const tramo = e["95% a 99,9%"] === q.falta ? "Todas están a menos de 5 puntos del 100%." : `Las ${nf(q.falta)} por cerrar: ${faltanTxt(q)}.`;
    it.push({ n: de.besalco, orden: 3, color: C.goodL, t: "carpetas por terminar que dependen de Besalco", d: tramo, donde: por("besalco") });
    it.push({ n: de.cliente, orden: 4, color: C.blueL, t: "carpetas en revisión del cliente: pedir respuesta", d: "Besalco ya las entregó a revisión; se cierran con la respuesta del cliente.", donde: por("cliente") });
    it.push({ n: de.sinResponsable, orden: 5, color: C.warnL, t: "carpetas por cerrar sin responsable declarado", d: "El libro no indica quién las tiene: hay que asignarlas.", donde: por("sinResponsable") });
  } else if (av) {
    it.push({ n: e["95% a 99,9%"], orden: 3, color: C.goodL, t: "carpetas a menos de 5 puntos del 100%", d: "Es el cierre más rápido disponible: falta solo el último tramo de avance.", donde: ca("95% a 99,9%") });
    it.push({ n: e["80% a 95%"], orden: 4, color: C.warnL, t: "carpetas entre 80% y 95% de avance", d: "El siguiente grupo por llevar al 100%, después de las que están más cerca.", donde: ca("80% a 95%") });
    it.push({ n: e["Bajo 80%"], orden: 5, color: C.critL, t: "carpetas bajo 80% de avance", d: "Las más lejanas del cierre: conviene revisar una a una qué las frena.", donde: ca("Bajo 80%") });
  } else {
    const dev = (e["Rechazada"] || 0) + (e["Observada"] || 0), sin = (e["Sin entregar"] || 0) + (e["En preparación"] || 0);
    it.push({ n: dev, orden: 3, color: C.warnL, t: "carpetas devueltas por corregir y reingresar",
      d: lista([e["Rechazada"] ? plural(e["Rechazada"], "rechazada", "rechazadas") : "", e["Observada"] ? plural(e["Observada"], "observada", "observadas") : ""].filter(Boolean)) + " por el cliente. Sin reingreso no se aprueban.", donde: ca("Rechazada", "Observada") });
    it.push({ n: sin, orden: 4, color: C.copperL, t: "carpetas que todavía no se entregan",
      d: (e["En preparación"] ? `${nf(e["En preparación"])} en preparación y ${nf(e["Sin entregar"])} sin iniciar. ` : "") + `${nf(entT)} de ${nf(q.carp.total)} ya llegaron al cliente.`, donde: ca("Sin entregar", "En preparación") });
    it.push({ n: e["En revisión"], orden: 5, color: C.blueL, t: "carpetas en revisión: pedir respuesta al cliente", d: `${nf(q.carp.term)} de ${nf(q.carp.total)} están aprobadas.`, donde: ca("En revisión") });
  }
  const fuera = ["P3", "P4"].filter((k) => q.P[k] && q.P[k].abiertos).map((k) => `${nf(q.P[k].abiertos)} ${k}`), P0 = q.P.P0;
  B.foco(s, it, yF, [fuera.length ? `Fuera de gestión mientras el cliente no formalice su ejecución: ${lista(fuera)} abiertos.` : "",
    P0 && P0.abiertos ? `Aparte del % de cierre: ${nf(P0.abiertos)} P0 abiertos, ${nf(P0.atrasados)} atrasados.` : ""].filter(Boolean).join(" "));
  B.footer(s, true, q.cap, q.nombre);
});
console.log(`Láminas: ${B.laminas()} (${PROY.map((q) => q.nombre).join(" · ")}).`);

// =====================================================================
// Se escribe la PPT y se embebe en index.html para que el panel la ofrezca
// con el botón «Descargar Informe» sin depender de archivos sueltos.
// =====================================================================
const MARCA_INI = "<!-- === PPT:INICIO ===";
const MARCA_FIN = "<!-- === PPT:FIN === -->";

// Reemplaza un bloque marcado dentro de index.html. Devuelve el texto nuevo, o
// el original si las marcas no están (nunca deja el archivo a medias).
function reemplazar(txt, ini, fin, contenido) {
  const i = txt.indexOf(ini), f = txt.indexOf(fin);
  if (i === -1 || f === -1 || f < i) {
    console.log(`Aviso: no se encontraron las marcas ${ini.slice(9)} en index.html.`);
    return txt;
  }
  return txt.slice(0, i) + contenido + txt.slice(f);
}

// Los dos logos viajan embebidos en el panel: la versión blanca para el fondo
// oscuro y la de color para el modo claro.
function bloqueLogos() {
  const uri = (f) => {
    const r = path.join(AQUI, f);
    return fs.existsSync(r) ? "data:image/png;base64," + fs.readFileSync(r).toString("base64") : null;
  };
  const L = { blanco: uri("besalco_logo_blanco.png"), color: uri("besalco_logo.png") };
  if (!L.blanco && !L.color) console.log("Aviso: no se encontró ningún logo para embeber.");
  return "<!-- === LOGO:INICIO === (logos embebidos por gen_ppt.js — no editar a mano) -->\n" +
    "<script>\nconst LOGOS = " + JSON.stringify(L) + ";\n<\/script>\n";
}

function embeber(archivo) {
  const html = path.join(AQUI, "index.html");
  if (!fs.existsSync(html)) {
    console.log("Aviso: no se encontró index.html; la PPT quedó solo como archivo.");
    return;
  }
  let txt = fs.readFileSync(html, "utf8");
  txt = reemplazar(txt, "<!-- === LOGO:INICIO ===", "<!-- === LOGO:FIN === -->", bloqueLogos());
  const bin = fs.readFileSync(archivo);
  // El nombre del archivo descargado lleva el corte más reciente de los tres
  // proyectos, en DDMMAA, para no pisar informes de semanas distintas en la
  // carpeta de descargas de quien lo abra.
  const cortes = [D.meta.corte_texto];
  for (const r of ["datos_desaladora.json", "datos_talabre.json"]) {
    const f2 = path.join(AQUI, r);
    if (!fs.existsSync(f2)) continue;
    const j = JSON.parse(fs.readFileSync(f2, "utf8"));
    // «hoy» es la fecha de referencia real del corte; corteTexto puede ser una
    // fecha de agenda futura en algún proyecto, así que se prefiere hoy.
    if (j.meta) cortes.push(j.meta.hoy || j.meta.corteTexto);
  }
  const aIso = (t) => { const [d, m, a] = String(t).split("-"); return `${a}${m}${d}`; };
  const corteMax = cortes.filter(Boolean).sort((a, b) => aIso(a).localeCompare(aIso(b))).pop();
  const [dd, mm, aaaa] = String(corteMax || "").split("-");
  const meta = {
    nombre: `Panel_CRP_${dd && mm && aaaa ? dd + mm + aaaa.slice(2) : "actual"}.pptx`,
    corte: corteMax,
    laminas: B.laminas(),
    peso: `${(bin.length / 1024 / 1024).toFixed(1)} MB`,
    b64: bin.toString("base64"),
  };
  const bloque = MARCA_INI + " (la PPT del corte, embebida por gen_ppt.js — no editar a mano) -->\n" +
    "<script>\nconst PPTX = " + JSON.stringify(meta) + ";\n<\/script>\n";
  fs.writeFileSync(html, reemplazar(txt, MARCA_INI, MARCA_FIN, bloque), "utf8");
  console.log(`Informe y logos embebidos en index.html (${meta.nombre} · ${meta.laminas} láminas · ${meta.peso}).`);
}

const salida = path.join(AQUI, "Panel_Control_TOP_P1.pptx");
p.writeFile({ fileName: salida })
  .then((f) => { console.log("PPT generada:", f); embeber(salida); })
  .catch((e) => { console.error(e); process.exit(1); });
