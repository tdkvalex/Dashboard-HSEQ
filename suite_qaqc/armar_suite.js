/*
 * Arma Suite_QAQC.html: un solo archivo con la portada ejecutiva y los módulos
 * dentro. Lee los módulos de modulos/, extrae el KPI de cada proyecto y rellena
 * plantilla_suite.html.
 *
 * Uso:  node armar_suite.js
 *
 * Por qué en Node y no con expresiones regulares: el dashboard de Protocolos
 * guarda sus datos en un literal JavaScript (claves sin comillas, comentarios,
 * comas finales). Se extrae el bloque por conteo de llaves y se evalúa, que es
 * la única forma robusta de leerlo sin reescribir el dashboard.
 */
const fs = require("fs");
const path = require("path");

const AQUI = __dirname;
const MODULOS = path.join(AQUI, "modulos");

// Los tres módulos cubren los MISMOS tres proyectos con distinto nombre.
// Esta tabla es la que permite cruzarlos en la portada ejecutiva.
// Código, nombre y cliente salen del módulo de Protocolos, que es la referencia
// de identidad: los tres módulos y la portada nombran al mismo proyecto igual.
const PROYECTOS = [
  { id: "DESALADORA", codigo: "P2416", nombre: "Desaladora", cliente: "ANTOFAGASTA MINERALS",
    protocolos: "P2416", qaqc: "DES" },
  { id: "TALABRE", codigo: "P2407", nombre: "Talabre", cliente: "CODELCO",
    protocolos: "P2407", qaqc: "TAL" },
  { id: "ARQUEROS", codigo: "P2342", nombre: "Arqueros", cliente: "MASA",
    protocolos: "P2342", qaqc: "MASA" },
];
const etiq = (p) => `${p.codigo} · ${p.nombre}`;

// ---------------------------------------------------------------- utilidades
const pct1 = (a, b) => (b ? Math.round((1000 * a) / b) / 10 : 0);

/** Extrae un literal `const NOMBRE = {...}` contando llaves (tolera strings). */
function literal(txt, nombre) {
  const ini = txt.indexOf(`const ${nombre} =`);
  if (ini === -1) return null;
  let i = txt.indexOf("{", ini), n = 0, com = null;
  for (let j = i; j < txt.length; j++) {
    const c = txt[j], prev = txt[j - 1];
    if (com) { if (c === com && prev !== "\\") com = null; continue; }
    if (c === "'" || c === '"' || c === "`") { com = c; continue; }
    if (c === "{") n++;
    else if (c === "}") { n--; if (n === 0) return txt.slice(i, j + 1); }
  }
  return null;
}

// ------------------------------------------------------- módulo · Protocolos
function leerProtocolos() {
  const f = path.join(MODULOS, "protocolos.html");
  if (!fs.existsSync(f)) return null;
  const lit = literal(fs.readFileSync(f, "utf8"), "PROJECTS");
  if (!lit) { console.log("Aviso: no se encontró PROJECTS en protocolos.html"); return null; }

  let P;
  try { P = eval("(" + lit + ")"); }
  catch (e) { console.log("Aviso: no se pudo leer PROJECTS —", e.message); return null; }

  // Suma recursiva, replicando el sumCh() del propio dashboard: en un nodo con
  // hijos NO se suman sus propios estados (solo los de los hijos), y el rv del
  // padre sí se acumula.
  const acum = (filas, t) => {
    for (const r of filas || []) {
      if (r.children) { acum(r.children, t); t.rv += r.rv || 0; }
      else for (const k of ["S", "C", "P", "AP", "AE", "rv"]) t[k] += r[k] || 0;
    }
    return t;
  };

  const out = {};
  for (const [id, p] of Object.entries(P)) {
    if (p.status && p.status !== "active") continue;
    const t = acum(p.rows, { S: 0, C: 0, P: 0, AP: 0, AE: 0, rv: 0 });
    // Mismas definiciones que muestra el dashboard, para que las cifras de la
    // suite y las del módulo digan lo mismo:
    //   Universo   = S + C + P + AP + AE + rv
    //   En falta   = AP + P                (AP ya viene NETO de rv)
    //   Avance     = C + AE
    //   Remanente  = S                     (queda fuera del KPI)
    //   KPI        = (AP + P) / (AP + P + AE + C) = % pendiente, menos es mejor
    //
    // El rv (protocolos en revisión del cliente) SUMA al universo aunque no
    // esté en el AP: el AP se guarda neto de rv, así que si no se devuelve al
    // universo, este queda corto — era la diferencia de 148 contra el módulo.
    const universo = t.S + t.C + t.P + t.AP + t.AE + t.rv;
    const enFalta = t.AP + t.P;
    const den = t.AP + t.P + t.AE + t.C;
    out[id] = {
      nombre: p.name, cliente: p.client, actualizado: p.updated,
      estados: t,                 // S, C, P, AP, AE, rv — para poder auditarlo
      universo, enFalta, avance: t.C + t.AE, remanente: t.S,
      // Denominador del KPI = AP+P+AE+C, o sea el universo sin el remanente (S)
      // y SIN lo que está en revisión del cliente (rv): de esos dos no depende
      // la gestión. No es «universo − remanente» a secas; decirlo así deja la
      // resta sin cuadrar por el rv.
      base: den,
      kpi: pct1(enFalta, den),
    };
  }
  return out;
}

// ------------------------------------------------------ módulo · Cierre QAQC
// Las dos prioridades que se gestionan van por separado y sumadas. P3 y P4 no se
// abordan mientras el cliente no formalice su ejecución y P0 va aparte, así que
// el % de cierre de la portada es el de P1+P2.
/** Lo que está en poder de BSMT, por su plazo. Suma abiertos − en revisión. */
function plazos(q) {
  const atr = (q.atrasados ?? q.vencidos ?? 0) - (q.vencidosEnCliente || 0), sf = q.sinFechaPorEjecutar || 0;
  return { bsmtAtrasados: atr, bsmtSinFecha: sf, bsmtEnPlazo: (q.abiertos || 0) - (q.esperandoCliente || 0) - atr - sf };
}
const prio = (v) => { const q = v || {}; return { total: q.total || 0, cerrados: q.cerrados || 0,
  abiertos: q.abiertos || 0, atrasados: q.atrasados ?? q.vencidos ?? 0,
  // Ya hechos y en revisión del cliente: parte de los abiertos (solo Arqueros).
  enCliente: q.esperandoCliente || 0, ...plazos(q) }; };
function leerCierre() {
  const lee = (f) => {
    const r = path.join(AQUI, "..", "panel_control_TOP_P1", f);
    return fs.existsSync(r) ? JSON.parse(fs.readFileSync(r, "utf8")) : null;
  };
  const D = lee("estatus_datos.json"), X = lee("datos_desaladora.json"), Y = lee("datos_talabre.json");
  const out = {};
  if (D) {
    const p1 = D.dt.tipos.P1, c = D.cam.global, t = D.ctop.global;
    out.MASA = { corte: D.meta.corte_texto, subs: c.subs,
      cam: { realizada: c.c100, aplica: c.subs },
      // Arqueros tiene un TERCER estado —«en trámite»: trabajo hecho esperando al
      // cliente— que no es cerrado ni abierto. Se publica junto a los otros dos:
      // sin él, `cerrados + abiertos` no da el total y quien lea este JSON resta
      // y le sobran ítems. Es el mismo error que apareció en la lámina 12.
      p1: { total: p1.total, cerrados: p1.cerrados, abiertos: p1.abiertos,
            tramite: p1.tramite || 0, atrasados: p1.vencidos, enCliente: p1.esperandoCliente || 0, ...plazos(p1) },
      p2: prio(D.dt.tipos.P2),
      det: { total: D.dt.global.total, cerrados: D.dt.global.cerrados,
             abiertos: D.dt.global.abiertos, tramite: D.dt.global.tramite || 0,
             atrasados: D.dt.global.vencidos },
      // `completas` = carpetas TERMINADAS, la cifra comparable entre los tres.
      // En los proyectos con estado de aprobación es la carpeta APROBADA; en
      // Talabre, que lleva % de avance, es la que está al 100% de PEC.
      // *El usuario pidió (01-12-2026) que la suite la refleje siempre.*
      carpeta: { tipo: "estado", entregadas: t.entregadas, total: t.total,
                 completas: t.aprob } };
  }
  if (X) {
    let r = 0, a = 0;
    for (const v of Object.values(X.caminatasPorTipo)) {
      const d = v[v.vigente]; if (d) { r += d.realizada; a += d.aplica; }
    }
    const p1 = X.punch.porCategoria.P1;
    // El corte de Desaladora es el que declara el REPORTE GERENCIAL
    // (`corteTexto`), NO `meta.hoy`, que es la fecha contra la que se calculan
    // los atrasos. Al corte 24-08-2026 la portada anunciaba Desaladora al 24-08
    // cuando su reporte declara el 18-08. Es el mismo error que ya se había
    // corregido dentro del panel; aquí había quedado vivo.
    out.DES = { corte: X.meta.corteTexto, subs: X.subsistemas.total,
      cam: { realizada: r, aplica: a },
      p1: prio(p1), p2: prio(X.punch.porCategoria.P2),
      det: X.punch.global, movimiento: X.punch.movimiento || null,
      carpeta: { tipo: "estado", entregadas: X.carpetas.entregadas, total: X.carpetas.total,
                 completas: X.carpetas.aprobadas } };
  }
  if (Y) {
    const p1 = Y.dt.porPrioridad.P1;
    // Talabre sí declara su corte en `hoy` —su archivo de STATUS no trae una
    // fecha propia—, pero `talabre.py` lo copia a `corteTexto`, así que los
    // cuatro módulos se leen del mismo campo.
    out.TAL = { corte: Y.meta.corteTexto, subs: Y.subsistemas.total,
      cam: { realizada: Y.caminatas["2"].realizada, aplica: Y.caminatas["2"].total },
      p1: prio(p1), p2: prio(Y.dt.porPrioridad.P2),
      det: Y.dt.global,
      carpeta: { tipo: "avance", promedio: Y.carpetas.promedio, total: Y.carpetas.total,
                 sobre95: Y.carpetas.sobre95, completas: Y.carpetas.en100 } };
  }
  return Object.keys(out).length ? out : null;
}

// ------------------------------------------------- módulo · No Conformidades
function leerNC() {
  const r = path.join(AQUI, "..", "modulo_nc", "datos_nc.json");
  if (!fs.existsSync(r)) return null;
  const J = JSON.parse(fs.readFileSync(r, "utf8"));
  const out = {};
  for (const [id, p] of Object.entries(J.proyectos || {})) {
    out[id] = { nombre: p.nombre, cliente: p.cliente, obra: p.obra, ...p.resumen };
  }
  // Oficina Central genera NC pero no es obra: se guarda aparte para no
  // mezclarla con los tres proyectos en la matriz de la portada.
  return { proyectos: out, global: J.global.resumen, obra: J.obra.resumen,
           corte: J.meta.corteTexto, control: J.control };
}

// ---------------------------------------------------------------- semáforos
// Cada módulo tiene su propia escala; no se mezclan.
const semProtocolos = (kpi) =>            // % pendiente: menos es mejor
  kpi === 0 ? ["good", "Cumple"] : kpi <= 3 ? ["good", "Aceptable"]
  : kpi <= 15 ? ["warn", "Medianamente"] : kpi <= 50 ? ["crit", "Deficiente"]
  : ["crit", "No cumple"];

const semNC = (v) => {                    // % de hallazgos cerrados: más es mejor
  if (v.abiertas > 15 || v.pctCierre < 85) return ["crit", "Crítico"];
  if (v.abiertas > 3 || v.pctCierre < 95) return ["warn", "Atención"];
  return ["good", "Al día"];
};

// % de cierre, sobre el PEOR de P1 y P2: más es mejor. Es el mismo criterio del
// panel y de la PPT; mirar solo P1 dejaba «Al día» a un proyecto con P2 atrasado.
const semCierre = (v) => {
  const c = Math.min(...[v.p1, v.p2].map((q) => (q.total ? pct1(q.cerrados, q.total) : 100)));
  const atr = Math.max(v.p1.atrasados, v.p2.atrasados);
  if (c < 60 || atr > 300) return ["crit", "Crítico"];
  if (c < 90 || atr > 50) return ["warn", "Atención"];
  return ["good", "Al día"];
};

// ---------------------------------------------------------------------- main
const prot = leerProtocolos();
const cierre = leerCierre();
const nc = leerNC();

const filas = PROYECTOS.map((p) => {
  const a = prot && prot[p.protocolos];
  const b = cierre && cierre[p.qaqc];
  return {
    ...p,
    protocolos: a ? { kpi: a.kpi, universo: a.universo, enFalta: a.enFalta,
                      avance: a.avance, remanente: a.remanente, base: a.base,
                      estados: a.estados, actualizado: a.actualizado,
                      sem: semProtocolos(a.kpi) } : null,
    cierre: b ? { ...b, cierrePct: pct1(b.p1.cerrados, b.p1.total),
                  p2Pct: pct1(b.p2.cerrados, b.p2.total),
                  gestion: { total: b.p1.total + b.p2.total, cerrados: b.p1.cerrados + b.p2.cerrados,
                             abiertos: b.p1.abiertos + b.p2.abiertos, atrasados: b.p1.atrasados + b.p2.atrasados,
                             enCliente: b.p1.enCliente + b.p2.enCliente },
                  sem: semCierre(b) } : null,
    noConformidades: (() => {
      const c = nc && nc.proyectos[p.id];
      return c ? { ...c, sem: semNC(c) } : null;
    })(),
  };
});

const sum = (f) => filas.reduce((a, x) => a + (f(x) || 0), 0);
const datos = {
  generado: new Date().toISOString().slice(0, 16).replace("T", " "),
  proyectos: filas,
  modulos: {
    protocolos: prot ? {
      activo: true,
      proyectos: filas.filter((f) => f.protocolos).length,
      universo: sum((x) => x.protocolos && x.protocolos.universo),
      enFalta: sum((x) => x.protocolos && x.protocolos.enFalta),
      avance: sum((x) => x.protocolos && x.protocolos.avance),
      remanente: sum((x) => x.protocolos && x.protocolos.remanente),
      // El rv —en revisión del cliente— se publica para que la resta de la base
      // cuadre a la vista: base = universo − remanente − rv.
      rv: sum((x) => x.protocolos && x.protocolos.estados && x.protocolos.estados.rv),
      base: sum((x) => x.protocolos && x.protocolos.base),
      actualizado: (filas.find((f) => f.protocolos) || {}).protocolos?.actualizado || null,
    } : { activo: false },
    cierre: cierre ? {
      activo: true,
      proyectos: filas.filter((f) => f.cierre).length,
      subs: sum((x) => x.cierre && x.cierre.subs),
      // Carpetas TERMINADAS en los tres proyectos: aprobadas donde la carpeta
      // tiene estado de aprobación, al 100% de PEC en Talabre. Es la única
      // cifra de carpeta comparable entre los tres, y la suite debe reflejarla
      // siempre. *Pedido del usuario (01-12-2026).*
      carpetasCompletas: sum((x) => x.cierre && x.cierre.carpeta &&
                                    x.cierre.carpeta.completas),
      carpetas: sum((x) => x.cierre && x.cierre.carpeta && x.cierre.carpeta.total),
      caminatas: sum((x) => x.cierre && x.cierre.cam.realizada),
      caminatasAplica: sum((x) => x.cierre && x.cierre.cam.aplica),
      detalles: sum((x) => x.cierre && x.cierre.det.total),
      cerrados: sum((x) => x.cierre && x.cierre.det.cerrados),
      abiertos: sum((x) => x.cierre && x.cierre.det.abiertos),
      // Solo Arqueros lo tiene, pero se suma igual: así `cerrados + abiertos +
      // tramite` cierra contra `detalles` en el consolidado.
      tramite: sum((x) => x.cierre && (x.cierre.det.tramite || 0)),
      atrasados: sum((x) => x.cierre && x.cierre.det.atrasados),
      p1Total: sum((x) => x.cierre && x.cierre.p1.total),
      p1Cerrados: sum((x) => x.cierre && x.cierre.p1.cerrados),
      p1Tramite: sum((x) => x.cierre && (x.cierre.p1.tramite || 0)),
      p1Atrasados: sum((x) => x.cierre && x.cierre.p1.atrasados),
      p1Abiertos: sum((x) => x.cierre && x.cierre.p1.abiertos),
      p2Total: sum((x) => x.cierre && x.cierre.p2.total),
      p2Cerrados: sum((x) => x.cierre && x.cierre.p2.cerrados),
      p2Abiertos: sum((x) => x.cierre && x.cierre.p2.abiertos),
      p2Atrasados: sum((x) => x.cierre && x.cierre.p2.atrasados),
      p1EnCliente: sum((x) => x.cierre && x.cierre.p1.enCliente),
      p2EnCliente: sum((x) => x.cierre && x.cierre.p2.enCliente),
    } : { activo: false },
    noConformidades: nc ? {
      activo: true,
      proyectos: filas.filter((f) => f.noConformidades).length,
      // El consolidado del módulo son los TRES proyectos, sin Oficina Central:
      // es lo comparable con los otros dos módulos de la suite.
      total: nc.obra.total,
      cerradas: nc.obra.cerradas,
      abiertas: nc.obra.abiertas,
      pctCierre: nc.obra.pctCierre,
      costo: nc.obra.costo,
      medianaCierre: nc.obra.medianaCierre,
      conOficina: nc.global.total,
      atrasoCalculable: nc.control.atrasoCalculable,
      atrasadas: nc.obra.atrasadas,
      plazoRespuesta: nc.control.plazoRespuesta,
      corte: nc.corte,
    } : { activo: false },
  },
};
datos.modulos.protocolos.kpi = pct1(datos.modulos.protocolos.enFalta,
                                    datos.modulos.protocolos.base);

fs.writeFileSync(path.join(AQUI, "kpis_suite.json"), JSON.stringify(datos, null, 1), "utf8");

// ============================================================================
// Ensamblado del archivo único
// ============================================================================
function bloque(txt, ini, fin, contenido) {
  const i = txt.indexOf(ini), f = txt.indexOf(fin);
  if (i === -1 || f === -1 || f < i) {
    console.log(`Aviso: faltan las marcas ${ini} en la plantilla.`);
    return txt;
  }
  return txt.slice(0, i) + contenido + txt.slice(f);
}

// Dentro de un <script type="text/plain"> lo único que corta el bloque es la
// secuencia "</script". Se sustituye por un centinela y el shell la restaura al
// montar el módulo.
//
// OJO: el escape NO puede ser "<\/script". Los módulos ya traen esa secuencia
// dentro de sus propias cadenas JS, así que al restaurar se convertirían en
// "</script" reales y cerrarían el bloque antes de tiempo, rompiendo el módulo.
// Por eso se usa un centinela que se verifica ausente antes de empaquetar.
const CENTINELA = "@@CIERRE_SCRIPT_a7f3@@";

// El logo corporativo ya va en la franja superior de la suite. Se oculta el de
// cada módulo para que no aparezca dos veces en pantalla; el resto de su
// cabecera (título y botones) se conserva intacto.
// Se oculta el logo (va en la franja superior) y el título propio del módulo
// (lo pinta la suite en una banda común, para que los tres queden con el mismo
// tamaño, posición y encuadre). El resto de la cabecera —botones, corte,
// pestañas de proyecto— se conserva intacto.
// Normalización de la cabecera de cada módulo:
//   · se oculta su logo (el corporativo va en la franja superior de la suite);
//   · su título se centra en TODA la franja y se lleva a la misma tipografía en
//     los tres, para que no cambie de tamaño ni de lugar al saltar de módulo;
//   · el corte y los botones quedan a la derecha, EN LA MISMA LÍNEA del título.
// Así la cabecera del módulo ocupa una sola banda en vez de dos.
//
// El título va en posición absoluta para que quede centrado respecto del ancho
// completo y no del hueco que dejan los botones, que miden distinto en cada
// módulo. Lleva pointer-events:none para no tapar los botones que hay debajo.
const NORMALIZAR = "<style>/* suite: cabecera de módulo en una sola línea */" +
  ".header-logo,#headerLogo,.brandbox,#brandLogo{display:none!important}" +
  // Altura fija, no min-height: los botones de cada módulo miden distinto y
  // dejaban la franja 2 px desalineada entre uno y otro.
  "header.top,.header{position:relative!important;height:48px!important;" +
    "min-height:48px!important;box-sizing:border-box!important;align-items:center!important;" +
    "padding:0 clamp(12px,2vw,22px)!important;gap:0!important;flex-wrap:nowrap!important}" +
  ".hd-center{position:absolute!important;left:0!important;right:0!important;" +
    "top:50%!important;transform:translateY(-50%)!important;" +
    "text-align:center!important;pointer-events:none!important;margin:0!important;" +
    "padding:0!important;width:auto!important;flex:none!important;z-index:1}" +
  ".hd-center .hd-title,.hd-center h1{font-family:'Rajdhani',sans-serif!important;" +
    "font-size:19px!important;font-weight:700!important;letter-spacing:1.3px!important;" +
    "line-height:1.15!important;text-transform:uppercase!important;margin:0!important}" +
  ".hd-center .hd-sub,.hd-center .sub{font-size:10.5px!important;line-height:1.3!important;" +
    "margin:2px 0 0!important}" +
  ".headmeta,.hd-r{margin-left:auto!important;position:relative!important;z-index:2}" +
  ".hd-l{padding:0!important;min-width:0!important;flex:none!important}<\/style>";

function empaquetar(html, archivo) {
  if (html.includes(CENTINELA))
    throw new Error(`${archivo} contiene el centinela ${CENTINELA}; cambiarlo en armar_suite.js`);
  // Se inyecta al final del <head> para que gane a los estilos del módulo.
  const i = html.search(/<\/head>/i);
  const con = i === -1 ? NORMALIZAR + html : html.slice(0, i) + NORMALIZAR + html.slice(i);
  return con.replace(/<\/script/gi, CENTINELA);
}

const plantilla = path.join(AQUI, "plantilla_suite.html");
if (!fs.existsSync(plantilla)) {
  console.log("\nNo se encontró plantilla_suite.html: solo se escribió kpis_suite.json.");
} else {
  let html = fs.readFileSync(plantilla, "utf8");

  html = bloque(html, "<!-- === KPIS:INICIO === -->", "<!-- === KPIS:FIN === -->",
    "<!-- === KPIS:INICIO === -->\n<script>const KPIS = " +
    JSON.stringify(datos) + ";<\/script>\n");

  const logo = path.join(AQUI, "besalco_logo_blanco.png");
  html = bloque(html, "<!-- === LOGO:INICIO === -->", "<!-- === LOGO:FIN === -->",
    "<!-- === LOGO:INICIO === -->\n<script>const LOGO = " +
    (fs.existsSync(logo)
      ? JSON.stringify("data:image/png;base64," + fs.readFileSync(logo).toString("base64"))
      : "null") + ";<\/script>\n");

  // Cada módulo puede venir de modulos/ o, si no está, de donde se genera.
  // Así el de Cierre QAQC no hay que copiarlo a mano en cada corte.
  const mods = [
    { clave: "protocolos", rutas: [path.join(MODULOS, "protocolos.html")] },
    { clave: "cierre", rutas: [path.join(MODULOS, "cierre_qaqc.html"),
                               path.join(AQUI, "..", "panel_control_TOP_P1", "index.html")] },
    { clave: "nc", rutas: [path.join(MODULOS, "no_conformidades.html"),
                           path.join(AQUI, "..", "modulo_nc", "index.html")] },
  ];
  let bloques = "<!-- === MODULOS:INICIO === -->\n", pesos = [], faltan = [];
  for (const { clave, rutas } of mods) {
    const r = rutas.find((x) => fs.existsSync(x));
    const hay = Boolean(r);
    const archivo = path.basename(r || rutas[0]);
    const cuerpo = hay ? empaquetar(fs.readFileSync(r, "utf8"), archivo) : "";
    if (hay) pesos.push(`${clave} ${(fs.statSync(r).size / 1024 / 1024).toFixed(1)} MB`);
    else faltan.push({ clave, archivo });
    bloques += `<script type="text/plain" id="mod-${clave}">${cuerpo}<\/script>\n`;
  }
  // Un módulo que falta NO puede salir en silencio. Antes se imprimía un aviso
  // entre veinte líneas de resumen y se escribía igual una suite donde ese
  // módulo aparece en 0 % — que es exactamente como se ve un proyecto sin
  // avance. Es preferible no tener entregable a tener uno que miente.
  if (faltan.length && !process.argv.includes("--sin-modulo")) {
    console.error("\n" + "=".repeat(72));
    for (const { clave, archivo } of faltan)
      console.error(`  ✕ Falta ${archivo} — el módulo «${clave}» saldría en 0, que se lee\n` +
                    `    como «sin avance» y no como «sin dato».`);
    console.error(`\n  La suite NO se escribió. Repón el archivo y vuelve a correr.\n` +
                  `  Si de verdad quieres armarla incompleta: node armar_suite.js --sin-modulo`);
    console.error("=".repeat(72));
    process.exit(1);
  }
  html = bloque(html, "<!-- === MODULOS:INICIO === -->", "<!-- === MODULOS:FIN === -->", bloques);

  const salida = path.join(AQUI, "Suite_QAQC.html");
  fs.writeFileSync(salida, html, "utf8");
  console.log(`\nEscrito: Suite_QAQC.html (${(fs.statSync(salida).size / 1024 / 1024).toFixed(1)} MB` +
              (pesos.length ? ` · ${pesos.join(" · ")}` : "") + ")");
}

// ------------------------------------------------------------------- consola
const nf = (n) => (n || 0).toLocaleString("es-CL");
console.log("=".repeat(72));
console.log("  SUITE QAQC — resumen ejecutivo");
console.log("=".repeat(72));
console.log(`\n${"PROYECTO".padEnd(14)}${"CLIENTE".padEnd(22)}${"PROTOCOLOS".padStart(15)}${"CIERRE QAQC".padStart(17)}${"NO CONFORM.".padStart(17)}`);
for (const f of filas) {
  const a = f.protocolos ? `${f.protocolos.kpi}% pend. ${f.protocolos.sem[1]}` : "—";
  const b = f.cierre ? `${f.cierre.cierrePct}% P1 ${f.cierre.sem[1]}` : "—";
  const c = f.noConformidades ? `${f.noConformidades.pctCierre}% NC ${f.noConformidades.sem[1]}` : "—";
  console.log(`${f.nombre.padEnd(14)}${f.cliente.padEnd(22)}${a.padStart(15)}${b.padStart(17)}${c.padStart(17)}`);
}
const M = datos.modulos;
console.log(`\nProtocolos   universo ${nf(M.protocolos.universo)} · en falta ${nf(M.protocolos.enFalta)} ` +
            `(base KPI ${nf(M.protocolos.base)} = universo − ${nf(M.protocolos.remanente)} remanente` +
            (M.protocolos.rv ? ` − ${nf(M.protocolos.rv)} en revisión` : ``) +
            `) · KPI ${M.protocolos.kpi}%`);
console.log(`Cierre QAQC  ${nf(M.cierre.subs)} subsistemas · ${nf(M.cierre.detalles)} detalles · ` +
            `${nf(M.cierre.cerrados)} cerrados · ${nf(M.cierre.atrasados)} atrasados`);
const N = M.noConformidades;
console.log(N.activo
  ? `No Conform.  ${nf(N.total)} hallazgos · ${nf(N.abiertas)} abiertos · cierre ${N.pctCierre}% ` +
    `· mediana ${N.medianaCierre} d · ${nf(Math.round(N.costo))} UF`
  : `No Conform.  módulo por construir`);
console.log(`\nEscrito: kpis_suite.json`);
