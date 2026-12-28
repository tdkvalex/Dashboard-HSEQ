/*
 * Entrega de las PPT: las escribe comprimidas y las embebe en su panel.
 *
 * Por qué existe
 * --------------
 * pptxgenjs guarda el ZIP SIN comprimir y copia el logo una vez por lámina: la
 * PPT de Cierre QAQC pesaba 3,0 MB, de los que la mitad era el mismo logo 26
 * veces. Como cada PPT viaja además en base64 dentro de su panel y de la suite,
 * esos megas se pagaban tres veces: 10 de los 14 MB de la suite eran eso.
 *
 * Aquí se comprime, se deja UNA copia de cada imagen y se fijan las fechas
 * internas, de modo que los mismos datos dan siempre los mismos bytes: volver a
 * correr un corte no cambia nada en el repositorio.
 */
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");

const LOGOS = path.join(__dirname, "logos");
const rutaLogo = (blanco) => path.join(LOGOS, blanco ? "besalco_logo_blanco.png" : "besalco_logo.png");
const uriLogo = (blanco) => "data:image/png;base64," + fs.readFileSync(rutaLogo(blanco)).toString("base64");

const mb = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.round(n / 1024)} KB`);

// El ZIP no guarda zona horaria: con una fecha fija el archivo no cambia de
// una corrida a otra.
const FECHA_ZIP = new Date(Date.UTC(2026, 0, 1, 12));

/** Rehace el ZIP: comprimido, sin imágenes repetidas y con fechas fijas. */
async function comprimir(buf, corteIso) {
  // Se pide recién aquí: armar_suite.js usa este módulo por los logos y tiene que
  // correr sin instalar nada (así lo publica GitHub).
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(buf);
  const partes = {};
  for (const [n, f] of Object.entries(zip.files)) if (!f.dir) partes[n] = await f.async("nodebuffer");

  // Una sola copia por imagen: las demás láminas apuntan a la primera.
  const primera = {}, cambio = {};
  for (const n of Object.keys(partes).filter((x) => x.startsWith("ppt/media/"))) {
    const h = crypto.createHash("sha1").update(partes[n]).digest("hex");
    if (primera[h]) { cambio[path.posix.basename(n)] = path.posix.basename(primera[h]); delete partes[n]; }
    else primera[h] = n;
  }
  const salida = new JSZip();
  // [Content_Types].xml va primero, que es donde lo buscan los lectores de OOXML.
  const orden = Object.keys(partes).sort((a, b) => (b === "[Content_Types].xml") - (a === "[Content_Types].xml"));
  for (const n of orden) {
    let c = partes[n];
    if (n.endsWith(".rels"))
      c = c.toString("utf8").replace(/media\/([^"/]+)"/g, (m, a) => `media/${cambio[a] || a}"`);
    else if (n === "docProps/core.xml" && corteIso)
      c = c.toString("utf8").replace(/(<dcterms:(?:created|modified)[^>]*>)[^<]*/g, `$1${corteIso}T12:00:00Z`);
    else if (n.endsWith(".xlsx")) c = await comprimir(c, corteIso);   // los datos de cada gráfico
    salida.file(n, c, { date: FECHA_ZIP, createFolders: false });
  }
  return salida.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 9 } });
}

/** «28-12-2026» o «28-dic-2026» → [28, 12, 2026] en texto. */
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
function partir(corte) {
  const [d, m, a] = String(corte || "").split("-");
  if (!a) return null;
  const k = MESES.indexOf(String(m).toLowerCase().slice(0, 3));
  return [d.padStart(2, "0"), k >= 0 ? String(k + 1).padStart(2, "0") : m, a];
}

/** Escribe la PPT y devuelve lo que el panel necesita para ofrecerla. */
async function escribir(p, { salida, nombre, corte, laminas }) {
  const f = partir(corte);
  const bin = await comprimir(await p.write({ outputType: "nodebuffer" }), f && `${f[2]}-${f[1]}-${f[0]}`);
  fs.writeFileSync(salida, bin);
  console.log(`PPT generada: ${path.basename(salida)} (${laminas} láminas · ${mb(bin.length)})`);
  return { nombre, corte, laminas, peso: mb(bin.length), b64: bin.toString("base64") };
}

/** Reemplaza un bloque marcado. Si faltan las marcas devuelve el texto igual:
 *  nunca deja el archivo a medias. */
function reemplazar(txt, ini, fin, contenido) {
  const i = txt.indexOf(ini), f = txt.indexOf(fin);
  if (i === -1 || f === -1 || f < i) {
    console.log(`Aviso: no se encontraron las marcas ${ini.slice(9)} en index.html.`);
    return txt;
  }
  return txt.slice(0, i) + contenido + txt.slice(f);
}

/** Escribe la PPT y la deja, con los dos logos, dentro de index.html: así el
 *  panel sigue siendo UN archivo y su botón entrega el informe ya revisado. */
async function entregar(p, o) {
  const meta = await escribir(p, o);
  if (!fs.existsSync(o.html)) {
    console.log("Aviso: no se encontró index.html; la PPT quedó solo como archivo.");
    return;
  }
  let txt = fs.readFileSync(o.html, "utf8");
  txt = reemplazar(txt, "<!-- === LOGO:INICIO ===", "<!-- === LOGO:FIN === -->",
    "<!-- === LOGO:INICIO === (logos embebidos por gen_ppt.js — no editar a mano) -->\n<script>\nconst LOGOS = " +
    JSON.stringify({ blanco: uriLogo(true), color: uriLogo(false) }) + ";\n<\/script>\n");
  txt = reemplazar(txt, "<!-- === PPT:INICIO ===", "<!-- === PPT:FIN === -->",
    "<!-- === PPT:INICIO === (la PPT del corte, embebida por gen_ppt.js — no editar a mano) -->\n<script>\nconst PPTX = " +
    JSON.stringify(meta) + ";\n<\/script>\n");
  fs.writeFileSync(o.html, txt, "utf8");
  console.log(`Informe embebido en index.html (${meta.nombre} · ${meta.laminas} láminas · ${meta.peso}).`);
}

/** Quien llame no debe seguir si la PPT falló: el panel quedaría con la anterior. */
const fallar = (e) => { console.error(e); process.exit(1); };

module.exports = { rutaLogo, uriLogo, partir, escribir, entregar, fallar, mb };
