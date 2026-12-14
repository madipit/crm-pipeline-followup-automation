/**
 * 05_CommitteeTables  v0.2  (25/11/2026)
 *   v0.2: columna Customer con ancho fijo (antes la ensanchaba el titulo); «de/do/da/del» en minuscula en el Site
 *         («Rio de Janeiro-RIO01»). v0.1: primera version; Quote Presented Date opcional.
 * Autor: Marcel Dias · github.com/madipit
 *
 * Que hace: a partir del Excel mensual de los comerciales (Pipeline_Seguimiento_AAAA-MM.xlsx,
 * ya formateado por 01_FormatReport y rellenado), crea 3 hojas listas para copiar al PPT
 * «Seguimiento de ofertas» del comite comercial:
 *   - "PPT Private Suite": Colocation Type = Private Suite
 *   - "PPT Cage":    Colocation Type = Cage
 *   - "PPT Relevantes":    el resto con FCV >= 1.000.000 USD o Total Power >= 15 kW
 *                          (+ tabla "Total General" = suma de las tres)
 * Reglas validadas con el responsable comercial: cuadran al centimo con las tablas elaboradas a mano.
 *   - Orden de filas: Real Prob A, M, B y sin probabilidad al final; dentro de cada grupo, FCV descendente
 *     (el orden dentro del grupo es propuesta, pendiente de confirmar).
 *   - Site: "SAO PAULO-DC-SPO01" -> "Sao Paulo-SPO01"; si no sigue ese patron, la ultima parte
 *     ("...EDGE-Centro" -> "Centro").
 *   - Tabla resumen por probabilidad: Total Power, EMV y FCV (Indefinido / Alta / Media / Baja / Total).
 *
 * Uso: abrir el Excel de los comerciales en Excel web > Automatizar > este script > Ejecutar.
 * No toca la hoja de datos (que esta protegida). Si las hojas "PPT ..." ya existen, las rehace.
 * Sin conexiones ni credenciales: solo lee y escribe en el libro abierto.
 */

const UMBRAL_FCV = 1000000;
const UMBRAL_KW = 15;
const C = {
  dueno: "Propietario de oportunidad", cuenta: "Nombre de la cuenta", id: "Opportunity ID",
  nombre: "Nombre de la oportunidad", plazo: "Service Term (months)", tipo: "Colocation Type",
  site: "Data Center", kw: "Total Power (kW)", emv: "EMV (convertido)", fcv: "FCV (convertido)",
  creada: "Fecha de creación", quote: "Quote Presented Date",
  com: "Account Manager Comments", prob: "Real Prob"
};
const COLORES: { [k: string]: [string, string] } = {
  "A": ["#C6EFCE", "#006100"], "M": ["#FFEB9C", "#9C5700"], "B": ["#FFC7CE", "#9C0006"]
};
const CAB_AZUL = "#4E95D9";

interface Fila {
  cuenta: string; id: string; nombre: string; tipo: string; plazo: number | string; site: string;
  kw: number; emv: number; fcv: number; creada: number | string; quote: number | string;
  com: string; prob: string;
}

function main(workbook: ExcelScript.Workbook): string {
  const r = generar(workbook);
  console.log(r);
  return r;
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}
function num(v: string | number | boolean): number {
  if (typeof v === "number") { return v; }
  const t = texto(v).replace(/\./g, "").replace(",", ".");
  const n = parseFloat(t);
  return isNaN(n) ? 0 : n;
}
function titulo(s: string): string {
  const menores: string[] = ["de", "do", "da", "dos", "das", "del"];
  return s.toLowerCase().split(" ").map((p, i) =>
    (i > 0 && menores.indexOf(p) >= 0) ? p : (p.length ? p.charAt(0).toUpperCase() + p.slice(1) : p)).join(" ");
}
function siteCorto(s: string): string {
  const t = s.trim();
  if (t === "") { return ""; }
  const m = t.match(/^(.+?)-DC-(.+)$/i);
  if (m) { return titulo(m[1].trim()) + "-" + m[2].trim(); }
  const partes = t.split("-");
  return partes[partes.length - 1].trim();
}

function generar(workbook: ExcelScript.Workbook): string {
  // ---- 1. Hoja de datos: la que tiene la cabecera en A1 ----
  const hojas = workbook.getWorksheets();
  let hoja: ExcelScript.Worksheet = hojas[0];
  let hallada = false;
  for (let i = 0; i < hojas.length && !hallada; i++) {
    if (texto(hojas[i].getRange("A1").getValue() as string) === C.dueno) { hoja = hojas[i]; hallada = true; }
  }
  if (!hallada) { return "ERROR: no encuentro la hoja de datos (cabecera '" + C.dueno + "' en A1)."; }
  const datos = hoja.getUsedRange().getValues() as (string | number | boolean)[][];
  const cab = datos[0].map(v => texto(v));
  // Quote Presented Date es opcional: los archivos anteriores al 26/11 no la traen (sale en blanco)
  const necesarias: string[] = [C.dueno, C.cuenta, C.id, C.nombre, C.plazo, C.tipo, C.site, C.kw, C.emv, C.fcv,
    C.creada, C.com, C.prob];
  const faltan = necesarias.filter(n => cab.indexOf(n) < 0);
  if (faltan.length) { return "ERROR: faltan columnas: " + faltan.join(", ") + ". Cabecera: " + cab.join(" | "); }
  const ix = (n: string) => cab.indexOf(n);

  // ---- 2. Leer filas ----
  const filas: Fila[] = [];
  for (let r = 1; r < datos.length; r++) {
    const d = datos[r];
    if (texto(d[ix(C.id)]) === "") { continue; }
    const p = texto(d[ix(C.prob)]).toUpperCase();
    filas.push({
      cuenta: texto(d[ix(C.cuenta)]), id: texto(d[ix(C.id)]), nombre: texto(d[ix(C.nombre)]),
      tipo: texto(d[ix(C.tipo)]), plazo: d[ix(C.plazo)] as number, site: siteCorto(texto(d[ix(C.site)])),
      kw: num(d[ix(C.kw)]), emv: num(d[ix(C.emv)]), fcv: num(d[ix(C.fcv)]),
      creada: d[ix(C.creada)] as number, quote: ix(C.quote) >= 0 ? d[ix(C.quote)] as number : "",
      com: texto(d[ix(C.com)]), prob: (p === "A" || p === "M" || p === "B") ? p : ""
    });
  }
  if (!filas.length) { return "ERROR: la hoja de datos no tiene oportunidades."; }

  // ---- 3. Filtros ----
  const lp = filas.filter(f => f.tipo === "Private Suite");
  const ll = filas.filter(f => f.tipo === "Cage");
  const rel = filas.filter(f => f.tipo !== "Private Suite" && f.tipo !== "Cage" &&
    (f.fcv >= UMBRAL_FCV || f.kw >= UMBRAL_KW));

  // ---- 4. Escribir hojas ----
  const rLP = escribir(workbook, "PPT Private Suite", "Resumen de las ofertas relevantes – Private Suite", lp, false, []);
  const rLL = escribir(workbook, "PPT Cage", "Resumen de las ofertas relevantes – Cage", ll, false, []);
  const rRE = escribir(workbook, "PPT Relevantes", "Resumen de las ofertas relevantes – FCV≥1MUSD o Potencia ≥15kW",
    rel, true, [lp, ll, rel]);
  workbook.getWorksheet("PPT Private Suite").activate();

  const tot = (fs: Fila[]) => Math.round(fs.reduce((a, f) => a + f.fcv, 0));
  return "OK: Private Suite " + lp.length + " (FCV " + tot(lp) + "), Cage " + ll.length + " (FCV " + tot(ll) +
    "), Relevantes " + rel.length + " (FCV " + tot(rel) + "). Sin Real Prob: " +
    [lp, ll, rel].reduce((a, fs) => a + fs.filter(f => f.prob === "").length, 0) + ". " + rLP + rLL + rRE;
}

function orden(fs: Fila[]): Fila[] {
  const peso: { [k: string]: number } = { "A": 0, "M": 1, "B": 2, "": 3 };
  return fs.slice().sort((a, b) => (peso[a.prob] - peso[b.prob]) || (b.fcv - a.fcv));
}

function resumen(fs: Fila[]): (string | number)[][] {
  const linea = (etq: string, p: string) => {
    const s = fs.filter(f => f.prob === p);
    if (!s.length && p === "") { return [etq, "-", "-", "-"]; }  // "-" solo en Indefinido, como en las tablas manuales
    return [etq, s.reduce((a, f) => a + f.kw, 0), s.reduce((a, f) => a + f.emv, 0), s.reduce((a, f) => a + f.fcv, 0)];
  };
  return [
    ["", "Total Power [kW]", "EMV [USD]", "FCV [USD]"],
    linea("Indefinido", ""), linea("Alta", "A"), linea("Media", "M"), linea("Baja", "B"),
    ["Total", fs.reduce((a, f) => a + f.kw, 0), fs.reduce((a, f) => a + f.emv, 0), fs.reduce((a, f) => a + f.fcv, 0)]
  ];
}

function pintarResumen(h: ExcelScript.Worksheet, fila: number, col: number, vals: (string | number)[][], titulo: string) {
  // fila/col en base 0; escribe titulo + 6 filas x 4 columnas
  h.getCell(fila, col).setValue(titulo);
  h.getCell(fila, col).getFormat().getFont().setBold(true);
  const r = h.getRangeByIndexes(fila + 1, col, 6, 4);
  r.setValues(vals);
  r.getFormat().getFont().setSize(9);
  const bordes = [ExcelScript.BorderIndex.edgeTop, ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderIndex.edgeLeft,
    ExcelScript.BorderIndex.edgeRight, ExcelScript.BorderIndex.insideHorizontal, ExcelScript.BorderIndex.insideVertical];
  bordes.forEach(b => r.getFormat().getRangeBorder(b).setStyle(ExcelScript.BorderLineStyle.continuous));
  h.getRangeByIndexes(fila + 1, col, 1, 4).getFormat().getFont().setBold(true);
  h.getRangeByIndexes(fila + 2, col + 1, 5, 3).setNumberFormat("#,##0");
  h.getRangeByIndexes(fila + 2, col + 1, 5, 3).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.right);
  const marcas: string[] = ["A", "M", "B"];
  for (let i = 0; i < 3; i++) {
    const fr = h.getRangeByIndexes(fila + 3 + i, col, 1, 4);
    fr.getFormat().getFill().setColor(COLORES[marcas[i]][0]);
    fr.getFormat().getFont().setColor(COLORES[marcas[i]][1]);
  }
  h.getRangeByIndexes(fila + 6, col, 1, 4).getFormat().getFont().setBold(true);
}

function escribir(workbook: ExcelScript.Workbook, nombreHoja: string, tituloHoja: string, fs: Fila[],
                  conTipo: boolean, paraTotal: Fila[][]): string {
  const vieja = workbook.getWorksheet(nombreHoja);
  if (vieja) { vieja.delete(); }
  const h = workbook.addWorksheet(nombreHoja);
  h.getRange("A1").setValue(tituloHoja);
  h.getRange("A1").getFormat().getFont().setBold(true);
  h.getRange("A1").getFormat().getFont().setSize(14);

  const cab = ["Customer", "Opp ID", "Opp Name"].concat(conTipo ? ["Product Type"] : [])
    .concat(["Service Term (months)", "Site", "Total Power [kW]", "EMV [USD]", "FCV [USD]",
      "Created Date", "Quote Date", "Commercial Comments", "Real Prob"]);
  const nc = cab.length;
  const filas: (string | number)[][] = orden(fs).map(f => {
    const fila: (string | number)[] = [f.cuenta, f.id, f.nombre];
    if (conTipo) { fila.push(f.tipo); }
    fila.push(f.plazo, f.site, f.kw, f.emv, f.fcv, f.creada, f.quote, f.com, f.prob);
    return fila;
  });

  const filaCab = 2; // fila 3 de Excel
  const rc = h.getRangeByIndexes(filaCab, 0, 1, nc);
  rc.setValues([cab]);
  rc.getFormat().getFill().setColor(CAB_AZUL);
  rc.getFormat().getFont().setBold(true);
  rc.getFormat().setWrapText(true);
  rc.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  let siguiente = filaCab + 1;
  if (filas.length) {
    const rd = h.getRangeByIndexes(filaCab + 1, 0, filas.length, nc);
    rd.setValues(filas);
    rd.getFormat().getFont().setSize(9);
    const k = (n: string) => cab.indexOf(n);
    [k("Total Power [kW]"), k("EMV [USD]"), k("FCV [USD]")].forEach(c =>
      h.getRangeByIndexes(filaCab + 1, c, filas.length, 1).setNumberFormat("#,##0"));
    [k("Created Date"), k("Quote Date")].forEach(c =>
      h.getRangeByIndexes(filaCab + 1, c, filas.length, 1).setNumberFormat("dd/mm/yy"));
    h.getRangeByIndexes(filaCab + 1, k("Commercial Comments"), filas.length, 1).getFormat().setWrapText(true);
    orden(fs).forEach((f, i) => {
      if (COLORES[f.prob]) {
        const fr = h.getRangeByIndexes(filaCab + 1 + i, 0, 1, nc);
        fr.getFormat().getFill().setColor(COLORES[f.prob][0]);
        fr.getFormat().getFont().setColor(COLORES[f.prob][1]);
      }
    });
    siguiente = filaCab + 1 + filas.length;
  } else {
    h.getCell(filaCab + 1, 0).setValue("(sin oportunidades este mes)");
    siguiente = filaCab + 2;
  }

  // Resumen debajo, alineado con la columna Site
  const colRes = cab.indexOf("Site");
  pintarResumen(h, siguiente + 1, colRes, resumen(fs), "Por probabilidad");

  if (paraTotal.length) {
    const todas: Fila[] = [];
    paraTotal.forEach(g => g.forEach(f => todas.push(f)));
    pintarResumen(h, siguiente + 1, colRes + 5, resumen(todas), "Total General (Private Suite + Cage + Relevantes)");
  }

  h.getRange("A:" + String.fromCharCode(64 + nc)).getFormat().autofitColumns();
  h.getRange("A:A").getFormat().setColumnWidth(150); // el titulo de A1 no debe ensanchar la columna Customer
  h.getRangeByIndexes(0, cab.indexOf("Commercial Comments"), 1, 1).getFormat().setColumnWidth(320);
  h.getRangeByIndexes(0, cab.indexOf("Opp Name"), 1, 1).getFormat().setColumnWidth(220);
  return "";
}
