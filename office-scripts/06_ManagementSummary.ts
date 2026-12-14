/**
 * 06_ManagementSummary  v0.1  (30/11/2026)
 * Autor: Marcel Dias · github.com/madipit
 *
 * Que hace: lee el Excel mensual de los comerciales (Pipeline_Seguimiento_AAAA-MM.xlsx) y devuelve un
 * texto HTML para el correo resumen a la direccion comercial (flujo «Flow_04_Update», dia 8):
 *   1. Totales de las 3 tablas del PPT (Private Suite, Cage, Relevantes y Total General):
 *      n.º de oportunidades, sin Real Prob, Total Power, FCV total y FCV por probabilidad.
 *      Mismos filtros que 05_CommitteeTables v0.2 (Relevantes = otros tipos con FCV >= 1.000.000 o kW >= 15).
 *   2. Estado por comercial: oportunidades, completas y pendientes (falta comentario o Real Prob A/M/B).
 * Solo lee: no cambia nada en el libro. Sin conexiones ni credenciales.
 */

const UMBRAL_FCV = 1000000;
const UMBRAL_KW = 15;
const C = {
  dueno: "Propietario de oportunidad", id: "Opportunity ID", tipo: "Colocation Type",
  kw: "Total Power (kW)", fcv: "FCV (convertido)", com: "Account Manager Comments", prob: "Real Prob"
};

interface Fila { dueno: string; tipo: string; kw: number; fcv: number; com: string; prob: string; }

function main(workbook: ExcelScript.Workbook): string {
  const hojas = workbook.getWorksheets();
  let hoja: ExcelScript.Worksheet = hojas[0];
  let hallada = false;
  for (let i = 0; i < hojas.length && !hallada; i++) {
    if (texto(hojas[i].getRange("A1").getValue() as string) === C.dueno) { hoja = hojas[i]; hallada = true; }
  }
  if (!hallada) { throw new Error("No encuentro la hoja de datos (cabecera '" + C.dueno + "' en A1)."); }

  const datos = hoja.getUsedRange().getValues() as (string | number | boolean)[][];
  const cab = datos[0].map(v => texto(v));
  const necesarias: string[] = [C.dueno, C.id, C.tipo, C.kw, C.fcv, C.com, C.prob];
  const faltan = necesarias.filter(n => cab.indexOf(n) < 0);
  if (faltan.length) { throw new Error("Faltan columnas: " + faltan.join(", ")); }
  const ix = (n: string) => cab.indexOf(n);

  const filas: Fila[] = [];
  for (let r = 1; r < datos.length; r++) {
    const d = datos[r];
    if (texto(d[ix(C.id)]) === "") { continue; }
    const p = texto(d[ix(C.prob)]).toUpperCase();
    filas.push({
      dueno: texto(d[ix(C.dueno)]), tipo: texto(d[ix(C.tipo)]), kw: num(d[ix(C.kw)]), fcv: num(d[ix(C.fcv)]),
      com: texto(d[ix(C.com)]), prob: (p === "A" || p === "M" || p === "B") ? p : ""
    });
  }
  if (!filas.length) { throw new Error("La hoja de datos no tiene oportunidades."); }

  // ---- 1. Tablas del PPT ----
  const lp = filas.filter(f => f.tipo === "Private Suite");
  const ll = filas.filter(f => f.tipo === "Cage");
  const rel = filas.filter(f => f.tipo !== "Private Suite" && f.tipo !== "Cage" &&
    (f.fcv >= UMBRAL_FCV || f.kw >= UMBRAL_KW));
  const todas = lp.concat(ll, rel);
  const suma = (fs: Fila[], k: "kw" | "fcv") => fs.reduce((a, f) => a + f[k], 0);
  const fcvP = (fs: Fila[], p: string) => suma(fs.filter(f => f.prob === p), "fcv");
  const lineaPPT = (etq: string, fs: Fila[], negrita: boolean) => [etq, mil(fs.length),
    mil(fs.filter(f => f.prob === "").length), mil(suma(fs, "kw")), mil(suma(fs, "fcv")),
    mil(fcvP(fs, "A")), mil(fcvP(fs, "M")), mil(fcvP(fs, "B")), negrita ? "1" : ""];
  const t1 = tabla(["Tabla", "Opps", "Sin Real Prob", "Total Power [kW]", "FCV [USD]", "FCV Alta", "FCV Media", "FCV Baja"],
    [lineaPPT("Private Suite", lp, false), lineaPPT("Cage", ll, false),
     lineaPPT("Relevantes (FCV ≥ 1 MUSD o ≥ 15 kW)", rel, false), lineaPPT("Total General", todas, true)]);

  // ---- 2. Estado por comercial ----
  const porDueno: { [k: string]: [number, number] } = {};
  filas.forEach(f => {
    if (!porDueno[f.dueno]) { porDueno[f.dueno] = [0, 0]; }
    porDueno[f.dueno][0]++;
    if (f.com === "" || f.prob === "") { porDueno[f.dueno][1]++; }
  });
  const duenos = Object.keys(porDueno).sort((a, b) => (porDueno[b][1] - porDueno[a][1]) || a.localeCompare(b));
  const pend = filas.filter(f => f.com === "" || f.prob === "").length;
  const t2 = tabla(["Comercial", "Opps", "Completas", "Pendientes"],
    duenos.map(d => [d, mil(porDueno[d][0]), mil(porDueno[d][0] - porDueno[d][1]), mil(porDueno[d][1]), ""])
      .concat([["Total", mil(filas.length), mil(filas.length - pend), mil(pend), "1"]]));

  const p = "<p style=\"font-family:Calibri,Arial;font-size:11pt;\">";
  const html = p + "<b>1. Tablas del PPT</b> (mismos filtros que las hojas «PPT …» del Excel)</p>" + t1 +
    p + "<b>2. Estado por comercial</b>: " + mil(filas.length - pend) + " de " + mil(filas.length) +
    " oportunidades con comentario y Real Prob.</p>" + t2;
  console.log("LP " + lp.length + ", LL " + ll.length + ", Relevantes " + rel.length + ", pendientes " + pend);
  return html;
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}
function num(v: string | number | boolean): number {
  if (typeof v === "number") { return v; }
  const n = parseFloat(texto(v).replace(/\./g, "").replace(",", "."));
  return isNaN(n) ? 0 : n;
}
// Formato espanol: 9061248 -> "9.061.248"
function mil(n: number): string {
  const s = String(Math.round(Math.abs(n)));
  let out = "";
  for (let i = 0; i < s.length; i++) {
    if (i > 0 && (s.length - i) % 3 === 0) { out += "."; }
    out += s.charAt(i);
  }
  return (n < 0 ? "-" : "") + out;
}
function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
// Ultimo elemento de cada fila = "1" si va en negrita (no se pinta)
function tabla(cab: string[], filas: string[][]): string {
  const td = "border:1px solid #bfbfbf;padding:3px 6px;font-family:Calibri,Arial;font-size:10pt;";
  const th = td + "background:#4E95D9;color:#000;font-weight:bold;";
  let h = "<table style=\"border-collapse:collapse\"><tr>" +
    cab.map(c => "<th style=\"" + th + "\">" + esc(c) + "</th>").join("") + "</tr>";
  filas.forEach(f => {
    const b = f[f.length - 1] === "1" ? "font-weight:bold;" : "";
    h += "<tr>" + f.slice(0, f.length - 1).map((c, i) =>
      "<td style=\"" + td + b + (i > 0 ? "text-align:right;" : "") + "\">" + esc(c) + "</td>").join("") + "</tr>";
  });
  return h + "</table>";
}
