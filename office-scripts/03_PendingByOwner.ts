/**
 * 03_PendingByOwner  v0.1  (30/11/2026)
 * Autor: Marcel Dias · github.com/madipit
 *
 * Que hace: lee el Excel mensual de los comerciales (Pipeline_Seguimiento_AAAA-MM.xlsx) y devuelve,
 * por comercial, las oportunidades a las que les falta el comentario o la Real Prob, con una tabla HTML
 * lista para el correo de recordatorio (flujo de Power Automate «Flow_03_Reminder»).
 *   - Pendiente = «Account Manager Comments» vacio o «Real Prob» vacia (o distinta de A/M/B).
 *   - Solo lee: no cambia nada en el libro (la hoja esta protegida).
 *   - Los correos de los comerciales NO estan aqui: el flujo los toma de la tabla «Destinatarios»
 *     (Seguimiento Pipeline/Destinatarios.xlsx).
 *
 * Uso: desde Power Automate con «Ejecutar script» (devuelve la lista), o en Excel web para ver el resumen
 * en la Salida del editor.
 */

interface Pendiente {
  propietario: string;   // nombre tal como sale en Salesforce
  total: number;         // oportunidades pendientes de ese comercial
  html: string;          // tabla HTML con sus oportunidades pendientes
}

const COL = {
  dueno: "Propietario de oportunidad", cuenta: "Nombre de la cuenta", id: "Opportunity ID",
  nombre: "Nombre de la oportunidad", com: "Account Manager Comments", prob: "Real Prob"
};

function main(workbook: ExcelScript.Workbook): Pendiente[] {
  const hojas = workbook.getWorksheets();
  let hoja: ExcelScript.Worksheet = hojas[0];
  let hallada = false;
  for (let i = 0; i < hojas.length && !hallada; i++) {
    if (texto(hojas[i].getRange("A1").getValue() as string) === COL.dueno) { hoja = hojas[i]; hallada = true; }
  }
  if (!hallada) { throw new Error("No encuentro la hoja de datos (cabecera '" + COL.dueno + "' en A1)."); }

  const datos = hoja.getUsedRange().getValues() as (string | number | boolean)[][];
  const cab = datos[0].map(v => texto(v));
  const necesarias: string[] = [COL.dueno, COL.cuenta, COL.id, COL.nombre, COL.com, COL.prob];
  const faltan = necesarias.filter(n => cab.indexOf(n) < 0);
  if (faltan.length) { throw new Error("Faltan columnas: " + faltan.join(", ")); }
  const ix = (n: string) => cab.indexOf(n);

  const porDueno: { [k: string]: string[][] } = {};
  const orden: string[] = [];
  let totalOpps = 0;
  for (let r = 1; r < datos.length; r++) {
    const d = datos[r];
    const id = texto(d[ix(COL.id)]);
    if (id === "") { continue; }
    totalOpps++;
    const sinCom = texto(d[ix(COL.com)]) === "";
    const p = texto(d[ix(COL.prob)]).toUpperCase();
    const sinProb = !(p === "A" || p === "M" || p === "B");
    if (!sinCom && !sinProb) { continue; }
    const falta = sinCom && sinProb ? "Comentario y Real Prob" : (sinCom ? "Comentario" : "Real Prob");
    const dueno = texto(d[ix(COL.dueno)]);
    if (!porDueno[dueno]) { porDueno[dueno] = []; orden.push(dueno); }
    porDueno[dueno].push([id, texto(d[ix(COL.cuenta)]), texto(d[ix(COL.nombre)]), falta]);
  }

  const resultado: Pendiente[] = orden.sort().map(dueno => ({
    propietario: dueno,
    total: porDueno[dueno].length,
    html: tablaHtml(porDueno[dueno])
  }));
  const pendientes = resultado.reduce((a, x) => a + x.total, 0);
  console.log("Oportunidades: " + totalOpps + ". Pendientes: " + pendientes + " de " + resultado.length + " comerciales.");
  resultado.forEach(x => console.log("  " + x.propietario + ": " + x.total));
  return resultado;
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function tablaHtml(filas: string[][]): string {
  const td = "border:1px solid #bfbfbf;padding:3px 6px;font-family:Calibri,Arial;font-size:10pt;";
  const th = td + "background:#4E95D9;color:#000;font-weight:bold;";
  let h = "<table style=\"border-collapse:collapse\"><tr>" +
    ["Opportunity ID", "Cliente", "Oportunidad", "Falta"].map(c => "<th style=\"" + th + "\">" + c + "</th>").join("") + "</tr>";
  filas.forEach(f => {
    h += "<tr>" + f.map(c => "<td style=\"" + td + "\">" + esc(c) + "</td>").join("") + "</tr>";
  });
  return h + "</table>";
}
