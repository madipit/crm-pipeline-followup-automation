/**
 * 02_ExportData  v0.1  (30/11/2026)
 * Autor: Marcel Dias · github.com/madipit
 *
 * Que hace: lee un informe diario ya formateado (Seguimiento Pipeline/Open Opps - Comment Updates-AAAA-MM-DD-….xlsx)
 * y devuelve sus datos de Salesforce como texto JSON {cab, filas}, sin las columnas de los comerciales
 * («Account Manager Comments» y «Real Prob»). Power Automate pasa ese texto al script 04_UpdateMonthlyFile.
 * Solo lee: no cambia nada en el libro. Sin conexiones ni credenciales.
 */

const DUENO = "Propietario de oportunidad";
const FUERA: string[] = ["Account Manager Comments", "Real Prob"];

function main(workbook: ExcelScript.Workbook): string {
  const hojas = workbook.getWorksheets();
  let hoja: ExcelScript.Worksheet = hojas[0];
  let hallada = false;
  for (let i = 0; i < hojas.length && !hallada; i++) {
    if (texto(hojas[i].getRange("A1").getValue() as string) === DUENO) { hoja = hojas[i]; hallada = true; }
  }
  if (!hallada) { throw new Error("No encuentro la hoja de datos (cabecera '" + DUENO + "' en A1). ¿Es un informe ya formateado?"); }
  const datos = hoja.getUsedRange().getValues() as (string | number | boolean)[][];
  const cabTodas = datos[0].map(v => texto(v));
  const sel = cabTodas.map((c, i) => (c !== "" && FUERA.indexOf(c) < 0) ? i : -1).filter(i => i >= 0);
  const iId = cabTodas.indexOf("Opportunity ID");
  if (iId < 0) { throw new Error("Falta la columna Opportunity ID."); }
  const filas: (string | number | boolean)[][] = [];
  for (let r = 1; r < datos.length; r++) {
    if (texto(datos[r][iId]) === "") { continue; }
    filas.push(sel.map(i => datos[r][i]));
  }
  console.log("Exportadas " + filas.length + " oportunidades y " + sel.length + " columnas.");
  return JSON.stringify({ cab: sel.map(i => cabTodas[i]), filas: filas });
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}
