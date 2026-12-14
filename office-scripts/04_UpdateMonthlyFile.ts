/**
 * 04_UpdateMonthlyFile  v0.2  (13/12/2026)  — sustituye a v0.1 (30/11/2026)
 * Autor: Marcel Dias · github.com/madipit
 *
 * Cambios v0.2: la columna «Salio del informe el» se escribe como fecha real (numero de serie de Excel)
 * con formato dd/mm/yyyy, no como texto. Con texto, Excel web en configuracion regional de EE. UU.
 * leia «09/12/2026» como 12 de septiembre. El dia se calcula en hora de Madrid. Resto sin cambios.
 *
 * Que hace (dia 8, la vispera del comite comercial): sustituye los datos de Salesforce del Excel mensual
 * de los comerciales (Pipeline_Seguimiento_AAAA-MM.xlsx) por los del informe mas reciente, SIN perder
 * «Account Manager Comments» ni «Real Prob», que se vuelven a poner en cada oportunidad por su Opportunity ID.
 *   - Recibe los datos nuevos como texto JSON {cab, filas} (los devuelve el script 02_ExportData, ejecutado por
 *     Power Automate sobre el ultimo informe diario de Seguimiento Pipeline).
 *   - Oportunidades nuevas: entran con comentario y Real Prob vacios.
 *   - Oportunidades que ya no salen en el informe (ganadas, perdidas, cerradas): se copian con su comentario y
 *     Real Prob a la hoja «Fuera del informe» del mismo libro, para no perder lo que escribio el comercial.
 *   - Vuelve a aplicar el formato de 01_FormatReport v0.5 (colores, desplegable A/M/B, proteccion).
 * Pedido de la direccion comercial. Sin conexiones ni credenciales: solo modifica el libro abierto.
 * Aviso: ejecutarlo cuando nadie este editando el Excel (lo que se escriba durante la ejecucion se puede perder).
 */

// ---- Parametros ----
const COLUMNAS: string[] = [
  "Propietario de oportunidad", "Nombre de la cuenta", "Opportunity ID", "Nombre de la oportunidad",
  "Service Term (months)", "Etapa", "Data Center", "Colocation Type", "Total Power (kW)",
  "EMV (convertido)", "FCV (convertido)", "Fecha de creación", "Quote Presented Date", "Product Support"
];
const COLS_FECHA: string[] = ["Fecha de creación", "Quote Presented Date"];
const ALIAS: { [k: string]: string } = {
  "Etapa de la oportunidad": "Etapa", "Fase": "Etapa", "Stage": "Etapa",
  "Quote Date": "Quote Presented Date", "Fecha de presentación de la oferta": "Quote Presented Date"
};
const COL_COMENTARIOS = "Account Manager Comments";
const COL_PROB = "Real Prob";
const INMOVILIZAR_HASTA = "A1:C1";
const COLOR_CABECERA = "#4E95D9";
const FILAS_BUSQUEDA_CABECERA = 60;
const COLORES: [string, string, string][] = [
  ["B", "#FFC7CE", "#9C0006"],
  ["M", "#FFEB9C", "#9C5700"],
  ["A", "#C6EFCE", "#006100"]
];

// Letras: se calculan con la cabecera real del archivo (ver formatear)
const N = COLUMNAS.length;                          // 14
function letra(i: number): string { return String.fromCharCode(65 + i); }
let CAB: string[] = [];
function col(nombre: string): string { return letra(CAB.indexOf(nombre)); }
const L_ULTIMA = letra(N - 1);                      // N
const L_COM = letra(N);                             // O
const L_PROB = letra(N + 1);                        // P

interface Previo { com: string | number | boolean; prob: string; dueno: string; cuenta: string; nombre: string; }

function main(workbook: ExcelScript.Workbook, datos: string): string {
  const r = actualizar(workbook, datos);
  console.log(r);
  return r;
}

// Fecha de hoy en Madrid como numero de serie de Excel (entero, sin hora).
// Madrid = UTC+1 en invierno y UTC+2 de finales de marzo a finales de octubre.
function hoyMadridSerie(): number {
  const ahora = new Date();
  const y = ahora.getUTCFullYear();
  const ultDomingo = (mes: number): number => {           // dia del ultimo domingo del mes (0 = enero)
    const ultimo = new Date(Date.UTC(y, mes + 1, 0));
    return ultimo.getUTCDate() - ultimo.getUTCDay();
  };
  const iniVerano = Date.UTC(y, 2, ultDomingo(2), 1);     // ultimo domingo de marzo, 01:00 UTC
  const finVerano = Date.UTC(y, 9, ultDomingo(9), 1);     // ultimo domingo de octubre, 01:00 UTC
  const t = ahora.getTime();
  const desfase = (t >= iniVerano && t < finVerano) ? 2 : 1;
  const m = new Date(t + desfase * 3600000);
  return Date.UTC(m.getUTCFullYear(), m.getUTCMonth(), m.getUTCDate()) / 86400000 + 25569;
}

function actualizar(workbook: ExcelScript.Workbook, datos: string): string {
  // ---- 1. Hoja de los comerciales ----
  const hojas = workbook.getWorksheets();
  let hoja: ExcelScript.Worksheet = hojas[0];
  let hallada = false;
  for (let i = 0; i < hojas.length && !hallada; i++) {
    if (texto(hojas[i].getRange("A1").getValue() as string) === COLUMNAS[0]) { hoja = hojas[i]; hallada = true; }
  }
  if (!hallada) { return "ERROR: no encuentro la hoja de los comerciales (cabecera '" + COLUMNAS[0] + "' en A1)."; }

  // ---- 2. Datos nuevos (vienen del script 02_ExportData) ----
  let nuevo: { cab: string[]; filas: (string | number | boolean)[][] };
  try { nuevo = JSON.parse(datos) as { cab: string[]; filas: (string | number | boolean)[][] }; }
  catch (e) { return "ERROR: los datos nuevos no son un JSON valido."; }
  if (!nuevo.cab || !nuevo.filas) { return "ERROR: los datos nuevos no traen 'cab' y 'filas'."; }
  const faltanN = COLUMNAS.filter(c => nuevo.cab.indexOf(c) < 0);
  if (faltanN.length) { return "ERROR: al informe nuevo le faltan columnas: " + faltanN.join(", "); }
  if (nuevo.filas.length < 1) { return "ERROR: el informe nuevo no trae oportunidades. No se ha cambiado nada."; }

  // ---- 3. Guardar comentarios y Real Prob actuales por Opportunity ID ----
  const actual = hoja.getUsedRange().getValues() as (string | number | boolean)[][];
  const cabA = actual[0].map(v => texto(v));
  const iId = cabA.indexOf("Opportunity ID"), iCom = cabA.indexOf(COL_COMENTARIOS), iProb = cabA.indexOf(COL_PROB);
  if (iId < 0 || iCom < 0 || iProb < 0) { return "ERROR: el Excel actual no tiene Opportunity ID / " + COL_COMENTARIOS + " / " + COL_PROB + "."; }
  const iDue = cabA.indexOf(COLUMNAS[0]), iCta = cabA.indexOf("Nombre de la cuenta"), iNom = cabA.indexOf("Nombre de la oportunidad");
  const mapa: { [id: string]: Previo } = {};
  for (let r = 1; r < actual.length; r++) {
    const id = texto(actual[r][iId]);
    if (id === "") { continue; }
    mapa[id] = { com: actual[r][iCom], prob: texto(actual[r][iProb]), dueno: texto(actual[r][iDue]),
      cuenta: texto(actual[r][iCta]), nombre: texto(actual[r][iNom]) };
  }
  const conDatos = Object.keys(mapa).filter(id => texto(mapa[id].com) !== "" || mapa[id].prob !== "").length;

  // ---- 4. Vaciar la hoja y escribir el informe nuevo (sin las 2 columnas de los comerciales) ----
  if (hoja.getProtection().getProtected()) { hoja.getProtection().unprotect(); }
  const af = hoja.getAutoFilter();
  if (af.getEnabled()) { af.remove(); }
  hoja.getFreezePanes().unfreeze();
  hoja.getRange().clear(ExcelScript.ClearApplyTo.all);
  const sel = nuevo.cab.map((c, i) => COLUMNAS.indexOf(c) >= 0 ? i : -1).filter(i => i >= 0);
  const valores: (string | number | boolean)[][] = [sel.map(i => nuevo.cab[i])];
  nuevo.filas.forEach(f => valores.push(sel.map(i => f[i] === null || f[i] === undefined ? "" : f[i])));
  hoja.getRangeByIndexes(0, 0, valores.length, sel.length).setValues(valores);

  // ---- 5. Formato (mismas reglas que 01_FormatReport v0.5) + volcar comentarios ----
  const res = formatear(hoja, mapa);
  if (res.indexOf("ERROR") === 0) { return res; }

  // ---- 6. Oportunidades que ya no salen en el informe: se guardan en otra hoja ----
  const idsNuevos: string[] = nuevo.filas.map(f => texto(f[nuevo.cab.indexOf("Opportunity ID")]));
  const salen = Object.keys(mapa).filter(id => idsNuevos.indexOf(id) < 0);
  const nombreSal = "Fuera del informe";
  let hs = workbook.getWorksheet(nombreSal);
  if (!hs) {
    hs = workbook.addWorksheet(nombreSal);
    hs.getRange("A1:G1").setValues([["Opportunity ID", "Propietario", "Cliente", "Oportunidad", COL_COMENTARIOS, COL_PROB, "Salio del informe el"]]);
    hs.getRange("A1:G1").getFormat().getFont().setBold(true);
    hs.getRange("A1:G1").getFormat().getFill().setColor(COLOR_CABECERA);
  }
  const yaListados = (hs.getUsedRange().getValues() as (string | number | boolean)[][]).map(f => texto(f[0]));
  const fecha = hoyMadridSerie();   // v0.2: numero de serie, no texto
  const filasSal = salen.filter(id => yaListados.indexOf(id) < 0)
    .map(id => [id, mapa[id].dueno, mapa[id].cuenta, mapa[id].nombre, mapa[id].com, mapa[id].prob, fecha]);
  if (filasSal.length) {
    hs.getRangeByIndexes(yaListados.length, 0, filasSal.length, 7).setValues(filasSal);
    hs.getRangeByIndexes(yaListados.length, 6, filasSal.length, 1).setNumberFormat("dd/mm/yyyy");
    hs.getRange("A:G").getFormat().autofitColumns();
  }
  hoja.activate();

  const nuevas = idsNuevos.filter(id => !mapa[id]).length;
  return "OK 04_UpdateMonthlyFile v0.2: " + idsNuevos.length + " oportunidades en el informe nuevo (" + nuevas + " nuevas). " +
    "Comentarios/Real Prob conservados: " + conDatos + " antes, " + Object.keys(mapa).filter(id => idsNuevos.indexOf(id) >= 0 &&
      (texto(mapa[id].com) !== "" || mapa[id].prob !== "")).length + " siguen en el informe. " +
    "Ya no salen en el informe: " + salen.length + " (copiadas a la hoja '" + nombreSal + "': " + filasSal.length + " nuevas). " + res;
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}

function formatear(hoja: ExcelScript.Worksheet, mapa: { [id: string]: Previo }): string {
  let usado = hoja.getUsedRange();
  if (!usado || usado.getAddress().split("!")[1].split(":")[0] !== "A1") {
    return "ERROR: la tabla no empieza en A1 despues de normalizar. Revisa el archivo.";
  }
  // Renombrar alias de cabecera (p. ej. "Etapa de la oportunidad" -> "Etapa")
  const filaCab = usado.getRow(0);
  const cabOrig = (filaCab.getValues()[0] as (string | number | boolean)[]).map(v => texto(v));
  const cabNorm = cabOrig.map(v => ALIAS[v] ? ALIAS[v] : v);
  if (cabNorm.join("|") !== cabOrig.join("|")) { filaCab.setValues([cabNorm]); }

  const cab = cabNorm;
  if (cab.indexOf(COL_COMENTARIOS) >= 0 || cab.indexOf(COL_PROB) >= 0) {
    return "ERROR: el archivo ya tiene las columnas " + COL_COMENTARIOS + "/" + COL_PROB + ". Usa un export nuevo.";
  }
  const faltan = COLUMNAS.filter(c => cab.indexOf(c) < 0);
  if (faltan.length > 0) {
    return "ERROR: faltan columnas del informe: " + faltan.join(", ") +
      ". Cabecera recibida: " + cab.filter(c => c !== "").join(" | ");
  }

  // ---------- 2. Eliminar columnas extra ----------
  const eliminadas: string[] = [];
  for (let i = cab.length - 1; i >= 0; i--) {
    if (COLUMNAS.indexOf(cab[i]) < 0) {
      eliminadas.push(cab[i] === "" ? "(sin titulo)" : cab[i]);
      usado.getColumn(i).getEntireColumn().delete(ExcelScript.DeleteShiftDirection.left);
    }
  }
  CAB = (hoja.getUsedRange().getValues()[0] as (string | number | boolean)[]).map(v => texto(v));
  if (CAB.length !== N) {
    return "ERROR: tras limpiar quedan " + CAB.length + " columnas y se esperaban " + N + ". Cabecera: " + CAB.join(" | ");
  }

  // ---------- 3. Rango de datos ----------
  const colA = hoja.getUsedRange().getColumn(CAB.indexOf(COLUMNAS[0])).getValues();
  let ultima = 1;
  for (let r = 1; r < colA.length; r++) { if (texto(colA[r][0]) !== "") { ultima = r + 1; } }
  const n = ultima - 1;
  if (n < 1) { return "ERROR: el informe no tiene filas de datos."; }

  // ---------- 4. Fechas: texto d/m/aaaa -> fecha ----------
  let convertidas = 0, raras = 0;
  COLS_FECHA.forEach(nombre => {
    const L = col(nombre);
    const r = hoja.getRange(L + "2:" + L + ultima);
    const vals = r.getValues();
    for (let i = 0; i < vals.length; i++) {
      const v = vals[i][0];
      if (typeof v === "string" && v.trim() !== "") {
        const m = v.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        if (m) {
          vals[i][0] = Date.UTC(+m[3], +m[2] - 1, +m[1]) / 86400000 + 25569;
          convertidas++;
        } else { raras++; }
      }
    }
    r.setValues(vals);
  });

  // ---------- 5. Columnas nuevas y orden ----------
  hoja.getRange(L_COM + "1:" + L_PROB + "1").setValues([[COL_COMENTARIOS, COL_PROB]]);
  const tabla = hoja.getRange("A1:" + L_PROB + ultima);
  tabla.getSort().apply([{ key: CAB.indexOf(COLUMNAS[0]), ascending: true }], false, true);
  // Volcar comentarios y Real Prob guardados, por Opportunity ID
  const LI = col("Opportunity ID");
  const ids = hoja.getRange(LI + "2:" + LI + ultima).getValues();
  const volcado: (string | number | boolean)[][] = (ids as (string | number | boolean)[][]).map(f => {
    const p = mapa[texto(f[0])];
    return p ? [p.com, p.prob] : ["", ""];
  });
  hoja.getRange(L_COM + "2:" + L_PROB + ultima).setValues(volcado);

  // ---------- 6. Formatos ----------
  const cabecera = hoja.getRange("A1:" + L_PROB + "1");
  cabecera.getFormat().getFill().setColor(COLOR_CABECERA);
  cabecera.getFormat().getFont().setBold(true);
  cabecera.getFormat().getFont().setColor("#000000");
  cabecera.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  cabecera.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
  cabecera.getFormat().setWrapText(true);
  cabecera.getFormat().setRowHeight(30);

  const LE = col("EMV (convertido)"), LV = col("FCV (convertido)");
  [LE, LV].forEach(L => hoja.getRange(L + "2:" + L + ultima).setNumberFormat("#,##0"));
  COLS_FECHA.forEach(nombre => { const L = col(nombre); hoja.getRange(L + "2:" + L + ultima).setNumberFormat("dd/mm/yyyy"); });
  [col("Service Term (months)"), col("Total Power (kW)"), col("Fecha de creación"), col("Quote Presented Date"), L_PROB].forEach(c =>
    hoja.getRange(c + "2:" + c + ultima).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center));
  hoja.getRange(L_COM + "2:" + L_COM + ultima).getFormat().setWrapText(true);

  hoja.getRange("A:" + L_ULTIMA).getFormat().autofitColumns();
  for (let c = 0; c < N; c++) {
    const f = hoja.getRange("A1:" + L_ULTIMA + "1").getColumn(c).getFormat();
    f.setColumnWidth(f.getColumnWidth() + 18);
  }
  hoja.getRange(L_COM + ":" + L_COM).getFormat().setColumnWidth(280);
  hoja.getRange(L_PROB + ":" + L_PROB).getFormat().setColumnWidth(60);

  // ---------- 7. Desplegable A/M/B ----------
  const rProb = hoja.getRange(L_PROB + "2:" + L_PROB + ultima);
  rProb.getDataValidation().clear();
  rProb.getDataValidation().setRule({ list: { inCellDropDown: true, source: "A,M,B" } });
  rProb.getDataValidation().setErrorAlert({
    showAlert: true, style: ExcelScript.DataValidationAlertStyle.stop,
    title: COL_PROB, message: "Valores permitidos: A (alta), M (media), B (baja)."
  });

  // ---------- 8. Color de fila segun Real Prob ----------
  const rDatos = hoja.getRange("A2:" + L_PROB + ultima);
  rDatos.clearAllConditionalFormats();
  COLORES.forEach(([valor, relleno, textoColor]) => {
    const cf = rDatos.addConditionalFormat(ExcelScript.ConditionalFormatType.custom).getCustom();
    cf.getRule().setFormula('=$' + L_PROB + '2="' + valor + '"');
    cf.getFormat().getFill().setColor(relleno);
    cf.getFormat().getFont().setColor(textoColor);
  });

  // ---------- 9. Inmovilizar, filtro y proteccion ----------
  hoja.getFreezePanes().unfreeze();
  hoja.getFreezePanes().freezeAt(hoja.getRange(INMOVILIZAR_HASTA));
  hoja.getAutoFilter().apply(tabla);
  hoja.getRange(L_COM + "2:" + L_PROB + ultima).getFormat().getProtection().setLocked(false);
  hoja.getProtection().protect({
    allowAutoFilter: true, allowFormatColumns: true, allowFormatRows: true,
    allowInsertRows: false, allowDeleteRows: false, allowInsertColumns: false, allowDeleteColumns: false,
    allowSort: false, allowEditObjects: false
  });

  // ---------- 10. Resumen ----------
  const duenos: string[] = [];
  (hoja.getRange(col(COLUMNAS[0]) + "2:" + col(COLUMNAS[0]) + ultima).getValues()).forEach(f => {
    const d = texto(f[0]); if (duenos.indexOf(d) < 0) { duenos.push(d); }
  });
  return "Formato: " + n + " oportunidades, " + duenos.length + " comerciales. " +
    "Columnas eliminadas: " + (eliminadas.length ? eliminadas.join(", ") : "ninguna") + ". " +
    "Fechas convertidas: " + convertidas + (raras ? " (AVISO: " + raras + " fechas con formato no reconocido)" : "") + ". " +
    "Orden: " + CAB.join(" | ");
}
