/**
 * 01_FormatReport  v0.5  (25/11/2026)
 *   v0.5: el informe de origen incorpora «Quote Presented Date». Ahora son 14 columnas.
 *         El orden de las columnas ya NO es fijo: se respeta el orden del informe y las letras se
 *         calculan a partir de la cabecera real. Solo se eliminan columnas que no estan en COLUMNAS.
 *         Las dos fechas (creacion y Quote Presented Date) se convierten a fecha real.
 *   v0.4: el informe incluye la columna "Etapa" despues de "Service Term (months)" (cambio en el informe de origen).
 *         Ahora son 13 columnas; comentarios y probabilidad pasan a N y O.
 *         Las letras de columna se calculan a partir de la lista COLUMNAS (no van fijas en el codigo).
 *         Acepta como titulo de Etapa: "Etapa", "Etapa de la oportunidad", "Fase", "Stage" (se renombra a "Etapa").
 *   v0.3: acepta el adjunto de la suscripcion de Salesforce ("Informe con formato" .xlsx):
 *         busca la cabecera, deshace celdas combinadas, borra titulo/filtros, totales y columnas vacias.
 *   v0.2: resumen y errores en la Salida del editor; cabecera en negro; columnas algo mas anchas.
 *   v0.1: primera version (09/11/2026).
 * Autor: Marcel Dias · github.com/madipit
 *
 * Que hace: da al informe SF "Open Opps - Comment Updates" el formato acordado con el responsable comercial
 * para enviarlo a los comerciales: valida columnas, elimina extras, convierte fechas, ordena por propietario,
 * anade "Account Manager Comments" y "Real Prob", desplegable A/M/B con color de fila,
 * inmoviliza fila 1 y columnas A-C y protege la hoja dejando editables solo comentarios y probabilidad.
 *
 * Uso: Excel (web) > Automatizar > este script > Ejecutar, o desde Power Automate ("Ejecutar script").
 * Sin conexiones ni credenciales: solo modifica el libro abierto. Proteccion sin contrasena.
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

function main(workbook: ExcelScript.Workbook): string {
  const r = formatear(workbook);
  console.log(r);
  return r;
}

function texto(v: string | number | boolean): string {
  return (v === null || v === undefined) ? "" : String(v).trim();
}

// ---------- 0. Normalizar el adjunto de la suscripcion ----------
function normalizar(hoja: ExcelScript.Worksheet): string {
  const usado = hoja.getUsedRange();
  if (!usado) { return "ERROR: la hoja esta vacia."; }
  const ultimaCelda = usado.getLastCell().getAddress().split("!")[1];
  const completo = hoja.getRange("A1:" + ultimaCelda);
  const valores = completo.getValues() as (string | number | boolean)[][];

  let filaCab = -1, colDueno = -1;
  const limite = Math.min(valores.length, FILAS_BUSQUEDA_CABECERA);
  for (let r = 0; r < limite && filaCab < 0; r++) {
    for (let c = 0; c < valores[r].length; c++) {
      if (texto(valores[r][c]) === COLUMNAS[0]) { filaCab = r; colDueno = c; break; }
    }
  }
  if (filaCab < 0) {
    return "ERROR: no encuentro la cabecera '" + COLUMNAS[0] + "'. Revisa que el archivo es el informe Open Opps.";
  }
  if (filaCab === 0 && colDueno === 0) { return ""; }

  let ultimaDatos = filaCab;
  for (let r = filaCab + 1; r < valores.length; r++) {
    const d = texto(valores[r][colDueno]);
    if (d === "" || d === "Total") { break; }
    ultimaDatos = r;
  }
  if (ultimaDatos === filaCab) { return "ERROR: el informe no tiene filas de datos."; }

  completo.unmerge();
  if (ultimaDatos + 1 < valores.length) {
    hoja.getRange((ultimaDatos + 2) + ":" + valores.length).delete(ExcelScript.DeleteShiftDirection.up);
  }
  if (filaCab > 0) {
    hoja.getRange("1:" + filaCab).delete(ExcelScript.DeleteShiftDirection.up);
  }
  const cab = valores[filaCab];
  const nDatos = ultimaDatos - filaCab;
  for (let c = cab.length - 1; c >= 0; c--) {
    if (texto(cab[c]) !== "") { continue; }
    const columna = hoja.getRangeByIndexes(0, c, nDatos + 1, 1).getValues();
    if (columna.some(f => texto(f[0]) !== "")) {
      return "ERROR: hay una columna sin titulo con datos (columna " + (c + 1) + "). Revisa el informe.";
    }
    hoja.getRangeByIndexes(0, c, 1, 1).getEntireColumn().delete(ExcelScript.DeleteShiftDirection.left);
  }
  return "";
}

function formatear(workbook: ExcelScript.Workbook): string {
  const hoja = workbook.getWorksheets()[0];
  hoja.activate();

  // ---------- 1. Validacion ----------
  if (hoja.getProtection().getProtected()) {
    return "ERROR: la hoja ya esta protegida (archivo ya formateado). Usa un export nuevo de Salesforce.";
  }
  const errNorm = normalizar(hoja);
  if (errNorm !== "") { return errNorm; }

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
  return "OK v0.5: " + n + " oportunidades, " + duenos.length + " comerciales. " +
    "Columnas eliminadas: " + (eliminadas.length ? eliminadas.join(", ") : "ninguna") + ". " +
    "Fechas convertidas: " + convertidas + (raras ? " (AVISO: " + raras + " fechas con formato no reconocido)" : "") + ". " +
    "Orden: " + CAB.join(" | ");
}
