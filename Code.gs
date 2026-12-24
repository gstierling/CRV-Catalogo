/**
 * Catálogo de Navidad CicloRecreoVía — backend
 * Hojas: "Stock" (ID, Artículo, Inicial, Restantes) y "Registros".
 * Planilla: https://docs.google.com/spreadsheets/d/1SjbJDVQroempihbDDyfKf_iuA00mGvqt3NH6aJDZ9pM/edit
 */
const SHEET_ID = "1SjbJDVQroempihbDDyfKf_iuA00mGvqt3NH6aJDZ9pM";

const ARTICULOS = [[1, "GUANTE BEST DEDOS CORTOS TALLA S FUCSIA/NEGRO", 3], [2, "GUANTE BEST DEDOS CORTOS TALLA S BLACK MEN", 3], [3, "GUANTE BEST DEDOS CORTOS TALLA S GREN MEN", 3], [4, "GUANTE BEST DEDOS CORTOS TALLA M FUCSIA/NEGRO", 3], [5, "GUANTE BEST DEDOS CORTOS TALLA M RED MOD 1", 3], [6, "GUANTE BEST DEDOS CORTOS TALLA M RED MOD 2", 3], [7, "GUANTE BEST DEDOS CORTOS TALLA M GREY MEN", 3], [8, "GUANTE BEST DEDOS CORTOS TALLA M BLACK MEN MOD1", 3], [9, "GUANTE BEST DEDOS CORTOS TALLA M BLACK MEN MOD 2", 3], [10, "GUANTE BEST DEDOS CORTOS TALLA M GREN MEN", 3], [11, "GUANTE BEST DEDOS CORTOS TALLA L BLACK MEN", 3], [12, "GUANTE BEST DEDOS CORTOS TALLA 10 PURPLE KIDS", 3], [13, "GUANTE BEST DEDOS CORTOS TALLA 10 BLUE KIDS", 3], [14, "GUANTE BEST DEDOS CORTOS TALLA 10 PINK KIDS", 3], [15, "GUANTE BEST DEDOS CORTOS TALLA 10 AZULINO KIDS", 3], [16, "GUANTE BEST DEDOS CORTOS TALLA 8 BLUE KIDS", 3], [17, "GUANTE BEST DEDOS CORTOS TALLA 8 PURPLE KIDS", 3], [18, "GUANTE BEST DEDOS CORTOS TALLA 8 GREN KIDS", 3], [19, "GUANTE BEST DEDOS CORTOS TALLA 8 RED KIDS", 3], [20, "GUANTE BEST DEDOS CORTOS TALLA 8 PINK KIDS", 3], [21, "HERRAMIENTA PLEGABLE SUPER B 7 EN 1 PORTATIL", 3], [22, "HERRAMIENTA PRO TOOL Y WRENCH HEX 2/2", 2], [23, "HERRAMIENTA MULTIPLE 24 EN 1 SUPER B", 1], [24, "HERRRAMIENTA PLEGABLE SUPER B 7 EN 1 GRIS", 2], [25, "HERRAMIENTA PLEGABLE SUPER B 7 EN 1 NARANJO", 2], [26, "HERRAMIENTA PLEGABLE SUPER B 7 EN 1 NEGRA", 2], [27, "PROTECTOR GRIP MANILLA RUTA SHIMANO OTIO PREMIUM", 3], [28, "LUBRICANTE SECO CHEPARK 150ML", 1], [29, "CANDADO ULOCK HANDYWAY MOD UL802", 2], [30, "BOMBIN BETO SP003AG PARA SUSPENSIÓN ALUMINIO MANÓMETRO", 2], [31, "LUZ TRASERA SELLE ROYA BLINKING LIGHT", 3], [32, "LLAVERO ALLEN SUPER B PORTATIL 10 EN 1", 3], [33, "LUZ LED TRASERA FLASHER AUTOMATICA IMAN", 2], [34, "BOMBIN BETO MANÓMETRO", 4], [35, "HERRAMIENTA PLEGABLE SUPER B 6 EN 1", 7], [36, "MINI MOCHILA QUECHUA", 1], [37, "ECOLOGÍA PARA EL NUEVO MILENIO", 1], [38, "EL CHILE QUE QUEREMOS", 1], [39, "PEQUEÑAS GRANDES IDEAS: NEGOCIOS", 1], [40, "CÓMO CAMBIAR EL MUNDO", 1], [41, "BANDANA DE SENDERISMO", 8], [42, "JOCKEY ADULTO", 5], [43, "MOCHILA SENDERISMO 10L", 6]];

function hojas_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let rg = ss.getSheetByName("Registros");
  if (!rg) {
    rg = ss.insertSheet("Registros");
    rg.appendRow(["Fecha", "ID artículo", "Artículo", "Nombre", "Apellido", "Cargo", "Circuito y/o ciudad"]);
    rg.setFrozenRows(1);
    rg.getRange("A1:G1").setFontWeight("bold");
  }
  if (rg.getRange("G1").getValue() === "") rg.getRange("G1").setValue("Circuito y/o ciudad").setFontWeight("bold");
  let st = ss.getSheetByName("Stock");
  if (!st) {
    st = ss.insertSheet("Stock");
    st.appendRow(["ID", "Artículo", "Inicial", "Restantes"]);
    st.setFrozenRows(1);
    st.getRange("A1:D1").setFontWeight("bold");
  }
  // Agrega a "Stock" los artículos nuevos que aún no estén (no toca los existentes)
  const idsHoja = st.getRange(1, 1, st.getLastRow(), 1).getValues().map(r => Number(r[0]));
  ARTICULOS.filter(a => !idsHoja.includes(a[0])).forEach(a => st.appendRow([a[0], a[1], a[2], ""]));
  return { st, rg };
}

/** Deja los nombres de la hoja "Stock" iguales a los del catálogo */
function actualizarNombres_(st) {
  const vs = st.getDataRange().getValues();
  for (let i = 1; i < vs.length; i++) {
    const art = ARTICULOS.find(a => a[0] === Number(vs[i][0]));
    if (art && vs[i][1] !== art[1]) st.getRange(i + 1, 2).setValue(art[1]);
  }
}

/** "Restantes" = Inicial − registros de ese artículo (fórmula: si se borra un registro, el stock vuelve solo) */
function formulasStock_(st) {
  const n = st.getLastRow();
  if (n < 2) return;
  const f = [];
  for (let r = 2; r <= n; r++) f.push(["=IF(A" + r + "=\"\",\"\",C" + r + "-COUNTIF(Registros!B:B,A" + r + "))"]);
  st.getRange(2, 4, n - 1, 1).setFormulas(f);
}

const PANEL_ID = "161Qa2RyqmHrlpdvmgpKxKWZBoAhh6Eh6rkkfXLJFStg";
const URL_APP = "https://gstierling.github.io/CRV-Catalogo/";

/** Ejecutar una vez desde el editor: crea las hojas y agrega el enlace al Panel */
function configurar() {
  const { st } = hojas_();
  formulasStock_(st);
  actualizarNombres_(st);
  agregarAlPanel_();
}

/** Agrega el enlace de la app al final del Panel (columna D), sin duplicarlo */
function agregarAlPanel_() {
  const sh = SpreadsheetApp.openById(PANEL_ID).getSheets()[0];
  const vs = sh.getDataRange().getValues();
  if (vs.some(r => String(r[3]).trim() === URL_APP)) return;
  const ids = vs.slice(1).map(r => Number(r[0])).filter(n => !isNaN(n) && n > 0);
  const id = ids.length ? Math.max.apply(null, ids) + 1 : vs.length;
  sh.appendRow([id, "", "Catálogo de Navidad CicloRecreoVía", URL_APP]);
}

function estado_(st, rg) {
  const filasReg = rg.getDataRange().getValues().slice(1).filter(r => r[0] !== "" || r[1] !== "");
  const usados = {};
  filasReg.forEach(r => { const id = Number(r[1]); usados[id] = (usados[id] || 0) + 1; });
  const stocks = {}, iniciales = {};
  st.getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] === "") return;
    const id = Number(r[0]), ini = Number(r[2]) || 0;
    iniciales[id] = ini;
    stocks[id] = Math.max(0, ini - (usados[id] || 0));
  });
  const tz = Session.getScriptTimeZone();
  const registros = filasReg.map(r => ({
    fecha: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "dd-MM-yyyy HH:mm:ss") : String(r[0]),
    articuloId: r[1], articulo: r[2], nombre: r[3], apellido: r[4], cargo: r[5], circuito: r[6]
  })).reverse();
  return { stocks, iniciales, registros };
}

function json_(o, cb) {
  const t = JSON.stringify(o);
  if (cb) return ContentService.createTextOutput(cb + "(" + t + ")").setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const { st, rg } = hojas_();
  return json_(Object.assign({ ok: true }, estado_(st, rg)), e && e.parameter && e.parameter.callback);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const { st, rg } = hojas_();
    const est = estado_(st, rg);
    const id = Number(d.articuloId);
    if (!(id in est.stocks)) return json_({ ok: false, motivo: "Artículo no encontrado" });
    if (est.stocks[id] <= 0) return json_(Object.assign({ ok: false, motivo: "agotado" }, est));
    const fila = st.getDataRange().getValues().find((r, i) => i > 0 && Number(r[0]) === id);
    rg.appendRow([new Date(), id, fila[1], d.nombre, d.apellido, d.cargo, d.circuito || ""]);
    formulasStock_(st);
    SpreadsheetApp.flush();
    return json_(Object.assign({ ok: true }, estado_(st, rg)));
  } catch (err) {
    return json_({ ok: false, motivo: String(err) });
  } finally {
    lock.releaseLock();
  }
}
