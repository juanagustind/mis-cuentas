/**
 * API de "Mis cuentas": recibe GASTOS e INGRESOS desde la app del celular
 * y los escribe en la planilla "GASTOS PERSONALES".
 * Solo responde si la app manda la CLAVE correcta.
 */

const CLAVE = '__CLAVE__';
const ID_PLANILLA = '1UGIsliLJv6PZFg4oh5yhxw254TFkgDBgXxc7No4ThNs';
const HOJA_GASTOS = 'GASTOS MENSUALES';
const HOJA_INGRESOS = 'INGRESOS';
const HOJA_CONFIG = 'CONFIG';
const FILA_INICIO = 5; // primera fila de datos (encabezados en la fila 4)

/* ---------- Entradas web ---------- */

function doGet(e) {
  return responder_(() => {
    const p = (e && e.parameter) || {};
    chequearClave_(p.k);
    if (p.a === 'listas') return listas_();
    if (p.a === 'ultimos') return ultimos_();
    if (p.a === 'pdf') return pdf_(String(p.hojas || ''), String(p.mes || ''));
    if (p.a === 'diag') return diagnostico_();
    if (p.a === 'fixfechas') return corregirFechas_(p.aplicar === 'si');
    if (p.a === 'caja') return cajaDatos_();
    if (p.a === 'cajaSetup') return cajaSetup_();
    if (p.a === 'cajaPdf') return cajaPdf_(String(p.obra || ''));
    throw new Error('Acción desconocida');
  });
}

function doPost(e) {
  return responder_(() => {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    chequearClave_(body.k);
    if (body.a === 'gasto') return guardarGasto_(body.d || {});
    if (body.a === 'ingreso') return guardarIngreso_(body.d || {});
    if (body.a === 'caja') return cajaGuardar_(body.d || {});
    if (body.a === 'reparar') return reparar_(body.d || {});
    throw new Error('Acción desconocida');
  });
}

function responder_(fn) {
  let out;
  try { out = { ok: true, data: fn() }; }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function chequearClave_(k) {
  if (k !== CLAVE) throw new Error('Clave incorrecta');
}

/* ---------- Listas para los desplegables (se leen de CONFIG) ---------- */

function listas_() {
  const sh = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName(HOJA_CONFIG);
  const last = Math.max(sh.getLastRow(), FILA_INICIO);
  const n = last - FILA_INICIO + 1;
  const col = (c, w) => sh.getRange(FILA_INICIO, c, n, w || 1).getValues()
    .filter(r => String(r[0]).trim() !== '');

  return {
    medios: col(1, 2).map(r => ({ nombre: String(r[0]).trim(), tipo: String(r[1]) })),
    categorias: col(5).map(r => String(r[0]).trim()),
    formas: col(7, 2).map(r => ({ nombre: String(r[0]).trim(), moneda: String(r[1]) })),
    obras: col(10, 3).filter(r => r[2] !== 'Terminada').map(r => String(r[0]).trim()),
    cuentas: col(17, 2).map(r => ({ nombre: String(r[0]).trim(), moneda: String(r[1]) })),
    ultimos: ultimos_()
  };
}

/* ---------- Guardar ---------- */

function guardarGasto_(d) {
  validar_(d, ['fecha', 'concepto', 'categoria', 'medio', 'monto']);
  const cuotas = Math.max(1, parseInt(d.cuotas, 10) || 1);
  conLock_(() => {
    const sh = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName(HOJA_GASTOS);
    const r = filaLibre_(sh, 11, 7); // tabla A:K, fórmula en G (VALOR CUOTA)
    sh.getRange(r, 1, 1, 6).setValues([[fechaLocal_(d.fecha), String(d.concepto).trim().toUpperCase(),
      d.categoria, d.medio, Number(d.monto), cuotas]]);
  });
  return ultimos_();
}

function guardarIngreso_(d) {
  validar_(d, ['fecha', 'obra', 'forma', 'destino', 'monto']);
  conLock_(() => {
    const sh = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName(HOJA_INGRESOS);
    const r = filaLibre_(sh, 7, 5); // tabla A:G, fórmula en E (MONEDA)
    sh.getRange(r, 1, 1, 4).setValues([[fechaLocal_(d.fecha), String(d.obra).trim(), d.forma, d.destino]]);
    sh.getRange(r, 6, 1, 2).setValues([[Number(d.monto), d.ahorro === 'SI' ? 'SI' : 'NO']]);
  });
  return ultimos_();
}

/* ---------- Últimos movimientos ---------- */

function ultimos_() {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  const leer = (nombre, ancho) => {
    const sh = ss.getSheetByName(nombre);
    const n = Math.max(sh.getLastRow() - FILA_INICIO + 1, 1);
    return sh.getRange(FILA_INICIO, 1, n, ancho).getValues()
      .filter(r => r[0] instanceof Date && String(r[1]).trim() !== '');
  };
  const tz = ss.getSpreadsheetTimeZone();
  const f = d => Utilities.formatDate(d, tz, 'dd/MM');

  const gastos = leer(HOJA_GASTOS, 6)
    .sort((a, b) => b[0] - a[0]).slice(0, 8)
    .map(r => ({ fecha: f(r[0]), texto: String(r[1]), sub: r[2] + ' · ' + r[3] + (r[5] > 1 ? ' · ' + r[5] + ' cuotas' : ''), monto: Number(r[4]) || 0, moneda: 'ARS' }));
  const ingresos = leer(HOJA_INGRESOS, 7)
    .sort((a, b) => b[0] - a[0]).slice(0, 8)
    .map(r => ({ fecha: f(r[0]), texto: String(r[1]), sub: r[2] + ' → ' + r[3], monto: Number(r[5]) || 0, moneda: r[4] || 'ARS' }));
  return { gastos, ingresos };
}

/* ---------- Reportes en PDF ---------- */

// Hojas que se pueden pedir desde la app (en este orden salen en el PDF)
const HOJAS_REPORTE = ['MES ACTIVO', 'RESUMEN MENSUAL', 'GASTOS MENSUALES', 'INGRESOS',
  'TARJETAS', 'FIJOS', 'AHORROS', 'CAMBIOS'];

/**
 * Arma un PDF con las hojas pedidas para el mes elegido (yyyy-mm).
 * Trabaja sobre una COPIA temporal de la planilla (así no toca la original),
 * pone el mes en MES ACTIVO, oculta las hojas no pedidas, exporta y borra la copia.
 */
function pdf_(hojasCsv, mes) {
  const pedidas = hojasCsv.split(',').map(s => s.trim()).filter(h => HOJAS_REPORTE.includes(h));
  if (!pedidas.length) throw new Error('Elegí al menos una hoja');
  const m = mes.match(/^(\d{4})-(\d{2})$/);
  if (!m) throw new Error('Mes inválido');
  const primerDia = new Date(Number(m[1]), Number(m[2]) - 1, 1);

  const copia = DriveApp.getFileById(ID_PLANILLA).makeCopy('tmp reporte ' + mes + ' ' + Date.now());
  try {
    const ss = SpreadsheetApp.openById(copia.getId());
    const activo = ss.getSheetByName('MES ACTIVO');
    if (activo) activo.getRange('B3').setValue(primerDia);
    // primero mostrar las pedidas (no se puede ocultar la última visible)
    pedidas.forEach(n => { const sh = ss.getSheetByName(n); if (sh) sh.showSheet(); });
    ss.getSheets().forEach(sh => { if (!pedidas.includes(sh.getName())) sh.hideSheet(); });
    // ordenar las pedidas como en HOJAS_REPORTE
    pedidas.forEach((n, i) => { const sh = ss.getSheetByName(n); if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); } });
    SpreadsheetApp.flush();

    const url = 'https://docs.google.com/spreadsheets/d/' + copia.getId() + '/export?' + [
      'format=pdf', 'size=A4', 'portrait=false', 'fitw=true', 'scale=2',
      'gridlines=false', 'printtitle=true', 'sheetnames=true', 'pagenum=CENTER',
      'top_margin=0.4', 'bottom_margin=0.4', 'left_margin=0.4', 'right_margin=0.4',
      'horizontal_alignment=CENTER', 'fzr=true'
    ].join('&');
    const resp = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) throw new Error('Google no pudo generar el PDF (' + resp.getResponseCode() + ')');
    const meses = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
    return {
      nombre: 'Gastos personales ' + meses[primerDia.getMonth()] + '-' + primerDia.getFullYear() + '.pdf',
      base64: Utilities.base64Encode(resp.getBlob().getBytes())
    };
  } finally {
    copia.setTrashed(true);
  }
}

/**
 * Correr UNA vez desde el editor (Ejecutar) para dar los permisos nuevos
 * que necesitan los reportes en PDF (copiar la planilla y exportarla).
 */
function autorizar() {
  DriveApp.getFileById(ID_PLANILLA).getName();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  ScriptApp.getOAuthToken();
}

/* ---------- Ayudantes ---------- */

function conLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); SpreadsheetApp.flush(); }
  finally { lock.releaseLock(); }
}

/**
 * Primera fila vacía dentro de la tabla (A y B vacías y con la fórmula de la
 * tabla en colFormula). Si la tabla está llena, inserta una fila DENTRO de la
 * tabla (para que los totales la tomen) y le copia las fórmulas.
 */
function filaLibre_(sh, anchoTabla, colFormula) {
  const n = sh.getMaxRows() - FILA_INICIO + 1;
  const ab = sh.getRange(FILA_INICIO, 1, n, 2).getValues();
  const forms = sh.getRange(FILA_INICIO, colFormula, n, 1).getFormulas();

  let ultima = -1;
  for (let i = 0; i < n; i++) {
    if (!forms[i][0]) continue;
    ultima = i;
    if (String(ab[i][0]) === '' && String(ab[i][1]) === '') return FILA_INICIO + i;
  }
  if (ultima < 0) throw new Error('No encontré la tabla en ' + sh.getName());

  const rUlt = FILA_INICIO + ultima;
  sh.getRange(rUlt, 1, 1, anchoTabla).insertCells(SpreadsheetApp.Dimension.ROWS);
  const origen = sh.getRange(rUlt + 1, 1, 1, anchoTabla);
  origen.getFormulas()[0].forEach((fx, j) => { if (fx) sh.getRange(rUlt, j + 1).setFormula(fx); });
  origen.copyTo(sh.getRange(rUlt, 1, 1, anchoTabla), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  return rUlt;
}

function fechaLocal_(iso) {
  const p = String(iso).split('-').map(Number); // yyyy-mm-dd
  if (p.length !== 3 || p.some(isNaN)) throw new Error('Fecha inválida');
  // al mediodía: así ninguna diferencia de huso horario la corre de día
  return new Date(p[0], p[1] - 1, p[2], 12, 0, 0);
}

function validar_(d, campos) {
  campos.forEach(c => {
    if (d[c] === undefined || d[c] === null || String(d[c]).trim() === '') throw new Error('Falta: ' + c);
  });
  if (!(Number(d.monto) > 0)) throw new Error('El monto tiene que ser mayor a 0');
}

/**
 * OPCIONAL — correr una sola vez desde el editor.
 * Arregla la lista "LISTA FILTRO CATEGORÍA" de CONFIG (columna V), que quedó
 * con #NAME? al pasar de Excel a Google Sheets.
 */
function arreglarListaCategorias() {
  const sh = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName(HOJA_CONFIG);
  sh.getRange('V5:V60').clearContent();
  sh.getRange('V5').setFormula('=VSTACK("TODAS",FILTER(E5:E60,E5:E60<>""),"Sin categoría")');
}

/* =====================================================================
 *  MANTENIMIENTO: diagnóstico de errores y corrección de fechas
 * ===================================================================== */

const ERRORES = ['#NAME?', '#REF!', '#N/A', '#VALUE!', '#DIV/0!', '#ERROR!', '#NUM!', '#NULL!', '#SPILL!'];

function diagnostico_() {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  const out = { tzPlanilla: ss.getSpreadsheetTimeZone(), tzScript: Session.getScriptTimeZone(),
    locale: ss.getSpreadsheetLocale(), hojas: [] };
  ss.getSheets().forEach(sh => {
    const r = sh.getDataRange();
    const notas = r.getNotes(), vis = r.getDisplayValues(), fx = r.getFormulas();
    const h = { hoja: sh.getName(), notas: [], errores: [] };
    for (let i = 0; i < vis.length; i++) for (let j = 0; j < vis[i].length; j++) {
      const a1 = sh.getRange(i + 1, j + 1).getA1Notation();
      if (notas[i][j]) h.notas.push({ celda: a1, nota: notas[i][j], valor: vis[i][j], formula: fx[i][j] });
      if (ERRORES.includes(vis[i][j]) && h.errores.length < 40) h.errores.push({ celda: a1, valor: vis[i][j], formula: fx[i][j] });
    }
    if (h.notas.length || h.errores.length) out.hojas.push(h);
  });
  return out;
}

/** Fechas cargadas desde la app antes del arreglo: quedaron a medianoche del huso del script. */
function corregirFechas_(aplicar) {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  const tzP = ss.getSpreadsheetTimeZone(), tzS = Session.getScriptTimeZone();
  const cambios = [];
  [HOJA_GASTOS, HOJA_INGRESOS].forEach(nombre => {
    const sh = ss.getSheetByName(nombre);
    const n = Math.max(sh.getLastRow() - FILA_INICIO + 1, 1);
    const vals = sh.getRange(FILA_INICIO, 1, n, 2).getValues();
    vals.forEach((r, i) => {
      const v = r[0];
      if (!(v instanceof Date)) return;
      const horaP = Utilities.formatDate(v, tzP, 'HH:mm');
      if (horaP === '00:00' || horaP === '12:00') return;          // carga manual o ya corregida
      if (Utilities.formatDate(v, tzS, 'HH:mm') !== '00:00') return; // no vino de la app vieja
      const bien = Utilities.formatDate(v, tzS, 'yyyy-MM-dd');
      cambios.push({ hoja: nombre, fila: FILA_INICIO + i, concepto: String(r[1]),
        antes: Utilities.formatDate(v, tzP, 'dd/MM/yyyy'), despues: bien.split('-').reverse().join('/') });
      if (aplicar) sh.getRange(FILA_INICIO + i, 1).setValue(fechaLocal_(bien));
    });
  });
  if (aplicar) SpreadsheetApp.flush();
  return { aplicado: aplicar, tzPlanilla: tzP, tzScript: tzS, cambios };
}

/** Arreglos puntuales en la planilla: [{hoja, celda, formula | valor | limpiar}] */
function reparar_(d) {
  const ss = SpreadsheetApp.openById(d.archivo === 'caja' ? cajaId_() : ID_PLANILLA);
  const hechos = [];
  (d.cambios || []).forEach(c => {
    const r = ss.getSheetByName(c.hoja).getRange(c.celda);
    if (c.limpiar) r.clearContent();
    if (c.formula) r.setFormula(c.formula);
    else if (c.valor !== undefined) r.setValue(c.valor);
    if (c.nota !== undefined) r.setNote(c.nota || null);
    hechos.push(c.hoja + '!' + c.celda);
  });
  SpreadsheetApp.flush();
  return { hechos, valores: (d.leer || []).map(x => ({ celda: x, valor: ss.getRange(x).getDisplayValues() })) };
}

/** Fórmulas de OBRAS (se escriben cuando MOVIMIENTOS ya existe). */
function cajaFormulasObras_(ob) {
  const F = [];
  for (let r = 5; r <= 104; r++) F.push([
    '=IF($A' + r + '="","",SUMIFS(MOVIMIENTOS!$J$5:$J,MOVIMIENTOS!$B$5:$B,$A' + r + '))',
    '=IF($A' + r + '="","",SUMIFS(MOVIMIENTOS!$K$5:$K,MOVIMIENTOS!$B$5:$B,$A' + r + '))',
    '=IF($A' + r + '="","",SUMIFS(MOVIMIENTOS!$F$5:$F,MOVIMIENTOS!$B$5:$B,$A' + r + ',MOVIMIENTOS!$C$5:$C,"Gasto"))',
    '=IF($A' + r + '="","",IF(MAXIFS(MOVIMIENTOS!$A$5:$A,MOVIMIENTOS!$B$5:$B,$A' + r + ')=0,"",MAXIFS(MOVIMIENTOS!$A$5:$A,MOVIMIENTOS!$B$5:$B,$A' + r + ')))'
  ]);
  ob.getRange(5, 4, 100, 4).setFormulas(F);
}

/* =====================================================================
 *  CAJA CHICA DE OBRAS  (planilla aparte: "CAJA CHICA OBRAS")
 * ===================================================================== */

const CAJA_TIPOS = ['Ingreso a caja', 'Gasto', 'Recupero desde caja', 'Cobro de deuda al cliente'];
const CAJA_PAGO = ['Caja chica', 'Mi dinero'];
const CAJA_CATS = ['Materiales', 'Mano de obra', 'Fletes', 'Herramientas', 'Combustible / viáticos', 'Comida', 'Trámites', 'Varios'];

function cajaId_() {
  const id = PropertiesService.getScriptProperties().getProperty('CAJA_ID');
  if (!id) throw new Error('La planilla de caja chica todavía no está creada');
  return id;
}

/** Crea la planilla CAJA CHICA OBRAS (una sola vez). */
function cajaSetup_() {
  const props = PropertiesService.getScriptProperties();
  const ya = props.getProperty('CAJA_ID');
  if (ya) return { creada: false, url: SpreadsheetApp.openById(ya).getUrl() };

  const pers = SpreadsheetApp.openById(ID_PLANILLA);
  const ss = SpreadsheetApp.create('CAJA CHICA OBRAS');
  ss.setSpreadsheetTimeZone(pers.getSpreadsheetTimeZone());
  ss.setSpreadsheetLocale('en_US'); // las fórmulas se escriben con comas; al final pasa a español
  const AZUL = '#2d4a6b', GRIS = '#77736b';

  const titulo = (sh, t, sub) => {
    sh.getRange('A1').setValue(t).setFontSize(16).setFontWeight('bold');
    sh.getRange('A2').setValue(sub).setFontColor(GRIS).setFontStyle('italic');
  };
  const encabezado = (sh, fila, textos) => sh.getRange(fila, 1, 1, textos.length).setValues([textos])
    .setBackground(AZUL).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');

  // CONFIG
  const cfg = ss.getSheets()[0].setName('CONFIG');
  titulo(cfg, 'Configuración', 'Listas de los desplegables. Agregá ítems en la primera fila vacía de cada columna.');
  encabezado(cfg, 4, ['TIPOS DE MOVIMIENTO', '', 'PAGADO CON', '', 'CATEGORÍAS DE GASTO']);
  cfg.getRange(5, 1, CAJA_TIPOS.length, 1).setValues(CAJA_TIPOS.map(x => [x]));
  cfg.getRange(5, 3, CAJA_PAGO.length, 1).setValues(CAJA_PAGO.map(x => [x]));
  cfg.getRange(5, 5, CAJA_CATS.length, 1).setValues(CAJA_CATS.map(x => [x]));
  cfg.setColumnWidths(1, 5, 190);

  // OBRAS
  const ob = ss.insertSheet('OBRAS', 0);
  titulo(ob, 'Obras', 'Una fila por obra. Saldo de caja, lo que la obra te debe y lo gastado se calculan solos desde MOVIMIENTOS.');
  encabezado(ob, 4, ['OBRA', 'CLIENTE', 'ESTADO', 'SALDO CAJA', 'TE DEBE', 'GASTADO TOTAL', 'ÚLTIMO MOVIMIENTO']);
  const cfgP = pers.getSheetByName('CONFIG');
  const obrasP = cfgP.getRange(5, 10, Math.max(cfgP.getLastRow() - 4, 1), 3).getValues().filter(r => String(r[0]).trim());
  if (obrasP.length) ob.getRange(5, 1, obrasP.length, 3).setValues(obrasP.map(r => [String(r[0]).trim(), String(r[1]).trim(), r[2] || 'En curso']));
  ob.getRange(5, 4, 100, 4).setBackground('#f1efea');
  ob.getRange('D5:F104').setNumberFormat('$ #,##0;-$ #,##0;"–"');
  ob.getRange('G5:G104').setNumberFormat('dd/mm/yyyy');
  ob.getRange('I4').setValue('TOTAL QUE TE DEBEN LAS OBRAS').setFontWeight('bold');
  ob.getRange('I5').setFormula('=SUM(E5:E104)').setNumberFormat('$ #,##0').setFontSize(14).setFontWeight('bold').setFontColor('#c2462e');
  ob.getRange('I7').setValue('TOTAL EN CAJAS CHICAS').setFontWeight('bold');
  ob.getRange('I8').setFormula('=SUM(D5:D104)').setNumberFormat('$ #,##0').setFontSize(14).setFontWeight('bold');
  ob.getRange('C5:C104').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['En curso', 'Pausada', 'Terminada']).build());
  ob.setColumnWidth(1, 230); ob.setColumnWidth(2, 170); ob.setColumnWidths(3, 5, 130); ob.setColumnWidth(9, 230);
  ob.setFrozenRows(4);

  // MOVIMIENTOS
  const mv = ss.insertSheet('MOVIMIENTOS', 1);
  titulo(mv, 'Movimientos de caja chica', 'Ingreso a caja: suma a la caja. Gasto con "Caja chica": resta de la caja. Gasto con "Mi dinero": la obra te lo debe. Recupero desde caja: sacás de la caja lo que pusiste vos. Cobro de deuda al cliente: el cliente te paga directo lo que le adelantaste.');
  mv.getRange('A2:L2').merge().setWrap(true); mv.setRowHeight(2, 48);
  encabezado(mv, 4, ['FECHA', 'OBRA', 'TIPO', 'CONCEPTO', 'CATEGORÍA', 'MONTO', 'PAGADO CON', 'NOTA', 'GRUPO', 'EFECTO EN CAJA', 'EFECTO EN DEUDA', 'CARGADO']);
  mv.getRange('J5').setFormula('=ARRAYFORMULA(IF(A5:A="","",IF(C5:C="Ingreso a caja",F5:F,IF((C5:C="Gasto")*(G5:G="Caja chica")+(C5:C="Recupero desde caja"),-F5:F,0))))');
  mv.getRange('K5').setFormula('=ARRAYFORMULA(IF(A5:A="","",IF((C5:C="Gasto")*(G5:G="Mi dinero"),F5:F,IF((C5:C="Recupero desde caja")+(C5:C="Cobro de deuda al cliente"),-F5:F,0))))');
  mv.getRange('A5:A').setNumberFormat('dd/mm/yyyy');
  mv.getRange('F5:F').setNumberFormat('$ #,##0.##');
  mv.getRange('J5:K').setNumberFormat('$ #,##0.##;-$ #,##0.##;"–"');
  mv.getRange('L5:L').setNumberFormat('dd/mm/yyyy hh:mm');
  mv.getRange('J4:K').setBackground('#f1efea'); mv.getRange('J4:K4').setBackground(AZUL);
  const lista = (rng) => SpreadsheetApp.newDataValidation().requireValueInRange(rng, true).setAllowInvalid(true).build();
  mv.getRange('B5:B2000').setDataValidation(lista(ob.getRange('A5:A104')));
  mv.getRange('C5:C2000').setDataValidation(lista(cfg.getRange('A5:A30')));
  mv.getRange('E5:E2000').setDataValidation(lista(cfg.getRange('E5:E40')));
  mv.getRange('G5:G2000').setDataValidation(lista(cfg.getRange('C5:C20')));
  mv.setColumnWidth(1, 95); mv.setColumnWidth(2, 200); mv.setColumnWidth(3, 170); mv.setColumnWidth(4, 260);
  mv.setColumnWidths(5, 3, 120); mv.setColumnWidth(8, 180); mv.setColumnWidth(9, 70); mv.setColumnWidths(10, 2, 120); mv.setColumnWidth(12, 120);
  mv.hideColumns(9);
  mv.setFrozenRows(4);
  cajaFormulasObras_(ob);

  // ESTADO DE CUENTA
  const ec = ss.insertSheet('ESTADO DE CUENTA', 2);
  titulo(ec, 'Estado de cuenta por obra', 'Elegí la obra en B4. Sirve para pasarle al cliente lo que adelantaste con tu dinero.');
  ec.getRange('A4').setValue('OBRA').setFontWeight('bold');
  ec.getRange('B4').setDataValidation(lista(ob.getRange('A5:A104'))).setFontWeight('bold').setFontSize(13).setBackground('#fff4d6');
  if (obrasP.length) ec.getRange('B4').setValue(String(obrasP[0][0]).trim());
  ec.getRange('A5').setValue('CLIENTE').setFontWeight('bold');
  ec.getRange('B5').setFormula('=IFERROR(VLOOKUP(B4,OBRAS!A5:B104,2,FALSE),"")');
  ec.getRange('A6').setValue('FECHA DEL REPORTE').setFontWeight('bold');
  ec.getRange('B6').setFormula('=TODAY()').setNumberFormat('dd/mm/yyyy');
  encabezado(ec, 8, ['TE DEBE (A COBRAR AL CLIENTE)', 'SALDO EN CAJA', 'INGRESADO A CAJA', 'GASTADO CON CAJA', 'GASTADO CON MI DINERO', 'RECUPERADO', 'COBRADO AL CLIENTE']);
  ec.getRange('A9:G9').setFormulas([[
    '=SUMIFS(MOVIMIENTOS!K5:K,MOVIMIENTOS!B5:B,B4)',
    '=SUMIFS(MOVIMIENTOS!J5:J,MOVIMIENTOS!B5:B,B4)',
    '=SUMIFS(MOVIMIENTOS!F5:F,MOVIMIENTOS!B5:B,B4,MOVIMIENTOS!C5:C,"Ingreso a caja")',
    '=SUMIFS(MOVIMIENTOS!F5:F,MOVIMIENTOS!B5:B,B4,MOVIMIENTOS!C5:C,"Gasto",MOVIMIENTOS!G5:G,"Caja chica")',
    '=SUMIFS(MOVIMIENTOS!F5:F,MOVIMIENTOS!B5:B,B4,MOVIMIENTOS!C5:C,"Gasto",MOVIMIENTOS!G5:G,"Mi dinero")',
    '=SUMIFS(MOVIMIENTOS!F5:F,MOVIMIENTOS!B5:B,B4,MOVIMIENTOS!C5:C,"Recupero desde caja")',
    '=SUMIFS(MOVIMIENTOS!F5:F,MOVIMIENTOS!B5:B,B4,MOVIMIENTOS!C5:C,"Cobro de deuda al cliente")'
  ]]).setNumberFormat('$ #,##0;-$ #,##0;"–"').setFontSize(13).setFontWeight('bold');
  ec.getRange('A9').setFontColor('#c2462e');
  ec.getRange('A11').setValue('DETALLE DE MOVIMIENTOS').setFontWeight('bold');
  encabezado(ec, 12, ['FECHA', 'TIPO', 'CONCEPTO', 'CATEGORÍA', 'PAGADO CON', 'MONTO', 'EFECTO EN DEUDA']);
  ec.getRange('A13').setFormula('=IFERROR(SORT(FILTER({MOVIMIENTOS!A5:A,MOVIMIENTOS!C5:C,MOVIMIENTOS!D5:D,MOVIMIENTOS!E5:E,MOVIMIENTOS!G5:G,MOVIMIENTOS!F5:F,MOVIMIENTOS!K5:K},MOVIMIENTOS!B5:B=B4,MOVIMIENTOS!A5:A<>""),1,TRUE),"Sin movimientos para esta obra")');
  ec.getRange('A13:A500').setNumberFormat('dd/mm/yyyy');
  ec.getRange('F13:G500').setNumberFormat('$ #,##0.##;-$ #,##0.##;"–"');
  ec.setColumnWidth(1, 210); ec.setColumnWidth(2, 170); ec.setColumnWidth(3, 260); ec.setColumnWidths(4, 4, 140);

  SpreadsheetApp.flush();
  ss.setSpreadsheetLocale(pers.getSpreadsheetLocale());
  ss.setActiveSheet(ob);
  props.setProperty('CAJA_ID', ss.getId());
  SpreadsheetApp.flush();
  return { creada: true, url: ss.getUrl() };
}

function cajaDatos_() {
  const ss = SpreadsheetApp.openById(cajaId_());
  const ob = ss.getSheetByName('OBRAS'), mv = ss.getSheetByName('MOVIMIENTOS'), cfg = ss.getSheetByName('CONFIG');
  const obras = ob.getRange(5, 1, 100, 3).getValues().filter(r => String(r[0]).trim())
    .map(r => ({ nombre: String(r[0]).trim(), cliente: String(r[1]).trim(), estado: String(r[2] || 'En curso'), saldo: 0, deuda: 0, gastado: 0 }));
  const idx = {}; obras.forEach(o => idx[o.nombre] = o);
  const nMv = Math.max(mv.getLastRow() - FILA_INICIO + 1, 1);
  const filas = mv.getRange(FILA_INICIO, 1, nMv, 8).getValues().filter(r => r[0] instanceof Date && String(r[1]).trim());
  const tz = ss.getSpreadsheetTimeZone();
  filas.forEach(r => {
    const o = idx[String(r[1]).trim()]; if (!o) return;
    const e = efectos_(r[2], r[6], Number(r[5]) || 0);
    o.saldo += e.caja; o.deuda += e.deuda; if (r[2] === 'Gasto') o.gastado += Number(r[5]) || 0;
  });
  const movs = filas.map((r, i) => ({ i, f: r[0], obra: String(r[1]).trim(), tipo: r[2], concepto: String(r[3]), categoria: String(r[4]),
      monto: Number(r[5]) || 0, pago: String(r[6]) }))
    .sort((a, b) => b.f - a.f || b.i - a.i).slice(0, 60)
    .map(m => Object.assign(m, { fecha: Utilities.formatDate(m.f, tz, 'dd/MM'), f: undefined, i: undefined }));
  const cats = cfg.getRange(5, 5, 36, 1).getValues().map(r => String(r[0]).trim()).filter(String);
  const red = x => Math.round(x * 100) / 100;
  obras.forEach(o => { o.saldo = red(o.saldo); o.deuda = red(o.deuda); o.gastado = red(o.gastado); });
  return { obras, movs, categorias: cats.length ? cats : CAJA_CATS, url: ss.getUrl() };
}

function efectos_(tipo, pago, monto) {
  if (tipo === 'Ingreso a caja') return { caja: monto, deuda: 0 };
  if (tipo === 'Gasto') return pago === 'Mi dinero' ? { caja: 0, deuda: monto } : { caja: -monto, deuda: 0 };
  if (tipo === 'Recupero desde caja') return { caja: -monto, deuda: -monto };
  if (tipo === 'Cobro de deuda al cliente') return { caja: 0, deuda: -monto };
  return { caja: 0, deuda: 0 };
}

/**
 * d = { accion: 'gasto'|'ingreso'|'recupero'|'cobro', obra, cliente?, fecha, monto,
 *       concepto?, categoria?, pago?, recupero? (en ingreso), nota? }
 */
function cajaGuardar_(d) {
  validar_(d, ['accion', 'obra', 'fecha', 'monto']);
  const monto = Number(d.monto), obra = String(d.obra).trim();
  conLock_(() => {
    const ss = SpreadsheetApp.openById(cajaId_());
    const ob = ss.getSheetByName('OBRAS'), mv = ss.getSheetByName('MOVIMIENTOS');
    // obra nueva → se agrega a OBRAS
    const nombres = ob.getRange(5, 1, 100, 1).getValues().map(r => String(r[0]).trim());
    if (!nombres.includes(obra)) {
      const libre = nombres.indexOf('');
      if (libre < 0) throw new Error('No hay lugar para más obras en la hoja OBRAS');
      ob.getRange(5 + libre, 1, 1, 3).setValues([[obra, String(d.cliente || '').trim(), 'En curso']]);
    }
    // saldos actuales de esta obra
    const nMv = Math.max(mv.getLastRow() - FILA_INICIO + 1, 1);
    const filas = mv.getRange(FILA_INICIO, 1, nMv, 7).getValues();
    let saldo = 0, deuda = 0;
    filas.forEach(r => { if (String(r[1]).trim() === obra && r[0] instanceof Date) {
      const e = efectos_(r[2], r[6], Number(r[5]) || 0); saldo += e.caja; deuda += e.deuda; } });
    saldo = Math.round(saldo * 100) / 100; deuda = Math.round(deuda * 100) / 100;

    const fecha = fechaLocal_(d.fecha), grupo = Utilities.getUuid().slice(0, 8), nota = String(d.nota || '').trim();
    const nuevas = [];
    if (d.accion === 'gasto') {
      validar_(d, ['concepto']);
      const pago = d.pago === 'Mi dinero' ? 'Mi dinero' : 'Caja chica';
      nuevas.push([fecha, obra, 'Gasto', String(d.concepto).trim(), String(d.categoria || 'Varios'), monto, pago, nota, grupo]);
    } else if (d.accion === 'ingreso') {
      const rec = Math.max(0, Number(d.recupero) || 0);
      if (rec > deuda + 0.001) throw new Error('No podés recuperar más de lo que te debe la obra ($ ' + deuda + ')');
      if (rec > saldo + monto + 0.001) throw new Error('El recupero supera lo que queda en la caja');
      nuevas.push([fecha, obra, 'Ingreso a caja', String(d.concepto || 'Reposición de caja chica').trim(), '', monto, '', nota, grupo]);
      if (rec > 0) nuevas.push([fecha, obra, 'Recupero desde caja', 'Recupero de dinero propio adelantado', '', rec, '', '', grupo]);
    } else if (d.accion === 'recupero') {
      if (monto > deuda + 0.001) throw new Error('La obra te debe $ ' + deuda);
      if (monto > saldo + 0.001) throw new Error('La caja tiene $ ' + saldo);
      nuevas.push([fecha, obra, 'Recupero desde caja', String(d.concepto || 'Recupero de dinero propio adelantado'), '', monto, '', nota, grupo]);
    } else if (d.accion === 'cobro') {
      if (monto > deuda + 0.001) throw new Error('La obra te debe $ ' + deuda);
      nuevas.push([fecha, obra, 'Cobro de deuda al cliente', String(d.concepto || 'Cobro al cliente de gastos adelantados'), '', monto, '', nota, grupo]);
    } else throw new Error('Acción desconocida');

    // primera fila libre (A y B vacías)
    const ab = mv.getRange(FILA_INICIO, 1, Math.max(mv.getMaxRows() - FILA_INICIO + 1, 1), 2).getValues();
    let r = ab.findIndex(x => x[0] === '' && x[1] === '');
    r = r < 0 ? mv.getMaxRows() + 1 : FILA_INICIO + r;
    if (r + nuevas.length - 1 > mv.getMaxRows()) mv.insertRowsAfter(mv.getMaxRows(), 100);
    mv.getRange(r, 1, nuevas.length, 9).setValues(nuevas);
    mv.getRange(r, 12, nuevas.length, 1).setValues(nuevas.map(() => [new Date()]));
  });
  return cajaDatos_();
}

/** PDF del ESTADO DE CUENTA de una obra (para mandarle al cliente). */
function cajaPdf_(obra) {
  if (!obra) throw new Error('Elegí la obra');
  const copia = DriveApp.getFileById(cajaId_()).makeCopy('tmp estado ' + Date.now());
  try {
    const ss = SpreadsheetApp.openById(copia.getId());
    const ec = ss.getSheetByName('ESTADO DE CUENTA');
    ec.getRange('B4').setValue(obra);
    ss.getSheets().forEach(sh => { if (sh.getName() !== 'ESTADO DE CUENTA') sh.hideSheet(); });
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + copia.getId() + '/export?' + [
      'format=pdf', 'size=A4', 'portrait=true', 'fitw=true', 'gridlines=false', 'printtitle=false',
      'sheetnames=false', 'pagenum=CENTER', 'top_margin=0.5', 'bottom_margin=0.5', 'left_margin=0.5', 'right_margin=0.5'
    ].join('&');
    const resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Google no pudo generar el PDF (' + resp.getResponseCode() + ')');
    const fecha = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd-MM-yyyy');
    return { nombre: 'Estado de cuenta ' + obra.replace(/[^\w áéíóúñÁÉÍÓÚÑ.-]/g, '') + ' ' + fecha + '.pdf',
             base64: Utilities.base64Encode(resp.getBlob().getBytes()) };
  } finally { copia.setTrashed(true); }
}
