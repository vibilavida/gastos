/**
 * Recibe los extractos revisados que envía send_to_sheets.py (action=write_batch)
 * y los añade a la pestaña "Gastos" sin duplicar filas.
 *
 * Pégalo como archivo nuevo ("EscribirLote") en el Apps Script vinculado a la
 * hoja. Instrucciones y despliegue: apps-script/README.md
 *
 * Un movimiento se reconoce por fecha + quién paga + importe. No se miran la
 * descripción ni la categoría porque se corrigen a mano después de enviar.
 * Si hay varios movimientos iguales se cuentan: con dos cafés de 2,50 € el
 * mismo día en el Excel y uno ya en la hoja, solo se añade el que falta.
 */

const LOTE_PESTANA = 'Gastos';
const LOTE_COLUMNAS = ['Date', 'Paid by', 'Income/expense', 'Amount', 'Category',
  'Subcategory', 'Common', 'Quien se beneficia'];
const LOTE_COL_DATE = 3; // C; las ocho columnas van seguidas, de C a J
const LOTE_VALORES = {
  'Paid by': ['Viboras', 'Marin', 'Cuenta conjunta'],
  'Income/expense': ['Gasto', 'Ingreso', 'Transferencia', 'Inversion'],
  'Common': ['Sí', 'No'],
  'Quien se beneficia': ['Marin;Viboras', 'Viboras', 'Marin', 'Bizum', 'Cuenta Común'],
};

/** La llama doPost, una vez comprobada la clave de acceso. */
function doPostGastos_(e) {
  let respuesta;
  try {
    const datos = JSON.parse(e.postData.contents);
    if (['write_batch', 'simulate_batch'].indexOf(datos.action) < 0) {
      throw new Error('Acción no reconocida: ' + datos.action);
    }
    respuesta = escribirLote_(SpreadsheetApp.getActiveSpreadsheet(), datos.rows,
      datos.action === 'simulate_batch');
  } catch (err) {
    respuesta = { status: 'error', message: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(respuesta))
    .setMimeType(ContentService.MimeType.JSON);
}

function escribirLote_(libro, filas, soloSimular) {
  if (!Array.isArray(filas) || !filas.length) throw new Error('No hay filas que escribir');
  // Se valida todo antes de tocar la hoja: o entra el lote entero o no entra nada.
  const nuevas = filas.map(validarFila_);

  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);
  try {
    const hoja = libro.getSheetByName(LOTE_PESTANA);
    if (!hoja) throw new Error('No existe la pestaña ' + LOTE_PESTANA);
    const n = LOTE_COLUMNAS.length;
    const valores = hoja.getRange(1, LOTE_COL_DATE, hoja.getLastRow(), n).getValues();
    if (valores[0].join('|') !== LOTE_COLUMNAS.join('|')) {
      throw new Error('Las columnas C a J de la hoja no son las esperadas: ' + LOTE_COLUMNAS.join(', '));
    }

    // Las filas vacías del final ya llevan fórmulas, así que getLastRow() no
    // sirve para saber dónde acaban los gastos.
    const zona = libro.getSpreadsheetTimeZone();
    const existentes = {};
    let ultima = 1;
    valores.forEach(function (v, i) {
      if (i === 0 || v.every(function (x) { return x === ''; })) return;
      ultima = i + 1;
      const clave = claveMovimiento_(fechaIso_(v[0], zona), v[1], importe_(v[3]));
      (existentes[clave] = existentes[clave] || []).push({ row: i + 1, subcategory: String(v[5]) });
    });

    const escribir = [];
    const omitidas = [];
    nuevas.forEach(function (f) {
      const iguales = existentes[claveMovimiento_(f.iso, f.paidBy, f.amount)];
      if (iguales && iguales.length) {
        const previa = iguales.shift();
        omitidas.push({ date: f.iso, amount: f.amount, subcategory: f.subcategory,
          existing_row: previa.row, existing_subcategory: previa.subcategory });
      } else {
        escribir.push(f);
      }
    });

    if (escribir.length && !soloSimular) {
      const primera = ultima + 1;
      const faltan = ultima + escribir.length - hoja.getMaxRows();
      if (faltan > 0) hoja.insertRowsAfter(hoja.getMaxRows(), faltan);
      hoja.getRange(primera, LOTE_COL_DATE, escribir.length, n)
        .setValues(escribir.map(function (f) { return f.celdas; }));
      hoja.getRange(primera, LOTE_COL_DATE, escribir.length, 1).setNumberFormat('dd/mm/yyyy');
      // Year, Month (A:B) y los cálculos de reparto (K:S) son fórmulas.
      if (ultima > 1) {
        [[1, 2], [11, 9]].forEach(function (c) {
          if (!hoja.getRange(ultima, c[0]).getFormula()) return;
          hoja.getRange(ultima, c[0], 1, c[1]).copyTo(
            hoja.getRange(primera, c[0], escribir.length, c[1]),
            SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        });
      }
      SpreadsheetApp.flush();
    }
    return { status: 'ok', dry_run: soloSimular, written: soloSimular ? 0 : escribir.length,
      pending: soloSimular ? escribir.length : 0, skipped: omitidas };
  } finally {
    bloqueo.releaseLock();
  }
}

function validarFila_(fila, i) {
  const error = function (texto) { return new Error('Fila ' + (i + 1) + ' del envío: ' + texto); };
  const f = {};
  LOTE_COLUMNAS.forEach(function (c) {
    f[c] = String(fila[c] === undefined || fila[c] === null ? '' : fila[c]).trim();
  });
  const m = f['Date'].match(/^(\d{4})-(\d{2})-(\d{2})$/);
  // A mediodía, para que un cambio de zona horaria no mueva el día.
  const fecha = m && new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
  if (!fecha || fecha.getMonth() !== Number(m[2]) - 1) throw error('fecha no válida "' + f['Date'] + '"');
  const amount = fila['Amount'];
  if (typeof amount !== 'number' || !isFinite(amount) || amount === 0) {
    throw error('importe no válido "' + f['Amount'] + '"');
  }
  Object.keys(LOTE_VALORES).forEach(function (c) {
    if (LOTE_VALORES[c].indexOf(f[c]) < 0) throw error(c + ' no válido "' + f[c] + '"');
  });
  if (!f['Category']) throw error('falta Category');
  return {
    iso: f['Date'], paidBy: f['Paid by'], amount: amount, subcategory: f['Subcategory'],
    celdas: [fecha, f['Paid by'], f['Income/expense'], amount, textoSeguro_(f['Category']),
      textoSeguro_(f['Subcategory']), f['Common'], f['Quien se beneficia']],
  };
}

function claveMovimiento_(iso, paga, importe) {
  return [iso, String(paga).trim(), Math.round(importe * 100)].join('|');
}

function fechaIso_(v, zona) {
  if (v instanceof Date) return Utilities.formatDate(v, zona, 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? [m[3], ('0' + m[2]).slice(-2), ('0' + m[1]).slice(-2)].join('-') : String(v).trim();
}

function importe_(v) {
  if (typeof v === 'number') return v;
  let s = String(v).replace(/[^\d,.\-]/g, '');
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  return parseFloat(s) || 0;
}

/** Evita que un concepto que empiece por = + - @ se convierta en fórmula. */
function textoSeguro_(t) {
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/**
 * Prueba para ejecutar desde el editor de Apps Script. Crea una hoja de cálculo
 * aparte, envía dos veces el mismo lote inventado y comprueba que no se duplica.
 * No toca la hoja real. Al acabar puedes borrar la hoja de prueba.
 */
function probarEnvioDoble() {
  const libro = SpreadsheetApp.create('PRUEBA envío de extractos (se puede borrar)');
  const hoja = libro.getSheets()[0].setName(LOTE_PESTANA);
  hoja.getRange(1, 1, 1, 10).setValues([['Year', 'Month'].concat(LOTE_COLUMNAS)]);
  const fila = function (fecha, importe, concepto) {
    return { 'Date': fecha, 'Paid by': 'Viboras', 'Income/expense': 'Gasto', 'Amount': importe,
      'Category': 'Compra', 'Subcategory': concepto, 'Common': 'No', 'Quien se beneficia': 'Viboras' };
  };
  const lote = [fila('2026-01-10', -2.5, 'Café'), fila('2026-01-10', -2.5, 'Café'),
    fila('2026-01-11', -24.11, 'Supermercado')];
  const uno = escribirLote_(libro, lote, false);
  const dos = escribirLote_(libro, lote, false);
  const total = hoja.getLastRow() - 1;
  const bien = uno.written === 3 && dos.written === 0 && dos.skipped.length === 3 && total === 3;
  console.log((bien ? 'CORRECTO' : 'FALLO') + ': primer envío ' + uno.written + ' filas, segundo envío ' +
    dos.written + ', en la hoja hay ' + total + '. ' + libro.getUrl());
  if (!bien) throw new Error('La prueba ha fallado');
}
