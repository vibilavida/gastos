// Ejecuta los archivos de apps-script/ detrás de un servidor HTTP local, con una
// hoja de cálculo en memoria que imita lo que el script usa de Google Sheets.
const fs = require('fs');
const http = require('http');
const path = require('path');
const vm = require('vm');

const COLUMNAS = 19;
const CABECERA = ['Year', 'Month', 'Date', 'Paid by', 'Income/expense', 'Amount', 'Category',
  'Subcategory', 'Common', 'Quien se beneficia', 'Marin disfruta', 'Viboras disfruta',
  'Pagado por Marin', 'Pagado por Viboras', 'Saldo Marin', 'Saldo Viboras', 'Q', 'R', 'S'];

// Como en la hoja real: gastos arriba y, debajo, filas vacías con fórmulas ya
// preparadas pero descolocadas (apuntan a otra fila).
function crearHoja() {
  const celdas = [CABECERA.slice()];
  const fila = (n, datos, desfase) => ['=C' + n, '=C' + n].concat(datos,
    Array.from({ length: 9 }, () => '=F' + (n - desfase)));
  celdas.push(fila(2, [new Date(2026, 0, 5, 12), 'Viboras', 'Gasto', -10, 'Compra', 'Pan', 'No', 'Viboras'], 0));
  for (let n = 3; n <= 6; n++) {
    const f = fila(n, Array(8).fill(''), 1);
    f[0] = f[1] = '';
    celdas.push(f);
  }
  const rango = (r, c, nr = 1, nc = 1) => {
    if (r + nr - 1 > celdas.length) throw new Error('Fuera de la hoja');
    return {
      r, c, nr, nc,
      getValues: () => celdas.slice(r - 1, r - 1 + nr).map(f => f.slice(c - 1, c - 1 + nc)),
      setValues(v) {
        if (v.length !== nr || v.some(f => f.length !== nc)) throw new Error('Tamaño distinto');
        v.forEach((f, i) => f.forEach((x, j) => { celdas[r - 1 + i][c - 1 + j] = x; }));
        return this;
      },
      setNumberFormat() { return this; },
      getFormula: () => String(celdas[r - 1][c - 1]).startsWith('=') ? celdas[r - 1][c - 1] : '',
      copyTo(d) {
        for (let i = 0; i < d.nr; i++) for (let j = 0; j < d.nc; j++) {
          celdas[d.r - 1 + i][d.c - 1 + j] = String(celdas[r - 1][c - 1 + j])
            .replace(/([A-Z])(\d+)/g, (_, col, n) => col + (Number(n) + d.r - r + i));
        }
      },
    };
  };
  return {
    celdas,
    getRange: rango,
    getLastRow: () => celdas.reduce((u, f, i) => (f.some(x => x !== '') ? i + 1 : u), 0),
    getMaxRows: () => celdas.length,
    insertRowsAfter(_, n) { while (n--) celdas.push(Array(COLUMNAS).fill('')); },
  };
}

const hoja = crearHoja();
const libro = { getSheetByName: n => (n === 'Gastos' ? hoja : null), getSpreadsheetTimeZone: () => 'x' };
const dos = n => String(n).padStart(2, '0');
const contexto = vm.createContext({
  Date, console,
  SpreadsheetApp: { getActiveSpreadsheet: () => libro, flush() {}, CopyPasteType: { PASTE_FORMULA: 1 } },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => 'clave-de-prueba' }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: { formatDate: d => `${d.getFullYear()}-${dos(d.getMonth() + 1)}-${dos(d.getDate())}` },
  ContentService: {
    MimeType: { JSON: 'json' },
    createTextOutput: t => ({ setMimeType: () => t }),
  },
});
for (const archivo of ['proteger-acceso.gs', 'EscribirLote.gs']) {
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../apps-script', archivo), 'utf8'), contexto);
}

const servidor = http.createServer((req, res) => {
  let cuerpo = '';
  req.on('data', d => { cuerpo += d; });
  req.on('end', () => {
    res.setHeader('Content-Type', 'application/json');
    res.end(req.method === 'GET' ? JSON.stringify(hoja.celdas)
      : contexto.doPost({
        parameter: Object.fromEntries(new URL(req.url, 'http://x').searchParams),
        postData: { contents: cuerpo },
      }));
  });
});
servidor.listen(0, '127.0.0.1', () => console.log(servidor.address().port));
