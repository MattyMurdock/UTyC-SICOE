const CONFIG = {
//Pegar info uncimaente en ACTUALIZACIONES

  HOJA_MONITOR: 'Monitor_incidencias_16_dic_2026',
  HOJA_ACTUALIZACIONES: 'Actualizaciones',
  HOJA_SEE: 'INCIDENCIAS_SEE',
  HOJAS_SUBNIVEL: [
    'PREESCOLAR',
    'PRIMARIA',
    'SECUNDARIA',
    'TELESECUNDARIA'
  ],
  FILA_ENCABEZADO: 1,
  COLS_DATOS: 7, // A:G
  COL_FOLIO: 0, // A
  COL_ESTATUS: 2, // C
  COL_SUBNIVEL: 5, // F
  COL_DEPENDENCIA: 6, // G
  COL_CAMBIO_IDX: 7, // H (0-based)
  RESUMEN_COL_INICIO: 12, // L
  RESUMEN_FILA_INICIO: 2,
  FORMATO_FECHA_HORA: 'yyyy-MM-dd HH:mm:ss'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Automatización')
    .addItem('Ejecutar flujo completo', 'ejecutarFlujoCompleto')
    .addSeparator()
    .addItem('1. Sincronizar Actualizaciones → Monitor', 'sincronizarMonitor')
    .addItem('2. Extraer INCIDENCIAS_SEE', 'exportarIncidenciasSEE')
    .addItem('3. Repartir por subnivel', 'repartirPorSubnivel')
    .addToUi();
}

function ejecutarFlujoCompleto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    SpreadsheetApp.getUi().alert('Ya hay un proceso en ejecución. Intenta de nuevo en unos segundos.');
    return;
  }

  try {
    sincronizarMonitor();
    exportarIncidenciasSEE();
    repartirPorSubnivel();
    ss.toast('Proceso completado: Monitor actualizado, SEE exportado y subniveles repartidos.', 'Automatización', 6);
  } finally {
    lock.releaseLock();
  }
}

function sincronizarMonitor() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shMonitor = ss.getSheetByName(CONFIG.HOJA_MONITOR);
  const shActual = ss.getSheetByName(CONFIG.HOJA_ACTUALIZACIONES);

  if (!shMonitor || !shActual) {
    throw new Error('Falta la hoja Monitor_incidencias_16_dic_2026 o Actualizaciones.');
  }

  asegurarEncabezadosAuditoria_(shMonitor);

  const lastRowMonitor = shMonitor.getLastRow();
  const monitorData = lastRowMonitor > CONFIG.FILA_ENCABEZADO
    ? shMonitor.getRange(CONFIG.FILA_ENCABEZADO + 1, 1, lastRowMonitor - CONFIG.FILA_ENCABEZADO, 10).getValues()
    : [];

  const mapaMonitor = new Map();
  monitorData.forEach((row, idx) => {
    const folio = normalizarTexto_(row[CONFIG.COL_FOLIO]);
    if (folio) {
      mapaMonitor.set(folio, { filaSheet: CONFIG.FILA_ENCABEZADO + 1 + idx, row });
    }
  });

  const lastRowActual = shActual.getLastRow();
  if (lastRowActual <= CONFIG.FILA_ENCABEZADO) {
    actualizarResumenDependencia_(shMonitor, monitorData);
    return;
  }

  const actualData = shActual.getRange(
    CONFIG.FILA_ENCABEZADO + 1,
    1,
    lastRowActual - CONFIG.FILA_ENCABEZADO,
    CONFIG.COLS_DATOS
  ).getValues();

  const ahora = new Date();
  const nuevasFilas = [];
  const coloresNuevas = [];

  actualData.forEach(srcRow => {
    const folio = normalizarTexto_(srcRow[CONFIG.COL_FOLIO]);
    if (!folio) return;

    const nuevoEstatus = normalizarTexto_(srcRow[CONFIG.COL_ESTATUS]);
    const existente = mapaMonitor.get(folio);

    if (!existente) {
      const filaCompleta = [...srcRow, 'NUEVO', '', ahora];
      nuevasFilas.push(filaCompleta);
      coloresNuevas.push('#E6F4EA'); // Verde suave
      mapaMonitor.set(folio, { filaSheet: -1, row: filaCompleta });
    } else {
      const anteriorRow = existente.row;
      const estatusAnterior = normalizarTexto_(anteriorRow[CONFIG.COL_ESTATUS]);
      const cambio = estatusAnterior !== nuevoEstatus;

      const filaActualizada = [
        ...srcRow,
        cambio ? 'SÍ' : 'NO',
        cambio ? anteriorRow[CONFIG.COL_ESTATUS] : anteriorRow[8],
        cambio ? ahora : anteriorRow[9]
      ];

      existente.row = filaActualizada;
      if (existente.filaSheet > CONFIG.FILA_ENCABEZADO) {
        const rangoFila = shMonitor.getRange(existente.filaSheet, 1, 1, 10);
        rangoFila.setValues([filaActualizada]);
        shMonitor.getRange(existente.filaSheet, 10).setNumberFormat(CONFIG.FORMATO_FECHA_HORA);
        const bg = cambio ? '#FEF7E0' : '#FFFFFF'; // Amarillo suave si cambió
        rangoFila.setBackground(bg);
      }
    }
  });

  if (nuevasFilas.length > 0) {
    const startNewRow = Math.max(CONFIG.FILA_ENCABEZADO + 1, shMonitor.getLastRow() + 1);
    const targetRange = shMonitor.getRange(startNewRow, 1, nuevasFilas.length, 10);
    targetRange.setValues(nuevasFilas);
    shMonitor.getRange(startNewRow, 10, nuevasFilas.length, 1).setNumberFormat(CONFIG.FORMATO_FECHA_HORA);
    targetRange.setBackgrounds(coloresNuevas.map(c => Array(10).fill(c)));
  }

  const todasFilasCompletas = Array.from(mapaMonitor.values()).map(item => item.row);
  actualizarResumenDependencia_(shMonitor, todasFilasCompletas);
}

function exportarIncidenciasSEE() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shMonitor = ss.getSheetByName(CONFIG.HOJA_MONITOR);
  const shSEE = obtenerOCrearHoja_(ss, CONFIG.HOJA_SEE);

  const lastRow = shMonitor.getLastRow();
  const headers = shMonitor.getRange(CONFIG.FILA_ENCABEZADO, 1, 1, CONFIG.COLS_DATOS).getValues();

  limpiarCuerpoHoja_(shSEE, headers);

  if (lastRow <= CONFIG.FILA_ENCABEZADO) return;

  const data = shMonitor.getRange(
    CONFIG.FILA_ENCABEZADO + 1,
    1,
    lastRow - CONFIG.FILA_ENCABEZADO,
    CONFIG.COLS_DATOS
  ).getValues();

  const filasSEE = data.filter(row => normalizarTexto_(row[CONFIG.COL_DEPENDENCIA]).toUpperCase() === 'SEE');

  if (filasSEE.length > 0) {
    shSEE.getRange(CONFIG.FILA_ENCABEZADO + 1, 1, filasSEE.length, CONFIG.COLS_DATOS).setValues(filasSEE);
  }
}

function repartirPorSubnivel() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSEE = ss.getSheetByName(CONFIG.HOJA_SEE);
  if (!shSEE) {
    throw new Error('No existe la hoja INCIDENCIAS_SEE.');
  }

  const headers = shSEE.getRange(CONFIG.FILA_ENCABEZADO, 1, 1, CONFIG.COLS_DATOS).getValues();
  const lastRow = shSEE.getLastRow();

  const buckets = {
    PREESCOLAR: [],
    PRIMARIA: [],
    SECUNDARIA: [],
    TELESECUNDARIA: []
  };

  if (lastRow > CONFIG.FILA_ENCABEZADO) {
    const data = shSEE.getRange(
      CONFIG.FILA_ENCABEZADO + 1,
      1,
      lastRow - CONFIG.FILA_ENCABEZADO,
      CONFIG.COLS_DATOS
    ).getValues();

    data.forEach(row => {
      const subnivel = normalizarTexto_(row[CONFIG.COL_SUBNIVEL]).toUpperCase();
      const destino = clasificarSubnivel_(subnivel);
      if (destino && buckets[destino]) {
        buckets[destino].push(row);
      }
    });
  }

  CONFIG.HOJAS_SUBNIVEL.forEach(nombreHoja => {
    const hoja = obtenerOCrearHoja_(ss, nombreHoja);
    limpiarCuerpoHoja_(hoja, headers);
    const filas = buckets[nombreHoja] || [];
    if (filas.length > 0) {
      hoja.getRange(CONFIG.FILA_ENCABEZADO + 1, 1, filas.length, CONFIG.COLS_DATOS).setValues(filas);
    }
  });
}

function clasificarSubnivel_(subnivelUpper) {
  if (!subnivelUpper) return null;
  if (subnivelUpper.includes('PREESCOLAR')) return 'PREESCOLAR';
  if (subnivelUpper.includes('PRIMARIA')) return 'PRIMARIA';
  if (subnivelUpper.includes('TELESECUNDARIA')) return 'TELESECUNDARIA';
  if (subnivelUpper.includes('SECUNDARIA')) return 'SECUNDARIA';
  return null;
}

function asegurarEncabezadosAuditoria_(shMonitor) {
  const headersAuditoria = ['¿Cambió estatus?', 'Estatus anterior', 'Fecha última actualización'];
  shMonitor.getRange(CONFIG.FILA_ENCABEZADO, 8, 1, 3).setValues([headersAuditoria]).setFontWeight('bold');
}

function actualizarResumenDependencia_(shMonitor, filasCompletas) {
  const stats = {
    SEF: { total: 0, nuevas: 0, cambiaron: 0 },
    SEE: { total: 0, nuevas: 0, cambiaron: 0 }
  };

  filasCompletas.forEach(row => {
    const dep = normalizarTexto_(row[CONFIG.COL_DEPENDENCIA]).toUpperCase();
    if (!stats[dep]) return;

    stats[dep].total++;
    const estadoCambio = normalizarTexto_(row[CONFIG.COL_CAMBIO_IDX]).toUpperCase();
    if (estadoCambio === 'NUEVO') stats[dep].nuevas++;
    else if (estadoCambio === 'SÍ' || estadoCambio === 'SI') stats[dep].cambiaron++;
  });

  const totalGeneral = stats.SEF.total + stats.SEE.total;
  const nuevasGeneral = stats.SEF.nuevas + stats.SEE.nuevas;
  const cambiaronGeneral = stats.SEF.cambiaron + stats.SEE.cambiaron;

  const tabla = [
    ['Dependencia', 'Total', 'Nuevas', 'Cambiaron estatus'],
    ['SEF', stats.SEF.total, stats.SEF.nuevas, stats.SEF.cambiaron],
    ['SEE', stats.SEE.total, stats.SEE.nuevas, stats.SEE.cambiaron],
    ['Total', totalGeneral, nuevasGeneral, cambiaronGeneral]
  ];

  const rango = shMonitor.getRange(CONFIG.RESUMEN_FILA_INICIO, CONFIG.RESUMEN_COL_INICIO, 4, 4);
  rango.setValues(tabla);
  shMonitor.getRange(CONFIG.RESUMEN_FILA_INICIO, CONFIG.RESUMEN_COL_INICIO, 1, 4)
    .setFontWeight('bold')
    .setBackground('#E8F0FE');
  shMonitor.getRange(CONFIG.RESUMEN_FILA_INICIO + 3, CONFIG.RESUMEN_COL_INICIO, 1, 4)
    .setFontWeight('bold');
}

function obtenerOCrearHoja_(ss, nombre) {
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function limpiarCuerpoHoja_(hoja, headers) {
  hoja.getRange(CONFIG.FILA_ENCABEZADO, 1, 1, CONFIG.COLS_DATOS).setValues(headers).setFontWeight('bold');
  const maxRows = hoja.getMaxRows();
  if (maxRows > CONFIG.FILA_ENCABEZADO) {
    hoja.getRange(CONFIG.FILA_ENCABEZADO + 1, 1, maxRows - CONFIG.FILA_ENCABEZADO, CONFIG.COLS_DATOS).clearContent();
  }
}

function normalizarTexto_(val) {
  return val === null || val === undefined ? '' : String(val).trim();
}