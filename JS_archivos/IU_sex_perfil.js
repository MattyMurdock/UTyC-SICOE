/**
 * IU_Sex_Perfil  (versión corregida / version 02)
 * ------------------------------------------------------------------
 * Genera un reporte de interinos únicos agrupados por:
 *   - CURP (cuando existe), y
 *   - Nombre normalizado con tokens ordenados y sin acentos
 *     (para unir variantes como 
 *      "JESÚS ALONSO SÁNCHEZ CRUZ" y
 *      "SANCHEZ CRUZ JESUS ALONSO").
 *
 *  El TELÉFONO ya NO se usa como clave de unión, porque puede ser
 *    compartido/institucional. 
 *      Se muestra como lista de teléfonos
 *      por interino, pero no fusiona a personas distintas.
 *
 * Por cada interino indica:
 *   - Total de apariciones
 *   - Titular (M) y Periodo (O): completos / faltantes
 *   - Sexo (I) faltante y dato_sexo más frecuente
 *   - Perfil educativo (J) faltante y dato_perfil más frecuente
 *   - Lista de teléfonos y CURPs encontrados en el grupo
 *
 * Hoja origen: BD_RECEPCION
 * Hoja destino: INTERINOS_UNICOS
 */
function generarReporteInterinos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HOJA_ORIGEN  = 'BD_RECEPCION';
  const HOJA_DESTINO = 'INTERINOS_UNICOS';

  const hojaBD = ss.getSheetByName(HOJA_ORIGEN);
  if (!hojaBD) {
    SpreadsheetApp.getUi().alert(`❌ No se encontró la hoja "${HOJA_ORIGEN}".`);
    return;
  }

  const datos = hojaBD.getDataRange().getValues();
  if (datos.length < 2) {
    SpreadsheetApp.getUi().alert(`La hoja "${HOJA_ORIGEN}" no tiene datos.`);
    return;
  }

  // Índices base 0
  const COL_NOMBRE  = 5;   // F  Nombre del interino
  const COL_CURP    = 6;   // G  CURP
  const COL_TEL     = 7;   // H  Teléfono
  const COL_SEXO    = 8;   // I  Sexo
  const COL_PERFIL  = 9;   // J  Perfil Educativo
  const COL_TITULAR = 12;  // M  Nombre del titular
  const COL_PERIODO = 14;  // O  Periodo de interinato

  // ---------- Normalizadores ----------
  const norm     = (v) => (v === null || v === undefined) ? '' : String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  const normCurp = (v) => norm(v).replace(/[^A-Z0-9]/g, '');
  const normTel  = (v) => norm(v).replace(/[^0-9]/g, '');

  // Nombre normalizado SIN acentos y con tokens ORDENADOS alfabéticamente.
  // Sirve para detectar variantes como "JESÚS ALONSO SÁNCHEZ CRUZ" y
  // "SANCHEZ CRUZ JESUS ALONSO" (mismos tokens, distinto orden).
  const normNameSorted = (v) => {
    if (v === null || v === undefined) return '';
    const s = String(v)
      .trim().toUpperCase()
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '') // quita acentos
      .replace(/[^A-Z ]/g, ' ')
      .replace(/\s+/g, ' ').trim();
    const tokens = s.split(' ').filter(t => t.length > 0);
    tokens.sort();
    return tokens.join(' ');
  };

  // Valores considerados "sin dato" para sexo
  const SEXO_VACIOS = new Set(['', 'NO SELECCIONADO', 'NO SELECCIONADA', 'SIN DATO', 'N/A', 'NA', '-']);

  // ---------- PASO 1: Union-Find por CURP y Nombre ordenado ----------
  // ⚠️ NO se usa el teléfono como clave de unión.
  const n = datos.length - 1;
  const padre = new Array(n);
  for (let i = 0; i < n; i++) padre[i] = i;

  function find(x) {
    while (padre[x] !== x) {
      padre[x] = padre[padre[x]];
      x = padre[x];
    }
    return x;
  }
  function union(a, b) {
    const ra = find(a), rb = find(b);
    if (ra !== rb) padre[rb] = ra;
  }

  const mapaCurp   = new Map();
  const mapaNombre = new Map();

  for (let i = 0; i < n; i++) {
    const fila = datos[i + 1];
    const nombre       = norm(fila[COL_NOMBRE]);
    const nombreSorted = normNameSorted(fila[COL_NOMBRE]);
    const curp         = normCurp(fila[COL_CURP]);

    if (!nombre && !curp) continue;

    if (curp) {
      if (mapaCurp.has(curp)) union(i, mapaCurp.get(curp));
      else mapaCurp.set(curp, i);
    }
    if (nombreSorted) {
      if (mapaNombre.has(nombreSorted)) union(i, mapaNombre.get(nombreSorted));
      else mapaNombre.set(nombreSorted, i);
    }
  }

  // ---------- PASO 2: Agrupar por componente ----------
  const grupos = new Map();

  for (let i = 0; i < n; i++) {
    const fila = datos[i + 1];
    const nombre    = norm(fila[COL_NOMBRE]);
    const curp      = normCurp(fila[COL_CURP]);
    const tel       = normTel(fila[COL_TEL]);
    const sexoRaw   = norm(fila[COL_SEXO]);
    const perfilRaw = norm(fila[COL_PERFIL]);
    const titular   = String(fila[COL_TITULAR] || '').trim();
    const periodo   = String(fila[COL_PERIODO] || '').trim();

    if (!nombre && !curp) continue;

    const raiz = find(i);
    if (!grupos.has(raiz)) {
      grupos.set(raiz, {
        nombres: new Map(),
        curps: new Map(),
        tels: new Map(),
        sexos: new Map(),
        perfiles: new Map(),
        total: 0,
        completa: 0,
        faltaTitular: 0,
        faltaPeriodo: 0,
        faltanAmbos: 0,
        faltaSexo: 0,
        faltaPerfil: 0
      });
    }
    const g = grupos.get(raiz);
    g.total++;
    if (nombre) g.nombres.set(nombre, (g.nombres.get(nombre) || 0) + 1);
    if (curp)   g.curps.set(curp, (g.curps.get(curp) || 0) + 1);
    if (tel)    g.tels.set(tel, (g.tels.get(tel) || 0) + 1);

    // Sexo
    if (SEXO_VACIOS.has(sexoRaw)) {
      g.faltaSexo++;
    } else {
      g.sexos.set(sexoRaw, (g.sexos.get(sexoRaw) || 0) + 1);
    }

    // Perfil educativo
    if (perfilRaw === '') {
      g.faltaPerfil++;
    } else {
      g.perfiles.set(perfilRaw, (g.perfiles.get(perfilRaw) || 0) + 1);
    }

    // Titular / Periodo
    const tieneTitular = titular !== '';
    const tienePeriodo = periodo !== '';

    if (tieneTitular && tienePeriodo)        g.completa++;
    else if (!tieneTitular && !tienePeriodo) g.faltanAmbos++;
    else if (!tieneTitular && tienePeriodo)  g.faltaTitular++;
    else if (tieneTitular && !tienePeriodo)  g.faltaPeriodo++;
  }

  // ---------- PASO 3: Representativos (más frecuentes) ----------
  function masFrecuente(mapa) {
    let mejor = '', max = 0;
    for (const [k, v] of mapa.entries()) {
      if (v > max) { max = v; mejor = k; }
    }
    return mejor;
  }

  const resultado = [];
  for (const g of grupos.values()) {
    resultado.push({
      nombre: masFrecuente(g.nombres),
      curp: masFrecuente(g.curps),
      telefonos: Array.from(g.tels.keys()).join(', '),
      curpsLista: Array.from(g.curps.keys()).join(', '),
      total: g.total,
      completa: g.completa,
      faltaTitular: g.faltaTitular,
      faltaPeriodo: g.faltaPeriodo,
      faltanAmbos: g.faltanAmbos,
      nombresVariantes: g.nombres.size,
      faltaSexo: g.faltaSexo,
      faltaPerfil: g.faltaPerfil,
      datoSexo: masFrecuente(g.sexos),
      datoPerfil: masFrecuente(g.perfiles)
    });
  }

  resultado.sort((a, b) => b.total - a.total);

  // ---------- PASO 4: Escribir salida ----------
  let hojaOut = ss.getSheetByName(HOJA_DESTINO);
  if (!hojaOut) hojaOut = ss.insertSheet(HOJA_DESTINO);
  else hojaOut.clear();

  const encabezados = [
    'Nombre del interino',
    'CURP',
    'Teléfonos (todos)',
    'CURPs (todas)',
    'Total apariciones',
    'Completas (titular+periodo)',
    'Falta titular',
    'Falta periodo',
    'Faltan ambos',
    'Variantes de nombre',
    'Total falta sexo',
    'Total falta perfil',
    'dato_sexo',
    'dato_perfil'
  ];

  const salida = [encabezados];
  for (const r of resultado) {
    salida.push([
      r.nombre,
      r.curp,
      r.telefonos,
      r.curpsLista,
      r.total,
      r.completa,
      r.faltaTitular,
      r.faltaPeriodo,
      r.faltanAmbos,
      r.nombresVariantes,
      r.faltaSexo,
      r.faltaPerfil,
      r.datoSexo,
      r.datoPerfil
    ]);
  }

  hojaOut.getRange(1, 1, salida.length, encabezados.length).setValues(salida);
  hojaOut.getRange(1, 1, 1, encabezados.length)
         .setFontWeight('bold')
         .setBackground('#4a86e8')
         .setFontColor('#ffffff');
  hojaOut.setFrozenRows(1);
  hojaOut.autoResizeColumns(1, encabezados.length);

  // Resumen al final
  const totalUnicos       = resultado.length;
  const totalRegistros    = resultado.reduce((s, r) => s + r.total, 0);
  const totalCompletas    = resultado.reduce((s, r) => s + r.completa, 0);
  const totalFaltaTitular = resultado.reduce((s, r) => s + r.faltaTitular, 0);
  const totalFaltaPeriodo = resultado.reduce((s, r) => s + r.faltaPeriodo, 0);
  const totalFaltanAmbos  = resultado.reduce((s, r) => s + r.faltanAmbos, 0);
  const totalFaltaSexo    = resultado.reduce((s, r) => s + r.faltaSexo, 0);
  const totalFaltaPerfil  = resultado.reduce((s, r) => s + r.faltaPerfil, 0);

  const filaResumen = salida.length + 2;
  const resumen = [
    ['RESUMEN', ''],
    ['Interinos únicos:', totalUnicos],
    ['Total de apariciones procesadas:', totalRegistros],
    ['Apariciones completas (titular+periodo):', totalCompletas],
    ['Apariciones que les falta titular:', totalFaltaTitular],
    ['Apariciones que les falta periodo:', totalFaltaPeriodo],
    ['Apariciones que les faltan ambos:', totalFaltanAmbos],
    ['Apariciones que les falta sexo:', totalFaltaSexo],
    ['Apariciones que les falta perfil:', totalFaltaPerfil]
  ];
  hojaOut.getRange(filaResumen, 1, resumen.length, 2).setValues(resumen);
  hojaOut.getRange(filaResumen, 1, 1, 2).setFontWeight('bold');

  ss.setActiveSheet(hojaOut);

  SpreadsheetApp.getUi().alert(
    `✅ Reporte generado en "${HOJA_DESTINO}".\n\n` +
    `Interinos únicos: ${totalUnicos}\n` +
    `Apariciones totales: ${totalRegistros}\n` +
    `Completas: ${totalCompletas}\n` +
    `Falta titular: ${totalFaltaTitular}\n` +
    `Falta periodo: ${totalFaltaPeriodo}\n` +
    `Faltan ambos: ${totalFaltanAmbos}\n` +
    `Falta sexo: ${totalFaltaSexo}\n` +
    `Falta perfil: ${totalFaltaPerfil}`
  );
}