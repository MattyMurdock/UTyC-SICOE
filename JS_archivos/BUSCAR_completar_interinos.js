/**
 * BUSCAR_completar_interinos  (versión sobre ORDENAMIENTO_INTERINOS)
 * ------------------------------------------------------------------
 * Recorre ORDENAMIENTO_INTERINOS (que tiene una columna extra
 * "Fila original" al inicio, por lo que A=0, B=1, ..., y las columnas
 * de datos están desplazadas +1 respecto a BD_RECEPCION).
 *
 * Agrupa por interino (union-find con CURP y teléfono) y completa en
 * CADA fila los datos faltantes de:
 *   - Nombre del interino (F -> índice 6)
 *   - CURP             (G -> índice 7)
 *   - Teléfono         (H -> índice 8)
 *   - Sexo             (I -> índice 9)  -> se escribe "Hombre"/"Mujer"
 *   - Perfil Educativo (J -> índice 10)
 *
 * El valor a completar es el MÁS FRECUENTE dentro del grupo.
 *
 * ⚠️ MODIFICA ORDENAMIENTO_INTERINOS. HAZ RESPALDO ANTES.
 *    (No elimina filas; solo escribe en celdas vacías.)
 * THis is una copia del original
 */
function BUSCAR_completar_interinos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HOJA = 'ORDENAMIENTO_INTERINOS';

  const hoja = ss.getSheetByName(HOJA);
  if (!hoja) {
    SpreadsheetApp.getUi().alert(`❌ No se encontró la hoja "${HOJA}".\n\nEjecuta primero "Ordenamiento por interino".`);
    return;
  }

  const datos = hoja.getDataRange().getValues();
  if (datos.length < 2) {
    SpreadsheetApp.getUi().alert(`La hoja "${HOJA}" no tiene datos.`);
    return;
  }

  // ---------- Confirmación ----------
  const resp = SpreadsheetApp.getUi().alert(
    '⚠️ Este script MODIFICARÁ la hoja "' + HOJA + '":\n\n' +
    '• Completará celdas vacías de Nombre (F), CURP (G), Teléfono (H),\n' +
    '  Sexo (I) y Perfil Educativo (J) con el valor más frecuente de\n' +
    '  cada interino.\n' +
    '• El sexo se escribirá como "Hombre" o "Mujer".\n' +
    '• No elimina filas.\n\n' +
    '¿Deseas continuar? (Asegúrate de tener respaldo)',
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (resp !== SpreadsheetApp.getUi().Button.YES) return;

  // ---------- Índices base 0 (con columna extra al inicio) ----------
  // Col A = "Fila original" (índice 0)
  // Col B = Gr             (índice 1)
  // ...
  // F original (Nombre)   -> índice 6
  // G original (CURP)     -> índice 7
  // H original (Teléfono) -> índice 8
  // I original (Sexo)     -> índice 9
  // J original (Perfil)   -> índice 10
  const COL_NOMBRE = 6;   // F
  const COL_CURP   = 7;   // G
  const COL_TEL    = 8;   // H
  const COL_SEXO   = 9;   // I
  const COL_PERFIL = 10;  // J

  // ---------- Normalizadores ----------
  const norm     = (v) => (v === null || v === undefined) ? '' : String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  const normCurp = (v) => norm(v).replace(/[^A-Z0-9]/g, '');
  const normTel  = (v) => norm(v).replace(/[^0-9]/g, '');

  function formatSexo(v) {
    const s = norm(v);
    if (s === 'HOMBRE') return 'Hombre';
    if (s === 'MUJER')  return 'Mujer';
    return (v === null || v === undefined) ? '' : String(v).trim();
  }

  const SEXO_VACIOS = new Set(['', 'NO SELECCIONADO', 'NO SELECCIONADA', 'SIN DATO', 'N/A', 'NA', '-']);

  const numFilas = datos.length - 1;

  // ---------- PASO 1: Union-Find por CURP y Teléfono ----------
  const padre = new Array(numFilas);
  for (let i = 0; i < numFilas; i++) padre[i] = i;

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

  const mapaCurp = new Map();
  const mapaTel  = new Map();

  for (let i = 0; i < numFilas; i++) {
    const fila = datos[i + 1];
    const nombre = norm(fila[COL_NOMBRE]);
    const curp   = normCurp(fila[COL_CURP]);
    const tel    = normTel(fila[COL_TEL]);

    if (!nombre && !curp && !tel) continue;

    if (curp) {
      if (mapaCurp.has(curp)) union(i, mapaCurp.get(curp));
      else mapaCurp.set(curp, i);
    }
    if (tel) {
      if (mapaTel.has(tel)) union(i, mapaTel.get(tel));
      else mapaTel.set(tel, i);
    }
  }

  // ---------- PASO 2: Acumular valores por grupo ----------
  const grupos = new Map();

  for (let i = 0; i < numFilas; i++) {
    const fila = datos[i + 1];
    const nombre = norm(fila[COL_NOMBRE]);
    const curp   = normCurp(fila[COL_CURP]);
    const tel    = normTel(fila[COL_TEL]);
    const sexoRaw = norm(fila[COL_SEXO]);
    const perfilRaw = norm(fila[COL_PERFIL]);

    if (!nombre && !curp && !tel) continue;

    const raiz = find(i);
    if (!grupos.has(raiz)) {
      grupos.set(raiz, {
        nombres: new Map(),
        curps: new Map(),
        tels: new Map(),
        sexos: new Map(),
        perfiles: new Map()
      });
    }
    const g = grupos.get(raiz);

    if (nombre) g.nombres.set(nombre, (g.nombres.get(nombre) || 0) + 1);
    if (curp)   g.curps.set(curp, (g.curps.get(curp) || 0) + 1);
    if (tel)    g.tels.set(tel, (g.tels.get(tel) || 0) + 1);

    if (!SEXO_VACIOS.has(sexoRaw)) {
      const prev = g.sexos.get(sexoRaw) || { count: 0, valor: formatSexo(fila[COL_SEXO]) };
      prev.count++;
      g.sexos.set(sexoRaw, prev);
    }
    if (perfilRaw !== '') {
      g.perfiles.set(perfilRaw, (g.perfiles.get(perfilRaw) || 0) + 1);
    }
  }

  // ---------- PASO 3: Valor más frecuente por grupo ----------
  function masFrecuente(mapa) {
    let mejor = '', max = 0;
    for (const [k, v] of mapa.entries()) {
      if (v > max) { max = v; mejor = k; }
    }
    return mejor;
  }
  function masFrecuenteSexo(mapa) {
    let mejorValor = '', max = 0;
    for (const [, obj] of mapa.entries()) {
      if (obj.count > max) { max = obj.count; mejorValor = obj.valor; }
    }
    return mejorValor;
  }

  const representativos = new Map();
  for (const [raiz, g] of grupos.entries()) {
    representativos.set(raiz, {
      nombre: masFrecuente(g.nombres),
      curp:   masFrecuente(g.curps),
      tel:    masFrecuente(g.tels),
      sexo:   masFrecuenteSexo(g.sexos),
      perfil: masFrecuente(g.perfiles)
    });
  }

  // ---------- PASO 4: Detectar celdas a completar ----------
  const cambios = []; // [filaIdx (0-based en datos), colIdx, valor]

  for (let i = 0; i < numFilas; i++) {
    const fila = datos[i + 1];
    const nombre = norm(fila[COL_NOMBRE]);
    const curp   = normCurp(fila[COL_CURP]);
    const tel    = normTel(fila[COL_TEL]);

    if (!nombre && !curp && !tel) continue;

    const raiz = find(i);
    const rep = representativos.get(raiz);
    if (!rep) continue;

    if (String(fila[COL_NOMBRE] || '').trim() === '' && rep.nombre) {
      cambios.push([i, COL_NOMBRE, rep.nombre]);
    }
    if (String(fila[COL_CURP] || '').trim() === '' && rep.curp) {
      cambios.push([i, COL_CURP, rep.curp]);
    }
    if (String(fila[COL_TEL] || '').trim() === '' && rep.tel) {
      cambios.push([i, COL_TEL, rep.tel]);
    }
    const sexoActual = norm(fila[COL_SEXO]);
    if (SEXO_VACIOS.has(sexoActual) && rep.sexo) {
      cambios.push([i, COL_SEXO, rep.sexo]);
    }
    if (String(fila[COL_PERFIL] || '').trim() === '' && rep.perfil) {
      cambios.push([i, COL_PERFIL, rep.perfil]);
    }
  }

  // ---------- PASO 5: Aplicar cambios ----------
  // filaIdx es 0-based dentro de datos (datos[0] = encabezado),
  // así que la fila real en la hoja es filaIdx + 2.
  for (const [filaIdx, colIdx, valor] of cambios) {
    hoja.getRange(filaIdx + 2, colIdx + 1).setValue(valor);
  }

  // ---------- Reporte ----------
  const porTipo = { nombre: 0, curp: 0, tel: 0, sexo: 0, perfil: 0 };
  for (const [, colIdx] of cambios) {
    if (colIdx === COL_NOMBRE) porTipo.nombre++;
    else if (colIdx === COL_CURP) porTipo.curp++;
    else if (colIdx === COL_TEL) porTipo.tel++;
    else if (colIdx === COL_SEXO) porTipo.sexo++;
    else if (colIdx === COL_PERFIL) porTipo.perfil++;
  }

  SpreadsheetApp.getUi().alert(
    `✅ Proceso "BUSCAR_completar_interinos" completado en "${HOJA}".\n\n` +
    `Celdas completadas: ${cambios.length}\n\n` +
    `• Nombre: ${porTipo.nombre}\n` +
    `• CURP: ${porTipo.curp}\n` +
    `• Teléfono: ${porTipo.tel}\n` +
    `• Sexo: ${porTipo.sexo}\n` +
    `• Perfil: ${porTipo.perfil}\n\n` +
    `Revisa la hoja "${HOJA}".`
  );
}
