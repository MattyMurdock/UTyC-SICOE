/**
 * Llenar_Eliminar_interinos
 * ------------------------------------------------------------------
 * 1) Usa ORDENAMIENTO_INTERINOS (que tiene columna "Fila original")
 *    para completar en BD_RECEPCION las celdas vacías de:
 *      - Nombre (F), CURP (G), Teléfono (H), Sexo (I), Perfil (J)
 *    localizando cada registro por su número de fila original.
 *
 * 2) Después, para cada interino en BD_RECEPCION, si hay más de 1
 *    fila con titular (M) y periodo (O) AMBOS vacíos, conserva 1 y
 *    elimina las demás. Las filas con titular, con periodo, o con
 *    ambos, se conservan siempre.
 *
 * ⚠️ MODIFICA BD_RECEPCION (completa celdas y elimina filas).
 *    HAZ RESPALDO ANTES.
 */
function Llenar_Eliminar_interinos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HOJA_BD     = 'BD_RECEPCION';
  const HOJA_ORDEN  = 'ORDENAMIENTO_INTERINOS';

  const hojaBD    = ss.getSheetByName(HOJA_BD);
  const hojaOrden = ss.getSheetByName(HOJA_ORDEN);

  if (!hojaBD)    { SpreadsheetApp.getUi().alert(`❌ No se encontró "${HOJA_BD}".`); return; }
  if (!hojaOrden) { SpreadsheetApp.getUi().alert(`❌ No se encontró "${HOJA_ORDEN}". Ejecuta primero "Ordenamiento por interino".`); return; }

  const datosBD    = hojaBD.getDataRange().getValues();
  const datosOrden = hojaOrden.getDataRange().getValues();

  if (datosBD.length < 2)    { SpreadsheetApp.getUi().alert(`La hoja "${HOJA_BD}" no tiene datos.`); return; }
  if (datosOrden.length < 2) { SpreadsheetApp.getUi().alert(`La hoja "${HOJA_ORDEN}" no tiene datos.`); return; }

  // ---------- Confirmación ----------
  const resp = SpreadsheetApp.getUi().alert(
    '⚠️ Este script MODIFICARÁ la hoja "' + HOJA_BD + '":\n\n' +
    '1) Completará celdas vacías (Nombre, CURP, Teléfono, Sexo, Perfil)\n' +
    '   usando ORDENAMIENTO_INTERINOS.\n' +
    '2) Eliminará filas duplicadas donde titular y periodo estén\n' +
    '   AMBOS vacíos, conservando solo 1 por interino.\n\n' +
    '¿Deseas continuar? (Asegúrate de tener respaldo)',
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (resp !== SpreadsheetApp.getUi().Button.YES) return;

  // ---------- Índices en BD_RECEPCION (base 0) ----------
  const BD = {
    NOMBRE:  5,   // F
    CURP:    6,   // G
    TEL:     7,   // H
    SEXO:    8,   // I
    PERFIL:  9,   // J
    TITULAR: 12,  // M
    PERIODO: 14   // O
  };

  // ---------- Índices en ORDENAMIENTO_INTERINOS (base 0) ----------
  // Col 0 = "Fila original"
  // Col 1 = Gr (A original)
  // ...
  // F original (Nombre)   -> 6
  // G original (CURP)     -> 7
  // H original (Teléfono) -> 8
  // I original (Sexo)     -> 9
  // J original (Perfil)   -> 10
  const ORD = {
    FILA_ORIG: 0,
    NOMBRE:    6,
    CURP:      7,
    TEL:       8,
    SEXO:      9,
    PERFIL:    10
  };

  // ---------- Normalizadores ----------
  const norm     = (v) => (v === null || v === undefined) ? '' : String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  const SEXO_VACIOS = new Set(['', 'NO SELECCIONADO', 'NO SELECCIONADA', 'SIN DATO', 'N/A', 'NA', '-']);

  function formatSexo(v) {
    const s = norm(v);
    if (s === 'HOMBRE') return 'Hombre';
    if (s === 'MUJER')  return 'Mujer';
    return (v === null || v === undefined) ? '' : String(v).trim();
  }

  // ---------- PASO 1: Mapa fila original -> valores representativos ----------
  // Recorremos ORDENAMIENTO_INTERINOS y para cada "Fila original" guardamos
  // los valores de Nombre/CURP/Tel/Sexo/Perfil tal como vienen ahí.
  const porFilaOriginal = new Map(); // numFilaBD (1-based) -> {nombre, curp, tel, sexo, perfil}

  for (let i = 1; i < datosOrden.length; i++) {
    const r = datosOrden[i];
    const filaOrig = Number(r[ORD.FILA_ORIG]);
    if (!filaOrig || isNaN(filaOrig)) continue;

    porFilaOriginal.set(filaOrig, {
      nombre: String(r[ORD.NOMBRE] || '').trim(),
      curp:   String(r[ORD.CURP]   || '').trim(),
      tel:    String(r[ORD.TEL]    || '').trim(),
      sexo:   String(r[ORD.SEXO]   || '').trim(),
      perfil: String(r[ORD.PERFIL] || '').trim()
    });
  }

  // ---------- PASO 2: Completar celdas vacías en BD_RECEPCION ----------
  const cambios = []; // [filaIdx0, colIdx, valor]

  for (let i = 1; i < datosBD.length; i++) {
    const numFilaBD = i + 1; // 1-based incluyendo encabezado
    const rep = porFilaOriginal.get(numFilaBD);
    if (!rep) continue;

    const fila = datosBD[i];

    // Nombre
    if (String(fila[BD.NOMBRE] || '').trim() === '' && rep.nombre) {
      cambios.push([i, BD.NOMBRE, rep.nombre]);
    }
    // CURP
    if (String(fila[BD.CURP] || '').trim() === '' && rep.curp) {
      cambios.push([i, BD.CURP, rep.curp]);
    }
    // Teléfono
    if (String(fila[BD.TEL] || '').trim() === '' && rep.tel) {
      cambios.push([i, BD.TEL, rep.tel]);
    }
    // Sexo
    const sexoActual = norm(fila[BD.SEXO]);
    if (SEXO_VACIOS.has(sexoActual) && rep.sexo) {
      cambios.push([i, BD.SEXO, formatSexo(rep.sexo)]);
    }
    // Perfil
    if (String(fila[BD.PERFIL] || '').trim() === '' && rep.perfil) {
      cambios.push([i, BD.PERFIL, rep.perfil]);
    }
  }

  // Aplicar cambios de celda ANTES de eliminar filas
  for (const [filaIdx, colIdx, valor] of cambios) {
    hojaBD.getRange(filaIdx + 1, colIdx + 1).setValue(valor);
  }

  // Refrescar datosBD tras los cambios (para el paso de eliminación)
  const datosBD2 = hojaBD.getDataRange().getValues();

  // ---------- PASO 3: Detectar filas a eliminar ----------
  // Agrupamos por interino usando CURP normalizada (o teléfono, o nombre)
  // tal como vienen ya completos en BD_RECEPCION.
  const normCurp = (v) => norm(v).replace(/[^A-Z0-9]/g, '');
  const normTel  = (v) => norm(v).replace(/[^0-9]/g, '');

  const grupos = new Map(); // clave -> { filasVacias: [idx0], total: n }

  for (let i = 1; i < datosBD2.length; i++) {
    const fila = datosBD2[i];
    const nombre = norm(fila[BD.NOMBRE]);
    const curp   = normCurp(fila[BD.CURP]);
    const tel    = normTel(fila[BD.TEL]);

    if (!nombre && !curp && !tel) continue;

    // Clave de persona: CURP si existe, si no teléfono, si no nombre
    let clave;
    if (curp)      clave = 'C:' + curp;
    else if (tel)  clave = 'T:' + tel;
    else           clave = 'N:' + nombre;

    if (!grupos.has(clave)) {
      grupos.set(clave, { filasVacias: [], total: 0 });
    }
    const g = grupos.get(clave);
    g.total++;

    const titular = String(fila[BD.TITULAR] || '').trim();
    const periodo = String(fila[BD.PERIODO] || '').trim();

    if (titular === '' && periodo === '') {
      g.filasVacias.push(i);
    }
  }

  const filasAEliminar = new Set();

  for (const g of grupos.values()) {
    // Regla: si hay más de 1 fila con titular y periodo AMBOS vacíos,
    // conservar la primera y eliminar las demás.
    if (g.filasVacias.length > 1) {
      for (let k = 1; k < g.filasVacias.length; k++) {
        filasAEliminar.add(g.filasVacias[k]);
      }
    }
  }

  // ---------- PASO 4: Eliminar filas (de abajo hacia arriba) ----------
  const filasOrdenadas = Array.from(filasAEliminar).sort((a, b) => b - a);
  for (const idx of filasOrdenadas) {
    hojaBD.deleteRow(idx + 1); // idx es 0-based en datosBD2; +1 por encabezado
  }

  // ---------- Reporte ----------
  const porTipo = { nombre: 0, curp: 0, tel: 0, sexo: 0, perfil: 0 };
  for (const [, colIdx] of cambios) {
    if (colIdx === BD.NOMBRE) porTipo.nombre++;
    else if (colIdx === BD.CURP) porTipo.curp++;
    else if (colIdx === BD.TEL) porTipo.tel++;
    else if (colIdx === BD.SEXO) porTipo.sexo++;
    else if (colIdx === BD.PERFIL) porTipo.perfil++;
  }

  SpreadsheetApp.getUi().alert(
    `✅ Proceso "Llenar_Eliminar_interinos" completado.\n\n` +
    `• Celdas completadas: ${cambios.length}\n` +
    `   - Nombre: ${porTipo.nombre}\n` +
    `   - CURP: ${porTipo.curp}\n` +
    `   - Teléfono: ${porTipo.tel}\n` +
    `   - Sexo: ${porTipo.sexo}\n` +
    `   - Perfil: ${porTipo.perfil}\n\n` +
    `• Filas eliminadas (duplicados vacíos): ${filasAEliminar.size}\n\n` +
    `Revisa la hoja "${HOJA_BD}".`
  );
}