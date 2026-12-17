---
Fecha: 2026-12-15
última_mod: 2026-12-16
Archivo: "[[Ordenar_interinos.js]]"
---
# Version 01

```js
/**
 * ORDENAMIENTO POR INTERINO
 * ------------------------------------------------------------------
 * Toma todas las filas de BD_RECEPCION (columnas A–V), las agrupa
 * por interino usando CURP y/o teléfono (union-find) para unir
 * variantes de nombre, ordena los grupos alfabéticamente por el
 * nombre representativo del interino y copia TODAS las filas
 * completas de cada interino, agregando una columna con el número
 * de fila original en BD_RECEPCION.
 *
 * Hoja origen:  BD_RECEPCION
 * Hoja destino: ORDENAMIENTO_INTERINOS
 */
function ordenamientoPorInterino() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HOJA_ORIGEN  = 'BD_RECEPCION';
  const HOJA_DESTINO = 'ORDENAMIENTO_INTERINOS';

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
  const COL_NOMBRE = 5;  // F
  const COL_CURP   = 6;  // G
  const COL_TEL    = 7;  // H

  // ---------- Normalizadores ----------
  const norm     = (v) => (v === null || v === undefined) ? '' : String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  const normCurp = (v) => norm(v).replace(/[^A-Z0-9]/g, '');
  const normTel  = (v) => norm(v).replace(/[^0-9]/g, '');

  const numFilas = datos.length - 1; // sin encabezado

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

  // ---------- PASO 2: Agrupar filas por componente ----------
  // Cada grupo: { filas: [índices base 0 en datos], nombres: Map, curps: Map, tels: Map }
  const grupos = new Map();

  for (let i = 0; i < numFilas; i++) {
    const fila = datos[i + 1];
    const nombre = norm(fila[COL_NOMBRE]);
    const curp   = normCurp(fila[COL_CURP]);
    const tel    = normTel(fila[COL_TEL]);

    if (!nombre && !curp && !tel) continue;

    const raiz = find(i);
    if (!grupos.has(raiz)) {
      grupos.set(raiz, {
        filas: [],
        nombres: new Map(),
        curps: new Map(),
        tels: new Map()
      });
    }
    const g = grupos.get(raiz);
    g.filas.push(i);
    if (nombre) g.nombres.set(nombre, (g.nombres.get(nombre) || 0) + 1);
    if (curp)   g.curps.set(curp, (g.curps.get(curp) || 0) + 1);
    if (tel)    g.tels.set(tel, (g.tels.get(tel) || 0) + 1);
  }

  // ---------- PASO 3: Nombre representativo (más frecuente) ----------
  function masFrecuente(mapa) {
    let mejor = '', max = 0;
    for (const [k, v] of mapa.entries()) {
      if (v > max) { max = v; mejor = k; }
    }
    return mejor;
  }

  const gruposArr = [];
  for (const g of grupos.values()) {
    gruposArr.push({
      nombreRepresentativo: masFrecuente(g.nombres),
      curpRepresentativa:   masFrecuente(g.curps),
      telRepresentativo:    masFrecuente(g.tels),
      filas: g.filas
    });
  }

  // ---------- PASO 4: Ordenar grupos alfabéticamente por nombre ----------
  gruposArr.sort((a, b) => {
    const na = a.nombreRepresentativo || '';
    const nb = b.nombreRepresentativo || '';
    if (na < nb) return -1;
    if (na > nb) return 1;
    // Desempate por CURP
    const ca = a.curpRepresentativa || '';
    const cb = b.curpRepresentativa || '';
    if (ca < cb) return -1;
    if (ca > cb) return 1;
    return 0;
  });

  // ---------- PASO 5: Construir salida ----------
  const encabezadosOrig = datos[0]; // A–V (22 columnas)

  // Encabezados de salida: fila original + todas las columnas A–V
  const encabezadosSalida = ['Fila original'].concat(encabezadosOrig);

  const salida = [encabezadosSalida];

  for (const g of gruposArr) {
    // Ordenar filas dentro del grupo por número de fila original (ascendente)
    const filasOrdenadas = g.filas.slice().sort((a, b) => a - b);

    for (const idx of filasOrdenadas) {
      const filaOriginal = datos[idx + 1];
      // Número de fila en BD_RECEPCION (1-based, incluyendo encabezado)
      const numFilaBD = idx + 2;
      salida.push([numFilaBD].concat(filaOriginal));
    }
  }

  // ---------- PASO 6: Escribir en hoja destino ----------
  let hojaOut = ss.getSheetByName(HOJA_DESTINO);
  if (!hojaOut) hojaOut = ss.insertSheet(HOJA_DESTINO);
  else hojaOut.clear();

  const numCols = encabezadosSalida.length;
  hojaOut.getRange(1, 1, salida.length, numCols).setValues(salida);

  // Formato
  hojaOut.getRange(1, 1, 1, numCols)
         .setFontWeight('bold')
         .setBackground('#4a86e8')
         .setFontColor('#ffffff');
  hojaOut.setFrozenRows(1);
  hojaOut.autoResizeColumns(1, numCols);

  // ---------- Resumen ----------
  const totalInterinos = gruposArr.length;
  const totalFilas = salida.length - 1;

  const filaResumen = salida.length + 2;
  hojaOut.getRange(filaResumen, 1, 3, 2).setValues([
    ['RESUMEN', ''],
    ['Interinos únicos (grupos):', totalInterinos],
    ['Filas copiadas:', totalFilas]
  ]);
  hojaOut.getRange(filaResumen, 1, 1, 2).setFontWeight('bold');

  ss.setActiveSheet(hojaOut);

  SpreadsheetApp.getUi().alert(
    `✅ Ordenamiento completado en "${HOJA_DESTINO}".\n\n` +
    `Interinos únicos (grupos): ${totalInterinos}\n` +
    `Filas copiadas: ${totalFilas}`
  );
}
```


# Version 02
- La version 02 es la estable me parece que la vamos aprobar todavia.