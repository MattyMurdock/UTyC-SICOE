/**
 * BUSCAR_completar_interinos (v2 - usando INTERINOS_UNICOS como fuente de verdad)
 * --------------------------------------------------------------------------------
 * Busca cada interino de ORDENAMIENTO_INTERINOS en la hoja INTERINOS_UNICOS y
 * sobrescribe Nombre, CURP, Teléfono, Sexo y Perfil Educativo con los datos
 * canónicos de esa hoja.
 *
 * Estrategia de matching (en orden de prioridad):
 *   1. CURP (contra la CURP canónica y contra "CURPs (todas)")
 *   2. Teléfono (contra "Teléfonos (todos)")
 *   3. Nombre (contra "Nombre del interino" y "Variantes de nombre")
 *
 * ⚠️ MODIFICA ORDENAMIENTO_INTERINOS. HAZ RESPALDO ANTES.
 */
function BUSCAR_completar_interinos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const HOJA_ORD = 'ORDENAMIENTO_INTERINOS';
  const HOJA_UNICOS = 'INTERINOS_UNICOS';

  const hojaOrd = ss.getSheetByName(HOJA_ORD);
  const hojaUnicos = ss.getSheetByName(HOJA_UNICOS);

  if (!hojaOrd) {
    SpreadsheetApp.getUi().alert(`❌ No se encontró la hoja "${HOJA_ORD}".\n\nEjecuta primero "Ordenamiento por interino".`);
    return;
  }
  if (!hojaUnicos) {
    SpreadsheetApp.getUi().alert(`❌ No se encontró la hoja "${HOJA_UNICOS}".`);
    return;
  }

  const resp = SpreadsheetApp.getUi().alert(
    '⚠️ Este script MODIFICARÁ la hoja "' + HOJA_ORD + '":\n\n' +
    '• Buscará cada interino en la hoja "' + HOJA_UNICOS + '" (fuente de verdad).\n' +
    '• Sobrescribirá Nombre, CURP, Teléfono, Sexo y Perfil con los datos canónicos.\n' +
    '• El sexo/perfil se tomarán de "dato_sexo" y "dato_perfil".\n' +
    '• No elimina filas.\n\n' +
    '¿Deseas continuar? (Asegúrate de tener respaldo)',
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (resp !== SpreadsheetApp.getUi().Button.YES) return;

  // ---------- Normalizadores ----------
  const norm     = (v) => (v === null || v === undefined) ? '' : String(v).trim().toUpperCase().replace(/\s+/g, ' ');
  const normCurp = (v) => norm(v).replace(/[^A-Z0-9]/g, '');
  const normTel  = (v) => norm(v).replace(/[^0-9]/g, '');
  const rawStr   = (v) => (v === null || v === undefined) ? '' : String(v).trim();
  const splitMulti = (v) => rawStr(v).split(/[,;\n\r|]+/).map(s => s.trim()).filter(s => s !== '');

  function findCol(header, names) {
    for (let i = 0; i < header.length; i++) {
      for (const n of names) {
        if (header[i] === norm(n)) return i;
      }
    }
    return -1;
  }

  // ---------- Leer INTERINOS_UNICOS ----------
  const datosUnicos = hojaUnicos.getDataRange().getValues();
  if (datosUnicos.length < 2) {
    SpreadsheetApp.getUi().alert(`La hoja "${HOJA_UNICOS}" no tiene datos.`);
    return;
  }

  const headerUnicos = datosUnicos[0].map(h => norm(h));
  const UC = {
    nombre:    findCol(headerUnicos, ['Nombre del interino', 'Nombre']),
    curp:      findCol(headerUnicos, ['CURP']),
    tels:      findCol(headerUnicos, ['Teléfonos (todos)', 'Telefonos (todos)']),
    curps:     findCol(headerUnicos, ['CURPs (todas)', 'CURPS (todas)']),
    variantes: findCol(headerUnicos, ['Variantes de nombre']),
    sexo:      findCol(headerUnicos, ['dato_sexo']),
    perfil:    findCol(headerUnicos, ['dato_perfil'])
  };

  if (UC.nombre < 0 || UC.curp < 0) {
    SpreadsheetApp.getUi().alert(`❌ No se encontraron columnas requeridas en "${HOJA_UNICOS}" (Nombre / CURP).`);
    return;
  }

  // ---------- Construir índices ----------
  const porCurp = new Map();
  const porTel = new Map();
  const porNombre = new Map();

  for (let i = 1; i < datosUnicos.length; i++) {
    const fila = datosUnicos[i];
    const nombreRaw = UC.nombre >= 0 ? rawStr(fila[UC.nombre]) : '';
    const nombreNorm = norm(nombreRaw);
    const curpRaw = UC.curp >= 0 ? rawStr(fila[UC.curp]) : '';
    const curpNorm = normCurp(curpRaw);

    if (!nombreRaw && !curpNorm) continue;

    const telsRaw = UC.tels >= 0 ? splitMulti(fila[UC.tels]) : [];
    const curpsRaw = UC.curps >= 0 ? splitMulti(fila[UC.curps]) : [];
    const variantesRaw = UC.variantes >= 0 ? splitMulti(fila[UC.variantes]) : [];

    const reg = {
      nombreRaw,
      nombreNorm,
      curpRaw,
      curpNorm,
      telsRaw,
      telsNorm: telsRaw.map(normTel).filter(x => x),
      sexoRaw: UC.sexo >= 0 ? rawStr(fila[UC.sexo]) : '',
      perfilRaw: UC.perfil >= 0 ? rawStr(fila[UC.perfil]) : '',
      filaUnicos: i + 1
    };

    // Indexar CURPs (canónica + todas las variantes)
    const curpsSet = new Set();
    if (curpNorm) curpsSet.add(curpNorm);
    for (const c of curpsRaw) {
      const nc = normCurp(c);
      if (nc) curpsSet.add(nc);
    }
    for (const nc of curpsSet) {
      if (!porCurp.has(nc)) porCurp.set(nc, reg);
    }

    // Indexar Teléfonos
    for (const nt of reg.telsNorm) {
      if (!porTel.has(nt)) porTel.set(nt, reg);
    }

    // Indexar Nombres (canónico + variantes)
    const nombresSet = new Set();
    if (nombreNorm) nombresSet.add(nombreNorm);
    for (const nv of variantesRaw) {
      const nn = norm(nv);
      if (nn) nombresSet.add(nn);
    }
    for (const nn of nombresSet) {
      if (!porNombre.has(nn)) porNombre.set(nn, reg);
    }
  }

  // ---------- Leer ORDENAMIENTO_INTERINOS ----------
  const datosOrd = hojaOrd.getDataRange().getValues();
  if (datosOrd.length < 2) {
    SpreadsheetApp.getUi().alert(`La hoja "${HOJA_ORD}" no tiene datos.`);
    return;
  }

  const headerOrd = datosOrd[0].map(h => norm(h));
  const OC = {
    nombre: findCol(headerOrd, ['Nombre', 'Nombre del interino']),
    curp:   findCol(headerOrd, ['Curp', 'CURP']),
    tel:    findCol(headerOrd, ['Número Telefónico', 'Numero Telefonico', 'Teléfono', 'Telefono']),
    sexo:   findCol(headerOrd, ['Sexo']),
    perfil: findCol(headerOrd, ['Perfil Educativo', 'Perfil'])
  };

  // Fallback a posiciones fijas si no se detecta por encabezado
  if (OC.nombre < 0) OC.nombre = 6;
  if (OC.curp   < 0) OC.curp   = 7;
  if (OC.tel    < 0) OC.tel    = 8;
  if (OC.sexo   < 0) OC.sexo   = 9;
  if (OC.perfil < 0) OC.perfil = 10;

  // ---------- Procesar ----------
  const cambios = [];
  const sinMatch = [];
  const stats = { nombre: 0, curp: 0, tel: 0, sexo: 0, perfil: 0 };
  let totalConMatch = 0;

  for (let i = 1; i < datosOrd.length; i++) {
    const fila = datosOrd[i];
    const nombreActualRaw = rawStr(fila[OC.nombre]);
    const nombreActualNorm = norm(nombreActualRaw);
    const curpActualNorm = normCurp(fila[OC.curp]);
    const telActualNorm = normTel(fila[OC.tel]);

    if (!nombreActualNorm && !curpActualNorm && !telActualNorm) continue;

    // Buscar coincidencia: CURP → Teléfono → Nombre
    let reg = null;
    if (curpActualNorm && porCurp.has(curpActualNorm)) {
      reg = porCurp.get(curpActualNorm);
    } else if (telActualNorm && porTel.has(telActualNorm)) {
      reg = porTel.get(telActualNorm);
    } else if (nombreActualNorm && porNombre.has(nombreActualNorm)) {
      reg = porNombre.get(nombreActualNorm);
    }

    if (!reg) {
      sinMatch.push({
        fila: i + 1,
        nombre: nombreActualRaw,
        curp: rawStr(fila[OC.curp]),
        tel: rawStr(fila[OC.tel])
      });
      continue;
    }

    totalConMatch++;

    // --- Nombre (canónico) ---
    if (reg.nombreRaw && nombreActualRaw !== reg.nombreRaw) {
      cambios.push({ fila: i, col: OC.nombre, newVal: reg.nombreRaw });
      stats.nombre++;
    }

    // --- CURP (canónica) ---
    const curpActualRaw = rawStr(fila[OC.curp]);
    if (reg.curpRaw && curpActualRaw.toUpperCase() !== reg.curpRaw.toUpperCase()) {
      cambios.push({ fila: i, col: OC.curp, newVal: reg.curpRaw });
      stats.curp++;
    }

    // --- Teléfono ---
    const telActualRaw = rawStr(fila[OC.tel]);
    if (reg.telsRaw.length > 0) {
      if (!telActualNorm) {
        // Vacío → usar el primero
        cambios.push({ fila: i, col: OC.tel, newVal: reg.telsRaw[0] });
        stats.tel++;
      } else {
        const idx = reg.telsNorm.indexOf(telActualNorm);
        if (idx >= 0) {
          // Coincide con una variante conocida → estandarizar formato
          if (telActualRaw !== reg.telsRaw[idx]) {
            cambios.push({ fila: i, col: OC.tel, newVal: reg.telsRaw[idx] });
            stats.tel++;
          }
        } else {
          // No coincide con ninguna → reemplazar por el primero
          cambios.push({ fila: i, col: OC.tel, newVal: reg.telsRaw[0] });
          stats.tel++;
        }
      }
    }

    // --- Sexo ---
    if (reg.sexoRaw) {
      const sexoActualRaw = rawStr(fila[OC.sexo]);
      if (sexoActualRaw !== reg.sexoRaw) {
        cambios.push({ fila: i, col: OC.sexo, newVal: reg.sexoRaw });
        stats.sexo++;
      }
    }

    // --- Perfil Educativo ---
    if (reg.perfilRaw) {
      const perfilActualRaw = rawStr(fila[OC.perfil]);
      if (perfilActualRaw !== reg.perfilRaw) {
        cambios.push({ fila: i, col: OC.perfil, newVal: reg.perfilRaw });
        stats.perfil++;
      }
    }
  }

  // ---------- Aplicar cambios ----------
  for (const c of cambios) {
    hojaOrd.getRange(c.fila + 1, c.col + 1).setValue(c.newVal);
  }

  // ---------- Reporte ----------
  let msg = `✅ Proceso completado en "${HOJA_ORD}" usando "${HOJA_UNICOS}".\n\n`;
  msg += `Filas con coincidencia: ${totalConMatch}\n`;
  msg += `Celdas actualizadas: ${cambios.length}\n\n`;
  msg += `• Nombre: ${stats.nombre}\n`;
  msg += `• CURP: ${stats.curp}\n`;
  msg += `• Teléfono: ${stats.tel}\n`;
  msg += `• Sexo: ${stats.sexo}\n`;
  msg += `• Perfil: ${stats.perfil}\n`;

  if (sinMatch.length > 0) {
    msg += `\n⚠️ ${sinMatch.length} filas SIN coincidencia en "${HOJA_UNICOS}":\n`;
    msg += '(mostrando hasta 10)\n';
    for (const nm of sinMatch.slice(0, 10)) {
      msg += `  • Fila ${nm.fila}: ${nm.nombre} | ${nm.curp} | ${nm.tel}\n`;
    }
  }

  SpreadsheetApp.getUi().alert(msg);
}