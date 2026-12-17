(async () => {
  // ================== CONFIG ==================
  // AQUI SE CAMBIA EL NOMBRE PARA EL ARCHIVO Y SE AÑADE LA FECHA
  const FILENAME_BASE = 'Monitor_incidencias_' + new Date().toISOString().slice(0, 10);
  const CDN_XLSX = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';

  // Columnas que queremos, en este orden
  const HEADERS = [
    'Folio',
    'Subtipo de incidencia',
    'Estatus',
    'Fecha de registro',
    'Clave',
    'Subnivel educativo',
    'Dependencia'
  ];

  // ============== 1) EXTRACCIÓN ==============
  const records = [];
  const mainRows = document.querySelectorAll('tr.record-item');

  if (mainRows.length === 0) {
    console.warn('⚠️ No se encontraron filas "tr.record-item". ¿Estás en la vista correcta?');
    return;
  }

  mainRows.forEach(tr => {
    const rec = {};

    // --- Folio (span principal) ---
    const folioEl = tr.querySelector('.se-dt-primary');
    const folio = folioEl ? folioEl.textContent.trim() : '';
    rec['Folio'] = folio;

    // --- Celdas principales con data-label ---
    tr.querySelectorAll('td[data-label]').forEach(td => {
      const label = td.dataset.label;
      const badge = td.querySelector('.se-badge');
      const mono  = td.querySelector('.se-dt-mono');

      if (label === 'Tipo') {
        // Subtipo = primer div interno (BAJA POR DEFUNCIÓN)
        const subtipoDiv = td.querySelector('div > div');
        rec['Subtipo de incidencia'] = subtipoDiv ? subtipoDiv.textContent.trim() : '';
      } else if (label === 'Estatus') {
        // Estatus corto (Reportada)
        rec['Estatus'] = badge ? badge.textContent.trim() : '';
      } else if (label === 'Fecha') {
        rec['Fecha de registro'] = mono ? mono.textContent.trim() : '';
      }
      // Área, Empleado, Pago → ignorados
    });

    // --- Subfila de detalle (id = "col_" + Folio) ---
    const subrow = document.getElementById('col_' + folio);
    if (subrow) {
      subrow.querySelectorAll('.se-dt-subrow-tile').forEach(tile => {
        const kEl = tile.querySelector('.se-dt-subrow-tile-k');
        const vEl = tile.querySelector('.se-dt-subrow-tile-v');
        if (!kEl || !vEl) return;

        const key = kEl.textContent.trim();

        // Solo extraemos las claves que nos interesan
        if (key === 'Clave' || key === 'Subnivel educativo' || key === 'Dependencia') {
          const value = vEl.textContent.trim().replace(/\s+/g, ' ');
          rec[key] = value;
        }
      });
    }

    // Asegurar que existan todas las columnas (aunque vacías)
    HEADERS.forEach(h => { if (!(h in rec)) rec[h] = ''; });

    records.push(rec);
  });

  console.log(`✅ ${records.length} registros extraídos`);
  console.table(records.slice(0, 5));

  // ============== 2) EXPORTAR ==============
  const loadScript = (src) => new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = src; s.onload = res; s.onerror = rej;
    document.head.appendChild(s);
  });

  let hasXLSX = typeof XLSX !== 'undefined';
  if (!hasXLSX) {
    try { await loadScript(CDN_XLSX); hasXLSX = typeof XLSX !== 'undefined'; }
    catch (e) { hasXLSX = false; }
  }

  const aoa = [HEADERS, ...records.map(r => HEADERS.map(h => r[h] ?? ''))];

  if (hasXLSX) {
    // ----- XLSX -----
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = HEADERS.map(h => ({ wch: Math.min(Math.max(h.length + 4, 14), 45) }));
    ws['!autofilter'] = {
      ref: XLSX.utils.encode_range({
        s: { c: 0, r: 0 },
        e: { c: HEADERS.length - 1, r: records.length }
      })
    };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Incidencias');
    XLSX.writeFile(wb, FILENAME_BASE + '.xlsx');
    console.log('✅ XLSX descargado:', FILENAME_BASE + '.xlsx');
  } else {
    // ----- CSV fallback (compatible Google Sheets) -----
    const esc = v => {
      const s = String(v ?? '');
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    };
    const csv = '\uFEFF' + aoa.map(r => r.map(esc).join(',')).join('\r\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = FILENAME_BASE + '.csv';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
    console.log('✅ CSV descargado (fallback). Ábrelo con Google Sheets.');
  }
})();