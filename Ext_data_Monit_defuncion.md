---
Fecha: 2026-12-16
última_mod: 2026-12-16
Archivo: "[[Ext_data_Monit_defuncion.js]]"
---
Se creó este `script` para poder extraer datos de la vista que necesitamos, ahora bien esto lo pudimos hacer con una version dónde extrae toda la info de la tabla, esta documentada ya es solo para los siguientes datos:
1. Dependencia
2. Subnivel educativo
3. Estatus
4. Tipo
5. Subtipo
6. Fechas
7. Folio

## 1. Descripción general

Script de JavaScript diseñado para ejecutarse **desde la consola de DevTools** del navegador. Recorre la tabla de incidencias de la plataforma (filas `tr.record-item` y sus subfilas desplegables `tr.se-dt-subrow`), extrae **7 campos específicos** por registro y genera un archivo descargable compatible con Excel y Google Sheets.

No requiere expandir manualmente las subfilas: el script lee el DOM completo, incluyendo las filas colapsadas (`class="collapse"`).

## 2. Columnas extraídas

|#|Columna|Origen en el DOM|Ejemplo|
|---|---|---|---|
|1|**Folio**|`span.se-dt-primary`|`2NHJWXO6E3`|
|2|**Subtipo de incidencia**|`div > div` dentro de `td[data-label="Tipo"]`|`BAJA POR DEFUNCIÓN`|
|3|**Estatus**|`.se-badge` dentro de `td[data-label="Estatus"]`|`Reportada`|
|4|**Fecha de registro**|`.se-dt-mono` dentro de `td[data-label="Fecha"]`|`2026-12-15 21:07`|
|5|**Clave**|Subfila `.se-dt-subrow-tile` con clave `Clave`|`07FIZ0107F`|
|6|**Subnivel educativo**|Subfila `.se-dt-subrow-tile` con clave `Subnivel educativo`|`IEEA/INEA ZONA`|
|7|**Dependencia**|Subfila `.se-dt-subrow-tile` con clave `Dependencia`|`SEF`|

> **Nota:** El _Tipo de incidencia_ (`Recursos Humanos`) y el _Estatus de pago_ (`Sin registro`) **no** se extraen en esta versión.

## 3. Requisitos
- Navegador con **DevTools** (Chrome, Edge, Firefox).
- Estar en la vista de la plataforma donde se renderiza la tabla de incidencias (con filas `tr.record-item`).
- **Conexión a internet** para cargar SheetJS desde CDN (opcional; si falla, se genera CSV).
- **No** se requiere autenticación adicional ni permisos especiales: el script corre en el contexto de la página ya autenticada.
## 4. Instalación / uso

### 4.1 Ejecución directa
1. Abre la plataforma y navega a la vista de incidencias.
2. Abre DevTools (`F12` o `Ctrl+Shift+I`).
3. Ve a la pestaña **Console**.
4. Pega el contenido completo del script y pulsa `Enter`.
5. El archivo se descargará automáticamente.
### 4.2 Como snippet reutilizable (recomendado)
1. En DevTools → pestaña **Sources** → **Snippets**.
2. Crea un nuevo snippet llamado `extraer_incidencias`.
3. Pega el script y guarda (`Ctrl+S`).
4. Para ejecutarlo: clic derecho sobre el snippet → **Run**, o `Ctrl+Enter`.
### 4.3 Salida esperada en consola

```text
✅ 23 registros extraídos
┌─────────┬──────────────┬──────────────────────┬───────────┬──────────────────┬───────────┬────────────────────┬─────────────┐
│ (index) │ Folio        │ Subtipo de incidencia│ Estatus   │ Fecha de registro│ Clave     │ Subnivel educativo │ Dependencia │
├─────────┼──────────────┼──────────────────────┼───────────┼──────────────────┼───────────┼────────────────────┼─────────────┤
│ 0       │ '2NHJWXO6E3' │ 'BAJA POR DEFUNCIÓN' │ 'Reportada'│ '2026-12-15 21:07'│ '07FIZ0107F'│ 'IEEA/INEA ZONA' │ 'SEF'       │
...
✅ XLSX descargado: incidencias_2026-12-16.xlsx
```

# 5. Estructura del script

```
┌─────────────────────────────────────────────────────────────┐
│ 1. CONFIG                                                   │
│    - FILENAME_BASE: prefijo del archivo (fecha ISO)         │
│    - CDN_XLSX: URL de SheetJS                               │
│    - HEADERS: array con las 7 columnas en orden             │
├─────────────────────────────────────────────────────────────┤
│ 2. EXTRACCIÓN                                               │
│    - Recorre tr.record-item                                 │
│    - Extrae campos de la fila principal (Folio, Subtipo,    │
│      Estatus, Fecha)                                        │
│    - Busca subfila por id "col_<Folio>"                     │
│    - Extrae Clave, Subnivel educativo, Dependencia          │
│    - Normaliza columnas faltantes a ""                      │
├─────────────────────────────────────────────────────────────┤
│ 3. EXPORTACIÓN                                              │
│    - Carga SheetJS desde CDN si no está presente            │
│    - Genera matriz AOA (array of arrays)                    │
│    - Si XLSX disponible → .xlsx con autofiltro y anchos     │
│    - Si no → .csv con BOM UTF-8 (fallback)                  │
└─────────────────────────────────────────────────────────────┘
```

## 6. Configuración
### 6.1 Cambiar el nombre del archivo

```js
const FILENAME_BASE = 'incidencias_' + new Date().toISOString().slice(0, 10);
```

El nombre por defecto es `incidencias_YYYY-MM-DD.xlsx` (o .`csv`). Para cambiarlo, edita la constante:

```js
const FILENAME_BASE = 'reporte_incidencias_diciembre';
```

## 6.2 Cambiar el CDN de SheetJS

```js
const CDN_XLSX = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
```

Si tu red bloquea jsDelivr, puedes usar:

```js
const CDN_XLSX = 'https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js';
```

### 6.3 Agregar o quitar columnas

1. Añade/elimina el nombre en el array `HEADERS`.
2. En la sección de extracción, agrega/elimina la lógica correspondiente.

**Ejemplo — añadir "Área":**

```js
const HEADERS = [
  'Folio', 'Subtipo de incidencia', 'Estatus', 'Fecha de registro',
  'Clave', 'Subnivel educativo', 'Dependencia', 'Área'   // ← nueva
];
// Dentro del forEach de td[data-label]:
} else if (label === 'Área') {
  const div = td.querySelector('div');
  rec['Área'] = div ? div.textContent.trim() : '';
}
```

**Ejemplo — añadir "CURP" (desde subfila):**

```javascript
const HEADERS = [..., 'CURP'];
// Dentro del forEach de .se-dt-subrow-tile:
if (key === 'Clave' || key === 'Subnivel educativo' ||
    key === 'Dependencia' || key === 'CURP') {   // ← añadir CURP
  rec[key] = vEl.textContent.trim().replace(/\s+/g, ' ');
}
```


## 7. Funcionamiento interno

### 7.1 Extracción de fila principal

Para cada `tr.record-item`:

- **Folio**: se lee el `span.se-dt-primary`.
    
- **Subtipo de incidencia**: se lee el primer `div > div` dentro de `td[data-label="Tipo"]` (el texto _"BAJA POR DEFUNCIÓN"_). El badge hermano (_"Recursos Humanos"_) se ignora.
    
- **Estatus**: se lee `.se-badge` dentro de `td[data-label="Estatus"]` (valor corto _"Reportada"_).
    
- **Fecha de registro**: se lee `.se-dt-mono` dentro de `td[data-label="Fecha"]`.
    

### 7.2 Localización de la subfila

La subfila se localiza por su `id`, que sigue el patrón:

```text
id="col_" + Folio
```

Ejemplo: para el folio `2NHJWXO6E3`, la subfila es `#col_2NHJWXO6E3`.

> Si en el futuro cambia el patrón de `id`, ajusta la línea:

```js
 const subrow = document.getElementById('col_' + folio);
```

### 7.3 Extracción de subfila

Dentro de la subfila, cada dato está en un `div.se-dt-subrow-tile` con dos hijos:
- `.se-dt-subrow-tile-k` → nombre del campo (clave)
- `.se-dt-subrow-tile-v` → valor

El script filtra solo las claves `Clave`, `Subnivel educativo` y `Dependencia`. El resto se ignora.

### 7.4 Generación del archivo

- Se construye una matriz `AOA` (array of arrays) con `HEADERS` como primera fila.
    
- **Con SheetJS**: se genera un `.xlsx` con:
    
    - Ancho de columnas calculado (`wch` entre 14 y 45 caracteres).
        
    - **Autofiltro** en la fila de encabezados.
        
    - Hoja llamada `Incidencias`.
        
- **Sin SheetJS**: se genera un `.csv` con:
    
    - BOM UTF‑8 (`\uFEFF`) para preservar acentos y `ñ`.
        
    - Escapado correcto de comillas, comas y saltos de línea.
        

## 8. Manejo de errores

|Situación|Comportamiento|
|---|---|
|No hay filas `tr.record-item`|Muestra `⚠️ No se encontraron filas...` y termina sin descargar.|
|Subfila no encontrada para un folio|El registro se conserva; las columnas de subfila quedan vacías (`""`).|
|CDN de SheetJS bloqueado o sin red|Cae a exportación **CSV**.|
|Campo ausente en un registro|Se normaliza a `""` para mantener la estructura de columnas.|


## 9. Limitaciones conocidas

- **Paginación**: solo exporta los registros presentes en el DOM actual. Si la tabla tiene paginación, ejecuta el script página por página y une los archivos manualmente (o adapta el script para navegar).
    
- **Carga dinámica**: si la tabla se renderiza de forma asíncrona (AJAX), asegúrate de que las filas ya estén en el DOM antes de ejecutar el script.
    
- **Cambios en el HTML**: si la plataforma modifica clases (`se-dt-primary`, `se-badge`, `se-dt-subrow-tile`, etc.) o el patrón de `id` de las subfilas, el script requerirá ajustes.
    
- **Estatus largo**: esta versión extrae el estatus **corto** (_"Reportada"_). Si necesitas el texto largo (_"La incidencia ha sido enviada formalmente..."_), consulta la sección 6.4.
    

### 6.4 Cambiar estatus corto por estatus largo (opcional)

Sustituye la línea:

```js
} else if (label === 'Estatus') {
  rec['Estatus'] = badge ? badge.textContent.trim() : '';
}
```

por:

```js
} else if (label === 'Estatus') {
  // Se deja vacío aquí; se llenará desde la subfila
}
```

Y dentro del `forEach` de `.se-dt-subrow-tile`:

```js
if (key === 'Estatus') {
  const badge = vEl.querySelector('.se-badge');
  rec['Estatus'] = badge ? badge.textContent.trim() : vEl.textContent.trim();
}
```


## 10. Ejemplo de salida

### 10.1 Vista en consola (`console.table`)

|Folio|Subtipo de incidencia|Estatus|Fecha de registro|Clave|Subnivel educativo|Dependencia|
|---|---|---|---|---|---|---|
|2NHJWXO6E3|BAJA POR DEFUNCIÓN|Reportada|2026-12-15 21:07|07FIZ0107F|IEEA/INEA ZONA|SEF|
|M8KZ2VMWVA|BAJA POR DEFUNCIÓN|Reportada|2026-12-15 21:07|07DPB3112N|PRIMARIA INDÍGENA|SEF|
|82YGUTZ2GA|BAJA POR DEFUNCIÓN|Reportada|2026-12-15 21:07|07FIZ0069T|IEEA/INEA ZONA|SEF|
|BYAOWUR746|BAJA POR DEFUNCIÓN|Reportada|2026-12-15 21:07|07EPR0084N|PRIMARIA GENERAL|SEE|

### 10.2 Archivo generado

text

incidencias_2026-12-16.xlsx
└── Hoja: "Incidencias"
    ├── Fila 1: Folio | Subtipo de incidencia | Estatus | Fecha de registro | Clave | Subnivel educativo | Dependencia
    ├── Fila 2: 2NHJWXO6E3 | BAJA POR DEFUNCIÓN | Reportada | 2026-12-15 21:07 | 07FIZ0107F | IEEA/INEA ZONA | SEF
    └── ...

---

## 11. Importar en Google Sheets

1. Abre Google Sheets.
2. **Archivo → Importar → Subir**.
3. Arrastra el `.xlsx` o `.csv`.
4. Elige **"Reemplazar hoja de cálculo"** o **"Insertar nuevas hojas"**.
5. Confirma. Los acentos, `ñ` y comillas se preservan gracias al BOM UTF‑8 (en CSV) o al formato nativo (en XLSX).

---

## 12. Mantenimiento

|Cambio en la plataforma|Ajuste necesario|
|---|---|
|Nueva clase para el folio|Actualizar `tr.querySelector('.se-dt-primary')`|
|Nuevo patrón de `id` de subfila|Actualizar `document.getElementById('col_' + folio)`|
|Cambio en `data-label` de columnas|Actualizar las condiciones `label === '...'`|
|Cambio en estructura de `.se-dt-subrow-tile`|Actualizar los selectores `.se-dt-subrow-tile-k` / `-v`|
|Se requiere una columna nueva|Añadir a `HEADERS` y a la lógica de extracción (ver §6.3)|

## 13. Licencia y autoría

Script de uso interno para extracción de datos desde la vista de incidencias. Modifícalo libremente según las necesidades del equipo.