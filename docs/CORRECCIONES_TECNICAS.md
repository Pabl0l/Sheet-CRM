# Documentación Técnica — Correcciones y Arquitectura

Este documento detalla las correcciones críticas aplicadas al proyecto, la arquitectura de ConfigAgentes y la hoja Datos, y los problemas conocidos pendientes.

---

## 1. Correcciones críticas de lógica (9 errores)

Estos errores fueron identificados durante una revisión exhaustiva del código desde cero y corregidos en los commits `3b90a26`, `93948c9` y `5e3698f`.

### Corrección 1 — `contarClientesCRMporAgente_` leía columnas incorrectas

**Archivo:** `PanelControlYAgentes.gs`, línea 225

**Problema:** `getRange(2, 1, lastCfg - 1, 2)` leía solo 2 columnas (A y B), pero luego se accedía a `datosCfg[i][5]` (columna F = Clientes CRM). Como el array solo tenía índices 0 y 1, el acceso devolvía `undefined`, haciendo que la función siempre cayera al fallback lento de leer toda la columna W del CRM (44k+ filas).

**Solución:** Cambiado a `getRange(2, 1, lastCfg - 1, 6)` para leer columnas A-F (6 columnas), permitiendo acceder correctamente al índice 5.

```javascript
// Antes (incorrecto):
var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 2).getValues();
var conteo = parseInt(str_(datosCfg[i][5]), 10) || 0;

// Después (correcto):
var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues();
var conteo = parseInt(str_(datosCfg[i][5]), 10) || 0;
```

### Corrección 2 — `obtenerAgentesDesdeConfigAgentes_` índices desajustados

**Archivo:** `PanelControlYAgentes.gs`, líneas 167-181

**Problema:** Los encabezados reales de ConfigAgentes son: A=Nombre(0), B=Extensión(1), C=Oficina(2), D=HojaDestino(3), E=Activo(4), F=ClientesCRM(5). Pero el código leía:
- `capacidad` desde índice 4 (columna E = "Sí"/"No") → siempre NaN → 50
- `activoStr` desde índice 5 (columna F = número) → nunca "Sí" → activo siempre false
- `clientesCRM` desde índice 6 (columna G = estado Nuevo) → conteo incorrecto

**Solución:** Alineados los índices con los encabezados reales:
- `capacidad = 50` (no existe columna Capacidad en ConfigAgentes)
- `activoStr` desde índice 4 (columna E)
- `clientesCRM` desde índice 5 (columna F)

### Corrección 3 — `actualizarConteosAgentes` comparaba columna incorrecta para Activo

**Archivo:** `PanelControlYAgentes.gs`, línea 368

**Problema:** Se comparaba `datosCfg[i][5]` (columna F = Clientes CRM, un número) con `"Sí"/"No"`. Como un número nunca es igual a `"Sí"`, todas las filas se marcaban como cambiadas y se reescribían innecesariamente.

**Solución:** Cambiado a índice 4 (columna E = Activo):

```javascript
// Antes (incorrecto):
if (str_(datosCfg[i][5]) !== activoValor) {

// Después (correcto):
if (str_(datosCfg[i][4]) !== activoValor) {
```

### Corrección 4 — `configurarResumenCRM_` pasaba hoja equivocada

**Archivo:** `Datos.gs`, línea 50

**Problema:** `obtenerUltimaFilaAgente(sh)` recibía la hoja "Datos" pero buscaba nombres de agente en su columna A. La hoja "Datos" tiene etiquetas como "RESUMEN CRM", no nombres de agente, por lo que siempre devolvía 1 y la fórmula de "Total agentes" usaba un rango incorrecto.

**Solución:** Obtener ConfigAgentes desde `sh.getParent()` y pasar esa hoja a la función:

```javascript
var ss = sh.getParent();
var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
var ultimaFilaAgente = obtenerUltimaFilaAgente(shConfig);
```

### Corrección 5 — `rellenarPaisesVacios_` nunca se ejecutaba

**Archivo:** `CargaExcel.gs`, líneas 143-152

**Problema:** La condición `if (filasParaCRM.length > 0 && filaDesde && filaHasta)` se evaluaba antes de que `filaDesde` y `filaHasta` estuvieran definidas (se definían en líneas 170-175, después del bloque). Como eran `undefined`, el bloque nunca se ejecutaba.

**Solución:** Movido el bloque de relleno de países después de la definición de `filaDesde`/`filaHasta`.

### Corrección 6 — `COL` no definido en ConstantesYUtilidades.gs

**Archivo:** `ConstantesYUtilidades.gs`, línea 74

**Problema:** `Code.gs` (línea 39) y `ForzarActualizacion.gs` (líneas 73-101) usaban `COL.CELULAR`, `COL.TIPIFICACION`, `COL.COMENTARIOS`, pero `COL` solo estaba definido en `WebAppMicroSIP.gs`. Era una dependencia implícita frágil.

**Solución:** Agregado `var COL = COL_CRM;` en `ConstantesYUtilidades.gs`.

### Corrección 7 — `activo` usaba `tieneHoja` en lugar de columna E

**Archivo:** `PanelControlYAgentes.gs`, línea 200

**Problema:** El objeto retornado usaba `activo: tieneHoja` (existencia de hoja), ignorando si el agente estaba marcado como "No" en la columna E de ConfigAgentes. Un agente inactivo con hoja existente se consideraba activo.

**Solución:** `activo: esActivo` derivado de `activoStr` (columna E):

```javascript
var esActivo = (activoStr.toLowerCase() === 'sí' || activoStr.toLowerCase() === 'si' ||
  activoStr.toLowerCase() === 'yes' || activoStr === '1' || activoStr.toLowerCase() === 'true');
```

### Corrección 8 — `limpiarHojasAgentesMenu` dejaba huérfanos en CRM columna W

**Archivo:** `DuplicadosYFiltros.gs`, líneas 80-168

**Problema:** Al vaciar las hojas de agente, no se limpiaba la columna W del CRM. Los clientes quedaban con asesor asignado en W pero sin hoja de agente, rompiendo la regla "una sola asignación activa por cliente" y excluyéndolos de futuras distribuciones (filtro `!asesor`).

**Solución:** Al vaciar hojas de agente, se recolectan los números de teléfono y se limpia la columna W en CRM para esos números:

```javascript
// Recolectar números antes de vaciar
var datosHoja = sh.getRange(2, COL_CRM.NUMERO, sh.getLastRow() - 1, 1).getValues();
for (var dh = 0; dh < datosHoja.length; dh++) {
  var numHoja = normNumero(str_(datosHoja[dh][0]));
  if (numHoja) numerosHojaAVaciar.push(numHoja);
}

// Después de vaciar, limpiar W en CRM para esos números
if (numerosHojaAVaciar.length > 0) {
  // ... limpiar columna W en CRM para números huérfanos
}
```

### Corrección 9 — `onOpen` leía 44k+ filas en cada apertura

**Archivo:** `Code.gs`, líneas 138-143

**Problema:** `actualizarTotalConectadosCRM(ss)` leía toda la columna F del CRM (44k+ filas) en cada apertura de hoja, ralentizando innecesariamente `onOpen`.

**Solución:** Quitada la llamada automática de `onOpen`. El valor se calcula bajo demanda cuando se necesita (en el diálogo de Limpiar Conectados y otros lugares).

---

## 2. Correcciones de rendimiento y menú (5 problemas)

| # | Problema | Archivo | Solución |
|---|----------|---------|----------|
| M1 | `deleteRows` en bucle (una llamada API por fila) | `RedistribucionConectados.gs:407-421` | Reconstrucción en memoria (1 escritura por hoja) |
| M3 | `actualizarConteosAgentes` en `onEditColumnaW` | `ExportacionYEstandarizacion.gs:300-304` | Llamada removida |
| M4 | `configurarAgentesMenu` no en el menú | `Code.gs:127-129` | Agregado al submenú "Verificar Agentes" |
| M5 | `rellenarPaisesVaciosMenu` no en el menú | `Code.gs:126` | Agregado como ítem principal |
| M7 | `COL` duplicado en `WebAppMicroSIP.gs` | `WebAppMicroSIP.gs:14-36` | `var COL = COL_CRM;` |

---

## 3. Arquitectura de ConfigAgentes

ConfigAgentes es la hoja de configuración de agentes con **17 columnas (A-Q)**:

```
Col  Letra  Contenido              Tipo                    Fórmula
1    A      Nombre                 Estático                 -
2    B      Extensión              Estático                 -
3    C      Oficina                Estático ("Oficina 1"/"Oficina 2"/"")  -
4    D      Hoja Destino           Estático ("Nombre - EXT") -
5    E      Activo                 Estático ("Sí"/"No")      -
6    F      Clientes CRM           Fórmula                  COUNTIF(CRM!W:W; nombre)
7-13 G..M   Conteo por estado      Fórmula (7 estados)       COUNTIFS(CRM!F:F; estado; CRM!W:W; nombre)
14-17 N..Q   Conteo por país        Fórmula (4 países)        COUNTIFS(CRM!E:E; país; CRM!W:W; nombre)
```

### Estados contados (columnas G-M)
Nuevo, Conectado, En curso, Abierto, Mal momento, Not interest, Perfilado

**Nota:** No hay columna "Followup" (se considera equivalente a Perfilado).

### Países contados (columnas N-Q)
Perú, México, Chile, Otros

**Nota:** No hay columnas para Colombia, Argentina, Brasil, etc. Cualquier otro país va a "Otros".

### Fila TOTAL
Al final de ConfigAgentes, con fórmulas `SUMA` para columnas F-Q.

### Fórmulas en español
Las fórmulas usan nombres en español (CONTAR.SI, CONTAR.SI.CONJUNTO, SUMA) con separador `;`, sin espacios después del punto y coma. `getFuncName_()` y `getFormulaSep_()` detectan el locale automáticamente.

---

## 4. Hoja Datos — RESUMEN CRM

La hoja `Datos` contiene el RESUMEN CRM con fórmulas nativas de Google Sheets. Está separada de ConfigAgentes para evitar que las filas de resumen se interpreten como agentes.

| Etiqueta | Fórmula |
|----------|---------|
| Total clientes CRM | `=COUNTA(CRM!D:D)` |
| Clientes disponibles (Nuevo + sin asignar) | `=COUNTIFS(CRM!F:F;"Nuevo";CRM!W:W;"")` |
| Total Conectado | `=COUNTIF(CRM!F:F;"Conectado")` |
| Total En curso | `=COUNTIF(CRM!F:F;"En curso")` |
| Total Followup/Perfilado | `=COUNTIF(CRM!F:F;"Perfilado")` |
| Total Abierto | `=COUNTIF(CRM!F:F;"Abierto")` |
| Total Mal momento | `=COUNTIF(CRM!F:F;"Mal momento")` |
| Total Not interest | `=COUNTIF(CRM!F:F;"Not interest")` |
| Total agentes | `=COUNTIFS(ConfigAgentes!B2:B<N>;ConfigAgentes!E2:E<N>;"Sí")` |

Uso: `obtenerDatosDistribucionRapido_()` lee de esta hoja para conteo rápido sin leer columna W del CRM.

---

## 5. Hoja Errores — Registro de errores

La hoja `Errores` registra errores del sistema:

| Col | Contenido |
|-----|-----------|
| Fecha | Fecha y hora del error |
| FechaISO | Fecha en formato ISO |
| Función | Nombre de la función donde falló |
| Agente | Usuario que provocó el error |
| Teléfono | Teléfono del cliente relacionado (opcional) |
| Mensaje | Mensaje de error formateado |
| Detalles | Detalles adicionales (JSON del contexto) |

Todas las funciones principales usan `registrarErrorDetallado_(ss, nombreFuncion, err, contexto)`.

---

## 6. Menú principal (Ascend CRM)

### Ítems en orden

| Ítem | Función | Oficina |
|------|---------|---------|
| Importar nueva base | `cargarExcelMenu` | No |
| Cargar clientes | `distribuirMenu` | No |
| Marcar perfilados | `protegerPerfiladosMenu` | No |
| Limpiar Mal momento y Not interest | `limpiarMalMomentoYNotInterestMenu` | No |
| Limpiar Conectados | `limpiarConectadosMenu` (diálogo) | Sí |
| Revolver conectados entre agentes | `revolverConectadosEntreAgentesMenu` (diálogo) | Sí |
| Organizar lista por estado | `organizarListaMenu` | No |
| Rellenar países vacíos | `rellenarPaisesVaciosMenu` | No |
| Verificar Agentes (submenú) | 3 ítems | No |
| Ver auditoría | `verAuditoriaMenu` | No |
| Acerca de Ascend CRM | `acercaMenu` | No |

---

## 7. Problemas conocidos pendientes (no bloqueantes)

| # | Problema | Archivo | Riesgo |
|---|----------|---------|--------|
| M2 | `this[nombreFuncion]` en `ejecutarFuncionConOficina` | `Code.gs:358` | Depende del contexto `this`. Funciona en Apps Script pero es frágil. |
| M6 | `seleccionarOficinaYEjecutar_limpiarHojas` sin ítem de menú | `Code.gs:190-192` | Código muerto inofensivo. |
| 7-alt | Fórmula COUNTIF cuenta por nombre, no por extensión | `ConfigAgentes.gs:130` | Si dos agentes tienen el mismo nombre, se cuentan como uno. Los nombres probablemente son únicos en la práctica. |

---

## 8. Pruebas automatizadas

| Test | Archivo | Qué valida |
|------|---------|------------|
| `logic.test.js` | `tests/logic.test.js` | 16 tests de lógica pura (normNumero, estados, distribución equitativa, columnas ocultas) |
| `menu.test.js` | `tests/menu.test.js` | 15 tests de menú, referencias, estados válidos, columnas ocultas, ConfigAgentes |
| `validate-gs.js` | `tests/validate-gs.js` | Validador estático: funciones duplicadas, llamadas rotas, código muerto |
| `validar-correcciones.js` | `tests/validar-correcciones.js` | 9 validaciones estáticas de las correcciones críticas aplicadas |

Ejecutar: `node tests/*.test.js` y `node tests/validar-correcciones.js`

---

## 9. Historial de commits

| Commit | Descripción |
|--------|-------------|
| `5e3698f` | fix: corregir problemas menores (rendimiento, menu, duplicacion) |
| `93948c9` | fix: corregir errores críticos restantes (activo, huérfanos W, onOpen lento) |
| `3b90a26` | fix: corregir errores críticos de lógica en ConfigAgentes y Datos |
| `66f7af4` | feat: rediseño de menú, ConfigAgentes con fórmulas nativas y hoja Errores |
| `911bf96` | feat: Cargar clientes conectados con distribucion masiva y optimizaciones |

---

## 10. Enlaces importantes

- **Proyecto Apps Script:** https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- **GitHub repositorio:** https://github.com/Pabl0l/Sheet-CRM
- **Documentación clasp:** https://github.com/google/clasp
- **Google Apps Script (referencia):** https://developers.google.com/apps-script
