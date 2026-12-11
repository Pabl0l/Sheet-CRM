# 📊 DIAGRAMA DE FLUJO — ASCEND SHEETS CRM
## Parte 3: Análisis de funciones inútiles, vacías o duplicadas

---

## 🔴 FUNCIONES INÚTILES / NO HACEN NADA (candidatas a eliminar)

### 1. `procesarTextoClientes(texto)` — CargaExcel.gs (línea 241)
**Estado:** LEGACY, explícitamente marcada como no usada.  
**Qué hace:** Solo muestra un `ui.alert()` diciendo que fue reemplazada por carga de archivo. No procesa nada.  
**Recomendación:** ELIMINAR. No está referenciada en ningún menú ni llamada desde HTML.

### 2. `sincronizarAutomatico()` — TriggersYProteccion.gs (línea 68)
**Estado:** Trigger programado cada hora, pero **no sincroniza nada real**.  
**Qué hace:** Solo registra una entrada de auditoría `SYNC_AUTOMATICO_TRIGGER` y termina. No llama a ninguna lógica de sincronización.  
**Recomendación:** ELIMINAR o implementar la sincronización real (ej. llamar `sincronizarMicroSIPMenu` lógica sin UI).

### 3. Líneas muertas en `exportarReporteMenu()` — ExportacionYEstandarizacion.gs (líneas 26, 66, 67)
```javascript
csv === '' ? '' : null;
csv === null ? '' : null;
```
**Estado:** Expresiones que no asignan nada, no tienen efecto.  
**Recomendación:** ELIMINAR esas 3 líneas (código muerto).

---

## 🟡 FUNCIONES DUPLICADAS / WRAPPERS REDUNDANTOS

Estas funciones públicas son solo "wrappers" de 2 líneas que llaman a una versión privada con guión bajo. No aportan lógica propia, solo exponen la función a `google.script.run` o al menú.

| Función pública | Llama a | Archivo | ¿Se justifica? |
|-----------------|---------|---------|----------------|
| `guardarConfigAgente(ext,cap,act)` | `guardarConfigAgente_` | ConfigAgentes.gs | ⚠️ Parcial: se expone para HTML, podría llamarse directamente el `_` |
| `obtenerConfigAgente(ext)` | `obtenerConfigAgente_` | ConfigAgentes.gs | ⚠️ Parcial: idem |
| `obtenerDatosDistribucionRapido()` | `obtenerDatosDistribucionRapido_` | DistribucionAgentes.gs | ⚠️ Parcial: expone para HTML |
| `contarDuplicadosCRM(numeros)` | `contarDuplicadosCRM_` | CargaExcel.gs | ⚠️ Parcial: expone para HTML pre-importación |
| `contarClientesCRMporAgente(nomExt)` | `contarClientesCRMporAgente_` | PanelControlYAgentes.gs | ⚠️ Parcial: expone para HTML |
| `obtenerAgentesDesdeConfigAgentes()` | `obtenerAgentesDesdeConfigAgentes_` | PanelControlYAgentes.gs | ⚠️ Parcial: expone para HTML |
| `subirYLeerExcelWrapper(b64, nom)` | `subirYLeerExcel_` | Code.gs | ✅ Justificada: es el punto de entrada desde HTML (CargaExcel.html) |

**Recomendación:** Mantener solo los wrappers que realmente se exponen al HTML mediante `google.script.run`. Los demás pueden renombrarse eliminando el `_` y quitando el wrapper.

---

## 🟡 FUNCIONES DUPLICADAS EN LÓGICA (mismo propósito, 2 implementaciones)

### `normNumero(v)` vs `norm_(v)`
- `normNumero` en ConstantesYUtilidades.gs (línea 84)
- `norm_` en WebAppMicroSIP.gs (línea 46)
- Ambas hacen exactamente lo mismo: `str_(v).replace(/[^0-9]/g, '')`
- **Recomendación:** Usar solo `normNumero` en todo el proyecto.

### `findSheetByExtension_` vs `findSheetByExtensionWeb_`
- HojasAgentes.gs (línea 14)
- WebAppMicroSIP.gs (línea 58)
- Lógica idéntica (diferencia solo el nombre del archivo).
- **Recomendación:** Reutilizar una sola.

### `registrarAuditoria_` vs `registrarAuditoriaCode_`
- Auditoria.gs (línea 23)
- WebAppMicroSIP.gs (línea 297)
- Ambas escriben en la hoja "Auditoría" con las mismas 7 columnas. La versión Code_ usa `new Date().toISOString()` en lugar de `fechaISO()`.
- **Recomendación:** Unificar en `registrarAuditoria_`.

### `obtenerAgentesDesdeHojas()` vs `obtenerAgentesDesdeConfigAgentes_()`
- Ambas devuelven lista de agentes. La primera lee hojas + columna W CRM; la segunda lee ConfigAgentes + existencia de hojas. Sirven para contextos diferentes (UI completa vs UI rápida), pero hay solapamiento.
- **Recomendación:** Mantener ambas pero documentar cuándo usar cada una.

---

## 🟢 FUNCIONES PÚBLICAS QUE PODRÍAN ESTAR MUERTAS (no referenciadas en menú)

Verificar si estas aparecen en el menú `onOpen` de Code.gs:

| Función | ¿Está en menú onOpen? | ¿Llamada desde HTML? | Estado probable |
|---------|----------------------|---------------------|-----------------|
| `obtenerAgentesParaBusqueda()` | ❌ No | ❌ No | 🔴 Posiblemente muerta |
| `limpiarDatosAscendCRM()` | ❌ No | ❌ No | 🟡 Útil solo para setup/debug manual |
| `indiceColumna(encabezados, nombresPosibles)` | ❌ No | ❌ No | 🟡 Helper, usada internamente por `subirYLeerExcel_` |
| `configurarAgentesMenu()` | ❌ No (usa `distribuirMenu` que abre el mismo HTML) | ❌ No | 🟡 Redundante: apunta al mismo HTML que `distribuirMenu` |

**Nota:** `configurarAgentesMenu` y `distribuirMenu` abren el **mismo archivo HTML** (`DistribuirAgentes.html`) con títulos diferentes. Son funcionalmente redundantes.

---

## 📋 RESUMEN DE ACCIONES RECOMENDADAS

| Acción | Funciones afectadas | Prioridad |
|--------|-------------------|-----------|
| Eliminar | `procesarTextoClientes` | Alta |
| Eliminar o implementar | `sincronizarAutomatico` | Alta |
| Eliminar líneas muertas | 3 líneas en `exportarReporteMenu` | Media |
| Unificar `norm_` → `normNumero` | WebAppMicroSIP.gs | Media |
| Unificar `findSheetByExtensionWeb_` → `findSheetByExtension_` | WebAppMicroSIP.gs | Media |
| Unificar `registrarAuditoriaCode_` → `registrarAuditoria_` | WebAppMicroSIP.gs | Media |
| Revisar wrappers públicos | 6 wrappers en 4 archivos | Baja |
| Unificar menús `configurarAgentesMenu` + `distribuirMenu` | PanelControlYAgentes.gs, Code.gs | Baja |
| Verificar `obtenerAgentesParaBusqueda` uso real | ConfigAgentes.gs | Baja |

**Funciones realmente útiles y activas:** ~65 de las ~80 totales. El resto son wrappers, legacy, o duplicadas.

---

Fin del diagnóstico. ¿Quieres que genere el archivo Mermaid `.mmd` listo para renderizar, o que proceda a limpiar alguna función específica?