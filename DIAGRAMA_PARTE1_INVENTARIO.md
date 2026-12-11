# 📊 DIAGRAMA DE FLUJO — ASCEND SHEETS CRM
## Parte 1: Inventario completo de funciones

Proyecto: Google Apps Script (18 archivos `.gs`, ~80 funciones)
Ámbito: CRM basado en Google Sheets + integración MicroSIP + menú de usuario

---

## 📂 Archivo: Code.gs (menú, eventos, sincronización)

| Función | Tipo | Qué hace | Menú/Trigger |
|---------|------|----------|--------------|
| `onOpen()` | Pública | Crea el menú "Ascend CRM" y llama `actualizarConteosAgentes` | Al abrir hoja |
| `onEdit(e)` | Pública | Dispatcher maestro: ed en hoja agente → `onEditHojaAgente_`; ed en CRM col W → `onEditColumnaW` | Al editar celda |
| `onEditHojaAgente_(e)` | Privada | Sincroniza tipificación/comentarios de hoja agente → CRM, registra auditoría y cambio de estado | Desde `onEdit` |
| `acercaMenu()` | Pública | Muestra alerta con versión y datos del sistema | Menú |
| `subirYLeerExcelWrapper(base64, nombreArchivo)` | Pública | Wrapper que llama `subirYLeerExcel_` (para HTML) | google.script.run |
| `sincronizarMicroSIPMenu()` | Pública | CRM → hojas de agentes: copia tipificación/comentarios/asesor | Menú |

---

## 📂 Archivo: ConstantesYUtilidades.gs (utilidades base)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `str_(v)` | Pública | Convierte valor a string trimado (null→"") |
| `normNumero(v)` | Pública | Normaliza teléfono: solo dígitos |
| `obtenerPrioridadEstado(estado)` | Pública | Devuelve prioridad numérica de un estado |
| `ahora_()` | Pública | Devuelve fecha actual `new Date()` |
| `fechaISO(d)` | Pública | Formatea fecha a ISO string |
| `generarLoteID()` | Pública | Genera ID de lote `LOTE_YYYYMMDD_HHMMSS` |
| `openSpreadsheet_()` | Pública | Devuelve SpreadsheetApp activo o lanza error |
| `detectarColumnas(encabezados)` | Pública | Detecta índices de columnas por nombre |
| `detectarEstadoPorHoja(nombreHoja)` | Pública | Devuelve estado por defecto según nombre hoja |
| `normalizarClaveAgente(valor)` | Pública | Normaliza nombre-agente (acentos, espacios, " - ") |
| `parseNombreExtension(claveNorm)` | Pública | Parsea "NOMBRE - EXT" → {nombre, extension} |

---

## 📂 Archivo: Auditoria.gs (bitácora)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `getHojaAuditoria_(ss)` | Privada | Obtiene/crea hoja "Auditoría" (oculta) |
| `registrarAuditoria_(ss, accion, loteId, agente, telefono, detalles)` | Privada | Escribe una fila en hoja Auditoría |
| `registrarCambioEstado_(ss, telefono, estadoAnterior, estadoNuevo, agente)` | Privada | Registra cambio de estado de cliente |

---

## 📂 Archivo: ConfigurarInicial.gs (setup inicial)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `configurarAscendCRMInicial()` | Pública | Crea todo el libro: CRM, 7 hojas agentes, hojas sistema ocultas |
| `configurarEncabezados(sh, encabezados)` | Pública | Escribe encabezados fila 1 con formato |
| `ocultarColumnas(sh, columnas)` | Pública | Oculta columnas dadas |
| `crearHojaSistema(ss, nombre, encabezados, filasIniciales)` | Pública | Crea hoja sistema oculta con encabezados |
| `generarFilasAgentes()` | Pública | Genera filas iniciales de ConfigAgentes |
| `limpiarDatosAscendCRM()` | Pública | Borra todos los datos (mantiene hojas/encabezados) |

---

## 📂 Archivo: HojaCRM.gs (helpers CRM)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `getHojaCRM_(ss)` | Privada | Obtiene/crea hoja CRM con encabezados |
| `ocultarColumnasCRM_(sh)` | Privada | Oculta columnas G..T y V de CRM |
| `leerCRMIndexado_(ss)` | Privada | Lee CRM completo indexado por número normalizado |

---

## 📂 Archivo: HojasAgentes.gs (helpers hojas agente)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `findSheetByExtension_(ss, extension)` | Privada | Encuentra hoja agente por extensión |
| `asegurarHojaAgente_(ss, nombre, extension)` | Privada | Crea hoja agente si no existe con encabezados |

---

## 📂 Archivo: LotesAsignaciones.gs (historial)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `getHojaLotes_(ss)` | Privada | Obtiene/crea hoja "Lotes" oculta |
| `registrarLote_(ss, loteId, archivoOrigen, registrosLeidos, registrosNuevos, duplicados, estado)` | Privada | Registra fila en Lotes |
| `getHojaAsignaciones_(ss)` | Privada | Obtiene/crea hoja "Asignaciones" oculta |
| `registrarAsignacion_(ss, telefono, agente, oficina, estado, motivo, historialPrevio)` | Privada | Registra fila en Asignaciones |

---

## 📂 Archivo: ConfigAgentes.gs (config agentes)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `getHojaConfigAgentes_(ss)` | Privada | Obtiene/crea hoja "ConfigAgentes" oculta |
| `obtenerAgentesActivos_(ss)` | Privada | Devuelve agentes activos desde ConfigAgentes |
| `obtenerAgentesParaBusqueda()` | Pública | Devuelve todos los agentes (activos e inactivos) |
| `guardarConfigAgente(ext, cap, act)` | Pública | Wrapper → `guardarConfigAgente_` |
| `guardarConfigAgente_(ext, cap, act)` | Privada | Guarda config agente en PropertiesService |
| `obtenerConfigAgente(ext)` | Pública | Wrapper → `obtenerConfigAgente_` |
| `obtenerConfigAgente_(ext)` | Privada | Lee config agente desde PropertiesService |

---

## 📂 Archivo: DistribucionAgentes.gs (distribución)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `distribuirMenu()` | Pública | Abre diálogo HTML DistribuirAgentes |
| `obtenerDatosDistribucion()` | Pública | Agentes + clientes "Nuevo" sin asignar (lista completa) |
| `obtenerDatosDistribucionRapido_()` | Privada | Agentes + conteo rápido (solo conteo, sin lista) |
| `obtenerDatosDistribucionRapido()` | Pública | Wrapper → `obtenerDatosDistribucionRapido_` |
| `ejecutarDistribucionServidor(config, equitativo)` | Pública | Reparte clientes entre agentes, escribe CRM + hojas + auditoría |

---

## 📂 Archivo: DuplicadosYFiltros.gs (duplicados, filtros, limpieza)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `detectarDuplicadosMenu()` | Pública | Detecta duplicados en CRM por teléfono, marca rojo/amarillo, mueve rojos al final |
| `moverAMalMomentoMenu()` | Pública | Mueve filas "Mal momento/Not interest" a hoja "Mal momento" |
| `moverAConectadosMenu()` | Pública | Mueve filas "Conectado" a hoja "Conectados" |
| `moverFilasPorEstadoMenu(destino, estados)` | Privada | Mueve filas por estado de una hoja a otra |
| `organizarListaMenu()` | Pública | Ordena filas de hoja agente por prioridad de estado |
| `marcarDuplicadosMenu()` | Pública | Marca duplicados dentro de una hoja agente |
| `mezclarClientesMenu()` | Pública | Mezcla aleatoriamente filas de CRM |
| `marcarDuplicadosGeneralMenu()` | Pública | Marca duplicados entre TODAS las hojas |
| `borrarHojasDestinoMenu()` | Pública | Borra todas las hojas de agente (no sistema) |
| `limpiarHojasAgentesMenu()` | Pública | Vacía datos de hojas agente y libera columna W en CRM |

---

## 📂 Archivo: ExportacionYEstandarizacion.gs (export, estandarización)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `exportarReporteMenu()` | Pública | Exporta CSV reporte gestión (métricas, auditoría, asignaciones) a Drive |
| `normNombre(nombre)` | Pública | Normaliza nombre (espacios, mayúsculas) |
| `toTitleCase(nombre)` | Pública | Convierte a Title Case |
| `estandarizarNombresAsesoresCRM_(ss)` | Privada | Estandariza nombres columna W CRM |
| `estandarizarNombresAsesoresMenu()` | Pública | Menú estandarizar nombres asesores |
| `configurarDesplegableAsesoresMenu()` | Pública | Configura validación/desplegable columna W |
| `onEditColumnaW(e)` | Pública | onEdit: al cambiar col W CRM, llama `actualizarConteosAgentes` |

---

## 📂 Archivo: BusquedaYReasignacion.gs (búsqueda, Excel, reasignación)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `buscarClientesMenu()` | Pública | Abre diálogo BuscarClientes |
| `buscarClientes_(texto, estado, agente)` | Privada | Busca clientes en CRM por texto/estado/agente |
| `resaltarFilasCRM_(numeros)` | Privada | Colorea azul filas CRM que coincidan con teléfonos |
| `subirYLeerExcel_(base64, nombreArchivo)` | Privada | Sube Excel a Drive, lo convierte a Sheets, lee hojas, borra temporal |
| `limpiarResaltadoCRM_()` | Privada | Quita color de fondo de CRM |
| `reasignarClienteMenu()` | Pública | Abre diálogo ReasignarCliente |
| `reasignarCliente_(numero, nombre, ext, motivo)` | Privada | Reasigna cliente a otro agente, registra historial + auditoría |

---

## 📂 Archivo: CargaExcel.gs (carga archivo)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `cargarExcelMenu()` | Pública | Abre diálogo CargarExcel |
| `procesarDatosArchivoMultHoja_(hojas, archivoNombre)` | Privada | Integra múltiples hojas Excel a CRM (dedup, prioridad estado) |
| `contarDuplicadosCRM_(numeros)` | Privada | Cuenta teléfonos ya existentes en CRM |
| `contarDuplicadosCRM(numeros)` | Pública | Wrapper → `contarDuplicadosCRM_` |
| `procesarTextoClientes(texto)` | Pública | **LEGACY** — solo muestra alerta, no hace nada útil |
| `indiceColumna(encabezados, nombresPosibles)` | Pública | Busca índice de columna por nombres posibles |

---

## 📂 Archivo: PanelControlYAgentes.gs (panel, agentes)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `panelControlMenu()` | Pública | Muestra alerta panel control (métricas estado/agente, alertas) |
| `configurarAgentesMenu()` | Pública | Abre diálogo DistribuirAgentes (reutiliza HTML) |
| `obtenerAgentesDesdeHojas()` | Pública | Detecta agentes desde hojas "Nombre - Ext" + columna W CRM |
| `obtenerAgentesDesdeConfigAgentes_()` | Privada | Agentes rápido desde ConfigAgentes |
| `obtenerAgentesDesdeConfigAgentes()` | Pública | Wrapper → `obtenerAgentesDesdeConfigAgentes_` |
| `contarClientesCRMporAgente(nomExt)` | Pública | Wrapper → `contarClientesCRMporAgente_` |
| `contarClientesCRMporAgente_(ss, nomExt)` | Privada | Cuenta clientes de un agente en columna W CRM |
| `actualizarConteosAgentes(ss)` | Pública | Sincroniza ConfigAgentes con columna W CRM (conteos + activo) |
| `renombrarAgente(viejo, nuevo)` | Pública | Renombra hoja agente y config PropertiesService |
| `crearAgente(nombre, extension)` | Pública | Crea hoja de agente nueva |
| `eliminarAgente(nombreExtension)` | Pública | Elimina hoja de agente y su config |
| `verAuditoriaMenu()` | Pública | Muestra hoja Auditoría |
| `respaldarMenu()` | Pública | Crea copia del archivo en Drive como respaldo |

---

## 📂 Archivo: TriggersYProteccion.gs (triggers, protección)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `configurarTriggersAutomaticos()` | Pública | Crea trigger respaldo cada 24h y sync cada 1h |
| `ejecutarRespaldoAutomatico()` | Pública | Respaldo automático programado |
| `sincronizarAutomatico()` | Pública | **SOLO registra auditoría** — no hace sincronización real |
| `configurarProteccionHojas()` | Pública | Protege hojas CRM y sistema (solo propietario edita) |

---

## 📂 Archivo: WebAppMicroSIP.gs (Web App MicroSIP)

| Función | Tipo | Qué hace |
|---------|------|----------|
| `json_(obj)` | Pública | Crea output JSON |
| `err_(msg)` | Pública | Crea output JSON error |
| `norm_(v)` | Pública | Normaliza teléfono (duplica `normNumero`) |
| `openSpreadsheetWeb_()` | Privada | Abre spreadsheet por SHEET_ID fijo |
| `findSheetByExtensionWeb_(ss, ext)` | Privada | Encuentra hoja agente por extensión (duplica `findSheetByExtension_`) |
| `listSheets_()` | Privada | Lista hojas no-sistema |
| `readLeadsFromSheet_(sh)` | Privada | Lee leads de una hoja agente |
| `doGet(e)` | Pública | Endpoint GET: list_sheets o leer leads por extensión |
| `doPost(e)` | Pública | Endpoint POST: agente actualiza tipificación/comentarios + propaga a CRM |
| `propagarACRM_(ss, ...)` | Privada | Escribe cambios de agente a hoja CRM maestra |
| `registrarAuditoriaCode_(accion, ext, tel, detalles)` | Privada | Registra auditoría desde WebApp (duplica lógica de Auditoria.gs) |

---

**Total aproximado: 80+ funciones** entre públicas (menú/HTML/triggers) y privadas (helpers internos).

Continuando en la Parte 2: diagrama de flujo Mermaid y flujos principales.