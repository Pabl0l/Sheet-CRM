# AGENTS.md — Contexto del proyecto Ascend Sheets CRM

> Este archivo brinda contexto completo sobre el proyecto para cualquier agente de IA o desarrollador que inicie una nueva sesión de trabajo. Léelo antes de hacer cambios.

---

## 1. Descripción del proyecto

**Ascend Sheets CRM** es un sistema de Gestión de Relación con Clientes (CRM) construido sobre **Google Sheets** y **Google Apps Script**. Centraliza, gestiona y distribuye bases de clientes entre 7 agentes que trabajan desde **MicroSIP** (software de telefonía VoIP).

- **Hoja maestra:** `CRM` (base de todos los clientes)
- **Hojas por agente:** `Nombre - EXTENSION` (una por cada uno de los 7 agentes)
- **Integración:** MicroSIP consume una Web App de Apps Script (`doGet`/`doPost`) para leer leads y guardar tipificación/comentarios.
- **Identificador permanente:** cada cliente se identifica por su **número de teléfono** (columna D).

### Arquitectura: dos proyectos independientes

Este proyecto (**Ascend Sheets CRM**) es el **backend único**. El **frontend** vive en el proyecto separado **Microsip_MOD** (`C:\Users\Usuario\Desktop\Microsip_MOD`), un cliente C++ de escritorio (MicroSIP) que consume el web app de Apps Script de este proyecto. Los dos proyectos se integran únicamente mediante el web app de Google Apps Script.

---

## 2. Stack tecnológico

| Capa | Tecnología |
|------|------------|
| Frontend / Hoja de cálculo | Google Sheets |
| Lógica de servidor | Google Apps Script (V8 runtime) |
| HTML / UI (diálogos) | HTML embebido en Apps Script (`.html`) |
| Cliente externo | MicroSIP (consume Web App vía HTTP GET/POST) |
| Automatización de despliegue | [clasp](https://github.com/google/clasp) (Command Line Apps Script Projects) |
| Gestión de dependencias | Node.js + npm (solo para clasp y scripts) |
| Pruebas | Playwright (checklist de configuración, en `playwright/`) |

---

## 3. Estructura del repositorio

```
Ascend Sheets CRM/
├── .clasp.json              # Config de clasp: scriptId + rootDir
├── .claspignore             # Archivos excluidos de `clasp push`
├── AGENTS.md                # Este archivo (contexto del proyecto)
├── CLASP.md                 # Guía rápida de uso de clasp
├── package.json             # Scripts npm (push, pull, deploy, login...)
├── README.md                # Documentación de usuario final
├── DIAGRAMA_FLUJO.mmd       # Diagrama de flujo (Mermaid)
├── DIAGRAMA_PARTE1_INVENTARIO.md
├── DIAGRAMA_PARTE2_FLOWS.md
├── DIAGRAMA_PARTE3_ANALISIS.md
├── docs/
│   └── SETUP.md             # Guía de instalación paso a paso
├── google-apps-script/      # Código fuente que se sube a Apps Script
│   ├── appsscript.json      # Manifiesto de Apps Script (REQUERIDO por clasp)
│   ├── AcercaDe.html        # Diálogo "Acerca de"
│   ├── Auditoria.gs         # Bitácora de operaciones + hoja Errores
│   ├── BusquedaYReasignacion.gs
│   ├── CargaExcel.gs        # Procesamiento de Excel/CSV (incluye rellenarPaisesVacios_)
│   ├── CargarExcel.html     # Diálogo de carga de Excel
│   ├── Code.gs              # onOpen, onEdit maestro, menú principal, wrapper Excel
│   ├── ConfigAgentes.gs     # ConfigAgentes: 17 columnas (A-Q), fórmulas, fila TOTAL
│   ├── ConfigurarInicial.gs # setup inicial: hojas, encabezados, agentes
│   ├── ConstantesYUtilidades.gs # Constantes, normalización, utilidades (COL = COL_CRM)
│   ├── Datos.gs             # Hoja "Datos": RESUMEN CRM con fórmulas nativas
│   ├── DistribucionAgentes.gs   # Distribución equitativa de leads
│   ├── DistribuirAgentes.html   # Diálogo de distribución
│   ├── DuplicadosEntreAgentes.html
│   ├── DuplicadosYFiltros.gs    # Detección de duplicados, limpiar hojas de agentes
│   ├── ExportacionYEstandarizacion.gs # Estandarización de nombres de asesores
│   ├── EstandarizarAsesores.html
│   ├── EstandarizarPerfilados.html
│   ├── ForzarActualizacion.gs   # Limpiar Conectados, Limpiar Mal momento y Not interest
│   ├── HojaCRM.gs           # Operaciones sobre hoja CRM
│   ├── HojasAgentes.gs      # Creación y gestión de hojas por agente
│   ├── LotesAsignaciones.gs # Registro de lotes e historial de asignaciones
│   ├── MarcarDuplicadosEntreAgentes.html
│   ├── PanelControlYAgentes.gs  # Panel de control, obtenerAgentesDesdeHojas, contarClientesCRMporAgente_
│   ├── ReasignarCliente.html
│   ├── RedistribucionConectados.gs # Revolver conectados entre agentes
│   ├── RedistribuirConectados.html
│   ├── SeleccionarOficina.html
│   ├── SeleccionarOficina_LimpiarConectados.html
│   ├── SeleccionarOficina_LimpiarHojas.html
│   ├── TriggersYProteccion.gs   # Triggers automáticos y protección de hojas
│   ├── WebAppMicroSIP.gs    # Web App: doGet / doPost para MicroSIP
│   └── *.html               # Diálogos HTML varios
├── microsip/                # Código de referencia de MicroSIP
├── templates/               # Plantillas de Excel de ejemplo
├── tests/                   # Pruebas de lógica (Node.js)
│   ├── logic.test.js        # 16 tests de lógica pura
│   ├── menu.test.js         # 15 tests de menú y referencias
│   ├── validate-gs.js       # Validador estático de .gs (0 errores)
│   └── validar-correcciones.js # 9 validaciones de correcciones críticas
├── playwright/              # Pruebas de navegador (checklist setup)
│   └── setup.test.js
└── backups/                 # Respaldos automáticos del Sheet
```

---

## 4. Archivos clave y sus responsabilidades

| Archivo | Responsabilidad principal |
|---------|---------------------------|
| `Code.gs` | `onOpen()` (menú Ascend CRM), `onEdit(e)` (dispatcher), `subirYLeerExcelWrapper`, `sincronizarMicroSIPMenu`, wrappers `seleccionarOficinaYEjecutar_*` |
| `ConstantesYUtilidades.gs` | Constantes (`COL`, `COL_CRM`, `HOJA_*`), funciones de utilidad (`str_`, `normNumero`, `generarLoteID`, `openSpreadsheet_`, `getFuncName_`, `getFormulaSep_`) |
| `WebAppMicroSIP.gs` | Web App pública: `doGet(e)` (límites por extensión), `doPost(e)` (guardar tipificación), `propagarACRM_` — usa `COL = COL_CRM` |
| `ConfigAgentes.gs` | ConfigAgentes: 17 columnas (A-Q), fórmulas CONTAR.SI/CONTAR.SI.CONJUNTO, fila TOTAL, Oficina 1/2 |
| `Datos.gs` | Hoja "Datos": RESUMEN CRM con fórmulas nativas (COUNTIF, COUNTIFS, COUNTA, SUMA) |
| `ConfigurarInicial.gs` | `configurarAscendCRMInicial()` — crea hojas, encabezados, columnas ocultas, hojas de agente |
| `HojaCRM.gs` | `getHojaCRM_`, `leerCRMIndexado_` — operaciones sobre la hoja maestra |
| `HojasAgentes.gs` | `asegurarHojaAgente_`, `findSheetByExtension_`, `obtenerHojasAgente_` — crea/obtiene hojas por agente |
| `DistribucionAgentes.gs` | `distribuirMenu`, `obtenerDatosDistribucion`, `obtenerDatosDistribucionRapido_()`, `ejecutarDistribucionServidor` |
| `CargaExcel.gs` | `cargarExcelMenu`, `procesarDatosArchivoMultHoja_`, `rellenarPaisesVacios_` integrado en flujo de importación |
| `DuplicadosYFiltros.gs` | `detectarDuplicadosMenu`, `marcarDuplicadosMenu`, `organizarListaHojaActualMenu`, `organizarListaTodosAgentesMenu`, `organizarListaCRMMenu`, `limpiarHojasAgentesMenu` (limpia W en CRM para huérfanos) |
| `PanelControlYAgentes.gs` | `obtenerAgentesDesdeHojas()`, `obtenerAgentesDesdeConfigAgentes_()`, `contarClientesCRMporAgente_()`, `actualizarConteosAgentes()`, `renombrarAgente`, `crearAgente`, `sincronizarConfigAgentesConHojas` |
| `ForzarActualizacion.gs` | `limpiarConectadosMenu()`, `limpiarMalMomentoYNotInterestMenu()`, `limpiarConectadosConOficina()` |
| `Auditoria.gs` | `registrarAuditoria_`, `registrarCambioEstado_`, `getHojaErrores_()`, `registrarError_()` |
| `LotesAsignaciones.gs` | `registrarLote_`, `registrarAsignacion_` — lotes e historial de asignaciones |
| `ConfigAgentes.gs` | `guardarConfigAgente`, `obtenerConfigAgente` — configuración por extensión |
| `TriggersYProteccion.gs` | `configurarTriggersAutomaticos`, `configurarProteccionHojas` |
| `ExportacionYEstandarizacion.gs` | `exportarReporteMenu`, `estandarizarNombresAsesoresMenu`, `onEditColumnaW` (sin llamada costosa a actualizarConteosAgentes) |
| `BusquedaYReasignacion.gs` | `buscarClientesMenu` — diálogo de búsqueda y reasignación |
| `RedistribucionConectados.gs` | `revolverConectadosEntreAgentesMenu()`, `ejecutarRevolverConectadosServidor()` (reconstrucción en memoria, sin deleteRows en bucle) |

---

## 5. Reglas de negocio clave

1. **Teléfono = identificador permanente.** Cada cliente se identifica por su número de teléfono (columna D).
2. **Una sola asignación activa por cliente.** Un cliente solo puede tener un agente asignado a la vez.
3. **Operaciones atómicas.** Las distribuciones son todo o nada: si falla algo, no hay cambios parciales.
4. **Historial de reasignaciones.** Se conserva en la hoja `Asignaciones`.
5. **Sincronización controlada.** Los cambios que un agente hace en su hoja (`Nombre - EXT`) **NO se propagan automáticamente al CRM**. Solo se actualizan en el CRM cuando el usuario ejecuta "Limpiar Conectados" o "Limpiar Mal momento y Not interest" desde el menú. MicroSIP también puede escribir vía `doPost`.
6. **Columnas ocultas.** En CRM y hojas de agente hay columnas ocultas (Entidad, Edad, Ocupacion, Monto, etc.).

---

## 6. Flujo de trabajo de desarrollo (clasp)

El objetivo de clasp es **evitar copiar y pegar manualmente** archivos al editor de script.google.com. Todo el código vive localmente en `google-apps-script/` y se sube con un comando.

### Primera vez en una máquina nueva

```bash
# 1. Instalar clasp (una sola vez por máquina)
npm install -g @google/clasp

# 2. Autenticarse con Google (abre el navegador)
npm run login

# 3. Habilitar la Apps Script API (una sola vez por cuenta)
# Ir a: https://script.google.com/home/usersettings
# Activar: "Enable the Apps Script API"
# Esperar 1-2 minutos

# 4. Verificar configuración
cat .clasp.json
# Debe mostrar el scriptId del proyecto y rootDir: "google-apps-script"
```

### Sesión de desarrollo típica

```bash
# 1. Estar en la raíz del proyecto
cd "C:\Users\Usuario\Desktop\Ascend Sheets CRM"

# 2. Editar archivos en google-apps-script/ con tu editor (VS Code, etc.)

# 3. Subir cambios a Apps Script (COMANDO PRINCIPAL)
npm run push

# 4. (Opcional) Abrir el proyecto en el navegador para verificar
npm run open
```

### Comandos disponibles (definidos en `package.json`)

| Comando | Qué hace | Cuándo usarlo |
|---------|----------|---------------|
| `npm run login` | Autenticar con Google (OAuth) | Primera vez |
| `npm run push` | Subir cambios locales a Apps Script | **Después de cada edición** |
| `npm run push -- --force` | Forzar subida aunque clasp diga "Skipping push" | Si no se suben cambios |
| `npm run pull` | Descargar cambios remotos a local | Si se editó directamente en Apps Script |
| `npm run status` | Ver estado de sincronización local vs remoto | Para verificar |
| `npm run deploy` | Crear versión y desplegar Web App | Para actualizar MicroSIP |
| `npm run open` | Abrir proyecto en el navegador | Para inspeccionar |
| `npm run logs` | Ver logs de ejecución de Apps Script | Para depurar |

> **Regla de oro:** Nunca copies y pegues código manualmente al editor de script.google.com. Todo pasa por `npm run push`.

---

## 7. Despliegue de la Web App para MicroSIP

La Web App está en `google-apps-script/WebAppMicroSIP.gs` y expone dos endpoints:

### Endpoints

| Método | URL | Parámetros | Descripción |
|--------|-----|------------|-------------|
| `GET` | `.../exec?extension=101` | `extension` (string) | Devuelve los leads de un agente en JSON |
| `POST` | `.../exec` | Cuerpo JSON con `extension`, `numero`, `tipificacion`, `comentarios`, etc. | Guarda tipificación y propaga al CRM |

### Configuración en MicroSIP

El cliente MicroSIP (`Microsip_MOD`) se conecta a este web app mediante la clave `crmWebAppUrl` en su `microsip.ini` (junto al ejecutable, UTF-16 LE con BOM):

```ini
crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

**Implementación vigente:** `AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV`, con acceso **"Cualquier usuario"**. Si algún día se crea una implementación nueva, hay que volver a ponerla en acceso público o MicroSIP recibirá la página de login de Google y fallará con `Invalid response from CRM server`.

No se modifica ningún archivo C++ de Microsip_MOD para usar este web app; el contrato JSON que envía el cliente es compatible con los endpoints de `WebAppMicroSIP.gs`.

### Cómo desplegar

```bash
# 1. Subir código primero
npm run push

# 2. Desplegar como Web App
npm run deploy

# 3. Verificar que la implementación quedó en acceso "Cualquier usuario"
#    (Implementar -> Administrar implementaciones -> lapiz -> Quien tiene acceso)
#    Si NO se cambia la URL, no hace falta tocar microsip.ini.
#    Si se genera una URL nueva, pegarla en los microsip.ini (UTF-16 LE con BOM).
```

### Configuración en MicroSIP

Archivos (ambos deben tener la misma URL; codificación UTF-16 LE con BOM):
- `C:\Users\Usuario\Desktop\Microsip_MOD\microsip.ini`
- `C:\Users\Usuario\Desktop\Microsip_MOD\MicroSIP-3.22.16-src\Release\microsip.ini` (el que lee el ejecutable)

```ini
crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

> Nota: `%APPDATA%\microsip.ini` **no existe** en esta máquina; la configuración real está junto al ejecutable.
> Además, `settings.h` define `CRM_WEB_APP_URL_FORZADO` con esta misma URL, que tiene prioridad sobre el INI.

---

## 8. Configuración inicial del Sheet (una sola vez por instalación)

Desde el editor de Apps Script (o vía menú del Sheet):

1. Ejecutar `configurarAscendCRMInicial()` — crea hojas, encabezados, columnas ocultas, hojas de los 7 agentes, hoja ConfigAgentes, hoja Datos, hoja Errores.
2. Agentes (extensiones): 101, 102, 103, 104, 105, 106, 113.
3. Recargar el Sheet → aparece el menú **Ascend CRM**.
4. Desplegar la Web App y configurar `microsip.ini`.

---

## 9. Hojas del sistema (creadas automáticamente)

| Hoja | Visible | Propósito |
|------|---------|-----------|
| CRM | Sí | Base maestra de clientes |
| `Nombre - EXT` (×7) | Sí | Hoja de trabajo de cada agente |
| ConfigAgentes | Oculta | Configuración de agentes + fórmulas nativas de conteo (17 columnas A-Q) |
| Datos | Oculta | RESUMEN CRM con fórmulas nativas de Google Sheets |
| Lotes | Oculta | Registro de cargas de Excel |
| Auditoría | Oculta | Bitácora de operaciones |
| Asignaciones | Oculta | Historial de asignaciones por cliente |
| Errores | Oculta | Registro de errores del sistema (Fecha, FechaISO, Función, Agente, Teléfono, Mensaje, Detalles) |
| PERFILADOS | Sí | Lista negra de clientes ya atendidos |

---

## 10. ConfigAgentes — Arquitectura de columnas y fórmulas

ConfigAgentes es la hoja de configuración de agentes con **17 columnas (A-Q)**:

| Col | Letra | Contenido | Tipo |
|-----|-------|-----------|------|
| 1 | A | Nombre | Estático |
| 2 | B | Extensión | Estático |
| 3 | C | Oficina | Estático (Oficina 1 / Oficina 2 / "") |
| 4 | D | Hoja Destino | Estático ("Nombre - EXT") |
| 5 | E | Activo | Estático ("Sí" / "No") |
| 6 | F | Clientes CRM | Fórmula `COUNTIF(CRM!W:W; nombre)` |
| 7-13 | G..M | Conteo por estado (7 estados: Nuevo, Conectado, En curso, Abierto, Mal momento, Not interest, Perfilado) | Fórmulas `COUNTIFS(CRM!F:F; estado; CRM!W:W; nombre)` |
| 14-17 | N..Q | Conteo por país (4 países: Perú, México, Chile, Otros) | Fórmulas `COUNTIFS(CRM!E:E; país; CRM!W:W; nombre)` |

### Notas importantes
- **No hay columna "Followup"** (se considera equivalente a Perfilado).
- **No hay columna "Capacidad"** (valor por defecto 50 en el código).
- **Fila TOTAL** al final con fórmulas `SUMA` para columnas F-Q.
- Las fórmulas usan **nombres en español** (CONTAR.SI, CONTAR.SI.CONJUNTO, SUMA) con separador `;`, sin espacios después del punto y coma.
- `getFuncName_()` y `getFormulaSep_()` detectan el locale de la hoja de cálculo automáticamente.
- Al crear una hoja de agente (`Nombre - EXTENSION`), se **auto-crea fila en ConfigAgentes** con fórmulas.

### Oficinas y rangos de extensión

- **Oficina 1 (FTD):** extensiones 101, 102, 103, 104, 105, 106
- **Oficina 2 (RETE):** extensiones 108, 109, 110, 111, 112, 113
- Cualquier otra extensión → oficina vacía (agente inactivo/sin oficina)

---

## 11. Hoja Datos — RESUMEN CRM

La hoja `Datos` contiene el **RESUMEN CRM** con fórmulas nativas de Google Sheets. Está separada de ConfigAgentes para evitar que las filas de resumen se interpreten como agentes.

### Métricas incluidas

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

### Uso en el código

- `obtenerDatosDistribucionRapido_()` lee de hoja "Datos" para mostrar conteo rápido de clientes disponibles sin leer columna W del CRM (44k+ filas).
- `leerResumenCRM_(ss, etiqueta)` obtiene el valor de una métrica específica.

---

## 12. Hoja Errores — Registro de errores del sistema

La hoja `Errores` registra errores del sistema con las siguientes columnas:

| Col | Contenido |
|-----|-----------|
| Fecha | Fecha y hora del error |
| FechaISO | Fecha en formato ISO |
| Función | Nombre de la función donde falló |
| Agente | Usuario que provocó el error |
| Teléfono | Teléfono del cliente relacionado (opcional) |
| Mensaje | Mensaje de error formateado |
| Detalles | Detalles adicionales (JSON del contexto) |

### Funciones clave

- `registrarErrorDetallado_(ss, nombreFuncion, err, contexto)` — formatea el error, escribe en Auditoría y Errores, y relanza el error.
- Todas las funciones principales del menú usan `registrarErrorDetallado_()` para manejo de errores consistente.

---

## 13. Menú principal (Ascend CRM)

### Ítems del menú (en orden)

| Ítem | Función | Requiere oficina |
|------|---------|------------------|
| Importar nueva base | `cargarExcelMenu` | No |
| Cargar clientes | `seleccionarOficinaYEjecutar_distribuir` → `distribuirMenu` | No |
| Marcar perfilados | `protegerPerfiladosMenu` | No |
| Limpiar Mal momento y Not interest | `seleccionarOficinaYEjecutar_limpiarMalMomento` → `limpiarMalMomentoYNotInterestMenu` | No |
| Limpiar Conectados | `seleccionarOficinaYEjecutar_limpiarConectados` (diálogo HTML) | Sí |
| Revolver conectados entre agentes | `seleccionarOficinaYEjecutar_revolverConectados` (diálogo HTML) | Sí |
| Organizar lista por estado > Hoja actual | `organizarListaHojaActualMenu` | No |
| Organizar lista por estado > Todos los agentes | `organizarListaTodosAgentesMenu` | No |
| Organizar lista por estado > CRM | `organizarListaCRMMenu` | No |
| Estadísticas | `estadisticasMenu` | No |
| Verificar Agentes (submenú) | `estandarizarPerfiladosMenu`, `estandarizarNombresAsesoresMenu` | No |
| Ver auditoría | `verAuditoriaMenu` | No |
| Acerca de Ascend CRM | `acercaMenu` | No |

### Notas
- **"Cargar clientes"** ejecuta sin selección de oficina (procesa ambos rangos).
- Solo **"Revolver conectados entre agentes"** y **"Limpiar Conectados"** requieren selección de oficina (FTD/RETE).
- `onOpen()` **NO** llama a `sincronizarConfigAgentesConHojas` ni a `actualizarTotalConectadosCRM` para evitar lecturas costosas del CRM en cada apertura.

---

## 14. Correcciones críticas aplicadas (historial)

### Correcciones de lógica (commits `3b90a26`, `93948c9`, `5e3698f`)

| # | Error | Archivo | Solución |
|---|-------|---------|----------|
| 1 | `contarClientesCRMporAgente_` leía 2 columnas pero accedía al índice 5 | `PanelControlYAgentes.gs` | `getRange(..., 2)` → `getRange(..., 6)` |
| 2 | `obtenerAgentesDesdeConfigAgentes_` índices desajustados (Activo, ClientesCRM) | `PanelControlYAgentes.gs` | Activo→índice 4, ClientesCRM→índice 5 |
| 3 | `actualizarConteosAgentes` comparaba columna F (número) con "Sí"/"No" | `PanelControlYAgentes.gs` | Índice 5 → índice 4 (columna E) |
| 4 | `configurarResumenCRM_` pasaba hoja "Datos" a `obtenerUltimaFilaAgente` | `Datos.gs` | Obtiene ConfigAgentes desde `sh.getParent()` |
| 5 | `rellenarPaisesVacios_` nunca se ejecutaba (filaDesde/filaHasta undefined) | `CargaExcel.gs` | Bloque movido después de definir las variables |
| 6 | `COL` no definido en `ConstantesYUtilidades.gs` | `ConstantesYUtilidades.gs` | Agregado `var COL = COL_CRM;` |
| 7 | `activo` usaba `tieneHoja` en lugar de columna E real | `PanelControlYAgentes.gs` | `activo: esActivo` desde `activoStr` |
| 8 | `limpiarHojasAgentesMenu` dejaba huérfanos en CRM columna W | `DuplicadosYFiltros.gs` | Limpia W en CRM para números de hojas vaciadas |
| 9 | `onOpen` leía 44k+ filas en cada apertura | `Code.gs` | Quitada llamada a `actualizarTotalConectadosCRM` |
| 10 | `COL.CELULAR` no definido en `COL_CRM`, causando `getRange(number, null, number, number)` en `limpiarMalMomentoYNotInterestMenu` y `limpiarConectadosMenu` | `ConstantesYUtilidades.gs` | Agregado `CELULAR: 4` como alias de `NUMERO` (columna D) |

### Correcciones de rendimiento y menú (commit `5e3698f`)

| # | Problema | Archivo | Solución |
|---|----------|---------|----------|
| M1 | `deleteRows` en bucle en `ejecutarRevolverConectadosServidor` | `RedistribucionConectados.gs` | Reconstrucción en memoria (1 escritura por hoja) |
| M3 | `actualizarConteosAgentes` en `onEditColumnaW` (costo por edición) | `ExportacionYEstandarizacion.gs` | Llamada removida |
| M4 | `configurarAgentesMenu` no estaba en el menú | `Code.gs` | Agregado al submenú "Verificar Agentes" |
| M5 | `rellenarPaisesVaciosMenu` no estaba en el menú | `Code.gs` | Agregado como ítem principal |
| M7 | `COL` duplicado en `WebAppMicroSIP.gs` | `WebAppMicroSIP.gs` | `var COL = COL_CRM;` |

---

## 15. Pruebas automatizadas

| Test | Archivo | Qué valida | Resultado esperado |
|------|---------|------------|---------------------|
| `logic.test.js` | `tests/logic.test.js` | 16 tests de lógica pura (normNumero, estados, distribución equitativa, columnas ocultas) | 16/16 pasados |
| `menu.test.js` | `tests/menu.test.js` | 15 tests de menú, referencias, estados válidos, columnas ocultas, ConfigAgentes | 15/15 pasados |
| `validate-gs.js` | `tests/validate-gs.js` | Validador estático: funciones duplicadas, llamadas rotas, código muerto | 0 errores, 0 advertencias |
| `validar-correcciones.js` | `tests/validar-correcciones.js` | 9 validaciones estáticas de las correcciones críticas aplicadas | 9/9 pasados |

> Ejecutar todos los tests: `node tests/*.test.js` y `node tests/validar-correcciones.js`

---

## 16. Problemas comunes y soluciones

| Error / Síntoma | Causa probable | Solución |
|-----------------|----------------|----------|
| `User has not enabled the Apps Script API` | API no activada en la cuenta | Ir a https://script.google.com/home/usersettings y activarla. Esperar 1-2 min. |
| `Skipping push.` | clasp no detectó cambios | Usar `clasp push --force` |
| `Project contents must include a manifest file named appsscript` | Falta `appsscript.json` | Verificar que exista `google-apps-script/appsscript.json` |
| Cambios no se reflejan en el Sheet | Código no subido | Ejecutar `npm run push` |
| MicroSIP no recibe datos | Web App no desplegada o URL antigua | Ejecutar `npm run deploy` y actualizar `microsip.ini` |
| Error de autenticación clasp | Sesión expirada | Ejecutar `npm run login` nuevamente |
| ConfigAgentes no muestra conteos | Fórmulas no calculadas | Esperar a que Google Sheets recalcule (puede tomar segundos) |
| Hoja "Datos" no visible | Está oculta por defecto | Clic derecho en pestañas → Mostrar hoja → "Datos" |
| Hoja "Errores" no visible | Está oculta por defecto | Clic derecho en pestañas → Mostrar hoja → "Errores" |

---

## 17. Enlaces importantes

- **Proyecto Apps Script:** https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- **Habilitar Apps Script API:** https://script.google.com/home/usersettings
- **Documentación clasp:** https://github.com/google/clasp
- **Google Apps Script (referencia):** https://developers.google.com/apps-script
- **GitHub repositorio:** https://github.com/Pabl0l/Sheet-CRM

---

## 18. Checklist antes de terminar una sesión

- [ ] Se editaron archivos en `google-apps-script/`
- [ ] Se ejecutó `npm run push` para subir cambios
- [ ] Si se modificó `WebAppMicroSIP.gs`, se ejecutó `npm run deploy` y se actualizó `microsip.ini` (si corresponde)
- [ ] Se verificó en el navegador (`npm run open`) que los archivos estén en Apps Script
- [ ] Se ejecutaron los tests (`node tests/*.test.js` y `node tests/validar-correcciones.js`)
- [ ] Se commitearon y empujaron los cambios a GitHub

---

> **Nota:** Este archivo (`AGENTS.md`) debe leerse al inicio de cada sesión para mantener el contexto del proyecto y el flujo de desarrollo automatizado con clasp.
