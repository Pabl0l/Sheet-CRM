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
│   ├── Code.gs              # onOpen, onEdit maestro, menú principal, wrapper Excel
│   ├── Auditoria.gs         # Bitácora de operaciones
│   ├── BuscarClientes.html  # Diálogo de búsqueda
│   ├── BusquedaYReasignacion.gs
│   ├── CargaExcel.gs        # Procesamiento de Excel/CSV
│   ├── CargarExcel.html     # Diálogo de carga de Excel
│   ├── ConfigAgentes.gs     # Configuración de agentes (extensión, capacidad, activo)
│   ├── ConfigurarInicial.gs # setup inicial: hojas, encabezados, agentes
│   ├── ConstantesYUtilidades.gs # Constantes, normalización, utilidades
│   ├── DistribucionAgentes.gs   # Distribución equitativa de leads
│   ├── DistribuirAgentes.html   # Diálogo de distribución
│   ├── DuplicadosYFiltros.gs    # Detección de duplicados y filtros
│   ├── ExportacionYEstandarizacion.gs # Reportes y estandarización de nombres
│   ├── HojaCRM.gs           # Operaciones sobre hoja CRM
│   ├── HojasAgentes.gs      # Creación y gestión de hojas por agente
│   ├── LotesAsignaciones.gs # Registro de lotes e historial de asignaciones
│   ├── PanelControlYAgentes.gs  # Panel de control y métricas
│   ├── ReasignarCliente.html  # Diálogo de reasignación
│   ├── TriggersYProteccion.gs   # Triggers automáticos y protección de hojas
│   ├── WebAppMicroSIP.gs    # Web App: doGet / doPost para MicroSIP
│   └── *.html               # Diálogos HTML varios
├── microsip/                # Código de referencia de MicroSIP
├── templates/               # Plantillas de Excel de ejemplo
├── tests/                   # Pruebas de lógica (Node.js)
│   ├── logic.test.js
│   └── validate-gs.js
├── playwright/              # Pruebas de navegador (checklist setup)
│   └── setup.test.js
└── backups/                 # Respaldos automáticos del Sheet
```

---

## 4. Archivos clave y sus responsabilidades

| Archivo | Responsabilidad principal |
|---------|---------------------------|
| `Code.gs` | `onOpen()` (menú Ascend CRM), `onEdit(e)` (dispatcher), `subirYLeerExcelWrapper`, `sincronizarMicroSIPMenu` |
| `ConstantesYUtilidades.gs` | Constantes (`COL`, `HOJA_*`), funciones de utilidad (`str_`, `normNumero`, `generarLoteID`, `openSpreadsheet_`) |
| `WebAppMicroSIP.gs` | Web App pública: `doGet(e)` (límites por extensión), `doPost(e)` (guardar tipificación), `propagarACRM_` |
| `ConfigurarInicial.gs` | `configurarAscendCRMInicial()` — crea hojas, encabezados, columnas ocultas, hojas de agente |
| `HojaCRM.gs` | `getHojaCRM_`, `leerCRMIndexado_` — operaciones sobre la hoja maestra |
| `HojasAgentes.gs` | `asegurarHojaAgente_`, `findSheetByExtension_` — crea/obtiene hojas por agente |
| `DistribucionAgentes.gs` | `distribuirMenu`, `ejecutarDistribucionServidor` — reparte leads entre agentes |
| `CargaExcel.gs` | `cargarExcelMenu`, `procesarTextoClientes` — importa Excel/CSV al CRM |
| `DuplicadosYFiltros.gs` | `detectarDuplicadosMenu`, `marcarDuplicadosMenu`, filtros por estado |
| `PanelControlYAgentes.gs` | `panelControlMenu`, `configurarAgentesMenu`, métricas por agente |
| `Auditoria.gs` | `registrarAuditoria_`, `registrarCambioEstado_` — bitácora de operaciones |
| `LotesAsignaciones.gs` | `registrarLote_`, `registrarAsignacion_` — lotes e historial de asignaciones |
| `ConfigAgentes.gs` | `guardarConfigAgente`, `obtenerConfigAgente` — configuración por extensión |
| `TriggersYProteccion.gs` | `configurarTriggersAutomaticos`, `configurarProteccionHojas` |
| `ExportacionYEstandarizacion.gs` | `exportarReporteMenu`, `estandarizarNombresAsesoresMenu` |
| `BusquedaYReasignacion.gs` | `buscarClientesMenu` — diálogo de búsqueda y reasignación |

---

## 5. Reglas de negocio clave

1. **Teléfono = identificador permanente.** Cada cliente se identifica por su número de teléfono (columna D).
2. **Una sola asignación activa por cliente.** Un cliente solo puede tener un agente asignado a la vez.
3. **Operaciones atómicas.** Las distribuciones son todo o nada: si falla algo, no hay cambios parciales.
4. **Historial de reasignaciones.** Se conserva en la hoja `Asignaciones`.
5. **Sincronización bidireccional.** Los agentes editan en sus hojas (`Nombre - EXT`) y los cambios se propagan al CRM vía `onEdit`. MicroSIP también puede escribir vía `doPost`.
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

**Implementación vigente:** `AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV` (versión `@16`), con acceso **"Cualquier usuario"**. Si algún día se crea una implementación nueva, hay que volver a ponerla en acceso público o MicroSIP recibirá la página de login de Google y fallará con `Invalid response from CRM server`.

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

1. Ejecutar `configurarAscendCRMInicial()` — crea hojas, encabezados, columnas ocultas y hojas de los 7 agentes.
2. Agentes (extensiones): 101, 102, 103, 104, 105, 106, 113.
3. Recargar el Sheet → aparece el menú **Ascend CRM**.
4. Desplegar la Web App y configurar `microsip.ini`.

---

## 9. Hojas del sistema (creadas automáticamente)

| Hoja | Visible | Propósito |
|------|---------|-----------|
| CRM | Sí | Base maestra de clientes |
| `Nombre - EXT` (×7) | Sí | Hoja de trabajo de cada agente |
| ConfigAgentes | Oculta | Configuración de agentes |
| Lotes | Oculta | Registro de cargas de Excel |
| Auditoría | Oculta | Bitácora de operaciones |
| Asignaciones | Oculta | Historial de asignaciones por cliente |

---

## 10. Problemas comunes y soluciones

| Error / Síntoma | Causa probable | Solución |
|-----------------|----------------|----------|
| `User has not enabled the Apps Script API` | API no activada en la cuenta | Ir a https://script.google.com/home/usersettings y activarla. Esperar 1-2 min. |
| `Skipping push.` | clasp no detectó cambios | Usar `clasp push --force` |
| `Project contents must include a manifest file named appsscript` | Falta `appsscript.json` | Verificar que exista `google-apps-script/appsscript.json` |
| Cambios no se reflejan en el Sheet | Código no subido | Ejecutar `npm run push` |
| MicroSIP no recibe datos | Web App no desplegada o URL antigua | Ejecutar `npm run deploy` y actualizar `microsip.ini` |
| Error de autenticación clasp | Sesión expirada | Ejecutar `npm run login` nuevamente |

---

## 11. Enlaces importantes

- **Proyecto Apps Script:** https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- **Habilitar Apps Script API:** https://script.google.com/home/usersettings
- **Documentación clasp:** https://github.com/google/clasp
- **Google Apps Script (referencia):** https://developers.google.com/apps-script

---

## 12. Checklist antes de terminar una sesión

- [ ] Se editaron archivos en `google-apps-script/`
- [ ] Se ejecutó `npm run push` para subir cambios
- [ ] Si se modificó `WebAppMicroSIP.gs`, se ejecutó `npm run deploy` y se actualizó `microsip.ini` (si corresponde)
- [ ] Se verificó en el navegador (`npm run open`) que los archivos estén en Apps Script

---

> **Nota:** Este archivo (`AGENTS.md`) debe leerse al inicio de cada sesión para mantener el contexto del proyecto y el flujo de desarrollo automatizado con clasp.
