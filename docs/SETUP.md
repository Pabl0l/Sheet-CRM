# Ascend CRM — Guía de Instalación y Configuración

Esta guía describe cómo instalar y configurar Ascend Sheets CRM desde cero en una nueva máquina o instalación.

---

## Estructura del proyecto

```
Ascend Sheets CRM/
├── google-apps-script/      # Código fuente de Apps Script (se sube con clasp)
│   ├── appsscript.json      # Manifiesto de Apps Script (REQUERIDO por clasp)
│   ├── Code.gs              # onOpen, onEdit maestro, menú principal, wrapper Excel
│   ├── ConfigAgentes.gs     # ConfigAgentes: 17 columnas (A-Q), fórmulas, fila TOTAL
│   ├── Datos.gs             # Hoja "Datos": RESUMEN CRM con fórmulas nativas
│   ├── ConstantesYUtilidades.gs # Constantes, normalización, utilidades (COL = COL_CRM)
│   ├── Auditoria.gs         # Bitácora de operaciones + hoja Errores
│   ├── HojasAgentes.gs      # Creación y gestión de hojas por agente
│   ├── HojaCRM.gs           # Operaciones sobre hoja CRM
│   ├── DistribucionAgentes.gs   # Distribución equitativa de leads
│   ├── CargaExcel.gs        # Procesamiento de Excel/CSV (incluye rellenarPaisesVacios_)
│   ├── DuplicadosYFiltros.gs    # Detección de duplicados, limpiar hojas de agentes
│   ├── PanelControlYAgentes.gs  # Panel de control, obtenerAgentesDesdeHojas, contarClientesCRMporAgente_
│   ├── ForzarActualizacion.gs   # Limpiar Conectados, Limpiar Mal momento y Not interest
│   ├── RedistribucionConectados.gs # Revolver conectados entre agentes
│   ├── ExportacionYEstandarizacion.gs # Estandarización de nombres de asesores
│   ├── LotesAsignaciones.gs # Registro de lotes e historial de asignaciones
│   ├── ConfigurarInicial.gs # setup inicial: hojas, encabezados, agentes
│   ├── TriggersYProteccion.gs   # Triggers automáticos y protección de hojas
│   ├── WebAppMicroSIP.gs    # Web App: doGet / doPost para MicroSIP
│   ├── BusquedaYReasignacion.gs # Diálogo de búsqueda y reasignación
│   ├── Perfilados.gs        # Lista negra PERFILADOS
│   ├── *.html               # Diálogos HTML (AcercaDe, CargarExcel, DistribuirAgentes, etc.)
├── tests/                   # Pruebas de lógica (Node.js)
│   ├── logic.test.js        # 16 tests de lógica pura
│   ├── menu.test.js         # 15 tests de menú y referencias
│   ├── validate-gs.js       # Validador estático de .gs (0 errores)
│   └── validar-correcciones.js # 9 validaciones de correcciones críticas
├── docs/
│   └── SETUP.md             # Este archivo
├── microsip/                # Referencia del código fuente de MicroSIP
├── templates/               # Plantillas de Excel de ejemplo
├── backups/                 # Respaldos automáticos del CRM
├── AGENTS.md                # Contexto completo del proyecto (leer antes de trabajar)
├── CLASP.md                 # Guía rápida de uso de clasp
├── README.md                # Documentación de usuario final
└── package.json             # Scripts npm (push, pull, deploy, login...)
```

---

## Paso 0: Requisitos previos

- Node.js y npm instalados.
- Acceso a Google Apps Script con la API habilitada.
- Cuenta de Google con acceso al spreadsheet del CRM.

---

## Paso 1: Configurar clasp (primera vez en la máquina)

```bash
# 1. Instalar clasp globalmente
npm install -g @google/clasp

# 2. Autenticarse con Google (abre el navegador)
npm run login

# 3. Habilitar la Apps Script API (una sola vez por cuenta)
# Ir a: https://script.google.com/home/usersettings
# Activar: "Enable the Apps Script API"
# Esperar 1-2 minutos

# 4. Verificar configuración del proyecto
cat .clasp.json
# Debe mostrar el scriptId y rootDir: "google-apps-script"
```

---

## Paso 2: Subir el código a Apps Script

```bash
# Estar en la raíz del proyecto
cd "C:\Users\Usuario\Desktop\Ascend Sheets CRM"

# Subir todos los archivos a Apps Script
npm run push -- --force

# (Opcional) Abrir el proyecto en el navegador para verificar
npm run open
```

---

## Paso 3: Desplegar la Web App para MicroSIP

```bash
# 1. Desplegar como Web App
npm run deploy

# 2. Verificar que la implementación quede en acceso "Cualquier usuario"
#    (Implementar -> Administrar implementaciones -> lapiz -> Quien tiene acceso)
```

**URL del Web App:**
```
https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

### Configurar en MicroSIP

Archivos (ambos deben tener la misma URL; codificación UTF-16 LE con BOM):
- `C:\Users\Usuario\Desktop\Microsip_MOD\microsip.ini`
- `C:\Users\Usuario\Desktop\Microsip_MOD\MicroSIP-3.22.16-src\Release\microsip.ini` (el que lee el ejecutable)

```ini
crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

> Nota: `%APPDATA%\microsip.ini` **no existe** en esta máquina; la configuración real está junto al ejecutable.
> Además, `settings.h` define `CRM_WEB_APP_URL_FORZADO` con esta misma URL, que tiene prioridad sobre el INI.

---

## Paso 4: Configuración inicial del Sheet

Desde el editor de Apps Script:

1. Ejecutar `configurarAscendCRMInicial()` — crea hojas, encabezados, columnas ocultas, hojas de los 7 agentes, hoja ConfigAgentes, hoja Datos, hoja Errores.
2. Agentes (extensiones): 101, 102, 103, 104, 105, 106, 113.
3. Recargar el Sheet → aparece el menú **Ascend CRM**.

---

## Paso 5: Estructura de hojas esperada

Después de ejecutar `configurarAscendCRMInicial()`:

| Hoja | Visible | Propósito |
|------|---------|-----------|
| CRM | Sí | Base maestra de clientes |
| `Nombre - EXT` (×7) | Sí | Hoja de trabajo de cada agente |
| ConfigAgentes | Oculta | Configuración de agentes + fórmulas nativas de conteo (17 columnas A-Q) |
| Datos | Oculta | RESUMEN CRM con fórmulas nativas de Google Sheets |
| Lotes | Oculta | Registro de cargas de Excel |
| Auditoría | Oculta | Bitácora de operaciones |
| Asignaciones | Oculta | Historial de asignaciones por cliente |
| Errores | Oculta | Registro de errores del sistema |
| PERFILADOS | Sí | Lista negra de clientes ya atendidos |

### Columnas ocultas

**CRM:** G..T (7-20) y V (22) — Entidad, Edad, Ocupacion, Monto, Como lo hizo, Hace cuanto, Ultimo llamado, Bancos, App, Plataforma, Tarjeta de credito, Wallet digital, Estado de animo, Tiempo de llamada, Archivo de origen.

**Hojas de agente:** G..T (7-20) — mismas columnas ocultas excepto Archivo de origen.

---

## Paso 6: Flujo de trabajo diario

1. **Asistente** ejecuta "Importar nueva base" o "Cargar clientes" para integrar datos de Excel/CSV.
2. **Asistente** ejecuta "Rellenar países vacíos" si es necesario.
3. **Asistente** ejecuta "Marcar perfilados" para proteger clientes ya atendidos.
4. **Asistente** ejecuta "Distribuir a agentes" o "Cargar clientes" para repartir leads.
5. **Agentes** ven sus clientes en MicroSIP (cada uno en su hoja `Nombre - EXTENSION`).
6. **Agentes** actualizan tipificación y comentarios desde MicroSIP → se propaga automáticamente a CRM.
7. **Asistente** revisa "Panel de control" y "Auditoría".
8. Periódicamente, ejecutar "Limpiar Mal momento y Not interest" o "Limpiar Conectados" para mantener las hojas de agentes limpias.
9. Ejecutar "Revolver conectados entre agentes" para redistribuir conectados entre agentes de una oficina.

---

## Reglas de negocio clave

- Cada cliente se identifica permanentemente por su **número de teléfono** (columna D).
- Un cliente solo puede tener **un asesor asignado** a la vez.
- Las distribuciones son **atómicas**: si falla algo, no hay cambios parciales.
- Las reasignaciones **conservan el historial** en la hoja Asignaciones.
- Los fallos se registran en la hoja **Errores** y en **Auditoría**.

---

## Comandos disponibles (npm)

| Comando | Qué hace | Cuándo usarlo |
|---------|----------|---------------|
| `npm run login` | Autenticar con Google (OAuth) | Primera vez |
| `npm run push` | Subir cambios locales a Apps Script | Después de cada edición |
| `npm run push -- --force` | Forzar subida aunque clasp diga "Skipping push" | Si no se suben cambios |
| `npm run pull` | Descargar cambios remotos a local | Si se editó directamente en Apps Script |
| `npm run status` | Ver estado de sincronización local vs remoto | Para verificar |
| `npm run deploy` | Crear versión y desplegar Web App | Para actualizar MicroSIP |
| `npm run open` | Abrir proyecto en el navegador | Para inspeccionar |
| `npm run logs` | Ver logs de ejecución de Apps Script | Para depurar |

---

## Pruebas automatizadas

Ejecutar antes de empujar cambios a producción:

```bash
# Tests de lógica pura
node tests/logic.test.js

# Tests de menú y referencias
node tests/menu.test.js

# Validador estático de archivos .gs
node tests/validate-gs.js

# Validaciones de correcciones críticas
node tests/validar-correcciones.js
```

Todos deben pasar con 0 fallos.

---

## Problemas comunes y soluciones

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

## Enlaces importantes

- **Proyecto Apps Script:** https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- **Habilitar Apps Script API:** https://script.google.com/home/usersettings
- **Documentación clasp:** https://github.com/google/clasp
- **Google Apps Script (referencia):** https://developers.google.com/apps-script
- **GitHub repositorio:** https://github.com/Pabl0l/Sheet-CRM

---

> **Nota:** Antes de iniciar cualquier sesión de trabajo, leer `AGENTS.md` para obtener el contexto completo del proyecto, incluyendo las correcciones críticas aplicadas y la arquitectura de ConfigAgentes y hoja Datos.
