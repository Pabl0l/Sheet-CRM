# Ascend CRM

CRM basado en Google Sheets + Google Apps Script para centralizar, gestionar y distribuir bases de clientes.

## Usuarios
- **Asistente administrativa:** opera desde una computadora, gestiona el Google Sheet directamente.
- **Agentes (7):** ext. 101, 102, 103, 104, 105, 106, 113. Trabajan desde MicroSIP (cada uno en su hoja `Nombre - EXTENSION`).
- **MicroSIP (frontend):** cliente C++ de escritorio (`Microsip_MOD`) que consume el web app de Apps Script de este proyecto para leer leads y guardar tipificación/comentarios. Los dos proyectos son independientes y se integran únicamente mediante el web app de Google Apps Script.

## Estructura del proyecto

| Carpeta | Contenido |
|---------|-----------|
| `google-apps-script/` | Código de Apps Script (ConstantesYUtilidades.gs, Code.gs, ConfigAgentes.gs, Datos.gs, etc.) |
| `docs/` | Guía de instalación (SETUP.md) |
| `tests/` | Pruebas unitarias de lógica (logic.test.js, menu.test.js, validate-gs.js, validar-correcciones.js) |
| `playwright/` | Pruebas automatizadas de navegador |
| `microsip/` | Referencia del código fuente de MicroSIP |
| `templates/` | Plantillas de Excel de ejemplo |
| `backups/` | Respaldos automáticos |

## Instalación rápida

Consulta `docs/SETUP.md` para los pasos detallados:

1. Crear Google Sheet con nombre "Ascend CRM".
2. Subir el código de Apps Script con `clasp push` (ver AGENTS.md para detalles de autenticación).
3. Desplegar como web app y configurar `crmWebAppUrl` en `microsip.ini`.
4. Ejecutar `configurarAscendCRMInicial()` para crear hojas, encabezados y agentes.
5. Usar el menú "Ascend CRM" desde la interfaz de Sheets.

## Reglas de negocio

- Teléfono = identificador permanente del cliente.
- Una sola asignación activa por cliente.
- Operaciones atómicas (todo o nada).
- Historial de reasignaciones conservado.
- Auditoría completa de todas las operaciones.

## Hojas del sistema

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

## Menú principal (Ascend CRM)

| Ítem | Función | Requiere oficina |
|------|---------|------------------|
| Importar nueva base | `cargarExcelMenu` | No |
| Cargar clientes | `distribuirMenu` | No |
| Marcar perfilados | `protegerPerfiladosMenu` | No |
| Limpiar Mal momento y Not interest | `limpiarMalMomentoYNotInterestMenu` | No |
| Limpiar Conectados | `limpiarConectadosMenu` (diálogo) | Sí |
| Revolver conectados entre agentes | `revolverConectadosEntreAgentesMenu` (diálogo) | Sí |
| Organizar lista por estado > Hoja actual | `organizarListaHojaActualMenu` | No |
| Organizar lista por estado > Todos los agentes | `organizarListaTodosAgentesMenu` | No |
| Organizar lista por estado > CRM | `organizarListaCRMMenu` | No |
| Rellenar países vacíos | `rellenarPaisesVaciosMenu` | No |
| Verificar Agentes (submenú) | `estandarizarPerfiladosMenu`, `estandarizarNombresAsesoresMenu`, `configurarAgentesMenu` | No |
| Ver auditoría | `verAuditoriaMenu` | No |
| Acerca de Ascend CRM | `acercaMenu` | No |

## Integración con MicroSIP (frontend)

Este proyecto es el **backend único** para MicroSIP. El cliente C++ de escritorio (`Microsip_MOD`) consume el web app de Apps Script desplegado desde aquí para:

- **GET** `.../exec?extension=101` → devuelve los leads del agente en JSON
- **POST** `.../exec` → guarda tipificación y campos del formulario (columnas F..U) buscando por número en columna D

La URL del web app desplegado se configura en `microsip.ini` de MicroSIP_MOD:
```ini
crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

Los dos proyectos son independientes; cualquier cambio en la lógica de Sheets se hace aquí y se despliega con `npm run push` / `npm run deploy`.

## Correcciones críticas aplicadas

Se corrigieron 9 errores críticos de lógica y 5 problemas menores de rendimiento/menú. Ver historial completo en `AGENTS.md` sección 14.

## Enlaces importantes

- **Proyecto Apps Script:** https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- **GitHub repositorio:** https://github.com/Pabl0l/Sheet-CRM
- **Documentación clasp:** https://github.com/google/clasp
