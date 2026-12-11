# Ascend CRM

CRM basado en Google Sheets + Google Apps Script para centralizar, gestionar y distribuir bases de clientes.

## Usuarios
- **Asistente administrativa:** opera desde una computadora, gestiona el Google Sheet directamente.
- **Agentes (7):** ext. 101, 102, 103, 104, 105, 106, 113. Trabajan desde MicroSIP (cada uno en su hoja `Nombre - EXTENSION`).

## Estructura del proyecto

| Carpeta | Contenido |
|---------|-----------|
| `google-apps-script/` | Código de Apps Script (Utilidades.gs, Code.gs, AscendCRM.gs) |
| `docs/` | Guía de instalación (SETUP.md) |
| `playwright/` | Pruebas automatizadas de navegador |
| `microsip/` | Referencia del código fuente de MicroSIP |
| `templates/` | Plantillas de Excel de ejemplo |
| `backups/` | Respaldos automáticos |

## Instalación rápida

Consulta `docs/SETUP.md` para los pasos detallados:

1. Crear Google Sheet con nombre "Ascend CRM".
2. Pegar los 3 archivos de Apps Script en el editor.
3. Desplegar como web app y configurar `crmWebAppUrl` en `microsip.ini`.
4. Usar el menú "Ascend CRM" desde la interfaz de Sheets.

## Reglas de negocio

- Teléfono = identificador permanente del cliente.
- Una sola asignación activa por cliente.
- Operaciones atómicas (todo o nada).
- Historial de reasignaciones conservado.
- Auditoría completa de todas las operaciones.
