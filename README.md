# Ascend CRM

CRM basado en Google Sheets + Google Apps Script para centralizar, gestionar y distribuir bases de clientes.

## Usuarios
- **Asistente administrativa:** opera desde una computadora, gestiona el Google Sheet directamente.
- **Agentes (7):** ext. 101, 102, 103, 104, 105, 106, 113. Trabajan desde MicroSIP (cada uno en su hoja `Nombre - EXTENSION`).
- **MicroSIP (frontend):** cliente C++ de escritorio (`Microsip_MOD`) que consume el web app de Apps Script de este proyecto para leer leads y guardar tipificación/comentarios. Los dos proyectos son independientes y se integran únicamente mediante el web app de Google Apps Script.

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

## Integración con MicroSIP (frontend)

Este proyecto es el **backend único** para MicroSIP. El cliente C++ de escritorio (`Microsip_MOD`) consume el web app de Apps Script desplegado desde aquí para:

- **GET** `.../exec?extension=101` → devuelve los leads del agente en JSON
- **POST** `.../exec` → guarda tipificación y campos del formulario (columnas F..U) buscando por número en columna D

La URL del web app desplegado se configura en `microsip.ini` de MicroSIP_MOD:
```ini
crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
```

Los dos proyectos son independientes; cualquier cambio en la lógica de Sheets se hace aquí y se despliega con `npm run push` / `npm run deploy`.
