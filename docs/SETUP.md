# Ascend CRM — Guía de Instalación y Configuración

## Estructura del proyecto

```
Ascend Sheets CRM/
├── google-apps-script/
│   ├── Utilidades.gs          # Constantes, normalización, fechas, auditoría, agentes, lotes
│   ├── Code.gs                # Web app para MicroSIP (GET/POST) + menú onOpen
│   └── AscendCRM.gs           # Lógica principal: Excel, duplicados, distribución, sync, panel, respaldo
├── playwright/
│   └── setup.test.js          # Prueba automatizada de creación y validación del Sheet
├── docs/
│   └── SETUP.md               # Este archivo
├── microsip/                  # Copia de referencia del código fuente de MicroSIP
├── templates/                 # Plantillas de Excel de ejemplo
├── backups/                   # Respaldos automáticos del CRM
└── README.md
```

---

## Paso 1: Crear el Google Sheet

1. Abre [Google Sheets](https://sheets.google.com).
2. Crea un nuevo libro de cálculo y ponle nombre: **Ascend CRM**.
3. Anota el ID del spreadsheet (está en la URL: `https://docs.google.com/spreadsheets/d/[ID]/edit`).

---

## Paso 2: Instalar el código de Google Apps Script

1. En el Google Sheet, ve a **Extensiones → Apps Script**.
2. Borra cualquier código existente en `Código.gs`.
3. Crea los siguientes archivos en el editor (archivo → nuevo archivo → script):

   - **Utilidades.gs** → pega el contenido de `google-apps-script/Utilidades.gs`
   - **Code.gs** → pega el contenido de `google-apps-script/Code.gs`
   - **AscendCRM.gs** → pega el contenido de `google-apps-script/AscendCRM.gs`

4. Guarda (ícono de disco o Ctrl+S).
5. Autoriza los permisos la primera vez que ejecutes cualquier función.

---

## Paso 3: Configurar el menú de Ascend CRM

1. Vuelve a la pestaña del Google Sheet.
2. Recarga la página (F5).
3. Aparecerá un nuevo menú: **Ascend CRM**.
4. Opciones disponibles:
   - **Cargar Excel de clientes**: pega datos CSV/tabulado para integrar a la base maestra.
   - **Detectar duplicados**: busca teléfonos repetidos y los marca con color.
   - **Distribuir a agentes**: reparte clientes sin asignar entre los 7 agentes.
   - **Sincronizar con MicroSIP**: empuja cambios de CRM a las hojas de los agentes.
   - **Panel de control**: métricas por estado y agente, alertas.
   - **Configurar agentes**: edita la lista de agentes (nombre, extensión, capacidad, activo/inactivo).
   - **Auditoría**: bitácora de todas las operaciones.
   - **Respaldar base de datos**: crea una copia del Sheet en Google Drive.

---

## Paso 4: Desplegar la web app para MicroSIP

1. En el editor de Apps Script, haz clic en **Implementar → Nueva implementación**.
2. Selecciona tipo: **Aplicación web**.
3. Ejecutar como: **Yo**.
4. Quién tiene acceso: **Cualquiera con el enlace**.
5. Haz clic en **Desplegar**.
6. Copia la URL de la aplicación (`.../exec`).
7. En el archivo `microsip.ini` de **MicroSIP_MOD** (en la carpeta del ejecutable `microsip.exe`, sección `[Settings]`), edita la clave:

   ```
   crmWebAppUrl=https://script.google.com/macros/s/AKfycbzAdZhC97LbwyBql9i-0SrGW79YpADe8740Y_JyZhZvWAYg42y4iMzHXmmYEwIf8piV/exec
   ```

8. Guarda el INI en codificación **UTF-16 LE con BOM**.

> **Nota:** Este web app es el backend único para MicroSIP. Los dos proyectos son independientes y se integran únicamente mediante esta URL.

---

## Paso 5: Estructura de hojas esperada

Después de ejecutar `Configurar agentes` por primera vez, se crearán automáticamente:

| Hoja | Propósito | Visible |
|------|-----------|---------|
| CRM | Base maestra con todos los clientes | Sí |
| Eduardo Diaz - 101 | Hoja del agente 101 | Sí |
| Sofia Taylor - 102 | Hoja del agente 102 | Sí |
| Jhon Miller - 103 | Hoja del agente 103 | Sí |
| Jose Angel - 104 | Hoja del agente 104 | Sí |
| Paula - 105 | Hoja del agente 105 | Sí |
| Oscar Benavides - 106 | Hoja del agente 106 | Sí |
| Agente 113 - 113 | Hoja del agente 113 | Sí |
| ConfigAgentes | Configuración de agentes (extensión, oficina, capacidad) | Oculta (se muestra al editar) |
| Lotes | Registro de cargas de Excel | Oculta |
| Auditoría | Bitácora de operaciones | Oculta (se muestra al ver) |
| Asignaciones | Historial de asignaciones por cliente | Oculta |

**Columnas ocultas** en CRM y hojas de agentes: Entidad, Edad, Ocupacion, Monto, Como lo hizo, Hace cuanto, Ultimo llamado, Bancos, App, Plataforma, Tarjeta de credito, Wallet digital, Estado de animo, Tiempo de llamada, Archivo de origen (solo en CRM).

---

## Paso 6: Flujo de trabajo diario

1. **Asistente** pega datos de Excel en "Cargar Excel de clientes".
2. El sistema valida, detecta duplicados y crea un lote.
3. **Asistente** ejecuta "Distribuir a agentes" → vista previa → confirma.
4. **Agentes** ven sus clientes en MicroSIP (cada uno en su hoja `Nombre - EXTENSION`).
5. **Agentes** actualizan tipificación y comentarios desde MicroSIP → se propaga automáticamente a CRM.
6. **Asistente** revisa "Panel de control" y "Auditoría".

---

## Reglas de negocio clave

- Cada cliente se identifica permanentemente por su **número de teléfono** (columna D).
- Un cliente solo puede tener **un asesor asignado** a la vez.
- Las distribuciones son **atómicas**: si falla algo, no hay cambios parciales.
- Las reasignaciones **conservan el historial** en la hoja Asignaciones.
- Los fallos de sincronización se registran en auditoría para reintento.
- Respaldos automáticos disponibles desde el menú.

---

## Soporte MicroSIP

- Cada agente usa su extensión SIP (101-106, 113) para leer/escribir solo su hoja.
- MicroSIP hace `GET ?extension=X` para ver sus leads y `POST` para guardar tipificación/comentarios.
- El web app de Apps Script propaga los cambios del agente a la hoja CRM maestra.
- El cliente MicroSIP (`Microsip_MOD`) se conecta mediante `crmWebAppUrl` en su `microsip.ini` (junto al ejecutable, UTF-16 LE con BOM).
