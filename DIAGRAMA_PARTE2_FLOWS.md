# 📊 DIAGRAMA DE FLUJO — ASCEND SHEETS CRM
## Parte 2: Flujos principales (Mermaid)

---

## FLUJO A: Apertura y menú principal (`onOpen`)

```mermaid
flowchart TD
    A[Usuario abre Google Sheet] --> B[onOpen() se ejecuta]
    B --> C[Crear menú 'Ascend CRM']
    C --> D[actualizarConteosAgentes(ss)]
    D --> E[Sincroniza ConfigAgentes con columna W del CRM]
    E --> F[Menú listo para el usuario]
    
    subgraph Opciones del menú
        G[Cargar Excel de clientes]
        H[Detectar duplicados CRM]
        I[Distribuir a agentes]
        J[Sincronizar MicroSIP]
        K[Panel de control]
        L[Auditoría]
        M[Respaldar base de datos]
        N[Filtros hojas agente]
        O[Buscar / filtrar clientes]
        P[Reasignar cliente]
        Q[Exportar reporte gestión]
        R[Configuración triggers/protección]
        S[Estandarización asesores]
    end
    
    F --> G
    F --> H
    F --> I
    F --> J
    F --> K
    F --> L
    F --> M
    F --> N
    F --> O
    F --> P
    F --> Q
    F --> R
    F --> S
```

---

## FLUJO B: Edición en hoja de agente → CRM (`onEdit` → `onEditHojaAgente_`)

```mermaid
flowchart TD
    A[Agente edita celda en su hoja 'Nombre - EXT'] --> B[onEdit(e)]
    B --> C{nombreHoja es CRM/ConfigAgentes/Lotes/Auditoría/Asignaciones?}
    C -->|No| D[onEditHojaAgente_(e)]
    C -->|Sí| E[Saltar a paso F]
    
    D --> F{Columna es Tipificación o Comentarios?}
    F -->|No| G[Fin]
    F -->|Sí| H[Obtener número de celular col D]
    H --> I{Número vacío?}
    I -->|Sí| G
    I -->|No| J[Extraer extensión del nombre hoja]
    J --> K{Extensión vacía?}
    K -->|Sí| G
    K -->|No| L[Buscar número en hoja CRM col D]
    L --> M{Cliente encontrado en CRM?}
    M -->|No| G
    M -->|Sí| N{Col = Tipificación y valor nuevo?}
    N -->|Sí| O[Escribir tipificación en CRM col F]
    N -->|No| P[Saltar]
    O --> Q{Estado anterior diferente?}
    Q -->|Sí| R[registrarCambioEstado_ en Auditoría]
    Q -->|No| S[Saltar]
    P --> T{Col = Comentarios y valor nuevo?}
    T -->|Sí| U[Escribir comentarios en CRM col U]
    T -->|No| V[Fin]
    R --> V
    U --> V
    V --> W[registrarAuditoriaCode_ ONEDIT_SYNC_AGENTE]
    W --> X[Fin]
    
    E --> Y[nombreHoja === CRM y col === W (Asesor)?]
    Y -->|Sí| Z[onEditColumnaW(e)]
    Y -->|No| AA[Fin]
    Z --> AB[actualizarConteosAgentes(ss)]
    AB --> AA
```

---

## FLUJO C: Carga de Excel → CRM (`cargarExcelMenu` → `procesarDatosArchivoMultHoja_`)

```mermaid
flowchart TD
    A[Usuario elige 'Cargar Excel de clientes'] --> B[Abre diálogo CargarExcel.html]
    B --> C[Usuario sube archivo .xlsx/.csv base64]
    C --> D[subirYLeerExcelWrapper llama subirYLeerExcel_]
    D --> E[Guardar Excel temporal en Drive carpeta 'Ascend CRM - Temp']
    E --> F[Convertir a Google Sheets automáticamente]
    F --> G[Leer cada hoja: detectar columnas, estado por defecto]
    G --> H[procesarDatosArchivoMultHoja_(hojas, archivoNombre)]
    
    H --> I[leerCRMIndexado_ - mapa clientes existentes por teléfono]
    I --> J[Para cada registro:]
    J --> K{Teléfono vacío?}
    K -->|Sí| L[Omitir, contar sinTel]
    K -->|No| M{Teléfono ya en CRM o en lote?}
    M -->|Sí| N[Duplicado: si estado nuevo tiene mayor prioridad, marcar para actualizar]
    M -->|No| O[Construir fila CRM 23 columnas]
    O --> P[registrosNuevos++]
    
    P --> Q[Escribir filas nuevas a CRM en lotes de 2000]
    Q --> R[Aplicar actualizaciones de estado por prioridad]
    R --> S[registrarLote_ en hoja Lotes]
    S --> T[registrarAuditoria_ CARGA_ARCHIVO_MULTIHOJA]
    T --> U[actualizarConteosAgentes ss]
    U --> V[Devolver resumen: leídos, nuevos, duplicados, errores]
```

---

## FLUJO D: Distribución a agentes (`distribuirMenu` → `ejecutarDistribucionServidor`)

```mermaid
flowchart TD
    A[Usuario elige 'Distribuir a agentes'] --> B[Abrir diálogo DistribuirAgentes.html]
    B --> C[obtenerDatosDistribucion() o Rapido]
    C --> D[Leer agentes activos + clientes 'Nuevo' sin asignar col W]
    D --> E[Usuario configura cantidad por agente o equitativo]
    E --> F[ejecutarDistribucionServidor(config, equitativo)]
    
    F --> G{Filtrar clientes Tipificación='Nuevo' y Asesor vacío}
    G -->|Sin clientes| H[Error: no hay clientes disponibles]
    G -->|Con clientes| I[Calcular cuántos recibe cada agente]
    
    I --> J[Para cada agente:]
    J --> K[asegurarHojaAgente_ crear hoja si no existe]
    K --> L[Escribir filas cliente en hoja agente lotes 2000]
    L --> M[Actualizar CRM col W = 'Nombre - Extensión']
    M --> N[Registrar en hoja Asignaciones]
    N --> O[Siguiente agente]
    
    O --> P[actualizarConteosAgentes ss]
    P --> Q[registrarLote_ DISTRIBUCION]
    Q --> R[registrarAuditoria_]
    R --> S[Devolver ok + mensaje]
```

---

## FLUJO E: MicroSIP WebApp (`doPost` → `propagarACRM_`)

```mermaid
flowchart TD
    A[MicroSIP envía POST JSON con número, extensión, campos] --> B[doPost(e)]
    B --> C{Body JSON válido?}
    C -->|No| D[Devolver error JSON]
    C -->|Sí| E{Número y extensión presentes?}
    E -->|No| D
    E -->|Sí| F{Hay algo que escribir?}
    F -->|No| D
    F -->|Sí| G[openSpreadsheetWeb_ por SHEET_ID fijo]
    G --> H[findSheetByExtensionWeb_ encontrar hoja agente]
    H --> I{Hoja agente existe?}
    I -->|No| D
    I -->|Sí| J[Buscar número en col D de hoja agente]
    J --> K{Número encontrado?}
    K -->|No| D
    K -->|Sí| L[Escribir campos en hoja agente: tipificación, comentarios, etc.]
    L --> M[propagarACRM_ escribir mismos campos en hoja CRM]
    M --> N[registrarAuditoriaCode_ AGENTE_ACTUALIZA_CRM]
    N --> O[Devolver JSON ok:true]
```

---

## FLUJO F: Reasignación manual de cliente

```mermaid
flowchart TD
    A[Usuario elige 'Reasignar cliente a otro agente'] --> B[Abrir diálogo ReasignarCliente.html]
    B --> C[reasignarCliente_(numero, nuevoNombre, nuevoExt, motivo)]
    C --> D[Buscar número en CRM col D]
    D --> E{Cliente encontrado?}
    E -->|No| F[Error: no se encontró]
    E -->|Sí| G{Agente destino existe y está activo?}
    G -->|No| H[Error: agente no válido]
    G -->|Sí| I[Actualizar CRM col W = nuevoAsesor]
    I --> J[registrarAsignacion_ en hoja Asignaciones historial]
    J --> K[registrarAuditoria_ REASIGNACION]
    K --> L[Devolver ok:true]
```

---

## FLUJO G: Limpieza de hojas de agentes (`limpiarHojasAgentesMenu`)

```mermaid
flowchart TD
    A[Usuario elige 'Limpiar hojas de agentes'] --> B[Contar clientes asignados en CRM col W]
    B --> C{¿Hay clientes asignados?}
    C -->|No| D[Alerta: no hay nada que limpiar]
    C -->|Sí| E[Confirmar usuario]
    E -->|No| F[Fin]
    E -->|Sí| G[Para cada extensión en AGENTES_EXTENSIONES:]
    G --> H[Encontrar hoja 'Nombre - EXT']
    H --> I[Vaciar contenido filas 2 en adelante]
    I --> J[Contar filas borradas]
    J --> K[Siguiente extensión]
    K --> L[Limpiar col W en CRM = vacía para liberar clientes]
    L --> M[registrarAuditoria_ LIMPIAR_HOJAS_AGENTES]
    M --> N[Alerta resumen]
```

---

Continuando en la Parte 3: análisis de funciones inútiles, vacías, duplicadas y recomendaciones.