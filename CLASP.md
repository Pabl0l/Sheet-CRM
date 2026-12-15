# 📘 CLASP.md — Guía rápida de desarrollo con clasp

> **Propósito:** Evitar el copiar y pegar manual de archivos a Google Apps Script.  
> **Finalidad:** Sube automáticamente todo el código de `google-apps-script/` al proyecto de Apps Script con un solo comando, aumentando la productividad de desarrollo.

---

> **⚠️ Importante:** Este proyecto es el **backend único** para MicroSIP. Cualquier cambio subido aquí con `npm run push` y desplegado con `npm run deploy` afecta directamente al cliente C++ de escritorio (`Microsip_MOD`). Los dos proyectos son independientes; se integran únicamente mediante el web app de Apps Script.

---

## 🚀 ¿Qué es clasp?

**clasp** (*Command Line Apps Script Projects*) es la herramienta oficial de Google para gestionar proyectos de Apps Script desde la terminal. En lugar de abrir el navegador, crear archivos uno por uno y pegar el código manualmente, clasp sincroniza tu carpeta local con el proyecto en la nube.

### Antes (manual)
1. Abrir script.google.com
2. Crear archivo `Code.gs`, pegar contenido, guardar
3. Crear archivo `HojaCRM.gs`, pegar contenido, guardar
4. Repetir para los 20 archivos... cada vez que hay un cambio

### Después (con clasp)
1. Editar los archivos en tu editor local (VS Code, etc.)
2. Ejecutar `npm run push`
3. Todo se sube automáticamente a Apps Script

---

## 🔧 Comandos disponibles

Todos se ejecutan desde la raíz del proyecto:

```bash
# Autenticar con Google (solo la primera vez)
npm run login

# Subir todos los cambios locales a Apps Script ⭐ (usar este a diario)
npm run push

# Forzar subida incluso si clasp cree que no hay cambios
clasp push --force

# Descargar cambios remotos a tu PC
npm run pull

# Ver estado de sincronización (qué difiere local vs remoto)
npm run status

# Abrir el proyecto en el navegador
npm run open

# Ver logs de ejecución
npm run logs

# Desplegar como web app (para MicroSIP)
npm run deploy
```

---

## 📋 Flujo de trabajo típico (sesión de desarrollo)

```bash
# 1. Abrir la terminal en la raíz del proyecto
cd "C:\Users\Usuario\Desktop\Ascend Sheets CRM"

# 2. Editar cualquier archivo en google-apps-script/ con tu editor
#    Ejemplo: google-apps-script/Code.gs

# 3. Subir los cambios a Apps Script
npm run push

# 4. (Opcional) Verificar en el navegador
npm run open
```

---

## 🔑 Primera vez / Configuración inicial

Si abres una sesión nueva en otra computadora o reinstalaste todo:

1. **Instalar clasp** (una sola vez por máquina):
   ```bash
   npm install -g @google/clasp
   ```

2. **Autenticarse con Google:**
   ```bash
   npm run login
   ```
   Se abrirá el navegador para autorizar el acceso. Inicia sesión con la cuenta dueña del proyecto (`agentedeventasftd@gmail.com`).

3. **Habilitar la Apps Script API** (una sola vez por cuenta):
   Ve a: https://script.google.com/home/usersettings  
   Activa **"Enable the Apps Script API"**. Espera 1-2 minutos.

4. **Verificar configuración del proyecto:**
   - `.clasp.json` → apunta al `scriptId` correcto y a `google-apps-script/` como `rootDir`.
   - `google-apps-script/appsscript.json` → manifiesto requerido por clasp.

---

## 📁 Estructura relevante

```
Ascend Sheets CRM/
├── .clasp.json              # Configuración de clasp (scriptId + rootDir)
├── .claspignore             # Archivos que NO se suben
├── package.json             # Scripts npm (push, pull, deploy, etc.)
├── google-apps-script/      # Código fuente local (se sube con npm run push)
│   ├── appsscript.json      # Manifiesto de Apps Script (requerido)
│   ├── Code.gs
│   ├── HojaCRM.gs
│   ├── ... (20 archivos más)
│   └── *.html
├── docs/
├── playwright/
├── tests/
└── ...
```

---

## ⚠️ Problemas comunes y soluciones

| Problema | Solución |
|----------|----------|
| `User has not enabled the Apps Script API` | Ve a https://script.google.com/home/usersettings y habilita la API. Espera unos minutos. |
| `Skipping push.` | clasp no detectó cambios. Usa `clasp push --force` para forzar la subida. |
| `Project contents must include a manifest file named appsscript` | Asegúrate de que exista `google-apps-script/appsscript.json`. |
| No se suben cambios | Verifica que estés en la carpeta raíz del proyecto y que `.clasp.json` exista. |
| Error de autenticación | Ejecuta `npm run login` nuevamente. |

---

## 🎯 Resumen para cada sesión

Cuando abras este proyecto para trabajar:

1. Edita los archivos en `google-apps-script/`
2. Ejecuta `npm run push`
3. Listo. El código ya está en Apps Script, listo para probar en el Sheet o desplegar como web app.

> **Regla de oro:** Nunca copies y pegues código manualmente al editor de script.google.com. Todo pasa por `npm run push`.

---

## 🔗 Enlaces útiles

- Proyecto de Apps Script: https://script.google.com/u/0/home/projects/1S10KCI87CcrCzy9tMxH4HcWGbCpwG_ERNgzcq7KzfVdcMV1M4xU8Ip1w/edit
- Documentación oficial de clasp: https://github.com/google/clasp
- Habilitar Apps Script API: https://script.google.com/home/usersettings
