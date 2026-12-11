/**
 * Ascend CRM — Prueba automatizada con Playwright (guía visual / checklist)
 * 
 * Este script NO puede hacer login automático en Google (OAuth/2FA) ni desplegar
 * la web app de Apps Script. Sirve como checklist guiado: abre Google Sheets,
 * crea el libro, renombra y deja instrucciones claras para los pasos manuales.
 *
 * Requisitos previos:
 *   npm init -y
 *   npm install playwright
 *   npx playwright install chromium
 *
 * Ejecución:
 *   npx playwright test setup.test.js
 *   o: node setup.test.js (con playwright configurado)
 */

const { chromium } = require('playwright');

const CHECKLIST = [
  '1. Crear Google Sheet en blanco y nombrarlo "Ascend CRM".',
  '2. Anotar el ID del spreadsheet (URL: .../d/[ID]/edit).',
  '3. Extensiones → Apps Script. Crear archivos: Utilidades.gs, Code.gs, AscendCRM.gs.',
  '4. Pegar el contenido de google-apps-script/*.gs en cada archivo y guardar.',
  '5. Autorizar permisos la primera vez que ejecutes cualquier función.',
  '6. Recargar el Sheet: debe aparecer el menú "Ascend CRM".',
  '7. Ejecutar "configurarAscendCRMInicial" (una sola vez).',
  '8. Verificar: hoja CRM + 7 hojas agente (Nombre - EXTENSION) + hojas del sistema ocultas.',
  '9. Verificar columnas ocultas: G..T y V en CRM; G..T en hojas de agente.',
  '10. Subir un sample .xlsx (menú Cargar Excel de clientes) y revisar previsualización/lote.',
  '11. Ejecutar "Distribuir a agentes" → verificar columna W en CRM y filas en hojas de agente.',
  '12. Desplegar Code.gs como web app (Implementar → Nueva implementación → Aplicación web).',
  '13. Copiar URL /exec y escribirla en %APPDATA%\microsip.ini (clave crmWebAppUrl, UTF-16 LE con BOM).',
  '14. Probar MicroSIP: GET ?extension=101 y POST con tipificación/comentarios.',
  '15. Verificar que los cambios llegan a la hoja CRM (columna F y U).',
  '16. Revisar menú: Panel de control, Auditoría, Respaldo, Búsqueda, Reasignación, Exportación.'
];

(async () => {
  const browser = await chromium.launch({ headless: false, slowMo: 400 });
  const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
  const page = await context.newPage();

  console.log('🚀 Ascend CRM — Checklist de configuración (Playwright)\n');
  CHECKLIST.forEach((item, i) => console.log(`   ${i + 1}. ${item}`));
  console.log('\n');

  try {
    // 1. Ir a Google Sheets
    console.log('📍 Abriendo Google Sheets...');
    await page.goto('https://sheets.google.com', { waitUntil: 'domcontentloaded' });
    await page.waitForTimeout(3000);

    console.log('⚠️  Si no estás logueado en Google, inicia sesión ahora.');
    console.log('   Esperando 15 segundos para login manual...\n');
    await page.waitForTimeout(15000);

    // 2. Crear nuevo spreadsheet
    const nuevoBtn = await page.locator('text=Hoja de cálculo en blanco').first();
    if (await nuevoBtn.count() > 0) {
      console.log('📊 Creando nuevo Google Sheet...');
      await nuevoBtn.click();
      await page.waitForTimeout(5000);

      // 3. Renombrar
      console.log('📝 Renombrando a "Ascend CRM"...');
      const titleInput = await page.locator('input[aria-label*="Nombre del documento"]').first();
      if (await titleInput.count() > 0) {
        await titleInput.click();
        await page.keyboard.press('Ctrl+A');
        await titleInput.type('Ascend CRM', { overwrite: true });
        await page.keyboard.press('Enter');
        await page.waitForTimeout(2000);
        console.log('   ✓ Libro renombrado.');
      }
    }

    console.log('\n📋 Próximos pasos manuales (ver checklist arriba):');
    console.log('   - Extensiones → Apps Script → pegar los 3 archivos .gs');
    console.log('   - Ejecutar configurarAscendCRMInicial');
    console.log('   - Desplegar web app y configurar microsip.ini');

    console.log('\n👀 Navegador mantenido abierto para inspección visual (5 min).');
    await page.waitForTimeout(300000);

  } catch (err) {
    console.error('❌ Error durante la prueba:', err.message);
  } finally {
    // await browser.close(); // descomenta para cerrar automáticamente
  }
})();
