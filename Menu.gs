/**
 * Carnicería Control - Menú personalizado y entrada principal
 */

// ============================================================================
// MENÚ PERSONALIZADO
// ============================================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🥩 Carnicería Control')
    .addItem('🔧 Inicializar hojas', 'initializeSheets')
    .addSeparator()
    .addItem('🔌 Test conexión Odoo', 'testOdooConnection')
    .addItem('⬇️ Sincronizar desde Odoo', 'syncFromOdoo')
    .addItem('⬆️ Sincronizar a Odoo', 'syncToOdoo')
    .addSeparator()
    .addItem('📊 Abrir Dashboard', 'openDashboard')
    .addToUi();
}

/**
 * Abre el dashboard web (como webapp)
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Carnicería Control')
    .setFaviconUrl('https://www.gstatic.com/images/branding/product/1x/sheets_48dp.png');
}

/**
 * Abre el dashboard como diálogo modal
 */
function openDashboard() {
  const html = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setWidth(1400)
    .setHeight(900);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Carnicería Control - Dashboard');
}
