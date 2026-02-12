/**
 * Carnicería Control - Inicialización de Hojas
 */

// ============================================================================
// INICIALIZACIÓN DE HOJAS
// ============================================================================

/**
 * Inicializa la estructura de hojas si no existen
 */
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Crear hojas si no existen
  Object.values(SHEET_NAMES).forEach(sheetName => {
    if (!ss.getSheetByName(sheetName)) {
      ss.insertSheet(sheetName);
    }
  });

  // Configurar encabezados de cada hoja
  setupConfigSheet();
  setupProductsSheet();
  setupCategoriesSheet();
  setupPOSCategoriesSheet();
  setupTaxesSheet();
  setupTagsSheet();
  setupSyncLogSheet();
  setupPendingChangesSheet();

  SpreadsheetApp.getUi().alert('✓ Estructura de hojas inicializada correctamente');
}

function setupConfigSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);

  // Limpiar y configurar
  sheet.clear();
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 400);

  const headers = [
    ['Configuración', 'Valor'],
    ['odoo_url', 'https://sgb-carnes2.odoo.com'],
    ['odoo_db', 'sgb-carnes2'],
    ['odoo_username', 'arguinlu@gmail.com'],
    ['odoo_api_key', '← PONER API KEY AQUÍ'],
    ['last_sync', ''],
    ['sync_status', 'No sincronizado']
  ];

  sheet.getRange(1, 1, headers.length, 2).setValues(headers);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#ffffff');
  sheet.getRange(5, 2).setBackground('#fff3cd'); // Resaltar campo de API key
}

function setupProductsSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  sheet.clear();

  const headers = [
    'odoo_id',
    'name',
    'default_code',
    'barcode',
    'list_price',
    'standard_price',
    'categ_id',
    'categ_name',
    'pos_categ_id',
    'pos_categ_name',
    'taxes_id',
    'tax_name',
    'available_in_pos',
    'active',
    'type',
    'tags',
    'margin',
    'margin_percent',
    'modified',
    'sync_status'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

function setupCategoriesSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CATEGORIES);
  sheet.clear();

  const headers = ['odoo_id', 'name', 'parent_id', 'parent_name', 'complete_name', 'product_count'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
}

function setupPOSCategoriesSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.POS_CATEGORIES);
  sheet.clear();

  const headers = ['odoo_id', 'name', 'parent_id', 'parent_name', 'sequence'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
}

function setupTaxesSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAXES);
  sheet.clear();

  const headers = ['odoo_id', 'name', 'amount', 'type_tax_use', 'active'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
}

function setupTagsSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  sheet.clear();

  const headers = ['dimension', 'tag_name', 'color', 'product_count'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  // Agregar tags por defecto según las dimensiones del requerimiento
  const defaultTags = [
    ['Tipo', 'Materia Prima', '#3498db', 0],
    ['Tipo', 'Elaboración Propia', '#2ecc71', 0],
    ['Tipo', 'Reventa', '#9b59b6', 0],
    ['Conservación', 'Perecedero', '#e74c3c', 0],
    ['Conservación', 'No perecedero', '#95a5a6', 0],
    ['Conservación', 'Congelado', '#3498db', 0],
    ['Departamento', 'Mostrador carnicería', '#e67e22', 0],
    ['Departamento', 'Pollería', '#f39c12', 0],
    ['Departamento', 'Fiambrería', '#d35400', 0],
    ['Departamento', 'Almacén', '#7f8c8d', 0],
    ['Departamento', 'Rotisería', '#c0392b', 0],
    ['Integridad', 'Con hueso', '#8e44ad', 0],
    ['Integridad', 'Sin hueso', '#2980b9', 0],
    ['Integridad', 'Entero', '#16a085', 0],
    ['Integridad', 'Trozado', '#27ae60', 0],
    ['Integridad', 'Molido', '#f1c40f', 0],
    ['Perfil comercial', 'Alto margen', '#2ecc71', 0],
    ['Perfil comercial', 'Gancho/precio', '#e74c3c', 0],
    ['Perfil comercial', 'Estacional', '#9b59b6', 0]
  ];

  sheet.getRange(2, 1, defaultTags.length, 4).setValues(defaultTags);
  sheet.setFrozenRows(1);
}

function setupSyncLogSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SYNC_LOG);
  sheet.clear();

  const headers = ['timestamp', 'direction', 'type', 'records_affected', 'status', 'message'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
}

function setupPendingChangesSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PENDING_CHANGES);
  sheet.clear();

  const headers = ['product_id', 'product_name', 'field_changed', 'old_value', 'new_value', 'timestamp'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a1a1a')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
}
