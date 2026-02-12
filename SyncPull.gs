/**
 * Carnicería Control - Sincronización PULL (Odoo → Sheets)
 */

// ============================================================================
// SINCRONIZACIÓN PULL (ODOO → SHEETS)
// ============================================================================

// Buffer global para acumular logs de sincronización
let syncLogsBuffer = [];

/**
 * Test de conexión con Odoo
 */
function testOdooConnection() {
  try {
    const client = new OdooClient();
    const result = client.testConnection();

    if (result.success) {
      SpreadsheetApp.getUi().alert('Conexión exitosa', result.message, SpreadsheetApp.getUi().ButtonSet.OK);

      // Actualizar status en Config
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
      sheet.getRange(7, 2).setValue('Conectado ✓');
    } else {
      SpreadsheetApp.getUi().alert('Error de conexión', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
    }
  } catch (e) {
    SpreadsheetApp.getUi().alert('Error', e.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Sincronización completa desde Odoo (versión con UI para menú)
 */
function syncFromOdoo() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Sincronizar desde Odoo',
    '¿Deseas sincronizar todos los datos desde Odoo? Esto puede tardar varios minutos.',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return;
  }

  const result = syncFromOdooHeadless();

  if (result.success) {
    ui.alert('✓ Sincronización completada', result.message, ui.ButtonSet.OK);
  } else {
    ui.alert('Error', result.message, ui.ButtonSet.OK);
  }
}

/**
 * Sincronización completa desde Odoo (versión headless para API/Frontend)
 */
function syncFromOdooHeadless() {
  try {
    // Limpiar buffer de logs
    syncLogsBuffer = [];

    const client = new OdooClient();
    const startTime = new Date();

    // Sincronizar en orden: taxes → categories → pos_categories → products
    const taxesCount = syncTaxes(client);
    const categoriesCount = syncCategories(client);
    const posCategoriesCount = syncPOSCategories(client);
    const productsCount = syncProducts(client);

    // Log de sincronización
    logSync('PULL', 'FULL_SYNC', null, 'SUCCESS', 'Sincronización completa exitosa');

    // Escribir todos los logs de una vez
    flushSyncLogs();

    // Actualizar timestamp en Config
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
    configSheet.getRange(6, 2).setValue(new Date());
    configSheet.getRange(7, 2).setValue('Sincronizado ✓');

    const elapsed = (new Date() - startTime) / 1000;

    return {
      success: true,
      message: `Sincronización completada en ${elapsed.toFixed(1)}s`,
      elapsed: elapsed,
      counts: {
        taxes: taxesCount,
        categories: categoriesCount,
        posCategories: posCategoriesCount,
        products: productsCount
      }
    };

  } catch (e) {
    logSync('PULL', 'FULL_SYNC', null, 'ERROR', e.message);
    flushSyncLogs();

    return {
      success: false,
      message: 'Error en sincronización: ' + e.message,
      error: e.message
    };
  }
}

/**
 * Sincroniza impuestos desde Odoo
 */
function syncTaxes(client) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAXES);

  // Traer taxes de tipo 'sale'
  const taxes = client.searchRead(
    'account.tax',
    [['type_tax_use', '=', 'sale']],
    ['name', 'amount', 'type_tax_use', 'active']
  );

  // Limpiar datos existentes (mantener headers)
  if (sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }

  if (taxes.length > 0) {
    const rows = taxes.map(tax => [
      tax.id,
      tax.name,
      tax.amount || 0,
      tax.type_tax_use,
      tax.active
    ]);

    sheet.getRange(2, 1, rows.length, 5).setValues(rows);
  }

  logSync('PULL', 'TAXES', taxes.length, 'SUCCESS', `${taxes.length} impuestos sincronizados`);
  return taxes.length;
}

/**
 * Sincroniza categorías de producto desde Odoo
 */
function syncCategories(client) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CATEGORIES);

  const categories = client.searchRead(
    'product.category',
    [],
    ['name', 'parent_id', 'complete_name', 'product_count']
  );

  // Limpiar datos existentes (mantener al menos 1 fila)
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.deleteRows(2, lastRow - 2);
  } else if (lastRow === 2) {
    sheet.getRange(2, 1, 1, sheet.getLastColumn()).clearContent();
  }

  if (categories.length > 0) {
    const rows = categories.map(cat => [
      cat.id,
      cat.name,
      cat.parent_id ? cat.parent_id[0] : '',
      cat.parent_id ? cat.parent_id[1] : '',
      cat.complete_name,
      cat.product_count || 0
    ]);

    sheet.getRange(2, 1, rows.length, 6).setValues(rows);
  }

  logSync('PULL', 'CATEGORIES', categories.length, 'SUCCESS', `${categories.length} categorías sincronizadas`);
  return categories.length;
}

/**
 * Sincroniza categorías de POS desde Odoo
 */
function syncPOSCategories(client) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.POS_CATEGORIES);

  const categories = client.searchRead(
    'pos.category',
    [],
    ['name', 'parent_id', 'sequence']
  );

  // Limpiar datos existentes (mantener al menos 1 fila)
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.deleteRows(2, lastRow - 2);
  } else if (lastRow === 2) {
    sheet.getRange(2, 1, 1, sheet.getLastColumn()).clearContent();
  }

  if (categories.length > 0) {
    const rows = categories.map(cat => [
      cat.id,
      cat.name,
      cat.parent_id ? cat.parent_id[0] : '',
      cat.parent_id ? cat.parent_id[1] : '',
      cat.sequence || 0
    ]);

    sheet.getRange(2, 1, rows.length, 5).setValues(rows);
  }

  logSync('PULL', 'POS_CATEGORIES', categories.length, 'SUCCESS', `${categories.length} categorías POS sincronizadas`);
  return categories.length;
}

/**
 * Sincroniza productos desde Odoo (con paginación)
 */
function syncProducts(client) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);

  const BATCH_SIZE = 200; // Traer de a 200 productos
  let offset = 0;
  let allProducts = [];

  while (true) {
    const products = client.searchRead(
      'product.template',
      [],
      [
        'name',
        'default_code',
        'barcode',
        'list_price',
        'standard_price',
        'categ_id',
        'pos_categ_ids',
        'taxes_id',
        'available_in_pos',
        'active',
        'type',
        'x_tags'
      ],
      BATCH_SIZE,
      offset
    );

    if (products.length === 0) break;

    // Debug: Log first product to verify x_tags field
    if (offset === 0 && products.length > 0) {
      Logger.log('🔍 DEBUG - Verificando campo x_tags:');
      Logger.log('Producto: ' + products[0].name);
      Logger.log('x_tags value: ' + products[0].x_tags);
      Logger.log('x_tags type: ' + typeof products[0].x_tags);
    }

    allProducts = allProducts.concat(products);
    offset += BATCH_SIZE;

    // Evitar timeout: si llevamos más de 5 minutos, cortar
    if (offset > 1000) break;
  }

  // Limpiar datos existentes (mantener al menos 1 fila)
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.deleteRows(2, lastRow - 2);
  } else if (lastRow === 2) {
    sheet.getRange(2, 1, 1, sheet.getLastColumn()).clearContent();
  }

  if (allProducts.length > 0) {
    const rows = allProducts.map((prod, index) => {
      const listPrice = prod.list_price || 0;
      const standardPrice = prod.standard_price || 0;
      const margin = listPrice - standardPrice;
      const marginPercent = standardPrice > 0 ? ((margin / standardPrice) * 100) : 0;

      // Debug: Log first product tags
      if (index === 0) {
        Logger.log('🔍 DEBUG - Guardando primer producto:');
        Logger.log('Columna tags (pos 15): ' + (prod.x_tags || ''));
      }

      return [
        prod.id,
        prod.name,
        prod.default_code || '',
        prod.barcode || '',
        listPrice,
        standardPrice,
        prod.categ_id ? prod.categ_id[0] : '',
        prod.categ_id ? prod.categ_id[1] : '',
        prod.pos_categ_ids && prod.pos_categ_ids.length > 0 ? prod.pos_categ_ids[0] : '',
        '', // pos_categ_name (se completa después)
        prod.taxes_id && prod.taxes_id.length > 0 ? prod.taxes_id[0] : '',
        '', // tax_name (se completa después)
        prod.available_in_pos || false,
        prod.active !== false,
        prod.type || 'consu',
        prod.x_tags || '', // tags desde Odoo
        margin,
        marginPercent,
        false, // modified
        'SYNCED' // sync_status
      ];
    });

    sheet.getRange(2, 1, rows.length, 20).setValues(rows);

    // Completar nombres de categoría POS y tax
    enrichProductData();
  }

  logSync('PULL', 'PRODUCTS', allProducts.length, 'SUCCESS', `${allProducts.length} productos sincronizados`);
  return allProducts.length;
}

/**
 * Enriquece datos de productos con nombres de categorías POS y taxes
 */
function enrichProductData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
  const posCatSheet = ss.getSheetByName(SHEET_NAMES.POS_CATEGORIES);
  const taxesSheet = ss.getSheetByName(SHEET_NAMES.TAXES);

  // Crear mapas de lookup
  const posCatMap = {};
  const taxMap = {};

  const posCatData = posCatSheet.getDataRange().getValues();
  for (let i = 1; i < posCatData.length; i++) {
    posCatMap[posCatData[i][0]] = posCatData[i][1]; // id -> name
  }

  const taxData = taxesSheet.getDataRange().getValues();
  for (let i = 1; i < taxData.length; i++) {
    taxMap[taxData[i][0]] = taxData[i][1]; // id -> name
  }

  // Actualizar productos
  const productsData = productsSheet.getDataRange().getValues();
  for (let i = 1; i < productsData.length; i++) {
    const posCatId = productsData[i][8];
    const taxId = productsData[i][10];

    if (posCatId && posCatMap[posCatId]) {
      productsData[i][9] = posCatMap[posCatId];
    }

    if (taxId && taxMap[taxId]) {
      productsData[i][11] = taxMap[taxId];
    }
  }

  productsSheet.getRange(1, 1, productsData.length, 20).setValues(productsData);
}

/**
 * Log de sincronización (acumula en buffer)
 */
function logSync(direction, type, recordsAffected, status, message) {
  syncLogsBuffer.push([
    new Date(),
    direction,
    type,
    recordsAffected,
    status,
    message
  ]);
}

/**
 * Escribe todos los logs acumulados de una vez
 */
function flushSyncLogs() {
  if (syncLogsBuffer.length === 0) return;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SYNC_LOG);
  const lastRow = sheet.getLastRow();

  // Escribir todos los logs en batch
  sheet.getRange(lastRow + 1, 1, syncLogsBuffer.length, 6).setValues(syncLogsBuffer);

  // Limpiar buffer
  syncLogsBuffer = [];
}
