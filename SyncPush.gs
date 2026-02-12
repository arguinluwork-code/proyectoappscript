/**
 * Carnicería Control - Sincronización PUSH (Sheets → Odoo) y Tracking de Cambios
 */

// ============================================================================
// TRACKING DE CAMBIOS
// ============================================================================

/**
 * Detecta cambios en la hoja de productos comparando con snapshot original
 */
function detectChanges() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
  const pendingSheet = ss.getSheetByName(SHEET_NAMES.PENDING_CHANGES);

  // Limpiar pending changes
  if (pendingSheet.getLastRow() > 1) {
    pendingSheet.deleteRows(2, pendingSheet.getLastRow() - 1);
  }

  const data = productsSheet.getDataRange().getValues();
  const headers = data[0];
  const changes = [];

  // Índices de columnas editables
  const editableFields = {
    4: 'list_price',
    5: 'standard_price',
    6: 'categ_id',
    8: 'pos_categ_id',
    10: 'taxes_id',
    12: 'available_in_pos',
    13: 'active',
    15: 'tags'
  };

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const isModified = row[18]; // columna 'modified'

    if (isModified) {
      // Registrar cambio
      const productId = row[0];
      const productName = row[1];

      changes.push([
        productId,
        productName,
        'MULTIPLE_FIELDS',
        '',
        '',
        new Date()
      ]);
    }
  }

  if (changes.length > 0) {
    pendingSheet.getRange(2, 1, changes.length, 6).setValues(changes);
  }

  return changes.length;
}

/**
 * Marca un producto como modificado
 */
function markProductAsModified(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  sheet.getRange(rowIndex, 19).setValue(true); // Columna 'modified'
  sheet.getRange(rowIndex, 20).setValue('PENDING'); // sync_status
}

/**
 * Obtiene productos con cambios pendientes
 */
function getPendingProducts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  const data = sheet.getDataRange().getValues();

  const pending = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][18] === true) { // modified = true
      pending.push({
        rowIndex: i + 1,
        odooId: data[i][0],
        name: data[i][1],
        listPrice: data[i][4],
        standardPrice: data[i][5],
        categId: data[i][6],
        posCategoryId: data[i][8],
        taxesId: data[i][10],
        availableInPos: data[i][12],
        active: data[i][13],
        tags: data[i][15]
      });
    }
  }

  return pending;
}

// ============================================================================
// SINCRONIZACIÓN PUSH (SHEETS → ODOO)
// ============================================================================

/**
 * Sincroniza cambios pendientes a Odoo (versión con UI para menú)
 */
function syncToOdoo() {
  const ui = SpreadsheetApp.getUi();

  // Obtener productos con cambios
  const pending = getPendingProducts();

  if (pending.length === 0) {
    ui.alert('Sin cambios', 'No hay cambios pendientes para sincronizar', ui.ButtonSet.OK);
    return;
  }

  // Mostrar preview
  const preview = generateSyncPreview(pending);
  const response = ui.alert(
    `Sincronizar ${pending.length} producto(s)`,
    preview + '\n\n¿Confirmar sincronización?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return;
  }

  const result = syncToOdooHeadless();

  if (result.success) {
    ui.alert('✓ Sincronización completada', result.message, ui.ButtonSet.OK);
  } else {
    ui.alert('Error', result.message, ui.ButtonSet.OK);
  }
}

/**
 * Sincroniza cambios pendientes a Odoo (versión headless para API/Frontend)
 */
function syncToOdooHeadless() {
  try {
    // Limpiar buffer de logs
    syncLogsBuffer = [];

    // Obtener productos con cambios
    const pending = getPendingProducts();

    if (pending.length === 0) {
      return {
        success: true,
        message: 'No hay cambios pendientes para sincronizar',
        count: 0
      };
    }

    const client = new OdooClient();
    const productsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
    let successCount = 0;
    let errorCount = 0;

    // Acumular updates para batch write
    const batchUpdates = [];

    for (const product of pending) {
      try {
        // Preparar valores para Odoo
        const values = {};

        if (product.listPrice !== undefined) values.list_price = product.listPrice;
        if (product.standardPrice !== undefined) values.standard_price = product.standardPrice;
        if (product.categId) values.categ_id = product.categId;
        if (product.posCategoryId) values.pos_categ_ids = [[6, 0, [product.posCategoryId]]];
        if (product.taxesId) values.taxes_id = [[6, 0, [product.taxesId]]];
        if (product.availableInPos !== undefined) values.available_in_pos = product.availableInPos;
        if (product.active !== undefined) values.active = product.active;
        if (product.tags !== undefined) values.x_tags = product.tags; // Sincronizar tags

        // Actualizar en Odoo
        client.write('product.template', [product.odooId], values);

        // Acumular cambio de estado para batch update
        batchUpdates.push({
          row: product.rowIndex,
          modified: false,
          status: 'SYNCED'
        });

        successCount++;
      } catch (e) {
        Logger.log(`Error actualizando producto ${product.odooId}: ${e.message}`);
        errorCount++;
      }
    }

    // Aplicar todos los cambios de estado en batch
    if (batchUpdates.length > 0) {
      batchUpdates.forEach(update => {
        productsSheet.getRange(update.row, 19).setValue(update.modified);
        productsSheet.getRange(update.row, 20).setValue(update.status);
      });
    }

    // Log
    logSync('PUSH', 'PRODUCTS', successCount, 'SUCCESS', `${successCount} actualizados, ${errorCount} errores`);

    // Escribir logs
    flushSyncLogs();

    // Actualizar config
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
    configSheet.getRange(6, 2).setValue(new Date());

    return {
      success: true,
      message: `${successCount} productos actualizados${errorCount > 0 ? `, ${errorCount} errores` : ''}`,
      successCount: successCount,
      errorCount: errorCount
    };

  } catch (e) {
    logSync('PUSH', 'PRODUCTS', 0, 'ERROR', e.message);
    flushSyncLogs();

    return {
      success: false,
      message: 'Error en sincronización: ' + e.message,
      error: e.message
    };
  }
}

/**
 * Genera preview de cambios para confirmar
 */
function generateSyncPreview(pending) {
  let preview = 'Cambios a sincronizar:\n\n';

  for (let i = 0; i < Math.min(pending.length, 10); i++) {
    const p = pending[i];
    preview += `• ${p.name} (ID: ${p.odooId})\n`;
  }

  if (pending.length > 10) {
    preview += `\n... y ${pending.length - 10} productos más`;
  }

  return preview;
}
