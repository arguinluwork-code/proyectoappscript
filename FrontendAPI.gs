/**
 * Carnicería Control - Funciones auxiliares para el Frontend
 */

// ============================================================================
// FUNCIONES AUXILIARES PARA EL FRONTEND
// ============================================================================

/**
 * Obtiene todos los productos para el frontend
 */
function getProducts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  const data = sheet.getDataRange().getValues();

  const headers = data[0];
  const products = [];

  // Debug: log headers
  Logger.log('🔍 Headers de Products: ' + headers.join(', '));
  Logger.log('🔍 Index de "tags": ' + headers.indexOf('tags'));

  for (let i = 1; i < data.length; i++) {
    const product = {};
    for (let j = 0; j < headers.length; j++) {
      product[headers[j]] = data[i][j];
    }
    products.push(product);

    // Debug: log primer producto
    if (i === 1) {
      Logger.log('🔍 Primer producto tags: ' + product.tags);
      Logger.log('🔍 Primer producto completo: ' + JSON.stringify(product));
    }
  }

  return products;
}

/**
 * Obtiene categorías
 */
function getCategories() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CATEGORIES);
  const data = sheet.getDataRange().getValues();
  return arrayToObjects(data);
}

/**
 * Obtiene categorías POS
 */
function getPOSCategories() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.POS_CATEGORIES);
  const data = sheet.getDataRange().getValues();
  return arrayToObjects(data);
}

/**
 * Obtiene taxes
 */
function getTaxes() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAXES);
  const data = sheet.getDataRange().getValues();
  return arrayToObjects(data);
}

/**
 * Obtiene tags
 */
function getTags() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  const data = sheet.getDataRange().getValues();
  return arrayToObjects(data);
}

/**
 * Convierte array de arrays a array de objetos
 */
function arrayToObjects(data) {
  const headers = data[0];
  const objects = [];

  for (let i = 1; i < data.length; i++) {
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    objects.push(obj);
  }

  return objects;
}

/**
 * Actualiza un producto (desde el frontend)
 */
function updateProduct(odooId, updates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  // Encontrar el producto
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === odooId) {
      // Actualizar datos en memoria
      for (const [field, value] of Object.entries(updates)) {
        const colIndex = headers.indexOf(field);
        if (colIndex !== -1) {
          data[i][colIndex] = value;
        }
      }

      // Resolver categ_name si cambió categ_id
      if (updates.categ_id !== undefined) {
        const catSheet = ss.getSheetByName(SHEET_NAMES.CATEGORIES);
        const catData = catSheet.getDataRange().getValues();
        let catName = '';
        for (let c = 1; c < catData.length; c++) {
          if (catData[c][0] === updates.categ_id) {
            catName = catData[c][4] || catData[c][1]; // complete_name || name
            break;
          }
        }
        data[i][headers.indexOf('categ_name')] = catName;
      }

      // Resolver tax_name si cambió taxes_id
      if (updates.taxes_id !== undefined) {
        const taxSheet = ss.getSheetByName(SHEET_NAMES.TAXES);
        const taxData = taxSheet.getDataRange().getValues();
        let taxName = '';
        for (let t = 1; t < taxData.length; t++) {
          if (taxData[t][0] === updates.taxes_id) {
            taxName = taxData[t][1]; // name
            break;
          }
        }
        data[i][headers.indexOf('tax_name')] = taxName;
      }

      // Recalcular margen si cambiaron precios
      if (updates.list_price !== undefined || updates.standard_price !== undefined) {
        const listPrice = updates.list_price !== undefined ? updates.list_price : data[i][4];
        const standardPrice = updates.standard_price !== undefined ? updates.standard_price : data[i][5];
        const margin = listPrice - standardPrice;
        const marginPercent = standardPrice > 0 ? ((margin / standardPrice) * 100) : 0;

        data[i][16] = margin;
        data[i][17] = marginPercent;
      }

      // Marcar como modificado
      data[i][18] = true;
      data[i][19] = 'PENDING';

      // Escribir toda la fila de una vez
      sheet.getRange(i + 1, 1, 1, data[i].length).setValues([data[i]]);

      // Devolver los nombres resueltos para que el frontend los use
      return {
        success: true,
        resolved: {
          categ_name: data[i][headers.indexOf('categ_name')],
          tax_name: data[i][headers.indexOf('tax_name')]
        }
      };
    }
  }

  return { success: false, error: 'Producto no encontrado' };
}

/**
 * Actualización masiva de productos
 */
function updateProductsBatch(productIds, updates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  // Pre-resolver nombres si se están cambiando IDs (una sola vez para todo el batch)
  let resolvedCatName = null;
  if (updates.categ_id !== undefined) {
    const catSheet = ss.getSheetByName(SHEET_NAMES.CATEGORIES);
    const catData = catSheet.getDataRange().getValues();
    for (let c = 1; c < catData.length; c++) {
      if (catData[c][0] === updates.categ_id) {
        resolvedCatName = catData[c][4] || catData[c][1]; // complete_name || name
        break;
      }
    }
    if (resolvedCatName === null) resolvedCatName = '';
  }

  let resolvedTaxName = null;
  if (updates.taxes_id !== undefined) {
    const taxSheet = ss.getSheetByName(SHEET_NAMES.TAXES);
    const taxData = taxSheet.getDataRange().getValues();
    for (let t = 1; t < taxData.length; t++) {
      if (taxData[t][0] === updates.taxes_id) {
        resolvedTaxName = taxData[t][1]; // name
        break;
      }
    }
    if (resolvedTaxName === null) resolvedTaxName = '';
  }

  const rowsToUpdate = [];
  let updatedCount = 0;

  for (let i = 1; i < data.length; i++) {
    const productId = data[i][0];

    if (productIds.includes(productId)) {
      // Aplicar updates en memoria
      for (const [field, value] of Object.entries(updates)) {
        const colIndex = headers.indexOf(field);
        if (colIndex !== -1) {
          data[i][colIndex] = value;
        }
      }

      // Escribir nombres resueltos
      if (resolvedCatName !== null) {
        data[i][headers.indexOf('categ_name')] = resolvedCatName;
      }
      if (resolvedTaxName !== null) {
        data[i][headers.indexOf('tax_name')] = resolvedTaxName;
      }

      // Recalcular margen si cambiaron precios
      if (updates.list_price !== undefined || updates.standard_price !== undefined) {
        const listPrice = data[i][4];
        const standardPrice = data[i][5];
        const margin = listPrice - standardPrice;
        const marginPercent = standardPrice > 0 ? ((margin / standardPrice) * 100) : 0;

        data[i][16] = margin;
        data[i][17] = marginPercent;
      }

      // Marcar como modificado
      data[i][18] = true;
      data[i][19] = 'PENDING';

      rowsToUpdate.push({ index: i + 1, data: data[i] });
      updatedCount++;
    }
  }

  // Escribir todas las filas actualizadas en batch
  if (rowsToUpdate.length > 0) {
    rowsToUpdate.forEach(row => {
      sheet.getRange(row.index, 1, 1, row.data.length).setValues([row.data]);
    });
  }

  return { success: true, count: updatedCount };
}

/**
 * Crea un nuevo producto en Odoo
 */
function createProductInOdoo(productData) {
  try {
    const client = new OdooClient();

    const values = {
      name: productData.name,
      type: 'consu'
    };

    if (productData.list_price) values.list_price = productData.list_price;
    if (productData.standard_price) values.standard_price = productData.standard_price;
    if (productData.categ_id) values.categ_id = productData.categ_id;
    if (productData.taxes_id) values.taxes_id = [[6, 0, [productData.taxes_id]]];
    if (productData.available_in_pos !== undefined) values.available_in_pos = productData.available_in_pos;
    if (productData.active !== undefined) values.active = productData.active;

    const productId = client.create('product.template', values);

    // Re-sincronizar productos para traer el producto completo con datos enriquecidos
    syncProducts(client);
    flushSyncLogs();

    return {
      success: true,
      productId: productId,
      message: 'Producto "' + productData.name + '" creado exitosamente'
    };
  } catch (e) {
    return {
      success: false,
      error: e.message
    };
  }
}

/**
 * Obtiene estadísticas para el dashboard
 */
function getDashboardStats() {
  const products = getProducts();

  const stats = {
    totalProducts: products.length,
    activeProducts: products.filter(p => p.active).length,
    posProducts: products.filter(p => p.available_in_pos).length,
    withoutCategory: products.filter(p => !p.categ_id).length,
    withoutPrice: products.filter(p => !p.list_price || p.list_price === 0).length,
    withoutBarcode: products.filter(p => !p.barcode).length,
    negativeMargin: products.filter(p => p.margin < 0).length,
    pendingSync: products.filter(p => p.modified === true).length,
    avgMargin: 0,
    avgMarginPercent: 0
  };

  // Calcular promedio de márgenes
  const productsWithMargin = products.filter(p => p.list_price > 0 && p.standard_price > 0);
  if (productsWithMargin.length > 0) {
    stats.avgMargin = productsWithMargin.reduce((sum, p) => sum + p.margin, 0) / productsWithMargin.length;
    stats.avgMarginPercent = productsWithMargin.reduce((sum, p) => sum + p.margin_percent, 0) / productsWithMargin.length;
  }

  return stats;
}
