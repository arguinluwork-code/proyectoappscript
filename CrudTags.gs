/**
 * Carnicería Control - CRUD de Tags
 */

// ============================================================================
// CRUD DE TAGS
// ============================================================================

/**
 * Crea un nuevo tag en la hoja Tags
 */
function createTagInSheet(tagName, dimension, color) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  const lastRow = sheet.getLastRow();

  // Columnas: dimension, tag_name, color, product_count
  sheet.getRange(lastRow + 1, 1, 1, 4).setValues([[dimension, tagName, color, 0]]);

  return { success: true };
}

/**
 * Actualiza un tag existente
 */
function updateTagInSheet(oldName, dimension, newName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  const data = sheet.getDataRange().getValues();

  // Columnas: 0=dimension, 1=tag_name
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === oldName && data[i][0] === dimension) {
      sheet.getRange(i + 1, 2).setValue(newName);
      break;
    }
  }

  // Actualizar en productos
  const productsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  const productsData = productsSheet.getDataRange().getValues();

  for (let i = 1; i < productsData.length; i++) {
    const tags = productsData[i][15]; // columna tags
    if (tags && tags.includes(oldName)) {
      const newTags = tags.split(',').map(t => t.trim() === oldName ? newName : t.trim()).join(', ');
      productsSheet.getRange(i + 1, 16).setValue(newTags);
      productsSheet.getRange(i + 1, 19).setValue(true); // modified
      productsSheet.getRange(i + 1, 20).setValue('PENDING'); // sync_status
    }
  }

  return { success: true };
}

/**
 * Elimina un tag y lo quita de todos los productos
 */
function deleteTagFromSheet(tagName, dimension) {
  // Eliminar de hoja Tags
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  const data = sheet.getDataRange().getValues();

  // Columnas: 0=dimension, 1=tag_name
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === tagName && data[i][0] === dimension) {
      sheet.deleteRow(i + 1);
      break;
    }
  }

  // Quitar de productos
  const productsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.PRODUCTS);
  const productsData = productsSheet.getDataRange().getValues();

  for (let i = 1; i < productsData.length; i++) {
    const tags = productsData[i][15];
    if (tags && tags.includes(tagName)) {
      const newTags = tags.split(',').map(t => t.trim()).filter(t => t !== tagName).join(', ');
      productsSheet.getRange(i + 1, 16).setValue(newTags);
      productsSheet.getRange(i + 1, 19).setValue(true);
      productsSheet.getRange(i + 1, 20).setValue('PENDING');
    }
  }

  return { success: true };
}

/**
 * Renombra una dimensión
 */
function renameDimensionInSheet(oldName, newName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TAGS);
  const data = sheet.getDataRange().getValues();

  // Columna 0 = dimension
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === oldName) {
      sheet.getRange(i + 1, 1).setValue(newName);
    }
  }

  return { success: true };
}
