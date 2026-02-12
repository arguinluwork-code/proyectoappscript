/**
 * Carnicería Control - CRUD de Categorías
 */

// ============================================================================
// CRUD DE CATEGORÍAS
// ============================================================================

/**
 * Crea una nueva categoría en Odoo
 */
function createCategoryInOdoo(name, parentId) {
  try {
    const client = new OdooClient();

    const values = {
      name: name
    };

    if (parentId) {
      values.parent_id = parentId;
    }

    const categoryId = client.create('product.category', values);

    // Re-sincronizar categorías
    syncCategories(client);
    flushSyncLogs();

    return {
      success: true,
      categoryId: categoryId,
      message: 'Categoría creada exitosamente'
    };
  } catch (e) {
    return {
      success: false,
      error: e.message
    };
  }
}

/**
 * Actualiza una categoría en Odoo
 */
function updateCategoryInOdoo(categoryId, name, parentId) {
  try {
    const client = new OdooClient();

    const values = {
      name: name
    };

    if (parentId !== undefined) {
      values.parent_id = parentId || false;
    }

    client.write('product.category', [categoryId], values);

    // Re-sincronizar categorías
    syncCategories(client);
    flushSyncLogs();

    return {
      success: true,
      message: 'Categoría actualizada exitosamente'
    };
  } catch (e) {
    return {
      success: false,
      error: e.message
    };
  }
}

/**
 * Elimina una categoría en Odoo (solo si no tiene productos)
 */
function deleteCategoryInOdoo(categoryId) {
  try {
    const client = new OdooClient();

    // Verificar que no tenga productos
    const category = client.searchRead('product.category', [['id', '=', categoryId]], ['product_count'])[0];

    if (category && category.product_count > 0) {
      return {
        success: false,
        error: `La categoría tiene ${category.product_count} producto(s). No se puede eliminar.`
      };
    }

    // Verificar que no tenga hijos
    const children = client.searchRead('product.category', [['parent_id', '=', categoryId]], ['id']);

    if (children && children.length > 0) {
      return {
        success: false,
        error: `La categoría tiene ${children.length} subcategoría(s). Elimínelas primero.`
      };
    }

    // Eliminar
    client.execute('product.category', 'unlink', [[categoryId]]);

    // Re-sincronizar categorías
    syncCategories(client);
    flushSyncLogs();

    return {
      success: true,
      message: 'Categoría eliminada exitosamente'
    };
  } catch (e) {
    return {
      success: false,
      error: e.message
    };
  }
}
