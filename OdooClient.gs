/**
 * Carnicería Control - Cliente Odoo (JSON-RPC para Odoo 19)
 */

// ============================================================================
// CLIENTE ODOO (JSON-RPC para Odoo 19)
// ============================================================================

/**
 * Cliente para comunicación con Odoo 19 Enterprise usando JSON-RPC
 */
class OdooClient {
  constructor() {
    const config = this.getConfig();
    this.url = config.odoo_url;
    this.db = config.odoo_db;
    this.username = config.odoo_username;
    this.apiKey = config.odoo_api_key;
    this.uid = null;
  }

  /**
   * Lee configuración desde la hoja Config
   */
  getConfig() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
    const data = sheet.getRange(2, 1, 6, 2).getValues();

    const config = {};
    data.forEach(row => {
      config[row[0]] = row[1];
    });

    return config;
  }

  /**
   * Autentica con Odoo y obtiene el UID
   */
  authenticate() {
    try {
      const payload = {
        jsonrpc: '2.0',
        method: 'call',
        params: {
          service: 'common',
          method: 'authenticate',
          args: [this.db, this.username, this.apiKey, {}]
        },
        id: Math.floor(Math.random() * 1000000)
      };

      const response = this.makeRequest(payload);

      if (response.result) {
        this.uid = response.result;
        return this.uid;
      } else {
        throw new Error('Autenticación fallida: ' + JSON.stringify(response.error));
      }
    } catch (e) {
      throw new Error('Error de autenticación: ' + e.message);
    }
  }

  /**
   * Ejecuta una llamada a método de Odoo
   */
  execute(model, method, args = [], kwargs = {}) {
    if (!this.uid) {
      this.authenticate();
    }

    const payload = {
      jsonrpc: '2.0',
      method: 'call',
      params: {
        service: 'object',
        method: 'execute_kw',
        args: [
          this.db,
          this.uid,
          this.apiKey,
          model,
          method,
          args,
          kwargs
        ]
      },
      id: Math.floor(Math.random() * 1000000)
    };

    const response = this.makeRequest(payload);

    if (response.error) {
      throw new Error(`Odoo Error: ${JSON.stringify(response.error)}`);
    }

    return response.result;
  }

  /**
   * Realiza request HTTP a Odoo
   */
  makeRequest(payload) {
    const options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(this.url + ODOO_ENDPOINTS.JSONRPC, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode !== 200) {
      throw new Error(`HTTP ${responseCode}: ${responseText}`);
    }

    return JSON.parse(responseText);
  }

  /**
   * Busca y lee registros
   */
  searchRead(model, domain = [], fields = [], limit = null, offset = 0, order = '') {
    const kwargs = { fields, offset };
    if (limit) kwargs.limit = limit;
    if (order) kwargs.order = order;

    return this.execute(model, 'search_read', [domain], kwargs);
  }

  /**
   * Actualiza registros
   */
  write(model, ids, values) {
    return this.execute(model, 'write', [ids, values]);
  }

  /**
   * Crea registro
   */
  create(model, values) {
    return this.execute(model, 'create', [values]);
  }

  /**
   * Test de conexión
   */
  testConnection() {
    try {
      this.authenticate();

      // Test simple: contar productos
      const count = this.execute('product.template', 'search_count', [[]]);

      return {
        success: true,
        uid: this.uid,
        message: `✓ Conexión exitosa. UID: ${this.uid}. Productos encontrados: ${count}`
      };
    } catch (e) {
      return {
        success: false,
        message: `✗ Error de conexión: ${e.message}`
      };
    }
  }
}
