/**
 * Grocery POS - Google Apps Script Version
 * Database: Google Sheets with Caching for Performance
 */

const SPREADSHEET_NAME = 'GroceryPOS_Database';
const SHEETS = {
  SETTINGS: 'settings',
  VENDORS: 'vendors',
  CATEGORIES: 'categories',
  PRODUCTS: 'products',
  SALES: 'sales',
  SALE_ITEMS: 'sale_items'
};

const CACHE_TTL = 300; // 5 minutes cache

// ========== CACHE HELPERS ==========
function getCache_() {
  return CacheService.getScriptCache();
}

function getCachedData_(key) {
  try {
    const cache = getCache_();
    const data = cache.get(key);
    if (data) return JSON.parse(data);
  } catch (e) {}
  return null;
}

function setCachedData_(key, data) {
  try {
    const cache = getCache_();
    cache.put(key, JSON.stringify(data), CACHE_TTL);
  } catch (e) {}
}

function invalidateCache_(prefix) {
  try {
    const cache = getCache_();
    // Remove specific keys
    if (prefix === 'products') {
      cache.remove('products_all');
      cache.remove('products_low_stock');
      cache.remove('dashboard_analytics');
    } else if (prefix === 'sales') {
      cache.remove('sales_all');
      cache.remove('dashboard_analytics');
    } else if (prefix === 'vendors') {
      cache.remove('vendors_all');
      cache.remove('products_all');
    } else if (prefix === 'categories') {
      cache.remove('categories_all');
      cache.remove('products_all');
    } else if (prefix === 'settings') {
      cache.remove('settings_all');
    } else if (prefix === 'all') {
      cache.removeAll(['products_all', 'products_low_stock', 'sales_all', 
                       'vendors_all', 'categories_all', 'settings_all', 
                       'dashboard_analytics']);
    }
  } catch (e) {}
}

// ========== SERVE HTML ==========
function doGet(e) {
  try {
    return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Grocery POS')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (e) {
    return HtmlService.createHtmlOutput('<h1>Error: Index.html file not found!</h1><p>Please make sure you have a file named exactly "Index.html" (capital I)</p>');
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ========== DATABASE HELPERS ==========
function getSpreadsheet_() {
  let props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  let ss;
  
  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (e) {
      ss = null;
    }
  }
  
  if (!ss) {
    ss = SpreadsheetApp.create(SPREADSHEET_NAME);
    props.setProperty('SPREADSHEET_ID', ss.getId());
    SpreadsheetApp.flush();
    Utilities.sleep(1000);
    createSheets_(ss);
    seedData_(ss);
  }
  
  return ss;
}

function createSheets_(ss) {
  let settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEETS.SETTINGS);
    settingsSheet.appendRow(['key', 'value']);
  }
  
  let vendorsSheet = ss.getSheetByName(SHEETS.VENDORS);
  if (!vendorsSheet) {
    vendorsSheet = ss.insertSheet(SHEETS.VENDORS);
    vendorsSheet.appendRow(['id', 'name', 'contact', 'email', 'address', 'created_at']);
  }
  
  let categoriesSheet = ss.getSheetByName(SHEETS.CATEGORIES);
  if (!categoriesSheet) {
    categoriesSheet = ss.insertSheet(SHEETS.CATEGORIES);
    categoriesSheet.appendRow(['id', 'name']);
  }
  
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  if (!productsSheet) {
    productsSheet = ss.insertSheet(SHEETS.PRODUCTS);
    productsSheet.appendRow(['id', 'barcode', 'name', 'category_id', 'vendor_id', 'cost_price', 'selling_price', 'stock', 'unit', 'low_stock_threshold', 'created_at']);
  }
  
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  if (!salesSheet) {
    salesSheet = ss.insertSheet(SHEETS.SALES);
    salesSheet.appendRow(['id', 'invoice_no', 'total', 'discount', 'tax', 'grand_total', 'payment_method', 'amount_paid', 'change_amount', 'created_at']);
  }
  
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  if (!saleItemsSheet) {
    saleItemsSheet = ss.insertSheet(SHEETS.SALE_ITEMS);
    saleItemsSheet.appendRow(['id', 'sale_id', 'product_id', 'product_name', 'quantity', 'price', 'total']);
  }
  
  SpreadsheetApp.flush();
}

function seedData_(ss) {
  let settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  let defaults = {
    store_name: 'GROCERY POS',
    store_address: '123 Market Street, City',
    store_phone: '555-0100',
    currency_symbol: 'RS-',
    theme: 'dark',
    language: 'en',
    admin_password: '',
    receipt_footer: 'Thank you for your purchase!',
    app_footer: 'Powered by Grocery POS v2.0'
  };
  
  for (let key in defaults) {
    settingsSheet.appendRow([key, defaults[key]]);
  }
  
  let vendorsSheet = ss.getSheetByName(SHEETS.VENDORS);
  let vendors = [
    ['Fresh Farms Ltd', '555-0101', 'sales@freshfarms.com', '12 Market St'],
    ['Dairy Delight Co', '555-0102', 'info@dairydelight.com', '88 Dairy Ave'],
    ['Grain Masters', '555-0103', 'orders@grainmasters.com', '45 Wheat Rd'],
    ['Beverage World', '555-0104', 'contact@bevworld.com', '99 Drink Blvd']
  ];
  vendors.forEach((v, i) => {
    vendorsSheet.appendRow([i + 1, ...v, new Date().toISOString()]);
  });
  
  let categoriesSheet = ss.getSheetByName(SHEETS.CATEGORIES);
  let categories = ['Fruits', 'Vegetables', 'Dairy', 'Bakery', 'Beverages', 'Snacks', 'Grains'];
  categories.forEach((c, i) => {
    categoriesSheet.appendRow([i + 1, c]);
  });
  
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let products = [
    ['8901234567890', 'Fresh Apples 1kg', 1, 1, 2.5, 4.0, 50, 'kg', 10],
    ['8901234567891', 'Bananas 1 dozen', 1, 1, 1.8, 3.0, 40, 'dz', 10],
    ['8901234567892', 'Tomatoes 1kg', 2, 1, 1.5, 2.5, 60, 'kg', 10],
    ['8901234567893', 'Onions 1kg', 2, 1, 1.0, 1.8, 80, 'kg', 10],
    ['8901234567894', 'Whole Milk 1L', 3, 2, 1.2, 2.0, 100, 'L', 10],
    ['8901234567895', 'Cheddar Cheese 250g', 3, 2, 3.5, 5.5, 30, 'pcs', 10],
    ['8901234567896', 'White Bread', 4, 3, 1.0, 1.8, 25, 'pcs', 10],
    ['8901234567897', 'Croissants 4pk', 4, 3, 2.5, 4.0, 20, 'pk', 10],
    ['8901234567898', 'Cola 1.5L', 5, 4, 1.2, 2.0, 70, 'btl', 10],
    ['8901234567899', 'Orange Juice 1L', 5, 4, 2.0, 3.5, 45, 'L', 10],
    ['8901234567900', 'Potato Chips 150g', 6, 4, 1.5, 2.5, 55, 'pcs', 10],
    ['8901234567901', 'Basmati Rice 5kg', 7, 3, 8.0, 12.0, 35, 'kg', 10],
    ['8901234567902', 'Whole Wheat Flour 2kg', 7, 3, 2.5, 4.0, 40, 'kg', 10],
    ['8901234567903', 'Yogurt 500g', 3, 2, 1.8, 3.0, 8, 'pcs', 10],
    ['8901234567904', 'Eggs 12pk', 3, 2, 2.5, 4.5, 6, 'pk', 10]
  ];
  products.forEach((p, i) => {
    productsSheet.appendRow([i + 1, ...p, new Date().toISOString()]);
  });
  
  SpreadsheetApp.flush();
}

function sheetToObjects_(sheet) {
  let data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  let headers = data[0];
  let rows = [];
  
  for (let i = 1; i < data.length; i++) {
    let obj = {};
    headers.forEach((h, idx) => {
      obj[h] = data[i][idx];
    });
    rows.push(obj);
  }
  
  return rows;
}

function getNextId_(sheet) {
  let data = sheet.getDataRange().getValues();
  if (data.length < 2) return 1;
  
  let maxId = 0;
  for (let i = 1; i < data.length; i++) {
    let id = parseInt(data[i][0]);
    if (id > maxId) maxId = id;
  }
  
  return maxId + 1;
}

// ========== SETTINGS API ==========
function getSettings() {
  // Check cache first
  let cached = getCachedData_('settings_all');
  if (cached) return cached;
  
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.SETTINGS);
  let rows = sheetToObjects_(sheet);
  
  let obj = {};
  rows.forEach(r => {
    if (r.key === 'admin_password') {
      obj.has_password = r.value && r.value.toString().length > 0;
    } else {
      obj[r.key] = r.value;
    }
  });
  
  // Cache it
  setCachedData_('settings_all', obj);
  return obj;
}

function saveSettings(settings) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.SETTINGS);
  let data = sheet.getDataRange().getValues();
  
  for (let key in settings) {
    let value = settings[key];
    let found = false;
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === key) {
        sheet.getRange(i + 1, 2).setValue(value);
        found = true;
        break;
      }
    }
    
    if (!found) {
      sheet.appendRow([key, value]);
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('settings');
  return { ok: true };
}

// ========== VENDORS API ==========
function getVendors() {
  let cached = getCachedData_('vendors_all');
  if (cached) return cached;
  
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.VENDORS);
  let vendors = sheetToObjects_(sheet).sort((a, b) => a.name > b.name ? 1 : -1);
  
  setCachedData_('vendors_all', vendors);
  return vendors;
}

function addVendor(vendor) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.VENDORS);
  let id = getNextId_(sheet);
  
  sheet.appendRow([
    id,
    vendor.name,
    vendor.contact || '',
    vendor.email || '',
    vendor.address || '',
    new Date().toISOString()
  ]);
  
  SpreadsheetApp.flush();
  invalidateCache_('vendors');
  return { id: id };
}

function updateVendor(id, vendor) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.VENDORS);
  let data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      sheet.getRange(i + 1, 2, 1, 4).setValues([[
        vendor.name,
        vendor.contact || '',
        vendor.email || '',
        vendor.address || ''
      ]]);
      break;
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('vendors');
  return { ok: true };
}

function deleteVendor(id) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.VENDORS);
  let data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('vendors');
  return { ok: true };
}

// ========== CATEGORIES API ==========
function getCategories() {
  let cached = getCachedData_('categories_all');
  if (cached) return cached;
  
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.CATEGORIES);
  let categories = sheetToObjects_(sheet).sort((a, b) => a.name > b.name ? 1 : -1);
  
  setCachedData_('categories_all', categories);
  return categories;
}

function addCategory(name) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.CATEGORIES);
  let data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === name) {
      return { id: data[i][0] };
    }
  }
  
  let id = getNextId_(sheet);
  sheet.appendRow([id, name]);
  SpreadsheetApp.flush();
  invalidateCache_('categories');
  return { id: id };
}

// ========== PRODUCTS API ==========
function getProducts() {
  let cached = getCachedData_('products_all');
  if (cached) return cached;
  
  let ss = getSpreadsheet_();
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let categoriesSheet = ss.getSheetByName(SHEETS.CATEGORIES);
  let vendorsSheet = ss.getSheetByName(SHEETS.VENDORS);
  
  let products = sheetToObjects_(productsSheet);
  let categories = sheetToObjects_(categoriesSheet);
  let vendors = sheetToObjects_(vendorsSheet);
  
  let catMap = {};
  categories.forEach(c => catMap[c.id] = c.name);
  
  let venMap = {};
  vendors.forEach(v => venMap[v.id] = v.name);
  
  products.forEach(p => {
    p.category_name = catMap[p.category_id] || '-';
    p.vendor_name = venMap[p.vendor_id] || '-';
  });
  
  let result = products.sort((a, b) => a.name > b.name ? 1 : -1);
  setCachedData_('products_all', result);
  return result;
}

function getLowStockProducts() {
  let cached = getCachedData_('products_low_stock');
  if (cached) return cached;
  
  let products = getProducts();
  let ss = getSpreadsheet_();
  let vendorsSheet = ss.getSheetByName(SHEETS.VENDORS);
  let vendors = sheetToObjects_(vendorsSheet);
  let venMap = {};
  vendors.forEach(v => venMap[v.id] = { name: v.name, contact: v.contact });
  
  let result = products
    .filter(p => p.stock <= p.low_stock_threshold)
    .map(p => ({
      ...p,
      vendor_contact: venMap[p.vendor_id]?.contact || '-'
    }))
    .sort((a, b) => a.stock - b.stock);
  
  setCachedData_('products_low_stock', result);
  return result;
}

function getProductByBarcode(barcode) {
  let products = getProducts();
  return products.find(p => p.barcode === barcode) || null;
}

function addProduct(product) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let id = getNextId_(sheet);
  
  sheet.appendRow([
    id,
    product.barcode || '',
    product.name,
    product.category_id || '',
    product.vendor_id || '',
    Number(product.cost_price) || 0,
    Number(product.selling_price),
    Number(product.stock) || 0,
    product.unit || 'pcs',
    Number(product.low_stock_threshold) || 10,
    new Date().toISOString()
  ]);
  
  SpreadsheetApp.flush();
  invalidateCache_('products');
  return { id: id };
}

function updateProduct(id, product) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      sheet.getRange(i + 1, 2, 1, 9).setValues([[
        product.barcode || '',
        product.name,
        product.category_id || '',
        product.vendor_id || '',
        Number(product.cost_price) || 0,
        Number(product.selling_price),
        Number(product.stock) || 0,
        product.unit || 'pcs',
        Number(product.low_stock_threshold) || 10
      ]]);
      break;
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('products');
  return { ok: true };
}

function deleteProduct(id) {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('products');
  return { ok: true };
}

// ========== SALES API ==========
function generateInvoice_() {
  let d = new Date();
  let stamp = d.getFullYear().toString().slice(-2) + 
              String(d.getMonth() + 1).padStart(2, '0') + 
              String(d.getDate()).padStart(2, '0');
  return `INV-${stamp}-${Math.floor(Math.random() * 9000 + 1000)}`;
}

function createSale(saleData) {
  let ss = getSpreadsheet_();
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  
  let items = saleData.items;
  if (!items || !items.length) throw new Error('No items');
  
  let products = sheetToObjects_(productsSheet);
  for (let it of items) {
    let p = products.find(pr => pr.id == it.product_id);
    if (!p || p.stock < it.quantity) {
      throw new Error(`Insufficient stock for product ${it.product_id}`);
    }
  }
  
  let subtotal = 0;
  items.forEach(it => subtotal += it.price * it.quantity);
  let tax = +(subtotal * (saleData.taxRate || 0) / 100).toFixed(2);
  let grand_total = +(subtotal - (saleData.discount || 0) + tax).toFixed(2);
  let change = +((saleData.amount_paid || 0) - grand_total).toFixed(2);
  let invoice_no = generateInvoice_();
  
  let saleId = getNextId_(salesSheet);
  salesSheet.appendRow([
    saleId,
    invoice_no,
    subtotal,
    saleData.discount || 0,
    tax,
    grand_total,
    saleData.payment_method || 'cash',
    saleData.amount_paid || 0,
    change,
    new Date().toISOString()
  ]);
  
  items.forEach(it => {
    let p = products.find(pr => pr.id == it.product_id);
    let itemId = getNextId_(saleItemsSheet);
    saleItemsSheet.appendRow([
      itemId,
      saleId,
      it.product_id,
      p.name,
      it.quantity,
      it.price,
      +(it.price * it.quantity).toFixed(2)
    ]);
    
    let productsData = productsSheet.getDataRange().getValues();
    for (let i = 1; i < productsData.length; i++) {
      if (productsData[i][0] == it.product_id) {
        let newStock = Number(productsData[i][7]) - it.quantity;
        productsSheet.getRange(i + 1, 8).setValue(newStock);
        break;
      }
    }
  });
  
  SpreadsheetApp.flush();
  invalidateCache_('products');
  invalidateCache_('sales');
  
  return {
    id: saleId,
    invoice_no: invoice_no,
    subtotal: subtotal,
    discount: saleData.discount || 0,
    tax: tax,
    grand_total: grand_total,
    payment_method: saleData.payment_method || 'cash',
    amount_paid: saleData.amount_paid || 0,
    change: change,
    items: items
  };
}

function getSales(filters) {
  let cached = getCachedData_('sales_all');
  if (cached && !filters) return cached;
  
  let ss = getSpreadsheet_();
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  
  let sales = sheetToObjects_(salesSheet);
  let saleItems = sheetToObjects_(saleItemsSheet);
  
  sales.forEach(s => {
    s.item_count = saleItems.filter(si => si.sale_id == s.id).length;
  });
  
  if (filters && filters.period) {
    let now = new Date();
    sales = sales.filter(s => {
      let saleDate = new Date(s.created_at);
      
      if (filters.period === 'hour') {
        return (now - saleDate) < 3600000;
      } else if (filters.period === 'day') {
        return saleDate.toDateString() === now.toDateString();
      } else if (filters.period === 'week') {
        return (now - saleDate) < 7 * 24 * 3600000;
      } else if (filters.period === 'month') {
        return saleDate.getMonth() === now.getMonth() && saleDate.getFullYear() === now.getFullYear();
      } else if (filters.period === 'year') {
        return saleDate.getFullYear() === now.getFullYear();
      }
      return true;
    });
  } else if (filters && filters.from && filters.to) {
    let from = new Date(filters.from);
    let to = new Date(filters.to);
    sales = sales.filter(s => {
      let saleDate = new Date(s.created_at);
      return saleDate >= from && saleDate <= to;
    });
  }
  
  let result = sales.sort((a, b) => new Date(b.created_at) - new Date(a.created_at)).slice(0, 500);
  
  if (!filters) {
    setCachedData_('sales_all', result);
  }
  
  return result;
}

function getSaleById(id) {
  let ss = getSpreadsheet_();
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  
  let sales = sheetToObjects_(salesSheet);
  let sale = sales.find(s => s.id == id);
  
  if (!sale) throw new Error('Sale not found');
  
  let saleItems = sheetToObjects_(saleItemsSheet);
  sale.items = saleItems.filter(si => si.sale_id == id);
  
  return sale;
}

function deleteSale(id) {
  let ss = getSpreadsheet_();
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  
  let saleItems = sheetToObjects_(saleItemsSheet).filter(si => si.sale_id == id);
  let productsData = productsSheet.getDataRange().getValues();
  
  saleItems.forEach(si => {
    for (let i = 1; i < productsData.length; i++) {
      if (productsData[i][0] == si.product_id) {
        let newStock = Number(productsData[i][7]) + si.quantity;
        productsSheet.getRange(i + 1, 8).setValue(newStock);
        break;
      }
    }
  });
  
  let saleItemsData = saleItemsSheet.getDataRange().getValues();
  for (let i = saleItemsData.length - 1; i >= 1; i--) {
    if (saleItemsData[i][1] == id) {
      saleItemsSheet.deleteRow(i + 1);
    }
  }
  
  let salesData = salesSheet.getDataRange().getValues();
  for (let i = 1; i < salesData.length; i++) {
    if (salesData[i][0] == id) {
      salesSheet.deleteRow(i + 1);
      break;
    }
  }
  
  SpreadsheetApp.flush();
  invalidateCache_('products');
  invalidateCache_('sales');
  return { ok: true };
}

// ========== ANALYTICS API ==========
function getDashboardAnalytics() {
  let cached = getCachedData_('dashboard_analytics');
  if (cached) return cached;
  
  let ss = getSpreadsheet_();
  let salesSheet = ss.getSheetByName(SHEETS.SALES);
  let saleItemsSheet = ss.getSheetByName(SHEETS.SALE_ITEMS);
  let productsSheet = ss.getSheetByName(SHEETS.PRODUCTS);
  let categoriesSheet = ss.getSheetByName(SHEETS.CATEGORIES);
  let vendorsSheet = ss.getSheetByName(SHEETS.VENDORS);
  
  let sales = sheetToObjects_(salesSheet);
  let saleItems = sheetToObjects_(saleItemsSheet);
  let products = sheetToObjects_(productsSheet);
  let categories = sheetToObjects_(categoriesSheet);
  let vendors = sheetToObjects_(vendorsSheet);
  
  let today = new Date().toISOString().slice(0, 10);
  let todaySales = sales.filter(s => s.created_at.toString().slice(0, 10) === today);
  let todayTotal = todaySales.reduce((sum, s) => sum + Number(s.grand_total), 0);
  
  let lowStock = products.filter(p => p.stock <= p.low_stock_threshold).length;
  
  let last7 = [];
  for (let i = 6; i >= 0; i--) {
    let d = new Date();
    d.setDate(d.getDate() - i);
    let dateStr = d.toISOString().slice(0, 10);
    let daySales = sales.filter(s => s.created_at.toString().slice(0, 10) === dateStr);
    last7.push({
      day: dateStr,
      total: daySales.reduce((sum, s) => sum + Number(s.grand_total), 0),
      count: daySales.length
    });
  }
  
  let productRevenue = {};
  saleItems.forEach(si => {
    if (!productRevenue[si.product_id]) {
      productRevenue[si.product_id] = { name: si.product_name, qty: 0, revenue: 0 };
    }
    productRevenue[si.product_id].qty += si.quantity;
    productRevenue[si.product_id].revenue += si.total;
  });
  
  let topProducts = Object.values(productRevenue)
    .sort((a, b) => b.revenue - a.revenue)
    .slice(0, 5);
  
  let catMap = {};
  categories.forEach(c => catMap[c.id] = c.name);
  
  let categoryRevenue = {};
  saleItems.forEach(si => {
    let product = products.find(p => p.id == si.product_id);
    if (product && product.category_id) {
      let catName = catMap[product.category_id] || 'Unknown';
      if (!categoryRevenue[catName]) categoryRevenue[catName] = 0;
      categoryRevenue[catName] += si.total;
    }
  });
  
  let categoriesData = Object.entries(categoryRevenue)
    .map(([name, revenue]) => ({ name, revenue }))
    .sort((a, b) => b.revenue - a.revenue);
  
  let result = {
    todaySales: todayTotal,
    todayCount: todaySales.length,
    totalProducts: products.length,
    lowStock: lowStock,
    totalVendors: vendors.length,
    last7: last7,
    topProducts: topProducts,
    categories: categoriesData
  };
  
  setCachedData_('dashboard_analytics', result);
  return result;
}

// ========== ADMIN API ==========
function verifyAdminPassword(password) {
  let settings = getSettings();
  let stored = settings.admin_password || '';
  
  if (!stored || stored === '') {
    return { ok: true, no_password: true };
  }
  
  if (stored === password) {
    return { ok: true };
  }
  
  throw new Error('Invalid password');
}

function downloadDatabase() {
  let ss = getSpreadsheet_();
  let url = ss.getUrl();
  return { url: url, name: ss.getName() };
}

// ========== ERROR LOGGING ==========
function getErrorLog() {
  let ss = getSpreadsheet_();
  let sheet = ss.getSheetByName('error_log');
  if (!sheet) {
    sheet = ss.insertSheet('error_log');
    sheet.appendRow(['timestamp', 'type', 'message', 'stack']);
    return [];
  }
  let rows = sheetToObjects_(sheet);
  return rows.reverse().slice(0, 50);
}

function logError(type, message, stack) {
  try {
    let ss = getSpreadsheet_();
    let sheet = ss.getSheetByName('error_log');
    if (!sheet) {
      sheet = ss.insertSheet('error_log');
      sheet.appendRow(['timestamp', 'type', 'message', 'stack']);
    }
    sheet.appendRow([new Date().toISOString(), type, message, stack || '']);
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function clearErrorLog() {
  try {
    let ss = getSpreadsheet_();
    let sheet = ss.getSheetByName('error_log');
    if (sheet) {
      ss.deleteSheet(sheet);
    }
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// ========== CLEAN CACHE (NEW) ==========
function cleanCache() {
  try {
    invalidateCache_('all');
    return { 
      ok: true, 
      message: 'Cache cleared successfully',
      timestamp: new Date().toISOString()
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function getCacheStatus() {
  try {
    const cache = getCache_();
    const keys = ['products_all', 'products_low_stock', 'sales_all', 
                  'vendors_all', 'categories_all', 'settings_all', 
                  'dashboard_analytics'];
    
    let cachedCount = 0;
    keys.forEach(key => {
      if (cache.get(key)) cachedCount++;
    });
    
    return {
      ok: true,
      cachedItems: cachedCount,
      totalKeys: keys.length,
      ttl: CACHE_TTL
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}
