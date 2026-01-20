/**
 * 飲料訂購系統 - Google Apps Script
 *
 * 試算表結構：
 * - 工作表1「飲料店資料」: 飲料店 | 飲料名稱 | 可改甜度 | 可改冰塊 | M價格 | L價格
 * - 工作表2「訂購紀錄」: 日期 | 姓名 | 飲料店 | 飲料名稱 | 尺寸 | 甜度 | 冰塊 | 價格
 * - 工作表3「今日開放」: 日期 | 飲料店
 */

// ===== 初始化設定 =====

/**
 * 初次執行時建立試算表結構
 */
function initializeSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 建立「飲料店資料」工作表
  let drinkSheet = ss.getSheetByName('飲料店資料');
  if (!drinkSheet) {
    drinkSheet = ss.insertSheet('飲料店資料');
    drinkSheet.getRange('A1:F1').setValues([['飲料店', '飲料名稱', '可改甜度', '可改冰塊', 'M價格', 'L價格']]);
    drinkSheet.getRange('A1:F1').setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
    drinkSheet.setFrozenRows(1);
  }

  // 建立「訂購紀錄」工作表
  let orderSheet = ss.getSheetByName('訂購紀錄');
  if (!orderSheet) {
    orderSheet = ss.insertSheet('訂購紀錄');
    orderSheet.getRange('A1:H1').setValues([['日期', '姓名', '飲料店', '飲料名稱', '尺寸', '甜度', '冰塊', '價格']]);
    orderSheet.getRange('A1:H1').setFontWeight('bold').setBackground('#34a853').setFontColor('white');
    orderSheet.setFrozenRows(1);
  }

  // 建立「今日開放」工作表
  let todaySheet = ss.getSheetByName('今日開放');
  if (!todaySheet) {
    todaySheet = ss.insertSheet('今日開放');
    todaySheet.getRange('A1:B1').setValues([['日期', '飲料店']]);
    todaySheet.getRange('A1:B1').setFontWeight('bold').setBackground('#fbbc04').setFontColor('black');
    todaySheet.setFrozenRows(1);
  }

  // 刪除預設的 Sheet1
  const defaultSheet = ss.getSheetByName('Sheet1') || ss.getSheetByName('工作表1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  SpreadsheetApp.getUi().alert('初始化完成！請在各工作表中輸入資料。');
}

/**
 * 建立選單
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('飲料訂購系統')
    .addItem('初始化試算表', 'initializeSpreadsheet')
    .addItem('開啟使用者介面', 'openUserInterface')
    .addItem('開啟管理員介面', 'openAdminInterface')
    .addToUi();
}

/**
 * 開啟使用者介面
 */
function openUserInterface() {
  const html = HtmlService.createHtmlOutputFromFile('index')
    .setWidth(800)
    .setHeight(600)
    .setTitle('飲料訂購系統');
  SpreadsheetApp.getUi().showModalDialog(html, '飲料訂購系統');
}

/**
 * 開啟管理員介面
 */
function openAdminInterface() {
  const html = HtmlService.createHtmlOutputFromFile('admin')
    .setWidth(1000)
    .setHeight(700)
    .setTitle('管理員介面');
  SpreadsheetApp.getUi().showModalDialog(html, '管理員介面');
}

/**
 * Web App 進入點
 */
function doGet(e) {
  const page = e.parameter.page || 'index';
  if (page === 'admin') {
    return HtmlService.createHtmlOutputFromFile('admin')
      .setTitle('管理員介面')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('飲料訂購系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== 資料讀取函數 =====

/**
 * 取得所有飲料店名稱（不重複）
 */
function getAllShops() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('飲料店資料');
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  const shops = new Set();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      shops.add(data[i][0]);
    }
  }

  return Array.from(shops).sort();
}

/**
 * 取得今日開放的飲料店
 */
function getTodayOpenShops() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('今日開放');
  if (!sheet) return [];

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const data = sheet.getDataRange().getValues();
  const shops = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][1]) {
      const dateStr = Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (dateStr === today) {
        shops.push(data[i][1]);
      }
    }
  }

  return shops;
}

/**
 * 根據飲料店取得飲料列表
 */
function getDrinksByShop(shopName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('飲料店資料');
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  const drinks = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === shopName) {
      drinks.push({
        name: data[i][1],
        canAdjustSugar: data[i][2] === true || data[i][2] === 'TRUE' || data[i][2] === '是',
        canAdjustIce: data[i][3] === true || data[i][3] === 'TRUE' || data[i][3] === '是',
        priceM: data[i][4] || 0,
        priceL: data[i][5] || 0
      });
    }
  }

  return drinks;
}

/**
 * 取得所有訂購紀錄
 */
function getAllOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('訂購紀錄');
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  const orders = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      orders.push({
        date: Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
        name: data[i][1],
        shop: data[i][2],
        drink: data[i][3],
        size: data[i][4],
        sugar: data[i][5],
        ice: data[i][6],
        price: data[i][7]
      });
    }
  }

  return orders.reverse(); // 最新的在前面
}

/**
 * 取得今日訂購紀錄
 */
function getTodayOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('訂購紀錄');
  if (!sheet) return [];

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const data = sheet.getDataRange().getValues();
  const orders = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      const dateStr = Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (dateStr === today) {
        orders.push({
          date: Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), 'HH:mm'),
          name: data[i][1],
          shop: data[i][2],
          drink: data[i][3],
          size: data[i][4],
          sugar: data[i][5],
          ice: data[i][6],
          price: data[i][7]
        });
      }
    }
  }

  return orders;
}

// ===== 資料寫入函數 =====

/**
 * 提交訂單
 */
function submitOrder(orderData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('訂購紀錄');
  if (!sheet) {
    return { success: false, message: '找不到訂購紀錄工作表' };
  }

  try {
    const now = new Date();
    sheet.appendRow([
      now,
      orderData.name,
      orderData.shop,
      orderData.drink,
      orderData.size,
      orderData.sugar,
      orderData.ice,
      orderData.price
    ]);

    return { success: true, message: '訂購成功！' };
  } catch (error) {
    return { success: false, message: '訂購失敗：' + error.message };
  }
}

/**
 * 設定今日開放的飲料店
 */
function setTodayOpenShops(shops) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('今日開放');
  if (!sheet) {
    return { success: false, message: '找不到今日開放工作表' };
  }

  try {
    const today = new Date();
    const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    // 先刪除今日的舊資料
    const data = sheet.getDataRange().getValues();
    const rowsToDelete = [];

    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0]) {
        const dateStr = Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        if (dateStr === todayStr) {
          rowsToDelete.push(i + 1);
        }
      }
    }

    // 從後往前刪除，避免索引問題
    for (const row of rowsToDelete) {
      sheet.deleteRow(row);
    }

    // 新增今日開放的飲料店
    for (const shop of shops) {
      sheet.appendRow([today, shop]);
    }

    return { success: true, message: '設定成功！' };
  } catch (error) {
    return { success: false, message: '設定失敗：' + error.message };
  }
}

/**
 * 新增飲料
 */
function addDrink(drinkData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('飲料店資料');
  if (!sheet) {
    return { success: false, message: '找不到飲料店資料工作表' };
  }

  try {
    sheet.appendRow([
      drinkData.shop,
      drinkData.name,
      drinkData.canAdjustSugar ? '是' : '否',
      drinkData.canAdjustIce ? '是' : '否',
      drinkData.priceM,
      drinkData.priceL
    ]);

    return { success: true, message: '新增成功！' };
  } catch (error) {
    return { success: false, message: '新增失敗：' + error.message };
  }
}

/**
 * 刪除訂單
 */
function deleteOrder(index) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('訂購紀錄');
  if (!sheet) {
    return { success: false, message: '找不到訂購紀錄工作表' };
  }

  try {
    // index 是從前端傳來的反轉後的索引，需要轉換
    const totalRows = sheet.getLastRow();
    const actualRow = totalRows - index; // 因為前端是 reverse 過的

    if (actualRow > 1) {
      sheet.deleteRow(actualRow);
      return { success: true, message: '刪除成功！' };
    } else {
      return { success: false, message: '無效的索引' };
    }
  } catch (error) {
    return { success: false, message: '刪除失敗：' + error.message };
  }
}

/**
 * 取得今日訂購統計
 */
function getTodayStats() {
  const orders = getTodayOrders();
  const stats = {
    totalOrders: orders.length,
    totalAmount: 0,
    byShop: {},
    byDrink: {}
  };

  for (const order of orders) {
    stats.totalAmount += Number(order.price) || 0;

    // 按飲料店統計
    if (!stats.byShop[order.shop]) {
      stats.byShop[order.shop] = { count: 0, amount: 0 };
    }
    stats.byShop[order.shop].count++;
    stats.byShop[order.shop].amount += Number(order.price) || 0;

    // 按飲料統計
    const key = order.shop + ' - ' + order.drink;
    if (!stats.byDrink[key]) {
      stats.byDrink[key] = 0;
    }
    stats.byDrink[key]++;
  }

  return stats;
}
