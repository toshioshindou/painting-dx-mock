/**
 * 新規受注サイドバー（HTMLService）
 * index.html の入力パネル相当を Sheets 右サイドに表示
 */

/**
 * サイドバーを開く（メニュー「新規受注」）
 */
function showNewOrderSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('OrderForm')
    .setTitle('新規受注')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * フォーム初期データ（製品・色・デフォルト日時・製品×塗装→ライン）
 * @returns {{products:string[], colors:string[], defaultQty:number, defaultStart:string, lineByKey:Object}}
 */
function getOrderFormBootstrap() {
  var products = listMasterProducts();
  var lineByKey = {};

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MASTER);
  if (sheet && sheet.getLastRow() >= 2) {
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    for (var i = 0; i < rows.length; i++) {
      var product = rows[i][0];
      var paint = rows[i][1];
      var line = rows[i][2];
      if (product && paint) {
        lineByKey[product + '||' + paint] = line || '';
      }
    }
  }

  var now = new Date();
  now.setMinutes(0, 0, 0);
  if (now.getHours() < WORK_START_H) {
    now.setHours(WORK_START_H, 0, 0, 0);
  }

  return {
    products: products,
    colors: PAINT_COLORS.slice(),
    defaultQty: 50,
    defaultStart: formatDatetimeLocal_(now),
    lineByKey: lineByKey,
  };
}

/**
 * 製品に対応する塗装タイプ一覧（サイドバー用）
 * @param {string} product
 * @returns {string[]}
 */
function getPaintTypesForProduct(product) {
  return listPaintTypesByProduct(product);
}

/**
 * datetime-local 用文字列 yyyy-MM-ddTHH:mm
 * @param {Date} d
 * @returns {string}
 */
function formatDatetimeLocal_(d) {
  var pad = function (n) { return String(n).padStart(2, '0'); };
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) +
    'T' + pad(d.getHours()) + ':' + pad(d.getMinutes());
}

/**
 * 次の受注番号（OrderSheet の getNextOrderNumber_ があればそれを使い、なければ自前で計算）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {number}
 */
function resolveNextOrderNumber_(sheet) {
  if (typeof getNextOrderNumber_ === 'function') {
    return getNextOrderNumber_(sheet);
  }
  var lastRow = sheet.getLastRow();
  var maxNum = 1000;
  if (lastRow < 2) return maxNum + 1;
  var values = sheet.getRange(2, ORDER_COL.ID, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    var raw = String(values[i][0] || '').trim();
    var m = raw.match(/^ORD-(\d+)$/i);
    if (m) {
      var n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return maxNum + 1;
}

/**
 * サイドバーから受注を追加し、全件再計算する
 * @param {{product:string, paintType:string, color:string, qty:number, start:string}} data
 * @returns {{ok:boolean, message?:string, orderId?:string, line?:string}}
 */
function submitNewOrder(data) {
  if (!data || !data.product || !data.paintType) {
    return { ok: false, message: '製品種別と塗装タイプは必須です' };
  }
  var qty = Number(data.qty);
  if (!qty || qty < 1) {
    return { ok: false, message: '数量を正しく入力してください' };
  }
  if (!data.start) {
    return { ok: false, message: '着手日時を入力してください' };
  }

  var master = findMaster(data.product, data.paintType);
  if (!master) {
    return { ok: false, message: 'マスタ未登録: ' + data.product + ' / ' + data.paintType };
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    return { ok: false, message: 'シート「' + SHEET_ORDER + '」がありません。初期セットアップを実行してください。' };
  }

  var startDate = new Date(data.start);
  if (isNaN(startDate.getTime())) {
    return { ok: false, message: '着手日時の形式が不正です' };
  }

  var orderId = 'ORD-' + resolveNextOrderNumber_(sheet);
  var nextRow = sheet.getLastRow() + 1;
  if (nextRow < 2) nextRow = 2;

  var emptySteps = ['', '', '', '', '', '', '', '', '', ''];
  var rowValues = [
    orderId,
    data.product,
    data.paintType,
    data.color || PAINT_COLORS[0],
    qty,
    master.line,
    startDate,
  ].concat(emptySteps).concat(['', STATUS_PENDING]);

  // getRange(row, column, numRows, numColumns)
  sheet.getRange(nextRow, 1, 1, ORDER_HEADERS.length).setValues([rowValues]);

  var dateNumCols = ORDER_COL.END - ORDER_COL.START + 1;
  sheet.getRange(nextRow, ORDER_COL.START, 1, dateNumCols).setNumberFormat(DATETIME_FORMAT);

  // OrderSheet が最新ならプルダウン／マーカーも更新（未定義でも続行）
  if (typeof applyPaintTypeValidation_ === 'function') {
    applyPaintTypeValidation_(sheet, nextRow, data.product, false);
  }
  if (typeof applyColorAndLineMarkers_ === 'function') {
    applyColorAndLineMarkers_(sheet);
  }

  var recalc = recalcAllOrdersQuiet_();
  if (!recalc.ok) {
    return {
      ok: true,
      orderId: orderId,
      line: master.line,
      message: orderId + ' は追加しましたが再計算に失敗: ' + (recalc.message || ''),
    };
  }

  var sync = syncPlanSheetsQuiet_();
  if (!sync.ok) {
    return {
      ok: true,
      orderId: orderId,
      line: master.line,
      message: orderId + ' を追加・再計算しましたが計画シート同期に失敗: ' + (sync.message || ''),
    };
  }

  return { ok: true, orderId: orderId, line: master.line };
}

/**
 * 再計算（ダイアログなし）。サイドバー・内部呼び出し用
 * @returns {{ok:boolean, message?:string, count?:number}}
 */
function recalcAllOrdersQuiet_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    return { ok: false, message: '受注入力シートがありません' };
  }

  var orders = readOrdersFromSheet();
  if (orders.length === 0) {
    return { ok: false, message: '受注がありません' };
  }

  var validOrders = [];
  for (var i = 0; i < orders.length; i++) {
    var o = orders[i];
    if (!o.product || !o.paintType || !o.qty || !o.startDate) {
      sheet.getRange(o.rowIndex, ORDER_COL.STATUS).setValue(STATUS_ERROR);
      sheet.getRange(o.rowIndex, ORDER_COL.STATUS).setNote('必須項目不足（製品種別/塗装タイプ/数量/着手日時）');
    } else {
      validOrders.push(o);
    }
  }

  if (validOrders.length === 0) {
    return { ok: false, message: '有効な受注がありません' };
  }

  var result = planScheduleAll(validOrders, { optimize: false });
  var byId = {};
  for (var j = 0; j < result.orders.length; j++) {
    byId[String(result.orders[j].id)] = result.orders[j];
  }
  for (var k = 0; k < validOrders.length; k++) {
    var planned = byId[String(validOrders[k].id)];
    if (planned) {
      writeOrderResult_(sheet, validOrders[k].rowIndex, planned);
    }
  }

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var dateNumRows = lastRow - 1;
    var dateNumCols = ORDER_COL.END - ORDER_COL.START + 1;
    sheet.getRange(2, ORDER_COL.START, dateNumRows, dateNumCols)
      .setNumberFormat(DATETIME_FORMAT);
  }

  return { ok: true, count: validOrders.length };
}
