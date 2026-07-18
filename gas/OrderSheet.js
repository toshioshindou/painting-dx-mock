/**
 * 受注入力シートの読込・書込み・再計算・連動プルダウン
 */

/**
 * タイムラインから工程名で開始/終了を取得
 * @param {Array} timeline
 * @param {string} stepName
 * @returns {{start:Date|null, end:Date|null}}
 */
function findStepTimes_(timeline, stepName) {
  if (!timeline) return { start: null, end: null };
  for (var i = 0; i < timeline.length; i++) {
    if (timeline[i].name === stepName) {
      return { start: timeline[i].start, end: timeline[i].end };
    }
  }
  return { start: null, end: null };
}

/**
 * データ検証ルールを作成
 * @param {string[]} options
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation|null}
 */
function buildListValidation_(options) {
  if (!options || options.length === 0) return null;
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(options, true)
    .setAllowInvalid(false)
    .setHelpText('職人暗黙知マスタから選択してください')
    .build();
}

/**
 * 指定行の塗装タイププルダウンを製品に合わせて設定
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex
 * @param {string} product
 * @param {boolean} clearIfInvalid 候補外ならクリア
 */
function applyPaintTypeValidation_(sheet, rowIndex, product, clearIfInvalid) {
  var paintCell = sheet.getRange(rowIndex, ORDER_COL.PAINT);
  var paints = listPaintTypesByProduct(product);
  var rule = buildListValidation_(paints);
  if (rule) {
    paintCell.setDataValidation(rule);
  } else {
    paintCell.clearDataValidations();
  }

  if (clearIfInvalid) {
    var current = paintCell.getValue();
    if (current && paints.indexOf(String(current)) === -1) {
      paintCell.clearContent();
    }
  }
}

/**
 * 受注入力シートの製品種別・塗装タイププルダウンを再設定
 * メニュー「工程管理 → 入力プルダウンを更新」から呼ぶ
 */
function refreshOrderDataValidations() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('シート「' + SHEET_ORDER + '」が見つかりません。先に初期セットアップを実行してください。');
    return;
  }

  var products = listMasterProducts();
  if (products.length === 0) {
    SpreadsheetApp.getUi().alert('職人暗黙知マスタにデータがありません。先にシード投入を実行してください。');
    return;
  }

  var maxRow = ORDER_INPUT_MAX_ROW;
  var productRange = sheet.getRange(2, ORDER_COL.PRODUCT, maxRow - 1, 1);
  productRange.setDataValidation(buildListValidation_(products));

  // 既存行の製品に応じて塗装タイプ候補を設定
  var lastRow = Math.max(sheet.getLastRow(), 2);
  var endRow = Math.min(lastRow, maxRow);
  var productValues = sheet.getRange(2, ORDER_COL.PRODUCT, endRow - 1, 1).getValues();
  for (var i = 0; i < productValues.length; i++) {
    var rowIndex = i + 2;
    var product = productValues[i][0];
    applyPaintTypeValidation_(sheet, rowIndex, product, false);
  }

  // 未入力行にも空の塗装タイプ検証をクリア（製品未選択時）
  if (endRow < maxRow) {
    sheet.getRange(endRow + 1, ORDER_COL.PAINT, maxRow - endRow, 1).clearDataValidations();
  }

  // 色の候補（任意）
  sheet.getRange(2, ORDER_COL.COLOR, maxRow - 1, 1)
    .setDataValidation(buildListValidation_(PAINT_COLORS));

  // 色・ラインの背景色マーカー（条件付き書式）
  applyColorAndLineMarkers_(sheet);

  SpreadsheetApp.getUi().alert(
    '入力プルダウンを更新しました',
    '製品種別: ' + products.length + ' 種\n製品を選ぶと、対応する塗装タイプだけが表示されます。\n色・推奨ラインは背景色マーカーで表示されます。',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * テキスト一致の条件付き書式ルールを1つ作る
 * @param {string} value
 * @param {string} bg
 * @param {string} fg
 * @returns {GoogleAppsScript.Spreadsheet.ConditionalFormatRule}
 */
function buildExactTextColorRule_(range, value, bg, fg) {
  return SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(value)
    .setBackground(bg)
    .setFontColor(fg)
    .setRanges([range])
    .build();
}

/**
 * 受注入力シートの色列・推奨ライン列に背景色マーカーを設定
 * （Sheets では HTML バッジ不可のため条件付き書式で表現）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} [sheet]
 */
function applyColorAndLineMarkers_(sheet) {
  if (!sheet) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  }
  if (!sheet) return;

  var maxRow = ORDER_INPUT_MAX_ROW;
  var colorRange = sheet.getRange(2, ORDER_COL.COLOR, maxRow - 1, 1);
  var lineRange = sheet.getRange(2, ORDER_COL.LINE, maxRow - 1, 1);

  // 既存の色・ライン用ルールだけ差し替え（他の条件付き書式は残す）
  var existing = sheet.getConditionalFormatRules();
  var kept = [];
  for (var i = 0; i < existing.length; i++) {
    var ranges = existing[i].getRanges();
    var touchesColorOrLine = false;
    for (var j = 0; j < ranges.length; j++) {
      var c = ranges[j].getColumn();
      if (c === ORDER_COL.COLOR || c === ORDER_COL.LINE) {
        touchesColorOrLine = true;
        break;
      }
    }
    if (!touchesColorOrLine) kept.push(existing[i]);
  }

  var rules = kept.slice();

  var colorNames = Object.keys(COLOR_MARKER_STYLES);
  for (var ci = 0; ci < colorNames.length; ci++) {
    var cName = colorNames[ci];
    var cStyle = COLOR_MARKER_STYLES[cName];
    rules.push(buildExactTextColorRule_(colorRange, cName, cStyle.bg, cStyle.fg));
  }

  var lineNames = Object.keys(LINE_MARKER_STYLES);
  for (var li = 0; li < lineNames.length; li++) {
    var lName = lineNames[li];
    var lStyle = LINE_MARKER_STYLES[lName];
    rules.push(buildExactTextColorRule_(lineRange, lName, lStyle.bg, lStyle.fg));
  }

  sheet.setConditionalFormatRules(rules);

  // 中央寄せでチップっぽく見せる
  colorRange.setHorizontalAlignment('center');
  lineRange.setHorizontalAlignment('center');
}

/**
 * メニューから色・ラインマーカーを再適用
 */
function refreshColorAndLineMarkers() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('シート「' + SHEET_ORDER + '」が見つかりません。');
    return;
  }
  applyColorAndLineMarkers_(sheet);
  SpreadsheetApp.getUi().alert(
    '色・ラインマーカーを更新しました',
    '色列・推奨ライン列に条件付き書式（背景色）を適用しました。',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 製品×塗装が揃っていれば推奨ラインを設定し、ステータスを未計算へ
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex
 */
function syncLineAndPendingStatus_(sheet, rowIndex) {
  var product = sheet.getRange(rowIndex, ORDER_COL.PRODUCT).getValue();
  var paintType = sheet.getRange(rowIndex, ORDER_COL.PAINT).getValue();
  sheet.getRange(rowIndex, ORDER_COL.STATUS).setValue(STATUS_PENDING);
  sheet.getRange(rowIndex, ORDER_COL.STATUS).clearNote();

  if (product && paintType) {
    var master = findMaster(product, paintType);
    if (master) {
      sheet.getRange(rowIndex, ORDER_COL.LINE).setValue(master.line);
    }
  }
}

/**
 * 受注No列から次に使う数値を返す（ORD-XXXX の最大 + 1、なければ 1001）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {number}
 */
function getNextOrderNumber_(sheet) {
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
 * 指定行の受注Noが空なら自動採番して埋める
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex
 * @returns {boolean} 採番した場合 true
 */
function assignOrderIdIfEmpty_(sheet, rowIndex) {
  var cell = sheet.getRange(rowIndex, ORDER_COL.ID);
  var current = cell.getValue();
  if (current !== '' && current !== null && current !== undefined) {
    return false;
  }
  var next = getNextOrderNumber_(sheet);
  cell.setValue('ORD-' + next);
  return true;
}

/**
 * 入力があるのに受注Noが空の行へ一括採番
 * メニュー「工程管理 → 空の受注Noを採番」から呼ぶ
 */
function fillMissingOrderIds() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('シート「' + SHEET_ORDER + '」が見つかりません。');
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('採番対象の行がありません。');
    return;
  }

  var numRows = lastRow - 1;
  var values = sheet.getRange(2, 1, numRows, ORDER_COL.START).getValues();
  var nextNum = getNextOrderNumber_(sheet);
  var filled = 0;

  for (var i = 0; i < values.length; i++) {
    var id = values[i][ORDER_COL.ID - 1];
    var product = values[i][ORDER_COL.PRODUCT - 1];
    var paint = values[i][ORDER_COL.PAINT - 1];
    var color = values[i][ORDER_COL.COLOR - 1];
    var qty = values[i][ORDER_COL.QTY - 1];
    var start = values[i][ORDER_COL.START - 1];
    var hasInput = product || paint || color || qty || start;

    if (!hasInput) continue;
    if (id !== '' && id !== null && id !== undefined) continue;

    sheet.getRange(i + 2, ORDER_COL.ID).setValue('ORD-' + nextNum);
    nextNum++;
    filled++;
  }

  SpreadsheetApp.getUi().alert(
    '受注No採番完了',
    filled > 0
      ? filled + ' 件に受注Noを付与しました。'
      : '空の受注Noはありませんでした。',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 受注入力シートの編集ハンドラ（onEdit から呼ぶ）
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function handleOrderSheetEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_ORDER) return;

  var row = e.range.getRow();
  var col = e.range.getColumn();
  var numRows = e.range.getNumRows();
  var numCols = e.range.getNumColumns();
  if (row < 2) return;

  for (var r = 0; r < numRows; r++) {
    var rowIndex = row + r;
    if (rowIndex > ORDER_INPUT_MAX_ROW) continue;

    var touchedInputCol = false;

    for (var c = 0; c < numCols; c++) {
      var colIndex = col + c;

      if (colIndex === ORDER_COL.PRODUCT) {
        touchedInputCol = true;
        var product = sheet.getRange(rowIndex, ORDER_COL.PRODUCT).getValue();
        applyPaintTypeValidation_(sheet, rowIndex, product, true);
        syncLineAndPendingStatus_(sheet, rowIndex);
      } else if (colIndex === ORDER_COL.PAINT) {
        touchedInputCol = true;
        syncLineAndPendingStatus_(sheet, rowIndex);
      } else if (
        colIndex === ORDER_COL.COLOR ||
        colIndex === ORDER_COL.QTY ||
        colIndex === ORDER_COL.START
      ) {
        touchedInputCol = true;
        sheet.getRange(rowIndex, ORDER_COL.STATUS).setValue(STATUS_PENDING);
      } else if (colIndex === ORDER_COL.ID) {
        sheet.getRange(rowIndex, ORDER_COL.STATUS).setValue(STATUS_PENDING);
      }
    }

    // 入力列を触ったとき、受注Noが空なら自動採番
    if (touchedInputCol) {
      assignOrderIdIfEmpty_(sheet, rowIndex);
    }
  }
}

/**
 * 受注入力シートの全データ行を読み込む
 * @returns {Array<{rowIndex:number, id:string, product:string, paintType:string, color:string, qty:number, line:string, startDate:Date}>}
 */
function readOrdersFromSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    throw new Error('シート「' + SHEET_ORDER + '」が見つかりません。先に初期セットアップを実行してください。');
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, ORDER_HEADERS.length).getValues();
  var orders = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var product = row[ORDER_COL.PRODUCT - 1];
    var paintType = row[ORDER_COL.PAINT - 1];
    var qty = Number(row[ORDER_COL.QTY - 1]);
    var startRaw = row[ORDER_COL.START - 1];

    // 空行スキップ
    if (!product && !paintType && !qty && !startRaw) continue;

    var startDate = startRaw instanceof Date ? startRaw : (startRaw ? new Date(startRaw) : null);
    if (!startDate || isNaN(startDate.getTime())) {
      startDate = null;
    }

    orders.push({
      rowIndex: i + 2,
      id: row[ORDER_COL.ID - 1] || ('ROW-' + (i + 2)),
      product: product,
      paintType: paintType,
      color: row[ORDER_COL.COLOR - 1] || '',
      qty: qty || 0,
      line: row[ORDER_COL.LINE - 1] || '',
      startDate: startDate,
    });
  }
  return orders;
}

/**
 * 計画結果を1行に書き戻す
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex
 * @param {Object} planned
 */
function writeOrderResult_(sheet, rowIndex, planned) {
  var prep = findStepTimes_(planned.timeline, '前処理');
  var mask = findStepTimes_(planned.timeline, 'マスキング');
  var paint = findStepTimes_(planned.timeline, '塗装');
  var dry = findStepTimes_(planned.timeline, '焼付乾燥');
  var inspect = findStepTimes_(planned.timeline, '検査梱包');

  var status = STATUS_DONE;
  if (planned.error) status = STATUS_ERROR;

  sheet.getRange(rowIndex, ORDER_COL.LINE).setValue(planned.line || '');

  // getRange(row, column, numRows, numColumns)
  var numCols = ORDER_COL.STATUS - ORDER_COL.PREP_S + 1;
  sheet.getRange(rowIndex, ORDER_COL.PREP_S, 1, numCols).setValues([[
    prep.start,
    prep.end,
    mask.start,
    mask.end,
    paint.start,
    paint.end,
    dry.start,
    dry.end,
    inspect.start,
    inspect.end,
    planned.endDate || '',
    status,
  ]]);

  if (planned.error) {
    sheet.getRange(rowIndex, ORDER_COL.STATUS).setNote(planned.error);
  } else {
    sheet.getRange(rowIndex, ORDER_COL.STATUS).clearNote();
  }
}

/**
 * 全受注を一括再計算してシートへ書き戻す
 * メニュー「工程管理 → 受注を再計算」から呼ぶ
 */
function recalcAllOrders() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('シート「' + SHEET_ORDER + '」が見つかりません。先に初期セットアップを実行してください。');
    return;
  }

  var orders = readOrdersFromSheet();
  if (orders.length === 0) {
    SpreadsheetApp.getUi().alert('再計算する受注がありません。製品種別・塗装タイプ・数量・着手日時を入力してください。');
    return;
  }

  // 入力不備チェック
  var invalid = [];
  var validOrders = [];
  for (var i = 0; i < orders.length; i++) {
    var o = orders[i];
    if (!o.product || !o.paintType || !o.qty || !o.startDate) {
      invalid.push(o.rowIndex);
      sheet.getRange(o.rowIndex, ORDER_COL.STATUS).setValue(STATUS_ERROR);
      sheet.getRange(o.rowIndex, ORDER_COL.STATUS).setNote('必須項目不足（製品種別/塗装タイプ/数量/着手日時）');
    } else {
      validOrders.push(o);
    }
  }

  if (validOrders.length === 0) {
    SpreadsheetApp.getUi().alert('有効な受注行がありません。必須項目を確認してください。');
    return;
  }

  var result = planScheduleAll(validOrders);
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

  // 日時列の表示形式（年なし）
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var dateNumRows = lastRow - 1;
    var dateNumCols = ORDER_COL.END - ORDER_COL.START + 1;
    sheet.getRange(2, ORDER_COL.START, dateNumRows, dateNumCols)
      .setNumberFormat(DATETIME_FORMAT);
  }

  var msg = '再計算完了: ' + validOrders.length + ' 件';
  if (invalid.length > 0) {
    msg += '\n入力不備: ' + invalid.length + ' 件（行 ' + invalid.join(', ') + '）';
  }
  msg += '\nメイクスパン: ' + result.metrics.makespanH.toFixed(1) + ' h';
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * 選択行に推奨ラインだけマスタから埋める（再計算なし）
 */
function fillRecommendedLineForSelection() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) return;
  var range = sheet.getActiveRange();
  if (!range) return;

  var startRow = range.getRow();
  var numRows = range.getNumRows();
  if (startRow < 2) return;

  for (var r = startRow; r < startRow + numRows; r++) {
    var product = sheet.getRange(r, ORDER_COL.PRODUCT).getValue();
    var paintType = sheet.getRange(r, ORDER_COL.PAINT).getValue();
    if (!product || !paintType) continue;
    var master = findMaster(product, paintType);
    if (master) {
      sheet.getRange(r, ORDER_COL.LINE).setValue(master.line);
      sheet.getRange(r, ORDER_COL.STATUS).setValue(STATUS_PENDING);
    }
  }
}
