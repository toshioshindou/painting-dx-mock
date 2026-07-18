/**
 * 工程調整シート
 * 計画開始時刻を編集し、共有資源へ左詰めした予定をプレビュー／受注入力へ適用
 */

var ADJUST_HOUR_MS = 3600000;
var ADJUST_NIGHT_BG = '#F1F3F4';
var ADJUST_STEP_SHORT = {
  '前処理': '前処',
  'マスキング': 'マス',
  '塗装': '塗装',
  '焼付乾燥': '焼付',
  '検査梱包': '検査',
};

/**
 * 受注入力を起点に工程調整シートを再描画（アラート・アクティブ切替なし）
 * @returns {{ok:boolean, message?:string, sheet?:GoogleAppsScript.Spreadsheet.Sheet}}
 */
function refreshAdjustmentSheetQuiet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orderSheet = ss.getSheetByName(SHEET_ORDER);
  if (!orderSheet) {
    return { ok: false, message: 'シート「' + SHEET_ORDER + '」が見つかりません。' };
  }

  var sourceOrders = readOrdersFromSheet();
  if (sourceOrders.length === 0) {
    return { ok: false, message: '受注がありません。' };
  }

  var working = buildAdjustWorkingOrders_(sourceOrders);
  var planned = planScheduleByDesiredStart_(working.valid);
  var model = buildAdjustRenderModel_(working, planned);
  var sheet = getOrCreateSheet_(ss, SHEET_ADJUST);
  renderAdjustSheet_(sheet, model);
  return { ok: true, sheet: sheet };
}

/**
 * 受注入力の現行予定で工程調整シート・工程ガントを静かに同期
 * @returns {{ok:boolean, message?:string}}
 */
function syncPlanSheetsQuiet_() {
  var errors = [];
  try {
    var adjust = refreshAdjustmentSheetQuiet_();
    if (!adjust.ok) errors.push('工程調整: ' + (adjust.message || '失敗'));
  } catch (e1) {
    errors.push('工程調整: ' + (e1.message || String(e1)));
  }
  try {
    var gantt = refreshGanttSheetQuiet_();
    if (!gantt.ok) errors.push('工程ガント: ' + (gantt.message || '失敗'));
  } catch (e2) {
    errors.push('工程ガント: ' + (e2.message || String(e2)));
  }
  if (errors.length) {
    return { ok: false, message: errors.join(' / ') };
  }
  return { ok: true };
}

/**
 * メニュー「工程管理 → 工程調整シートを作成・再読込」
 * 受注入力から作業コピーを作り、初回プレビューを描画する
 */
function refreshAdjustmentSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var result = refreshAdjustmentSheetQuiet_();
  if (!result.ok) {
    ui.alert(result.message || '工程調整シートの更新に失敗しました。');
    return;
  }

  // 工程ガントも同時更新（受注入力の現行予定）。失敗しても調整シート更新は継続
  try {
    refreshGanttSheetQuiet_();
  } catch (e) {
    // 握りつぶし（二重アラート防止）
  }

  ss.setActiveSheet(result.sheet);
  ui.alert(
    '工程調整シートを更新しました',
    '「計画開始時刻」を編集し、「調整をプレビュー」で詰め直しを確認できます。\n' +
    '確定する場合は「調整を適用」を実行してください。\n' +
    '（工程ガントも同時に更新しました）',
    ui.ButtonSet.OK
  );
}

/**
 * メニュー「工程管理 → 調整をプレビュー」
 * 編集中の計画開始時刻を起点に左詰め再計算・再描画
 */
function previewAdjustedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sheet = ss.getSheetByName(SHEET_ADJUST);
  if (!sheet) {
    ui.alert('「' + SHEET_ADJUST + '」がありません。先に「工程調整シートを作成・再読込」を実行してください。');
    return;
  }

  var parsed = readAdjustSheetOrders_(sheet);
  if (parsed.error) {
    ui.alert(parsed.error);
    return;
  }
  if (parsed.orders.length === 0) {
    ui.alert('調整対象の受注がありません。先に「工程調整シートを作成・再読込」を実行してください。');
    return;
  }

  var working = splitAdjustOrders_(parsed.orders);
  var planned = planScheduleByDesiredStart_(working.valid);
  var model = buildAdjustRenderModel_(working, planned);
  renderAdjustSheet_(sheet, model);
  ss.setActiveSheet(sheet);
}

/**
 * メニュー「工程管理 → 調整を適用」
 * 確認後、計画開始時刻と工程日時を受注入力へ一括反映し、工程ガントも更新する
 */
function applyAdjustedSchedule() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var adjustSheet = ss.getSheetByName(SHEET_ADJUST);
  var orderSheet = ss.getSheetByName(SHEET_ORDER);

  if (!adjustSheet) {
    ui.alert('「' + SHEET_ADJUST + '」がありません。先に「工程調整シートを作成・再読込」を実行してください。');
    return;
  }
  if (!orderSheet) {
    ui.alert('シート「' + SHEET_ORDER + '」が見つかりません。');
    return;
  }

  var parsed = readAdjustSheetOrders_(adjustSheet);
  if (parsed.error) {
    ui.alert(parsed.error);
    return;
  }

  var orderRows = readOrdersFromSheet();
  var integrity = validateAdjustAgainstOrders_(parsed.orders, orderRows);
  if (!integrity.ok) {
    ui.alert('適用を中止しました', integrity.message, ui.ButtonSet.OK);
    return;
  }

  var working = splitAdjustOrders_(parsed.orders);
  var planned = planScheduleByDesiredStart_(working.valid);
  var plannedById = {};
  for (var i = 0; i < planned.orders.length; i++) {
    plannedById[String(planned.orders[i].id)] = planned.orders[i];
  }

  var confirm = ui.alert(
    '調整を適用',
    '工程調整シートの内容を「' + SHEET_ORDER + '」へ書き戻します。\n' +
    '対象: ' + working.valid.length + ' 件（有効） / 不備: ' + working.invalid.length + ' 件\n' +
    '続行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var idToRow = {};
  for (var r = 0; r < orderRows.length; r++) {
    idToRow[String(orderRows[r].id)] = orderRows[r].rowIndex;
  }

  for (var v = 0; v < working.valid.length; v++) {
    var src = working.valid[v];
    var p = plannedById[String(src.id)];
    if (!p) continue;
    var rowIndex = idToRow[String(src.id)];
    orderSheet.getRange(rowIndex, ORDER_COL.START).setValue(src.startDate);
    orderSheet.getRange(rowIndex, ORDER_COL.START).setNumberFormat(DATETIME_FORMAT);
    writeOrderResult_(orderSheet, rowIndex, p);
  }

  for (var inv = 0; inv < working.invalid.length; inv++) {
    var bad = working.invalid[inv];
    var badRow = idToRow[String(bad.id)];
    if (!badRow) continue;
    orderSheet.getRange(badRow, ORDER_COL.STATUS).setValue(STATUS_ERROR);
    orderSheet.getRange(badRow, ORDER_COL.STATUS).setNote(bad.statusMessage || '必須項目不足');
  }

  var ganttOk = true;
  try {
    var ganttResult = refreshGanttSheetQuiet_();
    ganttOk = !!(ganttResult && ganttResult.ok);
  } catch (e) {
    ganttOk = false;
  }

  ss.setActiveSheet(orderSheet);
  var doneMsg = working.valid.length + ' 件を受注入力へ反映しました。\n';
  doneMsg += ganttOk
    ? '工程ガントも同時に更新しました。'
    : '工程ガントの自動更新に失敗しました。「工程ガントチャート」を再実行してください。';
  ui.alert('適用完了', doneMsg, ui.ButtonSet.OK);
}

/**
 * 計画開始時刻の昇順、同時刻なら受注No順で左詰め計画
 * @param {Array} orderList
 * @returns {{orders:Array, metrics:{makespanH:number}}}
 */
function planScheduleByDesiredStart_(orderList) {
  var cal = {};
  var ctx = { cal: cal };

  var sorted = orderList.slice().sort(function (a, b) {
    var ta = a.startDate ? a.startDate.getTime() : 0;
    var tb = b.startDate ? b.startDate.getTime() : 0;
    if (ta !== tb) return ta - tb;
    var idA = String(a.id || '');
    var idB = String(b.id || '');
    if (idA < idB) return -1;
    if (idA > idB) return 1;
    return 0;
  });

  var globalStart = null;
  var globalEnd = null;

  var planned = sorted.map(function (order) {
    var master = findMaster(order.product, order.paintType);
    if (!master) {
      return Object.assign({}, order, {
        error: 'マスタ未登録: ' + order.product + ' / ' + order.paintType,
        timeline: [],
        endDate: null,
        totalHours: 0,
      });
    }

    var enriched = Object.assign({}, order, { line: master.line });
    var result = scheduleOrderNaive(enriched, master, ctx);

    if (!globalStart || enriched.startDate < globalStart) {
      globalStart = new Date(enriched.startDate.getTime());
    }
    if (!globalEnd || result.endDate > globalEnd) {
      globalEnd = result.endDate;
    }

    return Object.assign({}, enriched, {
      timeline: result.timeline,
      endDate: result.endDate,
      totalHours: result.totalHours,
      error: null,
      delayInfo: result.delayInfo || null,
    });
  });

  var makespanH = 0;
  if (globalStart && globalEnd) {
    makespanH = (globalEnd.getTime() - globalStart.getTime()) / ADJUST_HOUR_MS;
  }

  return {
    orders: planned,
    metrics: { makespanH: makespanH },
  };
}

/**
 * 遅延理由を状態列向けの文言に整形
 * @param {Object} delayInfo
 * @returns {string}
 */
function formatDelayStatusMessage_(delayInfo) {
  if (!delayInfo) return '';
  var desired = formatAdjustDateTime_(delayInfo.desiredStart);
  var actual = formatAdjustDateTime_(delayInfo.actualStart);
  var cause;
  if (delayInfo.kind === 'equipment') {
    cause = delayInfo.stepName + '設備「' + (delayInfo.equipment || '乾燥炉') + '」共用のため';
  } else if (delayInfo.kind === 'labor') {
    cause = (delayInfo.line || '') + ' / ' + delayInfo.stepName + '工程 共用のため';
  } else {
    cause = '営業時間外のため';
  }
  return '調整: ' + cause + '、入力 ' + desired + ' → 計画開始 ' + actual;
}

/**
 * 受注入力行から調整用作業コピーを作る
 * @param {Array} sourceOrders
 * @returns {{valid:Array, invalid:Array}}
 */
function buildAdjustWorkingOrders_(sourceOrders) {
  var valid = [];
  var invalid = [];

  for (var i = 0; i < sourceOrders.length; i++) {
    var o = sourceOrders[i];
    var item = {
      id: String(o.id || ''),
      product: o.product || '',
      paintType: o.paintType || '',
      color: o.color || '',
      qty: o.qty || 0,
      line: o.line || '',
      startDate: roundToMinute_(o.startDate),
      sourceRowIndex: o.rowIndex,
    };

    if (!item.id) {
      item.statusMessage = '受注Noがありません';
      invalid.push(item);
      continue;
    }
    if (!item.product || !item.paintType || !item.qty || !item.startDate) {
      item.statusMessage = '必須項目不足（製品種別/塗装タイプ/数量/計画開始時刻）';
      invalid.push(item);
      continue;
    }
    valid.push(item);
  }

  return { valid: valid, invalid: invalid };
}

/**
 * 調整シート読込結果を valid / invalid に分割
 * @param {Array} orders
 * @returns {{valid:Array, invalid:Array}}
 */
function splitAdjustOrders_(orders) {
  var valid = [];
  var invalid = [];
  for (var i = 0; i < orders.length; i++) {
    var o = orders[i];
    if (o.statusMessage) {
      invalid.push(o);
    } else {
      valid.push(o);
    }
  }
  return { valid: valid, invalid: invalid };
}

/**
 * 調整シートから受注行を読む（ライン見出しはスキップ）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {{orders:Array, error?:string}}
 */
function readAdjustSheetOrders_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { orders: [] };

  var values = sheet.getRange(2, 1, lastRow - 1, ADJUST_FIXED_COLS).getValues();
  var orders = [];
  var seen = {};

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = row[ADJUST_COL.ID - 1];
    if (!id) continue; // 空行

    var idStr = String(id);
    // ライン見出し行（■ Aライン など）はスキップ
    if (idStr.indexOf('■') === 0) continue;

    if (seen[idStr]) {
      return { orders: [], error: '受注Noが重複しています: ' + idStr };
    }
    seen[idStr] = true;

    var startDate = roundToMinute_(toDateOrNull_(row[ADJUST_COL.START - 1]));
    var product = row[ADJUST_COL.PRODUCT - 1] || '';
    var paintType = row[ADJUST_COL.PAINT - 1] || '';
    var qty = Number(row[ADJUST_COL.QTY - 1]) || 0;

    var item = {
      id: idStr,
      product: product,
      paintType: paintType,
      color: row[ADJUST_COL.COLOR - 1] || '',
      qty: qty,
      line: row[ADJUST_COL.LINE - 1] || '',
      startDate: startDate,
    };

    if (!product || !paintType || !qty || !startDate) {
      item.statusMessage = '必須項目不足（製品種別/塗装タイプ/数量/計画開始時刻）';
    }
    orders.push(item);
  }

  return { orders: orders };
}

/**
 * 調整シートと受注入力の受注No集合が一致するか検証
 * @param {Array} adjustOrders
 * @param {Array} orderRows
 * @returns {{ok:boolean, message?:string}}
 */
function validateAdjustAgainstOrders_(adjustOrders, orderRows) {
  var orderIds = {};
  var adjustIds = {};

  for (var i = 0; i < orderRows.length; i++) {
    var oid = String(orderRows[i].id || '');
    if (!oid) {
      return { ok: false, message: '受注入力に受注Noのない行があります（行 ' + orderRows[i].rowIndex + '）。先に採番してください。' };
    }
    if (orderIds[oid]) {
      return { ok: false, message: '受注入力で受注Noが重複しています: ' + oid };
    }
    orderIds[oid] = true;
  }

  for (var j = 0; j < adjustOrders.length; j++) {
    var aid = String(adjustOrders[j].id || '');
    if (!aid) continue;
    if (adjustIds[aid]) {
      return { ok: false, message: '工程調整シートで受注Noが重複しています: ' + aid };
    }
    adjustIds[aid] = true;
  }

  var missingInAdjust = [];
  var extraInAdjust = [];
  var oKeys = Object.keys(orderIds);
  var aKeys = Object.keys(adjustIds);

  for (var oi = 0; oi < oKeys.length; oi++) {
    if (!adjustIds[oKeys[oi]]) missingInAdjust.push(oKeys[oi]);
  }
  for (var ai = 0; ai < aKeys.length; ai++) {
    if (!orderIds[aKeys[ai]]) extraInAdjust.push(aKeys[ai]);
  }

  if (missingInAdjust.length || extraInAdjust.length) {
    var parts = [];
    if (missingInAdjust.length) {
      parts.push('調整シートに無い受注: ' + missingInAdjust.join(', '));
    }
    if (extraInAdjust.length) {
      parts.push('受注入力に無い受注: ' + extraInAdjust.join(', '));
    }
    parts.push('「工程調整シートを作成・再読込」で最新化してから再度適用してください。');
    return { ok: false, message: parts.join('\n') };
  }

  return { ok: true };
}

/**
 * 描画用モデル（ライン見出し＋受注行、時間軸）
 * @param {{valid:Array, invalid:Array}} working
 * @param {{orders:Array}} planned
 * @returns {{slots:Date[], rows:Array}}
 */
function buildAdjustRenderModel_(working, planned) {
  var plannedById = {};
  for (var i = 0; i < planned.orders.length; i++) {
    plannedById[String(planned.orders[i].id)] = planned.orders[i];
  }

  var displayOrders = [];
  for (var v = 0; v < working.valid.length; v++) {
    var base = working.valid[v];
    var p = plannedById[String(base.id)];
    if (p) {
      var delayMsg = p.error ? '' : formatDelayStatusMessage_(p.delayInfo);
      displayOrders.push({
        id: base.id,
        product: base.product,
        paintType: base.paintType,
        color: base.color,
        qty: base.qty,
        line: p.line || base.line,
        // 資源競合等で後ろへ調整された場合は、先頭工程の実時刻を計画開始として表示・適用
        startDate: p.timeline && p.timeline.length ? p.timeline[0].start : base.startDate,
        endDate: p.endDate,
        timeline: p.timeline || [],
        status: p.error ? STATUS_ERROR : STATUS_DONE,
        statusMessage: p.error || delayMsg,
        delayInfo: p.delayInfo || null,
        suggestTip: '',
      });
    }
  }
  for (var inv = 0; inv < working.invalid.length; inv++) {
    var bad = working.invalid[inv];
    displayOrders.push({
      id: bad.id,
      product: bad.product,
      paintType: bad.paintType,
      color: bad.color,
      qty: bad.qty,
      line: bad.line,
      startDate: bad.startDate,
      endDate: null,
      timeline: [],
      status: STATUS_ERROR,
      statusMessage: bad.statusMessage || '入力不備',
      suggestTip: '',
    });
  }

  // 段取り改善提案（表示のみ。計画時刻は変更しない）
  var setupTips = buildSetupSuggestionTips_(displayOrders);
  for (var tipi = 0; tipi < displayOrders.length; tipi++) {
    var tipOrder = displayOrders[tipi];
    var tip = setupTips[String(tipOrder.id)];
    if (!tip || tipOrder.status === STATUS_ERROR) continue;
    tipOrder.suggestTip = tip;
    if (tipOrder.statusMessage) {
      tipOrder.statusMessage = tipOrder.statusMessage + '\n' + tip;
    } else {
      tipOrder.statusMessage = tip;
    }
  }

  var minTime = null;
  var maxTime = null;
  for (var d = 0; d < displayOrders.length; d++) {
    var tl = displayOrders[d].timeline || [];
    for (var t = 0; t < tl.length; t++) {
      if (!minTime || tl[t].start < minTime) minTime = new Date(tl[t].start.getTime());
      if (!maxTime || tl[t].end > maxTime) maxTime = new Date(tl[t].end.getTime());
    }
    if (displayOrders[d].startDate) {
      if (!minTime || displayOrders[d].startDate < minTime) {
        minTime = new Date(displayOrders[d].startDate.getTime());
      }
    }
  }

  if (!minTime) {
    minTime = new Date();
    minTime.setHours(WORK_START_H, 0, 0, 0);
  }
  if (!maxTime) {
    maxTime = new Date(minTime.getTime() + ADJUST_HOUR_MS * 9);
  }

  minTime.setMinutes(0, 0, 0);
  maxTime.setHours(maxTime.getHours() + 1, 0, 0, 0);

  var slots = [];
  for (var cursor = new Date(minTime.getTime()); cursor < maxTime; cursor = new Date(cursor.getTime() + ADJUST_HOUR_MS)) {
    slots.push(new Date(cursor.getTime()));
  }

  var lineOrder = listLinesInOrder_();
  var byLine = {};
  var unknownLines = {};
  for (var o = 0; o < displayOrders.length; o++) {
    var line = displayOrders[o].line || '（ライン未定）';
    if (!byLine[line]) byLine[line] = [];
    byLine[line].push(displayOrders[o]);
    var known = false;
    for (var li = 0; li < lineOrder.length; li++) {
      if (lineOrder[li] === line) { known = true; break; }
    }
    if (!known && line !== '（ライン未定）') unknownLines[line] = true;
  }

  var rows = [];
  function pushLine(lineName) {
    var list = byLine[lineName];
    if (!list || list.length === 0) return;
    list.sort(function (a, b) {
      var ta = a.startDate ? a.startDate.getTime() : 0;
      var tb = b.startDate ? b.startDate.getTime() : 0;
      if (ta !== tb) return ta - tb;
      return String(a.id).localeCompare(String(b.id), 'ja');
    });
    rows.push({ type: 'header', line: lineName });
    for (var x = 0; x < list.length; x++) {
      rows.push({ type: 'order', order: list[x] });
    }
  }

  for (var l = 0; l < lineOrder.length; l++) pushLine(lineOrder[l]);
  var extras = Object.keys(unknownLines).sort();
  for (var e = 0; e < extras.length; e++) pushLine(extras[e]);
  pushLine('（ライン未定）');

  return { slots: slots, rows: rows };
}

/**
 * 同一ライン内で計画開始順を見て、同塗装・同色を連続にした方が段取りが短くなる箇所へ提案文を付ける
 * @param {Array} displayOrders
 * @returns {Object.<string, string>} 受注No → 提案メッセージ
 */
function buildSetupSuggestionTips_(displayOrders) {
  var byLine = {};
  for (var i = 0; i < displayOrders.length; i++) {
    var o = displayOrders[i];
    if (o.status === STATUS_ERROR) continue;
    if (!o.paintType || !o.color || !o.startDate) continue;
    var line = o.line || '（ライン未定）';
    if (!byLine[line]) byLine[line] = [];
    byLine[line].push(o);
  }

  var tips = {};
  function setTip_(id, message) {
    var key = String(id);
    if (!tips[key]) tips[key] = message;
  }

  var lineNames = Object.keys(byLine);
  for (var li = 0; li < lineNames.length; li++) {
    var list = byLine[lineNames[li]].slice();
    list.sort(function (a, b) {
      var ta = a.startDate.getTime();
      var tb = b.startDate.getTime();
      if (ta !== tb) return ta - tb;
      return String(a.id).localeCompare(String(b.id), 'ja');
    });
    if (list.length < 2) continue;

    for (var cur = 0; cur < list.length - 1; cur++) {
      var curr = list[cur];
      var next = list[cur + 1];
      var sf = calcSetupFactor_(curr, next, true);
      if (sf === 0) continue;

      var perfectMatch = null;
      for (var j = cur + 2; j < list.length; j++) {
        if (list[j].paintType === curr.paintType && list[j].color === curr.color) {
          perfectMatch = list[j];
          break;
        }
      }
      if (perfectMatch) {
        setTip_(
          curr.id,
          '提案: 直後に同塗装・同色（' + curr.paintType + ' / ' + curr.color + '）を続けると塗装段取りを短縮できます'
        );
        setTip_(
          perfectMatch.id,
          '提案: ' + curr.id + ' の直後に配置すると同塗装・同色で塗装段取りを短縮できます'
        );
        continue;
      }

      if (sf < 1) continue;

      var samePaintLater = null;
      for (var k = cur + 2; k < list.length; k++) {
        if (list[k].paintType === curr.paintType) {
          samePaintLater = list[k];
          break;
        }
      }
      if (samePaintLater && next.paintType !== curr.paintType) {
        var paintTip = '提案: 同ラインの' + curr.paintType + '塗装を連続にすると段取り短縮できます';
        setTip_(curr.id, paintTip);
        setTip_(samePaintLater.id, paintTip);
      }
    }
  }
  return tips;
}

/**
 * 調整シート全体を描画（配列一括書き込み）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {{slots:Date[], rows:Array}} model
 */
function renderAdjustSheet_(sheet, model) {
  var slots = model.slots;
  var rows = model.rows;
  var numCols = ADJUST_FIXED_COLS + slots.length;
  var numRows = 1 + rows.length;
  var nightFlags = [];
  for (var ns = 0; ns < slots.length; ns++) {
    nightFlags.push(isAdjustNightSlot_(slots[ns]));
  }

  sheet.clear();

  var values = [];
  var backgrounds = [];
  var fontColors = [];
  var startMarkers = [];
  var delayNotes = []; // {row, note} 計画開始セルへのノート

  // ヘッダー
  var headerVals = ADJUST_HEADERS_FIXED.slice();
  var headerBg = [];
  var headerFg = [];
  for (var hf = 0; hf < ADJUST_FIXED_COLS; hf++) {
    headerBg.push('#E8F0FE');
    headerFg.push('#202124');
  }
  for (var s = 0; s < slots.length; s++) {
    headerVals.push(formatAdjustHourLabel_(slots[s]));
    headerBg.push(nightFlags[s] ? ADJUST_NIGHT_BG : '#E8F0FE');
    headerFg.push('#202124');
  }
  values.push(headerVals);
  backgrounds.push(headerBg);
  fontColors.push(headerFg);

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var sheetRow = i + 2;
    var rowVals = [];
    var rowBg = [];
    var rowFg = [];

    if (r.type === 'header') {
      var lineStyle = LINE_MARKER_STYLES[r.line] || { bg: '#E8EAED', fg: '#3C4043' };
      rowVals.push('■ ' + r.line);
      rowBg.push(lineStyle.bg);
      rowFg.push(lineStyle.fg);
      for (var hc = 1; hc < numCols; hc++) {
        rowVals.push('');
        rowBg.push(lineStyle.bg);
        rowFg.push(lineStyle.fg);
      }
    } else {
      var o = r.order;
      var isDelayed = !!o.delayInfo;
      var hasTip = !!o.suggestTip;
      var statusText;
      if (o.status === STATUS_ERROR) {
        statusText = o.statusMessage ? (o.status + ': ' + o.statusMessage) : o.status;
      } else if (o.statusMessage) {
        statusText = o.statusMessage;
      } else {
        statusText = o.status;
      }
      rowVals = [
        o.id,
        o.product,
        o.paintType,
        o.color,
        o.qty || '',
        o.line || '',
        o.startDate || '',
        o.endDate || '',
        statusText,
      ];
      // 固定列背景（色列は COLOR_MARKER_STYLES）
      var colorStyle = COLOR_MARKER_STYLES[o.color] || { bg: '#FAFAFA', fg: '#202124' };
      var fixedStyles = [
        { bg: '#FAFAFA', fg: '#202124' }, // ID
        { bg: '#FAFAFA', fg: '#202124' }, // PRODUCT
        { bg: '#FAFAFA', fg: '#202124' }, // PAINT
        { bg: colorStyle.bg, fg: colorStyle.fg }, // COLOR
        { bg: '#FAFAFA', fg: '#202124' }, // QTY
        { bg: '#FAFAFA', fg: '#202124' }, // LINE
        { bg: ADJUST_START_EDIT_BG, fg: isDelayed ? '#D93025' : '#202124' }, // START
        { bg: '#FAFAFA', fg: '#202124' }, // END
        {
          bg: isDelayed ? '#FCE8E6' : (hasTip ? '#E8F0FE' : '#FAFAFA'),
          fg: isDelayed ? '#D93025' : (hasTip ? '#1967D2' : '#202124'),
        }, // STATUS
      ];
      for (var fc = 0; fc < fixedStyles.length; fc++) {
        rowBg.push(fixedStyles[fc].bg);
        rowFg.push(fixedStyles[fc].fg);
      }

      if (isDelayed || hasTip) {
        delayNotes.push({ row: sheetRow, note: o.statusMessage });
      }

      for (var gc = 0; gc < slots.length; gc++) {
        rowVals.push('');
        rowBg.push(nightFlags[gc] ? ADJUST_NIGHT_BG : '#FFFFFF');
        rowFg.push('#202124');
      }

      fillAdjustTimelineArrays_(rowVals, rowBg, rowFg, startMarkers, sheetRow, slots, o);
    }

    values.push(rowVals);
    backgrounds.push(rowBg);
    fontColors.push(rowFg);
  }

  var fullRange = sheet.getRange(1, 1, numRows, numCols);
  fullRange.setValues(values);
  fullRange.setBackgrounds(backgrounds);
  fullRange.setFontColors(fontColors);

  sheet.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setWrap(true);

  for (var hr = 0; hr < rows.length; hr++) {
    if (rows[hr].type === 'header') {
      sheet.getRange(hr + 2, 1, 1, numCols).setFontWeight('bold');
    }
  }

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(ADJUST_FIXED_COLS);

  sheet.setColumnWidth(ADJUST_COL.ID, 90);
  sheet.setColumnWidth(ADJUST_COL.PRODUCT, 150);
  sheet.setColumnWidth(ADJUST_COL.PAINT, 90);
  sheet.setColumnWidth(ADJUST_COL.COLOR, 70);
  sheet.setColumnWidth(ADJUST_COL.QTY, 50);
  sheet.setColumnWidth(ADJUST_COL.LINE, 70);
  sheet.setColumnWidth(ADJUST_COL.START, 100);
  sheet.setColumnWidth(ADJUST_COL.END, 100);
  sheet.setColumnWidth(ADJUST_COL.STATUS, 320);
  for (var w = ADJUST_FIXED_COLS + 1; w <= numCols; w++) {
    sheet.setColumnWidth(w, 44);
  }

  // 計画開始・完了予定の日時形式を列単位で適用
  if (numRows > 1) {
    sheet.getRange(2, ADJUST_COL.START, numRows - 1, 1).setNumberFormat(DATETIME_FORMAT);
    sheet.getRange(2, ADJUST_COL.END, numRows - 1, 1).setNumberFormat(DATETIME_FORMAT);
    sheet.getRange(2, ADJUST_COL.STATUS, numRows - 1, 1).setWrap(true);
  }

  // 調整された受注の計画開始セルへ理由ノート
  for (var dn = 0; dn < delayNotes.length; dn++) {
    sheet.getRange(delayNotes[dn].row, ADJUST_COL.START).setNote(delayNotes[dn].note);
  }

  // 時間軸: 細い縦横罫線 + 左詰め
  if (slots.length > 0) {
    var trackRange = sheet.getRange(1, ADJUST_FIXED_COLS + 1, numRows, slots.length);
    trackRange
      .setBorder(
        true, true, true, true, true, true,
        GANTT_GRID_BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID
      )
      .setHorizontalAlignment('left')
      .setFontSize(8);
    sheet.getRange(1, ADJUST_FIXED_COLS + 1, 1, slots.length)
      .setHorizontalAlignment('center');
  }

  for (var m = 0; m < startMarkers.length; m++) {
    var marker = startMarkers[m];
    var cell = sheet.getRange(marker.row, marker.col);
    cell.setBorder(
      null, true, null, null, null, null,
      GANTT_START_BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID_THICK
    );
    if (marker.note) cell.setNote(marker.note);
  }

  sheet.getRange(1, ADJUST_COL.START).setNote(
    '編集可: 計画開始時刻を変更後、「調整をプレビュー」で左詰めを確認し、「調整を適用」で受注入力へ反映'
  );
}

/**
 * 工程バーを配列へ描画し、開始マーカーを収集
 * @param {Array} rowVals
 * @param {Array} rowBg
 * @param {Array} rowFg
 * @param {Array} startMarkers
 * @param {number} sheetRow
 * @param {Date[]} slots
 * @param {Object} order
 */
function fillAdjustTimelineArrays_(rowVals, rowBg, rowFg, startMarkers, sheetRow, slots, order) {
  var timeline = order.timeline || [];
  for (var t = 0; t < timeline.length; t++) {
    var step = timeline[t];
    var colors = GANTT_STEP_COLORS[step.name] || { bg: '#E8EAED', fg: '#3C4043' };
    var worker = getGanttStepWorker_(order.line, step.name, step.equipment);
    var workerLabel = worker.equipmentManaged
      ? (step.equipment || '乾燥炉') + '（炉管理）'
      : (worker.mention || worker.name);
    var note = [
      '受注No: ' + order.id,
      '製品: ' + order.product,
      '塗装: ' + order.paintType,
      '色: ' + (order.color || '-'),
      '工程: ' + step.name,
      '時間: ' + formatAdjustDateTime_(step.start) + ' 〜 ' + formatAdjustDateTime_(step.end),
      '担当: ' + workerLabel,
    ].join('\n');

    var startMs = step.start.getTime();
    var endMs = step.end.getTime();
    var firstCol = -1;
    var lastCol = -1;
    for (var i = 0; i < slots.length; i++) {
      var slotStart = slots[i].getTime();
      var slotEnd = slotStart + ADJUST_HOUR_MS;
      if (startMs < slotEnd && endMs > slotStart) {
        if (firstCol < 0) firstCol = i;
        lastCol = i;
      }
    }
    if (firstCol < 0) continue;

    var short = ADJUST_STEP_SHORT[step.name] || step.name;
    for (var col = firstCol; col <= lastCol; col++) {
      var idx = ADJUST_FIXED_COLS + col;
      rowBg[idx] = colors.bg;
      rowFg[idx] = colors.fg;
      if (col === firstCol) {
        rowVals[idx] = short;
        startMarkers.push({
          row: sheetRow,
          col: ADJUST_FIXED_COLS + 1 + col,
          note: note,
        });
      }
    }
  }
}

/**
 * 秒・ミリ秒を切り捨てて分単位に丸める（計画開始時刻の入力ゆらぎ対策）
 * @param {Date|null} d
 * @returns {Date|null}
 */
function roundToMinute_(d) {
  if (!d || isNaN(d.getTime())) return d;
  var r = new Date(d.getTime());
  r.setSeconds(0, 0);
  return r;
}

/**
 * @param {Date} slotStart
 * @returns {boolean}
 */
function isAdjustNightSlot_(slotStart) {
  var h = slotStart.getHours();
  return h >= WORK_END_H || h < WORK_START_H;
}

/**
 * @param {Date} d
 * @returns {string}
 */
function formatAdjustHourLabel_(d) {
  return (d.getMonth() + 1) + '/' + d.getDate() + ' ' +
    ('0' + d.getHours()).slice(-2);
}

/**
 * @param {Date} d
 * @returns {string}
 */
function formatAdjustDateTime_(d) {
  return (d.getMonth() + 1) + '/' + d.getDate() + ' ' +
    ('0' + d.getHours()).slice(-2) + ':' +
    ('0' + d.getMinutes()).slice(-2);
}
