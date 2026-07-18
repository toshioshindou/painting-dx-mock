/**
 * 工程ガントチャート（シート描画）
 * 受注入力シートの計算済み工程日時を読み取り、「工程ガント」シートに可視化
 */

var GANTT_STEP_ORDER = {
  '前処理': 0,
  'マスキング': 1,
  '塗装': 2,
  '焼付乾燥': 3,
  '検査梱包': 4,
};

var GANTT_STEP_COLS = [
  { name: '前処理', startCol: 'PREP_S', endCol: 'PREP_E' },
  { name: 'マスキング', startCol: 'MASK_S', endCol: 'MASK_E' },
  { name: '塗装', startCol: 'PAINT_S', endCol: 'PAINT_E' },
  { name: '焼付乾燥', startCol: 'DRY_S', endCol: 'DRY_E' },
  { name: '検査梱包', startCol: 'INSPECT_S', endCol: 'INSPECT_E' },
];

var GANTT_STEP_SHORT = {
  '前処理': '前処',
  'マスキング': 'マス',
  '塗装': '塗装',
  '焼付乾燥': '焼付',
  '検査梱包': '検査',
};

var GANTT_NIGHT_BG = '#F1F3F4';
var GANTT_HOUR_MS = 3600000;

/**
 * 工程ガントを再描画する（アラート・アクティブ切替なし）
 * @returns {{ok:boolean, message?:string, sheet?:GoogleAppsScript.Spreadsheet.Sheet}}
 */
function refreshGanttSheetQuiet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var model = buildGanttModel_();
  var gantt = getOrCreateSheet_(ss, SHEET_GANTT);

  gantt.clear();

  if (!model.ok) {
    var message = model.message || '表示できる工程がありません。';
    gantt.getRange(1, 1).setValue(message);
    gantt.setColumnWidth(1, 480);
    return { ok: false, message: message, sheet: gantt };
  }

  renderGanttToSheet_(gantt, model);
  return { ok: true, sheet: gantt };
}

/**
 * メニュー「工程管理 → 工程ガントチャート」
 * 「工程ガント」シートを再描画してアクティブにする
 */
function refreshGanttSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var result = refreshGanttSheetQuiet_();

  if (!result.ok) {
    if (result.sheet) ss.setActiveSheet(result.sheet);
    ui.alert(result.message || '表示できる工程がありません。');
    return;
  }

  ss.setActiveSheet(result.sheet);
}

/**
 * セル値を Date に変換（不正なら null）
 * @param {*} v
 * @returns {Date|null}
 */
function toDateOrNull_(v) {
  if (!v) return null;
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

/**
 * 担当者マスタのライン順を返す
 * @returns {string[]}
 */
function listLinesInOrder_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONTACT);
  if (!sheet || sheet.getLastRow() < 2) {
    return Object.keys(LINE_MARKER_STYLES);
  }
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  var lines = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) lines.push(String(values[i][0]));
  }
  return lines.length ? lines : Object.keys(LINE_MARKER_STYLES);
}

/**
 * 工程担当者（炉は equipmentManaged）
 * @param {string} line
 * @param {string} stepName
 * @param {string} equipment
 * @returns {{name:string, mention:string, equipmentManaged?:boolean, label?:string}}
 */
function getGanttStepWorker_(line, stepName, equipment) {
  if (stepName.indexOf('乾燥') !== -1) {
    return { equipmentManaged: true, label: '炉管理', name: equipment || '乾燥炉', mention: '' };
  }
  var lc = getLineContact(line);
  var w = lc.team && lc.team[stepName];
  if (w) return { name: w.name, mention: w.mention };
  return { name: lc.name, mention: lc.mention };
}

/**
 * 受注行からガント用 timeline を組み立て
 * @param {Array} row シート1行分（0-based）
 * @returns {{id:string, product:string, paintType:string, color:string, line:string, timeline:Array}|null}
 */
function buildOrderTimelineFromRow_(row) {
  var status = row[ORDER_COL.STATUS - 1];
  if (status !== STATUS_DONE) return null;

  var product = row[ORDER_COL.PRODUCT - 1];
  var paintType = row[ORDER_COL.PAINT - 1];
  var line = row[ORDER_COL.LINE - 1];
  if (!product || !paintType || !line) return null;

  var master = findMaster(product, paintType);
  var timeline = [];

  for (var i = 0; i < GANTT_STEP_COLS.length; i++) {
    var def = GANTT_STEP_COLS[i];
    var start = toDateOrNull_(row[ORDER_COL[def.startCol] - 1]);
    var end = toDateOrNull_(row[ORDER_COL[def.endCol] - 1]);
    if (!start || !end) continue;

    var equipment = '';
    if (master && master.steps) {
      for (var s = 0; s < master.steps.length; s++) {
        if (master.steps[s].name === def.name) {
          equipment = master.steps[s].equipment || '';
          break;
        }
      }
    }
    if (!equipment && def.name.indexOf('乾燥') !== -1) {
      equipment = '乾燥炉';
    }

    timeline.push({
      name: def.name,
      start: start,
      end: end,
      durationH: (end.getTime() - start.getTime()) / GANTT_HOUR_MS,
      equipment: equipment,
    });
  }

  if (timeline.length === 0) return null;

  return {
    id: String(row[ORDER_COL.ID - 1] || ''),
    product: product,
    paintType: paintType,
    color: row[ORDER_COL.COLOR - 1] || '',
    line: String(line),
    timeline: timeline,
  };
}

/**
 * ガント描画用モデルを組み立て
 * @returns {{ok:boolean, message?:string, minTime?:Date, maxTime?:Date, slots?:Date[], rows?:Array, orderCount?:number}}
 */
function buildGanttModel_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) {
    return { ok: false, message: 'シート「' + SHEET_ORDER + '」がありません。' };
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { ok: false, message: '受注がありません。先に受注を追加して再計算してください。' };
  }

  var values = sheet.getRange(2, 1, lastRow - 1, ORDER_HEADERS.length).getValues();
  var orders = [];
  for (var i = 0; i < values.length; i++) {
    var built = buildOrderTimelineFromRow_(values[i]);
    if (built) orders.push(built);
  }

  if (orders.length === 0) {
    return {
      ok: false,
      message: '計算済みの工程日時がありません。工程管理 → 受注を再計算 を実行してください。',
    };
  }

  var rowMap = {};
  var minTime = null;
  var maxTime = null;

  for (var o = 0; o < orders.length; o++) {
    var order = orders[o];
    for (var t = 0; t < order.timeline.length; t++) {
      var step = order.timeline[t];
      var worker = getGanttStepWorker_(order.line, step.name, step.equipment);
      var rowKey;
      var label;
      var sublabel;
      var stepOrder;
      var isFurnace;

      if (worker.equipmentManaged) {
        rowKey = order.line + '::eq::' + (step.equipment || '乾燥炉');
        label = step.equipment || '乾燥炉';
        sublabel = '炉管理';
        stepOrder = GANTT_STEP_ORDER[step.name] != null ? GANTT_STEP_ORDER[step.name] : 3;
        isFurnace = true;
      } else {
        rowKey = order.line + '::' + worker.name;
        label = worker.name;
        sublabel = worker.mention || '';
        stepOrder = GANTT_STEP_ORDER[step.name] != null ? GANTT_STEP_ORDER[step.name] : 99;
        isFurnace = false;
      }

      if (!rowMap[rowKey]) {
        rowMap[rowKey] = {
          line: order.line,
          label: label,
          sublabel: sublabel,
          stepOrder: stepOrder,
          isFurnace: isFurnace,
          tasks: [],
        };
      }

      rowMap[rowKey].tasks.push({
        start: step.start,
        end: step.end,
        durationH: step.durationH,
        stepName: step.name,
        equipment: step.equipment || '',
        orderId: order.id,
        product: order.product,
        paintType: order.paintType,
        color: order.color,
        line: order.line,
        workerLabel: worker.equipmentManaged ? '(炉管理)' : (worker.mention || worker.name),
      });

      if (!minTime || step.start < minTime) minTime = new Date(step.start.getTime());
      if (!maxTime || step.end > maxTime) maxTime = new Date(step.end.getTime());
    }
  }

  minTime.setMinutes(0, 0, 0);
  maxTime.setHours(maxTime.getHours() + 1, 0, 0, 0);

  var slots = [];
  for (var cursor = new Date(minTime.getTime()); cursor < maxTime; cursor = new Date(cursor.getTime() + GANTT_HOUR_MS)) {
    slots.push(new Date(cursor.getTime()));
  }

  var lineOrder = listLinesInOrder_();
  var rows = [];

  for (var li = 0; li < lineOrder.length; li++) {
    var line = lineOrder[li];
    var lineRows = [];
    var keys = Object.keys(rowMap);
    for (var k = 0; k < keys.length; k++) {
      if (rowMap[keys[k]].line === line) {
        lineRows.push(rowMap[keys[k]]);
      }
    }
    if (lineRows.length === 0) continue;

    lineRows.sort(function (a, b) {
      if (a.stepOrder !== b.stepOrder) return a.stepOrder - b.stepOrder;
      return String(a.label).localeCompare(String(b.label), 'ja');
    });

    rows.push({ type: 'header', line: line });
    for (var r = 0; r < lineRows.length; r++) {
      rows.push({
        type: 'resource',
        line: lineRows[r].line,
        label: lineRows[r].label,
        sublabel: lineRows[r].sublabel,
        isFurnace: lineRows[r].isFurnace,
        tasks: lineRows[r].tasks,
      });
    }
  }

  var known = {};
  for (var x = 0; x < lineOrder.length; x++) known[lineOrder[x]] = true;
  var leftoverKeys = Object.keys(rowMap);
  var leftoverLines = {};
  for (var y = 0; y < leftoverKeys.length; y++) {
    var ln = rowMap[leftoverKeys[y]].line;
    if (!known[ln]) leftoverLines[ln] = true;
  }
  var extraLines = Object.keys(leftoverLines).sort();
  for (var e = 0; e < extraLines.length; e++) {
    var eline = extraLines[e];
    var erows = [];
    for (var z = 0; z < leftoverKeys.length; z++) {
      if (rowMap[leftoverKeys[z]].line === eline) erows.push(rowMap[leftoverKeys[z]]);
    }
    erows.sort(function (a, b) {
      if (a.stepOrder !== b.stepOrder) return a.stepOrder - b.stepOrder;
      return String(a.label).localeCompare(String(b.label), 'ja');
    });
    rows.push({ type: 'header', line: eline });
    for (var er = 0; er < erows.length; er++) {
      rows.push({
        type: 'resource',
        line: erows[er].line,
        label: erows[er].label,
        sublabel: erows[er].sublabel,
        isFurnace: erows[er].isFurnace,
        tasks: erows[er].tasks,
      });
    }
  }

  return {
    ok: true,
    minTime: minTime,
    maxTime: maxTime,
    slots: slots,
    rows: rows,
    orderCount: orders.length,
  };
}

/**
 * 時間スロットが夜間帯か（18:00〜翌9:00）
 * @param {Date} slotStart
 * @returns {boolean}
 */
function isGanttNightSlot_(slotStart) {
  var h = slotStart.getHours();
  return h >= WORK_END_H || h < WORK_START_H;
}

/**
 * 軸ラベル（例: 7/18 09）
 * @param {Date} d
 * @returns {string}
 */
function formatGanttHourLabel_(d) {
  return (d.getMonth() + 1) + '/' + d.getDate() + ' ' +
    ('0' + d.getHours()).slice(-2);
}

/**
 * 日時表示（ノート用）
 * @param {Date} d
 * @returns {string}
 */
function formatGanttDateTime_(d) {
  return (d.getMonth() + 1) + '/' + d.getDate() + ' ' +
    ('0' + d.getHours()).slice(-2) + ':' +
    ('0' + d.getMinutes()).slice(-2);
}

/**
 * 工程バーの表示テキスト
 * @param {Object} task
 * @returns {string}
 */
function ganttBarLabel_(task) {
  var short = GANTT_STEP_SHORT[task.stepName] || task.stepName;
  var base = task.orderId ? (short + ' ' + task.orderId) : short;
  if (task.done) return '✓ ' + base;
  return base;
}

/**
 * セルノート（ツールチップ相当）
 * @param {Object} task
 * @returns {string}
 */
function ganttTaskNote_(task) {
  var lines = [
    '受注No: ' + (task.orderId || '-'),
    '製品: ' + (task.product || '-'),
    '塗装: ' + (task.paintType || '-'),
    '色: ' + (task.color || '-'),
    '工程: ' + task.stepName,
    '時間: ' + formatGanttDateTime_(task.start) + ' 〜 ' + formatGanttDateTime_(task.end),
    '担当: ' + (task.workerLabel || '-'),
  ];
  if (task.done && task.doneAt) {
    var at = task.doneAt instanceof Date ? formatGanttDateTime_(task.doneAt) : String(task.doneAt);
    lines.push('完了: ' + at + '（LINE）');
  }
  return lines.join('\n');
}

/**
 * モデルをシートへ描画（配列一括書き込み）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} gantt
 * @param {{slots:Date[], rows:Array, orderCount:number}} model
 */
function renderGanttToSheet_(gantt, model) {
  var slots = model.slots;
  var rows = model.rows;
  var numCols = 1 + slots.length;
  var numRows = 1 + rows.length;
  var nightFlags = [];
  for (var ns = 0; ns < slots.length; ns++) {
    nightFlags.push(isGanttNightSlot_(slots[ns]));
  }

  var values = [];
  var backgrounds = [];
  var fontColors = [];
  var startMarkers = []; // {row, col, note} シート座標（1-based）
  var doneMap = typeof loadDoneCompletionMap_ === 'function' ? loadDoneCompletionMap_() : {};

  // ヘッダー行
  var headerVals = ['リソース'];
  var headerBg = ['#E8F0FE'];
  var headerFg = ['#202124'];
  for (var s = 0; s < slots.length; s++) {
    headerVals.push(formatGanttHourLabel_(slots[s]));
    headerBg.push(nightFlags[s] ? GANTT_NIGHT_BG : '#E8F0FE');
    headerFg.push('#202124');
  }
  values.push(headerVals);
  backgrounds.push(headerBg);
  fontColors.push(headerFg);

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var rowVals = [];
    var rowBg = [];
    var rowFg = [];
    var sheetRow = i + 2;

    if (row.type === 'header') {
      var lineStyle = LINE_MARKER_STYLES[row.line] || { bg: '#E8EAED', fg: '#3C4043' };
      rowVals.push('■ ' + row.line);
      rowBg.push(lineStyle.bg);
      rowFg.push(lineStyle.fg);
      for (var hc = 0; hc < slots.length; hc++) {
        rowVals.push('');
        rowBg.push(lineStyle.bg);
        rowFg.push(lineStyle.fg);
      }
    } else {
      var label = row.label + (row.sublabel ? '（' + row.sublabel + '）' : '');
      rowVals.push(label);
      rowBg.push(row.isFurnace ? '#F8F9FA' : '#FFFFFF');
      rowFg.push('#202124');
      for (var c = 0; c < slots.length; c++) {
        rowVals.push('');
        rowBg.push(nightFlags[c] ? GANTT_NIGHT_BG : '#FFFFFF');
        rowFg.push('#202124');
      }
      fillGanttTaskArrays_(rowVals, rowBg, rowFg, startMarkers, sheetRow, slots, row.tasks || [], doneMap);
    }

    values.push(rowVals);
    backgrounds.push(rowBg);
    fontColors.push(rowFg);
  }

  var fullRange = gantt.getRange(1, 1, numRows, numCols);
  fullRange.setValues(values);
  fullRange.setBackgrounds(backgrounds);
  fullRange.setFontColors(fontColors);

  gantt.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setWrap(true);

  // ライン見出し行を太字
  for (var hr = 0; hr < rows.length; hr++) {
    if (rows[hr].type === 'header') {
      gantt.getRange(hr + 2, 1, 1, numCols).setFontWeight('bold');
    }
  }

  gantt.setFrozenRows(1);
  gantt.setFrozenColumns(1);
  gantt.setColumnWidth(1, 160);
  for (var w = 2; w <= numCols; w++) {
    gantt.setColumnWidth(w, 44);
  }

  // 時間軸: 細い縦横罫線 + 左詰め + フォントサイズ
  if (slots.length > 0) {
    var trackRange = gantt.getRange(1, 2, numRows, slots.length);
    trackRange
      .setBorder(
        true, true, true, true, true, true,
        GANTT_GRID_BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID
      )
      .setHorizontalAlignment('left')
      .setFontSize(8);
    // ヘッダー時間軸は中央のまま
    gantt.getRange(1, 2, 1, slots.length).setHorizontalAlignment('center');
  }

  // 工程開始セルのみ太い左縦線 + ノート
  for (var m = 0; m < startMarkers.length; m++) {
    var marker = startMarkers[m];
    var cell = gantt.getRange(marker.row, marker.col);
    cell.setBorder(
      null, true, null, null, null, null,
      GANTT_START_BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID_THICK
    );
    if (marker.note) cell.setNote(marker.note);
  }

  gantt.getRange(1, 1).setNote(
    '更新: 工程管理 → 工程ガントチャート\n受注数: ' + model.orderCount +
    '\n時間軸: 1時間刻み / 夜間 ' + WORK_END_H + ':00〜翌' + WORK_START_H + ':00'
  );
}

/**
 * タスクを values/backgrounds/fontColors 配列へ描画し、開始マーカーを収集
 * @param {Array} rowVals 行の値配列（col0=リソース）
 * @param {Array} rowBg
 * @param {Array} rowFg
 * @param {Array} startMarkers
 * @param {number} sheetRow
 * @param {Date[]} slots
 * @param {Array} tasks
 * @param {Object.<string, {at:*, userId:string}>} [doneMap]
 */
function fillGanttTaskArrays_(rowVals, rowBg, rowFg, startMarkers, sheetRow, slots, tasks, doneMap) {
  doneMap = doneMap || {};
  for (var ti = 0; ti < tasks.length; ti++) {
    var task = tasks[ti];
    var doneInfo = doneMap[String(task.orderId) + '::' + String(task.stepName)];
    if (doneInfo) {
      task.done = true;
      task.doneAt = doneInfo.at || null;
    }
    var colors = task.done
      ? { bg: '#B7E1CD', fg: '#137333' }
      : (GANTT_STEP_COLORS[task.stepName] || { bg: '#E8EAED', fg: '#3C4043' });
    var startMs = task.start.getTime();
    var endMs = task.end.getTime();
    var firstCol = -1;
    var lastCol = -1;

    for (var i = 0; i < slots.length; i++) {
      var slotStart = slots[i].getTime();
      var slotEnd = slotStart + GANTT_HOUR_MS;
      if (startMs < slotEnd && endMs > slotStart) {
        if (firstCol < 0) firstCol = i;
        lastCol = i;
      }
    }
    if (firstCol < 0) continue;

    for (var col = firstCol; col <= lastCol; col++) {
      var idx = col + 1; // values 配列内（0=リソース）
      rowBg[idx] = colors.bg;
      rowFg[idx] = colors.fg;
      if (col === firstCol) {
        rowVals[idx] = ganttBarLabel_(task);
        startMarkers.push({
          row: sheetRow,
          col: col + 2,
          note: ganttTaskNote_(task),
        });
      }
    }
  }
}
