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
 * メニュー「工程管理 → 工程ガントチャート」
 * 「工程ガント」シートを再描画してアクティブにする
 */
function refreshGanttSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var model = buildGanttModel_();
  var gantt = getOrCreateSheet_(ss, SHEET_GANTT);

  gantt.clear();

  if (!model.ok) {
    gantt.getRange(1, 1).setValue(model.message || '表示できる工程がありません。');
    gantt.setColumnWidth(1, 480);
    ss.setActiveSheet(gantt);
    ui.alert(model.message || '表示できる工程がありません。');
    return;
  }

  renderGanttToSheet_(gantt, model);
  ss.setActiveSheet(gantt);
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
  if (task.orderId) return short + ' ' + task.orderId;
  return short;
}

/**
 * セルノート（ツールチップ相当）
 * @param {Object} task
 * @returns {string}
 */
function ganttTaskNote_(task) {
  return [
    '受注No: ' + (task.orderId || '-'),
    '製品: ' + (task.product || '-'),
    '塗装: ' + (task.paintType || '-'),
    '色: ' + (task.color || '-'),
    '工程: ' + task.stepName,
    '時間: ' + formatGanttDateTime_(task.start) + ' 〜 ' + formatGanttDateTime_(task.end),
    '担当: ' + (task.workerLabel || '-'),
  ].join('\n');
}

/**
 * モデルをシートへ描画
 * @param {GoogleAppsScript.Spreadsheet.Sheet} gantt
 * @param {{slots:Date[], rows:Array, orderCount:number}} model
 */
function renderGanttToSheet_(gantt, model) {
  var slots = model.slots;
  var rows = model.rows;
  var numCols = 1 + slots.length;
  var numRows = 1 + rows.length;

  var header = ['リソース'];
  for (var s = 0; s < slots.length; s++) {
    header.push(formatGanttHourLabel_(slots[s]));
  }

  var values = [header];
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var label;
    if (row.type === 'header') {
      label = '■ ' + row.line;
    } else {
      label = row.label + (row.sublabel ? '（' + row.sublabel + '）' : '');
    }
    var lineVals = [label];
    for (var c = 0; c < slots.length; c++) lineVals.push('');
    values.push(lineVals);
  }

  gantt.getRange(1, 1, numRows, numCols).setValues(values);
  gantt.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground('#E8F0FE')
    .setHorizontalAlignment('center')
    .setWrap(true);

  gantt.setFrozenRows(1);
  gantt.setFrozenColumns(1);
  gantt.setColumnWidth(1, 160);
  for (var w = 2; w <= numCols; w++) {
    gantt.setColumnWidth(w, 44);
  }

  // 夜間帯のヘッダー＋データ列をグレーに
  for (var ns = 0; ns < slots.length; ns++) {
    if (!isGanttNightSlot_(slots[ns])) continue;
    gantt.getRange(1, ns + 2, numRows, 1).setBackground(GANTT_NIGHT_BG);
  }

  for (var r = 0; r < rows.length; r++) {
    var sheetRow = r + 2;
    var gRow = rows[r];

    if (gRow.type === 'header') {
      var lineStyle = LINE_MARKER_STYLES[gRow.line] || { bg: '#E8EAED', fg: '#3C4043' };
      gantt.getRange(sheetRow, 1, 1, numCols)
        .setBackground(lineStyle.bg)
        .setFontColor(lineStyle.fg)
        .setFontWeight('bold');
      continue;
    }

    gantt.getRange(sheetRow, 1)
      .setBackground(gRow.isFurnace ? '#F8F9FA' : '#FFFFFF')
      .setFontWeight('normal');

    var tasks = gRow.tasks || [];
    for (var ti = 0; ti < tasks.length; ti++) {
      paintGanttTask_(gantt, sheetRow, slots, tasks[ti]);
    }
  }

  gantt.getRange(1, 1).setNote(
    '更新: 工程管理 → 工程ガントチャート\n受注数: ' + model.orderCount +
    '\n時間軸: 1時間刻み / 夜間 ' + WORK_END_H + ':00〜翌' + WORK_START_H + ':00'
  );
}

/**
 * 1タスクを時間セルに塗りつぶす
 * @param {GoogleAppsScript.Spreadsheet.Sheet} gantt
 * @param {number} sheetRow
 * @param {Date[]} slots
 * @param {Object} task
 */
function paintGanttTask_(gantt, sheetRow, slots, task) {
  var colors = GANTT_STEP_COLORS[task.stepName] || { bg: '#E8EAED', fg: '#3C4043' };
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

  if (firstCol < 0) return;

  var note = ganttTaskNote_(task);
  for (var col = firstCol; col <= lastCol; col++) {
    var cell = gantt.getRange(sheetRow, col + 2);
    cell.setBackground(colors.bg);
    cell.setFontColor(colors.fg);
    cell.setFontSize(8);
    cell.setHorizontalAlignment('center');
    cell.setNote(note);
    if (col === firstCol) {
      cell.setValue(ganttBarLabel_(task));
    }
  }
}
