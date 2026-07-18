/**
 * LINE Messaging API — 当日予定の連絡とワンタップ完了
 * 個人テスト向け（署名検証なし）。本番では中継サーバー必須。
 */

var LINE_PUSH_URL_ = 'https://api.line.me/v2/bot/message/push';
var LINE_REPLY_URL_ = 'https://api.line.me/v2/bot/message/reply';
var LINE_MESSAGES_PER_PUSH_ = 5;

var LINE_STEP_ALIASES_ = {
  '前処理': '前処理',
  '前処': '前処理',
  'マスキング': 'マスキング',
  'マス': 'マスキング',
  '塗装': '塗装',
  '焼付乾燥': '焼付乾燥',
  '焼付': '焼付乾燥',
  '検査梱包': '検査梱包',
  '検査': '検査梱包',
};

/**
 * メニュー「LINE接続設定」
 */
function configureLineConnection() {
  var ui = SpreadsheetApp.getUi();
  if (!isGanttSheetActive_()) {
    ui.alert('この操作は「' + SHEET_GANTT + '」シートを開いているときだけ利用できます。');
    return;
  }
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var tokenRes = ui.prompt(
    'LINE接続設定',
    'Channel Access Token を入力（空欄でスキップ）\n現在: ' + maskSecret_(props.getProperty(PROP_LINE_CHANNEL_ACCESS_TOKEN)),
    ui.ButtonSet.OK_CANCEL
  );
  if (tokenRes.getSelectedButton() !== ui.Button.OK) return;
  var token = String(tokenRes.getResponseText() || '').trim();
  if (token) {
    props.setProperty(PROP_LINE_CHANNEL_ACCESS_TOKEN, token);
  }

  props.setProperty(PROP_LINE_SPREADSHEET_ID, ss.getId());

  ensureDoneLogSheet_(ss);

  var lines = listLinesInOrder_();
  var status = [];
  for (var i = 0; i < lines.length; i++) {
    var key = PROP_LINE_TARGET_PREFIX + lines[i];
    var uid = props.getProperty(key);
    if (!uid) {
      status.push(lines[i] + ': 未登録');
      continue;
    }
    var displayName = props.getProperty(PROP_LINE_TARGET_NAME_PREFIX + lines[i]);
    var uidShort = String(uid).slice(0, 8) + '…';
    if (displayName) {
      status.push(lines[i] + ': ' + displayName + '（' + uidShort + '）');
    } else {
      status.push(lines[i] + ': ' + uidShort);
    }
  }

  ui.alert(
    'LINE接続設定を保存しました',
    'スプレッドシートIDを登録しました。\n' +
    '送信先: 友だち追加後、LINEで「登録 Aライン」などと送ってください。\n\n' +
    status.join('\n') +
    '\n\n※ Webアプリをデプロイし、Webhook URL を LINE Developers に設定してください。',
    ui.ButtonSet.OK
  );
}

/**
 * メニュー「本日の予定をLINE連絡」
 */
function notifyTodayScheduleViaLine() {
  var ui = SpreadsheetApp.getUi();
  if (!isGanttSheetActive_()) {
    ui.alert('この操作は「' + SHEET_GANTT + '」シートを開いているときだけ利用できます。');
    return;
  }
  var token = getLineChannelAccessToken_();
  if (!token) {
    ui.alert('Channel Access Token が未設定です。「LINE接続設定」を実行してください。');
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty(PROP_LINE_SPREADSHEET_ID, ss.getId());
  ensureDoneLogSheet_(ss);

  var tasksByLine = collectTodayTasksByLine_();
  var lineNames = Object.keys(tasksByLine);
  if (lineNames.length === 0) {
    ui.alert('本日に重なる工程がありません。受注を再計算し、工程ガントを更新してください。');
    return;
  }

  var props = PropertiesService.getScriptProperties();
  var todayKey = formatDateYmd_(new Date());
  var lastPush = props.getProperty(PROP_LINE_LAST_PUSH_DATE);
  if (lastPush === todayKey) {
    var again = ui.alert(
      '再送確認',
      '本日すでに LINE 連絡済みです。もう一度送りますか？',
      ui.ButtonSet.YES_NO
    );
    if (again !== ui.Button.YES) return;
  }

  var doneMap = loadDoneCompletionMap_();
  var results = [];
  var sentLines = 0;

  for (var i = 0; i < lineNames.length; i++) {
    var line = lineNames[i];
    var target = props.getProperty(PROP_LINE_TARGET_PREFIX + line);
    if (!target) {
      results.push(line + ': 送信先未登録（「登録 ' + line + '」をLINEで送信）');
      continue;
    }
    var tasks = tasksByLine[line];
    var pending = [];
    for (var t = 0; t < tasks.length; t++) {
      if (!doneMap[doneKey_(tasks[t].orderId, tasks[t].stepName)]) {
        pending.push(tasks[t]);
      }
    }
    try {
      pushLineDaySchedule_(token, target, line, tasks, pending);
      results.push(line + ': 送信OK（' + pending.length + ' 件の完了ボタン / 全 ' + tasks.length + ' 工程）');
      sentLines++;
    } catch (e) {
      results.push(line + ': 失敗 — ' + (e.message || String(e)));
    }
  }

  if (sentLines > 0) {
    props.setProperty(PROP_LINE_LAST_PUSH_DATE, todayKey);
  }

  ui.alert('LINE連絡結果', results.join('\n'), ui.ButtonSet.OK);
}

/**
 * LINE Webhook（個人テスト・署名検証なし）
 * @param {GoogleAppsScript.Events.DoPost} e
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '';
    if (!raw) {
      return ContentService.createTextOutput('ok');
    }
    var body = JSON.parse(raw);
    var events = body.events || [];
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      for (var i = 0; i < events.length; i++) {
        handleLineWebhookEvent_(events[i]);
      }
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    Logger.log('doPost error: ' + (err.message || String(err)));
  }
  return ContentService.createTextOutput('ok');
}

/**
 * Webhook 疎通確認用
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function doGet() {
  return ContentService.createTextOutput('painting-dx-mock LINE webhook');
}

/**
 * @param {Object} event
 */
function handleLineWebhookEvent_(event) {
  if (!event || !event.type) return;
  var source = event.source || {};
  var userId = source.userId || '';
  var replyToken = event.replyToken || '';

  if (event.type === 'follow' && userId) {
    if (replyToken) {
      lineReply_(replyToken, [
        { type: 'text', text: '友だち追加ありがとうございます。\n「登録 Aライン」のように送ると、そのラインの当日予定をこのトークへ送ります。' },
      ]);
    }
    return;
  }

  if (event.type === 'postback') {
    var data = (event.postback && event.postback.data) || '';
    handleDonePostback_(userId, replyToken, data, event.webhookEventId || event.timestamp || '');
    return;
  }

  if (event.type === 'message' && event.message && event.message.type === 'text') {
    var text = String(event.message.text || '').trim();
    handleLineTextMessage_(userId, replyToken, text, event.message.id || event.webhookEventId || '');
  }
}

/**
 * @param {string} userId
 * @param {string} replyToken
 * @param {string} text
 * @param {string} eventId
 */
function handleLineTextMessage_(userId, replyToken, text, eventId) {
  var reg = text.match(/^登録\s*(.+)$/);
  if (reg) {
    var lineName = String(reg[1] || '').trim();
    if (!lineName || !userId) {
      lineReply_(replyToken, [{ type: 'text', text: '使い方: 登録 Aライン' }]);
      return;
    }
    var props = PropertiesService.getScriptProperties();
    props.setProperty(PROP_LINE_TARGET_PREFIX + lineName, userId);

    var token = getLineChannelAccessToken_();
    var displayName = token ? getLineDisplayName_(token, userId) : null;
    var nameKey = PROP_LINE_TARGET_NAME_PREFIX + lineName;
    if (displayName) {
      props.setProperty(nameKey, displayName);
    } else {
      props.deleteProperty(nameKey);
    }

    var replyText = displayName
      ? (displayName + ' さんを ' + lineName + ' の送信先として登録しました。\n工程ガントで「本日の予定をLINE連絡」を実行してください。')
      : (lineName + ' の送信先として登録しました。\n工程ガントで「本日の予定をLINE連絡」を実行してください。');
    lineReply_(replyToken, [{ type: 'text', text: replyText }]);
    return;
  }

  var doneMatch = text.match(/^完了\s+(\S+)\s+(\S+)/);
  if (doneMatch) {
    var orderId = doneMatch[1];
    var step = normalizeStepName_(doneMatch[2]);
    if (!step) {
      lineReply_(replyToken, [{ type: 'text', text: '工程名が不正です。完了ボタンから報告してください。' }]);
      return;
    }
    recordDoneAndReply_(orderId, step, userId, eventId, replyToken, '');
    return;
  }

  if (replyToken) {
    lineReply_(replyToken, [
      { type: 'text', text: '予定の「✓ 完了」ボタンをタップしてください。\n送信先登録は「登録 Aライン」です。' },
    ]);
  }
}

/**
 * @param {string} userId
 * @param {string} replyToken
 * @param {string} data
 * @param {string} eventId
 */
function handleDonePostback_(userId, replyToken, data, eventId) {
  var params = parseQueryData_(data);
  var orderId = params.order || '';
  var step = normalizeStepName_(params.step || '');
  var line = params.line || '';

  if (params.action === 'undo') {
    if (!orderId || !step) {
      lineReply_(replyToken, [{ type: 'text', text: '取消データが不正です。' }]);
      return;
    }
    undoDoneAndReply_(orderId, step, replyToken);
    return;
  }

  if (params.action !== 'done') {
    lineReply_(replyToken, [{ type: 'text', text: '不明な操作です。' }]);
    return;
  }
  if (!orderId || !step) {
    lineReply_(replyToken, [{ type: 'text', text: '完了データが不正です。もう一度ボタンを押してください。' }]);
    return;
  }
  recordDoneAndReply_(orderId, step, userId, eventId, replyToken, line);
}

/**
 * メニュー「完了を取り消す」
 */
function undoDoneCompletionFromMenu() {
  var ui = SpreadsheetApp.getUi();
  if (!isGanttSheetActive_()) {
    ui.alert('この操作は「' + SHEET_GANTT + '」シートを開いているときだけ利用できます。');
    return;
  }

  var orderRes = ui.prompt('完了を取り消す', '受注No を入力（例: ORD-1001）', ui.ButtonSet.OK_CANCEL);
  if (orderRes.getSelectedButton() !== ui.Button.OK) return;
  var orderId = String(orderRes.getResponseText() || '').trim();
  if (!orderId) {
    ui.alert('受注Noを入力してください。');
    return;
  }

  var stepRes = ui.prompt(
    '完了を取り消す',
    '工程名を入力（例: マスキング / マス / 前処理）',
    ui.ButtonSet.OK_CANCEL
  );
  if (stepRes.getSelectedButton() !== ui.Button.OK) return;
  var step = normalizeStepName_(String(stepRes.getResponseText() || '').trim());
  if (!step) {
    ui.alert('工程名が不正です。');
    return;
  }

  var result = deleteDoneLogRow_(orderId, step);
  if (!result.ok) {
    ui.alert(result.message || '取消に失敗しました。');
    return;
  }
  try {
    refreshGanttSheetQuiet_();
  } catch (e) {
    Logger.log(e);
  }
  ui.alert('取消しました', orderId + ' / ' + step + ' の完了を取り消しました。', ui.ButtonSet.OK);
}

/**
 * @param {string} orderId
 * @param {string} step
 * @param {string} userId
 * @param {string} eventId
 * @param {string} replyToken
 * @param {string} lineHint
 */
function recordDoneAndReply_(orderId, step, userId, eventId, replyToken, lineHint) {
  var ss = getLineSpreadsheet_();
  if (!ss) {
    lineReply_(replyToken, [{ type: 'text', text: 'スプレッドシートに接続できません。LINE接続設定を確認してください。' }]);
    return;
  }

  ensureDoneLogSheet_(ss);
  var key = doneKey_(orderId, step);
  var existing = loadDoneCompletionMapFromSs_(ss);
  if (existing[key]) {
    lineReply_(replyToken, [
      { type: 'text', text: 'すでに完了済みです: ' + orderId + ' / ' + step },
    ]);
    return;
  }

  if (eventId && isDuplicateDoneEvent_(ss, eventId)) {
    lineReply_(replyToken, [{ type: 'text', text: 'すでに処理済みの完了です。' }]);
    return;
  }

  var line = lineHint || findOrderLine_(ss, orderId) || '';
  var token = getLineChannelAccessToken_();
  var displayName = token ? getLineDisplayName_(token, userId) : null;
  var sheet = ss.getSheetByName(SHEET_DONE_LOG);
  sheet.appendRow([
    orderId,
    step,
    new Date(),
    displayName || '',
    line,
    userId || '',
    eventId || '',
  ]);

  try {
    SpreadsheetApp.flush();
    refreshGanttAfterDone_(ss);
  } catch (e) {
    Logger.log('gantt refresh after done: ' + (e.message || String(e)));
  }

  var short = GANTT_STEP_SHORT[step] || step;
  var undoData =
    'action=undo&order=' + encodeURIComponent(orderId) +
    '&step=' + encodeURIComponent(step);
  lineReply_(replyToken, [
    {
      type: 'template',
      altText: '完了: ' + orderId + ' ' + short,
      template: {
        type: 'buttons',
        text: ('完了を記録しました: ' + orderId + ' / ' + step +
          '\n間違えた場合は「取り消す」を押してください。').slice(0, 160),
        actions: [
          {
            type: 'postback',
            label: '取り消す',
            data: undoData.slice(0, 300),
            displayText: '取消 ' + orderId + ' ' + short,
          },
        ],
      },
    },
  ]);
}

/**
 * LINE からの取消
 * @param {string} orderId
 * @param {string} step
 * @param {string} replyToken
 */
function undoDoneAndReply_(orderId, step, replyToken) {
  var result = deleteDoneLogRow_(orderId, step);
  if (!result.ok) {
    lineReply_(replyToken, [
      { type: 'text', text: result.message || 'すでに取り消されています。' },
    ]);
    return;
  }
  try {
    var ss = getLineSpreadsheet_();
    if (ss) refreshGanttAfterDone_(ss);
  } catch (e) {
    Logger.log(e);
  }
  lineReply_(replyToken, [
    { type: 'text', text: '取消しました: ' + orderId + ' / ' + step },
  ]);
}

/**
 * 受注No+工程の完了ログ行を削除
 * @param {string} orderId
 * @param {string} step
 * @returns {{ok:boolean, message?:string}}
 */
function deleteDoneLogRow_(orderId, step) {
  var ss = getLineSpreadsheet_() || SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    return { ok: false, message: 'スプレッドシートに接続できません。' };
  }
  ensureDoneLogSheet_(ss);
  var sheet = ss.getSheetByName(SHEET_DONE_LOG);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: false, message: 'すでに取り消されています（完了ログがありません）。' };
  }

  var numRows = sheet.getLastRow() - 1;
  var values = sheet.getRange(2, 1, numRows, DONE_LOG_HEADERS.length).getValues();
  var targetKey = doneKey_(orderId, step);
  for (var i = values.length - 1; i >= 0; i--) {
    var rowOrder = String(values[i][DONE_LOG_COL.ORDER_ID - 1] || '');
    var rowStep = normalizeStepName_(String(values[i][DONE_LOG_COL.STEP - 1] || ''));
    if (doneKey_(rowOrder, rowStep) === targetKey) {
      sheet.deleteRow(i + 2);
      return { ok: true };
    }
  }
  return { ok: false, message: 'すでに取り消されています: ' + orderId + ' / ' + step };
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function refreshGanttAfterDone_(ss) {
  var active = null;
  try {
    active = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    active = null;
  }
  if (active && active.getId() === ss.getId()) {
    refreshGanttSheetQuiet_();
    return;
  }
  // openById コンテキストでは getActive が別物になりうるため、ss を一時的に使えない場合はスキップ
  // バインド Web アプリでは通常 getActiveSpreadsheet が同一ブックを返す
  try {
    refreshGanttSheetQuiet_();
  } catch (err) {
    Logger.log(err);
  }
}

/**
 * 工程ガントがアクティブか
 * @returns {boolean}
 */
function isGanttSheetActive_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  return !!(sheet && sheet.getName() === SHEET_GANTT);
}

/**
 * @returns {string|null}
 */
function getLineChannelAccessToken_() {
  var t = PropertiesService.getScriptProperties().getProperty(PROP_LINE_CHANNEL_ACCESS_TOKEN);
  return t ? String(t).trim() : null;
}

/**
 * LINE Get Profile API で表示名を取得
 * @param {string} token
 * @param {string} userId
 * @returns {string|null}
 */
function getLineDisplayName_(token, userId) {
  if (!token || !userId) return null;
  try {
    var res = UrlFetchApp.fetch(
      'https://api.line.me/v2/bot/profile/' + encodeURIComponent(userId),
      {
        method: 'get',
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true,
      }
    );
    if (res.getResponseCode() >= 300) return null;
    var body = JSON.parse(res.getContentText() || '{}');
    var name = body.displayName ? String(body.displayName).trim() : '';
    return name || null;
  } catch (e) {
    Logger.log('getLineDisplayName_: ' + (e.message || String(e)));
    return null;
  }
}

/**
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet|null}
 */
function getLineSpreadsheet_() {
  var active = null;
  try {
    active = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    active = null;
  }
  if (active) return active;
  var id = PropertiesService.getScriptProperties().getProperty(PROP_LINE_SPREADSHEET_ID);
  if (id) return SpreadsheetApp.openById(id);
  return null;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensureDoneLogSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_DONE_LOG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DONE_LOG);
    applyHeaders_(sheet, DONE_LOG_HEADERS);
    hideDoneLogInternalCols_(sheet);
    return sheet;
  }
  if (sheet.getLastRow() < 1) {
    applyHeaders_(sheet, DONE_LOG_HEADERS);
    hideDoneLogInternalCols_(sheet);
    return sheet;
  }

  var headerName = String(sheet.getRange(1, DONE_LOG_COL.DISPLAY_NAME).getValue() || '');
  if (headerName === '返信者名') {
    hideDoneLogInternalCols_(sheet);
    return sheet;
  }

  // 旧形式（返信者IDが4列目）からの移行
  var migrated = [];
  if (sheet.getLastRow() >= 2) {
    var oldRows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    for (var i = 0; i < oldRows.length; i++) {
      // 旧: 受注No, 工程, 完了日時, 返信者ID, イベントID, ライン
      migrated.push([
        oldRows[i][0],
        oldRows[i][1],
        oldRows[i][2],
        '',
        oldRows[i][5],
        oldRows[i][3],
        oldRows[i][4],
      ]);
    }
  }
  sheet.clear();
  applyHeaders_(sheet, DONE_LOG_HEADERS);
  if (migrated.length > 0) {
    sheet.getRange(2, 1, migrated.length, DONE_LOG_HEADERS.length).setValues(migrated);
  }
  hideDoneLogInternalCols_(sheet);
  return sheet;
}

/**
 * 内部列（返信者ID・イベントID）を非表示
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function hideDoneLogInternalCols_(sheet) {
  try {
    sheet.hideColumns(DONE_LOG_COL.USER_ID, 2);
    sheet.setColumnWidth(DONE_LOG_COL.DISPLAY_NAME, 120);
    sheet.setColumnWidth(DONE_LOG_COL.LINE, 80);
  } catch (e) {
    // 権限・状態により失敗しても続行
  }
}

/**
 * 今日に重なる工程をライン別に収集
 * @returns {Object.<string, Array>}
 */
function collectTodayTasksByLine_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_ORDER);
  if (!sheet || sheet.getLastRow() < 2) return {};

  var dayStart = new Date();
  dayStart.setHours(0, 0, 0, 0);
  var dayEnd = new Date(dayStart.getTime());
  dayEnd.setHours(23, 59, 59, 999);
  var dayStartMs = dayStart.getTime();
  var dayEndMs = dayEnd.getTime();

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, ORDER_HEADERS.length).getValues();
  var byLine = {};

  for (var i = 0; i < values.length; i++) {
    var built = buildOrderTimelineFromRow_(values[i]);
    if (!built) continue;
    var contact = getLineContact(built.line);
    for (var t = 0; t < built.timeline.length; t++) {
      var step = built.timeline[t];
      if (step.end.getTime() < dayStartMs || step.start.getTime() > dayEndMs) continue;
      var worker = getGanttStepWorker_(built.line, step.name, step.equipment);
      if (!byLine[built.line]) byLine[built.line] = [];
      byLine[built.line].push({
        orderId: built.id,
        product: built.product,
        paintType: built.paintType,
        color: built.color,
        line: built.line,
        stepName: step.name,
        start: step.start,
        end: step.end,
        workerName: worker.equipmentManaged ? (step.equipment || '乾燥炉') : (worker.name || contact.name),
      });
    }
  }

  var lines = Object.keys(byLine);
  for (var l = 0; l < lines.length; l++) {
    byLine[lines[l]].sort(function (a, b) {
      return a.start.getTime() - b.start.getTime();
    });
  }
  return byLine;
}

/**
 * @param {string} token
 * @param {string} to
 * @param {string} line
 * @param {Array} allTasks
 * @param {Array} pendingTasks
 */
function pushLineDaySchedule_(token, to, line, allTasks, pendingTasks) {
  var summaryLines = ['【本日の工程】' + line, '件数: ' + allTasks.length + '（未完了 ' + pendingTasks.length + '）', ''];
  for (var i = 0; i < allTasks.length; i++) {
    var task = allTasks[i];
    var short = GANTT_STEP_SHORT[task.stepName] || task.stepName;
    summaryLines.push(
      formatGanttDateTime_(task.start) + '-' + formatGanttDateTime_(task.end).split(' ').pop() +
      ' ' + short + ' ' + task.orderId + '（' + task.workerName + '）'
    );
  }
  if (pendingTasks.length === 0) {
    summaryLines.push('', '未完了の工程はありません。');
  } else {
    summaryLines.push('', '下の各メッセージの「✓ 完了」をタップしてください。');
  }

  var messages = [{ type: 'text', text: summaryLines.join('\n').slice(0, 4900) }];
  for (var p = 0; p < pendingTasks.length; p++) {
    messages.push(buildDoneButtonMessage_(pendingTasks[p]));
  }
  pushLineMessagesInBatches_(token, to, messages);
}

/**
 * @param {Object} task
 * @returns {Object}
 */
function buildDoneButtonMessage_(task) {
  var short = GANTT_STEP_SHORT[task.stepName] || task.stepName;
  var body =
    task.orderId + ' / ' + task.stepName + '\n' +
    formatGanttDateTime_(task.start) + ' 〜 ' + formatGanttDateTime_(task.end) + '\n' +
    (task.product || '') + ' / ' + (task.color || '') + '\n担当: ' + (task.workerName || '-');
  var data =
    'action=done&order=' + encodeURIComponent(task.orderId) +
    '&step=' + encodeURIComponent(task.stepName) +
    '&line=' + encodeURIComponent(task.line || '');
  return {
    type: 'template',
    altText: '完了: ' + task.orderId + ' ' + short,
    template: {
      type: 'buttons',
      text: body.slice(0, 160),
      actions: [
        {
          type: 'postback',
          label: '✓ 完了',
          data: data.slice(0, 300),
          displayText: '✓ ' + task.orderId + ' ' + short + ' 完了',
        },
      ],
    },
  };
}

/**
 * @param {string} token
 * @param {string} to
 * @param {Array} messages
 */
function pushLineMessagesInBatches_(token, to, messages) {
  for (var i = 0; i < messages.length; i += LINE_MESSAGES_PER_PUSH_) {
    var batch = messages.slice(i, i + LINE_MESSAGES_PER_PUSH_);
    var res = UrlFetchApp.fetch(LINE_PUSH_URL_, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: to, messages: batch }),
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() >= 300) {
      throw new Error('LINE push ' + res.getResponseCode() + ': ' + res.getContentText());
    }
  }
}

/**
 * @param {string} replyToken
 * @param {Array} messages
 */
function lineReply_(replyToken, messages) {
  if (!replyToken) return;
  var token = getLineChannelAccessToken_();
  if (!token) return;
  try {
    UrlFetchApp.fetch(LINE_REPLY_URL_, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ replyToken: replyToken, messages: messages }),
      muteHttpExceptions: true,
    });
  } catch (e) {
    Logger.log('lineReply: ' + (e.message || String(e)));
  }
}

/**
 * 完了済みキーマップ（受注No::工程 → true）
 * @returns {Object.<string, boolean|{at:Date}>}
 */
function loadDoneCompletionMap_() {
  var ss = getLineSpreadsheet_() || SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return {};
  return loadDoneCompletionMapFromSs_(ss);
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {Object.<string, {at:Date, userId:string}>}
 */
function loadDoneCompletionMapFromSs_(ss) {
  var map = {};
  var sheet = ss.getSheetByName(SHEET_DONE_LOG);
  if (!sheet || sheet.getLastRow() < 2) return map;
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, DONE_LOG_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var orderId = String(values[i][DONE_LOG_COL.ORDER_ID - 1] || '');
    var step = normalizeStepName_(String(values[i][DONE_LOG_COL.STEP - 1] || ''));
    if (!orderId || !step) continue;
    map[doneKey_(orderId, step)] = {
      at: values[i][DONE_LOG_COL.COMPLETED_AT - 1],
      userId: String(values[i][DONE_LOG_COL.USER_ID - 1] || ''),
    };
  }
  return map;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} eventId
 * @returns {boolean}
 */
function isDuplicateDoneEvent_(ss, eventId) {
  var sheet = ss.getSheetByName(SHEET_DONE_LOG);
  if (!sheet || sheet.getLastRow() < 2 || !eventId) return false;
  var values = sheet.getRange(2, DONE_LOG_COL.EVENT_ID, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(eventId)) return true;
  }
  return false;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} orderId
 * @returns {string}
 */
function findOrderLine_(ss, orderId) {
  var sheet = ss.getSheetByName(SHEET_ORDER);
  if (!sheet || sheet.getLastRow() < 2) return '';
  var values = sheet.getRange(2, ORDER_COL.ID, sheet.getLastRow() - 1, ORDER_COL.LINE - ORDER_COL.ID + 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(orderId)) return String(values[i][ORDER_COL.LINE - ORDER_COL.ID] || '');
  }
  return '';
}

/**
 * @param {string} orderId
 * @param {string} step
 * @returns {string}
 */
function doneKey_(orderId, step) {
  return String(orderId) + '::' + String(step);
}

/**
 * @param {string} name
 * @returns {string}
 */
function normalizeStepName_(name) {
  var s = String(name || '').trim();
  return LINE_STEP_ALIASES_[s] || (GANTT_STEP_ORDER[s] != null ? s : '');
}

/**
 * @param {string} data
 * @returns {Object.<string, string>}
 */
function parseQueryData_(data) {
  var out = {};
  var parts = String(data || '').split('&');
  for (var i = 0; i < parts.length; i++) {
    var kv = parts[i].split('=');
    if (kv.length < 2) continue;
    out[decodeURIComponent(kv[0])] = decodeURIComponent(kv.slice(1).join('='));
  }
  return out;
}

/**
 * @param {Date} d
 * @returns {string}
 */
function formatDateYmd_(d) {
  return d.getFullYear() + '-' +
    ('0' + (d.getMonth() + 1)).slice(-2) + '-' +
    ('0' + d.getDate()).slice(-2);
}

/**
 * @param {string|null} secret
 * @returns {string}
 */
function maskSecret_(secret) {
  if (!secret) return '（未設定）';
  var s = String(secret);
  if (s.length <= 8) return '********';
  return s.slice(0, 4) + '…' + s.slice(-4);
}
