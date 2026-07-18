/**
 * 塗装スケジュール管理 — GAS エントリポイント
 * カスタムメニュー「工程管理」を提供
 */

/**
 * スプレッドシートを開いたときにメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('工程管理')
    .addItem('新規受注（サイドバー）', 'showNewOrderSidebar')
    .addSeparator()
    .addItem('初期セットアップ', 'setupSpreadsheet')
    .addItem('マスタ・担当者シードを投入', 'seedMasterAndContact')
    .addItem('入力プルダウンを更新', 'refreshOrderDataValidations')
    .addItem('色・ラインマーカーを更新', 'refreshColorAndLineMarkers')
    .addSeparator()
    .addItem('空の受注Noを採番', 'fillMissingOrderIds')
    .addItem('受注を再計算', 'recalcAllOrders')
    .addItem('工程ガントチャート', 'refreshGanttSheet')
    .addSeparator()
    .addItem('工程調整シートを作成・再読込', 'refreshAdjustmentSheet')
    .addItem('調整をプレビュー', 'previewAdjustedSchedule')
    .addItem('調整を適用', 'applyAdjustedSchedule')
    .addSeparator()
    .addItem('選択行に推奨ラインを設定', 'fillRecommendedLineForSelection')
    .addToUi();
}

/**
 * セル編集時: 受注入力の製品種別→塗装タイプ連動
 * （シンプルトリガー。インストール不要）
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  handleOrderSheetEdit(e);
}

/**
 * 動作確認用（エディタから直接実行可）
 */
function smokeTestSchedule() {
  var master = findMaster('自動車部品（バンパー）', 'ウレタン');
  if (!master) {
    Logger.log('FAIL: マスタ未登録。シード投入後に再実行してください。');
    return;
  }
  var start = new Date();
  start.setHours(WORK_START_H, 0, 0, 0);
  var order = {
    id: 'TEST-1',
    product: '自動車部品（バンパー）',
    paintType: 'ウレタン',
    color: 'ホワイト',
    qty: 50,
    line: master.line,
    startDate: start,
  };
  var result = planScheduleAll([order]);
  Logger.log(JSON.stringify({
    line: result.orders[0].line,
    endDate: result.orders[0].endDate,
    totalHours: result.orders[0].totalHours,
    steps: result.orders[0].timeline.map(function (t) {
      return t.name + ': ' + t.start + ' → ' + t.end;
    }),
    makespanH: result.metrics.makespanH,
  }));
}
