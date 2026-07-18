/**
 * スプレッドシート初期セットアップ・シードデータ投入
 * index.html の masterData / lineContactData に対応
 */

/**
 * シートを取得または作成
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

/**
 * ヘッダー行を設定して凍結
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string[]} headers
 */
function applyHeaders_(sheet, headers) {
  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#E8F0FE')
    .setWrap(true);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * 3シート作成・ヘッダー設定（データはクリア）
 * メニュー「工程管理 → 初期セットアップ」から呼ぶ
 */
function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var confirm = ui.alert(
    '初期セットアップ',
    'シート（受注入力 / 職人暗黙知マスタ / 担当者マスタ / 工程ガント / 工程調整シート）を作成・ヘッダー設定します。\n' +
    '既存の同名シートの内容はクリアされます。続行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // デフォルトの「シート1」があれば後で削除候補に
  var orderSheet = getOrCreateSheet_(ss, SHEET_ORDER);
  var masterSheet = getOrCreateSheet_(ss, SHEET_MASTER);
  var contactSheet = getOrCreateSheet_(ss, SHEET_CONTACT);
  var ganttSheet = getOrCreateSheet_(ss, SHEET_GANTT);
  var adjustSheet = getOrCreateSheet_(ss, SHEET_ADJUST);

  applyHeaders_(orderSheet, ORDER_HEADERS);
  applyHeaders_(masterSheet, MASTER_HEADERS);
  applyHeaders_(contactSheet, CONTACT_HEADERS);
  ganttSheet.clear();
  ganttSheet.getRange(1, 1).setValue('工程管理 → 工程ガントチャート で更新してください');
  ganttSheet.setColumnWidth(1, 420);
  adjustSheet.clear();
  adjustSheet.getRange(1, 1).setValue(
    '工程管理 → 工程調整シートを作成・再読込 → 希望開始日時を編集 → 調整をプレビュー → 調整を適用'
  );
  adjustSheet.setColumnWidth(1, 560);

  // 受注入力の日時列フォーマット（年なし）
  // getRange(row, column, numRows, numColumns)
  var dateNumCols = ORDER_COL.END - ORDER_COL.START + 1;
  orderSheet.getRange(2, ORDER_COL.START, ORDER_INPUT_MAX_ROW - 1, dateNumCols)
    .setNumberFormat(DATETIME_FORMAT);

  // サンプル受注1行（任意で消してよい）
  var sampleStart = new Date();
  sampleStart.setHours(WORK_START_H, 0, 0, 0);
  orderSheet.getRange(2, 1, 1, ORDER_HEADERS.length).setValues([[
    'ORD-1001',
    '自動車部品（バンパー）',
    'ウレタン',
    'ホワイト',
    50,
    '',
    sampleStart,
    '', '', '', '', '', '', '', '', '', '',
    '',
    STATUS_PENDING,
  ]]);
  orderSheet.getRange(2, ORDER_COL.START, 1, dateNumCols)
    .setNumberFormat(DATETIME_FORMAT);

  // 不要なデフォルトシート削除
  var defaultSheet = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    try {
      ss.deleteSheet(defaultSheet);
    } catch (e) {
      // 無視
    }
  }

  ss.setActiveSheet(orderSheet);
  ui.alert(
    '初期セットアップ完了',
    '続けて「工程管理 → マスタ・担当者シードを投入」を実行してください。\n' +
    'その後、受注を入力して「受注を再計算」で工程日時が埋まります。',
    ui.ButtonSet.OK
  );
}

/**
 * index.html masterData 相当のシード行
 * @returns {Array[]}
 */
function getMasterSeedRows_() {
  // [製品, 塗装, ライン, 備考,
  //  前処理h, 前処理takt, 前処理eq,
  //  マスクh, マスクtakt, マスクeq,
  //  塗装h, 塗装takt, 塗装eq,
  //  乾燥h, 乾燥eq,
  //  検査h, 検査takt, 検査eq]
  return [
    ['自動車部品（バンパー）', 'ウレタン', 'Aライン',
      '2コート必須。下処理にプライマーS-200を使用。湿度70%超は乾燥延長+2h',
      0.3, 20, '脱脂・前処理槽',
      0.3, 45, 'マスキングブース',
      0.2, 25, '第1塗装ブース',
      6.0, '乾燥炉A',
      0.15, 15, '検査・梱包ライン'],
    ['自動車部品（バンパー）', 'メラミン', 'Aライン',
      'メラミンは温度管理厳守。焼付炉25℃以上',
      0.25, 18, '脱脂・前処理槽',
      0.25, 35, 'マスキングブース',
      0.2, 22, '第1塗装ブース',
      4.0, '焼付炉B',
      0.15, 12, '検査・梱包ライン'],
    ['建材パネル（外壁）', '粉体', 'Bライン',
      '粉体は静電塗装。膜厚60-80μmが理想',
      0.2, 12, 'サンドブラスト室',
      0, 0, '-',
      0.15, 8, '粉体塗装ブース',
      2.0, '粉体焼付炉',
      0.1, 10, '検査・梱包ライン'],
    ['建材パネル（外壁）', 'ウレタン', 'Bライン',
      '外壁用はUV耐性グレード必須',
      0.25, 15, '脱脂・前処理槽',
      0.15, 20, 'マスキングブース',
      0.2, 18, '第2塗装ブース',
      5.0, '乾燥炉B',
      0.15, 12, '検査・梱包ライン'],
    ['金属フレーム（構造物）', 'エポキシ', 'Cライン',
      'サンドブラスト後24h以内に塗装開始。錆止めPrimer-E必須',
      0.5, 35, 'サンドブラスト室',
      0, 0, '-',
      0.3, 40, '大型塗装ブース',
      8.0, '大型乾燥炉',
      0.2, 20, '検査・梱包ライン'],
    ['金属フレーム（構造物）', '粉体', 'Cライン',
      '大型品は吊り下げ2点支持。粉体回収率85%以上',
      0.4, 25, 'サンドブラスト室',
      0, 0, '-',
      0.2, 15, '粉体塗装ブース',
      3.0, '粉体焼付炉',
      0.15, 15, '検査・梱包ライン'],
    ['電子機器筐体', '粉体', 'Dライン',
      '小物専用ライン。静電気対策マット必須',
      0.15, 6, '小物前処理槽',
      0, 0, '-',
      0.1, 5, '小物粉体ブース',
      1.5, '小物焼付炉',
      0.1, 5, '小物検査台'],
    ['電子機器筐体', 'ウレタン', 'Dライン',
      '筐体内部はマスキング必須。端子部保護テープ使用',
      0.2, 10, '小物前処理槽',
      0.25, 30, '精密マスキング台',
      0.15, 12, '小物塗装ブース',
      3.0, '小物乾燥炉',
      0.1, 8, '小物検査台'],
    ['家具部品（木製）', 'メラミン', 'Aライン',
      '木目調は2回スプレー。サンディング400番→600番',
      0.4, 30, 'サンディングライン',
      0.15, 18, 'マスキングブース',
      0.2, 20, '第1塗装ブース',
      4.0, '焼付炉B',
      0.15, 15, '検査・梱包ライン'],
    ['家具部品（木製）', 'ウレタン', 'Aライン',
      'クリアコート3回。研磨は800番以降',
      0.5, 35, 'サンディングライン',
      0.15, 18, 'マスキングブース',
      0.2, 22, '第1塗装ブース',
      5.0, '乾燥炉A',
      0.2, 18, '検査・梱包ライン'],
  ];
}

/**
 * index.html lineContactData 相当のシード行
 * @returns {Array[]}
 */
function getContactSeedRows_() {
  return [
    ['Aライン', '田中 太郎', '@田中', '#Aライン-塗装',
      '中村 学', '@中村', '小林 由美', '@小林', '田中 太郎', '@田中', '渡辺 修', '@渡辺'],
    ['Bライン', '佐藤 花子', '@佐藤', '#Bライン-塗装',
      '伊藤 誠', '@伊藤', '佐藤 花子', '@佐藤', '松本 健', '@松本', '木村 恵', '@木村'],
    ['Cライン', '鈴木 一郎', '@鈴木', '#Cライン-塗装',
      '山本 剛', '@山本', '鈴木 一郎', '@鈴木', '井上 大', '@井上', '清水 明', '@清水'],
    ['Dライン', '高橋 美咲', '@高橋', '#Dライン-塗装',
      '高橋 美咲', '@高橋', '森 優', '@森', '池田 翔', '@池田', '石井 奈々', '@石井'],
  ];
}

/**
 * マスタ・担当者のデモデータを投入
 * メニュー「工程管理 → マスタ・担当者シードを投入」から呼ぶ
 */
function seedMasterAndContact() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var masterSheet = ss.getSheetByName(SHEET_MASTER);
  var contactSheet = ss.getSheetByName(SHEET_CONTACT);
  if (!masterSheet || !contactSheet) {
    ui.alert('先に「初期セットアップ」を実行してください。');
    return;
  }

  var confirm = ui.alert(
    'シード投入',
    '職人暗黙知マスタ（10件）と担当者マスタ（4ライン）を上書き投入します。続行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  applyHeaders_(masterSheet, MASTER_HEADERS);
  applyHeaders_(contactSheet, CONTACT_HEADERS);

  var masterRows = getMasterSeedRows_();
  // getRange(row, column, numRows, numColumns) — 第3引数は行数
  masterSheet.getRange(2, 1, masterRows.length, MASTER_HEADERS.length)
    .setValues(masterRows);

  var contactRows = getContactSeedRows_();
  contactSheet.getRange(2, 1, contactRows.length, CONTACT_HEADERS.length)
    .setValues(contactRows);

  masterSheet.autoResizeColumns(1, MASTER_HEADERS.length);
  contactSheet.autoResizeColumns(1, CONTACT_HEADERS.length);

  // 受注入力の製品種別・塗装タイプ連動プルダウンを設定
  refreshOrderDataValidationsQuiet_();

  ui.alert(
    'シード投入完了',
    'マスタ ' + masterRows.length + ' 件 / 担当者 ' + contactRows.length + ' 件を投入しました。\n' +
    '受注入力の製品種別・塗装タイプはマスタから選択できます。',
    ui.ButtonSet.OK
  );
}

/**
 * プルダウン更新（ダイアログなし・セットアップ用）
 */
function refreshOrderDataValidationsQuiet_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDER);
  if (!sheet) return;

  var products = listMasterProducts();
  if (products.length === 0) return;

  var maxRow = ORDER_INPUT_MAX_ROW;
  sheet.getRange(2, ORDER_COL.PRODUCT, maxRow - 1, 1)
    .setDataValidation(buildListValidation_(products));

  var lastRow = Math.max(sheet.getLastRow(), 2);
  var endRow = Math.min(lastRow, maxRow);
  var productValues = sheet.getRange(2, ORDER_COL.PRODUCT, endRow - 1, 1).getValues();
  for (var i = 0; i < productValues.length; i++) {
    applyPaintTypeValidation_(sheet, i + 2, productValues[i][0], false);
  }

  sheet.getRange(2, ORDER_COL.COLOR, maxRow - 1, 1)
    .setDataValidation(buildListValidation_(PAINT_COLORS));

  applyColorAndLineMarkers_(sheet);
}

/**
 * 初期セットアップ + シードを一括実行
 */
function setupAndSeed() {
  setupSpreadsheet();
  // setupSpreadsheet 内でキャンセルされた場合はシートが空のままなので確認
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(SHEET_MASTER) && ss.getSheetByName(SHEET_CONTACT)) {
    // setup で確認ダイアログを出した後、シードも確認する
    seedMasterAndContact();
  }
}
