/**
 * 塗装スケジュール管理 — GAS 共通定数
 * index.html の WORK_START_H / WORK_END_H / STEP_DEFINITIONS に対応
 */

var WORK_START_H = 9;
var WORK_END_H = 18;

/** 先行流動: 数量がこれ以上なら人手工程間でオーバーラップ可能 */
var OVERLAP_MIN_QTY = 100;
/** 先行流動: 前工程の最初この個数ぶんが完了した時点から次工程着手可 */
var OVERLAP_TRANSFER_QTY = 50;

/**
 * 旧「最適化 ON/OFF」用 DocumentProperties キー（未使用）。
 * Apps Script に古い Scheduler が残っていても ReferenceError にならないよう定数だけ残す。
 */
var PROP_AI_OPTIMIZE = 'aiOptimizeEnabled';

var SHEET_ORDER = '受注入力';
var SHEET_MASTER = '職人暗黙知マスタ';
var SHEET_CONTACT = '担当者マスタ';
var SHEET_GANTT = '工程ガント';
var SHEET_ADJUST = '工程調整シート';
var SHEET_DONE_LOG = '工程完了ログ';

/** Script Properties: LINE Messaging API */
var PROP_LINE_CHANNEL_ACCESS_TOKEN = 'LINE_CHANNEL_ACCESS_TOKEN';
var PROP_LINE_SPREADSHEET_ID = 'LINE_SPREADSHEET_ID';
/** ライン送信先 userId の接頭辞（例: LINE_TARGET_Aライン） */
var PROP_LINE_TARGET_PREFIX = 'LINE_TARGET_';
/** ライン送信先の表示名（例: LINE_TARGET_NAME_Aライン） */
var PROP_LINE_TARGET_NAME_PREFIX = 'LINE_TARGET_NAME_';
/** 当日予定の最終送信日（yyyy-MM-dd）。再送確認用 */
var PROP_LINE_LAST_PUSH_DATE = 'LINE_LAST_PUSH_DATE';

/** 工程完了ログ列（1-based） */
var DONE_LOG_COL = {
  ORDER_ID: 1,
  STEP: 2,
  COMPLETED_AT: 3,
  DISPLAY_NAME: 4,
  LINE: 5,
  USER_ID: 6,   // 内部用
  EVENT_ID: 7,  // 内部用（二重防止）
};

var DONE_LOG_HEADERS = [
  '受注No',
  '工程',
  '完了日時',
  '返信者名',
  'ライン',
  '返信者ID',
  'イベントID',
];

/** 工程調整シートの固定列（1-based） */
var ADJUST_COL = {
  ID: 1,       // 受注No
  PRODUCT: 2,  // 製品種別
  PAINT: 3,    // 塗装タイプ
  COLOR: 4,    // 色
  QTY: 5,      // 数量
  LINE: 6,     // ライン
  START: 7,    // 計画開始時刻（編集可）
  END: 8,      // 完了予定
  STATUS: 9,   // 状態
};

/** 固定列数。ガント時間軸は ADJUST_FIXED_COLS + 1 列目から */
var ADJUST_FIXED_COLS = 9;

var ADJUST_HEADERS_FIXED = [
  '受注No',
  '製品種別',
  '塗装タイプ',
  '色',
  '数量',
  'ライン',
  '計画開始時刻',
  '完了予定',
  '状態',
];

/** 計画開始時刻セルの入力色 */
var ADJUST_START_EDIT_BG = '#FFF8E1';

var STATUS_PENDING = '未計算';
var STATUS_DONE = '計算済み';
var STATUS_ERROR = 'エラー';

/** 5工程定義（順序固定） */
var STEP_DEFINITIONS = [
  { name: '前処理', key: 'prep' },
  { name: 'マスキング', key: 'mask' },
  { name: '塗装', key: 'paint' },
  { name: '焼付乾燥', key: 'dry' },
  { name: '検査梱包', key: 'inspect' },
];

/** 受注入力シートの列インデックス（1-based） */
var ORDER_COL = {
  ID: 1,           // 受注No
  PRODUCT: 2,      // 製品種別
  PAINT: 3,        // 塗装タイプ
  COLOR: 4,        // 色
  QTY: 5,          // 数量
  LINE: 6,         // 推奨ライン（自動）
  START: 7,        // 着手日時
  PREP_S: 8,
  PREP_E: 9,
  MASK_S: 10,
  MASK_E: 11,
  PAINT_S: 12,
  PAINT_E: 13,
  DRY_S: 14,
  DRY_E: 15,
  INSPECT_S: 16,
  INSPECT_E: 17,
  END: 18,         // 完了予定日時
  STATUS: 19,      // ステータス
};

var ORDER_HEADERS = [
  '受注No',
  '製品種別',
  '塗装タイプ',
  '色',
  '数量',
  '推奨ライン',
  '着手日時',
  '前処理開始',
  '前処理終了',
  'マスキング開始',
  'マスキング終了',
  '塗装開始',
  '塗装終了',
  '焼付乾燥開始',
  '焼付乾燥終了',
  '検査梱包開始',
  '検査梱包終了',
  '完了予定日時',
  'ステータス',
];

var MASTER_HEADERS = [
  '製品種別',
  '塗装タイプ',
  '推奨ライン',
  '備考',
  '前処理_段取り(h)',
  '前処理_タクト(分/50)',
  '前処理_設備',
  'マスキング_段取り(h)',
  'マスキング_タクト(分/50)',
  'マスキング_設備',
  '塗装_段取り(h)',
  '塗装_タクト(分/50)',
  '塗装_設備',
  '焼付乾燥_時間(h)',
  '焼付乾燥_設備',
  '検査梱包_段取り(h)',
  '検査梱包_タクト(分/50)',
  '検査梱包_設備',
];

var CONTACT_HEADERS = [
  'ライン',
  '代表担当者名',
  '代表Chatメンション',
  '通知チャンネル',
  '前処理担当',
  '前処理メンション',
  'マスキング担当',
  'マスキングメンション',
  '塗装担当',
  '塗装メンション',
  '検査梱包担当',
  '検査梱包メンション',
];

var PAINT_COLORS = ['ホワイト', 'ブラック', 'レッド', 'ブルー', 'シルバー', 'グリーン'];

/**
 * 色マーカー（条件付き書式）— index.html COLOR_CHIP_STYLES 相当
 * Sheets ではバッジ不可のため背景色＋文字色で表現
 */
var COLOR_MARKER_STYLES = {
  'ホワイト': { bg: '#F1F3F4', fg: '#202124' },
  'ブラック': { bg: '#202124', fg: '#FFFFFF' },
  'レッド':   { bg: '#D93025', fg: '#FFFFFF' },
  'ブルー':   { bg: '#1A73E8', fg: '#FFFFFF' },
  'シルバー': { bg: '#BDC1C6', fg: '#202124' },
  'グリーン': { bg: '#188038', fg: '#FFFFFF' },
};

/**
 * ラインマーカー — index.html .line-a〜d 相当
 */
var LINE_MARKER_STYLES = {
  'Aライン': { bg: '#E8F0FE', fg: '#1967D2' },
  'Bライン': { bg: '#FCE8E6', fg: '#C5221F' },
  'Cライン': { bg: '#FEF7E0', fg: '#E37400' },
  'Dライン': { bg: '#E6F4EA', fg: '#137333' },
};

/** 受注入力のプルダウン・書式設定の最終行（ヘッダー除く） */
var ORDER_INPUT_MAX_ROW = 500;

/** 日時の表示形式（年なし） */
var DATETIME_FORMAT = 'mm/dd hh:mm';

/** ガント工程バー色 */
var GANTT_STEP_COLORS = {
  '前処理': { bg: '#E8EAED', fg: '#3C4043' },
  'マスキング': { bg: '#FEF7E0', fg: '#E37400' },
  '塗装': { bg: '#E6F4EA', fg: '#137333' },
  '焼付乾燥': { bg: '#E8F0FE', fg: '#1967D2' },
  '検査梱包': { bg: '#F3E8FD', fg: '#7B1FA2' },
};

/** 工程バー開始（切替）位置に引く太い左縦線の色 */
var GANTT_START_BORDER_COLOR = '#202124';

/** 時間軸の細い縦横罫線（バー上でも常時表示） */
var GANTT_GRID_BORDER_COLOR = '#DADCE0';
