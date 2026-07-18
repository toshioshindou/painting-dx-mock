/**
 * 職人暗黙知マスタ / 担当者マスタ のシート読込
 */

/**
 * 指定シートを取得（なければ null）
 * @param {string} name
 * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function getSheetByName_(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

/**
 * 製品種別×塗装タイプで石垣マスタを検索
 * @param {string} product
 * @param {string} paintType
 * @returns {{product:string, paintType:string, line:string, note:string, steps:Array}|null}
 */
function findMaster(product, paintType) {
  var sheet = getSheetByName_(SHEET_MASTER);
  if (!sheet) return null;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  // getRange(row, column, numRows, numColumns)
  var values = sheet.getRange(2, 1, lastRow - 1, MASTER_HEADERS.length).getValues();

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (row[0] === product && row[1] === paintType) {
      return {
        product: row[0],
        paintType: row[1],
        line: row[2],
        note: row[3],
        steps: [
          { name: '前処理', hours: Number(row[4]) || 0, taktMin: Number(row[5]) || 0, equipment: row[6] || '' },
          { name: 'マスキング', hours: Number(row[7]) || 0, taktMin: Number(row[8]) || 0, equipment: row[9] || '' },
          { name: '塗装', hours: Number(row[10]) || 0, taktMin: Number(row[11]) || 0, equipment: row[12] || '' },
          { name: '焼付乾燥', hours: Number(row[13]) || 0, taktMin: 0, equipment: row[14] || '' },
          { name: '検査梱包', hours: Number(row[15]) || 0, taktMin: Number(row[16]) || 0, equipment: row[17] || '' },
        ],
      };
    }
  }
  return null;
}

/**
 * ライン担当者を取得
 * @param {string} line
 * @returns {{line:string, name:string, mention:string, channel:string, team:Object}}
 */
function getLineContact(line) {
  var sheet = getSheetByName_(SHEET_CONTACT);
  var fallback = {
    line: line || '-',
    name: '担当者',
    mention: '@担当',
    channel: '-',
    team: {},
  };
  if (!sheet) return fallback;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return fallback;

  var values = sheet.getRange(2, 1, lastRow - 1, CONTACT_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (row[0] === line) {
      return {
        line: row[0],
        name: row[1],
        mention: row[2],
        channel: row[3],
        team: {
          '前処理': { name: row[4], mention: row[5] },
          'マスキング': { name: row[6], mention: row[7] },
          '塗装': { name: row[8], mention: row[9] },
          '検査梱包': { name: row[10], mention: row[11] },
        },
      };
    }
  }
  return fallback;
}

/**
 * マスタに登録されている製品種別の一覧（重複除去）
 * @returns {string[]}
 */
function listMasterProducts() {
  var sheet = getSheetByName_(SHEET_MASTER);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  var seen = {};
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var p = values[i][0];
    if (p && !seen[p]) {
      seen[p] = true;
      list.push(String(p));
    }
  }
  return list;
}

/**
 * 指定製品に対応する塗装タイプ一覧（重複除去）
 * @param {string} product
 * @returns {string[]}
 */
function listPaintTypesByProduct(product) {
  if (!product) return [];
  var sheet = getSheetByName_(SHEET_MASTER);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  var seen = {};
  var list = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0] !== product) continue;
    var paint = values[i][1];
    if (paint && !seen[paint]) {
      seen[paint] = true;
      list.push(String(paint));
    }
  }
  return list;
}
