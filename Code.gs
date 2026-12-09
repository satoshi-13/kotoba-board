/**
 * ことばボード - Google Apps Script バックエンド (Code.gs)
 * スプレッドシートにバインドして「ウェブアプリ」としてデプロイしてください。
 * プロジェクトの設定 > スクリプト プロパティ に「API_KEY」を設定する必要があります。
 */

const SHEET_CHILDREN = 'children';
const SHEET_RECORDS = 'records';

const CHILDREN_HEADERS = ['childId', 'name', 'createdAt'];
const RECORDS_HEADERS = [
  'recordId',
  'childId',
  'createdAt',
  'scene',
  'prevTryText',
  'prevTryResult',
  'wantNow',
  'bodyFeelings',
  'intensity',
  'childWords',
  'nextTry',
  'waitTime',
  'resumeTrigger',
  'parentMemo'
];

function doGet() {
  return createJsonResponse({
    ok: true,
    message: 'ことばボード API は稼働しています。POST リクエストで連携してください。'
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ ok: false, error: 'リクエストが空です。' });
    }

    const payload = JSON.parse(e.postData.contents);
    const savedKey = PropertiesService.getScriptProperties().getProperty('API_KEY');

    if (!savedKey) {
      return createJsonResponse({
        ok: false,
        error: 'GAS のスクリプトプロパティに API_KEY が設定されていません。'
      });
    }

    if (!payload.apiKey || payload.apiKey !== savedKey) {
      return createJsonResponse({
        ok: false,
        error: '合言葉（API_KEY）が一致しません。'
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const childrenSheet = ensureSheetWithHeaders(ss, SHEET_CHILDREN, CHILDREN_HEADERS);
    const recordsSheet = ensureSheetWithHeaders(ss, SHEET_RECORDS, RECORDS_HEADERS);

    const action = payload.action || 'sync';

    if (action === 'ping') {
      return createJsonResponse({
        ok: true,
        message: '接続に成功しました！シートの準備も完了しています。'
      });
    }

    if (action === 'sync') {
      const lock = LockService.getScriptLock();
      lock.waitLock(15000);
      try {
        const incomingChildren = Array.isArray(payload.children) ? payload.children : [];
        const incomingRecords = Array.isArray(payload.records) ? payload.records : [];

        const syncedChildIds = upsertRowsById(childrenSheet, incomingChildren, 'childId');
        const syncedRecordIds = upsertRowsById(recordsSheet, incomingRecords, 'recordId');

        const allChildren = readSheetAsObjects(childrenSheet);
        const allRecords = readSheetAsObjects(recordsSheet);

        return createJsonResponse({
          ok: true,
          syncedChildIds: syncedChildIds,
          syncedRecordIds: syncedRecordIds,
          children: allChildren,
          records: allRecords
        });
      } finally {
        lock.releaseLock();
      }
    }

    return createJsonResponse({ ok: false, error: '不明なアクションです: ' + action });
  } catch (err) {
    return createJsonResponse({
      ok: false,
      error: 'サーバーエラー: ' + (err && err.message ? err.message : String(err))
    });
  }
}

/**
 * シートが存在しなければ作成し、不足しているヘッダー列があれば末尾に自動追加する
 */
function ensureSheetWithHeaders(ss, sheetName, requiredHeaders) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) {
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sheet.setFrozenRows(1);
    return sheet;
  }

  const existingHeaders = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(function (h) {
      return String(h).trim();
    });

  const missingHeaders = requiredHeaders.filter(function (h) {
    return existingHeaders.indexOf(h) === -1;
  });

  if (missingHeaders.length > 0) {
    sheet
      .getRange(1, lastCol + 1, 1, missingHeaders.length)
      .setValues([missingHeaders]);
  }

  return sheet;
}

/**
 * ID 列で重複チェックし、未登録の行だけを追加する
 */
function upsertRowsById(sheet, items, idKey) {
  const syncedIds = [];
  if (!items || items.length === 0) return syncedIds;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(function (h) {
      return String(h).trim();
    });

  const idColIndex = headers.indexOf(idKey);
  if (idColIndex === -1) return syncedIds;

  const existingIds = {};
  if (lastRow >= 2) {
    const idValues = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < idValues.length; i++) {
      const val = String(idValues[i][0]).trim();
      if (val) existingIds[val] = true;
    }
  }

  const rowsToAppend = [];
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    if (!item || !item[idKey]) continue;

    const idVal = String(item[idKey]).trim();
    if (!idVal) continue;

    syncedIds.push(idVal);

    // すでにシートにあれば二重登録しない
    if (existingIds[idVal]) continue;
    existingIds[idVal] = true;

    const row = headers.map(function (header) {
      const val = item[header];
      if (val === undefined || val === null) return '';
      if (Array.isArray(val)) return val.join(' / ');
      return String(val);
    });
    rowsToAppend.push(row);
  }

  if (rowsToAppend.length > 0) {
    sheet
      .getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length)
      .setValues(rowsToAppend);
  }

  return syncedIds;
}

/**
 * シート全行をヘッダー名キーのオブジェクト配列に変換して返す
 */
function readSheetAsObjects(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function (h) {
    return String(h).trim();
  });

  const list = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const obj = {};
    let hasValue = false;
    for (let c = 0; c < headers.length; c++) {
      const key = headers[c];
      if (!key) continue;
      let val = row[c];
      if (val instanceof Date) {
        val = val.toISOString();
      } else {
        val = val === null || val === undefined ? '' : String(val);
      }
      if (val !== '') hasValue = true;
      obj[key] = val;
    }
    if (hasValue) list.push(obj);
  }
  return list;
}

function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
