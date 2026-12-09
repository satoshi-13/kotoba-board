/**
 * ことばボード - Google Apps Script バックエンド (Code.gs) v3
 * スプレッドシートにバインドして「ウェブアプリ」としてデプロイしてください。
 * プロジェクトの設定 > スクリプト プロパティ に「API_KEY」を設定する必要があります。
 *
 * v3 追加機能:
 * - images シートを自動作成し、AIで出力したふりかえり画像を記録（recordId）・場面ごとに紐付け管理
 * - 画像本体は Google ドライブの「ことばボード_ふりかえり画像」フォルダに自動保存
 */

const SHEET_CHILDREN = 'children';
const SHEET_RECORDS = 'records';
const SHEET_IMAGES = 'images';
const DRIVE_FOLDER_NAME = 'ことばボード_ふりかえり画像';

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
const IMAGES_HEADERS = [
  'imageId',
  'childId',
  'recordId',
  'sceneTag',
  'title',
  'memo',
  'driveFileId',
  'createdAt'
];

function doGet() {
  return createJsonResponse({
    ok: true,
    message: 'ことばボード API (v3) は稼働しています。POST リクエストで連携してください。'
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
    const imagesSheet = ensureSheetWithHeaders(ss, SHEET_IMAGES, IMAGES_HEADERS);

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
        const allImages = readSheetAsObjects(imagesSheet);

        return createJsonResponse({
          ok: true,
          syncedChildIds: syncedChildIds,
          syncedRecordIds: syncedRecordIds,
          children: allChildren,
          records: allRecords,
          images: allImages
        });
      } finally {
        lock.releaseLock();
      }
    }

    if (action === 'uploadImage') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const meta = payload.image || {};
        const dataUrl = payload.dataUrl || '';
        if (!meta.imageId || !dataUrl) {
          return createJsonResponse({ ok: false, error: '画像データが不足しています。' });
        }

        // すでに登録済みかチェック
        const existing = readSheetAsObjects(imagesSheet).find(function (row) {
          return row.imageId === String(meta.imageId);
        });
        if (existing) {
          return createJsonResponse({
            ok: true,
            imageId: existing.imageId,
            driveFileId: existing.driveFileId
          });
        }

        const folder = getOrCreateImageFolder();
        const parsed = parseDataUrl(dataUrl);
        const ext = parsed.mimeType.indexOf('png') >= 0 ? 'png' : 'jpg';
        const fileName = (meta.childId || 'child') + '_' + meta.imageId + '.' + ext;
        const blob = Utilities.newBlob(
          Utilities.base64Decode(parsed.base64),
          parsed.mimeType,
          fileName
        );
        const file = folder.createFile(blob);
        const driveFileId = file.getId();

        const rowItem = {
          imageId: String(meta.imageId),
          childId: String(meta.childId || ''),
          recordId: String(meta.recordId || ''),
          sceneTag: String(meta.sceneTag || ''),
          title: String(meta.title || ''),
          memo: String(meta.memo || ''),
          driveFileId: driveFileId,
          createdAt: String(meta.createdAt || new Date().toISOString())
        };
        upsertRowsById(imagesSheet, [rowItem], 'imageId');

        return createJsonResponse({
          ok: true,
          imageId: rowItem.imageId,
          driveFileId: driveFileId
        });
      } finally {
        lock.releaseLock();
      }
    }

    if (action === 'getImage') {
      const driveFileId = String(payload.driveFileId || '').trim();
      if (!driveFileId) {
        return createJsonResponse({ ok: false, error: 'driveFileId が指定されていません。' });
      }
      const file = DriveApp.getFileById(driveFileId);
      const blob = file.getBlob();
      const mimeType = blob.getContentType() || 'image/jpeg';
      const base64 = Utilities.base64Encode(blob.getBytes());
      return createJsonResponse({
        ok: true,
        dataUrl: 'data:' + mimeType + ';base64,' + base64
      });
    }

    if (action === 'deleteImage') {
      const lock = LockService.getScriptLock();
      lock.waitLock(15000);
      try {
        const imageId = String(payload.imageId || '').trim();
        if (!imageId) {
          return createJsonResponse({ ok: false, error: 'imageId が指定されていません。' });
        }
        const deletedDriveId = deleteRowById(imagesSheet, imageId, 'imageId', 'driveFileId');
        if (deletedDriveId) {
          try {
            DriveApp.getFileById(deletedDriveId).setTrashed(true);
          } catch (driveErr) {
            // すでに削除済み等の場合は無視
          }
        }
        return createJsonResponse({ ok: true, imageId: imageId });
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

function getOrCreateImageFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

function parseDataUrl(dataUrl) {
  const match = String(dataUrl).match(/^data:([^;]+);base64,(.+)$/);
  if (!match) {
    return { mimeType: 'image/jpeg', base64: String(dataUrl) };
  }
  return { mimeType: match[1], base64: match[2] };
}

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

function deleteRowById(sheet, idVal, idKey, returnColKey) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol === 0) return '';

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function (h) {
    return String(h).trim();
  });
  const idCol = headers.indexOf(idKey);
  const retCol = returnColKey ? headers.indexOf(returnColKey) : -1;
  if (idCol === -1) return '';

  for (let r = values.length - 1; r >= 1; r--) {
    if (String(values[r][idCol]).trim() === idVal) {
      const retVal = retCol >= 0 ? String(values[r][retCol] || '') : '';
      sheet.deleteRow(r + 1);
      return retVal;
    }
  }
  return '';
}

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
