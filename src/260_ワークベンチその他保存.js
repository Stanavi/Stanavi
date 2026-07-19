/**
 * スタナビ｜ワークベンチその他保存（安全版）
 *
 * 旧版の「空配列で既存行を消去」は禁止。
 * 利用条件・補足注意は、既存行の判定列だけを更新する。
 */
function saveStanaviReviewWorkbenchOther_(ss, recordId, inputCaseId, other, now) {
  const input = other || {};
  const savedAt = now instanceof Date ? now : new Date();

  saveStanaviReviewWorkbenchOtherDecisionRows_(
    ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.CONDITION),
    recordId,
    Array.isArray(input.conditions) ? input.conditions : [],
    'WB条件ID',
    ['確認状態', 'レコード状態'],
    savedAt
  );

  saveStanaviReviewWorkbenchOtherDecisionRows_(
    ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.NOTE),
    recordId,
    Array.isArray(input.notes) ? input.notes : [],
    'WB情報ID',
    ['確認状態', 'レコード状態'],
    savedAt
  );
}

function saveStanaviReviewWorkbenchOtherDecisionRows_(
  sheet,
  recordId,
  rows,
  idHeader,
  editableHeaders,
  now
) {
  if (!sheet) {
    throw new Error('利用条件・補足注意の保存先シートが見つかりません。');
  }

  // 空配列は「変更なし」。既存行を削除・クリアしない。
  if (!rows.length) return;

  const headers = getStanaviWbImportHeaders_(sheet);
  const recordIdColumn = headers.indexOf('WBレコードID');
  const idColumn = headers.indexOf(idHeader);

  if (recordIdColumn === -1 || idColumn === -1) {
    throw new Error(sheet.getName() + ' に必要なID列がありません。');
  }

  const count = Math.max(
    sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );

  const values = count
    ? sheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        1,
        count,
        headers.length
      ).getValues()
    : [];

  const existingById = {};

  values.forEach(function(row, index) {
    if (
      String(row[recordIdColumn] || '').trim() !==
      String(recordId || '').trim()
    ) {
      return;
    }

    existingById[String(row[idColumn] || '').trim()] = {
      rowNumber: STANAVI_WB_READ_API.DATA_START_ROW + index,
      values: row
    };
  });

  rows.forEach(function(inputRow) {
    const id = String((inputRow || {}).id || '').trim();
    const existing = existingById[id];

    if (!id || !existing) {
      throw new Error(sheet.getName() + ' の対象行が見つかりません: ' + id);
    }

    const output = existing.values.slice();

    editableHeaders.forEach(function(header) {
      const column = headers.indexOf(header);

      if (
        column === -1 ||
        !Object.prototype.hasOwnProperty.call(inputRow, header)
      ) {
        return;
      }

      output[column] = normalizeStanaviReviewOtherDecision_(
        header,
        inputRow[header]
      );
    });

    const recordStateColumn = headers.indexOf('レコード状態');
    const confirmationColumn = headers.indexOf('確認状態');
    if (
      recordStateColumn !== -1 && confirmationColumn !== -1 &&
      String(output[recordStateColumn] || '').trim() === '無効'
    ) {
      output[confirmationColumn] = '対象外';
    }

    const stateColumn = headers.indexOf('確認状態');
    const humanReviewColumn = headers.indexOf('人間確認要否');

    if (stateColumn !== -1 && humanReviewColumn !== -1) {
      const state = String(output[stateColumn] || '').trim();
      output[humanReviewColumn] =
        state === '確認済み' || state === '対象外' ? '不要' : '必要';
    }

    const updatedColumn = headers.indexOf('最終更新日時');
    if (updatedColumn !== -1) {
      output[updatedColumn] = now;
    }

    sheet.getRange(existing.rowNumber, 1, 1, headers.length).setValues([output]);
  });
}

function normalizeStanaviReviewOtherDecision_(header, value) {
  const text = String(value == null ? '' : value).trim();

  if (header === '確認状態') {
    return ['未確認', '確認中', '確認済み', '要再確認', '対象外'].indexOf(text) !== -1
      ? text
      : '未確認';
  }

  if (header === 'レコード状態') {
    return text === '無効' ? '無効' : '有効';
  }

  return text;
}

/**
 * 引数なしで実行できる読み取り専用診断。
 * 内容欄が空の行をWBレコードIDごとに集計する。
 * 書き込み・削除・復元はしない。
 */
function diagnoseStanaviReviewWorkbenchOtherRecovery(recordId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetId = String(recordId || '').trim();

  const conditions = diagnoseStanaviReviewWorkbenchOtherSheetRecovery_(
    ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.CONDITION),
    targetId,
    ['条件内容取得値', '条件内容確定候補']
  );

  const notes = diagnoseStanaviReviewWorkbenchOtherSheetRecovery_(
    ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.NOTE),
    targetId,
    ['内容取得値', '内容確定候補']
  );

  const result = {
    ok: true,
    mode: targetId ? '対象案件読取' : '全件読取',
    recordId: targetId,
    message: targetId
      ? '指定案件の内容欄を読み取りました。'
      : '内容欄が空の行をWBレコードIDごとに集計しました。',
    conditions: conditions,
    notes: notes
  };

  Logger.log(JSON.stringify(result));
  return result;
}

function diagnoseStanaviReviewWorkbenchOtherSheetRecovery_(
  sheet,
  targetId,
  contentHeaders
) {
  if (!sheet) {
    return {
      sheet: '',
      rows: 0,
      blankContentRows: 0,
      suspiciousRecords: [],
      message: 'シートなし'
    };
  }

  const headers = getStanaviWbImportHeaders_(sheet);
  const recordIdColumn = headers.indexOf('WBレコードID');
  const contentColumns = contentHeaders
    .map(function(header) {
      return headers.indexOf(header);
    })
    .filter(function(column) {
      return column !== -1;
    });

  if (recordIdColumn === -1) {
    throw new Error(sheet.getName() + ' にWBレコードID列がありません。');
  }

  if (!contentColumns.length) {
    throw new Error(sheet.getName() + ' に内容列がありません。');
  }

  const count = Math.max(
    sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );

  const values = count
    ? sheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        1,
        count,
        headers.length
      ).getDisplayValues()
    : [];

  const targetRows = targetId
    ? values.filter(function(row) {
        return String(row[recordIdColumn] || '').trim() === targetId;
      })
    : values;

  const records = {};

  targetRows.forEach(function(row) {
    const currentRecordId = String(row[recordIdColumn] || '').trim();
    if (!currentRecordId) return;

    if (!records[currentRecordId]) {
      records[currentRecordId] = {
        recordId: currentRecordId,
        rows: 0,
        blankContentRows: 0
      };
    }

    records[currentRecordId].rows += 1;

    const isBlank = contentColumns.every(function(column) {
      return !String(row[column] || '').trim();
    });

    if (isBlank) {
      records[currentRecordId].blankContentRows += 1;
    }
  });

  const recordList = Object.keys(records).map(function(key) {
    return records[key];
  });

  const suspiciousRecords = recordList.filter(function(record) {
    return record.blankContentRows > 0;
  });

  return {
    sheet: sheet.getName(),
    rows: targetRows.length,
    blankContentRows: suspiciousRecords.reduce(function(total, record) {
      return total + record.blankContentRows;
    }, 0),
    suspiciousRecords: suspiciousRecords
  };
}
