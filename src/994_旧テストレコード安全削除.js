/**
 * ================================================================
 * 994_旧テストレコード安全削除.gs
 * スタナビ｜特定済み旧テストレコードの監査・安全削除
 *
 * 対象：
 *   入力案件ID  INTEST20260715042711
 *   WBレコードID WRTEST20260715042711
 *
 * 行番号では判定しない。上記IDとの完全一致だけを対象にする。
 * スタナビTEST以外では実行を拒否する。
 * ================================================================
 */
const STANAVI_OLD_TEST_DELETE_994 = Object.freeze({
  SPREADSHEET_ID: 'REPLACE_WITH_WORKBENCH_SPREADSHEET_ID',
  SPREADSHEET_NAME: 'スタナビTEST',
  JOB_ID: 'INTEST20260715042711',
  RECORD_ID: 'WRTEST20260715042711'
});

/** 読取専用。削除前に必ずこちらを実行する。 */
function auditStanaviOldTestRecord994() {
  const ss = assertStanaviOldTestDeleteTarget994_();
  const report = collectStanaviOldTestRows994_(ss);
  report.ok = report.totalMatchedRows > 0 && report.mismatches.length === 0;
  report.readOnly = true;
  report.message = report.ok
    ? '対象IDに完全一致する関連行を確認しました。まだ削除していません。'
    : '削除条件を満たしません。deleteStanaviOldTestRecord994は実行しないでください。';
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 監査に合格した場合だけ削除する。
 * 対象IDと矛盾する関連行が1件でもあれば、削除前に停止する。
 */
function deleteStanaviOldTestRecord994() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) {
    throw new Error('別の保存・更新処理が実行中です。削除は行いませんでした。時間をおいて再実行してください。');
  }
  try {
    const ss = assertStanaviOldTestDeleteTarget994_();
    const before = collectStanaviOldTestRows994_(ss);
    if (!before.totalMatchedRows) {
      throw new Error('対象テストレコードは見つかりません。削除は行いませんでした。');
    }
    if (before.mismatches.length) {
      throw new Error('対象IDと矛盾する関連行があります。削除は行いませんでした。\n' + JSON.stringify(before.mismatches));
    }

    const deletedBySheet = {};
    before.sheets.forEach(function(item) {
      if (!item.rows.length) return;
      const sheet = ss.getSheetByName(item.sheetName);
      const rowNumbers = item.rows.map(function(row) { return row.row; }).sort(function(a, b) { return b - a; });
      rowNumbers.forEach(function(rowNumber) { sheet.deleteRow(rowNumber); });
      deletedBySheet[item.sheetName] = rowNumbers.length;
    });
    SpreadsheetApp.flush();

    const after = collectStanaviOldTestRows994_(ss);
    if (after.totalMatchedRows !== 0) {
      throw new Error('削除後も対象IDの行が残っています。残存 ' + after.totalMatchedRows + '件');
    }

    const result = {
      ok: true,
      deletedJobId: STANAVI_OLD_TEST_DELETE_994.JOB_ID,
      deletedRecordId: STANAVI_OLD_TEST_DELETE_994.RECORD_ID,
      deletedRowCount: before.totalMatchedRows,
      deletedBySheet: deletedBySheet,
      remainingMatchedRows: 0,
      message: '指定したテストIDに完全一致する関連行だけを削除しました。'
    };
    console.log(JSON.stringify(result, null, 2));
    return result;
  } finally {
    lock.releaseLock();
  }
}

function assertStanaviOldTestDeleteTarget994_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getId() !== STANAVI_OLD_TEST_DELETE_994.SPREADSHEET_ID ||
      ss.getName() !== STANAVI_OLD_TEST_DELETE_994.SPREADSHEET_NAME) {
    throw new Error('削除対象はスタナビTESTだけです。現在: ' + ss.getName() + ' / ' + ss.getId());
  }
  return ss;
}

function collectStanaviOldTestRows994_(ss) {
  const sheetNames = [
    STANAVI_WB_IMPORT.SHEETS.JOB,
    STANAVI_WB_IMPORT.SHEETS.BASIC,
    STANAVI_WB_IMPORT.SHEETS.SOURCE,
    STANAVI_WB_IMPORT.SHEETS.MATCH,
    STANAVI_WB_EXPANSION.SHEETS.ACCESS,
    STANAVI_WB_EXPANSION.SHEETS.PRICE,
    STANAVI_WB_EXPANSION.SHEETS.TAG,
    STANAVI_WB_EXPANSION.SHEETS.CONDITION,
    STANAVI_WB_EXPANSION.SHEETS.NOTE
  ];
  const dataStartRow = Number(STANAVI_WB_IMPORT.DATA_START_ROW || 4);
  const report = {
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    targetJobId: STANAVI_OLD_TEST_DELETE_994.JOB_ID,
    targetRecordId: STANAVI_OLD_TEST_DELETE_994.RECORD_ID,
    sheets: [],
    mismatches: [],
    totalMatchedRows: 0
  };

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      report.mismatches.push({sheetName: sheetName, reason: 'シート不存在'});
      report.sheets.push({sheetName: sheetName, exists: false, rows: []});
      return;
    }
    const headers = getStanaviWbImportHeaders_(sheet);
    const jobIndex = headers.indexOf('入力案件ID');
    const recordIndex = headers.indexOf('WBレコードID');
    const rows = [];
    const count = Math.max(sheet.getLastRow() - dataStartRow + 1, 0);
    const values = count ? sheet.getRange(dataStartRow, 1, count, headers.length).getDisplayValues() : [];

    values.forEach(function(row, index) {
      const jobId = jobIndex >= 0 ? String(row[jobIndex] || '').trim() : '';
      const recordId = recordIndex >= 0 ? String(row[recordIndex] || '').trim() : '';
      const jobMatch = jobId === STANAVI_OLD_TEST_DELETE_994.JOB_ID;
      const recordMatch = recordId === STANAVI_OLD_TEST_DELETE_994.RECORD_ID;
      if (!jobMatch && !recordMatch) return;

      const found = {
        row: dataStartRow + index,
        inputCaseId: jobId,
        recordId: recordId
      };
      rows.push(found);
      report.totalMatchedRows++;

      if (jobId && !jobMatch) {
        report.mismatches.push({sheetName: sheetName, row: found.row, reason: 'WBレコードIDは一致するが入力案件IDが異なる', inputCaseId: jobId, recordId: recordId});
      }
      if (recordId && !recordMatch) {
        report.mismatches.push({sheetName: sheetName, row: found.row, reason: '入力案件IDは一致するがWBレコードIDが異なる', inputCaseId: jobId, recordId: recordId});
      }
    });
    report.sheets.push({sheetName: sheetName, exists: true, rows: rows});
  });
  return report;
}
