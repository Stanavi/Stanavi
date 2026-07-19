/**
 * ================================================================
 * 941_タグマスター・WB候補接続読取テスト.gs
 * スタナビ｜タグマスター・WB候補接続の読取専用監査
 *
 * 実行関数：auditStanaviTagMasterAndWorkbenchConnectionReadOnly
 *
 * 確認内容：
 * - タグマスターが登録済み19・照合前11・保管104であること
 * - 登録済みタグIDがTG＋5桁で19件、一意であること
 * - WB_タグ候補の有効行が115件であること
 * - 登録済みタグへ接続された候補が61件であること
 * - 完全一致60件・同義語一致1件であること
 * - WBタグ候補IDと、WBレコード＋タグIDが重複していないこと
 * - 自動追加41件が未確認のままであること
 * - 既存の採用1件が保持されていること
 *
 * 安全境界：
 * - 読み取り専用
 * - シートへの書込み・削除・追加を行わない
 * - 939その他のファイル内関数へ依存しない
 * ================================================================
 */

const STANAVI_TAG_AUDIT_941 = Object.freeze({
  WORKBENCH_SPREADSHEET_ID:
    'REPLACE_WITH_WORKBENCH_SPREADSHEET_ID',
  WORKBENCH_SPREADSHEET_NAME: 'スタナビTEST',
  TAG_MASTER_SPREADSHEET_ID:
    'REPLACE_WITH_TAG_MASTER_SPREADSHEET_ID',
  MASTER_SHEET: '01_タグマスター',
  WB_TAG_SHEET: 'WB_タグ候補',
  MASTER_HEADER_ROW: 5,
  MASTER_DATA_START_ROW: 6,
  WB_HEADER_ROW: 3,
  WB_DATA_START_ROW: 4,
  EXPECTED: Object.freeze({
    masterRows: 134,
    registered: 19,
    pending: 11,
    hold: 104,
    activeWorkbenchTagRows: 115,
    linkedRows: 61,
    exactRows: 60,
    synonymRows: 1,
    autoRows: 41,
    adoptedRows: 1
  }),
  EXCLUDED_RECORD_STATES: Object.freeze([
    '無効', '削除', '除外', '対象外'
  ])
});

/**
 * タグマスターとWBタグ候補の接続状態を読み取り専用で確認する。
 */
function auditStanaviTagMasterAndWorkbenchConnectionReadOnly() {
  const wbSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  assertStanaviTagAuditTarget941_(wbSpreadsheet);

  const masterSpreadsheet = SpreadsheetApp.openById(
    STANAVI_TAG_AUDIT_941.TAG_MASTER_SPREADSHEET_ID
  );
  const masterSheet = masterSpreadsheet.getSheetByName(
    STANAVI_TAG_AUDIT_941.MASTER_SHEET
  );
  const tagSheet = wbSpreadsheet.getSheetByName(
    STANAVI_TAG_AUDIT_941.WB_TAG_SHEET
  );

  if (!masterSheet) {
    throw new Error('01_タグマスターが見つかりません。');
  }
  if (!tagSheet) {
    throw new Error('WB_タグ候補が見つかりません。');
  }

  const masterRows = readStanaviTagAuditRows941_(
    masterSheet,
    STANAVI_TAG_AUDIT_941.MASTER_HEADER_ROW,
    STANAVI_TAG_AUDIT_941.MASTER_DATA_START_ROW
  ).filter(function(row) {
    return String(row['候補管理ID'] || '').trim();
  });

  const activeTagRows = readStanaviTagAuditRows941_(
    tagSheet,
    STANAVI_TAG_AUDIT_941.WB_HEADER_ROW,
    STANAVI_TAG_AUDIT_941.WB_DATA_START_ROW
  ).filter(function(row) {
    return String(row['WBタグ候補ID'] || '').trim() &&
      isStanaviTagAuditActive941_(row);
  });

  const masterStateCounts = countStanaviTagAuditValues941_(
    masterRows,
    '状態'
  );
  const registeredMasterRows = masterRows.filter(function(row) {
    return String(row['状態'] || '').trim() === '登録済み';
  });
  const registeredTagIds = registeredMasterRows.map(function(row) {
    return String(row['タグID'] || '').trim();
  });
  const invalidRegisteredTagIds = registeredTagIds.filter(function(tagId) {
    return !/^TG\d{5}$/.test(tagId);
  });
  const duplicateMasterTagIds = findStanaviTagAuditDuplicates941_(
    registeredTagIds
  );

  const linkedRows = activeTagRows.filter(function(row) {
    return /^TG\d{5}$/.test(String(row['候補タグID'] || '').trim()) &&
      ['一致', '同義語一致'].indexOf(
        String(row['辞書照合状態'] || '').trim()
      ) !== -1;
  });
  const exactRows = linkedRows.filter(function(row) {
    return String(row['辞書照合状態'] || '').trim() === '一致';
  });
  const synonymRows = linkedRows.filter(function(row) {
    return String(row['辞書照合状態'] || '').trim() === '同義語一致';
  });
  const autoRows = activeTagRows.filter(function(row) {
    return String(row['WBタグ候補ID'] || '').indexOf('WBT-AUTO-') === 0;
  });
  const adoptedRows = activeTagRows.filter(function(row) {
    return String(row['採用状態'] || '').trim() === '採用';
  });

  const duplicateCandidateIds = findStanaviTagAuditDuplicates941_(
    activeTagRows.map(function(row) {
      return String(row['WBタグ候補ID'] || '').trim();
    })
  );
  const duplicateRecordTagPairs = findStanaviTagAuditDuplicates941_(
    linkedRows.map(function(row) {
      return String(row['WBレコードID'] || '').trim() + '|' +
        String(row['候補タグID'] || '').trim();
    })
  );
  const autoRowsNotUnconfirmed = autoRows.filter(function(row) {
    return String(row['採用状態'] || '').trim() !== '未確認' ||
      String(row['人間確認要否'] || '').trim() !== '必要';
  });

  const checks = [
    buildStanaviTagAuditCheck941_(
      'タグマスター行数',
      masterRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.masterRows
    ),
    buildStanaviTagAuditCheck941_(
      '登録済み件数',
      Number(masterStateCounts['登録済み'] || 0),
      STANAVI_TAG_AUDIT_941.EXPECTED.registered
    ),
    buildStanaviTagAuditCheck941_(
      '照合前件数',
      Number(masterStateCounts['照合前'] || 0),
      STANAVI_TAG_AUDIT_941.EXPECTED.pending
    ),
    buildStanaviTagAuditCheck941_(
      '保管件数',
      Number(masterStateCounts['保管'] || 0),
      STANAVI_TAG_AUDIT_941.EXPECTED.hold
    ),
    buildStanaviTagAuditCheck941_(
      '登録済みタグID件数',
      registeredTagIds.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.registered
    ),
    buildStanaviTagAuditCheck941_(
      '不正な登録済みタグID',
      invalidRegisteredTagIds.length,
      0
    ),
    buildStanaviTagAuditCheck941_(
      'タグマスターID重複',
      duplicateMasterTagIds.length,
      0
    ),
    buildStanaviTagAuditCheck941_(
      '有効WBタグ候補行数',
      activeTagRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.activeWorkbenchTagRows
    ),
    buildStanaviTagAuditCheck941_(
      '登録済みタグ接続行数',
      linkedRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.linkedRows
    ),
    buildStanaviTagAuditCheck941_(
      '完全一致行数',
      exactRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.exactRows
    ),
    buildStanaviTagAuditCheck941_(
      '同義語一致行数',
      synonymRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.synonymRows
    ),
    buildStanaviTagAuditCheck941_(
      '設備自動追加行数',
      autoRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.autoRows
    ),
    buildStanaviTagAuditCheck941_(
      '採用済み行数',
      adoptedRows.length,
      STANAVI_TAG_AUDIT_941.EXPECTED.adoptedRows
    ),
    buildStanaviTagAuditCheck941_(
      '未確認でない自動追加行',
      autoRowsNotUnconfirmed.length,
      0
    ),
    buildStanaviTagAuditCheck941_(
      'WBタグ候補ID重複',
      duplicateCandidateIds.length,
      0
    ),
    buildStanaviTagAuditCheck941_(
      'WBレコード＋タグID重複',
      duplicateRecordTagPairs.length,
      0
    )
  ];

  const failedChecks = checks.filter(function(check) {
    return check.ok !== true;
  });
  const output = {
    ok: failedChecks.length === 0,
    readOnly: true,
    spreadsheetId: wbSpreadsheet.getId(),
    masterSpreadsheetId: masterSpreadsheet.getId(),
    masterStateCounts: masterStateCounts,
    registeredTagIds: registeredTagIds,
    activeWorkbenchTagRows: activeTagRows.length,
    linkedRows: linkedRows.length,
    exactRows: exactRows.length,
    synonymRows: synonymRows.length,
    autoRows: autoRows.length,
    adoptedRows: adoptedRows.length,
    duplicateMasterTagIds: duplicateMasterTagIds,
    duplicateCandidateIds: duplicateCandidateIds,
    duplicateRecordTagPairs: duplicateRecordTagPairs,
    checks: checks,
    failedChecks: failedChecks,
    writesPerformed: false,
    message: failedChecks.length
      ? failedChecks.length + '項目が予定値と一致しません。'
      : 'タグマスターとWBタグ候補の接続を読み取り専用で確認しました。'
  };

  console.log(JSON.stringify(output, null, 2));
  if (!output.ok) {
    throw new Error(
      'タグマスター・WB候補接続監査に失敗しました。\n' +
      failedChecks.map(function(check) {
        return check.name + ': 実際 ' + check.actual +
          '／予定 ' + check.expected;
      }).join('\n')
    );
  }
  return output;
}

function assertStanaviTagAuditTarget941_(spreadsheet) {
  if (
    spreadsheet.getId() !==
      STANAVI_TAG_AUDIT_941.WORKBENCH_SPREADSHEET_ID ||
    spreadsheet.getName() !==
      STANAVI_TAG_AUDIT_941.WORKBENCH_SPREADSHEET_NAME
  ) {
    throw new Error(
      'スタナビTESTのGASプロジェクトで実行してください。'
    );
  }
}

function readStanaviTagAuditRows941_(sheet, headerRow, dataStartRow) {
  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (lastColumn < 1 || lastRow < dataStartRow) return [];

  const headers = sheet.getRange(
    headerRow,
    1,
    1,
    lastColumn
  ).getDisplayValues()[0].map(function(value) {
    return String(value || '').trim();
  });
  const values = sheet.getRange(
    dataStartRow,
    1,
    lastRow - dataStartRow + 1,
    lastColumn
  ).getDisplayValues();

  return values.filter(function(row) {
    return row.some(function(value) {
      return String(value || '').trim();
    });
  }).map(function(row) {
    const object = {};
    headers.forEach(function(header, index) {
      if (header) object[header] = row[index];
    });
    return object;
  });
}

function isStanaviTagAuditActive941_(row) {
  return STANAVI_TAG_AUDIT_941.EXCLUDED_RECORD_STATES.indexOf(
    String(row['レコード状態'] || '').trim()
  ) === -1;
}

function countStanaviTagAuditValues941_(rows, header) {
  return rows.reduce(function(result, row) {
    const value = String(row[header] || '').trim() || '(空)';
    result[value] = (result[value] || 0) + 1;
    return result;
  }, {});
}

function findStanaviTagAuditDuplicates941_(values) {
  const counts = {};
  (values || []).forEach(function(value) {
    const key = String(value || '').trim();
    if (!key) return;
    counts[key] = (counts[key] || 0) + 1;
  });
  return Object.keys(counts).filter(function(key) {
    return counts[key] > 1;
  }).map(function(key) {
    return {value: key, count: counts[key]};
  });
}

function buildStanaviTagAuditCheck941_(name, actual, expected) {
  return {
    name: name,
    actual: actual,
    expected: expected,
    ok: actual === expected
  };
}
