/**
 * ================================================================
 * 980_駅路線接続総合テスト.gs
 * スタナビ｜WBアクセス 駅路線ID保存 総合テスト
 *
 * 実行関数：
 *   test149_StanaviAccessStationRouteId()
 *
 * 1回の実行で確認する内容：
 * - WB_アクセスの追加2列が存在する
 * - 正常な駅路線レコードIDを145で一意確認できる
 * - 150保存時に正式な事業者名・路線名・駅名を引用する
 * - 確認済み＋有効＋IDありで人間確認要否が不要になる
 * - 意図的失敗時にアクセス領域が完全復元される
 * - 不正IDを拒否する
 * - 不正ID試験後も開始前状態が維持される
 * - テストデータを残さない
 * ================================================================
 */

function test149_StanaviAccessStationRouteId() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const results = [];
  const testRecordId = 'SR000250';

  let recordId = '';
  let inputCaseId = '';
  let definitions = null;
  let initialSnapshot = null;
  let temporaryFixture = false;

  function check_(name, condition, detail) {
    const passed = condition === true;

    results.push({
      name: name,
      passed: passed,
      detail: detail || ''
    });

    if (!passed) {
      throw new Error(
        'FAIL: ' + name +
        (detail ? ' / ' + detail : '')
      );
    }
  }

  try {
    const target = getStanavi149TargetRecord_(ss);
    recordId = target.recordId;
    inputCaseId = target.inputCaseId;
    temporaryFixture = target.temporaryFixture === true;

    check_(
      'テスト対象：WBレコードIDを取得',
      Boolean(recordId)
    );

    const accessSheet = ss.getSheetByName(
      STANAVI_WB_READ_API.SHEETS.ACCESS
    );

    if (!accessSheet) {
      throw new Error('WB_アクセスシートが見つかりません。');
    }

    const headers = getStanaviWbImportHeaders_(accessSheet);

    [
      '駅路線レコードID',
      '鉄道事業者正式名'
    ].forEach(function(header) {
      check_(
        '追加列：' + header,
        headers.indexOf(header) !== -1
      );
    });

    check_(
      '145接続：検索関数が存在',
      typeof searchStanaviStationRouteCandidates === 'function'
    );

    check_(
      '150接続：アクセス保存関数が存在',
      typeof saveStanaviReviewWorkbenchAccess_ === 'function'
    );

    definitions = getStanaviReviewWorkbenchSaveAreaDefinitions_();
    initialSnapshot = captureStanaviReviewWorkbenchSaveSnapshot_(
      ss,
      recordId,
      definitions
    );

    const master = getStanaviReviewStationRouteById_(testRecordId);

    check_(
      '正常ID：145で一意確認',
      master.recordId === testRecordId
    );

    check_(
      '正常ID：JR山手線新宿を取得',
      master.operatorFormalName === '東日本旅客鉄道株式会社' &&
      master.routeFormalName === '山手線' &&
      master.stationName === '新宿'
    );

    let intentionalFailureMessage = '';

    try {
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          saveStanaviReviewWorkbenchAccess_(
            ss,
            recordId,
            inputCaseId,
            [
              {
                accessId: '',
                stationRouteRecordId: testRecordId,
                stationName: '誤入力駅名',
                routeName: '誤入力路線名',
                walkMinutes: '5',
                representative: '代表',
                displayOrder: '1',
                confirmationState: '確認済み',
                recordState: '有効'
              }
            ],
            new Date()
          );

          SpreadsheetApp.flush();

          const savedRows = getStanavi149AccessRows_(
            accessSheet,
            recordId
          );

          const saved = savedRows.find(function(row) {
            return String(
              row['駅路線レコードID'] || ''
            ).trim() === testRecordId;
          });

          check_(
            '正常保存：駅路線レコードIDを保存',
            Boolean(saved)
          );

          check_(
            '正常保存：鉄道事業者正式名を引用',
            saved['鉄道事業者正式名'] ===
              '東日本旅客鉄道株式会社'
          );

          check_(
            '正常保存：路線正式名を引用',
            saved['路線名確定候補'] === '山手線'
          );

          check_(
            '正常保存：駅正式名を引用',
            saved['駅名確定候補'] === '新宿'
          );

          check_(
            '正常保存：人間確認要否を不要に設定',
            saved['人間確認要否'] === '不要'
          );

          check_(
            '正常保存：徒歩・代表・順序を保持',
            Number(saved['徒歩分数候補']) === 5 &&
            saved['代表駅候補'] === '代表' &&
            Number(saved['表示順']) === 1
          );

          throw new Error('149意図的ロールバック');
        }
      );
    } catch (error) {
      intentionalFailureMessage = String(
        error.message || error
      );
    }

    check_(
      'ロールバック：意図的失敗を検出',
      intentionalFailureMessage.indexOf(
        '149意図的ロールバック'
      ) !== -1
    );

    check_(
      'ロールバック：全領域復元通知',
      intentionalFailureMessage.indexOf(
        '全領域を開始前状態へ復元'
      ) !== -1
    );

    const afterValidRollback =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    check_(
      'ロールバック：正常ID試験後に完全復元',
      compareStanavi149Snapshots_(
        initialSnapshot,
        afterValidRollback
      )
    );

    let invalidIdMessage = '';

    try {
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          saveStanaviReviewWorkbenchAccess_(
            ss,
            recordId,
            inputCaseId,
            [
              {
                accessId: '',
                stationRouteRecordId: 'SR999999',
                stationName: '不正駅',
                routeName: '不正線',
                walkMinutes: '7',
                representative: '候補',
                displayOrder: '1',
                confirmationState: '確認済み',
                recordState: '有効'
              }
            ],
            new Date()
          );

          return { ok: true };
        }
      );
    } catch (error) {
      invalidIdMessage = String(
        error.message || error
      );
    }

    check_(
      '不正ID：存在しないIDを拒否',
      invalidIdMessage.indexOf(
        '一意に確認できません'
      ) !== -1
    );

    const afterInvalidId =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    check_(
      '不正ID：試験後も開始前状態を維持',
      compareStanavi149Snapshots_(
        initialSnapshot,
        afterInvalidId
      )
    );

  } finally {
    if (
      definitions &&
      initialSnapshot &&
      recordId
    ) {
      restoreStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions,
        initialSnapshot
      );

      SpreadsheetApp.flush();
    }
  }

  const finalSnapshot =
    definitions && initialSnapshot && recordId
      ? captureStanaviReviewWorkbenchSaveSnapshot_(
          ss,
          recordId,
          definitions
        )
      : null;

  if (finalSnapshot) {
    check_(
      '最終確認：テスト終了後に完全復元',
      compareStanavi149Snapshots_(
        initialSnapshot,
        finalSnapshot
      )
    );
  }

  if (temporaryFixture && recordId) {
    deleteStanavi149TemporaryFixture_(
      ss,
      recordId,
      inputCaseId
    );

    SpreadsheetApp.flush();

    check_(
      '最終確認：一時WBレコードを完全削除',
      !hasStanavi149RecordAnywhere_(ss, recordId)
    );
  }

  const failed = results.filter(function(result) {
    return !result.passed;
  });

  const report = {
    ok: failed.length === 0,
    test: '980_駅路線接続総合テスト',
    checked: results.length,
    passed: results.length - failed.length,
    failed: failed.length,
    testRecordId: testRecordId,
    results: results,
    message: failed.length ? 'FAIL' : 'PASS'
  };

  console.log(JSON.stringify(report, null, 2));

  SpreadsheetApp.getUi().alert(
    'WBアクセス 駅路線ID総合テスト',
    report.ok
      ? [
          'PASS',
          '',
          '確認項目: ' + report.checked + '件',
          '失敗: 0件',
          'テストデータ残存: 0件'
        ].join('\n')
      : [
          'FAIL',
          '',
          '失敗: ' + report.failed + '件',
          '実行ログを確認してください。'
        ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return report;
}

function getStanavi149TargetRecord_(ss) {
  const basicSheet = ss.getSheetByName(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );

  if (!basicSheet) {
    throw new Error('WB_基本シートが見つかりません。');
  }

  const headers = getStanaviWbImportHeaders_(basicSheet);
  const recordColumn = headers.indexOf('WBレコードID') + 1;
  const inputColumn = headers.indexOf('入力案件ID') + 1;

  if (!recordColumn || !inputColumn) {
    throw new Error('WB_基本の識別子列が不足しています。');
  }

  const rowCount = Math.max(
    basicSheet.getLastRow() -
      STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );

  if (rowCount) {
    const values = basicSheet
      .getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        1,
        rowCount,
        headers.length
      )
      .getDisplayValues();

    for (let index = 0; index < values.length; index++) {
      const recordId = String(
        values[index][recordColumn - 1] || ''
      ).trim();

      if (recordId) {
        return {
          recordId: recordId,
          inputCaseId: String(
            values[index][inputColumn - 1] || ''
          ).trim(),
          temporaryFixture: false
        };
      }
    }
  }

  return createStanavi149TemporaryFixture_(ss, basicSheet, headers);
}

function createStanavi149TemporaryFixture_(
  ss,
  basicSheet,
  headers
) {
  const timestamp = Utilities.formatDate(
    new Date(),
    'Asia/Tokyo',
    'yyyyMMddHHmmss'
  );

  const recordId = 'WRTEST' + timestamp;
  const inputCaseId = 'INTEST' + timestamp;
  const now = new Date();
  const record = {};

  headers.forEach(function(header) {
    record[header] = '';
  });

  /*
   * 一時レコードはテスト対象を識別するための最小項目だけを書く。
   *
   * WB_基本には開発時期ごとに入力規則が更新された列があるため、
   * テスト側から状態値を大量に書くと、現行入力規則との差異で
   * setValues() 全体が拒否される可能性がある。
   */
  Object.assign(record, {
    'WBレコードID': recordId,
    '入力案件ID': inputCaseId,
    'スタジオ名取得値': '149総合テスト一時レコード',
    '作成日時': now,
    '保管日時': now,
    '最終更新日時': now
  });

  const output = headers.map(function(header) {
    return record[header] === undefined
      ? ''
      : record[header];
  });

  const rowNumber = Math.max(
    basicSheet.getLastRow() + 1,
    STANAVI_WB_READ_API.DATA_START_ROW
  );

  basicSheet
    .getRange(rowNumber, 1, 1, headers.length)
    .setValues([output]);

  SpreadsheetApp.flush();

  return {
    recordId: recordId,
    inputCaseId: inputCaseId,
    temporaryFixture: true
  };
}

function deleteStanavi149TemporaryFixture_(
  ss,
  recordId,
  inputCaseId
) {
  const sheetNames = [
    'WB_アクセス',
    'WB_料金',
    'WB_タグ候補',
    'WB_利用条件',
    'WB_補足注意',
    'WB_情報根拠',
    'WB_照合',
    'WB_基本'
  ];

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet || sheet.getLastRow() < 4) {
      return;
    }

    const headers = getStanaviWbImportHeaders_(sheet);
    const recordColumn =
      headers.indexOf('WBレコードID') + 1;
    const inputColumn =
      headers.indexOf('入力案件ID') + 1;

    const rowCount = sheet.getLastRow() - 3;
    const values = sheet
      .getRange(4, 1, rowCount, headers.length)
      .getDisplayValues();

    for (
      let index = values.length - 1;
      index >= 0;
      index--
    ) {
      const sameRecord =
        recordColumn &&
        String(
          values[index][recordColumn - 1] || ''
        ).trim() === recordId;

      const sameInput =
        inputColumn &&
        String(
          values[index][inputColumn - 1] || ''
        ).trim() === inputCaseId;

      if (sameRecord || sameInput) {
        sheet.deleteRow(index + 4);
      }
    }
  });
}

function hasStanavi149RecordAnywhere_(
  ss,
  recordId
) {
  return [
    'WB_アクセス',
    'WB_料金',
    'WB_タグ候補',
    'WB_利用条件',
    'WB_補足注意',
    'WB_情報根拠',
    'WB_照合',
    'WB_基本'
  ].some(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet || sheet.getLastRow() < 4) {
      return false;
    }

    const headers = getStanaviWbImportHeaders_(sheet);
    const recordColumn =
      headers.indexOf('WBレコードID') + 1;

    if (!recordColumn) {
      return false;
    }

    return sheet
      .getRange(
        4,
        recordColumn,
        sheet.getLastRow() - 3,
        1
      )
      .getDisplayValues()
      .some(function(row) {
        return String(row[0] || '').trim() === recordId;
      });
  });
}

function getStanavi149AccessRows_(sheet, recordId) {
  const headers = getStanaviWbImportHeaders_(sheet);
  const rowCount = Math.max(
    sheet.getLastRow() -
      STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );

  if (!rowCount) {
    return [];
  }

  return sheet
    .getRange(
      STANAVI_WB_READ_API.DATA_START_ROW,
      1,
      rowCount,
      headers.length
    )
    .getValues()
    .map(function(values) {
      const row = {};

      headers.forEach(function(header, index) {
        row[header] = values[index];
      });

      return row;
    })
    .filter(function(row) {
      return String(
        row['WBレコードID'] || ''
      ).trim() === String(recordId || '').trim();
    });
}

function compareStanavi149Snapshots_(left, right) {
  return JSON.stringify(
    normalizeStanavi149Snapshot_(left)
  ) === JSON.stringify(
    normalizeStanavi149Snapshot_(right)
  );
}

function normalizeStanavi149Snapshot_(snapshot) {
  return (snapshot || []).map(function(area) {
    return {
      key: area.key,
      sheetName: area.sheetName,
      rows: (area.rows || []).map(function(row) {
        return {
          rowNumber: row.rowNumber,
          values: (row.values || []).map(function(value) {
            return value instanceof Date
              ? value.getTime()
              : value;
          }),
          formulas: row.formulas
        };
      })
    };
  });
}
