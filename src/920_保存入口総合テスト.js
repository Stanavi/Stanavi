/**
 * ================================================================
 * 920_保存入口総合テスト.gs
 * スタナビ｜審査ワークベンチ保存入口 総合テスト
 *
 * 実行関数：
 *   test198_StanaviReviewWorkbenchSaveEntry()
 *
 * 1回の実行で確認する内容：
 * - 保存対象6領域の定義
 * - 220（基本）/ 230（アクセス）/ 240（料金）/ 250（設備）/ 260（その他）の責務分離
 * - 正常終了時の戻り値確定
 * - 基本・設備・アクセス・その他変更後の意図的失敗
 * - 失敗原因の通知
 * - basic / access / price / tag / condition / note のrollback
 * - 新規行を残さない
 * - 空配列保存の正常終了
 * - テスト終了後の完全復元
 *
 * 注意：
 * - WB_基本に実データがなければ、一時案件を自動作成する
 * - 一時案件はテスト終了時に削除する
 * - 実データ・既存見出し・入力規則は変更しない
 * ================================================================
 */

function test198_StanaviReviewWorkbenchSaveEntry() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const results = [];

  let recordId = '';
  let inputCaseId = '';
  let definitions = null;
  let initialSnapshot = null;
  let temporaryBasicRow = 0;

  function check_(name, condition, detail) {
    const passed = condition === true;

    results.push({
      name: name,
      passed: passed,
      detail: detail || ''
    });

    if (!passed) {
      throw new Error(
        'FAIL: ' +
        name +
        (detail ? ' / ' + detail : '')
      );
    }
  }

  try {
    const target =
      getStanavi198TargetRecord_(ss);

    recordId = target.recordId;
    inputCaseId = target.inputCaseId;
    temporaryBasicRow =
      target.temporaryBasicRow || 0;

    check_(
      'テスト対象：WBレコードIDを取得',
      Boolean(recordId)
    );

    definitions =
      getStanaviReviewWorkbenchSaveAreaDefinitions_();

    initialSnapshot =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    const keys = definitions.map(
      function(definition) {
        return definition.key;
      }
    );

    check_(
      '拡張枠：領域定義が配列',
      Array.isArray(definitions)
    );

    [
      'basic',
      'access',
      'price',
      'tag',
      'condition',
      'note'
    ].forEach(function(key) {
      check_(
        'Snapshot対象：' + key,
        keys.indexOf(key) !== -1
      );
    });

    check_(
      '保存入口：総合保存名を使用',
      typeof saveStanaviReviewWorkbenchAll ===
        'function'
    );

    check_(
      '保存入口：旧基本保存名を廃止',
      typeof saveStanaviReviewWorkbenchBasic ===
        'undefined'
    );

    check_(
      '責務分離：130基本保存を使用',
      typeof saveStanaviReviewWorkbenchBasic_ ===
        'function'
    );

    check_(
      '責務分離：150アクセス保存を使用',
      typeof saveStanaviReviewWorkbenchAccess_ ===
        'function'
    );

    check_(
      '責務分離：160料金保存を使用',
      typeof saveStanaviReviewWorkbenchPrices_ ===
        'function'
    );

    check_(
      '責務分離：170設備保存を使用',
      typeof saveStanaviReviewWorkbenchEquipment_ ===
        'function'
    );

    check_(
      '責務分離：180その他保存を使用',
      typeof saveStanaviReviewWorkbenchOther_ ===
        'function'
    );

    // ------------------------------------------------------------
    // 正常系：トランザクションの戻り値確定
    // ------------------------------------------------------------
    const success =
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          return {
            ok: true,
            marker: '198_SUCCESS'
          };
        }
      );

    check_(
      '正常系：成功結果を確定',
      success.ok === true &&
      success.marker === '198_SUCCESS'
    );

    // ------------------------------------------------------------
    // 異常系：複数領域変更後に意図的失敗
    // ------------------------------------------------------------
    let failureMessage = '';

    try {
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          const basicSheet = ss.getSheetByName(
            STANAVI_WB_READ_API.SHEETS.BASIC
          );

          saveStanaviReviewWorkbenchBasic_(
            basicSheet,
            recordId,
            {
              studioName:
                '198変更禁止スタジオ'
            },
            new Date()
          );

          saveStanaviReviewWorkbenchEquipment_(
            basicSheet,
            recordId,
            {
              naturalLight: 'なし',
              wifi: 'あり'
            }
          );

          saveStanaviReviewWorkbenchAccess_(
            ss,
            recordId,
            inputCaseId,
            [
              {
                accessId:
                  '',
                stationName:
                  '198変更禁止駅',
                routeName:
                  '198変更禁止線',
                walkMinutes: '8分',
                representative: '代表',
                displayOrder: '1',
                confirmationState:
                  '確認済み',
                recordState: '有効'
              }
            ],
            new Date()
          );

          saveStanaviReviewWorkbenchOther_(
            ss,
            recordId,
            inputCaseId,
            {
              tags: [
                {
                  id:
                    'WBT-198-ROLLBACK-TEST',
                  candidateType: '特徴',
                  aiTerm:
                    '198変更禁止タグ',
                  normalizedTerm:
                    '198変更禁止タグ',
                  dictionaryMatchState:
                    '一致',
                  adoptionState: '採用',
                  humanReviewRequired:
                    '不要',
                  recordState: '有効'
                }
              ],
              conditions: [
                {
                  id:
                    'WBC-198-ROLLBACK-TEST',
                  targetField: '駐車場',
                  conditionType: '要予約',
                  collectedValue:
                    '198変更禁止条件',
                  confirmedCandidate:
                    '198変更禁止条件',
                  publishCandidate: '可',
                  cardCandidate: '可',
                  confirmationState:
                    '確認済み',
                  humanReviewRequired:
                    '不要',
                  recordState: '有効'
                }
              ],
              notes: [
                {
                  id:
                    'WBN-198-ROLLBACK-TEST',
                  informationType:
                    '審査注意',
                  targetField: '公式URL',
                  collectedValue:
                    '198変更禁止補足',
                  confirmedCandidate:
                    '198変更禁止補足',
                  publishCandidate: '不可',
                  searchUseCandidate:
                    '不可',
                  confirmationState:
                    '要再確認',
                  humanReviewRequired:
                    '必要',
                  recordState: '有効'
                }
              ]
            },
            new Date()
          );

          SpreadsheetApp.flush();

          throw new Error(
            '198意図的保存失敗'
          );
        }
      );
    } catch (error) {
      failureMessage = String(
        error.message || error
      );
    }

    check_(
      '異常系：保存失敗を検出',
      failureMessage.indexOf(
        '198意図的保存失敗'
      ) !== -1
    );

    check_(
      '異常系：全体復元成功を通知',
      failureMessage.indexOf(
        '全領域を開始前状態へ復元'
      ) !== -1
    );

    const afterFailure =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    check_(
      'ロールバック：全6領域を完全復元',
      compareStanaviReviewWorkbenchSnapshots198_(
        initialSnapshot,
        afterFailure
      )
    );

    check_(
      'ロールバック：アクセス領域を完全復元',
      compareStanaviReviewWorkbenchSnapshots198_(
        initialSnapshot,
        afterFailure
      )
    );

    check_(
      'ロールバック：新規タグ行を残さない',
      !hasStanavi198Marker_(
        STANAVI_WB_EXPANSION.SHEETS.TAG,
        'WBタグ候補ID',
        'WBT-198-ROLLBACK-TEST'
      )
    );

    check_(
      'ロールバック：新規条件行を残さない',
      !hasStanavi198Marker_(
        STANAVI_WB_EXPANSION.SHEETS.CONDITION,
        'WB条件ID',
        'WBC-198-ROLLBACK-TEST'
      )
    );

    check_(
      'ロールバック：新規補足行を残さない',
      !hasStanavi198Marker_(
        STANAVI_WB_EXPANSION.SHEETS.NOTE,
        'WB情報ID',
        'WBN-198-ROLLBACK-TEST'
      )
    );

    // ------------------------------------------------------------
    // データなし系
    // ------------------------------------------------------------
    const emptySuccess =
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          saveStanaviReviewWorkbenchAccess_(
            ss,
            recordId,
            inputCaseId,
            [],
            new Date()
          );

          saveStanaviReviewWorkbenchOther_(
            ss,
            recordId,
            inputCaseId,
            {
              tags: [],
              conditions: [],
              notes: []
            },
            new Date()
          );

          return {
            ok: true
          };
        }
      );

    check_(
      'データなし：空配列保存で正常終了',
      emptySuccess.ok === true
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

  if (
    definitions &&
    initialSnapshot &&
    recordId
  ) {
    const finalSnapshot =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    check_(
      '最終確認：テスト終了後に完全復元',
      compareStanaviReviewWorkbenchSnapshots198_(
        initialSnapshot,
        finalSnapshot
      )
    );
  }

  if (temporaryBasicRow) {
    clearStanavi198TemporaryBasicRow_(
      ss,
      temporaryBasicRow
    );
  }

  const failed = results.filter(
    function(result) {
      return !result.passed;
    }
  );

  const report = {
    ok: failed.length === 0,
    test: '920_保存入口総合テスト',
    checked: results.length,
    passed:
      results.length - failed.length,
    failed: failed.length,
    results: results,
    message:
      failed.length ? 'FAIL' : 'PASS'
  };

  Logger.log(
    JSON.stringify(report, null, 2)
  );

  SpreadsheetApp.getUi().alert(
    '審査ワークベンチ 保存入口総合テスト',
    report.ok
      ? [
          'PASS',
          '',
          '確認項目: ' +
            report.checked + '件',
          '失敗: 0件',
          'テストデータ残存: 0件'
        ].join('\n')
      : [
          'FAIL',
          '',
          '失敗: ' +
            report.failed + '件',
          '実行ログを確認してください。'
        ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return report;
}

/**
 * WB_基本に実データがあれば利用し、
 * なければ識別子2列だけを持つ一時案件を作成する。
 */
function getStanavi198TargetRecord_(ss) {
  const rows = readStanaviWbRows_(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );

  const target = rows.find(function(row) {
    return Boolean(
      String(
        row[
          STANAVI_WB_READ_API.RECORD_ID_HEADER
        ] || ''
      ).trim()
    );
  });

  if (target) {
    return {
      recordId: String(
        target[
          STANAVI_WB_READ_API.RECORD_ID_HEADER
        ] || ''
      ).trim(),
      inputCaseId: String(
        target[
          STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER
        ] || ''
      ).trim(),
      temporaryBasicRow: 0
    };
  }

  const sheet = ss.getSheetByName(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );

  if (!sheet) {
    throw new Error(
      'WB_基本シートが見つかりません。'
    );
  }

  const headers =
    getStanaviWbImportHeaders_(sheet);

  const recordIdColumn =
    headers.indexOf(
      STANAVI_WB_READ_API.RECORD_ID_HEADER
    ) + 1;

  const inputCaseIdColumn =
    headers.indexOf(
      STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER
    ) + 1;

  if (!recordIdColumn || !inputCaseIdColumn) {
    throw new Error(
      'WB_基本の識別子列が不足しています。'
    );
  }

  const recordId =
    'WB-198-TEST-' +
    Utilities.getUuid()
      .replace(/-/g, '')
      .substring(0, 16)
      .toUpperCase();

  const inputCaseId =
    'JOB-198-TEST-' +
    Utilities.getUuid()
      .replace(/-/g, '')
      .substring(0, 12)
      .toUpperCase();

  const rowNumber = Math.max(
    sheet.getLastRow() + 1,
    STANAVI_WB_READ_API.DATA_START_ROW
  );

  if (sheet.getMaxRows() < rowNumber) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      rowNumber - sheet.getMaxRows()
    );
  }

  sheet
    .getRange(
      rowNumber,
      recordIdColumn
    )
    .setValue(recordId);

  sheet
    .getRange(
      rowNumber,
      inputCaseIdColumn
    )
    .setValue(inputCaseId);

  SpreadsheetApp.flush();

  return {
    recordId: recordId,
    inputCaseId: inputCaseId,
    temporaryBasicRow: rowNumber
  };
}

function clearStanavi198TemporaryBasicRow_(
  ss,
  rowNumber
) {
  const sheet = ss.getSheetByName(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );

  if (!sheet || !rowNumber) {
    return;
  }

  const headers =
    getStanaviWbImportHeaders_(sheet);

  sheet.getRange(
    rowNumber,
    1,
    1,
    headers.length
  ).clearContent();

  SpreadsheetApp.flush();
}

function hasStanavi198Marker_(
  sheetName,
  idHeader,
  marker
) {
  return readStanaviWbRows_(
    sheetName
  ).some(function(row) {
    return String(
      row[idHeader] || ''
    ).trim() === marker;
  });
}

function compareStanaviReviewWorkbenchSnapshots198_(
  left,
  right
) {
  return JSON.stringify(
    normalizeStanaviReviewWorkbenchSnapshot198_(
      left
    )
  ) === JSON.stringify(
    normalizeStanaviReviewWorkbenchSnapshot198_(
      right
    )
  );
}

function normalizeStanaviReviewWorkbenchSnapshot198_(
  snapshot
) {
  return snapshot.map(function(area) {
    return {
      key: area.key,
      sheetName: area.sheetName,
      rows: area.rows.map(function(row) {
        return {
          rowNumber: row.rowNumber,
          values: row.values.map(
            function(value) {
              return value instanceof Date
                ? value.getTime()
                : value;
            }
          ),
          formulas: row.formulas
        };
      })
    };
  });
}
