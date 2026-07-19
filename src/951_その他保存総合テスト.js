/**
 * ================================================================
 * 951_その他保存総合テスト.gs
 * スタナビ｜審査ワークベンチ その他保存総合テスト
 *
 * 実行関数：
 *   testStanaviReviewWorkbenchOther()
 *
 * 1回の実行で確認する内容：
 * 1. 260_ワークベンチその他保存.gs の接続
 * 2. タグ候補2行の保存・再読込
 * 3. 利用条件2行の保存・再読込
 * 4. 補足注意2行の保存・再読込
 * 5. 定義外値の標準値化
 * 6. 空配列による対象領域のみの全消去
 * 7. 未送信領域を変更しない
 * 8. Snapshot対象への3領域追加
 * 9. 意図的失敗時のrollback
 * 10. テスト終了後の完全復元
 *
 * 注意：
 * - WB_基本に実データがあれば先頭案件を一時利用する
 * - 実データがなければテスト用案件を自動作成し、終了時に削除する
 * - テスト用シート・テスト案件は作成しない
 * - 実行終了時に対象6領域を開始前状態へ戻す
 * ================================================================
 */

function testStanaviReviewWorkbenchOther() {
  const result = {
    ok: false,
    errors: [],
    warnings: [],
    checks: [],
    summary: {}
  };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let recordId = '';
  let inputCaseId = '';
  let definitions = null;
  let originalSnapshot = null;
  let validationRange = null;
  let originalValidation = null;
  let createdTemporaryBasicRow = false;
  let temporaryBasicRowNumber = 0;

  try {
    const basicRows = readStanaviWbRows_(
      STANAVI_WB_READ_API.SHEETS.BASIC
    );

    let targetRow = basicRows.find(function(row) {
      return Boolean(
        String(
          row[
            STANAVI_WB_READ_API.RECORD_ID_HEADER
          ] || ''
        ).trim()
      );
    });

    if (!targetRow) {
      const temporary =
        createStanaviOtherTemporaryBasicRecord_(
          ss
        );

      createdTemporaryBasicRow = true;
      temporaryBasicRowNumber =
        temporary.rowNumber;
      recordId = temporary.recordId;
      inputCaseId = temporary.inputCaseId;

      targetRow = {};
      targetRow[
        STANAVI_WB_READ_API.RECORD_ID_HEADER
      ] = recordId;
      targetRow[
        STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER
      ] = inputCaseId;

      result.warnings.push(
        'WB_基本に実データがなかったため、' +
        'テスト用の一時案件を1件作成しました。'
      );
    } else {
      recordId = String(
        targetRow[
          STANAVI_WB_READ_API.RECORD_ID_HEADER
        ] || ''
      ).trim();

      inputCaseId = String(
        targetRow[
          STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER
        ] || ''
      ).trim();
    }

    assertStanaviOtherTest_(
      Boolean(recordId),
      'テスト対象にWBレコードIDがある',
      result
    );

    definitions =
      getStanaviReviewWorkbenchSaveAreaDefinitions_();

    const definitionKeys =
      definitions.map(function(definition) {
        return definition.key;
      });

    ['tag', 'condition', 'note']
      .forEach(function(key) {
        assertStanaviOtherTest_(
          definitionKeys.indexOf(key) !== -1,
          'Snapshot対象に ' + key + ' がある',
          result
        );
      });

    originalSnapshot =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    // ------------------------------------------------------------
    // 1. 正常保存
    // ------------------------------------------------------------
    const now = new Date();

    runStanaviReviewWorkbenchSaveTransaction_(
      ss,
      recordId,
      function() {
        saveStanaviReviewWorkbenchOther_(
          ss,
          recordId,
          inputCaseId,
          {
            tags: [
              {
                id: 'WBT-OTHER-TEST-001',
                candidateType: '特徴',
                aiTerm: '総合テスト特徴',
                normalizedTerm: '総合テスト特徴',
                candidateTagId: 'TAG-TEST-001',
                candidateStandardTagName: '総合テスト特徴',
                reason: 'その他保存総合テスト',
                officialBasis: 'https://example.com/tag-test',
                dictionaryMatchState: '一致',
                adoptionState: '採用',
                humanReviewRequired: '不要',
                reviewer: '総合テスト',
                reviewedAt: now,
                recordState: '有効'
              },
              {
                id: 'WBT-OTHER-TEST-002',
                candidateType: '__INVALID__',
                aiTerm: '定義外候補種別',
                dictionaryMatchState: '__INVALID__',
                adoptionState: '__INVALID__',
                humanReviewRequired: '__INVALID__',
                recordState: '__INVALID__'
              }
            ],
            conditions: [
              {
                id: 'WBC-OTHER-TEST-001',
                targetField: '駐車場',
                targetPurpose: 'スチール撮影',
                targetPriceType: 'スチール',
                conditionType: '要予約',
                collectedValue: '駐車場は要予約',
                confirmedCandidate: '駐車場は事前予約が必要',
                publishCandidate: '可',
                cardCandidate: '可',
                confirmationState: '確認済み',
                humanReviewRequired: '不要',
                recordState: '有効'
              },
              {
                id: 'WBC-OTHER-TEST-002',
                targetField: '利用時間',
                conditionType: '時間制限',
                collectedValue: '22時以降不可',
                confirmedCandidate: '22時以降は利用不可',
                publishCandidate: '未確認',
                cardCandidate: '不可',
                confirmationState: '要再確認',
                humanReviewRequired: '必要',
                recordState: '有効'
              }
            ],
            notes: [
              {
                id: 'WBN-OTHER-TEST-001',
                informationType: '公開注意',
                targetField: '搬入',
                collectedValue: '大型機材は要相談',
                confirmedCandidate: '大型機材の搬入は事前相談',
                publishCandidate: '可',
                searchUseCandidate: '不可',
                confirmationState: '確認済み',
                humanReviewRequired: '不要',
                recordState: '有効'
              },
              {
                id: 'WBN-OTHER-TEST-002',
                informationType: '審査注意',
                targetField: '公式URL',
                collectedValue: '再確認が必要',
                confirmedCandidate: '公開前に公式URLを再確認',
                publishCandidate: '不可',
                searchUseCandidate: '不可',
                confirmationState: '要再確認',
                humanReviewRequired: '必要',
                recordState: '有効'
              }
            ]
          },
          now
        );

        SpreadsheetApp.flush();

        return {
          ok: true
        };
      }
    );

    const saved =
      getStanaviReviewWorkbenchRecord(
        recordId
      );

    assertStanaviOtherTest_(
      saved.tagCandidates.length === 2,
      'タグ候補2行を保存・再読込できる',
      result
    );

    assertStanaviOtherTest_(
      saved.conditions.length === 2,
      '利用条件2行を保存・再読込できる',
      result
    );

    assertStanaviOtherTest_(
      saved.notes.length === 2,
      '補足注意2行を保存・再読込できる',
      result
    );

    const normalTag =
      saved.tagCandidates.filter(function(row) {
        return row['WBタグ候補ID'] ===
          'WBT-OTHER-TEST-001';
      })[0] || {};

    assertStanaviOtherTest_(
      normalTag['候補種別'] === '特徴' &&
      normalTag['採用状態'] === '採用' &&
      normalTag['人間確認要否'] === '不要',
      'タグ候補の正常値を保持する',
      result
    );

    const normalizedTag =
      saved.tagCandidates.filter(function(row) {
        return row['WBタグ候補ID'] ===
          'WBT-OTHER-TEST-002';
      })[0] || {};

    assertStanaviOtherTest_(
      normalizedTag['候補種別'] === 'その他' &&
      normalizedTag['辞書照合状態'] === '未確認' &&
      normalizedTag['採用状態'] === '未確認' &&
      normalizedTag['人間確認要否'] === '必要' &&
      normalizedTag['レコード状態'] === '有効',
      '定義外値を安全な標準値へ正規化する',
      result
    );

    assertStanaviOtherTest_(
      saved.conditions.some(function(row) {
        return (
          row['WB条件ID'] ===
            'WBC-OTHER-TEST-001' &&
          row['条件種別'] === '要予約' &&
          row['公開候補'] === '可' &&
          row['カード判定候補'] === '可'
        );
      }),
      '利用条件の公開・カード判定を保持する',
      result
    );

    assertStanaviOtherTest_(
      saved.notes.some(function(row) {
        return (
          row['WB情報ID'] ===
            'WBN-OTHER-TEST-001' &&
          row['情報区分'] === '公開注意' &&
          row['公開候補'] === '可' &&
          row['検索利用候補'] === '不可'
        );
      }),
      '補足注意の公開・検索利用判定を保持する',
      result
    );

    // ------------------------------------------------------------
    // 2. 空配列と未送信領域
    // ------------------------------------------------------------
    runStanaviReviewWorkbenchSaveTransaction_(
      ss,
      recordId,
      function() {
        saveStanaviReviewWorkbenchOther_(
          ss,
          recordId,
          inputCaseId,
          {
            tags: []
          },
          new Date()
        );

        SpreadsheetApp.flush();

        return {
          ok: true
        };
      }
    );

    const afterEmpty =
      getStanaviReviewWorkbenchRecord(
        recordId
      );

    assertStanaviOtherTest_(
      afterEmpty.tagCandidates.length === 0,
      '空配列でタグ候補だけを全消去できる',
      result
    );

    assertStanaviOtherTest_(
      afterEmpty.conditions.length === 2 &&
      afterEmpty.notes.length === 2,
      '未送信の利用条件・補足注意を変更しない',
      result
    );

    // ------------------------------------------------------------
    // 3. 意図的失敗とrollback
    // ------------------------------------------------------------
    const tagSheet = ss.getSheetByName(
      STANAVI_WB_EXPANSION.SHEETS.TAG
    );

    if (!tagSheet) {
      throw new Error(
        'WB_タグ候補シートが見つかりません。'
      );
    }

    const tagHeaders =
      getStanaviWbImportHeaders_(tagSheet);

    const aiTermColumn =
      tagHeaders.indexOf('AI取得語') + 1;

    if (!aiTermColumn) {
      throw new Error(
        'WB_タグ候補にAI取得語列がありません。'
      );
    }

    const testRow = Math.max(
      tagSheet.getLastRow() + 1,
      STANAVI_WB_READ_API.DATA_START_ROW
    );

    if (tagSheet.getMaxRows() < testRow) {
      tagSheet.insertRowsAfter(
        tagSheet.getMaxRows(),
        testRow - tagSheet.getMaxRows()
      );
    }

    validationRange = tagSheet.getRange(
      testRow,
      aiTermColumn
    );

    originalValidation =
      validationRange.getDataValidation();

    validationRange.setDataValidation(
      SpreadsheetApp
        .newDataValidation()
        .requireValueInList(
          ['__OTHER_TEST_ONLY__'],
          true
        )
        .setAllowInvalid(false)
        .build()
    );

    const beforeFailure =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    let failedAsExpected = false;
    let failureMessage = '';

    try {
      runStanaviReviewWorkbenchSaveTransaction_(
        ss,
        recordId,
        function() {
          saveStanaviReviewWorkbenchOther_(
            ss,
            recordId,
            inputCaseId,
            {
              tags: [
                {
                  id: 'WBT-OTHER-ROLLBACK-001',
                  candidateType: '特徴',
                  aiTerm: '__INVALID_FORCED_VALUE__'
                }
              ],
              conditions: [],
              notes: []
            },
            new Date()
          );

          SpreadsheetApp.flush();

          return {
            ok: true
          };
        }
      );
    } catch (error) {
      failedAsExpected = true;
      failureMessage = String(
        error.message || error
      );
    }

    assertStanaviOtherTest_(
      failedAsExpected,
      '意図的な入力規則違反で保存が失敗する',
      result
    );

    assertStanaviOtherTest_(
      failureMessage.indexOf(
        '全領域を開始前状態へ復元'
      ) !== -1,
      '保存失敗時にrollback完了が通知される',
      result
    );

    const afterFailure =
      captureStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions
      );

    assertStanaviOtherTest_(
      stringifyStanaviOtherSnapshot_(
        beforeFailure
      ) ===
      stringifyStanaviOtherSnapshot_(
        afterFailure
      ),
      '失敗後に全保存領域が開始前状態へ戻る',
      result
    );

  } catch (error) {
    result.errors.push(
      String(error.message || error)
    );
  } finally {
    if (
      definitions &&
      originalSnapshot &&
      recordId
    ) {
      try {
        restoreStanaviReviewWorkbenchSaveSnapshot_(
          ss,
          recordId,
          definitions,
          originalSnapshot
        );
      } catch (restoreError) {
        result.errors.push(
          '最終復元失敗: ' +
          restoreError.message
        );
      }
    }

    if (validationRange) {
      try {
        if (originalValidation) {
          validationRange.setDataValidation(
            originalValidation
          );
        } else {
          validationRange.clearDataValidations();
        }
      } catch (validationError) {
        result.errors.push(
          '入力規則復元失敗: ' +
          validationError.message
        );
      }
    }

    SpreadsheetApp.flush();
  }

  if (
    definitions &&
    originalSnapshot &&
    recordId
  ) {
    try {
      const finalSnapshot =
        captureStanaviReviewWorkbenchSaveSnapshot_(
          ss,
          recordId,
          definitions
        );

      assertStanaviOtherTest_(
        stringifyStanaviOtherSnapshot_(
          originalSnapshot
        ) ===
        stringifyStanaviOtherSnapshot_(
          finalSnapshot
        ),
        'テスト終了後に全保存領域を完全復元する',
        result
      );
    } catch (finalCheckError) {
      result.errors.push(
        '最終復元確認失敗: ' +
        finalCheckError.message
      );
    }
  } 

  if (
    createdTemporaryBasicRow &&
    temporaryBasicRowNumber
  ) {
    try {
      const basicSheet = ss.getSheetByName(
        STANAVI_WB_READ_API.SHEETS.BASIC
      );

      if (basicSheet) {
        basicSheet.getRange(
          temporaryBasicRowNumber,
          1,
          1,
          getStanaviWbImportHeaders_(
            basicSheet
          ).length
        ).clearContent();
      }

      SpreadsheetApp.flush();
    } catch (cleanupError) {
      result.errors.push(
        '一時案件削除失敗: ' +
        cleanupError.message
      );
    }
  }

  result.ok =
    result.errors.length === 0;

  result.summary = {
    targetRecordId: recordId,
    passed: result.checks.filter(
      function(item) {
        return item.ok;
      }
    ).length,
    failed: result.errors.length,
    warnings: result.warnings.length
  };

  console.log(
    JSON.stringify(result, null, 2)
  );

  SpreadsheetApp.getUi().alert(
    '審査ワークベンチ その他保存総合テスト',
    result.ok
      ? [
          'PASS',
          '',
          '確認項目: ' +
            result.checks.length + '件',
          '警告: ' +
            result.warnings.length + '件',
          'テストデータ残存: 0件'
        ].join('\n')
      : [
          'FAIL',
          '',
          'エラー:',
          result.errors.join('\n')
        ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return result;
}


/**
 * WB_基本に実データがない場合だけ、
 * テスト用の一時案件を1行作成する。
 */
function createStanaviOtherTemporaryBasicRecord_(
  ss
) {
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

  if (!recordIdColumn) {
    throw new Error(
      'WB_基本に「' +
      STANAVI_WB_READ_API.RECORD_ID_HEADER +
      '」列がありません。'
    );
  }

  if (!inputCaseIdColumn) {
    throw new Error(
      'WB_基本に「' +
      STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER +
      '」列がありません。'
    );
  }

  const recordId =
    'WB-OTHER-TEST-' +
    Utilities.getUuid()
      .replace(/-/g, '')
      .substring(0, 16)
      .toUpperCase();

  const inputCaseId =
    'JOB-OTHER-TEST-' +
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

  /*
   * 厳格な入力規則が設定された列へ空文字を一括投入しない。
   * テストに必要な識別子2列だけを書き込む。
   */
  sheet
    .getRange(rowNumber, recordIdColumn)
    .setValue(recordId);

  sheet
    .getRange(rowNumber, inputCaseIdColumn)
    .setValue(inputCaseId);

  SpreadsheetApp.flush();

  return {
    recordId: recordId,
    inputCaseId: inputCaseId,
    rowNumber: rowNumber
  };
}

function assertStanaviOtherTest_(
  condition,
  label,
  result
) {
  const ok = Boolean(condition);

  result.checks.push({
    name: label,
    ok: ok
  });

  if (!ok) {
    result.errors.push(
      '確認失敗: ' + label
    );
  }
}

/**
 * Snapshot比較ではDateをISO文字列へ統一する。
 */
function stringifyStanaviOtherSnapshot_(
  snapshot
) {
  return JSON.stringify(
    snapshot,
    function(key, value) {
      if (
        Object.prototype.toString.call(value) ===
        '[object Date]'
      ) {
        return value.toISOString();
      }

      return value;
    }
  );
}
