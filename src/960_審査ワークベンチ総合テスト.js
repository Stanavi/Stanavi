/**
 * ================================================================
 * 960_審査ワークベンチ総合テスト.gs
 * スタナビ｜審査ワークベンチ 読込・基本保存 総合テスト
 *
 * 実行関数：
 *   testStanaviReviewWorkbenchIntegrated()
 *
 * 1回の実行で確認する内容：
 * 1. 案件一覧取得
 * 2. 1件統合読込
 * 3. データなし領域が配列で返ること
 * 4. 基本情報の正常保存
 * 5. 保存後の再読込一致
 * 6. 保存して次へ
 * 7. 存在しないWBレコードIDの異常系
 * 8. 入力規則エラー時のロールバック
 * 9. テスト値・一時入力規則の完全復元
 *
 * 注意：
 * - 実データの先頭案件を一時的に使用する
 * - 実行終了時に元の値へ戻す
 * - テスト用シート・テスト行は増やさない
 * ================================================================
 */

function testStanaviReviewWorkbenchIntegrated() {
  const result = {
    ok: false,
    errors: [],
    warnings: [],
    checks: [],
    summary: {}
  };

  let sheet = null;
  let targetRow = 0;
  let originalSnapshot = null;
  let originalValidation = null;
  let validationRange = null;

  try {
    // ------------------------------------------------------------
    // 1. 案件一覧取得
    // ------------------------------------------------------------
    const list = getStanaviReviewWorkbenchCaseList();

    assertStanaviReviewTest_(
      list && list.ok === true,
      '案件一覧APIが正常終了する',
      result
    );

    assertStanaviReviewTest_(
      Array.isArray(list.records),
      '案件一覧が配列で返る',
      result
    );

    assertStanaviReviewTest_(
      list.records.length > 0,
      '読込可能な案件が1件以上ある',
      result
    );

    const firstItem = list.records[0];
    const firstRecordId = String(
      firstItem.recordId || ''
    ).trim();

    assertStanaviReviewTest_(
      Boolean(firstRecordId),
      '先頭案件にWBレコードIDがある',
      result
    );

    // ------------------------------------------------------------
    // 2. 統合読込
    // ------------------------------------------------------------
    const firstRecord =
      getStanaviReviewWorkbenchRecord(firstRecordId);

    assertStanaviReviewTest_(
      firstRecord && firstRecord.ok === true,
      '先頭案件を統合読込できる',
      result
    );

    assertStanaviReviewTest_(
      firstRecord.recordId === firstRecordId,
      '指定したWBレコードIDと読込結果が一致する',
      result
    );

    [
      'access',
      'prices',
      'tagCandidates',
      'conditions',
      'notes',
      'sources',
      'matches',
      'alerts'
    ].forEach(function(key) {
      assertStanaviReviewTest_(
        Array.isArray(firstRecord[key]),
        key + ' がデータなしでも配列で返る',
        result
      );
    });

    // ------------------------------------------------------------
    // 保存前スナップショット
    // ------------------------------------------------------------
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    sheet = ss.getSheetByName(
      STANAVI_WB_READ_API.SHEETS.BASIC
    );

    if (!sheet) {
      throw new Error('WB_基本シートが見つかりません。');
    }

    targetRow = findStanaviReviewTestRow_(
      sheet,
      firstRecordId
    );

    originalSnapshot =
      captureStanaviReviewTestSnapshot_(
        sheet,
        targetRow
      );

    // ------------------------------------------------------------
    // 3. 正常保存
    // ------------------------------------------------------------
    const marker =
      '【WB総合テスト ' +
      Utilities.formatDate(
        new Date(),
        'Asia/Tokyo',
        'HHmmss'
      ) +
      '】';

    const savePayload =
      buildStanaviReviewTestPayload_(
        firstRecord,
        false
      );

    savePayload.buildingName =
      String(savePayload.buildingName || '') +
      marker;

    const saveResult =
      saveStanaviReviewWorkbenchBasic(
        savePayload
      );

    assertStanaviReviewTest_(
      saveResult && saveResult.ok === true,
      '基本情報を正常保存できる',
      result
    );

    assertStanaviReviewTest_(
      saveResult.record &&
      saveResult.record.ok === true,
      '保存後の再読込結果が返る',
      result
    );

    const savedBuilding = String(
      saveResult.record.basic[
        '建物名取得値'
      ] || ''
    );

    assertStanaviReviewTest_(
      savedBuilding.indexOf(marker) !== -1,
      '保存した建物名が再読込結果へ反映される',
      result
    );

    // ------------------------------------------------------------
    // 4. 保存して次へ
    // ------------------------------------------------------------
    if (list.records.length >= 2) {
      const restoreAndMovePayload =
        buildStanaviReviewTestPayload_(
          firstRecord,
          true
        );

      const moveResult =
        saveStanaviReviewWorkbenchBasic(
          restoreAndMovePayload
        );

      assertStanaviReviewTest_(
        moveResult && moveResult.ok === true,
        '保存して次へが正常終了する',
        result
      );

      assertStanaviReviewTest_(
        moveResult.movedNext === true,
        '保存後に次案件へ移動する',
        result
      );

      assertStanaviReviewTest_(
        moveResult.record &&
        moveResult.record.index ===
          firstRecord.index + 1,
        '次案件の表示番号が1つ進む',
        result
      );
    } else {
      result.warnings.push(
        '案件が1件のみのため「保存して次へ」の移動確認を省略しました。'
      );
    }

    // 念のため元の値へ戻す
    restoreStanaviReviewTestSnapshot_(
      sheet,
      targetRow,
      originalSnapshot
    );
    SpreadsheetApp.flush();

    // ------------------------------------------------------------
    // 5. 存在しないID
    // ------------------------------------------------------------
    let invalidIdFailed = false;

    try {
      getStanaviReviewWorkbenchRecord(
        'WR999999999'
      );
    } catch (error) {
      invalidIdFailed = true;
    }

    assertStanaviReviewTest_(
      invalidIdFailed,
      '存在しないWBレコードIDはエラーになる',
      result
    );

    // ------------------------------------------------------------
    // 6. 入力規則エラー時のロールバック
    // ------------------------------------------------------------
    const headers =
      getStanaviWbImportHeaders_(sheet);

    const buildingColumn =
      headers.indexOf('建物名取得値') + 1;

    if (!buildingColumn) {
      throw new Error(
        'WB_基本に建物名取得値列がありません。'
      );
    }

    validationRange = sheet.getRange(
      targetRow,
      buildingColumn
    );

    originalValidation =
      validationRange.getDataValidation();

    const forcedRule =
      SpreadsheetApp
        .newDataValidation()
        .requireValueInList(
          ['__WB_TEST_ONLY__'],
          true
        )
        .setAllowInvalid(false)
        .build();

    validationRange.setDataValidation(
      forcedRule
    );

    const beforeRollback =
      captureStanaviReviewTestSnapshot_(
        sheet,
        targetRow
      );

    const failurePayload =
      buildStanaviReviewTestPayload_(
        firstRecord,
        false
      );

    failurePayload.studioName =
      String(failurePayload.studioName || '') +
      '【ROLLBACK】';

    failurePayload.buildingName =
      '__INVALID_BUILDING_VALUE__';

    let rollbackFailedAsExpected = false;
    let rollbackErrorMessage = '';

    try {
      saveStanaviReviewWorkbenchBasic(
        failurePayload
      );
    } catch (error) {
      rollbackFailedAsExpected = true;
      rollbackErrorMessage =
        String(error.message || error);
    }

    assertStanaviReviewTest_(
      rollbackFailedAsExpected,
      '入力規則違反時に保存が失敗する',
      result
    );

    assertStanaviReviewTest_(
      rollbackErrorMessage.indexOf(
        '建物名取得値'
      ) !== -1,
      '保存失敗時に原因列名が分かる',
      result
    );

    const afterRollback =
      captureStanaviReviewTestSnapshot_(
        sheet,
        targetRow
      );

    assertStanaviReviewTest_(
      JSON.stringify(beforeRollback) ===
      JSON.stringify(afterRollback),
      '保存失敗時に変更値がすべて元へ戻る',
      result
    );

    // ------------------------------------------------------------
    // 7. 最終復元
    // ------------------------------------------------------------
    restoreStanaviReviewTestSnapshot_(
      sheet,
      targetRow,
      originalSnapshot
    );

    if (originalValidation) {
      validationRange.setDataValidation(
        originalValidation
      );
    } else {
      validationRange.clearDataValidations();
    }

    SpreadsheetApp.flush();

    const finalSnapshot =
      captureStanaviReviewTestSnapshot_(
        sheet,
        targetRow
      );

    assertStanaviReviewTest_(
      JSON.stringify(originalSnapshot) ===
      JSON.stringify(finalSnapshot),
      '総合テスト終了後に元データへ完全復元する',
      result
    );

    result.ok = result.errors.length === 0;
    result.summary = {
      targetRecordId: firstRecordId,
      totalRecords: list.records.length,
      passed: result.checks.filter(function(item) {
        return item.ok;
      }).length,
      failed: result.errors.length,
      warnings: result.warnings.length
    };

  } catch (error) {
    result.errors.push(
      String(error.message || error)
    );
  } finally {
    // 途中例外でも入力規則と値を戻す
    if (
      sheet &&
      targetRow &&
      originalSnapshot
    ) {
      try {
        restoreStanaviReviewTestSnapshot_(
          sheet,
          targetRow,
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

  result.ok = result.errors.length === 0;

  console.log(
    JSON.stringify(result, null, 2)
  );

  SpreadsheetApp.getUi().alert(
    '審査ワークベンチ総合テスト',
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

function assertStanaviReviewTest_(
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

function findStanaviReviewTestRow_(
  sheet,
  recordId
) {
  const headers =
    getStanaviWbImportHeaders_(sheet);

  const idColumn =
    headers.indexOf('WBレコードID') + 1;

  if (!idColumn) {
    throw new Error(
      'WB_基本にWBレコードID列がありません。'
    );
  }

  const lastRow = sheet.getLastRow();

  const ids = sheet
    .getRange(
      STANAVI_WB_READ_API.DATA_START_ROW,
      idColumn,
      lastRow -
        STANAVI_WB_READ_API.DATA_START_ROW + 1,
      1
    )
    .getDisplayValues();

  for (let index = 0; index < ids.length; index++) {
    if (
      String(ids[index][0] || '').trim() ===
      String(recordId || '').trim()
    ) {
      return (
        STANAVI_WB_READ_API.DATA_START_ROW +
        index
      );
    }
  }

  throw new Error(
    'テスト対象行が見つかりません: ' +
    recordId
  );
}

function getStanaviReviewTestHeaders_() {
  return [
    'スタジオ名正規化候補',
    '公式URL正規化候補',
    '住所正規化候補',
    '都道府県正規化候補',
    '市区町村正規化候補',
    '建物名取得値',
    '階数取得値',
    '通常営業時間公式表記',
    '通常営業時間正規化候補',
    '広さ取得値',
    '広さ公式表記',
    '広さ数値候補',
    '天井高取得値',
    '天井高公式表記',
    '天井高数値候補',
    '利用人数取得値',
    '利用人数公式表記',
    '利用人数上限候補',
    'WB状態',
    '最終更新日時'
  ];
}

function captureStanaviReviewTestSnapshot_(
  sheet,
  row
) {
  const headers =
    getStanaviWbImportHeaders_(sheet);

  const snapshot = {};

  getStanaviReviewTestHeaders_()
    .forEach(function(header) {
      const column =
        headers.indexOf(header) + 1;

      if (!column) {
        return;
      }

      snapshot[header] =
        sheet
          .getRange(row, column)
          .getValue();
    });

  return snapshot;
}

function restoreStanaviReviewTestSnapshot_(
  sheet,
  row,
  snapshot
) {
  const headers =
    getStanaviWbImportHeaders_(sheet);

  Object.keys(snapshot)
    .forEach(function(header) {
      const column =
        headers.indexOf(header) + 1;

      if (!column) {
        return;
      }

      sheet
        .getRange(row, column)
        .setValue(snapshot[header]);
    });

  SpreadsheetApp.flush();
}

function buildStanaviReviewTestPayload_(
  record,
  moveNext
) {
  const basic = record.basic || {};

  return {
    recordId: record.recordId,
    moveNext: moveNext === true,

    studioName:
      getFirstStanaviWbValue_(
        basic,
        [
          'スタジオ名正規化候補',
          'スタジオ名公式表記',
          'スタジオ名取得値'
        ]
      ),

    officialUrl:
      getFirstStanaviWbValue_(
        basic,
        [
          '公式URL正規化候補',
          '公式URL取得値'
        ]
      ),

    address:
      getFirstStanaviWbValue_(
        basic,
        [
          '住所正規化候補',
          '住所公式表記',
          '住所取得値'
        ]
      ),

    prefecture:
      getFirstStanaviWbValue_(
        basic,
        [
          '都道府県正規化候補',
          '都道府県取得値'
        ]
      ),

    municipality:
      getFirstStanaviWbValue_(
        basic,
        [
          '市区町村正規化候補',
          '市区町村取得値'
        ]
      ),

    buildingName:
      String(
        basic['建物名取得値'] || ''
      ),

    floor:
      String(
        basic['階数取得値'] || ''
      ),

    regularBusinessHours:
      getFirstStanaviWbValue_(
        basic,
        [
          '通常営業時間正規化候補',
          '通常営業時間公式表記',
          '通常営業時間取得値'
        ]
      ),

    sizeText:
      getFirstStanaviWbValue_(
        basic,
        [
          '広さ公式表記',
          '広さ取得値',
          '広さ数値候補'
        ]
      ),

    ceilingText:
      getFirstStanaviWbValue_(
        basic,
        [
          '天井高公式表記',
          '天井高取得値',
          '天井高数値候補'
        ]
      ),

    capacityText:
      getFirstStanaviWbValue_(
        basic,
        [
          '利用人数公式表記',
          '利用人数取得値',
          '利用人数上限候補'
        ]
      )
  };
}
