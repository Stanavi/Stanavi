/**
 * ================================================================
 * 950_その他保存入力規則確認.gs
 * スタナビ｜その他保存 入力規則確認
 *
 * 目的：
 * - WB_タグ候補
 * - WB_利用条件
 * - WB_補足注意
 *
 * 上記3シートの入力規則を読み取り、
 * 260_ワークベンチその他保存.gs が使用する標準値と一致するか確認する。
 *
 * 重要：
 * - セル値は変更しない
 * - 入力規則は変更しない
 * - 書式は変更しない
 * - 行追加・行削除をしない
 *
 * 実行関数：
 *   checkStanaviReviewOtherValidations()
 * ================================================================
 */

function checkStanaviReviewOtherValidations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const targets = [
    {
      key: 'tag',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.TAG,
      columns: [
        {
          header: '候補種別',
          expected: ['特徴', '利用目的', '設備', 'テイスト', 'その他']
        },
        {
          header: '辞書照合状態',
          expected: ['一致', '同義語一致', '候補あり', '一致なし', '未確認']
        },
        {
          header: '採用状態',
          expected: ['未確認', '採用', '不採用', '新タグ検討']
        },
        {
          header: '人間確認要否',
          expected: ['必要', '不要']
        },
        {
          header: 'レコード状態',
          expected: ['有効', '無効', '削除予定']
        }
      ]
    },
    {
      key: 'condition',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.CONDITION,
      columns: [
        {
          header: '条件種別',
          expected: [
            '要予約',
            '別料金',
            '利用制限',
            '時間制限',
            '人数制限',
            '曜日条件',
            '撮影内容制限',
            'その他'
          ]
        },
        {
          header: '公開候補',
          expected: ['可', '不可', '未確認']
        },
        {
          header: 'カード判定候補',
          expected: ['可', '不可', '未確認']
        },
        {
          header: '確認状態',
          expected: ['未確認', '確認中', '確認済み', '要再確認', '対象外']
        },
        {
          header: '人間確認要否',
          expected: ['必要', '不要']
        },
        {
          header: 'レコード状態',
          expected: ['有効', '無効', '削除予定']
        }
      ]
    },
    {
      key: 'note',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.NOTE,
      columns: [
        {
          header: '情報区分',
          expected: [
            '公開補足',
            '公開注意',
            '収集注意',
            '審査注意',
            '再調査メモ',
            'その他'
          ]
        },
        {
          header: '公開候補',
          expected: ['可', '不可', '未確認']
        },
        {
          header: '検索利用候補',
          expected: ['可', '不可', '未確認']
        },
        {
          header: '確認状態',
          expected: ['未確認', '確認中', '確認済み', '要再確認', '対象外']
        },
        {
          header: '人間確認要否',
          expected: ['必要', '不要']
        },
        {
          header: 'レコード状態',
          expected: ['有効', '無効', '削除予定']
        }
      ]
    }
  ];

  const result = {
    ok: true,
    changed: false,
    sheets: [],
    mismatches: [],
    errors: []
  };

  targets.forEach(function(target) {
    try {
      const sheet = ss.getSheetByName(
        target.sheetName
      );

      if (!sheet) {
        throw new Error(
          'シートが見つかりません: ' +
          target.sheetName
        );
      }

      const headers =
        getStanaviWbImportHeaders_(sheet);

      const sheetResult = {
        key: target.key,
        sheetName: target.sheetName,
        columns: []
      };

      target.columns.forEach(function(columnDef) {
        const columnNumber =
          headers.indexOf(columnDef.header) + 1;

        if (!columnNumber) {
          const issue = {
            sheet: target.sheetName,
            header: columnDef.header,
            type: '列なし',
            expected: columnDef.expected,
            actual: []
          };

          sheetResult.columns.push(issue);
          result.mismatches.push(issue);
          result.ok = false;
          return;
        }

        const cell = sheet.getRange(
          STANAVI_WB_READ_API.DATA_START_ROW,
          columnNumber
        );

        const validation =
          cell.getDataValidation();

        const actual =
          getStanaviValidationAllowedValues_(
            validation
          );

        const criteriaType = validation
          ? String(validation.getCriteriaType())
          : 'NONE';

        const matched =
          arraysEqualStanaviValidation_(
            columnDef.expected,
            actual
          );

        const columnResult = {
          header: columnDef.header,
          columnNumber: columnNumber,
          criteriaType: criteriaType,
          expected: columnDef.expected,
          actual: actual,
          matched: matched
        };

        sheetResult.columns.push(
          columnResult
        );

        if (!matched) {
          result.ok = false;
          result.mismatches.push({
            sheet: target.sheetName,
            header: columnDef.header,
            type: '許可値不一致',
            expected: columnDef.expected,
            actual: actual,
            criteriaType: criteriaType
          });
        }
      });

      result.sheets.push(sheetResult);

    } catch (error) {
      result.ok = false;
      result.errors.push({
        sheet: target.sheetName,
        message: String(
          error.message || error
        )
      });
    }
  });

  console.log(
    JSON.stringify(result, null, 2)
  );

  const message = result.ok
    ? [
        'PASS',
        '',
        '3シートの入力規則は、',
        '260_ワークベンチその他保存.gs の標準値と一致しています。',
        '',
        '入力規則の変更: 0件',
        'セル値の変更: 0件'
      ].join('\n')
    : [
        '確認結果：差異あり',
        '',
        '差異件数: ' +
          result.mismatches.length,
        'エラー件数: ' +
          result.errors.length,
        '',
        '入力規則は変更していません。',
        '実行ログのJSONを送ってください。'
      ].join('\n');

  SpreadsheetApp.getUi().alert(
    'その他保存 入力規則確認',
    message,
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return result;
}

/**
 * 入力規則から許可値一覧を取得する。
 *
 * 対応：
 * - VALUE_IN_LIST
 * - VALUE_IN_RANGE
 */
function getStanaviValidationAllowedValues_(
  validation
) {
  if (!validation) {
    return [];
  }

  const criteriaType =
    validation.getCriteriaType();

  const criteriaValues =
    validation.getCriteriaValues();

  if (
    criteriaType ===
    SpreadsheetApp.DataValidationCriteria
      .VALUE_IN_LIST
  ) {
    return (
      Array.isArray(criteriaValues[0])
        ? criteriaValues[0]
        : []
    ).map(function(value) {
      return String(value || '').trim();
    });
  }

  if (
    criteriaType ===
    SpreadsheetApp.DataValidationCriteria
      .VALUE_IN_RANGE
  ) {
    const range = criteriaValues[0];

    if (!range) {
      return [];
    }

    return range
      .getDisplayValues()
      .reduce(function(all, row) {
        return all.concat(row);
      }, [])
      .map(function(value) {
        return String(value || '').trim();
      })
      .filter(function(value) {
        return Boolean(value);
      });
  }

  return [];
}

/**
 * 順番も含めて完全一致を確認する。
 */
function arraysEqualStanaviValidation_(
  expected,
  actual
) {
  if (
    !Array.isArray(expected) ||
    !Array.isArray(actual) ||
    expected.length !== actual.length
  ) {
    return false;
  }

  return expected.every(function(value, index) {
    return String(value) ===
      String(actual[index]);
  });
}
