/**
 * ================================================================
 * 952_入力規則確認ツール.gs
 *
 * 目的：
 * - ワークベンチ各シートの次回保存予定行に設定された入力規則を確認する。
 * - 標準ヘルプ文を持つ入力規則のセル、項目名、条件、許容値を実行ログへ出力する。
 *
 * 実行関数：
 * - checkStanaviNextWriteRowValidations()
 *
 * 対象シート：
 * - WB_基本
 * - WB_情報根拠
 * - WB_照合
 * - WB_入力案件
 *
 * 注意：
 * - 読み取り専用の確認ツールであり、シート内容や入力規則は変更しない。
 * ================================================================
 */

function checkStanaviNextWriteRowValidations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    'WB_基本',
    'WB_情報根拠',
    'WB_照合',
    'WB_入力案件'
  ];

  const targetHelpText =
    'HTML・ワークベンチ・GAS経由で使用する標準値です。';

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      console.log('シートなし: ' + sheetName);
      return;
    }

    const columnCount = sheet.getLastColumn();
    const targetRow = Math.max(sheet.getLastRow() + 1, 4);

    const headers = sheet
      .getRange(3, 1, 1, columnCount)
      .getDisplayValues()[0];

    const rules = sheet
      .getRange(targetRow, 1, 1, columnCount)
      .getDataValidations()[0];

    console.log(
      '確認: ' + sheetName +
      ' / 保存予定行: ' + targetRow
    );

    let found = false;

    rules.forEach(function(rule, index) {
      if (!rule || rule.getHelpText() !== targetHelpText) {
        return;
      }

      found = true;

      console.log(JSON.stringify({
        sheet: sheetName,
        row: targetRow,
        cell: sheet.getRange(targetRow, index + 1).getA1Notation(),
        header: headers[index] || '',
        criteriaType: String(rule.getCriteriaType()),
        allowedValues: rule.getCriteriaValues().map(function(value) {
          if (
            value &&
            typeof value.getA1Notation === 'function'
          ) {
            return value.getSheet().getName() +
              '!' +
              value.getA1Notation();
          }

          return Array.isArray(value)
            ? value.map(String)
            : String(value);
        })
      }));
    });

    if (!found) {
      console.log(
        '対象ヘルプ文の入力規則なし: ' +
        sheetName +
        ' / ' +
        targetRow +
        '行目'
      );
    }
  });
}
