/**
 * ================================================================
 * 990_審査ワークベンチテストリセット.gs
 * スタナビ｜ワークベンチ見出し復元
 *
 * 目的：
 * - 誤リセットで消えたWB見出しを復元
 *
 * 復元対象：
 * 1行目：タイトル
 * 2行目：説明
 * 3行目：項目ヘッダー
 *
 * 注意：
 * - データ行は変更しない
 * - 書式変更なし
 * - 入力規則変更なし
 *
 * 実行：
 * restoreStanaviWorkbenchHeaders()
 * ================================================================
 */

function restoreStanaviWorkbenchHeaders() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const definitions = [
    ...getStanaviWorkbenchRepositoryDefinitions_(),
    ...getStanaviWorkbenchExpansionDefinitions_()
  ];

  const result = {
    ok: true,
    restored: [],
    errors: []
  };

  definitions.forEach(function(definition){

    try {

      const sheet = ss.getSheetByName(definition.name);

      if (!sheet) {
        throw new Error(
          'シートなし: ' + definition.name
        );
      }

      sheet
        .getRange(1,1)
        .setValue(definition.title);

      sheet
        .getRange(2,1)
        .setValue(definition.note);

      sheet
        .getRange(
          STANAVI_WB.HEADER_ROW,
          1,
          1,
          definition.headers.length
        )
        .setValues([definition.headers]);

      result.restored.push(definition.name);

    } catch(error){

      result.ok = false;

      result.errors.push({
        sheet: definition.name,
        message: error.message
      });

    }

  });

  SpreadsheetApp.flush();

  Logger.log(
    JSON.stringify(result,null,2)
  );

  return result;
}
