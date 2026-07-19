/**
 * ================================================================
 * 933_ワークベンチ全体保存依存監査テスト.gs
 *
 * 読み取り専用。
 * 全体保存に必要な関数と、既存アクセス行が145を再照合せず
 * 保存できる状態かを確認する。
 * ================================================================
 */
function testStanaviReviewWorkbenchSaveDependenciesReadOnly() {
  const requiredFunctions = [
    ['saveStanaviReviewWorkbenchBasic_', typeof saveStanaviReviewWorkbenchBasic_],
    ['saveStanaviReviewWorkbenchBasicConfirmations_', typeof saveStanaviReviewWorkbenchBasicConfirmations_],
    ['saveStanaviReviewWorkbenchAccess_', typeof saveStanaviReviewWorkbenchAccess_],
    ['saveStanaviReviewWorkbenchPrices_', typeof saveStanaviReviewWorkbenchPrices_],
    ['saveStanaviReviewWorkbenchCollectionConfirmations_', typeof saveStanaviReviewWorkbenchCollectionConfirmations_],
    ['saveStanaviReviewWorkbenchEquipment_', typeof saveStanaviReviewWorkbenchEquipment_],
    ['saveStanaviReviewWorkbenchOther_', typeof saveStanaviReviewWorkbenchOther_],
    ['saveStanaviReviewWorkbenchTagSelections_', typeof saveStanaviReviewWorkbenchTagSelections_],
    ['saveStanaviReviewWorkbenchAlertConfirmations_', typeof saveStanaviReviewWorkbenchAlertConfirmations_],
    ['runStanaviReviewWorkbenchSaveTransaction_', typeof runStanaviReviewWorkbenchSaveTransaction_]
  ];

  const missingFunctions = requiredFunctions
    .filter(function(item) { return item[1] !== 'function'; })
    .map(function(item) { return item[0]; });

  if (missingFunctions.length) {
    throw new Error(
      '全体保存に必要な関数が不足しています: ' +
      missingFunctions.join(', ')
    );
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.ACCESS);
  if (!sheet) throw new Error('WB_アクセスシートが見つかりません。');

  const headers = getStanaviWbImportHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  const count = Math.max(
    lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1,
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

  let stationMasterLinkedRows = 0;
  let reusableRows = 0;

  values.forEach(function(row) {
    const item = {};
    headers.forEach(function(header, index) {
      item[header] = row[index];
    });

    const stationRouteRecordId = String(
      item['駅路線レコードID'] || ''
    ).trim();
    if (!stationRouteRecordId) return;

    stationMasterLinkedRows += 1;
    const reusable = canReuseStanaviReviewStationRoute_(
      { item: item },
      stationRouteRecordId,
      {
        stationName: item['駅名確定候補'],
        routeName: item['路線名確定候補'],
        operatorFormalName: item['鉄道事業者正式名']
      }
    );

    if (reusable) reusableRows += 1;
  });

  if (reusableRows !== stationMasterLinkedRows) {
    throw new Error(
      '既存駅路線IDを再利用できない行があります: ' +
      reusableRows + ' / ' + stationMasterLinkedRows
    );
  }

  const output = {
    ok: true,
    readOnly: true,
    testCount: requiredFunctions.length + 3,
    requiredSaveFunctions: requiredFunctions.length,
    stationMasterLinkedRows: stationMasterLinkedRows,
    reusableWithout145: reusableRows,
    stationMasterServiceAvailable:
      typeof searchStanaviStationRouteCandidates === 'function',
    message:
      '通常の全体保存に必要な関数と、既存アクセス行の再利用可否を確認しました。'
  };

  console.log(JSON.stringify(output, null, 2));
  return output;
}
