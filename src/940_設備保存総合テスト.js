/**
 * 940_設備保存総合テスト.gs
 * 実行関数: testStanaviReviewWorkbenchEquipment()
 */
function testStanaviReviewWorkbenchEquipment() {
  const result = {ok:false, errors:[], checks:[]};
  const list = getStanaviReviewWorkbenchCaseList();

  if (!list || !list.ok || !list.records.length) {
    throw new Error('設備テスト対象の案件がありません。');
  }

  const recordId = list.records[0].recordId;
  const before = getStanaviReviewWorkbenchRecord(recordId);
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = getStanaviWbImportHeaders_(sheet);
  const idColumn = headers.indexOf('WBレコードID') + 1;
  const ids = sheet.getRange(
    STANAVI_WB_READ_API.DATA_START_ROW,
    idColumn,
    sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    1
  ).getDisplayValues();

  let row = 0;
  ids.some(function(item,index){
    if (String(item[0]||'').trim() === String(recordId).trim()) {
      row = STANAVI_WB_READ_API.DATA_START_ROW + index;
      return true;
    }
    return false;
  });

  if (!row) throw new Error('設備テスト対象行がありません。');

  const equipmentHeaders = [
    '自然光確定候補','白ホリ確定候補','遮光確定候補','同録確定候補',
    'Wi-Fi確定候補','メイクルーム確定候補','控室確定候補',
    'キッチン確定候補','シャワー確定候補','バスタブ確定候補',
    '駐車場確定候補','エレベーター確定候補'
  ];

  const snapshot = {};
  equipmentHeaders.forEach(function(header){
    const column = headers.indexOf(header) + 1;
    if (!column) throw new Error('設備列がありません: ' + header);
    snapshot[header] = sheet.getRange(row,column).getValue();
  });

  try {
    const basic = before.basic || {};
    const payload = {
      recordId: recordId,
      moveNext: false,
      studioName: getFirstStanaviWbValue_(basic,['スタジオ名正規化候補','スタジオ名公式表記','スタジオ名取得値']),
      officialUrl: getFirstStanaviWbValue_(basic,['公式URL正規化候補','公式URL取得値']),
      address: getFirstStanaviWbValue_(basic,['住所正規化候補','住所公式表記','住所取得値']),
      prefecture: getFirstStanaviWbValue_(basic,['都道府県正規化候補','都道府県取得値']),
      municipality: getFirstStanaviWbValue_(basic,['市区町村正規化候補','市区町村取得値']),
      buildingName: basic['建物名取得値'] || '',
      floor: basic['階数取得値'] || '',
      regularBusinessHours: getFirstStanaviWbValue_(basic,['通常営業時間正規化候補','通常営業時間公式表記','通常営業時間取得値']),
      sizeText: getFirstStanaviWbValue_(basic,['広さ公式表記','広さ取得値']),
      ceilingText: getFirstStanaviWbValue_(basic,['天井高公式表記','天井高取得値']),
      capacityText: getFirstStanaviWbValue_(basic,['利用人数公式表記','利用人数取得値']),
      equipment: {
        naturalLight:'あり', whiteHori:'なし', blackout:'条件付き',
        soundRecording:'未確認', wifi:'あり', makeupRoom:'なし',
        waitingRoom:'条件付き', kitchen:'あり', shower:'なし',
        bathtub:'未確認', parking:'条件付き', elevator:'あり'
      }
    };

    const saved = saveStanaviReviewWorkbenchAll(payload);
    checkEquipment_(saved && saved.ok, '12設備を正常保存できる', result);

    const after = saved.record.basic || {};
    checkEquipment_(
      after['自然光確定候補']==='あり' &&
      after['白ホリ確定候補']==='なし' &&
      after['遮光確定候補']==='条件付き' &&
      after['Wi-Fi確定候補']==='あり' &&
      after['エレベーター確定候補']==='あり',
      '保存後の再読込で設備値が一致する',
      result
    );

    payload.equipment.wifi='__INVALID__';
    const normalized = saveStanaviReviewWorkbenchAll(payload);
    checkEquipment_(
      normalized.record.basic['Wi-Fi確定候補']==='未確認',
      '不正設備値は未確認へ正規化される',
      result
    );
  } finally {
    equipmentHeaders.forEach(function(header){
      const column = headers.indexOf(header) + 1;
      sheet.getRange(row,column).setValue(snapshot[header]);
    });
    SpreadsheetApp.flush();
  }

  const restored = getStanaviReviewWorkbenchRecord(recordId).basic;
  checkEquipment_(
    equipmentHeaders.every(function(header){
      return String(restored[header]||'')===String(snapshot[header]||'');
    }),
    'テスト終了後に設備値を完全復元する',
    result
  );

  result.ok = result.errors.length===0;
  console.log(JSON.stringify(result,null,2));
  SpreadsheetApp.getUi().alert(
    '審査ワークベンチ設備総合テスト',
    result.ok
      ? 'PASS\n\n確認項目: '+result.checks.length+'件\nテストデータ残存: 0件'
      : 'FAIL\n\n'+result.errors.join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  return result;
}

function checkEquipment_(condition,name,result){
  const ok=Boolean(condition);
  result.checks.push({name:name,ok:ok});
  if(!ok) result.errors.push('確認失敗: '+name);
}
