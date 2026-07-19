/**
 * 930_料金保存総合テスト.gs
 * スタナビ｜審査ワークベンチ料金保存総合テスト
 * 実行関数（旧番号を互換維持）：test199_StanaviReviewWorkbenchPriceSave()
 */
function test199_StanaviReviewWorkbenchPriceSave(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const basicRows=filterStanaviWbBasicRecords_(readStanaviWbRows_(STANAVI_WB_READ_API.SHEETS.BASIC));
  if(!basicRows.length)throw new Error('WB_基本にテスト対象レコードがありません。');
  const target=basicRows[0];
  const recordId=String(target[STANAVI_WB_READ_API.RECORD_ID_HEADER]||'').trim();
  const inputCaseId=String(target[STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER]||'').trim();
  const definitions=getStanaviReviewWorkbenchSaveAreaDefinitions_();
  const initial=captureStanaviReviewWorkbenchSaveSnapshot_(ss,recordId,definitions);
  const sheet=ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.PRICE);
  const results=[];
  function check(name,condition){results.push({name:name,passed:condition===true,detail:''});if(condition!==true)throw new Error('FAIL: '+name);}
  try{
    check('保存入口：price領域を登録',definitions.some(function(x){return x.key==='price'&&x.sheetName===STANAVI_WB_READ_API.SHEETS.PRICE;}));
    const firstId=createStanaviWbImportId_(sheet,'WB料金ID','WP');
    saveStanaviReviewWorkbenchPrices_(ss,recordId,inputCaseId,[
      {priceType:'スチール',regularPrice:'22,000円',minimumHours:'3時間',officialText:'199スチール撮影 1時間22,000円',conditions:'税込',confirmationState:'確認済み',recordState:'有効'},
      {priceType:'ムービー',regularPrice:'27500',minimumHours:'4',officialText:'199ムービー撮影 1時間27,500円',conditions:'税込',confirmationState:'要再確認',recordState:'有効'},
      {priceType:'共通',regularPrice:'33000',minimumHours:'1.5',officialText:'199共通料金',conditions:'時間外別料金',confirmationState:'未確認',recordState:'有効'}
    ],new Date());
    let rows=readStanaviWbRelatedRows_(STANAVI_WB_READ_API.SHEETS.PRICE,recordId).filter(function(row){return String(row['公式料金表記']||'').indexOf('199')===0;});
    const steel=rows.filter(function(row){return row['料金区分候補']==='スチール';})[0];
    const movie=rows.filter(function(row){return row['料金区分候補']==='ムービー';})[0];
    const common=rows.filter(function(row){return row['料金区分候補']==='共通';})[0];
    check('正常系：スチール料金を保存',Boolean(steel));
    check('正常系：ムービー料金を保存',Boolean(movie));
    check('正常系：共通料金を保存',Boolean(common));
    check('正規化：22,000円→22000',Number(steel['通常料金数値候補'])===22000);
    check('正規化：3時間→3',Number(steel['最低利用時間数値候補'])===3);
    check('正規化：小数時間を保存',Number(common['最低利用時間数値候補'])===1.5);
    check('正常系：公式表記',steel['公式料金表記']==='199スチール撮影 1時間22,000円');
    check('正常系：適用条件',steel['適用条件']==='税込');
    check('正常系：確認状態',steel['確認状態']==='確認済み');

    saveStanaviReviewWorkbenchPrices_(ss,recordId,inputCaseId,[{priceId:steel['WB料金ID'],priceType:'スチール',regularPrice:'23000',minimumHours:'2',officialText:'更新後公式表記',conditions:'更新条件',confirmationState:'確認済み',recordState:'有効'}],new Date());
    let updated=readStanaviWbRelatedRows_(STANAVI_WB_READ_API.SHEETS.PRICE,recordId).filter(function(row){return row['WB料金ID']===steel['WB料金ID'];})[0];
    check('更新系：既存行を更新',Number(updated['通常料金数値候補'])===23000&&updated['公式料金表記']==='更新後公式表記');

    const headers=getStanaviWbImportHeaders_(sheet);
    const beforeInvalid=sheet.getRange(updated._sheetRow,1,1,headers.length).getValues()[0];
    let rejected=false;
    try{
      saveStanaviReviewWorkbenchPrices_(ss,recordId,inputCaseId,[
        {priceId:steel['WB料金ID'],priceType:'スチール',regularPrice:'24000',minimumHours:'2',officialText:'残ってはいけない',conditions:'',confirmationState:'確認済み',recordState:'有効'},
        {priceType:'その他',regularPrice:'-1',minimumHours:'abc',officialText:'不正',conditions:'',confirmationState:'未確認',recordState:'有効'}
      ],new Date());
    }catch(error){rejected=true;}
    check('異常系：不正料金を拒否',rejected);
    const afterInvalid=sheet.getRange(updated._sheetRow,1,1,headers.length).getValues()[0];
    check('ロールバック：既存料金を復元',JSON.stringify(beforeInvalid)===JSON.stringify(afterInvalid));

    saveStanaviReviewWorkbenchPrices_(ss,recordId,inputCaseId,[{priceId:steel['WB料金ID'],priceType:'スチール',regularPrice:'23000',minimumHours:'2',officialText:'更新後公式表記',conditions:'更新条件',confirmationState:'確認済み',recordState:'無効'}],new Date());
    const disabled=readStanaviWbRows_(STANAVI_WB_READ_API.SHEETS.PRICE).filter(function(row){return row['WB料金ID']===steel['WB料金ID'];})[0];
    check('無効化：レコード状態を無効',disabled['レコード状態']==='無効');
    check('再読込：無効行を公開対象から除外',!readStanaviWbRelatedRows_(STANAVI_WB_READ_API.SHEETS.PRICE,recordId).some(function(row){return row['WB料金ID']===steel['WB料金ID'];}));
  }finally{
    restoreStanaviReviewWorkbenchSaveSnapshot_(ss,recordId,definitions,initial);
    SpreadsheetApp.flush();
  }
  const after=captureStanaviReviewWorkbenchSaveSnapshot_(ss,recordId,definitions);
  check('完全復元：テスト開始前状態',compareStanaviReviewWorkbenchSnapshots199_(initial,after));
  const failed=results.filter(function(x){return !x.passed;});
  const report={ok:failed.length===0,test:'930_料金保存総合テスト',checked:results.length,passed:results.length-failed.length,failed:failed.length,results:results,message:failed.length?'FAIL':'PASS'};
  Logger.log(JSON.stringify(report,null,2));
  return report;
}

function compareStanaviReviewWorkbenchSnapshots199_(left,right){
  function normalize(snapshot){return snapshot.map(function(area){return {key:area.key,sheetName:area.sheetName,rows:area.rows.map(function(row){return {rowNumber:row.rowNumber,values:row.values.map(function(value){return value instanceof Date?value.getTime():value;}),formulas:row.formulas};})};});}
  return JSON.stringify(normalize(left))===JSON.stringify(normalize(right));
}
