/**
 * スタナビ｜審査ワークベンチ料金保存
 * 300の保存入口から呼び出す。単独でロックは取得しない。
 */
function saveStanaviReviewWorkbenchPrices_(ss,recordId,inputCaseId,rows,now){
  const sheet=ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.PRICE);
  if(!sheet)throw new Error('WB_料金シートが見つかりません。');
  const headers=getStanaviWbImportHeaders_(sheet);
  const required=['WB料金ID','WBレコードID','入力案件ID','料金区分候補','通常料金数値候補','最低利用時間数値候補','公式料金表記','適用条件','確認状態','作成日時','最終更新日時','レコード状態'];
  required.forEach(function(header){if(headers.indexOf(header)===-1)throw new Error('WB_料金に必要な列がありません: '+header);});
  const lastRow=sheet.getLastRow();
  const width=headers.length;
  const count=Math.max(lastRow-STANAVI_WB_READ_API.DATA_START_ROW+1,0);
  const values=count?sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW,1,count,width).getValues():[];
  const existing={};
  values.forEach(function(row,index){const item={};headers.forEach(function(h,c){item[h]=row[c];});if(String(item['WBレコードID']||'').trim()===recordId)existing[String(item['WB料金ID']||'').trim()]={row:STANAVI_WB_READ_API.DATA_START_ROW+index,values:row,item:item};});
  const touched=[];
  const appended=[];
  let nextRow=Math.max(sheet.getLastRow()+1,STANAVI_WB_READ_API.DATA_START_ROW);
  let nextIdNumber=Number(createStanaviWbImportId_(sheet,'WB料金ID','WP').replace(/^WP/,''));
  try{
    rows.forEach(function(raw){
      const priceId=String(raw.priceId||'').trim();
      const old=priceId?existing[priceId]:null;
      if(priceId&&!old)throw new Error('対象のWB料金IDが見つかりません: '+priceId);
      const id=priceId||('WP'+String(nextIdNumber++).padStart(6,'0'));
      const type=['スチール','ムービー','共通','その他','未確認'].indexOf(String(raw.priceType||''))!==-1?String(raw.priceType):'未確認';
      const price=normalizeStanaviReviewPriceNumber_(raw.regularPrice,'通常料金');
      const minimum=normalizeStanaviReviewPriceNumber_(raw.minimumHours,'最低利用時間');
      const confirmation=['確認済み','未確認','要再確認','取得失敗','ページ不存在','対象外'].indexOf(String(raw.confirmationState||''))!==-1?String(raw.confirmationState):'未確認';
      const state=String(raw.recordState||'有効')==='無効'?'無効':'有効';
      const record=old?Object.assign({},old.item):{};
      Object.assign(record,{'WB料金ID':id,'WBレコードID':recordId,'入力案件ID':inputCaseId,'料金区分候補':type,'通常料金数値候補':price,'最低利用時間数値候補':minimum,'公式料金表記':normalizeStanaviReviewPriceText_(raw.officialText),'適用条件':normalizeStanaviReviewPriceText_(raw.conditions),'確認状態':confirmation,'人間確認要否':confirmation==='確認済み'?'不要':'必要','作成日時':old?old.item['作成日時']||now:now,'最終更新日時':now,'レコード状態':state});
      const output=headers.map(function(h){return record[h]===undefined?'':record[h];});
      if(old){touched.push(old);sheet.getRange(old.row,1,1,width).setValues([output]);}
      else{const rowNumber=nextRow++;sheet.getRange(rowNumber,1,1,width).setValues([output]);appended.push(rowNumber);}
    });
  }catch(error){
    appended.forEach(function(row){sheet.getRange(row,1,1,width).clearContent();});
    touched.forEach(function(old){sheet.getRange(old.row,1,1,width).setValues([old.values]);});
    SpreadsheetApp.flush();
    throw new Error('料金保存を取り消しました。原因: '+error.message);
  }
}

function normalizeStanaviReviewPriceText_(value){return value==null?'':String(value).trim();}
function normalizeStanaviReviewPriceNumber_(value,label){
  const text=normalizeStanaviReviewPriceText_(value).normalize('NFKC').replace(/[,円時間]/g,'').trim();
  if(text==='')return '';
  const number=Number(text);
  if(!Number.isFinite(number)||number<0)throw new Error(label+'は0以上の数値で入力してください。');
  return number;
}
