/**
 * ================================================================
 * 995_今回統合アラート画面テスト.gs
 * スタナビ｜アラート画面確認用の一時案件
 *
 * setupで1件だけ作成し、cleanupは保存した入力案件IDとの完全一致行だけを削除する。
 * 実在する名称・URL・住所は使用しない。
 * ================================================================
 */
const STANAVI_ALERT_UI_TEST_PROPERTY = {
  JOB_ID: 'STANAVI_ALERT_UI_TEST_JOB_ID',
  RECORD_ID: 'STANAVI_ALERT_UI_TEST_RECORD_ID'
};

function setupStanaviAlertUiTestFixture() {
  const properties = PropertiesService.getScriptProperties();
  const activeJobId = String(properties.getProperty(STANAVI_ALERT_UI_TEST_PROPERTY.JOB_ID) || '').trim();
  if (activeJobId) {
    throw new Error('前回のアラート画面テストが記録されています。先にcleanupStanaviAlertUiTestFixtureを実行してください。');
  }

  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const marker = 'STANAVI_TEST_ALERT_' + suffix;
  const equipmentNames = [
    '自然光','白ホリ','遮光','同録','Wi-Fi','メイクルーム',
    '控室','キッチン','シャワー','バスタブ','駐車場','エレベーター'
  ];
  const reviewItems = [
    ['official_url','情報不足','公式URLの確認が必要です。','高','公式サイトを開きURLを確認してください。'],
    ['natural_light','情報不足','自然光の有無を確認できません。','中','公式設備ページを確認してください。'],
    ['access','情報不足','アクセス情報の確認が必要です。','中','公式アクセスページを確認してください。'],
    ['prices','情報不足','通常料金の確認が必要です。','高','公式料金ページを確認してください。'],
    ['minimum_usage_hours','情報不足','最低利用時間の確認が必要です。','中','公式料金・利用規約を確認してください。'],
    ['unknown_field_x','その他','分類先未定のテストアラートです。','低','審査管理で分類先を確認してください。']
  ].map(function(item) {
    return {
      field_name:item[0], issue_type:item[1], issue_detail:item[2],
      priority:item[3], recommended_check:item[4], related_source_ids:['S1']
    };
  });
  const payload = {
    schema_version:'STANAVI_COLLECTION_1.0', status:'SUCCESS',
    job:{
      target_area:'テスト区', collection_type:'新規収集',
      collection_date:Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd'),
      requested_limit:1, prompt_version:'STANAVI_COLLECTION_JSON_1.1_RECALL'
    },
    summary:{discovered_count:1,returned_count:1,excluded_count:0,error_count:0,has_more:false},
    excluded_candidates:[], errors:[],
    studios:[{
      candidate_id:marker, existing_studio_id:'', candidate_status:'候補', target_status:'対象',
      unit_status:'要確認', subject_match_status:'一致', area_match_status:'一致',
      official_site_status:'確認済み', duplicate_status:'未照合', requires_human_review:true,
      basic:{
        studio_name:{raw_value:marker,official_text:marker,normalized_value:marker,source_ids:['S1']},
        official_url:'https://example.invalid/' + marker.toLowerCase(),
        address:{raw_value:'東京都テスト区9-9',official_text:'東京都テスト区9-9',normalized_value:'東京都テスト区9-9',source_ids:['S1']},
        prefecture:{raw_value:'東京都',normalized_value:'東京都',master_match_status:'未確認'},
        municipality:{raw_value:'テスト区',normalized_value:'テスト区',master_match_status:'未確認'},
        building_name:'テストビル',floor:'9階',space_name:'TEST',
        regular_business_hours:{raw_value:'未確認',official_text:'',normalized_value:'',source_ids:[]}
      },
      sources:[{
        source_id:'S1',url:'https://example.invalid/' + marker.toLowerCase(),
        source_type:'公式スタジオページ',official_status:'公式',confirmation_status:'確認済み',
        target_studio_name:marker,evidence_text:'アラート画面表示確認専用のテスト根拠です。'
      }],
      access:[{
        station_name:'テスト駅',route_name:'テスト線',walk_minutes:9,representative:true,
        official_text:'テスト駅から徒歩9分',source_ids:['S1'],confirmation_status:'未確認'
      }],
      prices:[{
        price_type:'スチール',normal_price:null,official_text:'料金未確認',condition:'最低利用時間未確認',
        source_ids:['S1'],confirmation_status:'未確認'
      }],
      measurements:[],
      equipment:equipmentNames.map(function(name) {
        return {equipment_name:name,raw_value:'未確認',official_text:'',source_ids:[],confirmation_status:'未確認'};
      }),
      tag_candidates:[],purpose_candidates:[],conditions:[],notes:[],conflicts:[],review_items:reviewItems
    }]
  };

  let result = null;
  try {
    result = importStanaviCollectionJsonAll(JSON.stringify(payload));
    if (!result || !result.ok || !result.jobId || !result.studios || !result.studios.length) {
      throw new Error('アラート画面テスト案件を作成できません。');
    }
    const recordId = String(result.studios[0].recordId || '').trim();
    const record = getStanaviReviewWorkbenchRecord(recordId);
    const byTab = record && record.alertSummary ? record.alertSummary.byTab || {} : {};
    const expected = {basic:1,equipment:1,access:1,price:2,review:1};
    Object.keys(expected).forEach(function(key) {
      if (Number(byTab[key] || 0) !== expected[key]) {
        throw new Error('タブ別アラート件数が不正です: ' + key + ' expected=' + expected[key] + ' actual=' + Number(byTab[key] || 0));
      }
    });
    properties.setProperties({
      STANAVI_ALERT_UI_TEST_JOB_ID:String(result.jobId),
      STANAVI_ALERT_UI_TEST_RECORD_ID:recordId
    }, false);
    const output = {
      ok:true,marker:marker,jobId:String(result.jobId),recordId:recordId,
      alertCount:Number(record.alertSummary.open || 0),byTab:byTab,
      message:'画面確認用テスト案件を1件作成しました。cleanup実行まで残します。'
    };
    console.log(JSON.stringify(output,null,2));
    return output;
  } catch (error) {
    if (result && result.jobId) rollbackStanaviCollectionAllByJobId_(result.jobId);
    properties.deleteProperty(STANAVI_ALERT_UI_TEST_PROPERTY.JOB_ID);
    properties.deleteProperty(STANAVI_ALERT_UI_TEST_PROPERTY.RECORD_ID);
    SpreadsheetApp.flush();
    throw error;
  }
}

function cleanupStanaviAlertUiTestFixture() {
  const properties = PropertiesService.getScriptProperties();
  const jobId = String(properties.getProperty(STANAVI_ALERT_UI_TEST_PROPERTY.JOB_ID) || '').trim();
  const recordId = String(properties.getProperty(STANAVI_ALERT_UI_TEST_PROPERTY.RECORD_ID) || '').trim();
  if (!jobId) throw new Error('削除対象のテスト入力案件IDが記録されていません。');
  rollbackStanaviCollectionAllByJobId_(jobId);
  SpreadsheetApp.flush();
  properties.deleteProperty(STANAVI_ALERT_UI_TEST_PROPERTY.JOB_ID);
  properties.deleteProperty(STANAVI_ALERT_UI_TEST_PROPERTY.RECORD_ID);
  const output = {ok:true,deletedJobId:jobId,deletedRecordId:recordId,message:'テスト入力案件IDと完全一致する行だけを削除しました。'};
  console.log(JSON.stringify(output,null,2));
  return output;
}

function getStanaviAlertUiTestFixtureStatus() {
  const properties = PropertiesService.getScriptProperties();
  const output = {
    ok:true,readOnly:true,
    jobId:String(properties.getProperty(STANAVI_ALERT_UI_TEST_PROPERTY.JOB_ID) || '').trim(),
    recordId:String(properties.getProperty(STANAVI_ALERT_UI_TEST_PROPERTY.RECORD_ID) || '').trim()
  };
  console.log(JSON.stringify(output,null,2));
  return output;
}
