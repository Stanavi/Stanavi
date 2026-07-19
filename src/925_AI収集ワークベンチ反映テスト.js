/**
 * 925_AI収集ワークベンチ反映テスト.gs
 * 収集JSONを9領域へ保存し、統合読込結果を検査してから全行を後片付けする。
 */
function testStanaviCollectionWorkbenchReflection() {
  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const equipmentNames = [
    '自然光', '白ホリ', '遮光', '同録', 'Wi-Fi', 'メイクルーム',
    '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場', 'エレベーター'
  ];
  const payload = {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      target_area: 'テスト区',
      collection_type: '新規収集',
      collection_date: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
      requested_limit: 1,
      prompt_version: 'STANAVI_COLLECTION_JSON_1.2_RECALL_SAFE'
    },
    summary: {
      discovered_count: 1,
      returned_count: 1,
      excluded_count: 0,
      error_count: 0,
      has_more: false
    },
    excluded_candidates: [],
    errors: [],
    studios: [{
      candidate_id: 'TEST_' + suffix,
      existing_studio_id: '',
      candidate_status: '候補',
      target_status: '対象',
      unit_status: '確定',
      subject_match_status: '一致',
      area_match_status: '一致',
      official_site_status: '確認済み',
      duplicate_status: '未照合',
      requires_human_review: true,
      basic: {
        studio_name: { raw_value: '反映テスト ' + suffix, official_text: '反映テスト', normalized_value: '反映テスト ' + suffix, source_ids: ['S1'] },
        official_url: 'https://example.invalid/stanavi-test-' + suffix,
        address: { raw_value: '東京都テスト区1-1', official_text: '東京都テスト区1-1', normalized_value: '東京都テスト区1-1', source_ids: ['S1'] },
        prefecture: { raw_value: '東京都', normalized_value: '東京都', master_match_status: '未確認' },
        municipality: { raw_value: 'テスト区', normalized_value: 'テスト区', master_match_status: '未確認' },
        building_name: 'テストビル', floor: '3階', space_name: 'Aスタジオ',
        regular_business_hours: { raw_value: '9:00-18:00', official_text: '9:00-18:00', normalized_value: '9:00-18:00', source_ids: ['S1'] }
      },
      sources: [{
        source_id: 'S1',
        url: 'https://example.invalid/stanavi-test-' + suffix,
        source_type: '公式スタジオページ',
        official_status: '公式',
        confirmation_status: '確認済み',
        target_studio_name: '反映テスト ' + suffix,
        evidence_text: '公式根拠テスト文章'
      }],
      access: [{ station_name: '反映駅', route_name: '反映線', walk_minutes: 7, representative: true, official_text: '反映駅から徒歩7分', source_ids: ['S1'], confirmation_status: '確認済み' }],
      prices: [{ price_type: 'スチール', normal_price: 12000, minimum_usage_hours: 2, official_text: '1時間12,000円、最低2時間', condition: '最低2時間', source_ids: ['S1'], confirmation_status: '確認済み' }],
      measurements: [
        { measurement_type: '広さ', raw_value: '42㎡', normalized_value: 42, official_text: '広さ42㎡', source_ids: ['S1'], confirmation_status: '確認済み' },
        { measurement_type: '天井高', raw_value: '255cm', normalized_value: 255, official_text: '天井高255cm', source_ids: ['S1'], confirmation_status: '確認済み' },
        { measurement_type: '利用人数', raw_value: '15名', normalized_value: 15, official_text: '最大15名', source_ids: ['S1'], confirmation_status: '確認済み' }
      ],
      equipment: equipmentNames.map(function(name) {
        return { equipment_name: name, raw_value: name === '自然光' ? 'あり' : '未確認', official_text: name === '自然光' ? '自然光あり' : '', source_ids: name === '自然光' ? ['S1'] : [], confirmation_status: name === '自然光' ? '確認済み' : '未確認' };
      }),
      tag_candidates: [{ tag_name: '大型窓', tag_type: '特徴', reason: '公式説明', official_evidence: '大型窓あり', source_ids: ['S1'] }],
      purpose_candidates: [{ tag_name: '商品撮影', tag_type: '利用目的', reason: '利用例', official_evidence: '商品撮影例', source_ids: ['S1'] }],
      conditions: [{ condition_type: '要予約', raw_value: '事前予約必須', source_ids: ['S1'] }],
      notes: [{ note_type: '公開注意', raw_value: '搬入は事前連絡', source_ids: ['S1'] }],
      conflicts: [],
      review_items: []
    }]
  };

  let result = null;
  try {
    result = importStanaviCollectionJsonAll(JSON.stringify(payload));
    assertStanaviCollectionReflectionTest_(result && result.ok && result.saved, '統合保存結果');
    assertStanaviCollectionReflectionTest_(result.studios && result.studios.length === 1, '保存レコードID');

    const record = getStanaviWorkbenchRepositoryRecord(result.studios[0].recordId);
    assertStanaviCollectionReflectionTest_(record.basic['広さ数値候補'] === 42, '広さ');
    assertStanaviCollectionReflectionTest_(record.basic['天井高数値候補'] === 255, '天井高');
    assertStanaviCollectionReflectionTest_(record.basic['利用人数上限候補'] === 15, '利用人数');
    assertStanaviCollectionReflectionTest_(record.basic['自然光確定候補'] === 'あり', '設備');
    assertStanaviCollectionReflectionTest_(record.basic['棟・区画取得値'] === 'Aスタジオ', '利用区画');
    assertStanaviCollectionReflectionTest_(record.access.length === 1 && record.access[0]['路線名確定候補'] === '反映線', 'アクセス路線');
    assertStanaviCollectionReflectionTest_(record.prices.length === 1 && record.prices[0]['通常料金数値候補'] === 12000, '料金');
    assertStanaviCollectionReflectionTest_(record.prices[0]['最低利用時間数値候補'] === 2, '最低利用時間');
    assertStanaviCollectionReflectionTest_(record.tagCandidates.length === 2, 'タグ・用途候補');
    assertStanaviCollectionReflectionTest_(record.conditions.length === 1, '利用条件');
    assertStanaviCollectionReflectionTest_(record.notes.length === 1, '補足注意');
    assertStanaviCollectionReflectionTest_(record.sources.length === 1 && record.sources[0]['原文抜粋'] === '公式根拠テスト文章', '情報根拠');

    return {
      ok: true,
      verifiedFieldCount: 12,
      correctFieldCount: 12,
      workbenchAccuracyPercent: 100,
      message: '収集JSONの9領域反映テストは正常です。'
    };
  } finally {
    if (result && result.jobId) {
      rollbackStanaviCollectionAllByJobId_(result.jobId);
      SpreadsheetApp.flush();
    }
  }
}

function assertStanaviCollectionReflectionTest_(condition, label) {
  if (!condition) throw new Error('AI収集反映テスト失敗: ' + label);
}
