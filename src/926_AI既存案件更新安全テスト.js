/**
 * 926_AI既存案件更新安全テスト.gs
 * 一時案件を新規作成し、安全更新・差異保護・全後片付けを確認する。
 */
function testStanaviExistingCollectionSafeUpdate() {
  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const url = 'https://example.invalid/stanavi-update-' + suffix;
  const basePayload = buildStanaviExistingUpdateTestPayload_(suffix, url, false);
  let created = null;
  let updated = null;

  try {
    created = importStanaviCollectionJsonAll(JSON.stringify(basePayload));
    if (!created || !created.ok || !created.studios || !created.studios.length) {
      throw new Error('テスト用の新規案件を作成できません。');
    }
    const recordId = created.studios[0].recordId;
    const updatePayload = buildStanaviExistingUpdateTestPayload_(suffix, url, true);
    updated = importStanaviCollectionJsonForExisting(recordId, JSON.stringify(updatePayload));

    const record = getStanaviWorkbenchRepositoryRecord(recordId);
    assertStanaviExistingUpdateTest_(record.basic['通常営業時間正規化候補'] === '9:00-18:00', '既存の非空営業時間を保護');
    assertStanaviExistingUpdateTest_(record.basic['自然光確定候補'] === 'あり', '未確認設備を補完');
    assertStanaviExistingUpdateTest_(record.access.length === 1 && record.access[0]['路線名確定候補'] === '更新線', 'アクセス追加');
    assertStanaviExistingUpdateTest_(record.prices.length === 1 && record.prices[0]['通常料金数値候補'] === 15000, '料金追加');
    assertStanaviExistingUpdateTest_(record.tagCandidates.length === 1, 'タグ候補追加');
    assertStanaviExistingUpdateTest_(record.conditions.length === 1, '利用条件追加');
    assertStanaviExistingUpdateTest_(record.notes.length === 1, '補足注意追加');
    assertStanaviExistingUpdateTest_((record.matches || []).some(function(row) {
      return String(row['照合種別'] || '') === '既存DB照合' &&
        String(row['対象項目'] || '') === '通常営業時間正規化候補';
    }), '差異アラート追加');

    return {
      ok: true,
      message: '既存案件更新の補完・上書き保護・差異アラートテストは正常です。'
    };
  } finally {
    if (updated && updated.jobId) rollbackStanaviCollectionAllByJobId_(updated.jobId);
    if (created && created.jobId) rollbackStanaviCollectionAllByJobId_(created.jobId);
    SpreadsheetApp.flush();
  }
}

function buildStanaviExistingUpdateTestPayload_(suffix, url, isUpdate) {
  const equipmentNames = [
    '自然光', '白ホリ', '遮光', '同録', 'Wi-Fi', 'メイクルーム',
    '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場', 'エレベーター'
  ];
  return {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      target_area: 'テスト区',
      collection_type: isUpdate ? '既存案件更新' : '新規収集',
      collection_date: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
      requested_limit: 1,
      prompt_version: 'STANAVI_COLLECTION_JSON_1.0'
    },
    summary: { discovered_count: 1, returned_count: 1, excluded_count: 0, error_count: 0, has_more: false },
    excluded_candidates: [], errors: [],
    studios: [{
      candidate_id: (isUpdate ? 'UPDATE_' : 'BASE_') + suffix,
      existing_studio_id: '', candidate_status: '候補', target_status: '対象',
      unit_status: '確定', subject_match_status: '一致', area_match_status: '一致',
      official_site_status: '確認済み', duplicate_status: '未照合', requires_human_review: true,
      basic: {
        studio_name: { raw_value: '既存更新テスト ' + suffix, official_text: '既存更新テスト', normalized_value: '既存更新テスト ' + suffix, source_ids: ['S1'] },
        official_url: url,
        address: { raw_value: '東京都テスト区2-2', official_text: '東京都テスト区2-2', normalized_value: '東京都テスト区2-2', source_ids: ['S1'] },
        prefecture: { raw_value: '東京都', normalized_value: '東京都', master_match_status: '未確認' },
        municipality: { raw_value: 'テスト区', normalized_value: 'テスト区', master_match_status: '未確認' },
        building_name: '', floor: '', space_name: '',
        regular_business_hours: {
          raw_value: isUpdate ? '10:00-20:00' : '9:00-18:00',
          official_text: isUpdate ? '10:00-20:00' : '9:00-18:00',
          normalized_value: isUpdate ? '10:00-20:00' : '9:00-18:00',
          source_ids: ['S1']
        }
      },
      sources: [{ source_id: 'S1', url: url, source_type: '公式スタジオページ', official_status: '公式', confirmation_status: '確認済み', target_studio_name: '既存更新テスト ' + suffix, evidence_text: isUpdate ? '更新時根拠' : '新規時根拠' }],
      access: isUpdate ? [{ station_name: '更新駅', route_name: '更新線', walk_minutes: 5, representative: true, official_text: '更新駅徒歩5分', source_ids: ['S1'], confirmation_status: '確認済み' }] : [],
      prices: isUpdate ? [{ price_type: 'スチール', normal_price: 15000, official_text: '1時間15,000円', condition: '', source_ids: ['S1'], confirmation_status: '確認済み' }] : [],
      measurements: [],
      equipment: equipmentNames.map(function(name) {
        const confirmed = isUpdate && name === '自然光';
        return { equipment_name: name, raw_value: confirmed ? 'あり' : '未確認', official_text: confirmed ? '自然光あり' : '', source_ids: confirmed ? ['S1'] : [], confirmation_status: confirmed ? '確認済み' : '未確認' };
      }),
      tag_candidates: isUpdate ? [{ tag_name: '大型窓', tag_type: '特徴', reason: '公式説明', official_evidence: '大型窓', source_ids: ['S1'] }] : [],
      purpose_candidates: [],
      conditions: isUpdate ? [{ condition_type: '要予約', raw_value: '事前予約必須', source_ids: ['S1'] }] : [],
      notes: isUpdate ? [{ note_type: '公開注意', raw_value: '搬入は事前連絡', source_ids: ['S1'] }] : [],
      conflicts: [], review_items: []
    }]
  };
}

function assertStanaviExistingUpdateTest_(condition, label) {
  if (!condition) throw new Error('既存案件更新安全テスト失敗: ' + label);
}
