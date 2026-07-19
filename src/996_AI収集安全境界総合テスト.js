/**
 * ================================================================
 * 996_AI収集安全境界総合テスト.gs
 * スタナビ｜AI収集1.2 読取専用総合テスト
 *
 * シートへ書き込まない。プロンプト、保存前検証、1箱重複判定を確認する。
 * ================================================================
 */
function testStanaviCollectionSafeRevisionAll() {
  const prompt = testStanaviCollectionPromptBoundaryAll();
  const validation = testStanaviCollectionStrictValidation_();
  const duplicate = testStanaviCollectionSameBoxRule_();
  const result = {
    ok: true,
    readOnly: true,
    testCount: Number(prompt.testCount || 0) + validation.testCount + duplicate.testCount,
    prompt: prompt,
    validation: validation,
    duplicate: duplicate,
    message: 'AI収集1.2の検索指示、保存前検証、同一URL別区画保護を確認しました。'
  };
  console.log(JSON.stringify(result, null, 2));
  return result;
}

function testStanaviCollectionStrictValidation_() {
  const valid = createStanaviCollectionValidationFixture_();
  const validResult = validateStanaviCollectionPayload_(valid);
  if (!validResult.ok) {
    throw new Error('正常JSONが検証に失敗しました。\n' + validResult.errors.join('\n'));
  }

  const wrongCondition = JSON.parse(JSON.stringify(valid));
  wrongCondition.studios[0].conditions = [{
    tag_name: '最低利用時間',
    tag_type: '予約条件',
    official_evidence: '最低2時間',
    source_ids: ['S1']
  }];
  assertStanaviCollectionValidationFails_(
    wrongCondition,
    '.raw_value がありません',
    '条件の誤形式'
  );

  const wrongPrice = JSON.parse(JSON.stringify(valid));
  wrongPrice.studios[0].prices = [{
    price_type: '通常料金2時間',
    normal_price: 10000,
    minimum_usage_hours: 2,
    official_text: '2時間10000円',
    condition: '最低2時間',
    source_ids: ['S1'],
    confirmation_status: '確認済み'
  }];
  assertStanaviCollectionValidationFails_(
    wrongPrice,
    '.price_type は',
    '料金区分の自由記述'
  );

  const missingOfficialUrl = JSON.parse(JSON.stringify(valid));
  missingOfficialUrl.studios[0].basic.official_url = '';
  assertStanaviCollectionValidationFails_(
    missingOfficialUrl,
    '.basic.official_url がありません',
    '公式URL欠落'
  );

  const unsupportedEvidence = JSON.parse(JSON.stringify(valid));
  unsupportedEvidence.studios[0].equipment = [{
    equipment_name: 'Wi-Fi',
    raw_value: 'あり',
    official_text: '',
    source_ids: [],
    confirmation_status: '確認済み'
  }];
  assertStanaviCollectionValidationFails_(
    unsupportedEvidence,
    '公式根拠・source_ids・確認済み状態が必要',
    '設備根拠欠落'
  );

  const wrongMeasurement = JSON.parse(JSON.stringify(valid));
  wrongMeasurement.studios[0].measurements = [{
    measurement_type: '広さ',
    raw_value: '撮影の引き約8m',
    normalized_value: 8,
    official_text: '撮影の引き約8m',
    source_ids: ['S1'],
    confirmation_status: '確認済み'
  }];
  assertStanaviCollectionValidationFails_(
    wrongMeasurement,
    '幅・奥行き・引きは広さへ保存しないでください',
    '撮影距離の広さ誤認'
  );

  const noCandidate = JSON.parse(JSON.stringify(valid));
  noCandidate.status = 'PARTIAL';
  noCandidate.summary.returned_count = 0;
  noCandidate.summary.discovered_count = 0;
  noCandidate.summary.error_count = 1;
  noCandidate.errors = ['検索機能を利用できない'];
  noCandidate.studios = [];
  const noCandidateResult = validateStanaviCollectionJson(JSON.stringify(noCandidate));
  if (!noCandidateResult.ok || noCandidateResult.saveAllowed) {
    throw new Error('検索不能0件JSONの保存を無効化できません。');
  }

  return {
    ok: true,
    testCount: 7,
    message: '正常1件、異常5件、検索不能0件の保存無効化を確認しました。'
  };
}

function testStanaviCollectionSameBoxRule_() {
  const url = 'https://example.com/studios/';
  const base = {
    url: url,
    name: normalizeStanaviCollectionDuplicateText_('松濤スタジオ Aスタジオ'),
    address: normalizeStanaviCollectionDuplicateText_('東京都渋谷区神山町1-1'),
    space: normalizeStanaviCollectionDuplicateText_('Aスタジオ')
  };
  const same = JSON.parse(JSON.stringify(base));
  const otherBox = {
    url: url,
    name: normalizeStanaviCollectionDuplicateText_('松濤スタジオ Bスタジオ'),
    address: base.address,
    space: normalizeStanaviCollectionDuplicateText_('Bスタジオ')
  };
  const sameNameNoSpaceA = { url: url, name: base.name, address: base.address, space: '' };
  const sameNameNoSpaceB = { url: url, name: base.name, address: base.address, space: '' };

  if (!isStanaviCollectionSameBox_(base, same)) {
    throw new Error('完全一致する1箱を重複と判定できません。');
  }
  if (isStanaviCollectionSameBox_(base, otherBox)) {
    throw new Error('同一URLの別区画を重複と誤判定しました。');
  }
  if (!isStanaviCollectionSameBox_(sameNameNoSpaceA, sameNameNoSpaceB)) {
    throw new Error('区画情報がない完全同名候補を重複と判定できません。');
  }

  return {
    ok: true,
    testCount: 3,
    message: '完全一致、同一URL別区画、区画情報なし完全同名を確認しました。'
  };
}

function assertStanaviCollectionValidationFails_(payload, expectedText, label) {
  const result = validateStanaviCollectionPayload_(payload);
  if (result.ok || result.errors.join('\n').indexOf(expectedText) === -1) {
    throw new Error(label + 'を検出できません。\n' + result.errors.join('\n'));
  }
}

function createStanaviCollectionValidationFixture_() {
  return {
    schema_version: STANAVI_WB_IMPORT.SCHEMA_VERSION,
    status: 'SUCCESS',
    job: {
      target_area: '渋谷区',
      collection_type: '新規収集',
      collection_date: '2026-07-16',
      requested_limit: 20,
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
      candidate_id: 'C001',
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
        studio_name: {
          raw_value: 'テストスタジオ',
          official_text: 'テストスタジオ',
          normalized_value: 'テストスタジオ',
          source_ids: ['S1']
        },
        official_url: 'https://example.invalid/studio',
        address: {
          raw_value: '東京都渋谷区テスト1-1',
          official_text: '東京都渋谷区テスト1-1',
          normalized_value: '東京都渋谷区テスト1-1',
          source_ids: ['S1']
        },
        prefecture: { raw_value: '東京都', normalized_value: '東京都', master_match_status: '未確認' },
        municipality: { raw_value: '渋谷区', normalized_value: '渋谷区', master_match_status: '未確認' },
        building_name: '',
        floor: '',
        space_name: '',
        regular_business_hours: { raw_value: '', official_text: '', normalized_value: '', source_ids: [] }
      },
      sources: [{
        source_id: 'S1',
        url: 'https://example.invalid/studio',
        source_type: '公式スタジオページ',
        official_status: '公式',
        confirmation_status: '確認済み',
        target_studio_name: 'テストスタジオ',
        evidence_text: '撮影スタジオとして案内されています。'
      }],
      access: [],
      prices: [],
      measurements: [],
      equipment: [],
      tag_candidates: [],
      purpose_candidates: [],
      conditions: [],
      notes: [],
      conflicts: [],
      review_items: []
    }]
  };
}
