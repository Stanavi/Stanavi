/**
 * 900_システム総合テスト.gs
 * スタナビ｜ワークベンチ総合テスト
 *
 * 方針：
 * - テスト実行回数を最小化する
 * - 正常系・データなし系・異常系・ロールバックを1回で確認する
 * - 一時診断関数や個別修復関数は置かない
 */

/**
 * 最小動作確認用。
 * シートへは保存しない。
 */
function testStanaviCollectionJsonValidation() {
  const sample = {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      collection_type: '新規収集',
      target_area: '東京都渋谷区',
      requested_limit: 1,
      collection_date: '2026-07-12',
      job_status: '完了'
    },
    summary: {
      discovered_count: 1,
      returned_count: 1,
      excluded_count: 0,
      existing_match_count: 0,
      duplicate_suspect_count: 0,
      needs_review_count: 0,
      error_count: 0,
      has_more: false,
      continuation_context: []
    },
    studios: [
      {
        candidate_id: 'CAND-001',
        temporary_studio_id: null,
        existing_studio_id: null,
        candidate_status: '新規候補',
        target_status: '対象',
        unit_status: '確定',
        subject_match_status: '一致',
        official_site_status: '確認済み',
        area_match_status: '一致',
        duplicate_status: '新規',
        requires_human_review: false,
        basic: {
          studio_name: {
            raw_value: 'テストスタジオ',
            official_text: 'テストスタジオ',
            normalized_value: 'テストスタジオ',
            match_status: '一致',
            source_ids: ['SRC-001'],
            review_note: null
          },
          official_url: 'https://example.com/studio',
          address: {
            raw_value: '東京都渋谷区',
            official_text: '東京都渋谷区',
            normalized_value: '東京都渋谷区',
            match_status: '一致',
            source_ids: ['SRC-001'],
            review_note: null
          },
          prefecture: {
            raw_value: '東京都',
            normalized_value: '東京都',
            master_match_status: '未確認'
          },
          municipality: {
            raw_value: '渋谷区',
            normalized_value: '渋谷区',
            master_match_status: '未確認'
          },
          building_name: null,
          floor: null,
          regular_business_hours: {
            raw_value: null,
            official_text: null,
            normalized_value: null,
            match_status: '未確認',
            source_ids: []
          }
        },
        access: [],
        prices: [],
        measurements: [],
        equipment: [],
        tag_candidates: [],
        purpose_candidates: [],
        conditions: [],
        notes: [],
        sources: [
          {
            source_id: 'SRC-001',
            url: 'https://example.com/studio',
            page_title: 'テストスタジオ',
            source_type: '公式スタジオページ',
            official_status: '公式',
            target_studio_name: 'テストスタジオ',
            retrieved_date: '2026-07-12',
            confirmation_status: '確認済み',
            note: null
          }
        ],
        conflicts: [],
        review_items: []
      }
    ],
    excluded_candidates: [],
    errors: [],
    quality_check: {
      json_only: true,
      schema_valid: true
    }
  };

  const result = validateStanaviCollectionJson(JSON.stringify(sample));

  console.log(JSON.stringify(result, null, 2));

  if (!result.ok) {
    throw new Error(result.errors.join('\n'));
  }

  return result;
}

/**
 * ================================================================
 * スタナビ｜AI返却JSON テスト保存関数
 * 追加先：60_Database.gs の末尾
 *
 * 実行関数：
 * testStanaviCollectionJsonImport()
 *
 * 成功すると、以下へ各1件ずつ保存する。
 * - WB_入力案件
 * - WB_基本
 * - WB_情報根拠
 *
 * WB_照合は、今回のサンプルに不一致がないため0件。
 *
 * 確認完了後、この関数は削除してよい。
 * ================================================================
 */

function testStanaviCollectionJsonImport() {
  const sample = {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      collection_type: '新規収集',
      target_area: '東京都渋谷区',
      requested_limit: 1,
      collection_date: '2026-07-12',
      job_status: '完了'
    },
    summary: {
      discovered_count: 1,
      returned_count: 1,
      excluded_count: 0,
      existing_match_count: 0,
      duplicate_suspect_count: 0,
      needs_review_count: 0,
      error_count: 0,
      has_more: false,
      continuation_context: []
    },
    studios: [
      {
        candidate_id: 'CAND-001',
        temporary_studio_id: null,
        existing_studio_id: null,
        candidate_status: '新規候補',
        target_status: '対象',
        unit_status: '確定',
        subject_match_status: '一致',
        official_site_status: '確認済み',
        area_match_status: '一致',
        duplicate_status: '新規',
        requires_human_review: false,
        basic: {
          studio_name: {
            raw_value: 'テストスタジオ',
            official_text: 'テストスタジオ',
            normalized_value: 'テストスタジオ',
            match_status: '一致',
            source_ids: ['SRC-001'],
            review_note: null
          },
          official_url: 'https://example.com/studio',
          address: {
            raw_value: '東京都渋谷区',
            official_text: '東京都渋谷区',
            normalized_value: '東京都渋谷区',
            match_status: '一致',
            source_ids: ['SRC-001'],
            review_note: null
          },
          prefecture: {
            raw_value: '東京都',
            normalized_value: '東京都',
            master_match_status: '未確認'
          },
          municipality: {
            raw_value: '渋谷区',
            normalized_value: '渋谷区',
            master_match_status: '未確認'
          },
          building_name: null,
          floor: null,
          regular_business_hours: {
            raw_value: null,
            official_text: null,
            normalized_value: null,
            match_status: '未確認',
            source_ids: []
          }
        },
        access: [],
        prices: [],
        measurements: [],
        equipment: [],
        tag_candidates: [],
        purpose_candidates: [],
        conditions: [],
        notes: [],
        sources: [
          {
            source_id: 'SRC-001',
            url: 'https://example.com/studio',
            page_title: 'テストスタジオ',
            source_type: '公式スタジオページ',
            official_status: '公式',
            target_studio_name: 'テストスタジオ',
            retrieved_date: '2026-07-12',
            confirmation_status: '確認済み',
            note: '保存動作確認用'
          }
        ],
        conflicts: [],
        review_items: []
      }
    ],
    excluded_candidates: [],
    errors: [],
    quality_check: {
      json_only: true,
      schema_valid: true,
      duplicate_checked: true,
      subject_mixing_checked: true,
      official_url_checked: true,
      source_linkage_checked: true,
      unsupported_inference_checked: true,
      price_conversion_checked: true,
      tax_status_checked: true,
      area_match_checked: true,
      summary_count_checked: true,
      remaining_high_priority_issues: 0
    }
  };

  const result = importStanaviCollectionJson(
    JSON.stringify(sample)
  );

  console.log(JSON.stringify(result, null, 2));

  SpreadsheetApp.getActiveSpreadsheet().toast(
    result.message,
    'スタナビ｜テスト保存',
    8
  );

  return result;
}

/**
 * 実機確認用。
 *
 * WB_基本の1件目を読み、関連領域の件数をダイアログとログへ表示する。
 * データは変更しない。
 */
function testStanaviWorkbenchRepositoryRead() {
  const result = getStanaviWorkbenchRepositoryRecord(1);

  if (!result.total) {
    SpreadsheetApp.getUi().alert(
      'WB統合読込API テスト',
      result.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    console.log(JSON.stringify(result, null, 2));
    return result;
  }

  const studioName = getFirstStanaviWbValue_(
    result.basic,
    [
      'スタジオ名確定候補',
      'スタジオ名候補',
      'スタジオ名取得値',
      'スタジオ名'
    ]
  );

  const lines = [
    '統合読込に成功しました。',
    '',
    '表示番号: ' + result.index + ' / ' + result.total,
    'WBレコードID: ' + result.recordId,
    'スタジオ名: ' + (studioName || '未入力'),
    '',
    'アクセス: ' + result.counts.access + '件',
    '料金: ' + result.counts.prices + '件',
    'タグ候補: ' + result.counts.tagCandidates + '件',
    '利用条件: ' + result.counts.conditions + '件',
    '補足・注意: ' + result.counts.notes + '件',
    '情報根拠: ' + result.counts.sources + '件',
    '照合: ' + result.counts.matches + '件',
    'アラート: ' + result.counts.alerts + '件'
  ];

  SpreadsheetApp.getUi().alert(
    'WB統合読込API テスト',
    lines.join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  console.log(JSON.stringify(result, null, 2));
  return result;
}

/**
 * 詳細情報の総合テスト。
 *
 * 1回の実行で以下を確認する。
 * 1. 正常系：正しい値が保存・読込できる
 * 2. データなし系：空欄・なし・0件を正しく扱える
 * 3. 異常系：定義外の値が入力規則で拒否される
 * 4. ロールバック：異常値が残らない
 * 5. 後処理：テストデータを入力案件ID単位で削除する
 */
function testStanaviDetailInfoComprehensive() {
  const results = {
    normalCase: false,
    noDataCase: false,
    invalidCase: false,
    rollbackCase: false,
    cleanup: false
  };

  const createdJobIds = [];

  try {
    // ------------------------------------------------------------
    // 1. 正常系
    // ------------------------------------------------------------
    const normalPayload = buildStanaviDetailInfoNormalTestPayload_();

    const normalResult =
      importStanaviCollectionJsonWithDetailInfo(
        JSON.stringify(normalPayload)
      );

    createdJobIds.push(normalResult.jobId);

    const normalRead =
      getStanaviWorkbenchRepositoryRecord(
        normalResult.studios[0].recordId
      );

    const normalBasic = normalRead.basic;

    if (
      normalRead.counts.access !== 1 ||
      normalRead.counts.prices !== 2 ||
      Number(normalBasic['広さ数値候補']) !== 120 ||
      Number(normalBasic['天井高数値候補']) !== 3.5 ||
      normalBasic['Wi-Fi確定候補'] !== 'あり' ||
      normalBasic['駐車場確定候補'] !== '条件付き' ||
      Number(normalBasic['駐車可能台数候補']) !== 1
    ) {
      throw new Error(
        '正常系の保存・読込結果が期待値と一致しません。'
      );
    }

    results.normalCase = true;

    // ------------------------------------------------------------
    // 2. データなし系
    // ------------------------------------------------------------
    const noDataPayload = buildStanaviDetailInfoNoDataTestPayload_();

    const noDataResult =
      importStanaviCollectionJsonWithDetailInfo(
        JSON.stringify(noDataPayload)
      );

    createdJobIds.push(noDataResult.jobId);

    const noDataRead =
      getStanaviWorkbenchRepositoryRecord(
        noDataResult.studios[0].recordId
      );

    const noDataBasic = noDataRead.basic;

    if (
      noDataRead.counts.access !== 0 ||
      noDataRead.counts.prices !== 0 ||
      noDataBasic['広さ数値候補'] !== '' ||
      noDataBasic['天井高数値候補'] !== '' ||
      noDataBasic['Wi-Fi確定候補'] !== 'なし' ||
      noDataBasic['駐車場確定候補'] !== 'なし' ||
      noDataBasic['駐車可能台数候補'] !== ''
    ) {
      throw new Error(
        'データなし系の保存・読込結果が期待値と一致しません。'
      );
    }

    results.noDataCase = true;

    // ------------------------------------------------------------
    // 3. 異常系
    // 正常系で作成した行の Wi-Fi確定候補 に定義外の値を
    // 意図的に保存し、入力規則が拒否するか確認する。
    // ------------------------------------------------------------
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const basicSheet = ss.getSheetByName('WB_基本');

    if (!basicSheet) {
      throw new Error('WB_基本シートが見つかりません。');
    }

    const headers = getStanaviWbImportHeaders_(basicSheet);
    const idColumn = headers.indexOf('WBレコードID') + 1;
    const wifiColumn = headers.indexOf('Wi-Fi確定候補') + 1;

    if (!idColumn || !wifiColumn) {
      throw new Error(
        '異常系確認に必要な列が見つかりません。'
      );
    }

    const targetRow = findStanaviTestRowByValue_(
      basicSheet,
      idColumn,
      normalResult.studios[0].recordId
    );

    if (!targetRow) {
      throw new Error(
        '異常系確認対象のWBレコードが見つかりません。'
      );
    }

    const wifiCell = basicSheet.getRange(
      targetRow,
      wifiColumn
    );

    const beforeValue = wifiCell.getDisplayValue();
    let rejected = false;

    try {
      wifiCell.setValue('あるよ');
      SpreadsheetApp.flush();
    } catch (error) {
      rejected = true;
    }

    if (!rejected) {
      throw new Error(
        '定義外の値「あるよ」が拒否されませんでした。'
      );
    }

    results.invalidCase = true;

    // 拒否後に元の値が保持されていることを確認する。
    const afterValue = wifiCell.getDisplayValue();

    if (afterValue !== beforeValue) {
      throw new Error(
        '異常値の拒否後に元の値が保持されていません。'
      );
    }

    results.rollbackCase = true;

    // ------------------------------------------------------------
    // 4. 後処理
    // ------------------------------------------------------------
    createdJobIds.forEach(function(jobId) {
      rollbackStanaviDetailInfoImport_(jobId);
    });

    SpreadsheetApp.flush();
    results.cleanup = true;

    SpreadsheetApp.getUi().alert(
      '詳細情報 総合テスト',
      [
        '総合結果：PASS',
        '',
        '正常系：OK',
        'データなし系：OK',
        '異常系：OK',
        '異常値の残存なし：OK',
        'テストデータ削除：OK'
      ].join('\n'),
      SpreadsheetApp.getUi().ButtonSet.OK
    );

    console.log(JSON.stringify({
      ok: true,
      results: results
    }, null, 2));

    return {
      ok: true,
      results: results
    };
  } catch (error) {
    // 途中失敗時も、作成済みのテスト案件を可能な範囲で削除する。
    createdJobIds.forEach(function(jobId) {
      try {
        rollbackStanaviDetailInfoImport_(jobId);
      } catch (cleanupError) {
        console.error(cleanupError);
      }
    });

    SpreadsheetApp.flush();

    console.error(JSON.stringify({
      ok: false,
      results: results,
      error: error.message
    }, null, 2));

    throw new Error(
      '詳細情報総合テストに失敗しました。原因: ' +
      error.message
    );
  }
}

function findStanaviTestRowByValue_(
  sheet,
  column,
  targetValue
) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 4) {
    return 0;
  }

  const values = sheet
    .getRange(
      4,
      column,
      lastRow - 3,
      1
    )
    .getDisplayValues();

  const target = String(targetValue || '').trim();

  for (let index = 0; index < values.length; index++) {
    if (
      String(values[index][0] || '').trim() === target
    ) {
      return index + 4;
    }
  }

  return 0;
}

function buildStanaviDetailInfoNormalTestPayload_() {
  return {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      collection_type: '新規収集',
      target_area: '東京都渋谷区',
      requested_limit: 1,
      collection_date: '2026-07-12',
      job_status: '完了'
    },
    summary: {
      discovered_count: 1,
      returned_count: 1,
      excluded_count: 0,
      existing_match_count: 0,
      duplicate_suspect_count: 0,
      needs_review_count: 0,
      error_count: 0,
      has_more: false,
      continuation_context: []
    },
    studios: [
      {
        candidate_id: 'CAND-COMPREHENSIVE-YES-001',
        temporary_studio_id: null,
        existing_studio_id: null,
        candidate_status: '新規候補',
        target_status: '対象',
        unit_status: '確定',
        subject_match_status: '一致',
        official_site_status: '確認済み',
        area_match_status: '一致',
        duplicate_status: '新規',
        requires_human_review: false,
        basic: {
          studio_name: {
            raw_value: '総合正常系テストスタジオ',
            official_text: '総合正常系テストスタジオ',
            normalized_value: '総合正常系テストスタジオ',
            match_status: '一致',
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          },
          official_url:
            'https://example.com/comprehensive-yes',
          address: {
            raw_value: '東京都渋谷区神南1-2-3',
            official_text: '東京都渋谷区神南1-2-3',
            normalized_value: '東京都渋谷区神南1-2-3',
            match_status: '一致',
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          },
          prefecture: {
            raw_value: '東京都',
            normalized_value: '東京都',
            master_match_status: '未確認'
          },
          municipality: {
            raw_value: '渋谷区',
            normalized_value: '渋谷区',
            master_match_status: '未確認'
          },
          building_name: '',
          floor: '',
          regular_business_hours: {
            raw_value: '',
            official_text: '',
            normalized_value: '',
            match_status: '未確認',
            source_ids: []
          }
        },
        access: [
          {
            station_name: {
              raw_value: '渋谷駅',
              normalized_value: '渋谷駅'
            },
            line_name: {
              raw_value: 'JR山手線',
              normalized_value: 'JR山手線'
            },
            walk_minutes: 6,
            is_representative: true,
            display_order: 1,
            confirmation_status: '確認済み',
            requires_human_review: false,
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          }
        ],
        prices: [
          {
            price_type: 'スチール',
            normal_price: {
              raw_value: '22,000円/時間',
              numeric_value: 22000
            },
            minimum_usage_hours: 3,
            official_text: 'スチール 22,000円/時間',
            confirmation_status: '確認済み',
            requires_human_review: false,
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          },
          {
            price_type: 'ムービー',
            normal_price: {
              raw_value: '27,500円/時間',
              numeric_value: 27500
            },
            minimum_usage_hours: 3,
            official_text: 'ムービー 27,500円/時間',
            confirmation_status: '確認済み',
            requires_human_review: false,
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          }
        ],
        measurements: [
          {
            measurement_type: '広さ',
            raw_value: '120㎡',
            numeric_value: 120,
            official_text: '120㎡',
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          },
          {
            measurement_type: '天井高',
            raw_value: '3.5m',
            numeric_value: 3.5,
            official_text: '天井高3.5m',
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          }
        ],
        equipment: [
          {
            equipment_name: 'Wi-Fi',
            value: 'あり',
            normalized_value: 'あり',
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          },
          {
            equipment_name: '駐車場',
            value: 'あり（1台）',
            normalized_value: '条件付き',
            parking_capacity: 1,
            source_ids: ['SRC-COMPREHENSIVE-YES-001']
          }
        ],
        tag_candidates: [],
        purpose_candidates: [],
        conditions: [],
        notes: [],
        sources: [
          {
            source_id: 'SRC-COMPREHENSIVE-YES-001',
            url:
              'https://example.com/comprehensive-yes',
            page_title: '総合正常系テストスタジオ',
            source_type: '公式スタジオページ',
            official_status: '公式',
            target_studio_name:
              '総合正常系テストスタジオ',
            retrieved_date: '2026-07-12',
            confirmation_status: '確認済み',
            note: '総合正常系テスト'
          }
        ],
        conflicts: [],
        review_items: []
      }
    ],
    excluded_candidates: [],
    errors: [],
    quality_check: {
      json_only: true,
      schema_valid: true
    }
  };
}

function buildStanaviDetailInfoNoDataTestPayload_() {
  return {
    schema_version: 'STANAVI_COLLECTION_1.0',
    status: 'SUCCESS',
    job: {
      collection_type: '新規収集',
      target_area: '東京都渋谷区',
      requested_limit: 1,
      collection_date: '2026-07-12',
      job_status: '完了'
    },
    summary: {
      discovered_count: 1,
      returned_count: 1,
      excluded_count: 0,
      existing_match_count: 0,
      duplicate_suspect_count: 0,
      needs_review_count: 1,
      error_count: 0,
      has_more: false,
      continuation_context: []
    },
    studios: [
      {
        candidate_id: 'CAND-COMPREHENSIVE-NO-001',
        temporary_studio_id: null,
        existing_studio_id: null,
        candidate_status: '新規候補',
        target_status: '対象',
        unit_status: '確定',
        subject_match_status: '一致',
        official_site_status: '確認済み',
        area_match_status: '一致',
        duplicate_status: '新規',
        requires_human_review: true,
        basic: {
          studio_name: {
            raw_value: '総合データなしテストスタジオ',
            official_text: '総合データなしテストスタジオ',
            normalized_value: '総合データなしテストスタジオ',
            match_status: '一致',
            source_ids: ['SRC-COMPREHENSIVE-NO-001']
          },
          official_url:
            'https://example.com/comprehensive-no',
          address: {
            raw_value: '東京都渋谷区',
            official_text: '東京都渋谷区',
            normalized_value: '東京都渋谷区',
            match_status: '一致',
            source_ids: ['SRC-COMPREHENSIVE-NO-001']
          },
          prefecture: {
            raw_value: '東京都',
            normalized_value: '東京都',
            master_match_status: '未確認'
          },
          municipality: {
            raw_value: '渋谷区',
            normalized_value: '渋谷区',
            master_match_status: '未確認'
          },
          building_name: '',
          floor: '',
          regular_business_hours: {
            raw_value: '',
            official_text: '',
            normalized_value: '',
            match_status: '未確認',
            source_ids: []
          }
        },
        access: [],
        prices: [],
        measurements: [],
        equipment: [
          {
            equipment_name: 'Wi-Fi',
            value: 'なし',
            normalized_value: 'なし',
            source_ids: ['SRC-COMPREHENSIVE-NO-001']
          },
          {
            equipment_name: '駐車場',
            value: 'なし',
            normalized_value: 'なし',
            parking_capacity: '',
            source_ids: ['SRC-COMPREHENSIVE-NO-001']
          }
        ],
        tag_candidates: [],
        purpose_candidates: [],
        conditions: [],
        notes: [],
        sources: [
          {
            source_id: 'SRC-COMPREHENSIVE-NO-001',
            url:
              'https://example.com/comprehensive-no',
            page_title: '総合データなしテストスタジオ',
            source_type: '公式スタジオページ',
            official_status: '公式',
            target_studio_name:
              '総合データなしテストスタジオ',
            retrieved_date: '2026-07-12',
            confirmation_status: '確認済み',
            note: '総合データなしテスト'
          }
        ],
        conflicts: [],
        review_items: []
      }
    ],
    excluded_candidates: [],
    errors: [],
    quality_check: {
      json_only: true,
      schema_valid: true
    }
  };
}
