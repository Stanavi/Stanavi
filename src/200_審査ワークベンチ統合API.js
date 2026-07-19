/**
 * ================================================================
 * 200_審査ワークベンチAPI.gs
 * スタナビ｜審査ワークベンチ画面接続API
 *
 * 今回の範囲：
 * - 実データ読込
 * - 案件一覧
 * - 既存の照合・人間確認情報を画面アラートへ統合
 * - 130 / 150 / 160 / 170 / 260 / 265 保存接続
 * - 全保存領域のSnapshot・rollback
 *
 * 95_PublicWebApp.gsは使用・変更しない。
 * ================================================================
 */

/**
 * 案件一覧取得。
 */
function getStanaviReviewWorkbenchCaseList() {
  const basicRows = filterStanaviWbBasicRecords_(
    readStanaviWbRows_(
      STANAVI_WB_READ_API.SHEETS.BASIC
    )
  );

  const matchRows = readStanaviWbRows_(
    STANAVI_WB_READ_API.SHEETS.MATCH
  );

  const alertCountByRecord = {};

  matchRows.forEach(function(row) {
    if (!isStanaviReviewWorkbenchOpenIssue_(row)) {
      return;
    }

    const recordId = String(
      row[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
    ).trim();

    if (!recordId) {
      return;
    }

    alertCountByRecord[recordId] =
      (alertCountByRecord[recordId] || 0) + 1;
  });

  const records = basicRows.map(function(row, index) {
    const recordId = String(
      row[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
    ).trim();

    return {
      index: index + 1,
      recordId: recordId,
      inputCaseId: String(
        row[STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER] || ''
      ).trim(),
      studioId: String(
        row['既存スタジオID'] || ''
      ).trim(),
      studioName: getFirstStanaviWbValue_(
        row,
        [
          'スタジオ名正規化候補',
          'スタジオ名公式表記',
          'スタジオ名取得値'
        ]
      ),
      status: String(
        row['WB状態'] || '未確認'
      ).trim(),
      unconfirmedCount: Number(
        row['未確認項目数'] || 0
      ),
      alertCount: Number(
        alertCountByRecord[recordId] || 0
      )
    };
  });

  return sanitizeStanaviWbApiValue_({
    ok: true,
    total: records.length,
    records: records,
    message: records.length
      ? ''
      : 'WB_基本に読込可能なデータがありません。'
  });
}

/**
 * 1件読込。
 * 140_統合読込APIの結果へ、旧形式の確認事項もアラートとして追加する。
 */
function getStanaviReviewWorkbenchRecord(indexOrRecordId) {
  const result = getStanaviWorkbenchRepositoryRecord(
    indexOrRecordId
  );

  if (!result || !result.ok) {
    return result;
  }

  const matches = Array.isArray(result.matches)
    ? result.matches
    : [];

  const alerts = matches
    .filter(isStanaviReviewWorkbenchOpenIssue_)
    .map(normalizeStanaviReviewWorkbenchAlert_);

  result.alerts = alerts;
  result.alertSummary = summarizeStanaviReviewWorkbenchAlerts_(
    alerts
  );

  if (!result.counts) {
    result.counts = {};
  }

  result.counts.alerts = alerts.length;

  return sanitizeStanaviWbApiValue_(result);
}

/**
 * アラートコードが未設定の既存テストデータも確認事項として扱う。
 */
function isStanaviReviewWorkbenchOpenIssue_(row) {
  if (String(row['レコード状態'] || '有効').trim() === '無効') {
    return false;
  }

  /*
   * 項目名・問題内容・根拠のすべてがない旧review_itemsは、
   * 審査管理へ出るだけの曖昧なアラートにしない。
   */
  if (!isStanaviReviewWorkbenchMeaningfulIssue_(row)) {
    return false;
  }

  const alertState = String(
    row['アラート状態'] || ''
  ).trim();

  if (
    alertState === '解決済' ||
    alertState === '対象外'
  ) {
    return false;
  }

  /*
   * 明細の人間確認状態とは分離する。
   * 明細を確認済みにしても、アラート状態を明示的に解決済へ
   * 変更するまでは未解決として残す。
   */
  return true;
}

function isStanaviReviewWorkbenchMeaningfulIssue_(row) {
  const keys = [
    'アラートコード',
    'アラート区分',
    '対象項目',
    '問題内容',
    '推奨確認方法',
    '採用候補理由',
    '情報源A_ID',
    '情報源A_値',
    '情報源B_ID',
    '情報源B_値',
    '関連データID',
    '対象明細ID'
  ];

  return keys.some(function(key) {
    return Boolean(String(row[key] || '').trim());
  });
}

/**
 * HTML表示用アラートへ正規化する。
 */
function normalizeStanaviReviewWorkbenchAlert_(row) {
  const normalized = Object.assign({}, row);
  const classification = classifyStanaviReviewWorkbenchAlertV2_(normalized);

  if (!String(normalized['アラート区分'] || '').trim()) {
    normalized['アラート区分'] =
      String(normalized['確認優先度'] || '').trim() === '高'
        ? '確認必須'
        : '確認推奨';
  }

  if (!String(normalized['アラート状態'] || '').trim()) {
    normalized['アラート状態'] = '未対応';
  }

  normalized['対象タブキー'] = classification.tabKey;
  normalized['アラートID'] = String(
    normalized['アラートID'] || normalized['WB照合ID'] || ''
  ).trim();
  normalized['対象タブ名'] = classification.tabName;
  normalized['対象項目キー'] = classification.fieldKey;
  normalized['画面表示項目名'] = classification.displayName;
  normalized['内部対象項目名'] = String(
    normalized['対象項目'] || ''
  ).trim();
  normalized['対象明細ID'] = getStanaviReviewWorkbenchAlertRowId_(normalized);
  normalized['重要度'] = getStanaviReviewWorkbenchAlertSeverity_(normalized);
  normalized['対応状態'] = String(normalized['アラート状態'] || '未対応').trim();
  normalized['問題内容'] = String(
    normalized['問題内容'] || normalized['採用候補理由'] || '内容を確認してください。'
  ).trim();
  normalized['推奨対応'] = String(
    normalized['推奨確認方法'] || normalized['推奨対応'] ||
    (
      classification.fieldKey === 'unclassified'
        ? '内部項目名を確認し、対応する画面項目または分類ルールを設定してください。'
        : '公式情報を確認してください。'
    )
  ).trim();
  normalized['現在登録値'] = String(
    normalized['現在登録値'] || normalized['情報源A_値'] || ''
  ).trim();
  normalized['取得値'] = String(
    normalized['取得値'] || normalized['情報源B_値'] || normalized['AI採用候補'] || ''
  ).trim();
  normalized['根拠情報'] = String(
    normalized['根拠情報'] || normalized['根拠URL'] || normalized['情報源URL'] ||
    normalized['正規化URL'] || normalized['情報源B_ID'] || normalized['情報源A_ID'] || ''
  ).trim();
  normalized['分類状態'] =
    classification.fieldKey === 'unclassified'
      ? '未分類'
      : '分類済み';

  /* 画面・旧処理も同じ分類結果を使えるよう、日本語種別を正規値で返す。 */
  normalized['関連データ種別'] = classification.tabName;

  return normalized;
}

function classifyStanaviReviewWorkbenchAlertV2_(row) {
  const rawField = String(row['対象項目'] || '').trim();
  const rawRelated = String(row['関連データ種別'] || '').trim();
  const aliases = getStanaviReviewWorkbenchAlertAliases_();
  const candidates = getStanaviReviewWorkbenchAlertCandidates_(
    rawField,
    rawRelated
  );

  for (let i = 0; i < candidates.length; i++) {
    const candidate = candidates[i];
    for (let j = 0; j < aliases.length; j++) {
      const definition = aliases[j];
      if (
        definition.aliases.indexOf(candidate.token) !== -1 &&
        (
          !candidate.tabHint ||
          definition.tabKey === candidate.tabHint
        )
      ) {
        return {
          tabKey: definition.tabKey,
          tabName: definition.tabName,
          fieldKey: definition.fieldKey,
          displayName: definition.displayName
        };
      }
    }
  }

  const relatedHint = getStanaviReviewWorkbenchAlertTabHint_(
    rawRelated
  );

  if (relatedHint && !normalizeStanaviReviewWorkbenchAlertToken_(rawField)) {
    return getStanaviReviewWorkbenchAlertTabFallback_(relatedHint);
  }

  return {
    tabKey: 'review',
    tabName: '審査管理',
    fieldKey: 'unclassified',
    displayName: '未分類項目'
  };
}

/**
 * 内部JSONパスと旧形式の関連データ種別から、完全一致用候補を作る。
 * 例：basic.address → { token: address, tabHint: basic }
 * 名前空間が明示されている場合は、別タブの同名項目へ誤分類しない。
 */
function getStanaviReviewWorkbenchAlertCandidates_(
  rawField,
  rawRelated
) {
  const field = normalizeStanaviReviewWorkbenchAlertToken_(rawField);
  const related = normalizeStanaviReviewWorkbenchAlertToken_(rawRelated);
  const relatedHint = getStanaviReviewWorkbenchAlertTabHint_(rawRelated);
  const namespaces = getStanaviReviewWorkbenchAlertNamespaces_();
  const candidates = [];

  namespaces.forEach(function(namespace) {
    namespace.aliases.forEach(function(alias) {
      const prefix = alias + '_';
      if (field.indexOf(prefix) !== 0 || field.length <= prefix.length) {
        return;
      }

      const remainder = field.substring(prefix.length);
      addStanaviReviewWorkbenchAlertCandidate_(
        candidates,
        remainder,
        namespace.tabKey
      );

      const simplified = remainder.replace(
        /_(raw_value|normalized_value|official_text|candidate|value|status)$/,
        ''
      );
      addStanaviReviewWorkbenchAlertCandidate_(
        candidates,
        simplified,
        namespace.tabKey
      );
    });
  });

  addStanaviReviewWorkbenchAlertCandidate_(
    candidates,
    field,
    relatedHint
  );
  addStanaviReviewWorkbenchAlertCandidate_(
    candidates,
    related,
    ''
  );

  return candidates;
}

function addStanaviReviewWorkbenchAlertCandidate_(
  candidates,
  token,
  tabHint
) {
  const normalizedToken = normalizeStanaviReviewWorkbenchAlertToken_(token);
  if (!normalizedToken) return;

  const key = normalizedToken + '|' + String(tabHint || '');
  const exists = candidates.some(function(item) {
    return item.key === key;
  });
  if (exists) return;

  candidates.push({
    key: key,
    token: normalizedToken,
    tabHint: String(tabHint || '')
  });
}

function getStanaviReviewWorkbenchAlertNamespaces_() {
  const definitions = [
    ['basic', ['basic', 'base', 'measurements', 'measurement', '基本', '基本情報', '計測情報']],
    ['equipment', ['equipment', 'equipments', '設備', '設備情報']],
    ['access', ['access', 'accesses', 'アクセス', 'アクセス情報']],
    ['price', ['price', 'prices', 'fee', 'fees', '料金', '料金情報']],
    ['tag', ['tag', 'tags', 'タグ', 'タグ候補']],
    ['condition', ['condition', 'conditions', 'note', 'notes', '利用条件', '補足注意']],
    ['review', ['review', 'match', 'source', 'sources', '審査管理', '照合', '情報根拠']]
  ];

  return definitions.map(function(item) {
    return {
      tabKey: item[0],
      aliases: item[1].map(normalizeStanaviReviewWorkbenchAlertToken_)
    };
  });
}

function getStanaviReviewWorkbenchAlertTabHint_(value) {
  const token = normalizeStanaviReviewWorkbenchAlertToken_(value);
  const namespaces = getStanaviReviewWorkbenchAlertNamespaces_();

  for (let i = 0; i < namespaces.length; i++) {
    if (namespaces[i].aliases.indexOf(token) !== -1) {
      return namespaces[i].tabKey;
    }
  }
  return '';
}

function getStanaviReviewWorkbenchAlertTabFallback_(tabKey) {
  const definitions = {
    basic: ['基本', '基本情報'],
    equipment: ['設備', '設備情報'],
    access: ['アクセス', 'アクセス情報'],
    price: ['料金', '料金情報'],
    tag: ['タグ候補', 'タグ候補'],
    condition: ['利用条件・補足', '利用条件・補足'],
    review: ['審査管理', '審査管理']
  };
  const item = definitions[tabKey] || definitions.review;
  return {
    tabKey: tabKey || 'review',
    tabName: item[0],
    fieldKey: 'general',
    displayName: item[1]
  };
}

function getStanaviReviewWorkbenchAlertAliases_() {
  const definitions = [
    ['basic','基本','studioName','スタジオ名',['studio_name','studioname','スタジオ名']],
    ['basic','基本','officialUrl','公式URL',['official_url','officialurl','公式url','公式サイトurl','公式サイト']],
    ['basic','基本','address','住所',['address','住所','所在地']],
    ['basic','基本','prefecture','都道府県',['prefecture','都道府県']],
    ['basic','基本','municipality','市区町村',['municipality','city','市区町村']],
    ['basic','基本','building','建物名',['building','building_name','建物名']],
    ['basic','基本','floor','階数',['floor','階数','フロア']],
    ['basic','基本','block','棟・区画',['space_name','block','棟区画','棟・区画','区画']],
    ['basic','基本','hours','営業時間',['regular_business_hours','business_hours','hours','営業時間','通常営業時間']],
    ['basic','基本','size','広さ',['size','space','area','広さ','面積']],
    ['basic','基本','ceiling','天井高',['ceiling','ceiling_height','天井高']],
    ['basic','基本','capacity','利用人数',['capacity','people','利用人数','利用人数上限','定員']],
    ['access','アクセス','access','アクセス情報',['access','accesses','アクセス']],
    ['access','アクセス','station','駅',['station','station_name','駅','駅名']],
    ['access','アクセス','route','路線',['route','route_name','路線','路線名']],
    ['access','アクセス','walk','徒歩分数',['walk','walk_minutes','徒歩','徒歩分数']],
    ['price','料金','price','料金情報',['price','prices','fee','fees','料金','料金情報']],
    ['price','料金','regularPrice','通常料金',['normal_price','regular_price','通常料金']],
    ['price','料金','minimumHours','最低利用時間',['minimum_usage_hours','minimum_hours','minimum_time','最低利用時間']],
    ['price','料金','timePrice','時間料金',['time_price','hourly_price','時間料金']],
    ['equipment','設備','equipment','設備情報',['equipment','equipments','設備','設備情報']],
    ['tag','タグ候補','tag','タグ候補',['tag','tags','タグ','タグ候補']],
    ['tag','タグ候補','purpose','利用目的',['purpose','purposes','利用目的']],
    ['tag','タグ候補','taste','テイスト',['taste','tastes','テイスト']],
    ['condition','利用条件・補足','condition','利用条件',['condition','conditions','利用条件','条件','利用条件・補足']],
    ['condition','利用条件・補足','notes','補足・注意',['note','notes','補足','注意','補足注意','補足・注意']],
    ['review','審査管理','match','照合',['match','照合','情報根拠','source','sources']],
    ['review','審査管理','unitStatus','撮影スペース単位',['unit_status','space_unit_status','撮影スペース単位']]
  ];
  const equipment = [
    ['naturalLight','自然光',['natural_light','naturallight','自然光']],
    ['whiteHori','白ホリ',['white_hori','whitehori','白ホリ']],
    ['blackout','遮光',['blackout','遮光']],
    ['soundRecording','同録',['sound_recording','soundrecording','同録']],
    ['wifi','Wi-Fi',['wifi','wi-fi']],
    ['makeupRoom','メイクルーム',['makeup_room','makeuproom','メイクルーム']],
    ['waitingRoom','控室',['waiting_room','waitingroom','控室']],
    ['kitchen','キッチン',['kitchen','キッチン']],
    ['shower','シャワー',['shower','シャワー']],
    ['bathtub','バスタブ',['bathtub','バスタブ']],
    ['parking','駐車場',['parking','駐車場']],
    ['elevator','エレベーター',['elevator','エレベーター']]
  ];
  equipment.forEach(function(item) {
    definitions.push(['equipment','設備',item[0],item[1],item[2]]);
  });
  return definitions.map(function(item) {
    return {
      tabKey: item[0], tabName: item[1], fieldKey: item[2], displayName: item[3],
      aliases: item[4].map(normalizeStanaviReviewWorkbenchAlertToken_)
    };
  });
}

function normalizeStanaviReviewWorkbenchAlertToken_(value) {
  return String(value == null ? '' : value).normalize('NFKC').trim().toLowerCase()
    .replace(/取得値|公式表記|正規化候補|確定候補|数値候補/g,'')
    .replace(/[\s　]/g,'').replace(/[.\[\]（）()／/\\:：・\-]/g,'_')
    .replace(/_+/g,'_').replace(/^_|_$/g,'');
}

function inferStanaviReviewWorkbenchRelatedType_(fieldName) {
  return classifyStanaviReviewWorkbenchAlertV2_({'対象項目': fieldName}).tabName;
}

/**
 * 実行中のアラート分類関数を特定する読み取り専用診断。
 * データ・シートは変更しない。
 */
function diagnoseStanaviReviewWorkbenchAlertClassifier() {
  const helperAvailable =
    typeof getStanaviReviewWorkbenchAlertCandidates_ === 'function';
  const classifierSource = String(
    classifyStanaviReviewWorkbenchAlertV2_
  );
  const candidates = helperAvailable
    ? getStanaviReviewWorkbenchAlertCandidates_(
        'basic.address',
        ''
      )
    : [];
  const result = classifyStanaviReviewWorkbenchAlertV2_({
    '対象項目': 'basic.address'
  });
  const output = {
    ok: true,
    readOnly: true,
    expectedVersion: 'ALERT_PATH_CLASSIFIER_2',
    helperAvailable: helperAvailable,
    classifierUsesPathHelper:
      classifierSource.indexOf(
        'getStanaviReviewWorkbenchAlertCandidates_'
      ) !== -1,
    normalizedToken:
      normalizeStanaviReviewWorkbenchAlertToken_(
        'basic.address'
      ),
    candidates: candidates,
    sampleResult: result
  };
  console.log(JSON.stringify(output, null, 2));
  return output;
}

function getStanaviReviewWorkbenchAlertRowId_(row) {
  const keys = ['対象明細ID','関連レコードID','対象行ID','明細ID','WBアクセスID','WB料金ID'];
  for (let i = 0; i < keys.length; i++) {
    const value = String(row[keys[i]] || '').trim();
    if (value) return value;
  }
  return '';
}

function getStanaviReviewWorkbenchAlertSeverity_(row) {
  const priority = String(row['確認優先度'] || '').trim();
  const type = String(row['アラート区分'] || '').trim();
  const match = String(row['照合状態'] || '').trim();
  return priority === '高' || type === '修正必須' || type === '確認必須' || match === '不一致'
    ? '確認必須'
    : '確認推奨';
}

function summarizeStanaviReviewWorkbenchAlerts_(alerts) {
  const summary = emptyStanaviWbAlertSummary_();
  summary.byTab = {
    basic: 0,
    equipment: 0,
    access: 0,
    price: 0,
    tag: 0,
    condition: 0,
    review: 0
  };

  alerts.forEach(function(alert) {
    const type = String(
      alert['アラート区分'] || '未分類'
    ).trim();

    const state = String(
      alert['アラート状態'] || '未対応'
    ).trim();

    summary.total++;

    if (
      state === '解決済' ||
      state === '対象外'
    ) {
      summary.resolved++;
      return;
    }

    summary.open++;

    const tabKey = String(alert['対象タブキー'] || 'review').trim();
    if (Object.prototype.hasOwnProperty.call(summary.byTab, tabKey)) {
      summary.byTab[tabKey]++;
    } else {
      summary.byTab.review++;
    }

    if (
      Object.prototype.hasOwnProperty.call(
        summary.byType,
        type
      )
    ) {
      summary.byType[type]++;
    } else {
      summary.byType['未分類']++;
    }
  });

  return summary;
}

/**
 * 審査ワークベンチ全領域の保存入口。
 *
 * 300はロック、全体バックアップ、各保存処理の呼出、
 * 失敗時の全体復元、保存後の再読込を管理する。
 *
 * @param {Object} payload
 * @return {Object}
 */
function saveStanaviReviewWorkbenchAll(payload) {
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(30000)) {
    throw new Error(
      '別のワークベンチ処理が実行中です。完了後にもう一度保存してください。'
    );
  }

  try {
    const input = payload || {};
    const recordId = String(
      input.recordId || ''
    ).trim();

    if (!recordId) {
      throw new Error(
        '保存対象のWBレコードIDがありません。'
      );
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(
      STANAVI_WB_READ_API.SHEETS.BASIC
    );

    if (!sheet) {
      throw new Error(
        'WB_基本シートが見つかりません。'
      );
    }

    /*
     * 保存前に現在位置を特定する。
     * 保存後に一覧順が変わらなくても、確実に次レコードを選べる。
     */
    const basicRowsBefore = filterStanaviWbBasicRecords_(
      readStanaviWbRows_(
        STANAVI_WB_READ_API.SHEETS.BASIC
      )
    );

    const currentIndexZeroBased =
      basicRowsBefore.findIndex(function(row) {
        return String(
          row[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
        ).trim() === recordId;
      });

    if (currentIndexZeroBased === -1) {
      throw new Error(
        '保存対象の案件が一覧内にありません: ' +
        recordId
      );
    }

    const inputCaseId = String(
      basicRowsBefore[currentIndexZeroBased][
        STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER
      ] || ''
    ).trim();

    const now = new Date();

    return runStanaviReviewWorkbenchSaveTransaction_(
      ss,
      recordId,
      function() {
        /* 保存責務の正式順序：130 → 150 → 160 → 170 → 260 → 265 */
        saveStanaviReviewWorkbenchBasic_(
          sheet,
          recordId,
          input,
          now
        );

        saveStanaviReviewWorkbenchBasicConfirmations_(
          ss,
          recordId,
          input.confirmations || {},
          now
        );

        /* 初回の通常保存だけを「審査中」へ進め、確定済み工程は戻さない。 */
        const stateBeforeSave = String(
          basicRowsBefore[currentIndexZeroBased]['WB状態'] || ''
        ).trim();
        if (stateBeforeSave === STANAVI_WORKFLOW_STATE.REVIEW_WAIT) {
          updateStanaviReviewBasicFieldsOnly_(
            sheet,
            recordId,
            { 'WB状態': STANAVI_WORKFLOW_STATE.REVIEWING }
          );
        }

        saveStanaviReviewWorkbenchAccess_(
          ss,
          recordId,
          inputCaseId,
          Array.isArray(input.access) ? input.access : [],
          now
        );

        saveStanaviReviewWorkbenchPrices_(
          ss,
          recordId,
          inputCaseId,
          Array.isArray(input.prices) ? input.prices : [],
          now
        );

        saveStanaviReviewWorkbenchCollectionConfirmations_(
          ss,
          recordId,
          {
            access: Array.isArray(input.access) ? input.access : [],
            price: Array.isArray(input.prices) ? input.prices : []
          },
          now
        );

        saveStanaviReviewWorkbenchEquipment_(
          sheet,
          recordId,
          input.equipment || {}
        );

        saveStanaviReviewWorkbenchOther_(
          ss,
          recordId,
          inputCaseId,
          input.other || {},
          now
        );

        /* 265：タグ候補タブで明示的に選択した状態だけを保存する。 */
        saveStanaviReviewWorkbenchTagSelections_(
          ss,
          recordId,
          inputCaseId,
          Array.isArray(input.tagSelections)
            ? input.tagSelections
            : [],
          now
        );

        /* 画面で明示的に確認したアラート結果を最後に反映する。 */
        saveStanaviReviewWorkbenchAlertConfirmations_(
          ss,
          recordId,
          Array.isArray(input.alertConfirmations)
            ? input.alertConfirmations
            : [],
          now
        );

        SpreadsheetApp.flush();

        const moveNext = input.moveNext === true;
        const currentOneBased = currentIndexZeroBased + 1;
        const total = basicRowsBefore.length;
        const hasNext = currentOneBased < total;

        let selectedRecordId = recordId;
        let movedNext = false;

        if (moveNext && hasNext) {
          selectedRecordId = String(
            basicRowsBefore[currentIndexZeroBased + 1][
              STANAVI_WB_READ_API.RECORD_ID_HEADER
            ] || ''
          ).trim();

          movedNext = Boolean(selectedRecordId);
        }

        const record = getStanaviReviewWorkbenchRecord(
          selectedRecordId
        );

        return {
          ok: true,
          recordId: selectedRecordId,
          record: record,
          movedNext: movedNext,
          isLastRecord: moveNext && !hasNext,
          message: movedNext
            ? '保存し、次の案件へ移動しました。'
            : '基本・設備・アクセス・料金・その他情報を保存しました。'
        };
      }
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * 保存入口が保護する領域の定義。
 *
 * basic snapshotには、WB_基本行全体と設備確定候補列を含む。
 * タグ・条件・補足は独立シートのため個別に保護する。
 */
function getStanaviReviewWorkbenchSaveAreaDefinitions_() {
  return [
    {
      key: 'basic',
      sheetName: STANAVI_WB_READ_API.SHEETS.BASIC,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'match',
      sheetName: STANAVI_WB_READ_API.SHEETS.MATCH,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'access',
      sheetName: STANAVI_WB_READ_API.SHEETS.ACCESS,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'price',
      sheetName: STANAVI_WB_READ_API.SHEETS.PRICE,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'tag',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.TAG,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'condition',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.CONDITION,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    },
    {
      key: 'note',
      sheetName: STANAVI_WB_EXPANSION.SHEETS.NOTE,
      recordIdHeader: STANAVI_WB_READ_API.RECORD_ID_HEADER
    }
  ];
}

/** 基本タブ5項目の確認状態を、アラート・照合とは独立して WB_基本へ保存する。 */
function saveStanaviReviewWorkbenchBasicConfirmations_(ss,recordId,confirmations,now) {
  const input = confirmations || {};
  if (!Object.keys(input).length) return;

  const sheet = ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.BASIC);
  if (!sheet) throw new Error('WB_基本シートが見つかりません。');

  const headers = getStanaviWbImportHeaders_(sheet);
  const recordIdColumn = headers.indexOf(STANAVI_WB_READ_API.RECORD_ID_HEADER);
  const definitions = {
    studioName: 'スタジオ名確認状態',
    officialUrl: '公式サイト確認状態',
    size: '広さ確認状態',
    ceiling: '天井高確認状態',
    capacity: '利用人数確認状態'
  };
  if (recordIdColumn === -1) {
    throw new Error('WB_基本にWBレコードID列がありません。');
  }
  Object.keys(definitions).forEach(function(key) {
    if (headers.indexOf(definitions[key]) === -1) {
      throw new Error('WB_基本に確認状態列がありません: ' + definitions[key]);
    }
  });

  const count = Math.max(sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1, 0);
  if (!count) throw new Error('WB_基本に保存対象行がありません。');
  const values = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW,1,count,headers.length).getValues();
  const index = values.findIndex(function(row) {
    return String(row[recordIdColumn] || '').trim() === recordId;
  });
  if (index === -1) throw new Error('WB_基本の保存対象行が見つかりません: ' + recordId);

  const rowNumber = STANAVI_WB_READ_API.DATA_START_ROW + index;
  Object.keys(definitions).forEach(function(key) {
    if (!Object.prototype.hasOwnProperty.call(input,key)) return;
    const column = headers.indexOf(definitions[key]);
    const state = isStanaviReviewWorkbenchConfirmedValue_(input[key])
      ? '確認済み'
      : '未確認';
    sheet.getRange(rowNumber,column + 1).setValue(state);
  });
}

function isStanaviReviewWorkbenchConfirmedValue_(value) {
  const normalized = String(value || '').trim();
  return normalized === '確認済み' || normalized === '確認済';
}

function getStanaviReviewWorkbenchBasicFieldKey_(value) {
  const field = String(value || '').trim().toLowerCase().replace(/\s+/g,'')
    .replace(/取得値|公式表記|正規化候補|確定値|数値候補/g,'');
  if (field.indexOf('studio_name') !== -1 || field.indexOf('スタジオ名') !== -1) return 'studioName';
  if (field.indexOf('official_url') !== -1 || field.indexOf('公式url') !== -1 || field.indexOf('公式サイト') !== -1) return 'officialUrl';
  if (field.indexOf('size') !== -1 || field.indexOf('space') !== -1 || field.indexOf('広さ') !== -1 || field.indexOf('面積') !== -1) return 'size';
  if (field.indexOf('ceiling') !== -1 || field.indexOf('天井高') !== -1) return 'ceiling';
  if (field.indexOf('capacity') !== -1 || field.indexOf('利用人数') !== -1 || field.indexOf('定員') !== -1) return 'capacity';
  return '';
}

/** アクセス・料金の確認状態を対応する既存照合行へ反映する。 */
function saveStanaviReviewWorkbenchCollectionConfirmations_(ss,recordId,collections,now) {
  const states = {};
  ['access','price'].forEach(function(key) {
    const activeRows = (collections[key] || []).filter(function(row) {
      return String(row.recordState || '有効').trim() !== '無効';
    });
    const idKey = key === 'access' ? 'accessId' : 'priceId';
    states[key] = {};
    activeRows.forEach(function(row) {
      const detailId = String(row[idKey] || '').trim();
      if (!detailId) return;
      const value = String(row.confirmationState || '').trim();
      states[key][detailId] = isStanaviReviewWorkbenchConfirmedValue_(value) || value === '対象外';
    });
    if (!Object.keys(states[key]).length) delete states[key];
  });
  if (!Object.keys(states).length) return;

  const sheet = ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.MATCH);
  if (!sheet) throw new Error('WB_照合シートが見つかりません。');
  const headers = getStanaviWbImportHeaders_(sheet);
  const recordIdColumn = headers.indexOf(STANAVI_WB_READ_API.RECORD_ID_HEADER);
  const fieldColumn = headers.indexOf('対象項目');
  const relatedColumn = headers.indexOf('関連データ種別');
  const recordStateColumn = headers.indexOf('レコード状態');
  if (recordIdColumn === -1 || fieldColumn === -1) return;

  const count = Math.max(sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1,0);
  if (!count) return;
  const values = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW,1,count,headers.length).getValues();

  values.forEach(function(row,index) {
    if (String(row[recordIdColumn] || '').trim() !== recordId) return;
    if (recordStateColumn !== -1 && String(row[recordStateColumn] || '有効').trim() === '無効') return;
    const key = getStanaviReviewWorkbenchCollectionKey_(
      relatedColumn === -1 ? '' : row[relatedColumn],row[fieldColumn]);
    if (!Object.prototype.hasOwnProperty.call(states,key)) return;
    const rowObject = {};
    headers.forEach(function(header,column) { rowObject[header] = row[column]; });
    const detailId = getStanaviReviewWorkbenchAlertRowId_(rowObject);
    /* 明細IDがない旧アラートをタブ単位で一括解決しない。カードで個別確認する。 */
    if (!detailId || !Object.prototype.hasOwnProperty.call(states[key],detailId)) return;
    updateStanaviReviewWorkbenchMatchConfirmationRow_(sheet,headers,
      STANAVI_WB_READ_API.DATA_START_ROW + index,states[key][detailId],now);
  });
}

function updateStanaviReviewWorkbenchMatchConfirmationRow_(sheet,headers,rowNumber,confirmed,now) {
  const updates = confirmed ? {
    '人間確定結果':'確認済み','人間確認要否':'不要','照合状態':'一致',
    '確認日時':now,'最終更新日時':now
  } : {
    '人間確定結果':'','人間確認要否':'必要','照合状態':'要再確認',
    '最終更新日時':now
  };
  Object.keys(updates).forEach(function(header) {
    const column = headers.indexOf(header);
    if (column !== -1) sheet.getRange(rowNumber,column + 1).setValue(updates[header]);
  });
}

/** 第一次確認を止める理由を、明細・アラート別に返す。 */
function getStanaviReviewWorkbenchFirstCheckBlocks_(record) {
  const result = { alerts: 0, basic: 0, access: 0, prices: 0, conditions: 0, notes: 0, reviewer: 0 };
  const incomplete = function(value) {
    return ['未確認','確認中','要再確認','取得失敗'].indexOf(String(value || '').trim()) !== -1;
  };
  result.alerts = Number(((record.alertSummary || {}).open) || 0);
  const basic = record.basic || {};
  [
    'スタジオ名確認状態',
    '公式サイト確認状態',
    '広さ確認状態',
    '天井高確認状態',
    '利用人数確認状態'
  ].forEach(function(header) {
    const state = String(basic[header] || '').trim();
    if (state !== '確認済み' && state !== '確認済' && state !== '対象外') {
      result.basic += 1;
    }
  });
  (record.access || []).forEach(function(row) { if (String(row['レコード状態'] || '有効').trim() !== '無効' && incomplete(row['確認状態'])) result.access += 1; });
  (record.prices || []).forEach(function(row) { if (String(row['レコード状態'] || '有効').trim() !== '無効' && incomplete(row['確認状態'])) result.prices += 1; });
  (record.conditions || []).forEach(function(row) { if (String(row['レコード状態'] || '有効').trim() !== '無効' && incomplete(row['確認状態'])) result.conditions += 1; });
  (record.notes || []).forEach(function(row) { if (String(row['レコード状態'] || '有効').trim() !== '無効' && incomplete(row['確認状態'])) result.notes += 1; });
  return result;
}

function assertStanaviReviewWorkbenchFirstCheckReady_(record,reviewer) {
  const blocks = getStanaviReviewWorkbenchFirstCheckBlocks_(record);
  blocks.reviewer = String(reviewer || '').trim() ? 0 : 1;
  const messages = [];
  if (blocks.alerts) messages.push('未解決アラート ' + blocks.alerts + '件');
  if (blocks.basic) messages.push('基本必須項目の未確認 ' + blocks.basic + '件');
  if (blocks.access) messages.push('アクセスの未確認・要再確認 ' + blocks.access + '件');
  if (blocks.prices) messages.push('料金の未確認・要再確認 ' + blocks.prices + '件');
  if (blocks.conditions) messages.push('利用条件の未確認・要再確認 ' + blocks.conditions + '件');
  if (blocks.notes) messages.push('補足注意の未確認・要再確認 ' + blocks.notes + '件');
  if (blocks.reviewer) messages.push('確認者未入力');
  if (messages.length) throw new Error('第一次確認できません：' + messages.join('、'));
}

function getStanaviReviewWorkbenchCollectionKey_(relatedType,fieldName) {
  const classification = classifyStanaviReviewWorkbenchAlertV2_({
    '関連データ種別': relatedType,
    '対象項目': fieldName
  });
  return classification.tabKey === 'access' || classification.tabKey === 'price'
    ? classification.tabKey
    : '';
}

/**
 * アラートカードで選択した確認結果を WB照合ID 単位で保存する。
 * 対象項目名の表記ゆれに依存しない。
 */
function saveStanaviReviewWorkbenchAlertConfirmations_(ss,recordId,rows,now) {
  if (!rows.length) return;

  const requested = {};
  rows.forEach(function(row) {
    const matchId = String(row.matchId || '').trim();
    if (matchId) requested[matchId] = row.confirmationState;
  });
  if (!Object.keys(requested).length) return;

  const sheet = ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.MATCH);
  if (!sheet) throw new Error('WB_照合シートが見つかりません。');
  const headers = getStanaviWbImportHeaders_(sheet);
  const matchIdColumn = headers.indexOf('WB照合ID');
  const recordIdColumn = headers.indexOf(STANAVI_WB_READ_API.RECORD_ID_HEADER);
  const recordStateColumn = headers.indexOf('レコード状態');
  if (matchIdColumn === -1 || recordIdColumn === -1) {
    throw new Error('WB_照合に WB照合ID または WBレコードID 列がありません。');
  }

  const count = Math.max(sheet.getLastRow() - STANAVI_WB_READ_API.DATA_START_ROW + 1,0);
  if (!count) return;
  const values = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW,1,count,headers.length).getValues();
  values.forEach(function(row,index) {
    if (String(row[recordIdColumn] || '').trim() !== recordId) return;
    if (recordStateColumn !== -1 && String(row[recordStateColumn] || '有効').trim() === '無効') return;
    const matchId = String(row[matchIdColumn] || '').trim();
    if (!Object.prototype.hasOwnProperty.call(requested,matchId)) return;
    updateStanaviReviewWorkbenchAlertStateRow_(
      sheet, headers, STANAVI_WB_READ_API.DATA_START_ROW + index,
      requested[matchId], now
    );
  });
}

function updateStanaviReviewWorkbenchAlertStateRow_(sheet,headers,rowNumber,state,now) {
  const normalized = String(state || '').trim();
  const resolved = normalized === '解決済' || normalized === '解決済み' ||
    normalized === '確認済み' || normalized === '確認済';
  const excluded = normalized === '対象外';
  const alertState = excluded ? '対象外' : resolved ? '解決済' : '未対応';
  const updates = {
    'アラート状態': alertState,
    '解決方法': resolved || excluded ? '人間確認' : '',
    '解決日時': resolved || excluded ? now : '',
    '最終更新日時': now
  };
  Object.keys(updates).forEach(function(header) {
    const column = headers.indexOf(header);
    if (column !== -1) sheet.getRange(rowNumber,column + 1).setValue(updates[header]);
  });
}

/**
 * 保存前バックアップ、処理実行、失敗時全領域復元を一括管理する。
 */
function runStanaviReviewWorkbenchSaveTransaction_(
  ss,
  recordId,
  saveCallback
) {
  const definitions =
    getStanaviReviewWorkbenchSaveAreaDefinitions_();
  const snapshot = captureStanaviReviewWorkbenchSaveSnapshot_(
    ss,
    recordId,
    definitions
  );

  try {
    const result = saveCallback();
    SpreadsheetApp.flush();
    return result;
  } catch (saveError) {
    try {
      restoreStanaviReviewWorkbenchSaveSnapshot_(
        ss,
        recordId,
        definitions,
        snapshot
      );
      SpreadsheetApp.flush();
    } catch (restoreError) {
      throw new Error(
        '保存に失敗し、開始前状態への全体復元にも失敗しました。' +
        ' 保存原因: ' + saveError.message +
        ' / 復元原因: ' + restoreError.message
      );
    }

    throw new Error(
      '保存に失敗したため、全領域を開始前状態へ復元しました。原因: ' +
      saveError.message
    );
  }
}

function captureStanaviReviewWorkbenchSaveSnapshot_(
  ss,
  recordId,
  definitions
) {
  return definitions.map(function(definition) {
    const sheet = ss.getSheetByName(definition.sheetName);
    if (!sheet) {
      throw new Error(
        '保存対象シートが見つかりません: ' +
        definition.sheetName
      );
    }

    const headers = getStanaviWbImportHeaders_(sheet);
    const idColumn = headers.indexOf(
      definition.recordIdHeader
    ) + 1;

    if (!idColumn) {
      throw new Error(
        definition.sheetName + ' に「' +
        definition.recordIdHeader + '」列がありません。'
      );
    }

    const lastRow = sheet.getLastRow();
    const width = headers.length;
    const rows = [];

    if (lastRow >= STANAVI_WB_READ_API.DATA_START_ROW) {
      const count =
        lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1;
      const ids = sheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        idColumn,
        count,
        1
      ).getDisplayValues();

      ids.forEach(function(value, index) {
        if (String(value[0] || '').trim() !== recordId) {
          return;
        }

        const rowNumber =
          STANAVI_WB_READ_API.DATA_START_ROW + index;
        const range = sheet.getRange(
          rowNumber,
          1,
          1,
          width
        );

        rows.push({
          rowNumber: rowNumber,
          values: range.getValues()[0],
          formulas: range.getFormulas()[0]
        });
      });
    }

    return {
      key: definition.key,
      sheetName: definition.sheetName,
      recordIdHeader: definition.recordIdHeader,
      headers: headers,
      rows: rows
    };
  });
}

function restoreStanaviReviewWorkbenchSaveSnapshot_(
  ss,
  recordId,
  definitions,
  snapshot
) {
  const snapshotByKey = {};
  snapshot.forEach(function(area) {
    snapshotByKey[area.key] = area;
  });

  definitions.slice().reverse().forEach(function(definition) {
    const area = snapshotByKey[definition.key];
    if (!area) {
      throw new Error(
        '復元用バックアップがありません: ' + definition.key
      );
    }

    const sheet = ss.getSheetByName(definition.sheetName);
    const headers = getStanaviWbImportHeaders_(sheet);
    const idColumn = headers.indexOf(
      definition.recordIdHeader
    ) + 1;
    const lastRow = sheet.getLastRow();

    if (lastRow >= STANAVI_WB_READ_API.DATA_START_ROW) {
      const count =
        lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1;
      const ids = sheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        idColumn,
        count,
        1
      ).getDisplayValues();

      ids.forEach(function(value, index) {
        if (String(value[0] || '').trim() === recordId) {
          sheet.getRange(
            STANAVI_WB_READ_API.DATA_START_ROW + index,
            1,
            1,
            headers.length
          ).clearContent();
        }
      });
    }

    area.rows.forEach(function(row) {
      restoreStanaviReviewWorkbenchSnapshotRow_(
        sheet,
        row.rowNumber,
        row.values,
        row.formulas
      );
    });
  });
}

function restoreStanaviReviewWorkbenchSnapshotRow_(
  sheet,
  rowNumber,
  values,
  formulas
) {
  values.forEach(function(value, index) {
    const cell = sheet.getRange(rowNumber, index + 1);
    const formula = formulas[index];
    if (formula) {
      cell.setFormula(formula);
    } else {
      cell.setValue(value);
    }
  });
}

/**
 * 工程操作を1単位で実行する。
 * WB状態・確認者等、公開DB_Bへの追加、処理ログの追加のいずれかで失敗した場合は、
 * この工程で変更した内容だけを復元する。
 */
function runStanaviReviewWorkflowAction_(recordId, action) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('別のワークベンチ処理が実行中です。');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const basicSheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = getStanaviHeaderMap_(basicSheet);
  const idColumn = headers['WBレコードID'];
  let snapshot = null;
  try {
    if (!idColumn) throw new Error('WB_基本にWBレコードID列がありません。');
    const lastRow = basicSheet.getLastRow();
    const ids = basicSheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW, idColumn, Math.max(0, lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1), 1).getDisplayValues();
    const index = ids.findIndex(function(row) { return String(row[0] || '').trim() === String(recordId || '').trim(); });
    if (index < 0) throw new Error('WB_基本に対象レコードがありません。');
    const rowNumber = STANAVI_WB_READ_API.DATA_START_ROW + index;
    snapshot = {
      basicSheet: basicSheet,
      basicRow: rowNumber,
      basicValues: basicSheet.getRange(rowNumber, 1, 1, basicSheet.getLastColumn()).getValues()[0],
      basicFormulas: basicSheet.getRange(rowNumber, 1, 1, basicSheet.getLastColumn()).getFormulas()[0],
      bSheet: ss.getSheetByName(STANAVI_DB.SHEETS.PUBLIC_B),
      bLastRow: ss.getSheetByName(STANAVI_DB.SHEETS.PUBLIC_B).getLastRow(),
      bValues: ss.getSheetByName(STANAVI_DB.SHEETS.PUBLIC_B).getDataRange().getValues(),
      bFormulas: ss.getSheetByName(STANAVI_DB.SHEETS.PUBLIC_B).getDataRange().getFormulas(),
      logSheet: ss.getSheetByName(STANAVI_DB.SHEETS.PROCESS_LOG),
      logLastRow: ss.getSheetByName(STANAVI_DB.SHEETS.PROCESS_LOG).getLastRow()
    };
    return action();
  } catch (error) {
    if (snapshot) {
      try {
        restoreStanaviReviewWorkbenchSnapshotRow_(snapshot.basicSheet, snapshot.basicRow, snapshot.basicValues, snapshot.basicFormulas);
        rollbackStanaviWorkflowAppendedRows_(snapshot.bSheet, snapshot.bLastRow);
        snapshot.bSheet.getRange(1, 1, snapshot.bValues.length, snapshot.bValues[0].length).setValues(snapshot.bValues);
        snapshot.bFormulas.forEach(function(row, rowIndex) { row.forEach(function(formula, columnIndex) { if (formula) snapshot.bSheet.getRange(rowIndex + 1, columnIndex + 1).setFormula(formula); }); });
        rollbackStanaviWorkflowAppendedRows_(snapshot.logSheet, snapshot.logLastRow);
        SpreadsheetApp.flush();
      } catch (rollbackError) {
        throw new Error('工程処理に失敗し、復元も完了できませんでした。元の原因: ' + error.message + ' / 復元エラー: ' + rollbackError.message);
      }
    }
    throw new Error('工程処理は完了していません。変更内容を復元しました。原因: ' + error.message);
  } finally { lock.releaseLock(); }
}

function rollbackStanaviWorkflowAppendedRows_(sheet, originalLastRow) {
  if (!sheet) return;
  const currentLastRow = sheet.getLastRow();
  if (currentLastRow > originalLastRow) sheet.deleteRows(originalLastRow + 1, currentLastRow - originalLastRow);
}

function markStanaviReviewWorkbenchResearch(payload) {
  const input = payload || {}; const recordId = String(input.recordId || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  const reason = String(input.reason || '').trim();
  if (!reason) throw new Error('要再調査理由を入力してください。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    return moveStanaviWorkflowToResearch_(recordId, input.reviewer, reason, input.memo);
  });
}

function completeStanaviReviewWorkbenchFirstCheck(payload) {
  const input = payload || {}; const recordId = String(input.recordId || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    const record = getStanaviReviewWorkbenchRecord(recordId);
    if (String((record.basic || {})['対象判定'] || '').trim() !== '対象') throw new Error('対象判定が「対象」の案件だけを第一次確認完了にできます。');
    assertStanaviWorkflowAlertsResolved_(record);
    assertStanaviReviewWorkbenchFirstCheckReady_(record, input.reviewer);
    return completeStanaviWorkflowFirstCheck_(recordId, input.reviewer, input.memo);
  });
}

/** 旧試験で一次確まで進んだレコードを、新しい自動二次確認へ追いつかせる互換API。 */
function completeStanaviReviewWorkbenchInternalSecondCheck(payload) {
  const input = payload || {}; const recordId = String(input.recordId || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    const record = getStanaviReviewWorkbenchRecord(recordId);
    if (String((record.basic || {})['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.FIRST) {
      throw new Error('一次確の案件だけを内部二次確認できます。');
    }
    assertStanaviWorkflowAlertsResolved_(record);
    return completeStanaviWorkflowInternalSecondCheck_(recordId);
  });
}

function sendStanaviReviewWorkbenchToBCandidate(payload) {
  const input = payload || {}; const recordId = String(input.recordId || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    const record = getStanaviReviewWorkbenchRecord(recordId);
    if (String((record.basic || {})['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.SECOND) throw new Error('二次確の案件だけを公開候補へ送付できます。');
    assertStanaviWorkflowAlertsResolved_(record);
    return sendStanaviWorkflowToPublicB_(recordId, input.reviewer);
  });
}

/**
 * 公開候補（公開DB_B）からWB保管庫へ安全に差し戻すAPI。
 * 差戻し先は審査中。公開DB_Bの行は削除せず、公開状態も審査中へ戻す。
 * 公開DB_Aは一切変更しない。
 */
function returnStanaviReviewWorkbenchFromBCandidate(payload) {
  const input = payload || {};
  const recordId = String(input.recordId || '').trim();
  const reason = String(input.reason || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  if (!reason) throw new Error('公開候補を保管庫へ戻す理由を入力してください。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    return returnStanaviWorkflowFromPublicB_(recordId, input.reviewer, reason, input.memo);
  });
}

function excludeStanaviReviewWorkbenchRecord(payload) {
  const input = payload || {}; const recordId = String(input.recordId || '').trim(); const reason = String(input.reason || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  if (!reason) throw new Error('対象外とする理由を入力してください。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    return excludeStanaviWorkflowRecord_(recordId, input.reviewer, reason, input.memo, input.pin);
  });
}

/** 一次確が途中成功したレコードを、編集内容を残したまま安全に審査中へ戻す。 */
function restoreStanaviReviewWorkbenchFirstCheck(payload) {
  const input = payload || {};
  const recordId = String(input.recordId || '').trim();
  const reason = String(input.reason || '').trim();
  if (!recordId) throw new Error('対象WBレコードIDがありません。');
  if (!reason) throw new Error('復帰理由を入力してください。');
  return runStanaviReviewWorkflowAction_(recordId, function() {
    const record = getStanaviWorkflowRecord_(recordId);
    if (String((record.basic || {})['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.FIRST) throw new Error('一次確の案件だけを審査中へ戻せます。');
    return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.REVIEWING, assertStanaviWorkflowActor_(input.reviewer), '第一次確認の復帰｜' + reason, {
      '第一次確認者': '', '第一次確認日時': '', '人間確認メモ': String(input.memo || '').trim(), '要再調査理由': ''
    });
  });
}

/**
 * 今回の実機復帰専用。対象名が1件だけ一致する場合に限り、審査中へ戻す。
 * 公開候補・公開DB_Aには一切書き込まない。
 */
function restorePlayStudioSatsueiSpaceFirstCheck() {
  const reviewer = 'T. Sato';
  const reason = '第一次確認処理でエラーが返った後に工程状態だけが一次確となったため、安全確認のため審査中へ復帰。';
  const candidates = (getStanaviReviewWorkbenchCaseList().records || []).filter(function(item) {
    return String(item.studioName || '').trim() === 'PLAY STUDIO 撮影スペース';
  });
  if (candidates.length !== 1) throw new Error('PLAY STUDIO 撮影スペースの対象を1件に特定できませんでした。復帰は実行していません。');
  const result = restoreStanaviReviewWorkbenchFirstCheck({
    recordId: candidates[0].recordId,
    reviewer: reviewer,
    reason: reason,
    memo: '一次確認処理の途中失敗を確認したため、公開候補送付前に審査中へ復帰。'
  });
  return result;
}
