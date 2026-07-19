/**
 * ================================================================
 * 130_AI収集保管庫保存.gs
 * スタナビ｜AI収集保管庫保存（料金・計測・設備）
 *
 * 役割：
 * - AI返却JSONの prices を WB_料金へ保存
 * - measurements を WB_基本の計測列へ保存
 * - equipment を WB_基本の設備列へ保存
 * - access は 230_ワークベンチアクセス保存.gs の処理を利用
 *
 * 本番入口：110_AI収集統合保存API.gs
 * 互換入口：importStanaviCollectionJsonWithDetailInfo(jsonText)
 * タグ・利用条件・補足注意は110が保存する。
 * ================================================================
 */

/**
 * 旧呼出名を110の9領域統合保存へ転送する。
 *
 * @param {string} jsonText
 * @return {Object}
 */
function importStanaviCollectionJsonWithDetailInfo(jsonText) {
  return importStanaviCollectionJsonAll(jsonText);
}

/**
 * 料金・計測・設備を保存する。
 */
function saveStanaviDetailInfo_(payload, baseResult) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const priceSheet = ss.getSheetByName('WB_料金');
  const basicSheet = ss.getSheetByName('WB_基本');

  if (!priceSheet) {
    throw new Error('WB_料金シートが見つかりません。');
  }

  if (!basicSheet) {
    throw new Error('WB_基本シートが見つかりません。');
  }

  const studios = Array.isArray(payload.studios)
    ? payload.studios
    : [];
  const savedStudios = Array.isArray(baseResult.studios)
    ? baseResult.studios
    : [];

  if (studios.length !== savedStudios.length) {
    throw new Error(
      '基本保存件数と詳細情報保存対象件数が一致しません。'
    );
  }

  const now = new Date();
  const priceRows = [];
  let measurementCount = 0;
  let equipmentCount = 0;

  studios.forEach(function(studio, studioIndex) {
    const recordId = String(
      savedStudios[studioIndex].recordId || ''
    ).trim();

    if (!recordId) {
      throw new Error(
        'WBレコードIDを取得できません。'
      );
    }

    const prices = Array.isArray(studio.prices)
      ? studio.prices
      : [];

    prices.forEach(function(item) {
      const priceId = createStanaviWbImportId_(
        priceSheet,
        'WB料金ID',
        'WP',
        priceRows.length
      );

      priceRows.push(
        buildStanaviPriceRow_(
          item,
          priceId,
          recordId,
          baseResult.jobId,
          now
        )
      );
    });

    measurementCount += saveStanaviMeasurementsToBasic_(
      basicSheet,
      recordId,
      studio.measurements,
      now
    );

    equipmentCount += saveStanaviEquipmentToBasic_(
      basicSheet,
      recordId,
      studio.equipment,
      now
    );
  });

  appendStanaviWbImportRecords_(
    priceSheet,
    priceRows
  );

  return {
    priceCount: priceRows.length,
    measurementCount: measurementCount,
    equipmentCount: equipmentCount
  };
}

function buildStanaviPriceRow_(
  item,
  priceId,
  recordId,
  jobId,
  now
) {
  const category = getStanaviDetailFirstValue_(
    item,
    [
      'price_type',
      'price_category',
      'category',
      'usage_type'
    ]
  );

  const normalPrice = getStanaviDetailFirstValue_(
    item,
    [
      'normal_price',
      'hourly_price',
      'price',
      'amount'
    ]
  );

  const minimum = getStanaviDetailFirstValue_(
    item,
    [
      'minimum_usage_hours',
      'minimum_hours',
      'minimum_time'
    ]
  );

  return {
    'WB料金ID': priceId,
    'WBレコードID': recordId,
    '入力案件ID': jobId,
    '既存料金ID': valueOrBlankStanaviWbImport_(
      getStanaviDetailFirstValue_(
        item,
        ['existing_price_id', 'price_id']
      )
    ),
    '料金区分取得値': getStanaviDetailText_(
      category,
      'raw_value'
    ),
    '料金区分候補': mapStanaviDetailPriceCategory_(
      getStanaviDetailText_(
        category,
        'normalized_value'
      )
    ),
    '通常料金取得値': stringifyStanaviCellValue_(
      normalPrice
    ),
    '通常料金数値候補': getStanaviDetailNumber_(
      normalPrice
    ),
    '最低利用時間取得値': stringifyStanaviCellValue_(
      minimum
    ),
    '最低利用時間数値候補': getStanaviDetailNumber_(
      minimum
    ),
    '公式料金表記': valueOrBlankStanaviWbImport_(
      getStanaviDetailFirstValue_(
        item,
        [
          'official_text',
          'official_price_text'
        ]
      )
    ),
    '適用条件': valueOrBlankStanaviWbImport_(
      getStanaviDetailFirstValue_(
        item,
        ['condition', 'conditions', 'note']
      )
    ),
    '確認状態': mapStanaviDetailConfirmation_(
      getStanaviDetailFirstValue_(
        item,
        [
          'confirmation_status',
          'match_status',
          'status'
        ]
      )
    ),
    '人間確認要否': getStanaviDetailHumanReview_(
      item
    ),
    '作成日時': now,
    '最終更新日時': now,
    'レコード状態': '有効'
  };
}

/**
 * measurements を WB_基本へ反映する。
 */
function saveStanaviMeasurementsToBasic_(
  sheet,
  recordId,
  measurements,
  now
) {
  const items = Array.isArray(measurements)
    ? measurements
    : [];

  if (!items.length) {
    return 0;
  }

  const updates = {};

  items.forEach(function(item) {
    const type = String(
      getStanaviDetailFirstValue_(
        item,
        [
          'measurement_type',
          'type',
          'field_name',
          'name'
        ]
      ) || ''
    )
      .trim()
      .toLowerCase();

    if (
      type.indexOf('広さ') !== -1 ||
      type.indexOf('面積') !== -1 ||
      type.indexOf('size') !== -1 ||
      type.indexOf('area') !== -1
    ) {
      setStanaviDetailMeasurementUpdate_(
        updates,
        '広さ',
        item
      );
      return;
    }

    if (
      type.indexOf('天井') !== -1 ||
      type.indexOf('ceiling') !== -1
    ) {
      setStanaviDetailMeasurementUpdate_(
        updates,
        '天井高',
        item
      );
      return;
    }

    if (
      type.indexOf('人数') !== -1 ||
      type.indexOf('capacity') !== -1 ||
      type.indexOf('people') !== -1
    ) {
      updates['利用人数取得値'] =
        stringifyStanaviCellValue_(
          getStanaviDetailFirstValue_(
            item,
            [
              'raw_value',
              'value',
              'official_text'
            ]
          )
        );

      updates['利用人数種別候補'] =
        valueOrBlankStanaviWbImport_(
          getStanaviDetailFirstValue_(
            item,
            [
              'capacity_type',
              'people_type'
            ]
          )
        );

      updates['利用人数下限候補'] =
        getStanaviDetailNumber_(
          getStanaviDetailFirstValue_(
            item,
            [
              'minimum_value',
              'min_value',
              'minimum_people'
            ]
          )
        );

      updates['利用人数上限候補'] =
        getStanaviDetailNumber_(
          getStanaviDetailFirstValue_(
            item,
            [
              'maximum_value',
              'max_value',
              'maximum_people',
              'normalized_value'
            ]
          )
        );

      updates['利用人数公式表記'] =
        valueOrBlankStanaviWbImport_(
          getStanaviDetailFirstValue_(
            item,
            [
              'official_text',
              'raw_value'
            ]
          )
        );
    }
  });

  updates['最終更新日時'] = now;
  updates['最終更新主体'] = 'GAS';

  updateStanaviBasicRowFields_(
    sheet,
    recordId,
    updates
  );

  return items.length;
}

function setStanaviDetailMeasurementUpdate_(
  updates,
  label,
  item
) {
  const raw = getStanaviDetailFirstValue_(
    item,
    ['raw_value', 'value']
  );

  const normalized = getStanaviDetailFirstValue_(
    item,
    [
      'numeric_value',
      'normalized_value',
      'value'
    ]
  );

  updates[label + '取得値'] =
    stringifyStanaviCellValue_(raw);

  updates[label + '数値候補'] =
    getStanaviDetailNumber_(normalized);

  updates[label + '公式表記'] =
    valueOrBlankStanaviWbImport_(
      getStanaviDetailFirstValue_(
        item,
        [
          'official_text',
          'raw_value'
        ]
      )
    );
}

/**
 * equipment を WB_基本へ反映する。
 */
function saveStanaviEquipmentToBasic_(
  sheet,
  recordId,
  equipment,
  now
) {
  const items = Array.isArray(equipment)
    ? equipment
    : [];

  const equipmentNames = [
    '自然光', '白ホリ', '遮光', '同録', 'Wi-Fi', 'メイクルーム',
    '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場', 'エレベーター'
  ];
  const updates = {};
  equipmentNames.forEach(function(name) {
    updates[name + '取得値'] = '';
    updates[name + '確定候補'] = '未確認';
  });

  items.forEach(function(item) {
    const equipmentName =
      mapStanaviDetailEquipmentName_(
        getStanaviDetailFirstValue_(
          item,
          [
            'equipment_name',
            'name',
            'field_name',
            'type'
          ]
        )
      );

    if (!equipmentName) {
      return;
    }

    const rawValue = getStanaviDetailFirstValue_(
      item,
      [
        'value',
        'raw_value',
        'availability',
        'status'
      ]
    );

    updates[equipmentName + '取得値'] =
      stringifyStanaviCellValue_(rawValue);

    updates[equipmentName + '確定候補'] =
      mapStanaviDetailEquipmentValue_(
        getStanaviDetailFirstValue_(
          item,
          [
            'normalized_value',
            'raw_value',
            'availability',
            'status',
            'value'
          ]
        )
      );

    if (equipmentName === '駐車場') {
      updates['駐車可能台数候補'] =
        getStanaviDetailNumber_(
          getStanaviDetailFirstValue_(
            item,
            [
              'capacity',
              'parking_capacity',
              'number_of_spaces'
            ]
          )
        );
    }
  });

  updates['最終更新日時'] = now;
  updates['最終更新主体'] = 'GAS';

  updateStanaviBasicRowFields_(
    sheet,
    recordId,
    updates
  );

  return items.length;
}

function updateStanaviBasicRowFields_(
  sheet,
  recordId,
  updates
) {
  const headers = getStanaviWbImportHeaders_(sheet);
  const idColumn = headers.indexOf('WBレコードID') + 1;

  if (!idColumn) {
    throw new Error(
      'WB_基本にWBレコードID列がありません。'
    );
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 4) {
    throw new Error(
      'WB_基本に対象データがありません。'
    );
  }

  const ids = sheet
    .getRange(
      4,
      idColumn,
      lastRow - 3,
      1
    )
    .getDisplayValues();

  let targetRow = 0;

  for (let index = 0; index < ids.length; index++) {
    if (
      String(ids[index][0] || '').trim() ===
      String(recordId || '').trim()
    ) {
      targetRow = index + 4;
      break;
    }
  }

  if (!targetRow) {
    throw new Error(
      'WB_基本の対象レコードがありません: ' +
      recordId
    );
  }

  const rowValues = sheet
    .getRange(
      targetRow,
      1,
      1,
      headers.length
    )
    .getValues()[0];

  Object.keys(updates).forEach(function(header) {
    const columnIndex = headers.indexOf(header);

    if (columnIndex === -1) {
      throw new Error(
        'WB_基本に収集データ保存先の列がありません: ' + header
      );
    }

    rowValues[columnIndex] =
      updates[header] === undefined
        ? ''
        : updates[header];
  });

  sheet
    .getRange(
      targetRow,
      1,
      1,
      headers.length
    )
    .setValues([rowValues]);
}

function getStanaviDetailFirstValue_(object, keys) {
  if (!object || typeof object !== 'object') {
    return '';
  }

  for (let index = 0; index < keys.length; index++) {
    const value = object[keys[index]];

    if (
      value !== undefined &&
      value !== null &&
      value !== ''
    ) {
      return value;
    }
  }

  return '';
}

function getStanaviDetailText_(value, preferredKey) {
  if (
    value &&
    typeof value === 'object' &&
    !Array.isArray(value)
  ) {
    return valueOrBlankStanaviWbImport_(
      value[preferredKey] ||
      value.raw_value ||
      value.normalized_value ||
      value.official_text ||
      value.value
    );
  }

  return valueOrBlankStanaviWbImport_(value);
}

function getStanaviDetailNumber_(value) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  if (
    typeof value === 'number' &&
    Number.isFinite(value)
  ) {
    return value;
  }

  if (
    value &&
    typeof value === 'object' &&
    !Array.isArray(value)
  ) {
    value =
      value.numeric_value ||
      value.normalized_value ||
      value.value ||
      value.raw_value ||
      '';
  }

  const normalized = String(value)
    .replace(/[０-９]/g, function(character) {
      return String.fromCharCode(
        character.charCodeAt(0) - 0xFEE0
      );
    })
    .replace(/,/g, '');

  const match = normalized.match(/-?\d+(?:\.\d+)?/);

  return match ? Number(match[0]) : '';
}

function mapStanaviDetailPriceCategory_(value) {
  const normalized = String(value || '')
    .trim()
    .toLowerCase();

  if (
    normalized.indexOf('スチール') !== -1 ||
    normalized.indexOf('still') !== -1
  ) {
    return 'スチール';
  }

  if (
    normalized.indexOf('ムービー') !== -1 ||
    normalized.indexOf('動画') !== -1 ||
    normalized.indexOf('movie') !== -1 ||
    normalized.indexOf('video') !== -1
  ) {
    return 'ムービー';
  }

  if (
    normalized.indexOf('共通') !== -1 ||
    normalized.indexOf('common') !== -1
  ) {
    return '共通';
  }

  return normalized ? 'その他' : '未確認';
}

function mapStanaviDetailConfirmation_(value) {
  const normalized = String(value || '').trim();

  if (
    normalized === '確認済み' ||
    normalized === '確認済' ||
    normalized === '一致'
  ) {
    return '確認済み';
  }

  if (
    normalized === '要再確認' ||
    normalized === '不一致'
  ) {
    return '要再確認';
  }

  if (normalized === '対象外') {
    return '対象外';
  }

  if (normalized === '確認中') {
    return '確認中';
  }

  return '未確認';
}

function getStanaviDetailHumanReview_(item) {
  if (
    item &&
    item.requires_human_review === false
  ) {
    return '不要';
  }

  const status = mapStanaviDetailConfirmation_(
    getStanaviDetailFirstValue_(
      item,
      [
        'confirmation_status',
        'match_status',
        'status'
      ]
    )
  );

  return status === '確認済み' ? '不要' : '必要';
}

function mapStanaviDetailEquipmentName_(value) {
  const normalized = String(value || '')
    .trim()
    .toLowerCase();

  const mappings = [
    ['エレベーター', ['エレベーター', 'elevator', 'ev']],
    ['白ホリ', ['白ホリ', 'white cyclorama', 'white hori']],
    ['自然光', ['自然光', 'natural light']],
    ['遮光', ['遮光', 'blackout']],
    ['同録', ['同録', 'sound recording']],
    ['Wi-Fi', ['wi-fi', 'wifi', '無線lan']],
    ['メイクルーム', ['メイクルーム', 'makeup room']],
    ['控室', ['控室', 'waiting room', 'green room']],
    ['キッチン', ['キッチン', 'kitchen']],
    ['シャワー', ['シャワー', 'shower']],
    ['バスタブ', ['バスタブ', 'bathtub', 'bath tub']],
    ['駐車場', ['駐車場', 'parking']]
  ];

  for (
    let index = 0;
    index < mappings.length;
    index++
  ) {
    const words = mappings[index][1];

    for (
      let wordIndex = 0;
      wordIndex < words.length;
      wordIndex++
    ) {
      if (
        normalized.indexOf(
          words[wordIndex].toLowerCase()
        ) !== -1
      ) {
        return mappings[index][0];
      }
    }
  }

  return '';
}

function mapStanaviDetailEquipmentValue_(value) {
  if (value === true) {
    return 'あり';
  }

  if (value === false) {
    return 'なし';
  }

  const normalized = String(value || '')
    .trim()
    .toLowerCase();

  if (
    normalized.indexOf('条件') !== -1 ||
    normalized.indexOf('予約') !== -1 ||
    normalized.indexOf('有料') !== -1
  ) {
    return '条件付き';
  }

  if (
    normalized === 'あり' ||
    normalized === '有' ||
    normalized === 'true' ||
    normalized === 'yes' ||
    normalized === 'available'
  ) {
    return 'あり';
  }

  if (
    normalized === 'なし' ||
    normalized === '無' ||
    normalized === 'false' ||
    normalized === 'no' ||
    normalized === 'unavailable'
  ) {
    return 'なし';
  }

  return '未確認';
}

/**
 * 詳細情報保存失敗時に、同じ入力案件IDの追加行を取り消す。
 */
function rollbackStanaviDetailInfoImport_(jobId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    'WB_料金',
    'WB_アクセス',
    'WB_照合',
    'WB_情報根拠',
    'WB_基本',
    'WB_入力案件'
  ];

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      return;
    }

    deleteStanaviDetailRowsByJobId_(
      sheet,
      jobId
    );
  });
}

function deleteStanaviDetailRowsByJobId_(
  sheet,
  jobId
) {
  const headers = getStanaviWbImportHeaders_(sheet);
  const jobColumn = headers.indexOf('入力案件ID') + 1;

  if (!jobColumn) {
    return;
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 4) {
    return;
  }

  const values = sheet
    .getRange(
      4,
      jobColumn,
      lastRow - 3,
      1
    )
    .getDisplayValues();

  for (
    let index = values.length - 1;
    index >= 0;
    index--
  ) {
    if (
      String(values[index][0] || '').trim() ===
      String(jobId || '').trim()
    ) {
      sheet.deleteRow(index + 4);
    }
  }
}
