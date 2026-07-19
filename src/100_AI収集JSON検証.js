/**
 * 100_AI収集JSON検証.gs
 * スタナビ｜AI返却JSON解析・検証
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * 110_AI収集統合保存API.gsの保存前検証として使用します。
 */

/**
 * 保存せずに検証だけ行う。
 * HTMLの「検証」ボタンから利用する。
 *
 * @param {string} jsonText
 * @return {Object}
 */
function validateStanaviCollectionJson(jsonText) {
  try {
    const payload = parseStanaviCollectionJson_(jsonText);
    const result = validateStanaviCollectionPayload_(payload);

    return {
      ok: result.ok,
      saveAllowed: result.ok && Array.isArray(payload.studios) && payload.studios.length > 0,
      errors: result.errors,
      warnings: result.warnings,
      summary: buildStanaviImportPreview_(payload)
    };
  } catch (error) {
    return {
      ok: false,
      saveAllowed: false,
      errors: [error.message],
      warnings: [],
      summary: null
    };
  }
}

function parseStanaviCollectionJson_(jsonText) {
  if (typeof jsonText !== 'string' || !jsonText.trim()) {
    throw new Error('JSONが入力されていません。');
  }

  const cleaned = jsonText
    .trim()
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/, '');

  try {
    const payload = JSON.parse(cleaned);
    normalizeStanaviCollectionUrls_(payload);
    return payload;
  } catch (error) {
    throw new Error('JSON形式が正しくありません: ' + error.message);
  }
}

/**
 * AIがURLをMarkdownリンクへ変換した場合も、保存前に通常URLへ戻す。
 * 新規収集・既存案件更新の両方で同じ入口を通す。
 */
function normalizeStanaviCollectionUrls_(payload) {
  if (!payload || !Array.isArray(payload.studios)) return payload;
  payload.studios.forEach(function(studio) {
    if (!studio || typeof studio !== 'object') return;
    if (studio.basic && typeof studio.basic === 'object') {
      studio.basic.official_url = sanitizeStanaviCollectionUrl_(studio.basic.official_url);
    }
    (Array.isArray(studio.sources) ? studio.sources : []).forEach(function(source) {
      if (source && typeof source === 'object') {
        source.url = sanitizeStanaviCollectionUrl_(source.url);
      }
    });
  });
  return payload;
}

function sanitizeStanaviCollectionUrl_(value) {
  let url = String(value == null ? '' : value).trim();
  if (!url) return '';

  const markdown = url.match(/^\s*\[[^\]]*\]\(\s*(https?:\/\/[^)\s]+)\s*\)\s*$/i);
  if (markdown) url = markdown[1];
  const angle = url.match(/^<\s*(https?:\/\/[^>\s]+)\s*>$/i);
  if (angle) url = angle[1];
  if (!/^https?:\/\//i.test(url)) return url;

  url = url.replace(/#.*$/, '');
  const parts = url.match(/^(https?):\/\/([^\/?#]+)([^?#]*)(?:\?([^#]*))?$/i);
  if (!parts) return url;

  const protocol = parts[1].toLowerCase();
  let host = parts[2].toLowerCase().replace(/^www\./, '');
  host = host.replace(/:80$/, '').replace(/:443$/, '');
  let path = parts[3] || '';
  if (path === '/') path = '';
  else path = path.replace(/\/+$/, '');

  const trackingKeys = {
    gclid: true, dclid: true, fbclid: true, msclkid: true,
    mc_cid: true, mc_eid: true, ref: true, referrer: true
  };
  const query = String(parts[4] || '').split('&').filter(function(pair) {
    if (!pair) return false;
    const key = String(pair.split('=')[0] || '').toLowerCase();
    return key.indexOf('utm_') !== 0 && !trackingKeys[key];
  }).join('&');

  return protocol + '://' + host + path + (query ? '?' + query : '');
}

function validateStanaviCollectionPayload_(payload) {
  const errors = [];
  const warnings = [];

  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
    errors.push('最上位データがJSONオブジェクトではありません。');
    return { ok: false, errors: errors, warnings: warnings };
  }

  if (payload.schema_version !== STANAVI_WB_IMPORT.SCHEMA_VERSION) {
    errors.push(
      'schema_version は「' +
      STANAVI_WB_IMPORT.SCHEMA_VERSION +
      '」である必要があります。'
    );
  }

  if (['SUCCESS', 'PARTIAL'].indexOf(payload.status) === -1) {
    errors.push('status は SUCCESS または PARTIAL である必要があります。');
  }

  if (!payload.job || typeof payload.job !== 'object') {
    errors.push('job がありません。');
  } else {
    if (!normalizeStanaviWbImportValue_(payload.job.target_area)) {
      errors.push('job.target_area がありません。');
    }
  }

  if (!Array.isArray(payload.studios)) {
    errors.push('studios が配列ではありません。');
  } else if (payload.studios.length === 0) {
    warnings.push('studios が0件です。');
  }

  const candidateIds = {};
  const returnedStudios = Array.isArray(payload.studios) ? payload.studios : [];

  returnedStudios.forEach(function(studio, index) {
    const position = index + 1;

    if (!studio || typeof studio !== 'object') {
      errors.push('studios[' + position + '] がオブジェクトではありません。');
      return;
    }

    const candidateId = normalizeStanaviWbImportValue_(studio.candidate_id);

    if (candidateId) {
      if (candidateIds[candidateId]) {
        errors.push('candidate_id が重複しています: ' + candidateId);
      }
      candidateIds[candidateId] = true;
    }

    const studioName = getStanaviNestedValue_(
      studio,
      ['basic', 'studio_name', 'raw_value']
    );
    const officialUrl = getStanaviNestedValue_(
      studio,
      ['basic', 'official_url']
    );
    const address = getStanaviNestedValue_(
      studio,
      ['basic', 'address', 'raw_value']
    );

    if (!normalizeStanaviWbImportValue_(studioName) &&
        !normalizeStanaviWbImportValue_(officialUrl) &&
        !normalizeStanaviWbImportValue_(address)) {
      errors.push(
        'studios[' +
        position +
        '] はスタジオを識別できる情報がありません。'
      );
    }

    if (studio.sources !== undefined && !Array.isArray(studio.sources)) {
      errors.push('studios[' + position + '].sources が配列ではありません。');
    }

    if (studio.conflicts !== undefined && !Array.isArray(studio.conflicts)) {
      errors.push('studios[' + position + '].conflicts が配列ではありません。');
    }

    if (studio.review_items !== undefined &&
        !Array.isArray(studio.review_items)) {
      errors.push(
        'studios[' + position + '].review_items が配列ではありません。'
      );
    }

    [
      'sources',
      'access',
      'prices',
      'measurements',
      'equipment',
      'tag_candidates',
      'purpose_candidates',
      'conditions',
      'notes',
      'conflicts',
      'review_items'
    ].forEach(function(key) {
      if (!Array.isArray(studio[key])) {
        errors.push(
          'studios[' + position + '].' + key +
          ' は配列である必要があります。'
        );
      }
    });

    validateStanaviEquipmentCollection_(
      studio,
      position,
      errors,
      warnings
    );

    validateStanaviCollectionStructures_(
      studio,
      position,
      errors,
      warnings
    );

    validateStanaviSourceReferences_(studio, position, errors, warnings);
  });

  if (payload.summary && typeof payload.summary === 'object') {
    const expectedCount = numberOrZeroStanaviWbImport_(
      payload.summary.returned_count
    );

    if (expectedCount !== returnedStudios.length) {
      warnings.push(
        'summary.returned_count（' +
        expectedCount +
        '）と studios 件数（' +
        returnedStudios.length +
        '）が一致しません。保存時は実件数を使用します。'
      );
    }
  }

  return {
    ok: errors.length === 0,
    errors: errors,
    warnings: warnings
  };
}

/**
 * JSONとして読めても、保存先の列へ正しく入らない形式を保存前に止める。
 * DB構造は変更せず、現在の保存APIが受け付けるキーと列挙値だけを確認する。
 */
function validateStanaviCollectionStructures_(
  studio,
  studioPosition,
  errors,
  warnings
) {
  const prefix = 'studios[' + studioPosition + ']';
  const confirmationValues = ['確認済み', '未確認'];

  if (!normalizeStanaviWbImportValue_(studio.candidate_id)) {
    errors.push(prefix + '.candidate_id がありません。');
  }

  const officialUrl = normalizeStanaviWbImportValue_(
    getStanaviNestedValue_(studio, ['basic', 'official_url'])
  );
  if (!officialUrl) {
    errors.push(prefix + '.basic.official_url がありません。公式ページまたは公式予約ページURLを設定してください。');
  }

  validateStanaviCollectionItems_(studio.access, prefix + '.access', [
    'station_name', 'route_name', 'walk_minutes', 'representative',
    'official_text', 'source_ids', 'confirmation_status'
  ], function(item, itemPrefix) {
    if (!normalizeStanaviWbImportValue_(item.station_name)) {
      errors.push(itemPrefix + '.station_name がありません。');
    }
    validateStanaviCollectionConfirmation_(item, itemPrefix, confirmationValues, errors);
  }, errors);

  validateStanaviCollectionItems_(studio.prices, prefix + '.prices', [
    'price_type', 'normal_price', 'minimum_usage_hours', 'official_text', 'condition',
    'source_ids', 'confirmation_status'
  ], function(item, itemPrefix) {
    const allowed = ['スチール', 'ムービー', '共通', 'その他', '未確認'];
    if (allowed.indexOf(normalizeStanaviWbImportValue_(item.price_type)) === -1) {
      errors.push(itemPrefix + '.price_type は「' + allowed.join('／') + '」のいずれかにしてください。時間数やパック名は condition へ記録します。');
    }
    if (item.normal_price !== null && item.normal_price !== '' &&
        (typeof item.normal_price !== 'number' || !Number.isFinite(item.normal_price))) {
      errors.push(itemPrefix + '.normal_price は数値または null にしてください。');
    }
    if (item.minimum_usage_hours !== null && item.minimum_usage_hours !== '' &&
        (typeof item.minimum_usage_hours !== 'number' || !Number.isFinite(item.minimum_usage_hours))) {
      errors.push(itemPrefix + '.minimum_usage_hours は時間数の数値または null にしてください。');
    }
    validateStanaviCollectionConfirmation_(item, itemPrefix, confirmationValues, errors);
  }, errors);

  validateStanaviCollectionItems_(studio.measurements, prefix + '.measurements', [
    'measurement_type', 'raw_value', 'normalized_value', 'official_text',
    'source_ids', 'confirmation_status'
  ], function(item, itemPrefix) {
    const allowed = ['広さ', '天井高', '利用人数'];
    if (allowed.indexOf(normalizeStanaviWbImportValue_(item.measurement_type)) === -1) {
      errors.push(itemPrefix + '.measurement_type は「' + allowed.join('／') + '」のいずれかにしてください。');
    }
    const type = normalizeStanaviWbImportValue_(item.measurement_type);
    const normalized = item.normalized_value;
    const evidenceText = [item.raw_value, item.official_text].join(' ');
    const normalizedNumber = Number(normalized);
    if (typeof normalized !== 'number' || !Number.isFinite(normalized)) {
      errors.push(itemPrefix + '.normalized_value は正規化単位の数値にしてください。');
    }
    if (type === '広さ' && !/(?:㎡|m²|平方メートル)/.test(evidenceText)) {
      errors.push(itemPrefix + ' の広さは床面積（㎡）の公式記載ではありません。幅・奥行き・引きは広さへ保存しないでください。');
    }
    if (type === '天井高' && Number.isFinite(normalizedNumber) && normalizedNumber < 100) {
      errors.push(itemPrefix + '.normalized_value はcm単位にしてください。例：5.5mは550。');
    }
    if (type === '利用人数' && Number.isFinite(normalizedNumber) && normalizedNumber < 1) {
      errors.push(itemPrefix + '.normalized_value は1以上の人数にしてください。');
    }
    validateStanaviCollectionConfirmation_(item, itemPrefix, confirmationValues, errors);
  }, errors);

  validateStanaviCollectionItems_(studio.tag_candidates, prefix + '.tag_candidates', [
    'tag_name', 'tag_type', 'reason', 'official_evidence', 'source_ids'
  ], function(item, itemPrefix) {
    const allowed = ['特徴', '利用目的', '設備', 'テイスト'];
    if (!normalizeStanaviWbImportValue_(item.tag_name)) {
      errors.push(itemPrefix + '.tag_name がありません。');
    }
    if (allowed.indexOf(normalizeStanaviWbImportValue_(item.tag_type)) === -1) {
      errors.push(itemPrefix + '.tag_type は「' + allowed.join('／') + '」のいずれかにしてください。');
    }
    if (!normalizeStanaviWbImportValue_(item.official_evidence) || !item.source_ids.length) {
      errors.push(itemPrefix + ' に official_evidence または source_ids がありません。');
    }
  }, errors);

  validateStanaviCollectionItems_(studio.purpose_candidates, prefix + '.purpose_candidates', [
    'tag_name', 'tag_type', 'reason', 'official_evidence', 'source_ids'
  ], function(item, itemPrefix) {
    if (!normalizeStanaviWbImportValue_(item.tag_name)) {
      errors.push(itemPrefix + '.tag_name がありません。');
    }
    if (normalizeStanaviWbImportValue_(item.tag_type) !== '利用目的') {
      errors.push(itemPrefix + '.tag_type は「利用目的」にしてください。');
    }
    if (!normalizeStanaviWbImportValue_(item.official_evidence) || !item.source_ids.length) {
      errors.push(itemPrefix + ' に official_evidence または source_ids がありません。');
    }
  }, errors);

  validateStanaviCollectionItems_(studio.conditions, prefix + '.conditions', [
    'condition_type', 'raw_value', 'source_ids'
  ], function(item, itemPrefix) {
    const allowed = ['要予約', '別料金', '利用制限', '時間制限', '人数制限', '曜日条件', '撮影内容制限', 'その他'];
    if (allowed.indexOf(normalizeStanaviWbImportValue_(item.condition_type)) === -1) {
      errors.push(itemPrefix + '.condition_type は「' + allowed.join('／') + '」のいずれかにしてください。');
    }
    if (!normalizeStanaviWbImportValue_(item.raw_value)) {
      errors.push(itemPrefix + '.raw_value がありません。val、tag_name、official_evidence では保存されません。');
    }
    if (!item.source_ids.length) {
      errors.push(itemPrefix + '.source_ids が空です。');
    }
  }, errors);

  validateStanaviCollectionItems_(studio.notes, prefix + '.notes', [
    'note_type', 'raw_value', 'source_ids'
  ], function(item, itemPrefix) {
    const allowed = ['公開補足', '公開注意', '収集注意', '審査注意', '再調査メモ', 'その他'];
    if (allowed.indexOf(normalizeStanaviWbImportValue_(item.note_type)) === -1) {
      errors.push(itemPrefix + '.note_type は「' + allowed.join('／') + '」のいずれかにしてください。');
    }
    if (!normalizeStanaviWbImportValue_(item.raw_value)) {
      errors.push(itemPrefix + '.raw_value がありません。');
    }
  }, errors);

  const officialSources = (Array.isArray(studio.sources) ? studio.sources : [])
    .filter(function(source) {
      return normalizeStanaviWbImportValue_(source && source.official_status) === '公式';
    });
  if (!officialSources.length) {
    errors.push(prefix + '.sources に official_status「公式」の情報源がありません。');
  }
}

function validateStanaviCollectionItems_(items, prefix, requiredKeys, validator, errors) {
  (Array.isArray(items) ? items : []).forEach(function(item, index) {
    const itemPrefix = prefix + '[' + (index + 1) + ']';
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      errors.push(itemPrefix + ' がオブジェクトではありません。');
      return;
    }
    requiredKeys.forEach(function(key) {
      if (!Object.prototype.hasOwnProperty.call(item, key)) {
        errors.push(itemPrefix + '.' + key + ' がありません。');
      }
    });
    if (requiredKeys.indexOf('source_ids') !== -1 && !Array.isArray(item.source_ids)) {
      errors.push(itemPrefix + '.source_ids は配列である必要があります。');
    }
    validator(item, itemPrefix);
  });
}

function validateStanaviCollectionConfirmation_(item, prefix, allowed, errors) {
  const status = normalizeStanaviWbImportValue_(item.confirmation_status);
  if (allowed.indexOf(status) === -1) {
    errors.push(prefix + '.confirmation_status は「確認済み／未確認」のいずれかにしてください。');
    return;
  }
  const sourceIds = Array.isArray(item.source_ids) ? item.source_ids : [];
  const officialText = normalizeStanaviWbImportValue_(item.official_text);
  if (status === '確認済み' && (!sourceIds.length || !officialText)) {
    errors.push(prefix + ' は確認済みですが、official_text または source_ids がありません。');
  }
}

function validateStanaviEquipmentCollection_(
  studio,
  studioPosition,
  errors,
  warnings
) {
  const requiredNames = [
    '自然光', '白ホリ', '遮光', '同録', 'Wi-Fi', 'メイクルーム',
    '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場', 'エレベーター'
  ];
  const found = {};
  const items = Array.isArray(studio.equipment) ? studio.equipment : [];

  items.forEach(function(item, index) {
    const name = normalizeStanaviWbImportValue_(
      item && item.equipment_name
    );
    const value = normalizeStanaviWbImportValue_(
      item && item.raw_value
    );

    if (requiredNames.indexOf(name) === -1) {
      errors.push(
        'studios[' + studioPosition + '].equipment[' +
        (index + 1) + '] の equipment_name が対象12設備ではありません。'
      );
      return;
    }
    if (found[name]) {
      errors.push(
        'studios[' + studioPosition + '] で設備が重複しています: ' + name
      );
    }
    found[name] = true;

    if (['あり', 'なし', '条件付き', '未確認'].indexOf(value) === -1) {
      errors.push(
        'studios[' + studioPosition + '] の ' + name +
        ' は「あり／なし／条件付き／未確認」のいずれかである必要があります。'
      );
    }

    ['equipment_name', 'raw_value', 'official_text', 'source_ids', 'confirmation_status']
      .forEach(function(key) {
        if (!Object.prototype.hasOwnProperty.call(item || {}, key)) {
          errors.push(
            'studios[' + studioPosition + '].equipment[' +
            (index + 1) + '].' + key + ' がありません。'
          );
        }
      });

    const officialText = normalizeStanaviWbImportValue_(item && item.official_text);
    const sourceIds = Array.isArray(item && item.source_ids) ? item.source_ids : [];
    const confirmation = normalizeStanaviWbImportValue_(item && item.confirmation_status);
    if (value === '未確認') {
      if (confirmation !== '未確認') {
        errors.push('studios[' + studioPosition + '] の ' + name + ' は未確認のため confirmation_status も「未確認」にしてください。');
      }
    } else if (['あり', 'なし', '条件付き'].indexOf(value) !== -1) {
      if (confirmation !== '確認済み' || !officialText || !sourceIds.length) {
        errors.push('studios[' + studioPosition + '] の ' + name + ' を「' + value + '」とする場合は、公式根拠・source_ids・確認済み状態が必要です。');
      }
    }
  });

  const missing = requiredNames.filter(function(name) {
    return !found[name];
  });
  if (missing.length) {
    warnings.push(
      'studios[' + studioPosition + '] の未出力設備は未確認として保存します: ' +
      missing.join('、')
    );
  }
}

function validateStanaviSourceReferences_(
  studio,
  studioPosition,
  errors,
  warnings
) {
  const sources = Array.isArray(studio.sources) ? studio.sources : [];
  const sourceIds = {};

  sources.forEach(function(source, sourceIndex) {
    const sourceId = normalizeStanaviWbImportValue_(source.source_id);

    if (!sourceId) {
      errors.push(
        'studios[' +
        studioPosition +
        '].sources[' +
        (sourceIndex + 1) +
        '] に source_id がありません。'
      );
      return;
    }

    if (sourceIds[sourceId]) {
      errors.push(
        'studios[' +
        studioPosition +
        '] 内で source_id が重複しています: ' +
        sourceId
      );
    }

    sourceIds[sourceId] = true;

    if (!normalizeStanaviWbImportValue_(source.url)) {
      errors.push(
        '情報源 ' + sourceId + ' にURLがありません。'
      );
    }
  });

  const usedIds = [];

  collectStanaviSourceIds_(
    getStanaviNestedValue_(studio, ['basic', 'studio_name', 'source_ids']),
    usedIds
  );
  collectStanaviSourceIds_(
    getStanaviNestedValue_(studio, ['basic', 'address', 'source_ids']),
    usedIds
  );
  collectStanaviSourceIds_(
    getStanaviNestedValue_(
      studio,
      ['basic', 'regular_business_hours', 'source_ids']
    ),
    usedIds
  );

  [
    'access',
    'prices',
    'measurements',
    'equipment',
    'tag_candidates',
    'purpose_candidates',
    'conditions',
    'notes'
  ].forEach(function(key) {
    const items = Array.isArray(studio[key]) ? studio[key] : [];
    items.forEach(function(item) {
      collectStanaviSourceIds_(item.source_ids, usedIds);
    });
  });

  (Array.isArray(studio.review_items) ? studio.review_items : [])
    .forEach(function(item) {
      collectStanaviSourceIds_(item && item.related_source_ids, usedIds);
    });

  usedIds.forEach(function(sourceId) {
    if (!sourceIds[sourceId]) {
      errors.push(
        'studios[' +
        studioPosition +
        '] で参照された source_id「' +
        sourceId +
        '」が sources 内にありません。'
      );
    }
  });
}

function buildStanaviImportPreview_(payload) {
  const studios = Array.isArray(payload.studios)
    ? payload.studios
    : [];
  let sourceCount = 0;
  let conflictCount = 0;
  let reviewCount = 0;

  studios.forEach(function(studio) {
    sourceCount += Array.isArray(studio.sources)
      ? studio.sources.length
      : 0;
    conflictCount += Array.isArray(studio.conflicts)
      ? studio.conflicts.length
      : 0;
    reviewCount += Array.isArray(studio.review_items)
      ? studio.review_items.length
      : 0;
  });

  return {
    targetArea: getStanaviNestedValue_(
      payload,
      ['job', 'target_area']
    ) || '',
    status: payload.status || '',
    studioCount: studios.length,
    sourceCount: sourceCount,
    conflictCount: conflictCount,
    reviewCount: reviewCount
  };
}
