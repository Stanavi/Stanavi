/**
 * 115_AI既存案件更新API.gs
 * スタナビ｜既存WB案件の安全な再収集反映
 *
 * 呼出元：121_AI収集画面.html（既存案件更新モード）
 * 方針：空欄・未確認だけを補完し、既存の非空値は上書きしない。
 *       差異はWB_照合へ追加し、人間確認へ渡す。
 */

function importStanaviCollectionJsonForExisting(recordId, jsonText) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) {
    throw new Error('既存案件更新が他の処理で使用中です。少し待ってから再実行してください。');
  }

  let snapshot = null;
  try {
    const targetId = String(recordId || '').trim();
    if (!targetId) throw new Error('更新対象のWBレコードIDがありません。');

    const payload = parseStanaviCollectionJson_(jsonText);
    const validation = validateStanaviCollectionPayload_(payload);
    if (!validation.ok) {
      throw new Error('JSON検証に失敗しました。\n' + validation.errors.join('\n'));
    }
    if (String((payload.job || {}).collection_type || '').trim() !== '既存案件更新') {
      throw new Error('job.collection_type は「既存案件更新」である必要があります。');
    }
    if (!Array.isArray(payload.studios) || payload.studios.length !== 1) {
      throw new Error('既存案件更新のstudiosは必ず1件にしてください。');
    }

    const target = getStanaviWorkbenchRepositoryRecord(targetId);
    if (!target || !target.ok || !target.recordId) {
      throw new Error('更新対象の既存案件を読み込めません。');
    }
    assertStanaviExistingUpdateIdentity_(target, payload.studios[0]);
    assertStanaviExistingUpdateWorkflowEditable_(target.basic || {});

    snapshot = captureStanaviExistingUpdateSnapshot_(targetId);
    return saveStanaviExistingCollectionUpdate_(target, payload);
  } catch (error) {
    if (snapshot) restoreStanaviExistingUpdateSnapshot_(snapshot);
    SpreadsheetApp.flush();
    throw new Error('既存案件更新を取り消しました。原因: ' + error.message);
  } finally {
    lock.releaseLock();
  }
}

function assertStanaviExistingUpdateIdentity_(target, studio) {
  const basic = target.basic || {};
  const currentUrl = normalizeStanaviExistingUpdateUrl_(getFirstStanaviWbValue_(basic, [
    '公式URL正規化候補', '公式URL取得値'
  ]));
  const incomingUrl = normalizeStanaviExistingUpdateUrl_((studio.basic || {}).official_url);
  if (currentUrl && incomingUrl && currentUrl === incomingUrl) return;

  const currentName = normalizeStanaviExistingUpdateText_(getFirstStanaviWbValue_(basic, [
    'スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値'
  ]));
  const currentAddress = normalizeStanaviExistingUpdateText_(getFirstStanaviWbValue_(basic, [
    '住所正規化候補', '住所公式表記', '住所取得値'
  ]));
  const incomingName = normalizeStanaviExistingUpdateText_(getStanaviNestedValue_(studio, ['basic', 'studio_name', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'studio_name', 'raw_value']));
  const incomingAddress = normalizeStanaviExistingUpdateText_(getStanaviNestedValue_(studio, ['basic', 'address', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'address', 'raw_value']));
  if (currentName && currentAddress && currentName === incomingName && currentAddress === incomingAddress) return;

  throw new Error('更新対象を同一案件と確認できません。正規化URL、またはスタジオ名と住所の両方を一致させてください。');
}

function normalizeStanaviExistingUpdateUrl_(value) {
  const sanitized = typeof sanitizeStanaviCollectionUrl_ === 'function'
    ? sanitizeStanaviCollectionUrl_(value)
    : String(value == null ? '' : value).trim();
  const match = sanitized.match(/^https?:\/\/([^\/?#]+)([^?#]*)(?:\?([^#]*))?/i);
  if (!match) return '';
  const host = match[1].toLowerCase().replace(/^www\./, '').replace(/:80$/, '').replace(/:443$/, '');
  let path = match[2] || '';
  if (path === '/') path = '';
  else path = path.replace(/\/+$/, '');
  return host + path + (match[3] ? '?' + match[3] : '');
}

function assertStanaviExistingUpdateWorkflowEditable_(basic) {
  const state = String((basic || {})['WB状態'] || '').trim();
  if (state === '次回候' || state === '公開中') {
    throw new Error('公開候補または公開中の案件は直接再収集できません。先にワークベンチへ差し戻してください。');
  }
  if (state === '対象外') {
    throw new Error('対象外の案件は再収集できません。先に工程状態を見直してください。');
  }
}

function saveStanaviExistingCollectionUpdate_(target, payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const studio = payload.studios[0];
  const recordId = target.recordId;
  const now = new Date();
  const jobSheet = ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.JOB);
  const basicSheet = ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.BASIC);
  const sourceSheet = ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.SOURCE);
  const matchSheet = ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.MATCH);
  const priceSheet = ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.PRICE);
  if (!jobSheet || !basicSheet || !sourceSheet || !matchSheet || !priceSheet) {
    throw new Error('既存案件更新に必要な保管庫シートがありません。');
  }

  const jobId = createStanaviWbImportId_(jobSheet, '入力案件ID', STANAVI_WB_IMPORT.PREFIXES.JOB);
  const sourceRows = [];
  const matchRows = [];
  const sourceIdMap = buildStanaviExistingUpdateSourceMap_(
    studio,
    target.sources || [],
    sourceSheet,
    recordId,
    jobId,
    now,
    sourceRows
  );

  const basicMerge = buildStanaviExistingBasicMerge_(target.basic || {}, studio, now, jobId);

  const accessFilter = filterStanaviExistingUpdateAccess_(studio.access, target.access || [], basicMerge.differences);
  const priceFilter = filterStanaviExistingUpdatePrices_(studio.prices, target.prices || [], basicMerge.differences);
  const otherFilter = filterStanaviExistingUpdateOther_(studio, target);

  (Array.isArray(studio.conflicts) ? studio.conflicts : []).forEach(function(item) {
    const id = createStanaviWbImportId_(matchSheet, 'WB照合ID', STANAVI_WB_IMPORT.PREFIXES.MATCH, matchRows.length);
    matchRows.push(buildStanaviWbConflictRecord_(item, id, recordId, jobId, sourceIdMap, now));
  });
  (Array.isArray(studio.review_items) ? studio.review_items : []).forEach(function(item) {
    const id = createStanaviWbImportId_(matchSheet, 'WB照合ID', STANAVI_WB_IMPORT.PREFIXES.MATCH, matchRows.length);
    matchRows.push(buildStanaviWbReviewRecord_(item, id, recordId, jobId, sourceIdMap, now));
  });
  basicMerge.differences.forEach(function(item) {
    const id = createStanaviWbImportId_(matchSheet, 'WB照合ID', STANAVI_WB_IMPORT.PREFIXES.MATCH, matchRows.length);
    matchRows.push(buildStanaviExistingUpdateDifference_(item, id, recordId, jobId, now));
  });

  const hasReviewChanges = basicMerge.filledCount > 0 ||
    matchRows.length > 0 || accessFilter.length > 0 || priceFilter.length > 0 ||
    otherFilter.tags.length > 0 || otherFilter.purposes.length > 0 ||
    otherFilter.conditions.length > 0 || otherFilter.notes.length > 0;
  const workflowReset = buildStanaviExistingUpdateWorkflowReset_(target.basic || {}, hasReviewChanges);
  Object.keys(workflowReset).forEach(function(header) {
    basicMerge.updates[header] = workflowReset[header];
  });

  appendStanaviWbImportRecords_(sourceSheet, sourceRows);
  appendStanaviWbImportRecords_(matchSheet, matchRows);

  const accessPayload = JSON.parse(JSON.stringify(payload));
  accessPayload.studios[0].access = accessFilter;
  const accessCount = saveStanaviAccessRows_(accessPayload, {
    jobId: jobId,
    studios: [{ recordId: recordId }]
  });

  const priceRows = priceFilter.map(function(item, index) {
    return buildStanaviPriceRow_(
      item,
      createStanaviWbImportId_(priceSheet, 'WB料金ID', 'WP', index),
      recordId,
      jobId,
      now
    );
  });
  appendStanaviWbImportRecords_(priceSheet, priceRows);

  const otherPayload = JSON.parse(JSON.stringify(payload));
  otherPayload.studios[0].tag_candidates = otherFilter.tags;
  otherPayload.studios[0].purpose_candidates = otherFilter.purposes;
  otherPayload.studios[0].conditions = otherFilter.conditions;
  otherPayload.studios[0].notes = otherFilter.notes;
  const otherResult = saveStanaviCollectionOtherRows_(otherPayload, {
    jobId: jobId,
    studios: [{ recordId: recordId }]
  });

  if (Object.keys(basicMerge.updates).length) {
    updateStanaviReviewBasicFieldsOnly_(basicSheet, recordId, basicMerge.updates);
  }

  const jobRecord = buildStanaviWbJobRecord_(
    payload,
    jobId,
    now,
    1,
    sourceRows.length,
    matchRows.length
  );
  jobRecord['処理メッセージ'] =
    '既存WB案件更新 ' + recordId + '／基本補完 ' +
    basicMerge.filledCount + '項目／差異 ' +
    basicMerge.differences.length + '件';
  appendStanaviWbImportRecords_(jobSheet, [jobRecord]);
  SpreadsheetApp.flush();

  assertStanaviCollectionSavedCounts_(jobId, {
    job: 1,
    basic: 0,
    source: sourceRows.length,
    match: matchRows.length,
    access: accessCount,
    price: priceRows.length,
    tag: otherResult.tagCount,
    condition: otherResult.conditionCount,
    note: otherResult.noteCount
  });

  const reloaded = getStanaviWorkbenchRepositoryRecord(recordId);
  if (!reloaded || reloaded.recordId !== recordId) {
    throw new Error('更新後の再読込で対象WBレコードを確認できません。');
  }

  return {
    ok: true,
    updated: true,
    recordId: recordId,
    jobId: jobId,
    basicFilledCount: basicMerge.filledCount,
    differenceCount: basicMerge.differences.length,
    sourceCount: sourceRows.length,
    matchCount: matchRows.length,
    accessCount: accessCount,
    priceCount: priceRows.length,
    tagCount: otherResult.tagCount,
    conditionCount: otherResult.conditionCount,
    noteCount: otherResult.noteCount,
    reviewReset: Object.keys(workflowReset).length > 0,
    message: '既存案件を安全更新しました。既存の非空値は上書きしていません。'
  };
}

function buildStanaviExistingUpdateWorkflowReset_(basic, hasReviewChanges) {
  if (!hasReviewChanges) return {};
  const state = String((basic || {})['WB状態'] || '').trim();
  if (state !== '一次確' && state !== '二次確') return {};
  return {
    'WB状態': '審査中',
    '第一次確認者': '',
    '第一次確認日時': '',
    '第二次確認者': '',
    '第二次確認日時': ''
  };
}

function buildStanaviExistingUpdateSourceMap_(studio, existingRows, sheet, recordId, jobId, now, output) {
  const result = {};
  (Array.isArray(studio.sources) ? studio.sources : []).forEach(function(source, index) {
    const aiId = String(source.source_id || '').trim();
    const id = createStanaviWbImportId_(sheet, 'WB情報源ID', STANAVI_WB_IMPORT.PREFIXES.SOURCE, output.length);
    result[aiId] = id;
    output.push(buildStanaviWbSourceRecord_(source, index, id, recordId, jobId, now));
  });
  return result;
}

function buildStanaviExistingBasicMerge_(current, studio, now, jobId) {
  const updates = {};
  const differences = [];
  const basic = studio.basic || {};
  function merge(header, incoming) {
    const next = incoming == null ? '' : String(incoming).trim();
    if (!next || next === '未確認') return;
    const before = current[header] == null ? '' : String(current[header]).trim();
    if (!before || before === '未確認') {
      updates[header] = incoming;
    } else if (normalizeStanaviExistingUpdateText_(before) !== normalizeStanaviExistingUpdateText_(next)) {
      differences.push({ field: header, before: before, incoming: next });
    }
  }

  merge('スタジオ名正規化候補', getStanaviNestedValue_(studio, ['basic', 'studio_name', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'studio_name', 'raw_value']));
  merge('住所正規化候補', getStanaviNestedValue_(studio, ['basic', 'address', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'address', 'raw_value']));
  merge('都道府県正規化候補', getStanaviNestedValue_(studio, ['basic', 'prefecture', 'normalized_value']));
  merge('市区町村正規化候補', getStanaviNestedValue_(studio, ['basic', 'municipality', 'normalized_value']));
  merge('建物名取得値', basic.building_name);
  merge('階数取得値', basic.floor);
  merge('通常営業時間正規化候補', getStanaviNestedValue_(studio, ['basic', 'regular_business_hours', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'regular_business_hours', 'raw_value']));

  (Array.isArray(studio.measurements) ? studio.measurements : []).forEach(function(item) {
    const type = String(item.measurement_type || '').trim();
    const number = getStanaviDetailNumber_(item.normalized_value);
    const raw = item.raw_value;
    const official = item.official_text || raw;
    if (type === '広さ') {
      merge('広さ取得値', raw); merge('広さ数値候補', number); merge('広さ公式表記', official);
    } else if (type === '天井高') {
      merge('天井高取得値', raw); merge('天井高数値候補', number); merge('天井高公式表記', official);
    } else if (type === '利用人数') {
      merge('利用人数取得値', raw); merge('利用人数上限候補', number); merge('利用人数公式表記', official);
    }
  });

  (Array.isArray(studio.equipment) ? studio.equipment : []).forEach(function(item) {
    const name = mapStanaviDetailEquipmentName_(item.equipment_name);
    const value = mapStanaviDetailEquipmentValue_(item.raw_value);
    if (!name || value === '未確認') return;
    merge(name + '取得値', item.raw_value);
    merge(name + '確定候補', value);
  });

  const filledCount = Object.keys(updates).length;
  const confirmationResets = [
    { state: 'スタジオ名確認状態', fields: ['スタジオ名正規化候補'] },
    { state: '広さ確認状態', fields: ['広さ取得値', '広さ数値候補', '広さ公式表記'] },
    { state: '天井高確認状態', fields: ['天井高取得値', '天井高数値候補', '天井高公式表記'] },
    { state: '利用人数確認状態', fields: ['利用人数取得値', '利用人数上限候補', '利用人数公式表記'] }
  ];
  confirmationResets.forEach(function(item) {
    const filled = item.fields.some(function(header) {
      return Object.prototype.hasOwnProperty.call(updates, header);
    });
    if (filled) updates[item.state] = '未確認';
  });

  updates['最新更新ID'] = jobId;
  updates['最終更新日時'] = now;
  updates['最終更新主体'] = 'GAS';
  return { updates: updates, differences: differences, filledCount: filledCount };
}

function filterStanaviExistingUpdateAccess_(incoming, existing, differences) {
  const map = {};
  (existing || []).forEach(function(row) {
    const key = normalizeStanaviExistingUpdateText_(row['駅名確定候補'] || row['駅名取得値']) + '|' + normalizeStanaviExistingUpdateText_(row['路線名確定候補'] || row['路線名取得値']);
    if (key !== '|') map[key] = row;
  });
  return (Array.isArray(incoming) ? incoming : []).filter(function(item) {
    const station = getStanaviAccessText_(item, ['station_name', 'station'], 'normalized_value');
    const route = getStanaviAccessText_(item, ['route_name', 'line_name', 'line'], 'normalized_value');
    const key = normalizeStanaviExistingUpdateText_(station) + '|' + normalizeStanaviExistingUpdateText_(route);
    const old = map[key];
    if (!old) { map[key] = item; return true; }
    const walk = getStanaviAccessNumber_(item.walk_minutes);
    const before = old['徒歩分数候補'];
    if (walk !== '' && String(before || '') !== '' && Number(walk) !== Number(before)) {
      differences.push({ field: 'アクセス徒歩分数', before: before, incoming: walk });
    }
    return false;
  });
}

function filterStanaviExistingUpdatePrices_(incoming, existing, differences) {
  const map = {};
  (existing || []).forEach(function(row) {
    map[String(row['料金区分候補'] || '未確認').trim()] = row;
  });
  return (Array.isArray(incoming) ? incoming : []).filter(function(item) {
    const type = mapStanaviDetailPriceCategory_(item.price_type);
    const old = map[type];
    if (!old) { map[type] = item; return true; }
    const price = getStanaviDetailNumber_(item.normal_price);
    const before = old['通常料金数値候補'];
    if (price !== '' && String(before || '') !== '' && Number(price) !== Number(before)) {
      differences.push({ field: type + '通常料金', before: before, incoming: price });
    }
    return false;
  });
}

function filterStanaviExistingUpdateOther_(studio, target) {
  const existingTags = {};
  (target.tagCandidates || []).forEach(function(row) {
    existingTags[normalizeStanaviExistingUpdateText_(row['正規化候補語'] || row['AI取得語'])] = true;
  });
  function newTags(items, nameKey) {
    return (Array.isArray(items) ? items : []).filter(function(item) {
      const key = normalizeStanaviExistingUpdateText_(item.tag_name || item[nameKey]);
      if (!key || existingTags[key]) return false;
      existingTags[key] = true;
      return true;
    });
  }
  const recordId = String((target || {}).recordId || '').trim();
  const conditionHistory = buildStanaviExistingOtherHistory_(
    recordId,
    STANAVI_WB_EXPANSION.SHEETS.CONDITION,
    target.conditions || [],
    ['条件内容確定候補', '条件内容取得値'],
    '条件種別'
  );
  const noteHistory = buildStanaviExistingOtherHistory_(
    recordId,
    STANAVI_WB_EXPANSION.SHEETS.NOTE,
    target.notes || [],
    ['内容確定候補', '内容取得値'],
    '情報区分'
  );
  return {
    tags: newTags(studio.tag_candidates, 'tag_name'),
    purposes: newTags(studio.purpose_candidates, 'purpose_name'),
    conditions: (studio.conditions || []).filter(function(item) {
      const key = normalizeStanaviExistingUpdateText_(item.raw_value);
      const type = mapStanaviCollectionConditionType_(item.condition_type);
      if (!key || isStanaviExistingOtherDuplicate_(key, type, conditionHistory)) return false;
      conditionHistory.exact[key] = true; return true;
    }),
    notes: (studio.notes || []).filter(function(item) {
      const key = normalizeStanaviExistingUpdateText_(item.raw_value);
      const type = mapStanaviCollectionNoteType_(item.note_type);
      if (!key || isStanaviExistingOtherDuplicate_(key, type, noteHistory)) return false;
      noteHistory.exact[key] = true; return true;
    })
  };
}

function buildStanaviExistingOtherHistory_(recordId, sheetName, currentRows, contentHeaders, typeHeader) {
  const history = { exact: {}, disabled: [] };
  const rows = (Array.isArray(currentRows) ? currentRows : []).slice();
  if (recordId && typeof readStanaviWbRows_ === 'function') {
    (readStanaviWbRows_(sheetName) || []).forEach(function(row) {
      if (String(row['WBレコードID'] || '').trim() === recordId) rows.push(row);
    });
  }
  rows.forEach(function(row) {
    const text = getFirstStanaviWbValue_(row || {}, contentHeaders);
    const key = normalizeStanaviExistingUpdateText_(text);
    if (!key) return;
    history.exact[key] = true;
    if (String((row || {})['レコード状態'] || '有効').trim() === '無効') {
      history.disabled.push({
        key: key,
        type: String((row || {})[typeHeader] || '').trim()
      });
    }
  });
  return history;
}

function isStanaviExistingOtherDuplicate_(key, type, history) {
  if ((history.exact || {})[key]) return true;
  return (history.disabled || []).some(function(item) {
    if (item.type && type && item.type !== type) return false;
    return getStanaviExistingOtherTextSimilarity_(key, item.key) >= 0.72;
  });
}

function getStanaviExistingOtherTextSimilarity_(left, right) {
  const a = normalizeStanaviExistingOtherSimilarityText_(left);
  const b = normalizeStanaviExistingOtherSimilarityText_(right);
  if (!a || !b) return 0;
  if (a === b) return 1;
  const shorter = Math.min(a.length, b.length);
  const longer = Math.max(a.length, b.length);
  if (shorter >= 12 && (a.indexOf(b) !== -1 || b.indexOf(a) !== -1)) return shorter / longer;
  if (shorter < 12) return 0;
  const aPairs = buildStanaviExistingOtherPairs_(a);
  const bPairs = buildStanaviExistingOtherPairs_(b);
  let common = 0;
  Object.keys(aPairs).forEach(function(pair) {
    if (bPairs[pair]) common += 1;
  });
  const total = Object.keys(aPairs).length + Object.keys(bPairs).length;
  return total ? (2 * common) / total : 0;
}

function normalizeStanaviExistingOtherSimilarityText_(value) {
  return normalizeStanaviExistingUpdateText_(value).replace(/[、。,.・:：;；「」『』（）()\[\]【】]/g, '');
}

function buildStanaviExistingOtherPairs_(text) {
  const result = {};
  for (let index = 0; index < text.length - 1; index++) {
    result[text.slice(index, index + 2)] = true;
  }
  return result;
}

function buildStanaviExistingUpdateDifference_(item, matchId, recordId, jobId, now) {
  return {
    'WB照合ID': matchId, 'WBレコードID': recordId, '入力案件ID': jobId,
    '対象項目': item.field, '照合種別': '既存DB照合',
    '情報源A_ID': '', '情報源A_値': item.before,
    '情報源B_ID': '', '情報源B_値': item.incoming,
    '照合状態': '要再確認', 'AI採用候補': item.incoming,
    '採用候補理由': '既存の非空値を保護したため自動上書きしていません。',
    '人間確認要否': '必要', '確認優先度': '高',
    '問題種別': '値不一致',
    '問題内容': '現在値「' + item.before + '」／再収集値「' + item.incoming + '」',
    '推奨確認方法': '公式情報を確認して採用値を決定',
    '人間確定結果': '', '人間確認メモ': '', '確認者': '', '確認日時': '',
    '作成日時': now, '最終更新日時': now, 'レコード状態': '有効'
  };
}

function normalizeStanaviExistingUpdateText_(value) {
  return String(value == null ? '' : value).normalize('NFKC').toLowerCase().replace(/[\s　]/g, '').trim();
}

function captureStanaviExistingUpdateSnapshot_(recordId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const basicSheet = ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.BASIC);
  const headers = getStanaviWbImportHeaders_(basicSheet);
  const idColumn = headers.indexOf('WBレコードID') + 1;
  const ids = basicSheet.getRange(STANAVI_WB_IMPORT.DATA_START_ROW, idColumn, basicSheet.getLastRow() - STANAVI_WB_IMPORT.DATA_START_ROW + 1, 1).getDisplayValues();
  const index = ids.findIndex(function(row) { return String(row[0] || '').trim() === recordId; });
  if (index < 0) throw new Error('更新対象のWB_基本行がありません。');
  const rowNumber = STANAVI_WB_IMPORT.DATA_START_ROW + index;
  const names = [
    STANAVI_WB_IMPORT.SHEETS.JOB, STANAVI_WB_IMPORT.SHEETS.SOURCE,
    STANAVI_WB_IMPORT.SHEETS.MATCH, STANAVI_WB_EXPANSION.SHEETS.ACCESS,
    STANAVI_WB_EXPANSION.SHEETS.PRICE, STANAVI_WB_EXPANSION.SHEETS.TAG,
    STANAVI_WB_EXPANSION.SHEETS.CONDITION, STANAVI_WB_EXPANSION.SHEETS.NOTE
  ];
  const lastRows = {};
  names.forEach(function(name) { lastRows[name] = ss.getSheetByName(name).getLastRow(); });
  return {
    basicSheet: basicSheet,
    basicRow: rowNumber,
    basicValues: basicSheet.getRange(rowNumber, 1, 1, basicSheet.getLastColumn()).getValues()[0],
    basicFormulas: basicSheet.getRange(rowNumber, 1, 1, basicSheet.getLastColumn()).getFormulas()[0],
    lastRows: lastRows
  };
}

function restoreStanaviExistingUpdateSnapshot_(snapshot) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  snapshot.basicSheet.getRange(snapshot.basicRow, 1, 1, snapshot.basicValues.length).setValues([snapshot.basicValues]);
  snapshot.basicFormulas.forEach(function(formula, index) {
    if (formula) snapshot.basicSheet.getRange(snapshot.basicRow, index + 1).setFormula(formula);
  });
  Object.keys(snapshot.lastRows).forEach(function(name) {
    const sheet = ss.getSheetByName(name);
    const last = snapshot.lastRows[name];
    if (sheet && sheet.getLastRow() > last) {
      sheet.deleteRows(last + 1, sheet.getLastRow() - last);
    }
  });
}
