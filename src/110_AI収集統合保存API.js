/**
 * 110_AI収集統合保存API.gs
 * スタナビ｜AI収集 統合保存API
 *
 * 役割：AI返却JSONを、保管庫9領域へ1案件として保存する。
 * 呼出元：121_AI収集画面.html
 * 保存処理：220（基本・情報源・照合）/ 230（アクセス）/
 *           130（料金・計測・設備）/ 本ファイル（タグ・条件・補足）
 */

function importStanaviCollectionJsonAll(jsonText) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) {
    throw new Error('AI収集保存が他の処理で使用中です。少し待ってから再実行してください。');
  }

  let jobId = '';

  try {
    const payload = parseStanaviCollectionJson_(jsonText);
    const validation = validateStanaviCollectionPayload_(payload);
    if (!validation.ok) {
      throw new Error('JSON検証に失敗しました。\n' + validation.errors.join('\n'));
    }

    const duplicateResult = filterStanaviCollectionDuplicates_(payload);
    const acceptedPayload = duplicateResult.payload;

    if (!acceptedPayload.studios.length) {
      return {
        ok: true,
        saved: false,
        studioCount: 0,
        excludedCount: duplicateResult.excluded.length,
        warnings: (validation.warnings || []).concat([
          '重複照合後に保存対象となる新規候補がありません。'
        ]),
        excludedCandidates: duplicateResult.excluded
      };
    }

    const baseResult = saveStanaviCollectionPayload_(acceptedPayload);
    jobId = baseResult.jobId;

    const accessCount = saveStanaviAccessRows_(acceptedPayload, baseResult);
    const detailResult = saveStanaviDetailInfo_(acceptedPayload, baseResult);
    const otherResult = saveStanaviCollectionOtherRows_(acceptedPayload, baseResult);

    SpreadsheetApp.flush();

    assertStanaviCollectionSavedCounts_(jobId, {
      job: 1,
      basic: baseResult.studioCount,
      source: baseResult.sourceCount,
      match: baseResult.matchCount,
      access: accessCount,
      price: detailResult.priceCount,
      tag: otherResult.tagCount,
      condition: otherResult.conditionCount,
      note: otherResult.noteCount
    });

    return {
      ok: true,
      saved: true,
      jobId: jobId,
      studioCount: baseResult.studioCount,
      sourceCount: baseResult.sourceCount,
      matchCount: baseResult.matchCount,
      accessCount: accessCount,
      priceCount: detailResult.priceCount,
      measurementCount: detailResult.measurementCount,
      equipmentCount: detailResult.equipmentCount,
      tagCount: otherResult.tagCount,
      conditionCount: otherResult.conditionCount,
      noteCount: otherResult.noteCount,
      studios: baseResult.studios,
      excludedCount: duplicateResult.excluded.length,
      excludedCandidates: duplicateResult.excluded,
      warnings: validation.warnings || [],
      message: '入力案件 ' + jobId + ' として、保管庫9領域へ保存しました。'
    };
  } catch (error) {
    if (jobId) {
      rollbackStanaviCollectionAllByJobId_(jobId);
      SpreadsheetApp.flush();
    }
    throw new Error('AI収集の統合保存を取り消しました。原因: ' + error.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 保存済みWBレコードとの一次照合。
 * 同一URLだけでは除外せず、名称・住所・利用区画を組み合わせて1箱単位で照合する。
 */
function filterStanaviCollectionDuplicates_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(STANAVI_WB_READ_API.SHEETS.BASIC);
  if (!sheet) throw new Error('WB_基本シートが見つかりません。');

  const existingRows = readStanaviWbRows_(STANAVI_WB_READ_API.SHEETS.BASIC)
    .filter(function(row) {
      return !isStanaviWbExcludedState_(String(row['レコード状態'] || '').trim());
    });

  const urlMap = {};
  const identitySet = {};
  existingRows.forEach(function(row) {
    const url = normalizeStanaviWbUrl_(row['公式URL正規化候補'] || row['公式URL取得値']);
    const name = normalizeStanaviCollectionDuplicateText_(row['スタジオ名正規化候補'] || row['スタジオ名取得値']);
    const address = normalizeStanaviCollectionDuplicateText_(row['住所正規化候補'] || row['住所取得値']);
    const space = normalizeStanaviCollectionDuplicateText_([
      row['建物名取得値'], row['階数取得値'], row['棟・区画取得値']
    ].filter(Boolean).join(' '));
    const entry = {
      recordId: row['WBレコードID'] || '',
      name: name,
      address: address,
      space: space
    };
    if (url) {
      if (!urlMap[url]) urlMap[url] = [];
      urlMap[url].push(entry);
    }
    if (name && address) {
      identitySet[name + '|' + address + '|' + space] = row['WBレコードID'] || '';
    }
  });

  const accepted = [];
  const excluded = [];

  (Array.isArray(payload.studios) ? payload.studios : []).forEach(function(studio) {
    const basic = studio && studio.basic ? studio.basic : {};
    const url = normalizeStanaviWbUrl_(basic.official_url);
    const name = normalizeStanaviCollectionDuplicateText_(getStanaviNestedValue_(studio, ['basic', 'studio_name', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'studio_name', 'raw_value']));
    const address = normalizeStanaviCollectionDuplicateText_(getStanaviNestedValue_(studio, ['basic', 'address', 'normalized_value']) || getStanaviNestedValue_(studio, ['basic', 'address', 'raw_value']));
    const space = normalizeStanaviCollectionDuplicateText_([
      basic.building_name, basic.floor, basic.space_name
    ].filter(Boolean).join(' '));
    const identityKey = name + '|' + address + '|' + space;
    let matchRecordId = name && address && identitySet[identityKey]
      ? identitySet[identityKey]
      : '';

    if (!matchRecordId && url && urlMap[url]) {
      const urlMatch = urlMap[url].filter(function(entry) {
        return isStanaviCollectionSameBox_(
          { url: url, name: name, address: address, space: space },
          { url: url, name: entry.name, address: entry.address, space: entry.space }
        );
      })[0];
      matchRecordId = urlMatch ? urlMatch.recordId : '';
    }

    if (matchRecordId) {
      excluded.push({
        candidateId: studio.candidate_id || '',
        studioName: getStanaviNestedValue_(studio, ['basic', 'studio_name', 'raw_value']) || '',
        officialUrl: basic.official_url || '',
        reason: '保管庫内の既存WBレコードと一致',
        matchedRecordId: matchRecordId
      });
      return;
    }

    accepted.push(studio);

    // 同じAI返却内の完全重複も検出する。ただし同一URLの別区画は残す。
    const acceptedEntry = {
      recordId: '入力内:' + String(studio.candidate_id || ''),
      name: name,
      address: address,
      space: space
    };
    if (url) {
      if (!urlMap[url]) urlMap[url] = [];
      urlMap[url].push(acceptedEntry);
    }
    if (name && address) {
      identitySet[identityKey] = acceptedEntry.recordId;
    }
  });

  const nextPayload = JSON.parse(JSON.stringify(payload));
  nextPayload.studios = accepted;
  nextPayload.summary = nextPayload.summary || {};
  nextPayload.summary.returned_count = accepted.length;
  nextPayload.summary.excluded_count = numberOrZeroStanaviWbImport_(nextPayload.summary.excluded_count) + excluded.length;
  nextPayload.excluded_candidates = (Array.isArray(nextPayload.excluded_candidates) ? nextPayload.excluded_candidates : []).concat(excluded);

  return { payload: nextPayload, excluded: excluded };
}

function normalizeStanaviCollectionDuplicateText_(value) {
  return String(value == null ? '' : value)
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s　\-‐‑‒–—―_・.。()（）\[\]【】]/g, '')
    .trim();
}

/** 同一URLを共有する別区画を落とさず、同じ1箱だけを一致とする。 */
function isStanaviCollectionSameBox_(left, right) {
  const a = left || {};
  const b = right || {};
  const sameName = !!a.name && !!b.name && a.name === b.name;
  const sameAddress = !!a.address && !!b.address && a.address === b.address;
  const sameSpace = !!a.space && !!b.space && a.space === b.space;
  const bothSpaceBlank = !a.space && !b.space;

  if (sameName && sameAddress && (sameSpace || bothSpaceBlank)) return true;
  if (a.url && b.url && a.url === b.url) {
    return sameSpace || (sameName && bothSpaceBlank);
  }
  return false;
}

function saveStanaviCollectionOtherRows_(payload, baseResult) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tagSheet = ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.TAG);
  const conditionSheet = ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.CONDITION);
  const noteSheet = ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.NOTE);
  if (!tagSheet || !conditionSheet || !noteSheet) {
    throw new Error('タグ候補・利用条件・補足注意のいずれかのシートが見つかりません。');
  }

  const tagRows = [];
  const conditionRows = [];
  const noteRows = [];
  const now = new Date();
  const studios = Array.isArray(payload.studios) ? payload.studios : [];

  studios.forEach(function(studio, index) {
    const recordId = String(baseResult.studios[index].recordId || '').trim();
    const jobId = baseResult.jobId;
    const tags = (Array.isArray(studio.tag_candidates) ? studio.tag_candidates : []).concat(
      (Array.isArray(studio.purpose_candidates) ? studio.purpose_candidates : []).map(function(item) {
        const copy = Object.assign({}, item || {});
        copy.tag_type = '利用目的';
        copy.tag_name = copy.tag_name || copy.purpose_name || '';
        return copy;
      })
    );

    tags.forEach(function(item, itemIndex) {
      tagRows.push({
        'WBタグ候補ID': createStanaviWbImportId_(tagSheet, 'WBタグ候補ID', 'WBT', tagRows.length),
        'WBレコードID': recordId,
        '入力案件ID': jobId,
        '候補種別': mapStanaviCollectionTagType_(item.tag_type),
        'AI取得語': valueOrBlankStanaviWbImport_(item.tag_name),
        '正規化候補語': valueOrBlankStanaviWbImport_(item.normalized_value || item.tag_name),
        '候補タグID': '',
        '候補標準タグ名': '',
        '候補理由': valueOrBlankStanaviWbImport_(item.reason),
        '公式根拠': valueOrBlankStanaviWbImport_(item.official_evidence),
        '辞書照合状態': '未確認', '採用状態': '未確認', '人間確認要否': '必要',
        '確認者': '', '確認日時': '', '作成日時': now, '最終更新日時': now, 'レコード状態': '有効'
      });
    });

    (Array.isArray(studio.conditions) ? studio.conditions : []).forEach(function(item, itemIndex) {
      conditionRows.push({
        'WB条件ID': createStanaviWbImportId_(conditionSheet, 'WB条件ID', 'WBC', conditionRows.length),
        'WBレコードID': recordId, '入力案件ID': jobId, '既存条件ID': '', '対象項目': '', '対象利用目的': '', '対象料金区分': '',
        '条件種別': mapStanaviCollectionConditionType_(item.condition_type),
        '条件内容取得値': valueOrBlankStanaviWbImport_(item.raw_value),
        '条件内容確定候補': '', '公開候補': '未確認', 'カード判定候補': '未確認', '確認状態': '未確認', '人間確認要否': '必要',
        '作成日時': now, '最終更新日時': now, 'レコード状態': '有効'
      });
    });

    (Array.isArray(studio.notes) ? studio.notes : []).forEach(function(item, itemIndex) {
      noteRows.push({
        'WB情報ID': createStanaviWbImportId_(noteSheet, 'WB情報ID', 'WBN', noteRows.length),
        'WBレコードID': recordId, '入力案件ID': jobId, '既存情報ID': '',
        '情報区分': mapStanaviCollectionNoteType_(item.note_type), '対象項目': '',
        '内容取得値': valueOrBlankStanaviWbImport_(item.raw_value), '内容確定候補': '', '公開候補': '未確認', '検索利用候補': '未確認',
        '確認状態': '未確認', '人間確認要否': '必要', '作成日時': now, '最終更新日時': now, 'レコード状態': '有効'
      });
    });
  });

  appendStanaviWbImportRecords_(tagSheet, tagRows);
  appendStanaviWbImportRecords_(conditionSheet, conditionRows);
  appendStanaviWbImportRecords_(noteSheet, noteRows);
  return { tagCount: tagRows.length, conditionCount: conditionRows.length, noteCount: noteRows.length };
}

function mapStanaviCollectionTagType_(value) {
  return ['特徴', '利用目的', '設備', 'テイスト'].indexOf(String(value || '').trim()) >= 0 ? String(value).trim() : 'その他';
}
function mapStanaviCollectionConditionType_(value) {
  const allowed = ['要予約', '別料金', '利用制限', '時間制限', '人数制限', '曜日条件', '撮影内容制限'];
  return allowed.indexOf(String(value || '').trim()) >= 0 ? String(value).trim() : 'その他';
}
function mapStanaviCollectionNoteType_(value) {
  const allowed = ['公開補足', '公開注意', '収集注意', '審査注意', '再調査メモ'];
  return allowed.indexOf(String(value || '').trim()) >= 0 ? String(value).trim() : 'その他';
}

function assertStanaviCollectionSavedCounts_(jobId, expected) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = {
    job: STANAVI_WB_IMPORT.SHEETS.JOB,
    basic: STANAVI_WB_IMPORT.SHEETS.BASIC,
    source: STANAVI_WB_IMPORT.SHEETS.SOURCE,
    match: STANAVI_WB_IMPORT.SHEETS.MATCH,
    access: STANAVI_WB_EXPANSION.SHEETS.ACCESS,
    price: STANAVI_WB_EXPANSION.SHEETS.PRICE,
    tag: STANAVI_WB_EXPANSION.SHEETS.TAG,
    condition: STANAVI_WB_EXPANSION.SHEETS.CONDITION,
    note: STANAVI_WB_EXPANSION.SHEETS.NOTE
  };

  Object.keys(sheets).forEach(function(key) {
    const sheet = ss.getSheetByName(sheets[key]);
    if (!sheet) throw new Error('保存件数確認対象のシートがありません: ' + sheets[key]);
    const headers = getStanaviWbImportHeaders_(sheet);
    const jobColumn = headers.indexOf('入力案件ID') + 1;
    if (!jobColumn) throw new Error(sheets[key] + 'に入力案件ID列がありません。');
    const lastRow = sheet.getLastRow();
    const actual = lastRow < STANAVI_WB_IMPORT.DATA_START_ROW
      ? 0
      : sheet.getRange(
          STANAVI_WB_IMPORT.DATA_START_ROW,
          jobColumn,
          lastRow - STANAVI_WB_IMPORT.DATA_START_ROW + 1,
          1
        ).getDisplayValues().filter(function(row) {
          return String(row[0] || '').trim() === String(jobId || '').trim();
        }).length;

    if (actual !== Number(expected[key] || 0)) {
      throw new Error(
        sheets[key] + 'の保存件数が一致しません。予定 ' +
        Number(expected[key] || 0) + '件／保存 ' + actual + '件'
      );
    }
  });
}

function rollbackStanaviCollectionAllByJobId_(jobId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [
    STANAVI_WB_IMPORT.SHEETS.JOB, STANAVI_WB_IMPORT.SHEETS.BASIC,
    STANAVI_WB_IMPORT.SHEETS.SOURCE, STANAVI_WB_IMPORT.SHEETS.MATCH,
    STANAVI_WB_EXPANSION.SHEETS.ACCESS, STANAVI_WB_EXPANSION.SHEETS.PRICE,
    STANAVI_WB_EXPANSION.SHEETS.TAG, STANAVI_WB_EXPANSION.SHEETS.CONDITION,
    STANAVI_WB_EXPANSION.SHEETS.NOTE
  ].forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    const headers = getStanaviWbImportHeaders_(sheet);
    const jobColumn = headers.indexOf('入力案件ID') + 1;
    if (!jobColumn || sheet.getLastRow() < STANAVI_WB_IMPORT.DATA_START_ROW) return;
    const values = sheet.getRange(STANAVI_WB_IMPORT.DATA_START_ROW, jobColumn, sheet.getLastRow() - STANAVI_WB_IMPORT.DATA_START_ROW + 1, 1).getValues();
    for (let index = values.length - 1; index >= 0; index--) {
      if (String(values[index][0] || '').trim() === String(jobId)) {
        sheet.deleteRow(STANAVI_WB_IMPORT.DATA_START_ROW + index);
      }
    }
  });
}
