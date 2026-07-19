/**
 * 220_ワークベンチ基本情報保存.gs
 * スタナビ｜基本・情報源・照合取込／審査基本情報保存
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * 110_AI収集統合保存API.gsから基本・情報源・照合の保存に使用し、
 * 200_審査ワークベンチ接続API.gsから人間修正値の保存に使用します。
 */

/**
 * 旧呼出名を110の9領域統合保存へ転送する互換入口。
 *
 * @param {string} jsonText AI返却JSON文字列
 * @return {Object} 保存結果
 */
function importStanaviCollectionJson(jsonText) {
  return importStanaviCollectionJsonAll(jsonText);
}

function saveStanaviCollectionPayload_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = getStanaviWbImportSheets_(ss);
  const now = new Date();
  const startRows = captureStanaviWbImportStartRows_(sheets);
  const jobId = createStanaviWbImportId_(
    sheets.job,
    '入力案件ID',
    STANAVI_WB_IMPORT.PREFIXES.JOB
  );

  const studioRows = [];
  const sourceRows = [];
  const matchRows = [];
  const studioResults = [];
  const sourceMapByRecord = {};

  try {
    const studios = Array.isArray(payload.studios) ? payload.studios : [];

    studios.forEach(function(studio) {
      const recordId = createStanaviWbImportId_(
        sheets.basic,
        'WBレコードID',
        STANAVI_WB_IMPORT.PREFIXES.RECORD,
        studioRows.length
      );

      const sourceIdMap = {};
      const sources = Array.isArray(studio.sources) ? studio.sources : [];

      sources.forEach(function(source, sourceIndex) {
        const wbSourceId = createStanaviWbImportId_(
          sheets.source,
          'WB情報源ID',
          STANAVI_WB_IMPORT.PREFIXES.SOURCE,
          sourceRows.length
        );

        const aiSourceId = normalizeStanaviWbImportValue_(source.source_id);

        if (aiSourceId) {
          sourceIdMap[aiSourceId] = wbSourceId;
        }

        sourceRows.push(
          buildStanaviWbSourceRecord_(
            source,
            sourceIndex,
            wbSourceId,
            recordId,
            jobId,
            now
          )
        );
      });

      sourceMapByRecord[recordId] = sourceIdMap;

      const primarySourceId = resolveStanaviPrimarySourceId_(
        studio,
        sourceIdMap
      );

      studioRows.push(
        buildStanaviWbBasicRecord_(
          studio,
          recordId,
          jobId,
          primarySourceId,
          now,
          payload
        )
      );

      const conflictItems = Array.isArray(studio.conflicts)
        ? studio.conflicts
        : [];
      const reviewItems = Array.isArray(studio.review_items)
        ? studio.review_items
        : [];

      conflictItems.forEach(function(conflict) {
        const matchId = createStanaviWbImportId_(
          sheets.match,
          'WB照合ID',
          STANAVI_WB_IMPORT.PREFIXES.MATCH,
          matchRows.length
        );

        matchRows.push(
          buildStanaviWbConflictRecord_(
            conflict,
            matchId,
            recordId,
            jobId,
            sourceIdMap,
            now
          )
        );
      });

      reviewItems.forEach(function(reviewItem) {
        const matchId = createStanaviWbImportId_(
          sheets.match,
          'WB照合ID',
          STANAVI_WB_IMPORT.PREFIXES.MATCH,
          matchRows.length
        );

        matchRows.push(
          buildStanaviWbReviewRecord_(
            reviewItem,
            matchId,
            recordId,
            jobId,
            sourceIdMap,
            now
          )
        );
      });

      studioResults.push({
        recordId: recordId,
        studioName: getStanaviNestedValue_(
          studio,
          ['basic', 'studio_name', 'raw_value']
        ) || ''
      });
    });

    appendStanaviWbImportRecords_(sheets.basic, studioRows);
    appendStanaviWbImportRecords_(sheets.source, sourceRows);
    appendStanaviWbImportRecords_(sheets.match, matchRows);

    const jobRecord = buildStanaviWbJobRecord_(
      payload,
      jobId,
      now,
      studioRows.length,
      sourceRows.length,
      matchRows.length
    );

    appendStanaviWbImportRecords_(sheets.job, [jobRecord]);

    SpreadsheetApp.flush();

    return {
      ok: true,
      jobId: jobId,
      studioCount: studioRows.length,
      sourceCount: sourceRows.length,
      matchCount: matchRows.length,
      studios: studioResults,
      message:
        '入力案件 ' +
        jobId +
        ' として ' +
        studioRows.length +
        '件を保管しました。'
    };

  } catch (error) {
    rollbackStanaviWbImportRows_(sheets, startRows);
    SpreadsheetApp.flush();

    throw new Error(
      '保管処理を取り消しました。原因: ' + error.message
    );
  }
}

function getStanaviWbImportSheets_(ss) {
  const result = {
    job: ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.JOB),
    basic: ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.BASIC),
    source: ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.SOURCE),
    match: ss.getSheetByName(STANAVI_WB_IMPORT.SHEETS.MATCH)
  };

  Object.keys(result).forEach(function(key) {
    if (!result[key]) {
      throw new Error(
        '保管庫シートが見つかりません: ' +
        STANAVI_WB_IMPORT.SHEETS[key.toUpperCase()]
      );
    }
  });

  return result;
}

function captureStanaviWbImportStartRows_(sheets) {
  return {
    job: sheets.job.getLastRow(),
    basic: sheets.basic.getLastRow(),
    source: sheets.source.getLastRow(),
    match: sheets.match.getLastRow()
  };
}

function rollbackStanaviWbImportRows_(sheets, startRows) {
  Object.keys(startRows).forEach(function(key) {
    const sheet = sheets[key];
    const startLastRow = startRows[key];
    const currentLastRow = sheet.getLastRow();

    if (currentLastRow > startLastRow) {
      sheet.deleteRows(
        startLastRow + 1,
        currentLastRow - startLastRow
      );
    }
  });
}

function buildStanaviWbJobRecord_(
  payload,
  jobId,
  now,
  studioCount,
  sourceCount,
  matchCount
) {
  const job = payload.job || {};
  const summary = payload.summary || {};
  const hasMore = summary.has_more === true;

  return {
    '入力案件ID': jobId,
    '入力経路': 'AI収集',
    '入力種別': mapStanaviInputType_(
      job.collection_type || '新規収集'
    ),
    '指定エリア': valueOrBlankStanaviWbImport_(job.target_area),
    '指定都道府県': extractStanaviPrefecture_(
      valueOrBlankStanaviWbImport_(job.target_area)
    ),
    '指定市区町村': extractStanaviMunicipality_(
      valueOrBlankStanaviWbImport_(job.target_area)
    ),
    '依頼件数上限': numberOrBlankStanaviWbImport_(
      job.requested_limit
    ),
    'スキーマバージョン': payload.schema_version,
    'プロンプトバージョン': 'STANAVI_COLLECTION_PROMPT_1.0',
    '開始日時': '',
    '完了日時': now,
    '案件状態': payload.status === 'PARTIAL' ? 'JE' : 'J6',
    '発見件数': numberOrZeroStanaviWbImport_(
      summary.discovered_count
    ),
    '受入件数': studioCount,
    '除外件数': Array.isArray(payload.excluded_candidates)
      ? payload.excluded_candidates.length
      : numberOrZeroStanaviWbImport_(summary.excluded_count),
    '要確認件数': countStanaviReviewRequired_(payload.studios),
    'エラー件数': Array.isArray(payload.errors)
      ? payload.errors.length
      : numberOrZeroStanaviWbImport_(summary.error_count),
    '続き有無': hasMore ? 'TRUE' : 'FALSE',
    '続き情報': stringifyStanaviCellValue_(
      summary.continuation_context
    ),
    '実行主体': 'GAS',
    '処理メッセージ':
      '基本 ' +
      studioCount +
      '件／情報源 ' +
      sourceCount +
      '件／照合 ' +
      matchCount +
      '件',
    '作成日時': now,
    '最終更新日時': now,
    'レコード状態': '有効'
  };
}

function buildStanaviWbBasicRecord_(
  studio,
  recordId,
  jobId,
  primarySourceId,
  now,
  payload
) {
  const basic = studio.basic || {};
  const studioName = basic.studio_name || {};
  const address = basic.address || {};
  const prefecture = basic.prefecture || {};
  const municipality = basic.municipality || {};
  const hours = basic.regular_business_hours || {};
  const reviewItems = Array.isArray(studio.review_items)
    ? studio.review_items
    : [];
  const conflicts = Array.isArray(studio.conflicts)
    ? studio.conflicts
    : [];

  return {
    'WBレコードID': recordId,
    '入力案件ID': jobId,
    '既存スタジオID': valueOrBlankStanaviWbImport_(
      studio.existing_studio_id
    ),
    '入力経路': 'AI収集',
    '入力種別': mapStanaviInputType_(
      getStanaviNestedValue_(payload, ['job', 'collection_type']) ||
      '新規収集'
    ),
    'WB状態': '審査待',
    '収集状態':
      payload.status === 'PARTIAL' ? '収集不完全' : '収集完了',
    '対象判定': mapStanaviTargetStatus_(studio.target_status),
    '箱単位判定': mapStanaviUnitStatus_(studio.unit_status),
    '対象一致状態': mapStanaviMatchStatus_(
      studio.subject_match_status
    ),
    'エリア一致状態': mapStanaviAreaStatus_(
      studio.area_match_status
    ),
    '公式サイト確認状態': mapStanaviOfficialSiteStatus_(
      studio.official_site_status
    ),
    '重複判定': mapStanaviDuplicateStatus_(
      studio.duplicate_status
    ),
    '人間確認要否':
      studio.requires_human_review === true ||
      reviewItems.length > 0 ||
      conflicts.length > 0
        ? '必要'
        : '不要',
    '優先確認度': getStanaviReviewPriority_(reviewItems),
    'スタジオ名取得値': valueOrBlankStanaviWbImport_(
      studioName.raw_value
    ),
    'スタジオ名公式表記': valueOrBlankStanaviWbImport_(
      studioName.official_text
    ),
    'スタジオ名正規化候補': valueOrBlankStanaviWbImport_(
      studioName.normalized_value
    ),
    '公式URL取得値': valueOrBlankStanaviWbImport_(
      basic.official_url
    ),
    '公式URL正規化候補': normalizeStanaviWbUrl_(
      basic.official_url
    ),
    '住所取得値': valueOrBlankStanaviWbImport_(
      address.raw_value
    ),
    '住所公式表記': valueOrBlankStanaviWbImport_(
      address.official_text
    ),
    '住所正規化候補': valueOrBlankStanaviWbImport_(
      address.normalized_value
    ),
    '都道府県取得値': valueOrBlankStanaviWbImport_(
      prefecture.raw_value
    ),
    '都道府県正規化候補': valueOrBlankStanaviWbImport_(
      prefecture.normalized_value
    ),
    '都道府県マスタ照合状態': normalizeStanaviMasterMatchStatus_(
      prefecture.master_match_status
    ),
    '市区町村取得値': valueOrBlankStanaviWbImport_(
      municipality.raw_value
    ),
    '市区町村正規化候補': valueOrBlankStanaviWbImport_(
      municipality.normalized_value
    ),
    '市区町村マスタ照合状態': normalizeStanaviMasterMatchStatus_(
      municipality.master_match_status
    ),
    '建物名取得値': valueOrBlankStanaviWbImport_(
      basic.building_name
    ),
    '階数取得値': valueOrBlankStanaviWbImport_(basic.floor),
    '棟・区画取得値': valueOrBlankStanaviWbImport_(basic.space_name),
    '通常営業時間取得値': valueOrBlankStanaviWbImport_(
      hours.raw_value
    ),
    '通常営業時間公式表記': valueOrBlankStanaviWbImport_(
      hours.official_text
    ),
    '通常営業時間正規化候補': stringifyStanaviCellValue_(
      hours.normalized_value
    ),
    '主取得元URL': valueOrBlankStanaviWbImport_(
      basic.official_url
    ),
    '主情報源ID': primarySourceId,
    '全体照合状態': getStanaviOverallMatchStatus_(studio),
    '不一致件数': conflicts.length,
    '未確認項目数': countStanaviUnconfirmedBasicFields_(studio),
    '要確認概要': buildStanaviReviewSummary_(reviewItems),
    'AI判定概要': [
      valueOrBlankStanaviWbImport_(studio.candidate_status),
      valueOrBlankStanaviWbImport_(studio.duplicate_status)
    ].filter(Boolean).join(' / '),
    '取得日': parseStanaviDateOrBlank_(
      getStanaviNestedValue_(payload, ['job', 'collection_date'])
    ),
    '保管日時': now,
    '最終更新日時': now,
    '最終更新主体': 'GAS',
    '最新更新ID': '',
    'レコード状態': '有効'
  };
}

/**
 * マスタ照合状態をWB_基本の標準値へそろえる。
 * AIが「確認済み」などの非標準値を返しても、
 * 実際のマスタ照合を行っていない段階では「一致」に昇格させず、
 * 人間または後続処理で確認できるよう「未確認」として保存する。
 */
function normalizeStanaviMasterMatchStatus_(value) {
  const normalized = String(value == null ? '' : value).trim();
  const allowedValues = [
    '一致',
    '同義語一致',
    '候補あり',
    '不一致',
    'マスタ未登録',
    '未確認',
    '要確認'
  ];

  return allowedValues.indexOf(normalized) >= 0
    ? normalized
    : '未確認';
}

function buildStanaviWbSourceRecord_(
  source,
  sourceIndex,
  sourceId,
  recordId,
  jobId,
  now
) {
  return {
    'WB情報源ID': sourceId,
    'WBレコードID': recordId,
    '入力案件ID': jobId,
    '対象項目': '',
    '情報源URL': valueOrBlankStanaviWbImport_(source.url),
    '正規化URL': normalizeStanaviWbUrl_(source.url),
    'ページタイトル': valueOrBlankStanaviWbImport_(
      source.page_title
    ),
    '情報源区分': mapStanaviSourceType_(source.source_type),
    '公式区分': mapStanaviOfficialStatus_(
      source.official_status
    ),
    '対象スタジオ名': valueOrBlankStanaviWbImport_(
      source.target_studio_name
    ),
    '対象一致状態': '未確認',
    '取得日': parseStanaviDateOrBlank_(source.retrieved_date),
    '確認状態': mapStanaviSourceConfirmationStatus_(
      source.confirmation_status
    ),
    'ページ更新日': '',
    '原文抜粋': valueOrBlankStanaviWbImport_(
      source.evidence_text
    ),
    '取得内容概要': valueOrBlankStanaviWbImport_(
      source.evidence_text
    ),
    '補足': valueOrBlankStanaviWbImport_(source.note),
    '表示順': sourceIndex + 1,
    '作成日時': now,
    '最終更新日時': now,
    'レコード状態': '有効'
  };
}

function buildStanaviWbConflictRecord_(
  conflict,
  matchId,
  recordId,
  jobId,
  sourceIdMap,
  now
) {
  return {
    'WB照合ID': matchId,
    'WBレコードID': recordId,
    '入力案件ID': jobId,
    '対象項目': valueOrBlankStanaviWbImport_(
      conflict.field_name
    ),
    '照合種別': '情報源間照合',
    '情報源A_ID': sourceIdMap[conflict.source_a_id] || '',
    '情報源A_値': stringifyStanaviCellValue_(
      conflict.source_a_value
    ),
    '情報源B_ID': sourceIdMap[conflict.source_b_id] || '',
    '情報源B_値': stringifyStanaviCellValue_(
      conflict.source_b_value
    ),
    '照合状態': mapStanaviMatchStatus_(
      conflict.conflict_status
    ),
    'AI採用候補': stringifyStanaviCellValue_(
      conflict.ai_preferred_value
    ),
    '採用候補理由': valueOrBlankStanaviWbImport_(
      conflict.preference_reason
    ),
    '人間確認要否':
      conflict.requires_human_review === false ? '不要' : '必要',
    '確認優先度': '高',
    '問題種別': '値不一致',
    '問題内容':
      stringifyStanaviCellValue_(conflict.source_a_value) +
      ' / ' +
      stringifyStanaviCellValue_(conflict.source_b_value),
    '推奨確認方法': '公式情報源を再確認',
    '人間確定結果': '',
    '人間確認メモ': '',
    '確認者': '',
    '確認日時': '',
    '作成日時': now,
    '最終更新日時': now,
    'レコード状態': '有効'
  };
}

function buildStanaviWbReviewRecord_(
  reviewItem,
  matchId,
  recordId,
  jobId,
  sourceIdMap,
  now
) {
  const relatedIds = Array.isArray(reviewItem.related_source_ids)
    ? reviewItem.related_source_ids
    : [];

  return {
    'WB照合ID': matchId,
    'WBレコードID': recordId,
    '入力案件ID': jobId,
    '対象項目': valueOrBlankStanaviWbImport_(
      reviewItem.field_name
    ),
    '照合種別': inferStanaviReviewMatchType_(reviewItem),
    '情報源A_ID': relatedIds[0]
      ? sourceIdMap[relatedIds[0]] || ''
      : '',
    '情報源A_値': '',
    '情報源B_ID': relatedIds[1]
      ? sourceIdMap[relatedIds[1]] || ''
      : '',
    '情報源B_値': '',
    '照合状態': '要再確認',
    'AI採用候補': '',
    '採用候補理由': '',
    '人間確認要否': '必要',
    '確認優先度': mapStanaviReviewPriority_(
      reviewItem.priority
    ),
    '問題種別': mapStanaviIssueType_(
      reviewItem.issue_type
    ),
    '問題内容': valueOrBlankStanaviWbImport_(
      reviewItem.issue_detail
    ),
    '推奨確認方法': valueOrBlankStanaviWbImport_(
      reviewItem.recommended_check
    ),
    '人間確定結果': '',
    '人間確認メモ': '',
    '確認者': '',
    '確認日時': '',
    '作成日時': now,
    '最終更新日時': now,
    'レコード状態': '有効'
  };
}

function appendStanaviWbImportRecords_(sheet, records) {
  if (!records.length) {
    return;
  }

  const headers = getStanaviWbImportHeaders_(sheet);
  const values = records.map(function(record) {
    return headers.map(function(header) {
      return record[header] !== undefined ? record[header] : '';
    });
  });

  sheet
    .getRange(sheet.getLastRow() + 1, 1, values.length, headers.length)
    .setValues(values);
}

function getStanaviWbImportHeaders_(sheet) {
  const lastColumn = sheet.getLastColumn();

  if (lastColumn < 1) {
    throw new Error(sheet.getName() + ' に見出しがありません。');
  }

  return sheet
    .getRange(STANAVI_WB_IMPORT.HEADER_ROW, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(function(value) {
      return String(value || '').trim();
    });
}

function createStanaviWbImportId_(
  sheet,
  headerName,
  prefix,
  reservedOffset
) {
  const offset = Number(reservedOffset || 0);
  const headers = getStanaviWbImportHeaders_(sheet);
  const columnIndex = headers.indexOf(headerName) + 1;

  if (!columnIndex) {
    throw new Error(
      sheet.getName() + ' に「' + headerName + '」列がありません。'
    );
  }

  const lastRow = sheet.getLastRow();
  let maximum = 0;

  if (lastRow >= STANAVI_WB_IMPORT.DATA_START_ROW) {
    const values = sheet
      .getRange(
        STANAVI_WB_IMPORT.DATA_START_ROW,
        columnIndex,
        lastRow - STANAVI_WB_IMPORT.DATA_START_ROW + 1,
        1
      )
      .getDisplayValues();

    values.forEach(function(row) {
      const value = String(row[0] || '').trim();
      const match = value.match(
        new RegExp('^' + prefix + '(\\d{6})$')
      );

      if (match) {
        maximum = Math.max(maximum, Number(match[1]));
      }
    });
  }

  return prefix + String(maximum + offset + 1).padStart(6, '0');
}

function resolveStanaviPrimarySourceId_(studio, sourceIdMap) {
  const officialUrl = getStanaviNestedValue_(
    studio,
    ['basic', 'official_url']
  );
  const sources = Array.isArray(studio.sources)
    ? studio.sources
    : [];

  for (let index = 0; index < sources.length; index++) {
    const source = sources[index];

    if (
      normalizeStanaviWbUrl_(source.url) ===
      normalizeStanaviWbUrl_(officialUrl)
    ) {
      return sourceIdMap[source.source_id] || '';
    }
  }

  if (sources.length > 0) {
    return sourceIdMap[sources[0].source_id] || '';
  }

  return '';
}

/** 審査ワークベンチから基本情報だけを保存する。 */
function saveStanaviReviewWorkbenchBasic_(sheet,recordId,input,now){
  const updates={
    'スタジオ名正規化候補':normalizeStanaviReviewBasicText_(input.studioName),
    '公式URL正規化候補':normalizeStanaviWbUrl_(input.officialUrl),
    '住所正規化候補':normalizeStanaviReviewBasicText_(input.address),
    '都道府県正規化候補':normalizeStanaviReviewBasicText_(input.prefecture),
    '市区町村正規化候補':normalizeStanaviReviewBasicText_(input.municipality),
    '建物名取得値':normalizeStanaviReviewBasicText_(input.buildingName),
    '階数取得値':normalizeStanaviReviewBasicText_(input.floor),
    '通常営業時間公式表記':normalizeStanaviReviewBasicText_(input.regularBusinessHours),
    '通常営業時間正規化候補':normalizeStanaviReviewBasicText_(input.regularBusinessHours),
    '広さ取得値':normalizeStanaviReviewBasicText_(input.sizeText),
    '広さ公式表記':normalizeStanaviReviewBasicText_(input.sizeText),
    '広さ数値候補':parseStanaviReviewBasicNumber_(input.sizeText),
    '天井高取得値':normalizeStanaviReviewBasicText_(input.ceilingText),
    '天井高公式表記':normalizeStanaviReviewBasicText_(input.ceilingText),
    '天井高数値候補':parseStanaviReviewBasicNumber_(input.ceilingText),
    '利用人数取得値':normalizeStanaviReviewBasicText_(input.capacityText),
    '利用人数公式表記':normalizeStanaviReviewBasicText_(input.capacityText),
    '利用人数上限候補':parseStanaviReviewBasicNumber_(input.capacityText),
    '最終更新日時':now
  };
  updateStanaviReviewBasicFieldsOnly_(sheet,recordId,updates);
}

function updateStanaviReviewBasicFieldsOnly_(sheet,recordId,updates){
  const headers=getStanaviWbImportHeaders_(sheet);
  const idColumn=headers.indexOf('WBレコードID')+1;
  if(!idColumn)throw new Error('WB_基本にWBレコードID列がありません。');
  const lastRow=sheet.getLastRow();
  if(lastRow<STANAVI_WB_READ_API.DATA_START_ROW)throw new Error('WB_基本に対象データがありません。');
  const ids=sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW,idColumn,lastRow-STANAVI_WB_READ_API.DATA_START_ROW+1,1).getDisplayValues();
  let targetRow=0;
  ids.some(function(row,index){if(String(row[0]||'').trim()===String(recordId||'').trim()){targetRow=STANAVI_WB_READ_API.DATA_START_ROW+index;return true;}return false;});
  if(!targetRow)throw new Error('WB_基本の対象レコードがありません: '+recordId);
  const targets=[];
  Object.keys(updates).forEach(function(header){
    const column=headers.indexOf(header)+1;
    if(!column)return;
    targets.push({
      header:header,
      range:sheet.getRange(targetRow,column),
      value:updates[header]===undefined?'':updates[header]
    });
  });
  targets.forEach(function(target){
    try{
      target.range.setValue(target.value);
    }catch(error){
      throw new Error(
        'WB_基本の入力規則で保存できません。シート: '+sheet.getName()+
        ' / 列: '+target.header+
        ' / 行: '+targetRow+
        ' / 値: '+String(target.value)+
        ' / 原因: '+error.message
      );
    }
  });
}

function normalizeStanaviReviewBasicText_(value){return value==null?'':String(value).trim();}
function parseStanaviReviewBasicNumber_(value){
  const text=normalizeStanaviReviewBasicText_(value).normalize('NFKC').replace(/,/g,'');
  if(!text)return '';
  const match=text.match(/-?\d+(?:\.\d+)?/);
  return match?Number(match[0]):'';
}
