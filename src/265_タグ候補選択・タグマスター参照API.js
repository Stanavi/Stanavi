/**
 * ================================================================
 * 265_タグ候補選択・タグマスター参照API.gs
 * スタナビ｜審査ワークベンチ タグ選択試用版
 *
 * 役割：
 * - 独立したタグマスターの検索
 * - WB_タグ候補の採用・保留・不採用状態の保存
 * - タグマスターから追加した候補の追記
 *
 * 変更しないもの：
 * - 公開DB
 * - カード反映
 * - 検索ロジック
 * - 既存のシート列構造
 * ================================================================
 */

const STANAVI_REVIEW_TAG_MASTER = Object.freeze({
  SPREADSHEET_ID: 'REPLACE_WITH_TAG_MASTER_SPREADSHEET_ID',
  MASTER_SHEET: '01_タグマスター',
  SYNONYM_SHEET: '02_同義語',
  HEADER_ROW: 5,
  DATA_START_ROW: 6,
  SEARCHABLE_STATES: ['登録済み', '照合前']
});

/**
 * タグマスターを検索する。
 * 「保管」「停止」「統合済み」は通常候補に出さない。
 * 照合完了前の試用を可能にするため「照合前」は表示するが、
 * 画面へ状態を返して登録済みタグと区別する。
 */
function searchStanaviReviewTagMaster(query, limit) {
  const rawQuery = String(query == null ? '' : query).trim();
  const normalizedQuery = normalizeStanaviReviewTagToken_(rawQuery);
  const maxResults = Math.min(Math.max(Number(limit) || 12, 1), 30);

  if (!normalizedQuery) {
    return {
      ok: true,
      query: '',
      results: [],
      message: '検索語を入力してください。'
    };
  }

  const masterSpreadsheet = SpreadsheetApp.openById(
    STANAVI_REVIEW_TAG_MASTER.SPREADSHEET_ID
  );
  const masterSheet = masterSpreadsheet.getSheetByName(
    STANAVI_REVIEW_TAG_MASTER.MASTER_SHEET
  );

  if (!masterSheet) {
    throw new Error('タグマスターの「01_タグマスター」が見つかりません。');
  }

  const masterRows = readStanaviReviewTagMasterRows_(masterSheet);
  const synonymsByStandardName = readStanaviReviewTagSynonyms_(
    masterSpreadsheet
  );

  const results = masterRows
    .filter(function(row) {
      return STANAVI_REVIEW_TAG_MASTER.SEARCHABLE_STATES.indexOf(
        String(row['状態'] || '').trim()
      ) !== -1;
    })
    .map(function(row) {
      const standardName = String(row['標準タグ名'] || '').trim();
      const aliases = synonymsByStandardName[standardName] || [];
      const searchableValues = [standardName].concat(aliases);
      let score = 99;

      searchableValues.forEach(function(value) {
        const normalizedValue = normalizeStanaviReviewTagToken_(value);
        if (normalizedValue === normalizedQuery) {
          score = Math.min(score, 0);
        } else if (normalizedValue.indexOf(normalizedQuery) === 0) {
          score = Math.min(score, 1);
        } else if (normalizedValue.indexOf(normalizedQuery) !== -1) {
          score = Math.min(score, 2);
        }
      });

      return {
        matched: score < 99,
        score: score,
        candidateManagementId: String(row['候補管理ID'] || '').trim(),
        tagId: String(row['タグID'] || '').trim(),
        standardName: standardName,
        category: String(row['内部分類'] || '').trim(),
        masterState: String(row['状態'] || '').trim(),
        autoSource: String(row['自動生成元'] || '').trim(),
        aliases: aliases
      };
    })
    .filter(function(item) {
      return item.matched && item.standardName;
    })
    .sort(function(a, b) {
      if (a.score !== b.score) return a.score - b.score;
      if (a.masterState !== b.masterState) {
        return a.masterState === '登録済み' ? -1 : 1;
      }
      return a.standardName.localeCompare(b.standardName, 'ja');
    })
    .slice(0, maxResults)
    .map(function(item) {
      delete item.matched;
      delete item.score;
      return item;
    });

  return {
    ok: true,
    query: rawQuery,
    results: results,
    message: results.length
      ? results.length + '件見つかりました。'
      : 'タグマスターに一致する候補がありません。'
  };
}

function readStanaviReviewTagMasterRows_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (
    lastRow < STANAVI_REVIEW_TAG_MASTER.DATA_START_ROW ||
    lastColumn < 1
  ) {
    return [];
  }

  const headers = sheet.getRange(
    STANAVI_REVIEW_TAG_MASTER.HEADER_ROW,
    1,
    1,
    lastColumn
  ).getDisplayValues()[0].map(function(value) {
    return String(value || '').trim();
  });

  const values = sheet.getRange(
    STANAVI_REVIEW_TAG_MASTER.DATA_START_ROW,
    1,
    lastRow - STANAVI_REVIEW_TAG_MASTER.DATA_START_ROW + 1,
    lastColumn
  ).getDisplayValues();

  return values.map(function(row) {
    const result = {};
    headers.forEach(function(header, index) {
      if (header) result[header] = row[index];
    });
    return result;
  });
}

function readStanaviReviewTagSynonyms_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(
    STANAVI_REVIEW_TAG_MASTER.SYNONYM_SHEET
  );
  const result = {};

  if (!sheet) return result;

  readStanaviReviewTagMasterRows_(sheet).forEach(function(row) {
    const state = String(row['状態'] || '').trim();
    const standardName = String(row['標準タグ名'] || '').trim();
    const synonym = String(row['同義語・表記揺れ'] || '').trim();

    if (state !== '有効' || !standardName || !synonym) return;
    if (!result[standardName]) result[standardName] = [];
    result[standardName].push(synonym);
  });

  return result;
}

function normalizeStanaviReviewTagToken_(value) {
  return String(value == null ? '' : value)
    .normalize('NFKC')
    .toLocaleLowerCase('ja')
    .replace(/[\s\-‐‑‒–—―・･_\/／]+/g, '');
}

/**
 * 画面で扱ったタグだけを、既存行はID単位で更新し、新規分は追記する。
 * 既存のAI取得語・根拠等は、画面から空値が送られた場合も保持する。
 */
function saveStanaviReviewWorkbenchTagSelections_(
  ss,
  recordId,
  inputCaseId,
  selections,
  now
) {
  const inputRows = Array.isArray(selections) ? selections : [];
  if (!inputRows.length) return { updated: 0, appended: 0 };

  const sheet = ss.getSheetByName(STANAVI_WB_EXPANSION.SHEETS.TAG);
  if (!sheet) throw new Error('WB_タグ候補シートが見つかりません。');

  const headers = getStanaviWbImportHeaders_(sheet);
  const required = [
    'WBタグ候補ID', 'WBレコードID', '入力案件ID', '候補種別',
    'AI取得語', '正規化候補語', '候補タグID', '候補標準タグ名',
    '候補理由', '公式根拠', '辞書照合状態', '採用状態',
    '人間確認要否', '確認者', '確認日時', '作成日時',
    '最終更新日時', 'レコード状態'
  ];

  required.forEach(function(header) {
    if (headers.indexOf(header) === -1) {
      throw new Error('WB_タグ候補に必要な列がありません: ' + header);
    }
  });

  const width = headers.length;
  const lastRow = sheet.getLastRow();
  const count = Math.max(
    lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );
  const values = count
    ? sheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        1,
        count,
        width
      ).getValues()
    : [];

  const existingById = {};
  values.forEach(function(row, index) {
    const object = {};
    headers.forEach(function(header, column) {
      object[header] = row[column];
    });

    if (
      String(object['WBレコードID'] || '').trim() === recordId &&
      String(object['WBタグ候補ID'] || '').trim()
    ) {
      existingById[String(object['WBタグ候補ID']).trim()] = {
        rowNumber: STANAVI_WB_READ_API.DATA_START_ROW + index,
        object: object
      };
    }
  });

  const allowedStates = ['未確認', '採用', '保留', '不採用', '新タグ検討'];
  const allowedTypes = ['特徴', '利用目的', '設備', 'テイスト', 'その他'];
  const allowedMatches = ['一致', '同義語一致', '候補あり', '一致なし', '未確認'];
  const seenIds = {};
  let updated = 0;
  let appended = 0;
  let appendRow = Math.max(
    sheet.getLastRow() + 1,
    STANAVI_WB_READ_API.DATA_START_ROW
  );

  inputRows.forEach(function(raw) {
    const input = raw || {};
    const existingId = String(input.wbTagCandidateId || '').trim();

    if (existingId && seenIds[existingId]) {
      throw new Error('同じWBタグ候補IDが重複しています: ' + existingId);
    }
    if (existingId) seenIds[existingId] = true;

    const existing = existingId ? existingById[existingId] : null;
    if (existingId && !existing) {
      throw new Error('対象のWBタグ候補IDが見つかりません: ' + existingId);
    }

    const record = existing
      ? Object.assign({}, existing.object)
      : {};
    const state = allowedStates.indexOf(String(input.adoptionState || '')) !== -1
      ? String(input.adoptionState)
      : '未確認';
    const standardName = String(input.candidateStandardTagName || '').trim();

    if (!standardName) throw new Error('候補標準タグ名が空です。');

    Object.assign(record, {
      'WBタグ候補ID': existingId || createStanaviReviewTagSelectionId_(),
      'WBレコードID': recordId,
      '入力案件ID': inputCaseId,
      '候補種別': allowedTypes.indexOf(String(input.candidateType || '')) !== -1
        ? String(input.candidateType)
        : String(record['候補種別'] || 'その他'),
      'AI取得語': keepStanaviReviewTagValue_(input.aiTerm, record['AI取得語']),
      '正規化候補語': keepStanaviReviewTagValue_(
        input.normalizedTerm,
        record['正規化候補語'] || standardName
      ),
      '候補タグID': keepStanaviReviewTagValue_(input.candidateTagId, record['候補タグID']),
      '候補標準タグ名': standardName,
      '候補理由': keepStanaviReviewTagValue_(input.reason, record['候補理由']),
      '公式根拠': keepStanaviReviewTagValue_(input.officialBasis, record['公式根拠']),
      '辞書照合状態': allowedMatches.indexOf(String(input.dictionaryMatchState || '')) !== -1
        ? String(input.dictionaryMatchState)
        : String(record['辞書照合状態'] || '未確認'),
      '採用状態': state,
      '人間確認要否': state === '採用' || state === '不採用' ? '不要' : '必要',
      '確認者': keepStanaviReviewTagValue_(input.reviewer, record['確認者']),
      '確認日時': normalizeStanaviReviewTagDate_(input.reviewedAt) || record['確認日時'] || '',
      '作成日時': record['作成日時'] || now,
      '最終更新日時': now,
      'レコード状態': '有効'
    });

    const output = headers.map(function(header) {
      return record[header] === undefined ? '' : record[header];
    });

    if (existing) {
      sheet.getRange(existing.rowNumber, 1, 1, width).setValues([output]);
      updated += 1;
    } else {
      if (sheet.getMaxRows() < appendRow) {
        sheet.insertRowsAfter(sheet.getMaxRows(), appendRow - sheet.getMaxRows());
      }
      sheet.getRange(appendRow++, 1, 1, width).setValues([output]);
      appended += 1;
    }
  });

  return { updated: updated, appended: appended };
}

function keepStanaviReviewTagValue_(newValue, oldValue) {
  const normalized = String(newValue == null ? '' : newValue).trim();
  return normalized || oldValue || '';
}

function normalizeStanaviReviewTagDate_(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  return isNaN(date.getTime()) ? '' : date;
}

function createStanaviReviewTagSelectionId_() {
  return 'WBT-' + Utilities.getUuid()
    .replace(/-/g, '')
    .substring(0, 20)
    .toUpperCase();
}
