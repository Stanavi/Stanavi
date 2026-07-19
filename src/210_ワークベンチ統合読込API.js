/**
 * スタナビ｜WB統合読込API
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * このファイル単独ではなく、100～190の一式で使用してください。
 */

/**
 * 新ワークベンチ用の件数概要。
 *
 * HTML側の初期表示前に利用できる。
 */
function getStanaviWorkbenchRepositorySummary() {
  const basicRows = readStanaviWbRows_(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );

  const records = filterStanaviWbBasicRecords_(basicRows);

  return {
    ok: true,
    total: records.length,
    alertSummary: getStanaviWbAlertSummary_(),
    message: records.length
      ? ''
      : 'WB_基本に読込可能なデータがありません。'
  };
}

/**
 * 1件分の統合読込API。
 *
 * indexOrRecordId:
 * - 数値または数値文字列：WB_基本上の表示番号
 * - WBレコードID：対象IDを直接指定
 *
 * 返却領域：
 * - basic
 * - access
 * - prices
 * - tagCandidates
 * - conditions
 * - notes
 * - sources
 * - matches
 * - alerts
 */
function getStanaviWorkbenchRepositoryRecord(indexOrRecordId) {
  const basicRows = readStanaviWbRows_(
    STANAVI_WB_READ_API.SHEETS.BASIC
  );
  const basicRecords = filterStanaviWbBasicRecords_(basicRows);
  const total = basicRecords.length;

  if (!total) {
    return {
      ok: true,
      index: 0,
      total: 0,
      recordId: '',
      inputCaseId: '',
      basic: {},
      access: [],
      prices: [],
      tagCandidates: [],
      conditions: [],
      notes: [],
      sources: [],
      matches: [],
      alerts: [],
      alertSummary: emptyStanaviWbAlertSummary_(),
      message: 'WB_基本に読込可能なデータがありません。'
    };
  }

  const selection = resolveStanaviWbRecordSelection_(
    basicRecords,
    indexOrRecordId
  );

  const basic = selection.record;
  const recordId = String(
    basic[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
  ).trim();

  if (!recordId) {
    throw new Error(
      'WB_基本の対象行にWBレコードIDがありません。'
    );
  }

  const related = {
    access: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.ACCESS,
      recordId
    ),
    prices: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.PRICE,
      recordId
    ),
    tagCandidates: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.TAG,
      recordId
    ),
    conditions: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.CONDITION,
      recordId
    ),
    notes: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.NOTE,
      recordId
    ),
    sources: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.SOURCE,
      recordId
    ),
    matches: readStanaviWbRelatedRows_(
      STANAVI_WB_READ_API.SHEETS.MATCH,
      recordId
    )
  };

  const alerts = related.matches.filter(
    isStanaviWbAlertRow_
  );

  return sanitizeStanaviWbApiValue_({
    ok: true,
    index: selection.index,
    total: total,
    recordId: recordId,
    inputCaseId: String(
      basic[STANAVI_WB_READ_API.INPUT_CASE_ID_HEADER] || ''
    ).trim(),
    basic: basic,
    access: related.access,
    prices: related.prices,
    tagCandidates: related.tagCandidates,
    conditions: related.conditions,
    notes: related.notes,
    sources: related.sources,
    matches: related.matches,
    alerts: alerts,
    alertSummary: summarizeStanaviWbAlerts_(alerts),
    counts: {
      access: related.access.length,
      prices: related.prices.length,
      tagCandidates: related.tagCandidates.length,
      conditions: related.conditions.length,
      notes: related.notes.length,
      sources: related.sources.length,
      matches: related.matches.length,
      alerts: alerts.length
    },
    message: ''
  });
}

/**
 * WB_基本から、読込対象になるレコードを抽出する。
 * 行順は変更しない。
 */
function filterStanaviWbBasicRecords_(rows) {
  return rows.filter(function(row) {
    const recordId = String(
      row[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
    ).trim();

    if (!recordId) {
      return false;
    }

    const state = String(
      row[STANAVI_WB_READ_API.RECORD_STATE_HEADER] || ''
    ).trim();

    return !isStanaviWbExcludedState_(state);
  });
}

function isStanaviWbExcludedState_(state) {
  return [
    '無効',
    '削除',
    '削除済',
    '削除予定'
  ].indexOf(state) !== -1;
}

/**
 * 番号またはIDから対象レコードを特定する。
 */
function resolveStanaviWbRecordSelection_(
  records,
  indexOrRecordId
) {
  const raw = String(
    indexOrRecordId == null ? '1' : indexOrRecordId
  ).trim();

  if (/^\d+$/.test(raw)) {
    const requestedIndex = Number(raw);
    const safeIndex = Math.min(
      Math.max(requestedIndex || 1, 1),
      records.length
    );

    return {
      index: safeIndex,
      record: records[safeIndex - 1]
    };
  }

  const targetId = raw;
  const foundIndex = records.findIndex(function(record) {
    return String(
      record[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
    ).trim() === targetId;
  });

  if (foundIndex === -1) {
    throw new Error(
      'WB_基本に対象WBレコードIDがありません: ' +
      targetId
    );
  }

  return {
    index: foundIndex + 1,
    record: records[foundIndex]
  };
}

/**
 * 指定シートを「見出し名: 値」の配列として読む。
 *
 * 空行は返さない。
 */
function readStanaviWbRows_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    throw new Error(
      '必要なシートがありません: ' + sheetName
    );
  }

  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();

  if (
    lastColumn < 1 ||
    lastRow < STANAVI_WB_READ_API.DATA_START_ROW
  ) {
    return [];
  }

  const headers = sheet
    .getRange(
      STANAVI_WB_READ_API.HEADER_ROW,
      1,
      1,
      lastColumn
    )
    .getDisplayValues()[0]
    .map(function(header) {
      return String(header || '').trim();
    });

  const values = sheet
    .getRange(
      STANAVI_WB_READ_API.DATA_START_ROW,
      1,
      lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1,
      lastColumn
    )
    .getValues();

  return values
    .filter(function(row) {
      return row.some(function(value) {
        return value !== '' && value != null;
      });
    })
    .map(function(row, rowIndex) {
      const item = {
        _sheetName: sheetName,
        _sheetRow:
          STANAVI_WB_READ_API.DATA_START_ROW + rowIndex
      };

      headers.forEach(function(header, columnIndex) {
        if (!header) {
          return;
        }

        item[header] = row[columnIndex];
      });

      return item;
    });
}

/**
 * WBレコードIDで関連行を抽出する。
 */
function readStanaviWbRelatedRows_(
  sheetName,
  recordId
) {
  return readStanaviWbRows_(sheetName)
    .filter(function(row) {
      const rowRecordId = String(
        row[STANAVI_WB_READ_API.RECORD_ID_HEADER] || ''
      ).trim();

      const state = String(
        row[STANAVI_WB_READ_API.RECORD_STATE_HEADER] || ''
      ).trim();

      return (
        rowRecordId === recordId &&
        !isStanaviWbExcludedState_(state)
      );
    });
}

/**
 * WB_照合のうち、アラートとして表示する行を判定する。
 *
 * アラートコード・区分のどちらかがあれば対象。
 * 解決済も履歴として返し、集計時に分ける。
 */
function isStanaviWbAlertRow_(row) {
  return Boolean(
    String(row['アラートコード'] || '').trim() ||
    String(row['アラート区分'] || '').trim()
  );
}

function summarizeStanaviWbAlerts_(alerts) {
  const summary = emptyStanaviWbAlertSummary_();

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

function emptyStanaviWbAlertSummary_() {
  return {
    total: 0,
    open: 0,
    resolved: 0,
    byType: {
      '修正必須': 0,
      '確認必須': 0,
      '確認推奨': 0,
      '情報不足': 0,
      '期限注意': 0,
      'システム': 0,
      '未分類': 0
    }
  };
}

/**
 * 保管庫全体のアラート概要。
 */
function getStanaviWbAlertSummary_() {
  const rows = readStanaviWbRows_(
    STANAVI_WB_READ_API.SHEETS.MATCH
  );

  return sanitizeStanaviWbApiValue_(
    summarizeStanaviWbAlerts_(
      rows.filter(isStanaviWbAlertRow_)
    )
  );
}

/**
 * google.script.runで安全に返せる値へ再帰変換する。
 */
function sanitizeStanaviWbApiValue_(value) {
  if (value == null) {
    return '';
  }

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      STANAVI_WB_READ_API.TIMEZONE,
      'yyyy-MM-dd HH:mm:ss'
    );
  }

  if (Array.isArray(value)) {
    return value.map(sanitizeStanaviWbApiValue_);
  }

  if (typeof value === 'object') {
    const output = {};

    Object.keys(value).forEach(function(key) {
      output[key] = sanitizeStanaviWbApiValue_(
        value[key]
      );
    });

    return output;
  }

  if (
    typeof value === 'string' ||
    typeof value === 'number' ||
    typeof value === 'boolean'
  ) {
    return value;
  }

  return String(value);
}

function getFirstStanaviWbValue_(object, headers) {
  for (let index = 0; index < headers.length; index++) {
    const value = String(
      object[headers[index]] || ''
    ).trim();

    if (value) {
      return value;
    }
  }

  return '';
}
