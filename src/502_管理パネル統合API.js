/**
 * ================================================================
 * 502_管理パネル統合API.gs
 * スタナビ｜管理パネル統合API
 *
 * 役割：
 * ・データ側（WB保管庫／公開DB_A・B／処理ログ）と
 *   501_管理パネル画面.html を接続する。
 * ・501は各シートを直接読まず、このAPIの返却値だけを表示する。
 *
 * 現行シート共通構造：
 * ・1行目：タイトル
 * ・2行目：説明
 * ・3行目：見出し
 * ・4行目以降：データ
 * ================================================================
 */

const STANAVI_CONTROL_API = Object.freeze({
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  SHEETS: Object.freeze({
    WB_JOB: 'WB_入力案件',
    WB_BASIC: 'WB_基本',
    PUBLIC_A: '公開DB_A',
    PUBLIC_B: '公開DB_B',
    SETTINGS: 'スタナビDB_設定',
    PROCESS_LOG: 'スタナビDB_処理ログ'
  }),
  URL_WAIT_STATES: Object.freeze(['未確認', '要再確認']),
  ACTIVE_RECORD_STATES: Object.freeze(['', '有効']),
  PUBLIC_CANDIDATE_STATE: '次回候',
  LATEST_LOG_LIMIT: 5
});

function getStanaviControlDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('スタナビのスプレッドシートを取得できませんでした。');
  }

  const workbench = getStanaviControlWorkbenchData_(ss);
  const publish = getStanaviControlPublishData_(ss);
  const log = getStanaviControlLogData_(ss);
  const process = getStanaviControlProcessData_(workbench, publish);

  const attention = {
    urlWait: workbench.urlWaitCount,
    publishWait: publish.candidateCount,
    error: workbench.errorCount
  };
  attention.total = attention.urlWait + attention.publishWait + attention.error;

  return {
    ok: true,
    attention: attention,
    workbench: workbench,
    publish: publish,
    process: process,
    log: log,
    system: {
      online: true,
      wbAvailable: workbench.available,
      publicAAvailable: publish.publicAAvailable,
      publicBAvailable: publish.publicBAvailable,
      logAvailable: log.available
    },
    updatedAt: formatStanaviControlDate_(new Date())
  };
}

function getStanaviControlWorkbenchData_(ss) {
  const jobSheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.WB_JOB);
  const basicSheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.WB_BASIC);

  const result = {
    available: !!jobSheet && !!basicSheet,
    jobCount: 0,
    basicCount: 0,
    urlWaitCount: 0,
    errorCount: 0,
    reviewWaitCount: 0,
    reviewingCount: 0,
    researchCount: 0,
    firstCheckedCount: 0,
    secondCheckedCount: 0,
    candidateCount: 0,
    liveCount: 0,
    excludedCount: 0,
    stateCounts: {}
  };

  if (jobSheet) {
    getStanaviControlSheetObjects_(jobSheet).forEach(function(row) {
      if (!isStanaviControlActiveRecord_(row) || !String(row['入力案件ID'] || '').trim()) return;
      result.jobCount++;
      const rowErrorCount = Number(row['エラー件数'] || 0);
      if (Number.isFinite(rowErrorCount) && rowErrorCount > 0) {
        result.errorCount += rowErrorCount;
      }
    });
  }

  if (basicSheet) {
    getStanaviControlSheetObjects_(basicSheet).forEach(function(row) {
      if (!isStanaviControlActiveRecord_(row) || !String(row['WBレコードID'] || '').trim()) return;
      result.basicCount++;

      const urlState = String(row['公式サイト確認状態'] || '').trim();
      if (STANAVI_CONTROL_API.URL_WAIT_STATES.indexOf(urlState) !== -1) {
        result.urlWaitCount++;
      }

      const wbState = String(row['WB状態'] || '').trim();
      if (!result.stateCounts[wbState]) result.stateCounts[wbState] = 0;
      result.stateCounts[wbState]++;

      switch (wbState) {
        case '審査待': result.reviewWaitCount++; break;
        case '審査中': result.reviewingCount++; break;
        case '再調査': result.researchCount++; break;
        case '一次確': result.firstCheckedCount++; break;
        case '二次確': result.secondCheckedCount++; break;
        case '次回候': result.candidateCount++; break;
        case '公開中': result.liveCount++; break;
        case '対象外': result.excludedCount++; break;
      }
    });
  }

  result.reviewWorkCount =
    result.reviewWaitCount +
    result.reviewingCount +
    result.researchCount +
    result.firstCheckedCount +
    result.secondCheckedCount;

  return result;
}

function getStanaviControlPublishData_(ss) {
  const aSheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.PUBLIC_A);
  const bSheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.PUBLIC_B);
  const settingsSheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.SETTINGS);

  let source = {};
  let hasPublishSource = false;
  if (typeof getStanaviPublishManagementDashboard === 'function') {
    source = getStanaviPublishManagementDashboard() || {};
    hasPublishSource = true;
  }

  const publicARows = (
    !hasPublishSource || source.publicACount == null
  ) && aSheet
    ? getStanaviControlSheetObjects_(aSheet)
    : [];
  const publicBRows = (
    !hasPublishSource || source.publicBCount == null
  ) && bSheet
    ? getStanaviControlSheetObjects_(bSheet)
    : [];

  const publicACount = source.publicACount != null
    ? Number(source.publicACount || 0)
    : countStanaviControlRowsById_(publicARows, 'スタジオID');

  const publicBCount = source.publicBCount != null
    ? Number(source.publicBCount || 0)
    : countStanaviControlRowsById_(publicBRows, 'スタジオID');

  const candidateCount = source.candidateCount != null
    ? Number(source.candidateCount || 0)
    : publicBRows.filter(function(row) {
        return String(row['スタジオID'] || '').trim() &&
          String(row['公開状態'] || '').trim() === STANAVI_CONTROL_API.PUBLIC_CANDIDATE_STATE;
      }).length;

  const currentPublicDatabase = String(
    source.currentPublicDatabase ||
    (
      hasPublishSource
        ? ''
        : getStanaviControlSettingValue_(settingsSheet, '現在の公開DB')
    ) ||
    ''
  ).trim();

  return {
    publicAAvailable: !!aSheet,
    publicBAvailable: !!bSheet,
    candidateCount: candidateCount,
    publicACount: publicACount,
    publicBCount: publicBCount,
    currentPublicDatabase: currentPublicDatabase,
    activeDatabase: currentPublicDatabase,
    minimumCount: Number(source.minimumCount || 0),
    canPublishByCount: Boolean(source.canPublishByCount),
    pinConfigured: Boolean(source.pinConfigured),
    candidates: Array.isArray(source.candidates) ? source.candidates : [],
    message: String(source.message || '')
  };
}

function getStanaviControlProcessData_(workbench, publish) {
  if (workbench.reviewWorkCount > 0) {
    return {
      code: 'J3',
      current: 'ワークベンチ確認',
      status: '確認中',
      count: workbench.reviewWorkCount,
      detail: '確認対象：' + workbench.reviewWorkCount + '件'
    };
  }

  if (publish.candidateCount > 0) {
    return {
      code: 'J4',
      current: 'A/B公開候補管理',
      status: publish.canPublishByCount ? '公開可能' : '候補蓄積中',
      count: publish.candidateCount,
      detail: '公開候補：' + publish.candidateCount + '件'
    };
  }

  if (publish.publicACount > 0) {
    return {
      code: 'J5',
      current: '検索公開確認',
      status: '公開中',
      count: publish.publicACount,
      detail: '公開中：' + publish.publicACount + '件'
    };
  }

  if (workbench.jobCount > 0) {
    return {
      code: 'J2',
      current: '保管庫整理',
      status: '保管済み',
      count: workbench.basicCount,
      detail: 'WBレコード：' + workbench.basicCount + '件'
    };
  }

  return {
    code: 'J1',
    current: 'AI収集',
    status: '収集待ち',
    count: 0,
    detail: '新規収集データを待機中'
  };
}

function getStanaviControlLogData_(ss) {
  const sheet = ss.getSheetByName(STANAVI_CONTROL_API.SHEETS.PROCESS_LOG);
  if (!sheet) {
    return { available: false, latest: [] };
  }

  const rows = getStanaviControlSheetObjects_(sheet)
    .filter(function(row) { return String(row['ログID'] || '').trim(); })
    .sort(function(a, b) {
      return getStanaviControlDateTimeValue_(b['処理日時']) -
        getStanaviControlDateTimeValue_(a['処理日時']);
    })
    .slice(0, STANAVI_CONTROL_API.LATEST_LOG_LIMIT)
    .map(function(row) {
      const result = String(row['処理結果'] || '').trim();
      return {
        logId: String(row['ログID'] || ''),
        time: formatStanaviControlTime_(row['処理日時']),
        dateTime: formatStanaviControlDate_(row['処理日時']),
        processType: String(row['処理種別'] || ''),
        targetId: String(row['対象ID'] || ''),
        result: result,
        message: String(row['メッセージ'] || ''),
        actor: String(row['実行主体'] || ''),
        level: getStanaviControlLogLevel_(result)
      };
    });

  return { available: true, latest: rows };
}

function getStanaviControlSheetObjects_(sheet) {
  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();

  if (lastColumn < 1 || lastRow < STANAVI_CONTROL_API.DATA_START_ROW) {
    return [];
  }

  const table = sheet
    .getRange(
      STANAVI_CONTROL_API.HEADER_ROW,
      1,
      lastRow - STANAVI_CONTROL_API.HEADER_ROW + 1,
      lastColumn
    )
    .getValues();

  const headers = table[0]
    .map(function(header) { return String(header || '').trim(); });

  const values = table.slice(
    Math.max(
      0,
      STANAVI_CONTROL_API.DATA_START_ROW -
      STANAVI_CONTROL_API.HEADER_ROW
    )
  );

  return values
    .filter(function(row) {
      return row.some(function(cell) {
        return cell !== '' && cell !== null && cell !== undefined;
      });
    })
    .map(function(row) {
      const object = {};
      headers.forEach(function(header, index) {
        if (header) object[header] = row[index];
      });
      return object;
    });
}

function isStanaviControlActiveRecord_(row) {
  const state = String(row['レコード状態'] || '').trim();
  return STANAVI_CONTROL_API.ACTIVE_RECORD_STATES.indexOf(state) !== -1;
}

function countStanaviControlRowsById_(rows, idHeader) {
  return rows.filter(function(row) {
    return String(row[idHeader] || '').trim();
  }).length;
}

function getStanaviControlSettingValue_(sheet, settingName) {
  if (!sheet) return '';
  const match = getStanaviControlSheetObjects_(sheet).find(function(row) {
    return String(row['設定名'] || '').trim() === String(settingName || '').trim();
  });
  return match ? String(match['設定値'] || '').trim() : '';
}

function getStanaviControlLogLevel_(result) {
  const value = String(result || '').trim();
  if (value === '失敗' || value === 'エラー' || value === '異常') return 'error';
  if (value === '警告' || value === '要確認') return 'notice';
  if (value === '成功' || value === '完了') return 'complete';
  return 'info';
}

function getStanaviControlDateTimeValue_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return value.getTime();
  }
  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? 0 : parsed.getTime();
}

function formatStanaviControlDate_(value) {
  if (!value) return '';
  const date = Object.prototype.toString.call(value) === '[object Date]' ? value : new Date(value);
  if (isNaN(date.getTime())) return String(value);
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone() || 'Asia/Tokyo',
    'yyyy/MM/dd HH:mm:ss'
  );
}

function formatStanaviControlTime_(value) {
  if (!value) return '';
  const date = Object.prototype.toString.call(value) === '[object Date]' ? value : new Date(value);
  if (isNaN(date.getTime())) return '';
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone() || 'Asia/Tokyo',
    'HH:mm:ss'
  );
}

function testStanaviControlDashboard() {
  const result = getStanaviControlDashboard();
  console.log(JSON.stringify(result, null, 2));
  return result;
}
