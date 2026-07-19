/**
 * File : 020_データベース基盤.gs
 * スタナビ新DB骨格 v7
 *
 * 目的:
 * - 正本DBは直接編集を前提にしない
 * - 基本DBは1スタジオ1行
 * - 複数駅・料金・タグ・条件・履歴は関連シートで管理
 * - 公開用DBはA/B方式
 * - 既存データや既存シートは削除しない
 */

const STANAVI_DB = Object.freeze({
  HEADER_TITLE: 'スタナビデータベース',
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  FIXED_COLUMNS: 3,
  NAVY: '#0B1F3A',
  HEADER_BG: '#E8EEF5',
  SUB_BG: '#F8FAFC',
  BORDER: '#C9D6E3',
  TEXT: '#1F2937',
  MUTED: '#52627A',
  SHEETS: Object.freeze({
    BASIC: 'スタナビDB_基本',
    ACCESS: 'スタナビDB_アクセス',
    PRICE: 'スタナビDB_料金',
    TAG_MASTER: 'スタナビDB_タグ辞書',
    STUDIO_TAG: 'スタナビDB_スタジオタグ',
    CONDITION: 'スタナビDB_利用条件',
    NOTE: 'スタナビDB_補足注意',
    EVIDENCE: 'スタナビDB_情報根拠',
    UPDATE: 'スタナビDB_更新履歴',
    DIFF: 'スタナビDB_更新差分',
    PROCESS_LOG: 'スタナビDB_処理ログ',
    SETTINGS: 'スタナビDB_設定',
    PUBLIC_A: '公開DB_A',
    PUBLIC_B: '公開DB_B'
  })
});

/**
 * 初回構築用。
 * 既存シート・既存データは削除しない。
 */
function setupStanaviDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const definitions = getStanaviDatabaseDefinitions_();

  definitions.forEach(function(definition) {
    const sheet = getOrCreateStanaviSheet_(ss, definition.name);
    setupStanaviSheet_(sheet, definition);
  });

  initializeStanaviSettings_(ss);
  SpreadsheetApp.flush();

  ss.toast(
    'スタナビ新DBの骨格を作成しました。既存データは削除していません。',
    'スタナビデータベース',
    8
  );
}

/**
 * DB骨格の状態確認。
 */
function checkStanaviDatabaseStructure() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const definitions = getStanaviDatabaseDefinitions_();
  const issues = [];

  definitions.forEach(function(definition) {
    const sheet = ss.getSheetByName(definition.name);
    if (!sheet) {
      issues.push('不足シート: ' + definition.name);
      return;
    }

    const actualHeaders = sheet
      .getRange(STANAVI_DB.HEADER_ROW, 1, 1, definition.headers.length)
      .getDisplayValues()[0];

    definition.headers.forEach(function(header, index) {
      if (actualHeaders[index] !== header) {
        issues.push(
          definition.name + ' / ' + columnNumberToLetter_(index + 1) +
          '列: 「' + header + '」が必要です。'
        );
      }
    });
  });

  const message = issues.length
    ? '構造確認で ' + issues.length + ' 件の差異がありました。\n\n' + issues.join('\n')
    : 'スタナビ新DBのシート構造は正常です。';

  SpreadsheetApp.getUi().alert('DB構造確認', message, SpreadsheetApp.getUi().ButtonSet.OK);
  return { ok: issues.length === 0, issues: issues };
}

/**
 * 現在の公開DBを取得する。
 * 設定値が不正な場合はAを返す。
 */
function getActivePublicDatabaseSheetName() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(STANAVI_DB.SHEETS.SETTINGS);
  if (!sheet) return STANAVI_DB.SHEETS.PUBLIC_A;

  const values = sheet.getDataRange().getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] === '現在の公開DB') {
      return values[i][1] === 'B'
        ? STANAVI_DB.SHEETS.PUBLIC_B
        : STANAVI_DB.SHEETS.PUBLIC_A;
    }
  }
  return STANAVI_DB.SHEETS.PUBLIC_A;
}

/**
 * 既存検索処理を残す。
 * 現行環境との互換維持用。
 */
function searchStudios(area, purpose, price) {
  const sheet = getSheet(SETTINGS.DATABASE_SHEET);
  if (!sheet) throw new Error('スタジオDBが見つかりません。');

  const values = sheet.getDataRange().getValues();
  const result = [];
  const COL_NAME = 1;
  const COL_AREA = 3;
  const COL_PRICE = 8;
  const COL_URL = 33;
  const COL_PURPOSE = 34;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (area && row[COL_AREA] !== area) continue;
    if (purpose && String(row[COL_PURPOSE] || '').indexOf(purpose) === -1) continue;
    if (price && String(row[COL_PRICE]) !== String(price)) continue;

    result.push({
      name: row[COL_NAME],
      area: row[COL_AREA],
      price: row[COL_PRICE],
      purpose: row[COL_PURPOSE],
      url: row[COL_URL]
    });
  }
  return result;
}

function getStanaviDatabaseDefinitions_() {
  return [
    {
      name: STANAVI_DB.SHEETS.BASIC,
      title: STANAVI_DB.HEADER_TITLE,
      note: '正本DB｜直接編集禁止｜1スタジオ1行',
      frozenColumns: 3,
      headers: [
        'スタジオID', 'スタジオ名', '公式URL',
        '検索エリア', '都道府県', '市区町村', '住所', '通常営業時間',
        '広さ数値', '広さ公式表記', '天井高数値', '天井高公式表記',
        '利用人数種別', '利用人数下限', '利用人数上限', '利用人数公式表記',
        '階数情報', 'エレベーター', '白ホリ', '自然光', '遮光', '同録',
        'Wi-Fi', 'メイクルーム', '控室', 'キッチン', 'シャワー',
        'バスタブ', '駐車場', '駐車可能台数', 'レコード状態', '審査状態',
        '主取得元URL', '最終確認日', '最終更新日時', '最終更新主体', '最新更新ID'
      ],
      widths: [110, 220, 260]
    },
    {
      name: STANAVI_DB.SHEETS.ACCESS,
      title: 'スタナビデータベース｜アクセス情報',
      note: '1駅・1路線＝1行｜駅単位で追加・修正・無効化',
      frozenColumns: 3,
      headers: [
        'アクセスID', 'スタジオID', 'スタジオ名', '駅名', '路線名',
        '徒歩分数', '代表駅指定', '表示順', 'レコード状態',
        '最終更新日時', '最新更新ID'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.PRICE,
      title: 'スタナビデータベース｜料金情報',
      note: '1料金区分＝1行｜スチール・ムービーを個別管理',
      frozenColumns: 3,
      headers: [
        '料金ID', 'スタジオID', 'スタジオ名', '料金区分', '通常料金',
        '最低利用時間', '公式料金表記', 'レコード状態',
        '最終更新日時', '最新更新ID'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.TAG_MASTER,
      title: 'スタナビデータベース｜タグ辞書',
      note: '標準タグのみ使用｜自由入力禁止',
      frozenColumns: 2,
      headers: [
        'タグID', '標準タグ名', '内部分類', '親タグID', '同義語・表記揺れ',
        '統合禁止語', '検索利用可否', 'トッピング表示可否',
        'カード表示可否', '内部評価可否', '表示優先度', 'タグ状態'
      ],
      widths: [110, 200]
    },
    {
      name: STANAVI_DB.SHEETS.STUDIO_TAG,
      title: 'スタナビデータベース｜スタジオタグ',
      note: '1スタジオ×1タグ＝1行',
      frozenColumns: 3,
      headers: [
        '付与ID', 'スタジオID', 'スタジオ名', 'タグID', '標準タグ名',
        '公式根拠', '確認状態', 'レコード状態', '最終更新日時', '最新更新ID'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.CONDITION,
      title: 'スタナビデータベース｜利用条件',
      note: '予約・追加料金・制限等を1条件1行で管理',
      frozenColumns: 3,
      headers: [
        '条件ID', 'スタジオID', 'スタジオ名', '対象項目', '対象利用目的',
        '対象料金区分', '条件種別', '条件内容', '公開可否',
        'カード判定対象', 'レコード状態', '最終更新日時', '最新更新ID'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.NOTE,
      title: 'スタナビデータベース｜補足・注意情報',
      note: '特記事項・補足・収集注意・審査注意を区分管理',
      frozenColumns: 3,
      headers: [
        '情報ID', 'スタジオID', 'スタジオ名', '情報区分', '対象項目',
        '内容', '公開可否', '検索利用可否', 'レコード状態',
        '最終更新日時', '最新更新ID'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.EVIDENCE,
      title: 'スタナビデータベース｜情報根拠',
      note: '取得元・不一致・確認状態を記録',
      frozenColumns: 3,
      headers: [
        '根拠ID', 'スタジオID', 'スタジオ名', '対象種別', '対象レコードID',
        '対象項目', '情報源区分', '情報源URL', '確認状態', '確認日',
        '確認主体', '補足'
      ],
      widths: [120, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.UPDATE,
      title: 'スタナビデータベース｜更新履歴',
      note: '1回の保存＝1更新単位',
      frozenColumns: 3,
      headers: [
        '更新ID', 'スタジオID', 'スタジオ名', '更新日時', '更新主体',
        '更新理由', '更新元', '処理結果'
      ],
      widths: [130, 110, 220]
    },
    {
      name: STANAVI_DB.SHEETS.DIFF,
      title: 'スタナビデータベース｜更新差分',
      note: '変更された項目ごとの差分',
      frozenColumns: 3,
      headers: [
        '差分ID', '更新ID', 'スタジオID', '対象種別', '対象レコードID',
        '対象項目', '変更前', '変更後', '変更区分'
      ],
      widths: [130, 130, 110]
    },
    {
      name: STANAVI_DB.SHEETS.PROCESS_LOG,
      title: 'スタナビデータベース｜処理ログ',
      note: '保存・公開・整合性確認などのシステム処理記録',
      frozenColumns: 2,
      headers: [
        'ログID', '処理日時', '処理種別', '対象ID', '処理結果',
        'メッセージ', '実行主体'
      ],
      widths: [130, 160]
    },
    {
      name: STANAVI_DB.SHEETS.SETTINGS,
      title: 'スタナビデータベース｜設定',
      note: 'システム設定。通常は管理画面から変更',
      frozenColumns: 1,
      headers: ['設定名', '設定値', '説明'],
      widths: [220]
    },
    {
      name: STANAVI_DB.SHEETS.PUBLIC_A,
      title: 'スタナビ公開データベース A',
      note: '公開検索用集約DB｜直接編集禁止',
      frozenColumns: 3,
      headers: getPublicDatabaseHeaders_(),
      widths: [110, 220, 260]
    },
    {
      name: STANAVI_DB.SHEETS.PUBLIC_B,
      title: 'スタナビ公開データベース B',
      note: '公開検索用集約DB｜直接編集禁止',
      frozenColumns: 3,
      headers: getPublicDatabaseHeaders_(),
      widths: [110, 220, 260]
    }
  ];
}

function getPublicDatabaseHeaders_() {
  return [
    'スタジオID', 'スタジオ名', '公式URL', '検索エリア', '住所',
    '代表駅', '代表路線', '代表徒歩分数',
    'スチール通常料金', 'スチール最低利用時間',
    'ムービー通常料金', 'ムービー最低利用時間',
    '通常営業時間', '広さ', '天井高', '利用人数情報', '階数情報',
    'エレベーター', '白ホリ', '自然光', '遮光', '同録', 'Wi-Fi',
    'メイクルーム', '控室', 'キッチン', 'シャワー', 'バスタブ',
    '駐車場', '駐車可能台数', '検索用タグ', 'カード表示候補',
    '利用条件判定', '公開状態', '公開更新日時'
  ];
}

function getOrCreateStanaviSheet_(ss, sheetName) {
  return ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
}

function setupStanaviSheet_(sheet, definition) {
  ensureSheetSize_(sheet, STANAVI_DB.DATA_START_ROW + 50, definition.headers.length);

  sheet.setFrozenRows(STANAVI_DB.HEADER_ROW);
  sheet.setFrozenColumns(definition.frozenColumns || 0);
  sheet.setHiddenGridlines(true);

  const titleRange = sheet.getRange(1, 1, 1, definition.headers.length);
  const noteRange = sheet.getRange(2, 1, 1, definition.headers.length);
  const headerRange = sheet.getRange(
    STANAVI_DB.HEADER_ROW,
    1,
    1,
    definition.headers.length
  );

  if (sheet.getRange(1, 1).isBlank()) {
    sheet.getRange(1, 1).setValue(definition.title);
  }
  if (sheet.getRange(2, 1).isBlank()) {
    sheet.getRange(2, 1).setValue(definition.note);
  }

  titleRange
    .setBackground(STANAVI_DB.NAVY)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(14)
    .setVerticalAlignment('middle');

  noteRange
    .setBackground(STANAVI_DB.SUB_BG)
    .setFontColor(STANAVI_DB.MUTED)
    .setFontSize(10)
    .setVerticalAlignment('middle');

  const currentHeaders = headerRange.getDisplayValues()[0];
  definition.headers.forEach(function(header, index) {
    if (!currentHeaders[index]) {
      sheet.getRange(STANAVI_DB.HEADER_ROW, index + 1).setValue(header);
    }
  });

  headerRange
    .setBackground(STANAVI_DB.HEADER_BG)
    .setFontColor(STANAVI_DB.NAVY)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true, STANAVI_DB.BORDER, SpreadsheetApp.BorderStyle.SOLID);

  sheet.setRowHeight(1, 34);
  sheet.setRowHeight(2, 24);
  sheet.setRowHeight(STANAVI_DB.HEADER_ROW, 42);

  definition.widths.forEach(function(width, index) {
    sheet.setColumnWidth(index + 1, width);
  });

  for (let col = definition.widths.length + 1; col <= definition.headers.length; col++) {
    sheet.setColumnWidth(col, 130);
  }

  const filter = sheet.getFilter();
  if (!filter) {
    sheet.getRange(
      STANAVI_DB.HEADER_ROW,
      1,
      Math.max(sheet.getMaxRows() - STANAVI_DB.HEADER_ROW + 1, 2),
      definition.headers.length
    ).createFilter();
  }

  protectStanaviDatabaseSheet_(sheet, definition.headers.length);
  applyStanaviColumnRules_(sheet, definition);
}

function protectStanaviDatabaseSheet_(sheet, columnCount) {
  const description = 'スタナビ正本DB保護｜管理画面・GAS経由で更新';
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  let protection = protections.find(function(item) {
    return item.getDescription() === description;
  });

  if (!protection) {
    protection = sheet.protect().setDescription(description);
  }

  // オーナー自身の編集はGoogle仕様上完全には禁止できないため、
  // 画面上の警告と保護を併用する。
  protection.setWarningOnly(true);

  sheet.getRange(1, 1, sheet.getMaxRows(), columnCount)
    .setFontFamily('Arial')
    .setFontColor(STANAVI_DB.TEXT);

  sheet.getRange(1, 1, 2, columnCount).setFontColor('#FFFFFF');
  sheet.getRange(2, 1, 1, columnCount).setFontColor(STANAVI_DB.MUTED);
}

function initializeStanaviSettings_(ss) {
  const sheet = ss.getSheetByName(STANAVI_DB.SHEETS.SETTINGS);
  if (!sheet) return;

  const existing = sheet
    .getRange(STANAVI_DB.DATA_START_ROW, 1, Math.max(sheet.getLastRow() - 3, 1), 3)
    .getDisplayValues();
  const names = existing.map(function(row) { return row[0]; });

  const defaults = [
    ['現在の公開DB', 'A', '検索HTMLが参照する公開DB。AまたはB'],
    ['正本DB直接編集', '禁止', '追加・修正・削除はワークベンチ経由'],
    ['DB構造バージョン', '2', 'スタナビ新DB骨格バージョン']
  ];

  const rowsToAdd = defaults.filter(function(row) {
    return names.indexOf(row[0]) === -1;
  });

  if (rowsToAdd.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, 3).setValues(rowsToAdd);
  }
}

function ensureSheetSize_(sheet, minRows, minColumns) {
  if (sheet.getMaxRows() < minRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), minRows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < minColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), minColumns - sheet.getMaxColumns());
  }
}

function columnNumberToLetter_(column) {
  let result = '';
  let current = column;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    current = Math.floor((current - 1) / 26);
  }
  return result;
}


/**
 * 列ごとの保存形式・入力規則を適用する。
 * 正本DBは直接編集禁止だが、ワークベンチから書き込まれる値の形式を統一する。
 */
function applyStanaviColumnRules_(sheet, definition) {
  const dataRowCount = Math.max(sheet.getMaxRows() - STANAVI_DB.DATA_START_ROW + 1, 1);
  const headerMap = {};
  definition.headers.forEach(function(header, index) {
    headerMap[header] = index + 1;
  });

  // 共通形式
  setColumnFormatByHeader_(sheet, headerMap, 'スタジオID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '公式URL', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '主取得元URL', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '情報源URL', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, 'アクセスID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '料金ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, 'タグID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '付与ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '条件ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '情報ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '根拠ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '更新ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '差分ID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, 'ログID', '@', dataRowCount);
  setColumnFormatByHeader_(sheet, headerMap, '最新更新ID', '@', dataRowCount);

  ['広さ数値', '天井高数値'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, '0.00', dataRowCount);
  });
  ['利用人数下限', '利用人数上限', '駐車可能台数', '徒歩分数', '表示順', '表示優先度'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, '0', dataRowCount);
  });
  ['通常料金'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, '#,##0', dataRowCount);
  });
  ['最低利用時間'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, '0.00', dataRowCount);
  });
  ['最終確認日', '確認日'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, 'yyyy/mm/dd', dataRowCount);
  });
  ['最終更新日時', '更新日時', '処理日時', '公開更新日時'].forEach(function(header) {
    setColumnFormatByHeader_(sheet, headerMap, header, 'yyyy/mm/dd hh:mm:ss', dataRowCount);
  });

  // 基本DBの入力候補。未確認を肯定情報として扱わない。
  if (definition.name === STANAVI_DB.SHEETS.BASIC) {
    setListValidationByHeader_(sheet, headerMap, '利用人数種別', ['最大', '定員', '推奨', '目安', '未確認'], dataRowCount);
    ['エレベーター', '白ホリ', '自然光', '遮光', '同録', 'Wi-Fi', 'メイクルーム', '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場']
      .forEach(function(header) {
        setListValidationByHeader_(sheet, headerMap, header, ['あり', 'なし', '未確認', '条件付き'], dataRowCount);
      });
    setListValidationByHeader_(sheet, headerMap, 'レコード状態', ['有効', '非公開', '停止', '廃止', '誤登録'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, '審査状態', ['R1', 'R2', 'R3', '要再調査'], dataRowCount);
  }

  if (definition.name === STANAVI_DB.SHEETS.ACCESS) {
    setListValidationByHeader_(sheet, headerMap, '代表駅指定', ['TRUE', 'FALSE'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, 'レコード状態', ['有効', '無効'], dataRowCount);
  }

  if (definition.name === STANAVI_DB.SHEETS.PRICE) {
    setListValidationByHeader_(sheet, headerMap, '料金区分', ['スチール', 'ムービー'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, 'レコード状態', ['有効', '無効'], dataRowCount);
  }

  if (definition.name === STANAVI_DB.SHEETS.TAG_MASTER) {
    ['検索利用可否', 'トッピング表示可否', 'カード表示可否', '内部評価可否']
      .forEach(function(header) {
        setListValidationByHeader_(sheet, headerMap, header, ['可', '不可'], dataRowCount);
      });
    setListValidationByHeader_(sheet, headerMap, 'タグ状態', ['有効', '停止', '統合済み'], dataRowCount);
  }

  if (definition.name === STANAVI_DB.SHEETS.CONDITION) {
    setListValidationByHeader_(sheet, headerMap, '公開可否', ['可', '不可'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, 'カード判定対象', ['対象', '対象外'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, 'レコード状態', ['有効', '無効'], dataRowCount);
  }

  if (definition.name === STANAVI_DB.SHEETS.NOTE) {
    setListValidationByHeader_(sheet, headerMap, '情報区分', ['特記事項', '補足情報', '収集注意', '審査注意'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, '公開可否', ['可', '不可'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, '検索利用可否', ['可', '不可'], dataRowCount);
    setListValidationByHeader_(sheet, headerMap, 'レコード状態', ['有効', '無効'], dataRowCount);
  }

  // 項目説明を見出しセルのメモとして付与する。
  if (definition.name === STANAVI_DB.SHEETS.BASIC) {
    const notes = getBasicDatabaseHeaderNotes_();
    Object.keys(notes).forEach(function(header) {
      const col = headerMap[header];
      if (col) sheet.getRange(STANAVI_DB.HEADER_ROW, col).setNote(notes[header]);
    });
  }
}

function setColumnFormatByHeader_(sheet, headerMap, header, format, rowCount) {
  const col = headerMap[header];
  if (!col) return;
  sheet.getRange(STANAVI_DB.DATA_START_ROW, col, rowCount, 1).setNumberFormat(format);
}

function setListValidationByHeader_(sheet, headerMap, header, values, rowCount) {
  const col = headerMap[header];
  if (!col) return;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .setHelpText('ワークベンチ保存時はこの候補値に統一します。')
    .build();
  sheet.getRange(STANAVI_DB.DATA_START_ROW, col, rowCount, 1).setDataValidation(rule);
}

function getBasicDatabaseHeaderNotes_() {
  return {
    'スタジオID': '箱1つにつき1つの固定ID。例: ST00001',
    'スタジオ名': '独立して料金・条件を見て借りられる箱名まで含める。',
    '公式URL': '箱別ページがある場合は箱別URLを優先。',
    '検索エリア': '公開検索で使用する地域分類。',
    '住所': '公式住所を一続きで保持。',
    '広さ数値': '公式に明記された検索利用可能な数値のみ。㎡。',
    '広さ公式表記': '約、階別、複数面積など公式表現を保持。',
    '天井高数値': '公式に明記された検索利用可能な数値のみ。m。',
    '天井高公式表記': '梁下、最高部、約表記など公式表現を保持。',
    '利用人数種別': '最大・定員・推奨・目安を区別。',
    '利用人数下限': '確定数値がある場合のみ。',
    '利用人数上限': '確定数値がある場合のみ。',
    '利用人数公式表記': '公式の意味を変えずに保持。',
    'レコード状態': '削除せず状態で管理する。',
    '審査状態': '基本DB到達時点で第一次チェック通過済み。',
    '主取得元URL': '主に確認した公式ページ。',
    '最終確認日': '情報内容を最後に確認した日。',
    '最新更新ID': '更新履歴・更新差分を結ぶID。'
  };
}

/**
 * v2適用専用。
 * 既存データを削除せず、列形式・入力規則・見出しメモを更新する。
 */
function applyStanaviDatabaseColumnDefinitions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const definitions = getStanaviDatabaseDefinitions_();
  definitions.forEach(function(definition) {
    const sheet = ss.getSheetByName(definition.name);
    if (!sheet) throw new Error('不足シート: ' + definition.name);
    setupStanaviSheet_(sheet, definition);
  });
  initializeStanaviSettings_(ss);
  SpreadsheetApp.flush();
  ss.toast('列順・保存形式・入力規則を反映しました。既存データは削除していません。', 'スタナビデータベース', 8);
}

/**
 * ================================================================
 * スタナビ新DB骨格 v3
 * アクセス情報・料金情報の個別保存API
 * ================================================================
 *
 * HTMLワークベンチから google.script.run で呼び出す想定。
 * 正本シートを直接編集せず、対象レコードだけを追加・更新・無効化する。
 */

/**
 * v3適用確認。
 * 既存データは変更せず、必要シートと列を確認して構造バージョンを更新する。
 */
function applyStanaviChildRecordSaveFunctions() {
  const result = checkStanaviDatabaseStructure();
  if (!result.ok) {
    throw new Error('DB構造に差異があります。先に構造を修正してください。');
  }

  setStanaviSetting_('DB構造バージョン', '3', 'アクセス・料金の個別保存API対応');
  writeStanaviProcessLog_('構造更新', '', '成功', 'v3 個別保存APIを有効化', getStanaviCurrentActor_());

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'アクセス情報・料金情報の個別保存処理を有効化しました。',
    'スタナビデータベース',
    8
  );
}

/**
 * アクセス情報を1件だけ追加または更新する。
 *
 * payload例:
 * {
 *   accessId: '',              // 新規は空欄
 *   studioId: 'ST00001',
 *   stationName: '渋谷駅',
 *   lineName: 'JR山手線',
 *   walkMinutes: 7,
 *   isRepresentative: true,
 *   displayOrder: 1,
 *   actor: '管理者',
 *   reason: '公式アクセスページ確認'
 * }
 */
function saveStanaviAccessRecord(payload) {
  return withStanaviDocumentLock_(function() {
    const input = normalizeStanaviAccessPayload_(payload);
    const studio = getStanaviBasicStudio_(input.studioId);
    const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.ACCESS);
    const headers = getStanaviHeaderMap_(sheet);
    const now = new Date();
    const actor = input.actor || getStanaviCurrentActor_();
    const isNew = !input.accessId;
    const accessId = isNew ? generateStanaviSequentialId_(sheet, 'アクセスID', 'AC', 5) : input.accessId;
    const existing = isNew ? null : findStanaviRecordById_(sheet, 'アクセスID', accessId);

    if (!isNew && !existing) {
      throw new Error('更新対象のアクセス情報が見つかりません: ' + accessId);
    }
    if (existing && String(existing.values[headers['スタジオID'] - 1]) !== input.studioId) {
      throw new Error('アクセス情報のスタジオIDは変更できません。');
    }

    validateUniqueStanaviAccess_(sheet, headers, input, accessId);

    const updateId = generateStanaviUpdateId_();
    const previous = existing ? existing.values.slice() : new Array(sheet.getLastColumn()).fill('');
    const next = previous.slice();

    setStanaviValueByHeader_(next, headers, 'アクセスID', accessId);
    setStanaviValueByHeader_(next, headers, 'スタジオID', input.studioId);
    setStanaviValueByHeader_(next, headers, 'スタジオ名', studio.studioName);
    setStanaviValueByHeader_(next, headers, '駅名', input.stationName);
    setStanaviValueByHeader_(next, headers, '路線名', input.lineName);
    setStanaviValueByHeader_(next, headers, '徒歩分数', input.walkMinutes);
    setStanaviValueByHeader_(next, headers, '代表駅指定', input.isRepresentative ? 'TRUE' : 'FALSE');
    setStanaviValueByHeader_(next, headers, '表示順', input.displayOrder);
    setStanaviValueByHeader_(next, headers, 'レコード状態', '有効');
    setStanaviValueByHeader_(next, headers, '最終更新日時', now);
    setStanaviValueByHeader_(next, headers, '最新更新ID', updateId);

    const targetRow = existing ? existing.row : Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
    sheet.getRange(targetRow, 1, 1, next.length).setValues([next]);

    const diffs = buildStanaviRowDiffs_(
      previous,
      next,
      getStanaviHeaders_(sheet),
      ['最終更新日時', '最新更新ID']
    );

    if (input.isRepresentative) {
      const representativeDiffs = clearOtherRepresentativeAccess_(
        sheet,
        headers,
        input.studioId,
        accessId,
        updateId,
        now
      );
      Array.prototype.push.apply(diffs, representativeDiffs);
    }

    writeStanaviUpdateUnit_(
      updateId,
      input.studioId,
      studio.studioName,
      now,
      actor,
      input.reason || (isNew ? 'アクセス情報追加' : 'アクセス情報更新'),
      'ワークベンチ',
      '成功'
    );
    writeStanaviDiffRows_(updateId, input.studioId, 'アクセス情報', accessId, diffs);
    writeStanaviProcessLog_('アクセス保存', accessId, '成功', isNew ? '新規追加' : '個別更新', actor);

    return {
      ok: true,
      accessId: accessId,
      updateId: updateId,
      message: isNew ? 'アクセス情報を追加しました。' : 'アクセス情報を更新しました。'
    };
  });
}

/**
 * アクセス情報を物理削除せず、対象IDだけ無効化する。
 */
function disableStanaviAccessRecord(accessId, actor, reason) {
  return disableStanaviChildRecord_(
    STANAVI_DB.SHEETS.ACCESS,
    'アクセスID',
    accessId,
    'アクセス情報',
    actor,
    reason || 'アクセス情報無効化'
  );
}

/**
 * 料金情報を1件だけ追加または更新する。
 *
 * payload例:
 * {
 *   priceId: '',               // 新規は空欄
 *   studioId: 'ST00001',
 *   priceType: 'ムービー',
 *   hourlyPrice: 25000,
 *   minimumHours: 3,
 *   officialText: 'ムービー 25,000円/h、最低3時間',
 *   actor: '管理者',
 *   reason: '公式料金改定'
 * }
 */
function saveStanaviPriceRecord(payload) {
  return withStanaviDocumentLock_(function() {
    const input = normalizeStanaviPricePayload_(payload);
    const studio = getStanaviBasicStudio_(input.studioId);
    const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PRICE);
    const headers = getStanaviHeaderMap_(sheet);
    const now = new Date();
    const actor = input.actor || getStanaviCurrentActor_();
    const isNew = !input.priceId;
    const priceId = isNew ? generateStanaviSequentialId_(sheet, '料金ID', 'PR', 5) : input.priceId;
    const existing = isNew ? null : findStanaviRecordById_(sheet, '料金ID', priceId);

    if (!isNew && !existing) {
      throw new Error('更新対象の料金情報が見つかりません: ' + priceId);
    }
    if (existing && String(existing.values[headers['スタジオID'] - 1]) !== input.studioId) {
      throw new Error('料金情報のスタジオIDは変更できません。');
    }

    validateUniqueStanaviPrice_(sheet, headers, input, priceId);

    const updateId = generateStanaviUpdateId_();
    const previous = existing ? existing.values.slice() : new Array(sheet.getLastColumn()).fill('');
    const next = previous.slice();

    setStanaviValueByHeader_(next, headers, '料金ID', priceId);
    setStanaviValueByHeader_(next, headers, 'スタジオID', input.studioId);
    setStanaviValueByHeader_(next, headers, 'スタジオ名', studio.studioName);
    setStanaviValueByHeader_(next, headers, '料金区分', input.priceType);
    setStanaviValueByHeader_(next, headers, '通常料金', input.hourlyPrice);
    setStanaviValueByHeader_(next, headers, '最低利用時間', input.minimumHours);
    setStanaviValueByHeader_(next, headers, '公式料金表記', input.officialText);
    setStanaviValueByHeader_(next, headers, 'レコード状態', '有効');
    setStanaviValueByHeader_(next, headers, '最終更新日時', now);
    setStanaviValueByHeader_(next, headers, '最新更新ID', updateId);

    const targetRow = existing ? existing.row : Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
    sheet.getRange(targetRow, 1, 1, next.length).setValues([next]);

    const diffs = buildStanaviRowDiffs_(
      previous,
      next,
      getStanaviHeaders_(sheet),
      ['最終更新日時', '最新更新ID']
    );

    writeStanaviUpdateUnit_(
      updateId,
      input.studioId,
      studio.studioName,
      now,
      actor,
      input.reason || (isNew ? '料金情報追加' : '料金情報更新'),
      'ワークベンチ',
      '成功'
    );
    writeStanaviDiffRows_(updateId, input.studioId, '料金情報', priceId, diffs);
    writeStanaviProcessLog_('料金保存', priceId, '成功', isNew ? '新規追加' : '個別更新', actor);

    return {
      ok: true,
      priceId: priceId,
      updateId: updateId,
      message: isNew ? '料金情報を追加しました。' : '料金情報を更新しました。'
    };
  });
}

/**
 * 料金情報を物理削除せず、対象IDだけ無効化する。
 */
function disableStanaviPriceRecord(priceId, actor, reason) {
  return disableStanaviChildRecord_(
    STANAVI_DB.SHEETS.PRICE,
    '料金ID',
    priceId,
    '料金情報',
    actor,
    reason || '料金情報無効化'
  );
}

/**
 * ワークベンチ表示用。スタジオ1件のアクセス・料金をまとめて返す。
 */
function getStanaviAccessAndPriceForWorkbench(studioId) {
  const studio = getStanaviBasicStudio_(String(studioId || '').trim());
  return {
    studio: studio,
    access: getStanaviChildRows_(STANAVI_DB.SHEETS.ACCESS, studio.studioId),
    prices: getStanaviChildRows_(STANAVI_DB.SHEETS.PRICE, studio.studioId)
  };
}

function normalizeStanaviAccessPayload_(payload) {
  const value = payload || {};
  const studioId = String(value.studioId || '').trim();
  const stationName = String(value.stationName || '').trim();
  const lineName = String(value.lineName || '').trim();
  const walkMinutes = Number(value.walkMinutes);
  const displayOrder = value.displayOrder === '' || value.displayOrder == null
    ? 1
    : Number(value.displayOrder);

  if (!studioId) throw new Error('スタジオIDは必須です。');
  if (!stationName) throw new Error('駅名は必須です。');
  if (!lineName) throw new Error('路線名は必須です。');
  if (!Number.isInteger(walkMinutes) || walkMinutes < 0 || walkMinutes > 180) {
    throw new Error('徒歩分数は0〜180の整数で入力してください。');
  }
  if (!Number.isInteger(displayOrder) || displayOrder < 1) {
    throw new Error('表示順は1以上の整数で入力してください。');
  }

  return {
    accessId: String(value.accessId || '').trim(),
    studioId: studioId,
    stationName: stationName,
    lineName: lineName,
    walkMinutes: walkMinutes,
    isRepresentative: value.isRepresentative === true || String(value.isRepresentative).toUpperCase() === 'TRUE',
    displayOrder: displayOrder,
    actor: String(value.actor || '').trim(),
    reason: String(value.reason || '').trim()
  };
}

function normalizeStanaviPricePayload_(payload) {
  const value = payload || {};
  const studioId = String(value.studioId || '').trim();
  const priceType = String(value.priceType || '').trim();
  const hourlyPrice = value.hourlyPrice === '' || value.hourlyPrice == null
    ? ''
    : Number(value.hourlyPrice);
  const minimumHours = value.minimumHours === '' || value.minimumHours == null
    ? ''
    : Number(value.minimumHours);
  const officialText = String(value.officialText || '').trim();

  if (!studioId) throw new Error('スタジオIDは必須です。');
  if (['スチール', 'ムービー'].indexOf(priceType) === -1) {
    throw new Error('料金区分は「スチール」または「ムービー」です。');
  }
  if (hourlyPrice !== '' && (!Number.isInteger(hourlyPrice) || hourlyPrice < 0)) {
    throw new Error('通常料金は0以上の整数、または空欄にしてください。');
  }
  if (minimumHours !== '' && (!Number.isFinite(minimumHours) || minimumHours <= 0 || minimumHours > 168)) {
    throw new Error('最低利用時間は0より大きい数値、または空欄にしてください。');
  }
  if (hourlyPrice === '' && !officialText) {
    throw new Error('通常料金が空欄の場合は、公式料金表記を入力してください。');
  }

  return {
    priceId: String(value.priceId || '').trim(),
    studioId: studioId,
    priceType: priceType,
    hourlyPrice: hourlyPrice,
    minimumHours: minimumHours,
    officialText: officialText,
    actor: String(value.actor || '').trim(),
    reason: String(value.reason || '').trim()
  };
}

function validateUniqueStanaviAccess_(sheet, headers, input, currentId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return;
  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues();

  values.forEach(function(row) {
    const id = String(row[headers['アクセスID'] - 1] || '');
    if (!id || id === currentId) return;
    if (String(row[headers['レコード状態'] - 1]) !== '有効') return;
    if (String(row[headers['スタジオID'] - 1]) !== input.studioId) return;
    if (String(row[headers['駅名'] - 1]).trim() === input.stationName &&
        String(row[headers['路線名'] - 1]).trim() === input.lineName) {
      throw new Error('同じスタジオに同一の駅・路線がすでに登録されています。');
    }
  });
}

function validateUniqueStanaviPrice_(sheet, headers, input, currentId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return;
  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues();

  values.forEach(function(row) {
    const id = String(row[headers['料金ID'] - 1] || '');
    if (!id || id === currentId) return;
    if (String(row[headers['レコード状態'] - 1]) !== '有効') return;
    if (String(row[headers['スタジオID'] - 1]) !== input.studioId) return;
    if (String(row[headers['料金区分'] - 1]) === input.priceType) {
      throw new Error('同じスタジオの「' + input.priceType + '」料金はすでに登録されています。');
    }
  });
}

function clearOtherRepresentativeAccess_(sheet, headers, studioId, currentAccessId, updateId, now) {
  const lastRow = sheet.getLastRow();
  const diffs = [];
  if (lastRow < STANAVI_DB.DATA_START_ROW) return diffs;

  const rowCount = lastRow - STANAVI_DB.DATA_START_ROW + 1;
  const values = sheet.getRange(STANAVI_DB.DATA_START_ROW, 1, rowCount, sheet.getLastColumn()).getValues();
  values.forEach(function(row, index) {
    const accessId = String(row[headers['アクセスID'] - 1] || '');
    if (!accessId || accessId === currentAccessId) return;
    if (String(row[headers['スタジオID'] - 1]) !== studioId) return;
    if (String(row[headers['レコード状態'] - 1]) !== '有効') return;
    if (String(row[headers['代表駅指定'] - 1]).toUpperCase() !== 'TRUE') return;

    const sheetRow = STANAVI_DB.DATA_START_ROW + index;
    sheet.getRange(sheetRow, headers['代表駅指定']).setValue('FALSE');
    sheet.getRange(sheetRow, headers['最終更新日時']).setValue(now);
    sheet.getRange(sheetRow, headers['最新更新ID']).setValue(updateId);
    diffs.push({
      targetRecordId: accessId,
      item: '代表駅指定',
      before: 'TRUE',
      after: 'FALSE',
      changeType: '更新'
    });
  });
  return diffs;
}

function disableStanaviChildRecord_(sheetName, idHeader, recordId, targetType, actor, reason) {
  return withStanaviDocumentLock_(function() {
    const id = String(recordId || '').trim();
    if (!id) throw new Error(idHeader + 'は必須です。');

    const sheet = getStanaviRequiredSheet_(sheetName);
    const headers = getStanaviHeaderMap_(sheet);
    const existing = findStanaviRecordById_(sheet, idHeader, id);
    if (!existing) throw new Error('対象データが見つかりません: ' + id);

    const studioId = String(existing.values[headers['スタジオID'] - 1]);
    const studioName = String(existing.values[headers['スタジオ名'] - 1]);
    const currentState = String(existing.values[headers['レコード状態'] - 1]);
    if (currentState === '無効') {
      return { ok: true, recordId: id, message: 'すでに無効です。' };
    }

    const updateId = generateStanaviUpdateId_();
    const now = new Date();
    const currentActor = String(actor || '').trim() || getStanaviCurrentActor_();

    sheet.getRange(existing.row, headers['レコード状態']).setValue('無効');
    sheet.getRange(existing.row, headers['最終更新日時']).setValue(now);
    sheet.getRange(existing.row, headers['最新更新ID']).setValue(updateId);

    writeStanaviUpdateUnit_(
      updateId,
      studioId,
      studioName,
      now,
      currentActor,
      String(reason || '').trim() || targetType + '無効化',
      'ワークベンチ',
      '成功'
    );
    writeStanaviDiffRows_(updateId, studioId, targetType, id, [{
      item: 'レコード状態',
      before: currentState,
      after: '無効',
      changeType: '無効化'
    }]);
    writeStanaviProcessLog_(targetType + '無効化', id, '成功', '物理削除せず無効化', currentActor);

    return { ok: true, recordId: id, updateId: updateId, message: targetType + 'を無効化しました。' };
  });
}

function getStanaviBasicStudio_(studioId) {
  if (!studioId) throw new Error('スタジオIDは必須です。');
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.BASIC);
  const headers = getStanaviHeaderMap_(sheet);
  const record = findStanaviRecordById_(sheet, 'スタジオID', studioId);
  if (!record) throw new Error('基本DBにスタジオが見つかりません: ' + studioId);

  return {
    studioId: studioId,
    studioName: String(record.values[headers['スタジオ名'] - 1] || ''),
    officialUrl: String(record.values[headers['公式URL'] - 1] || ''),
    recordState: String(record.values[headers['レコード状態'] - 1] || '')
  };
}

function getStanaviChildRows_(sheetName, studioId) {
  const sheet = getStanaviRequiredSheet_(sheetName);
  const headers = getStanaviHeaders_(sheet);
  const map = getStanaviHeaderMap_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return [];

  return sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues().filter(function(row) {
    return String(row[map['スタジオID'] - 1]) === studioId;
  }).map(function(row) {
    const item = {};
    headers.forEach(function(header, index) {
      item[header] = row[index];
    });
    return item;
  });
}

function getStanaviRequiredSheet_(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error('必要なシートがありません: ' + sheetName);
  return sheet;
}

function getStanaviHeaders_(sheet) {
  return sheet.getRange(STANAVI_DB.HEADER_ROW, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
}

function getStanaviHeaderMap_(sheet) {
  const map = {};
  getStanaviHeaders_(sheet).forEach(function(header, index) {
    if (header) map[header] = index + 1;
  });
  return map;
}

function setStanaviValueByHeader_(row, headerMap, header, value) {
  const column = headerMap[header];
  if (!column) throw new Error('必要な列がありません: ' + header);
  row[column - 1] = value;
}

function findStanaviRecordById_(sheet, idHeader, recordId) {
  const headers = getStanaviHeaderMap_(sheet);
  const idColumn = headers[idHeader];
  if (!idColumn) throw new Error('ID列がありません: ' + idHeader);
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return null;

  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues();

  for (let i = 0; i < values.length; i++) {
    if (String(values[i][idColumn - 1]) === String(recordId)) {
      return { row: STANAVI_DB.DATA_START_ROW + i, values: values[i] };
    }
  }
  return null;
}

function generateStanaviSequentialId_(sheet, idHeader, prefix, digits) {
  const headers = getStanaviHeaderMap_(sheet);
  const idColumn = headers[idHeader];
  if (!idColumn) throw new Error('ID列がありません: ' + idHeader);
  const lastRow = sheet.getLastRow();
  let maxNumber = 0;

  if (lastRow >= STANAVI_DB.DATA_START_ROW) {
    const values = sheet.getRange(
      STANAVI_DB.DATA_START_ROW,
      idColumn,
      lastRow - STANAVI_DB.DATA_START_ROW + 1,
      1
    ).getDisplayValues();
    values.forEach(function(row) {
      const match = String(row[0] || '').match(new RegExp('^' + prefix + '(\\d+)$'));
      if (match) maxNumber = Math.max(maxNumber, Number(match[1]));
    });
  }

  return prefix + String(maxNumber + 1).padStart(digits, '0');
}

function generateStanaviUpdateId_() {
  const time = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyyMMddHHmmss');
  return 'UP' + time + Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
}

function generateStanaviLogId_() {
  const time = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyyMMddHHmmss');
  return 'LG' + time + Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase();
}

function generateStanaviDiffId_() {
  const time = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyyMMddHHmmss');
  return 'DF' + time + Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase();
}

function buildStanaviRowDiffs_(beforeRow, afterRow, headers, ignoredHeaders) {
  const ignored = ignoredHeaders || [];
  const diffs = [];
  headers.forEach(function(header, index) {
    if (!header || ignored.indexOf(header) !== -1) return;
    const before = normalizeStanaviDiffValue_(beforeRow[index]);
    const after = normalizeStanaviDiffValue_(afterRow[index]);
    if (before === after) return;
    diffs.push({
      item: header,
      before: before,
      after: after,
      changeType: before === '' ? '追加' : (after === '' ? '削除' : '更新')
    });
  });
  return diffs;
}

function normalizeStanaviDiffValue_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  }
  if (value === null || value === undefined) return '';
  return String(value);
}

function writeStanaviUpdateUnit_(updateId, studioId, studioName, now, actor, reason, source, result) {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.UPDATE);
  sheet.appendRow([updateId, studioId, studioName, now, actor, reason, source, result]);
}

function writeStanaviDiffRows_(updateId, studioId, targetType, defaultRecordId, diffs) {
  if (!diffs || !diffs.length) return;
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.DIFF);
  const rows = diffs.map(function(diff) {
    return [
      generateStanaviDiffId_(),
      updateId,
      studioId,
      targetType,
      diff.targetRecordId || defaultRecordId,
      diff.item,
      diff.before,
      diff.after,
      diff.changeType
    ];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function writeStanaviProcessLog_(processType, targetId, result, message, actor) {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PROCESS_LOG);
  const row = Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
  const values = [
    generateStanaviLogId_(),
    new Date(),
    processType,
    targetId,
    result,
    message,
    actor || getStanaviCurrentActor_()
  ];
  /* WB用の旧入力規則を処理ログへ引き継がせない。 */
  const range = sheet.getRange(row, 1, 1, values.length);
  range.clearDataValidations();
  range.setValues([values]);
}

function getStanaviCurrentActor_() {
  try {
    return Session.getActiveUser().getEmail() || '管理者';
  } catch (error) {
    return '管理者';
  }
}

function withStanaviDocumentLock_(callback) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

function setStanaviSetting_(name, value, description) {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.SETTINGS);
  const lastRow = sheet.getLastRow();
  if (lastRow >= STANAVI_DB.DATA_START_ROW) {
    const values = sheet.getRange(
      STANAVI_DB.DATA_START_ROW,
      1,
      lastRow - STANAVI_DB.DATA_START_ROW + 1,
      3
    ).getValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]) === name) {
        sheet.getRange(STANAVI_DB.DATA_START_ROW + i, 2, 1, 2)
          .setValues([[value, description || values[i][2]]]);
        return;
      }
    }
  }
  sheet.appendRow([name, value, description || '']);
}

/**
 * ================================================================
 * v4 個別保存の安全テスト
 * ================================================================
 *
 * テスト内容:
 * 1. テスト用スタジオを一時作成
 * 2. 駅情報を2件追加
 * 3. 1件目の徒歩分数だけ変更
 * 4. 2件目が消えず、内容も変わっていないことを確認
 * 5. テスト用データとテストで生じた履歴を後片付け
 */
function applyStanaviAccessIndividualSaveTest() {
  const result = checkStanaviDatabaseStructure();
  if (!result.ok) {
    throw new Error('DB構造に差異があります。先に構造を修正してください。');
  }

  setStanaviSetting_('DB構造バージョン', '4', 'アクセス情報の個別保存テスト対応');
  SpreadsheetApp.getActiveSpreadsheet().toast(
    '駅情報の個別保存テスト関数を追加しました。',
    'スタナビデータベース',
    6
  );
}

/**
 * GAS画面から直接実行する専用テスト関数。
 * 実データは変更せず、テストデータは最後に削除する。
 */
function testStanaviAccessIndividualSave() {
  const ui = SpreadsheetApp.getUi();
  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  const studioId = 'STTEST' + suffix;
  const studioName = '【動作確認用】駅個別保存テスト';
  const actor = 'スタナビ自動テスト';
  const createdAccessIds = [];

  try {
    createTemporaryStanaviBasicStudio_(studioId, studioName);

    const first = saveStanaviAccessRecord({
      studioId: studioId,
      stationName: 'テスト中央駅',
      lineName: 'テスト本線',
      walkMinutes: 5,
      isRepresentative: true,
      displayOrder: 1,
      actor: actor,
      reason: '駅個別保存テスト・1駅目追加'
    });
    createdAccessIds.push(first.accessId);

    const second = saveStanaviAccessRecord({
      studioId: studioId,
      stationName: 'テスト東駅',
      lineName: 'テスト支線',
      walkMinutes: 12,
      isRepresentative: false,
      displayOrder: 2,
      actor: actor,
      reason: '駅個別保存テスト・2駅目追加'
    });
    createdAccessIds.push(second.accessId);

    saveStanaviAccessRecord({
      accessId: first.accessId,
      studioId: studioId,
      stationName: 'テスト中央駅',
      lineName: 'テスト本線',
      walkMinutes: 7,
      isRepresentative: true,
      displayOrder: 1,
      actor: actor,
      reason: '駅個別保存テスト・1駅目だけ徒歩変更'
    });

    const rows = getStanaviChildRows_(STANAVI_DB.SHEETS.ACCESS, studioId)
      .filter(function(row) { return String(row['レコード状態']) === '有効'; });

    const firstAfter = rows.find(function(row) {
      return String(row['アクセスID']) === first.accessId;
    });
    const secondAfter = rows.find(function(row) {
      return String(row['アクセスID']) === second.accessId;
    });

    const issues = [];
    if (rows.length !== 2) issues.push('有効な駅情報が2件ではありません。');
    if (!firstAfter) issues.push('変更対象の1駅目が見つかりません。');
    if (!secondAfter) issues.push('変更していない2駅目が消えています。');
    if (firstAfter && Number(firstAfter['徒歩分数']) !== 7) {
      issues.push('1駅目の徒歩分数が7分へ更新されていません。');
    }
    if (secondAfter && Number(secondAfter['徒歩分数']) !== 12) {
      issues.push('2駅目の徒歩分数が変更されています。');
    }
    if (secondAfter && String(secondAfter['駅名']) !== 'テスト東駅') {
      issues.push('2駅目の駅名が変更されています。');
    }

    if (issues.length) {
      throw new Error(issues.join('\n'));
    }

    ui.alert(
      '駅情報の個別保存テスト',
      '正常です。\n\n1駅目だけ「徒歩5分 → 7分」に更新され、2駅目の「徒歩12分」は消えずに保持されました。\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );

    return { ok: true, message: '駅情報の個別保存テストは正常です。' };
  } catch (error) {
    ui.alert(
      '駅情報の個別保存テスト',
      '異常を検出しました。\n\n' + error.message + '\n\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );
    throw error;
  } finally {
    cleanupStanaviAccessTestData_(studioId, createdAccessIds, actor);
  }
}

function createTemporaryStanaviBasicStudio_(studioId, studioName) {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.BASIC);
  const headers = getStanaviHeaderMap_(sheet);
  const row = new Array(sheet.getLastColumn()).fill('');
  const now = new Date();

  setStanaviValueByHeader_(row, headers, 'スタジオID', studioId);
  setStanaviValueByHeader_(row, headers, 'スタジオ名', studioName);
  setStanaviValueByHeader_(row, headers, '公式URL', 'https://example.invalid/stanavi-access-test');
  setStanaviValueByHeader_(row, headers, 'レコード状態', '有効');
  setStanaviValueByHeader_(row, headers, '審査状態', 'R3');
  setStanaviValueByHeader_(row, headers, '最終更新日時', now);
  setStanaviValueByHeader_(row, headers, '最終更新主体', 'GAS');

  const targetRow = Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
  sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
}

function cleanupStanaviAccessTestData_(studioId, accessIds, actor) {
  try {
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.ACCESS, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.BASIC, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.UPDATE, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.DIFF, 'スタジオID', studioId);

    (accessIds || []).forEach(function(accessId) {
      deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.PROCESS_LOG, '対象ID', accessId);
    });
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.PROCESS_LOG, '実行主体', actor);
  } catch (cleanupError) {
    console.error('テストデータの後片付けに失敗しました: ' + cleanupError.message);
  }
}

function deleteStanaviRowsByColumnValue_(sheetName, header, expectedValue) {
  const sheet = getStanaviRequiredSheet_(sheetName);
  const headers = getStanaviHeaderMap_(sheet);
  const column = headers[header];
  if (!column) return;

  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return;

  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    column,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    1
  ).getDisplayValues();

  for (let index = values.length - 1; index >= 0; index--) {
    if (String(values[index][0]) === String(expectedValue)) {
      sheet.deleteRow(STANAVI_DB.DATA_START_ROW + index);
    }
  }
}

/**
 * ================================================================
 * v5 料金情報の個別保存テスト
 * ================================================================
 *
 * テスト内容:
 * 1. テスト用スタジオを一時作成
 * 2. スチール・ムービー料金を各1件追加
 * 3. スチール料金だけ変更
 * 4. ムービー料金が消えず、内容も変わっていないことを確認
 * 5. テスト用データとテストで生じた履歴を後片付け
 */
function applyStanaviPriceIndividualSaveTest() {
  const result = checkStanaviDatabaseStructure();
  if (!result.ok) {
    throw new Error('DB構造に差異があります。先に構造を修正してください。');
  }

  setStanaviSetting_('DB構造バージョン', '5', '料金情報の個別保存テスト対応');
  SpreadsheetApp.getActiveSpreadsheet().toast(
    '料金情報の個別保存テスト関数を追加しました。',
    'スタナビデータベース',
    6
  );
}

/**
 * GAS画面から直接実行する料金専用テスト関数。
 * 実データは変更せず、テストデータは最後に削除する。
 */
function testStanaviPriceIndividualSave() {
  const ui = SpreadsheetApp.getUi();
  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  const studioId = 'STTEST' + suffix;
  const studioName = '【動作確認用】料金個別保存テスト';
  const actor = 'スタナビ自動テスト';
  const createdPriceIds = [];

  try {
    createTemporaryStanaviBasicStudio_(studioId, studioName);

    const still = saveStanaviPriceRecord({
      studioId: studioId,
      priceType: 'スチール',
      hourlyPrice: 20000,
      minimumHours: 2,
      officialText: 'スチール 20,000円／1時間、最低2時間',
      actor: actor,
      reason: '料金個別保存テスト・スチール追加'
    });
    createdPriceIds.push(still.priceId);

    const movie = saveStanaviPriceRecord({
      studioId: studioId,
      priceType: 'ムービー',
      hourlyPrice: 25000,
      minimumHours: 3,
      officialText: 'ムービー 25,000円／1時間、最低3時間',
      actor: actor,
      reason: '料金個別保存テスト・ムービー追加'
    });
    createdPriceIds.push(movie.priceId);

    saveStanaviPriceRecord({
      priceId: still.priceId,
      studioId: studioId,
      priceType: 'スチール',
      hourlyPrice: 22000,
      minimumHours: 2,
      officialText: 'スチール 22,000円／1時間、最低2時間',
      actor: actor,
      reason: '料金個別保存テスト・スチール料金だけ変更'
    });

    const rows = getStanaviChildRows_(STANAVI_DB.SHEETS.PRICE, studioId)
      .filter(function(row) { return String(row['レコード状態']) === '有効'; });

    const stillAfter = rows.find(function(row) {
      return String(row['料金ID']) === still.priceId;
    });
    const movieAfter = rows.find(function(row) {
      return String(row['料金ID']) === movie.priceId;
    });

    const issues = [];
    if (rows.length !== 2) issues.push('有効な料金情報が2件ではありません。');
    if (!stillAfter) issues.push('変更対象のスチール料金が見つかりません。');
    if (!movieAfter) issues.push('変更していないムービー料金が消えています。');
    if (stillAfter && Number(stillAfter['通常料金']) !== 22000) {
      issues.push('スチール料金が22,000円へ更新されていません。');
    }
    if (stillAfter && Number(stillAfter['最低利用時間']) !== 2) {
      issues.push('スチール最低利用時間が変更されています。');
    }
    if (movieAfter && Number(movieAfter['通常料金']) !== 25000) {
      issues.push('ムービー料金が変更されています。');
    }
    if (movieAfter && Number(movieAfter['最低利用時間']) !== 3) {
      issues.push('ムービー最低利用時間が変更されています。');
    }
    if (movieAfter && String(movieAfter['料金区分']) !== 'ムービー') {
      issues.push('ムービー料金区分が変更されています。');
    }

    if (issues.length) {
      throw new Error(issues.join('\n'));
    }

    ui.alert(
      '料金情報の個別保存テスト',
      '正常です。\n\nスチール料金だけ「20,000円 → 22,000円」に更新され、ムービー料金「25,000円・最低3時間」は消えずに保持されました。\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );

    return { ok: true, message: '料金情報の個別保存テストは正常です。' };
  } catch (error) {
    ui.alert(
      '料金情報の個別保存テスト',
      '異常を検出しました。\n\n' + error.message + '\n\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );
    throw error;
  } finally {
    cleanupStanaviPriceTestData_(studioId, createdPriceIds, actor);
  }
}

function cleanupStanaviPriceTestData_(studioId, priceIds, actor) {
  try {
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.PRICE, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.BASIC, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.UPDATE, 'スタジオID', studioId);
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.DIFF, 'スタジオID', studioId);

    (priceIds || []).forEach(function(priceId) {
      deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.PROCESS_LOG, '対象ID', priceId);
    });
    deleteStanaviRowsByColumnValue_(STANAVI_DB.SHEETS.PROCESS_LOG, '実行主体', actor);
  } catch (cleanupError) {
    console.error('料金テストデータの後片付けに失敗しました: ' + cleanupError.message);
  }
}

/**
 * ================================================================
 * v7 タグ辞書・スタジオタグの安全保存
 * ================================================================
 */

/**
 * v7機構を有効化する。
 */
function applyStanaviTagSaveFunctions() {
  const result = checkStanaviDatabaseStructure();
  if (!result.ok) {
    throw new Error('DB構造に差異があります。先に構造を修正してください。');
  }

  setStanaviSetting_('DB構造バージョン', '7', 'タグ辞書・スタジオタグの個別保存対応');
  writeStanaviProcessLog_(
    '構造更新',
    '',
    '成功',
    'v7 タグ辞書・スタジオタグ保存APIを有効化',
    getStanaviCurrentActor_()
  );

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'タグ辞書・スタジオタグの個別保存処理を有効化しました。',
    'スタナビデータベース',
    8
  );
}

/**
 * タグ辞書を1件だけ追加または更新する。
 * 自由入力タグをスタジオへ直接付与せず、必ず先に辞書へ登録する。
 */
function saveStanaviTagMasterRecord(payload) {
  return withStanaviDocumentLock_(function() {
    const input = normalizeStanaviTagMasterPayload_(payload);
    const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.TAG_MASTER);
    const headers = getStanaviHeaderMap_(sheet);
    const isNew = !input.tagId;
    const tagId = isNew
      ? generateStanaviSequentialId_(sheet, 'タグID', 'TG', 5)
      : input.tagId;
    const existing = isNew ? null : findStanaviRecordById_(sheet, 'タグID', tagId);

    if (!isNew && !existing) {
      throw new Error('更新対象のタグが見つかりません: ' + tagId);
    }

    validateUniqueStanaviTagName_(sheet, headers, input.standardTagName, tagId);
    validateStanaviParentTag_(sheet, headers, input.parentTagId, tagId);

    const previous = existing
      ? existing.values.slice()
      : new Array(sheet.getLastColumn()).fill('');
    const next = previous.slice();

    setStanaviValueByHeader_(next, headers, 'タグID', tagId);
    setStanaviValueByHeader_(next, headers, '標準タグ名', input.standardTagName);
    setStanaviValueByHeader_(next, headers, '内部分類', input.internalCategory);
    setStanaviValueByHeader_(next, headers, '親タグID', input.parentTagId);
    setStanaviValueByHeader_(next, headers, '同義語・表記揺れ', input.synonyms);
    setStanaviValueByHeader_(next, headers, '統合禁止語', input.forbiddenMergeTerms);
    setStanaviValueByHeader_(next, headers, '検索利用可否', input.searchable);
    setStanaviValueByHeader_(next, headers, 'トッピング表示可否', input.toppingVisible);
    setStanaviValueByHeader_(next, headers, 'カード表示可否', input.cardVisible);
    setStanaviValueByHeader_(next, headers, '内部評価可否', input.internalScoring);
    setStanaviValueByHeader_(next, headers, '表示優先度', input.displayPriority);
    setStanaviValueByHeader_(next, headers, 'タグ状態', input.tagStatus);

    const targetRow = existing
      ? existing.row
      : Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
    sheet.getRange(targetRow, 1, 1, next.length).setValues([next]);

    writeStanaviProcessLog_(
      'タグ辞書保存',
      tagId,
      '成功',
      isNew ? '標準タグ新規追加' : '標準タグ個別更新',
      input.actor || getStanaviCurrentActor_()
    );

    return {
      ok: true,
      tagId: tagId,
      message: isNew ? '標準タグを追加しました。' : '標準タグを更新しました。'
    };
  });
}

/**
 * 辞書に存在する有効タグだけを、スタジオへ1件付与または更新する。
 */
function saveStanaviStudioTagRecord(payload) {
  return withStanaviDocumentLock_(function() {
    const input = normalizeStanaviStudioTagPayload_(payload);
    const studio = getStanaviBasicStudio_(input.studioId);
    const tag = getStanaviActiveTagMaster_(input.tagId);
    const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.STUDIO_TAG);
    const headers = getStanaviHeaderMap_(sheet);
    const now = new Date();
    const actor = input.actor || getStanaviCurrentActor_();
    const isNew = !input.assignmentId;
    const assignmentId = isNew
      ? generateStanaviSequentialId_(sheet, '付与ID', 'STG', 5)
      : input.assignmentId;
    const existing = isNew
      ? null
      : findStanaviRecordById_(sheet, '付与ID', assignmentId);

    if (!isNew && !existing) {
      throw new Error('更新対象のタグ付与情報が見つかりません: ' + assignmentId);
    }
    if (existing && String(existing.values[headers['スタジオID'] - 1]) !== input.studioId) {
      throw new Error('タグ付与情報のスタジオIDは変更できません。');
    }

    validateUniqueStanaviStudioTag_(
      sheet,
      headers,
      input.studioId,
      input.tagId,
      assignmentId
    );

    const updateId = generateStanaviUpdateId_();
    const previous = existing
      ? existing.values.slice()
      : new Array(sheet.getLastColumn()).fill('');
    const next = previous.slice();

    setStanaviValueByHeader_(next, headers, '付与ID', assignmentId);
    setStanaviValueByHeader_(next, headers, 'スタジオID', input.studioId);
    setStanaviValueByHeader_(next, headers, 'スタジオ名', studio.studioName);
    setStanaviValueByHeader_(next, headers, 'タグID', tag.tagId);
    setStanaviValueByHeader_(next, headers, '標準タグ名', tag.standardTagName);
    setStanaviValueByHeader_(next, headers, '公式根拠', input.officialEvidence);
    setStanaviValueByHeader_(next, headers, '確認状態', input.confirmationStatus);
    setStanaviValueByHeader_(next, headers, 'レコード状態', '有効');
    setStanaviValueByHeader_(next, headers, '最終更新日時', now);
    setStanaviValueByHeader_(next, headers, '最新更新ID', updateId);

    const targetRow = existing
      ? existing.row
      : Math.max(sheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
    sheet.getRange(targetRow, 1, 1, next.length).setValues([next]);

    const diffs = buildStanaviRowDiffs_(
      previous,
      next,
      getStanaviHeaders_(sheet),
      ['最終更新日時', '最新更新ID']
    );

    writeStanaviUpdateUnit_(
      updateId,
      input.studioId,
      studio.studioName,
      now,
      actor,
      input.reason || (isNew ? '標準タグ付与' : 'タグ付与情報更新'),
      'ワークベンチ',
      '成功'
    );
    writeStanaviDiffRows_(
      updateId,
      input.studioId,
      'スタジオタグ',
      assignmentId,
      diffs
    );
    writeStanaviProcessLog_(
      'スタジオタグ保存',
      assignmentId,
      '成功',
      isNew ? '標準タグ付与' : 'タグ付与情報個別更新',
      actor
    );

    return {
      ok: true,
      assignmentId: assignmentId,
      tagId: tag.tagId,
      updateId: updateId,
      message: isNew ? '標準タグを付与しました。' : 'タグ付与情報を更新しました。'
    };
  });
}

/**
 * タグ付与を物理削除せず、対象の付与IDだけ無効化する。
 */
function disableStanaviStudioTagRecord(assignmentId, actor, reason) {
  return disableStanaviChildRecord_(
    STANAVI_DB.SHEETS.STUDIO_TAG,
    '付与ID',
    assignmentId,
    'スタジオタグ',
    actor,
    reason || 'タグ付与無効化'
  );
}

/**
 * ワークベンチ表示用。
 */
function getStanaviTagsForWorkbench(studioId) {
  const studio = getStanaviBasicStudio_(String(studioId || '').trim());
  const tagMasterSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.TAG_MASTER);
  const tagRows = getStanaviSheetObjects_(tagMasterSheet)
    .filter(function(row) {
      return String(row['タグ状態']) === '有効';
    });

  return {
    studio: studio,
    assignedTags: getStanaviChildRows_(
      STANAVI_DB.SHEETS.STUDIO_TAG,
      studio.studioId
    ),
    availableTags: tagRows
  };
}

function normalizeStanaviTagMasterPayload_(payload) {
  const value = payload || {};
  const standardTagName = String(value.standardTagName || '').trim();
  const internalCategory = String(value.internalCategory || '').trim();
  const parentTagId = String(value.parentTagId || '').trim();
  const displayPriority = value.displayPriority === '' || value.displayPriority == null
    ? 100
    : Number(value.displayPriority);

  if (!standardTagName) throw new Error('標準タグ名は必須です。');
  if (!internalCategory) throw new Error('内部分類は必須です。');
  if (!Number.isInteger(displayPriority) || displayPriority < 0) {
    throw new Error('表示優先度は0以上の整数で入力してください。');
  }

  return {
    tagId: String(value.tagId || '').trim(),
    standardTagName: standardTagName,
    internalCategory: internalCategory,
    parentTagId: parentTagId,
    synonyms: String(value.synonyms || '').trim(),
    forbiddenMergeTerms: String(value.forbiddenMergeTerms || '').trim(),
    searchable: normalizeStanaviAllowedValue_(value.searchable, ['可', '不可'], '可'),
    toppingVisible: normalizeStanaviAllowedValue_(value.toppingVisible, ['可', '不可'], '可'),
    cardVisible: normalizeStanaviAllowedValue_(value.cardVisible, ['可', '不可'], '可'),
    internalScoring: normalizeStanaviAllowedValue_(value.internalScoring, ['可', '不可'], '可'),
    displayPriority: displayPriority,
    tagStatus: normalizeStanaviAllowedValue_(value.tagStatus, ['有効', '停止', '統合済み'], '有効'),
    actor: String(value.actor || '').trim()
  };
}

function normalizeStanaviStudioTagPayload_(payload) {
  const value = payload || {};
  const studioId = String(value.studioId || '').trim();
  const tagId = String(value.tagId || '').trim();
  const officialEvidence = String(value.officialEvidence || '').trim();
  const confirmationStatus = String(value.confirmationStatus || '').trim();

  if (!studioId) throw new Error('スタジオIDは必須です。');
  if (!tagId) throw new Error('タグIDは必須です。');
  if (!officialEvidence) throw new Error('公式根拠は必須です。');
  if (!confirmationStatus) throw new Error('確認状態は必須です。');

  return {
    assignmentId: String(value.assignmentId || '').trim(),
    studioId: studioId,
    tagId: tagId,
    officialEvidence: officialEvidence,
    confirmationStatus: confirmationStatus,
    actor: String(value.actor || '').trim(),
    reason: String(value.reason || '').trim()
  };
}

function normalizeStanaviAllowedValue_(value, allowed, defaultValue) {
  const normalized = String(value == null ? '' : value).trim() || defaultValue;
  if (allowed.indexOf(normalized) === -1) {
    throw new Error('許可されていない値です: ' + normalized);
  }
  return normalized;
}

function getStanaviActiveTagMaster_(tagId) {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.TAG_MASTER);
  const headers = getStanaviHeaderMap_(sheet);
  const record = findStanaviRecordById_(sheet, 'タグID', tagId);

  if (!record) {
    throw new Error('タグ辞書に存在しないタグIDです: ' + tagId);
  }

  const status = String(record.values[headers['タグ状態'] - 1]);
  if (status !== '有効') {
    throw new Error('有効ではないタグは付与できません: ' + tagId);
  }

  return {
    tagId: String(record.values[headers['タグID'] - 1]),
    standardTagName: String(record.values[headers['標準タグ名'] - 1])
  };
}

function validateUniqueStanaviTagName_(sheet, headers, tagName, excludedTagId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return;

  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues();

  values.forEach(function(row) {
    const existingTagId = String(row[headers['タグID'] - 1]);
    const existingTagName = String(row[headers['標準タグ名'] - 1]).trim();
    if (
      existingTagId !== String(excludedTagId || '') &&
      existingTagName === tagName
    ) {
      throw new Error('同じ標準タグ名がすでに存在します: ' + tagName);
    }
  });
}

function validateStanaviParentTag_(sheet, headers, parentTagId, selfTagId) {
  if (!parentTagId) return;
  if (parentTagId === selfTagId) {
    throw new Error('タグ自身を親タグには指定できません。');
  }
  const parent = findStanaviRecordById_(sheet, 'タグID', parentTagId);
  if (!parent) {
    throw new Error('親タグIDがタグ辞書に存在しません: ' + parentTagId);
  }
  if (String(parent.values[headers['タグ状態'] - 1]) !== '有効') {
    throw new Error('有効ではないタグを親タグには指定できません。');
  }
}

function validateUniqueStanaviStudioTag_(
  sheet,
  headers,
  studioId,
  tagId,
  excludedAssignmentId
) {
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return;

  const values = sheet.getRange(
    STANAVI_DB.DATA_START_ROW,
    1,
    lastRow - STANAVI_DB.DATA_START_ROW + 1,
    sheet.getLastColumn()
  ).getValues();

  values.forEach(function(row) {
    const assignmentId = String(row[headers['付与ID'] - 1]);
    const rowStudioId = String(row[headers['スタジオID'] - 1]);
    const rowTagId = String(row[headers['タグID'] - 1]);
    const state = String(row[headers['レコード状態'] - 1]);

    if (
      assignmentId !== String(excludedAssignmentId || '') &&
      rowStudioId === studioId &&
      rowTagId === tagId &&
      state === '有効'
    ) {
      throw new Error('同じスタジオへ同じタグを二重付与できません。');
    }
  });
}

function getStanaviSheetObjects_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return [];

  const table = sheet.getRange(
    STANAVI_DB.HEADER_ROW,
    1,
    lastRow - STANAVI_DB.HEADER_ROW + 1,
    lastColumn
  ).getValues();
  const headers = table[0].map(function(header) {
    return String(header == null ? '' : header).trim();
  });
  const values = table.slice(
    Math.max(
      0,
      STANAVI_DB.DATA_START_ROW - STANAVI_DB.HEADER_ROW
    )
  );

  return values
    .filter(function(row) {
      return row.some(function(cell) { return cell !== ''; });
    })
    .map(function(row) {
      const obj = {};
      headers.forEach(function(header, index) {
        obj[header] = row[index];
      });
      return obj;
    });
}

/**
 * GAS画面から直接実行するタグ専用テスト。
 * 1つ目のタグ付与だけを更新しても、2つ目が消えないことを確認する。
 */
function testStanaviTagIndividualSave() {
  const ui = SpreadsheetApp.getUi();
  const suffix = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  const studioId = 'STTEST' + suffix;
  const studioName = '【動作確認用】タグ個別保存テスト';
  const actor = 'スタナビ自動テスト';
  const createdTagIds = [];
  const createdAssignmentIds = [];

  try {
    createTemporaryStanaviBasicStudio_(studioId, studioName);

    const tagOne = saveStanaviTagMasterRecord({
      standardTagName: '【テスト】ヘリンボーン' + suffix,
      internalCategory: '床',
      searchable: '可',
      toppingVisible: '可',
      cardVisible: '可',
      internalScoring: '可',
      displayPriority: 10,
      tagStatus: '有効',
      actor: actor
    });
    createdTagIds.push(tagOne.tagId);

    const tagTwo = saveStanaviTagMasterRecord({
      standardTagName: '【テスト】搬入用EVあり' + suffix,
      internalCategory: '搬入',
      searchable: '可',
      toppingVisible: '可',
      cardVisible: '可',
      internalScoring: '可',
      displayPriority: 20,
      tagStatus: '有効',
      actor: actor
    });
    createdTagIds.push(tagTwo.tagId);

    const first = saveStanaviStudioTagRecord({
      studioId: studioId,
      tagId: tagOne.tagId,
      officialEvidence: 'テスト公式ページA',
      confirmationStatus: '公式確認済み',
      actor: actor,
      reason: 'タグ個別保存テスト・1件目付与'
    });
    createdAssignmentIds.push(first.assignmentId);

    const second = saveStanaviStudioTagRecord({
      studioId: studioId,
      tagId: tagTwo.tagId,
      officialEvidence: 'テスト公式ページB',
      confirmationStatus: '公式確認済み',
      actor: actor,
      reason: 'タグ個別保存テスト・2件目付与'
    });
    createdAssignmentIds.push(second.assignmentId);

    saveStanaviStudioTagRecord({
      assignmentId: first.assignmentId,
      studioId: studioId,
      tagId: tagOne.tagId,
      officialEvidence: 'テスト公式ページA・更新済み',
      confirmationStatus: '人間確認済み',
      actor: actor,
      reason: 'タグ個別保存テスト・1件目だけ根拠更新'
    });

    let nonexistentRejected = false;
    try {
      saveStanaviStudioTagRecord({
        studioId: studioId,
        tagId: 'TG_NOT_EXISTS',
        officialEvidence: '存在しないタグのテスト',
        confirmationStatus: '公式確認済み',
        actor: actor
      });
    } catch (error) {
      nonexistentRejected = true;
    }

    const rows = getStanaviChildRows_(STANAVI_DB.SHEETS.STUDIO_TAG, studioId)
      .filter(function(row) {
        return String(row['レコード状態']) === '有効';
      });

    const firstAfter = rows.find(function(row) {
      return String(row['付与ID']) === first.assignmentId;
    });
    const secondAfter = rows.find(function(row) {
      return String(row['付与ID']) === second.assignmentId;
    });

    const issues = [];
    if (rows.length !== 2) issues.push('有効なタグ付与が2件ではありません。');
    if (!firstAfter) issues.push('変更対象の1件目タグが見つかりません。');
    if (!secondAfter) issues.push('変更していない2件目タグが消えています。');
    if (
      firstAfter &&
      String(firstAfter['公式根拠']) !== 'テスト公式ページA・更新済み'
    ) {
      issues.push('1件目の公式根拠が更新されていません。');
    }
    if (
      firstAfter &&
      String(firstAfter['確認状態']) !== '人間確認済み'
    ) {
      issues.push('1件目の確認状態が更新されていません。');
    }
    if (
      secondAfter &&
      String(secondAfter['公式根拠']) !== 'テスト公式ページB'
    ) {
      issues.push('2件目の公式根拠が変更されています。');
    }
    if (!nonexistentRejected) {
      issues.push('タグ辞書に存在しないタグが付与できてしまいました。');
    }

    if (issues.length) {
      throw new Error(issues.join('\n'));
    }

    ui.alert(
      'タグ情報の個別保存テスト',
      '正常です。\n\n1件目のタグ付与だけが更新され、2件目は消えずに保持されました。\nタグ辞書に存在しないタグの付与も拒否されました。\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );

    return {
      ok: true,
      message: 'タグ情報の個別保存テストは正常です。'
    };
  } catch (error) {
    ui.alert(
      'タグ情報の個別保存テスト',
      '異常を検出しました。\n\n' + error.message + '\n\nテストデータは後片付けします。',
      ui.ButtonSet.OK
    );
    throw error;
  } finally {
    cleanupStanaviTagTestData_(
      studioId,
      createdTagIds,
      createdAssignmentIds,
      actor
    );
  }
}

function cleanupStanaviTagTestData_(
  studioId,
  tagIds,
  assignmentIds,
  actor
) {
  try {
    deleteStanaviRowsByColumnValue_(
      STANAVI_DB.SHEETS.STUDIO_TAG,
      'スタジオID',
      studioId
    );
    deleteStanaviRowsByColumnValue_(
      STANAVI_DB.SHEETS.BASIC,
      'スタジオID',
      studioId
    );
    deleteStanaviRowsByColumnValue_(
      STANAVI_DB.SHEETS.UPDATE,
      'スタジオID',
      studioId
    );
    deleteStanaviRowsByColumnValue_(
      STANAVI_DB.SHEETS.DIFF,
      'スタジオID',
      studioId
    );

    (tagIds || []).forEach(function(tagId) {
      deleteStanaviRowsByColumnValue_(
        STANAVI_DB.SHEETS.TAG_MASTER,
        'タグID',
        tagId
      );
    });
    (assignmentIds || []).forEach(function(assignmentId) {
      deleteStanaviRowsByColumnValue_(
        STANAVI_DB.SHEETS.PROCESS_LOG,
        '対象ID',
        assignmentId
      );
    });
    (tagIds || []).forEach(function(tagId) {
      deleteStanaviRowsByColumnValue_(
        STANAVI_DB.SHEETS.PROCESS_LOG,
        '対象ID',
        tagId
      );
    });
    deleteStanaviRowsByColumnValue_(
      STANAVI_DB.SHEETS.PROCESS_LOG,
      '実行主体',
      actor
    );
  } catch (cleanupError) {
    console.error(
      'タグテストデータの後片付けに失敗しました: ' + cleanupError.message
    );
  }
}

/* ================================================================
 * 最新WB → 既存公開DB_B 接続基盤
 * 公開DB_Aはここでは一切変更しない。
 * ================================================================ */
const STANAVI_WORKFLOW_STATE = Object.freeze({
  REVIEW_WAIT: '審査待', REVIEWING: '審査中', FIRST: '一次確',
  RESEARCH: '再調査', EXCLUDED: '対象外', B_CANDIDATE: '次回候',
  SECOND: '二次確', LIVE: '公開中'
});

function getStanaviWorkflowRecord_(recordId) {
  const record = getStanaviWorkbenchRepositoryRecord(recordId);
  if (!record || !record.ok || !record.recordId) throw new Error('WBレコードを読み込めません。');
  return record;
}

function getStanaviWorkflowValue_(object, headers) {
  return getFirstStanaviWbValue_(object || {}, headers || []);
}

function assertStanaviWorkflowActor_(actor) {
  const value = String(actor || '').trim();
  if (!value) throw new Error('確認者を入力してください。');
  return value;
}

function assertStanaviWorkflowAlertsResolved_(record) {
  if (Number(((record.alertSummary || {}).open) || 0) > 0) throw new Error('未解決アラートがあるため、この工程へ進めません。');
}

function assertStanaviExclusionPin_(pin) {
  const expected = String(PropertiesService.getScriptProperties().getProperty('STANAVI_EXCLUSION_PIN_HASH') || '').trim();
  if (!expected) throw new Error('対象外認証PINが未設定です。認証設定後に実行できます。');
  const actual = sha256StanaviExclusionPin_(String(pin || ''));
  if (actual !== expected) throw new Error('対象外認証PINが一致しません。');
}

function sha256StanaviExclusionPin_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function(byte) { return ('0' + (byte < 0 ? byte + 256 : byte).toString(16)).slice(-2); }).join('');
}

/** 対象レコードのWB状態セルだけを、正式な工程状態の入力規則へそろえる。 */
function ensureStanaviWorkflowStateCellValidation_(recordId) {
  const sheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = getStanaviHeaderMap_(sheet);
  const idColumn = headers['WBレコードID'];
  const stateColumn = headers['WB状態'];
  if (!idColumn || !stateColumn) throw new Error('WB_基本にWBレコードIDまたはWB状態列がありません。');
  const lastRow = sheet.getLastRow();
  const ids = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW, idColumn, lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1, 1).getDisplayValues();
  const index = ids.findIndex(function(row) { return String(row[0] || '').trim() === String(recordId || '').trim(); });
  if (index < 0) throw new Error('WB状態を更新する対象レコードがありません。');
  const cell = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW + index, stateColumn);
  const states = Object.keys(STANAVI_WORKFLOW_STATE).map(function(key) { return STANAVI_WORKFLOW_STATE[key]; });
  cell.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(states, true)
    .setAllowInvalid(false)
    .setHelpText('HTML・ワークベンチ・GAS経由で使用する標準値です。')
    .build());
}

function updateStanaviWorkflowState_(recordId, state, actor, reason, updates) {
  const record = getStanaviWorkflowRecord_(recordId);
  const beforeState = String((record.basic || {})['WB状態'] || '').trim();
  const basicSheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const now = new Date();
  ensureStanaviWorkflowStateCellValidation_(recordId);
  updateStanaviReviewBasicFieldsOnly_(basicSheet, recordId, Object.assign({
    /* 最終更新主体は人名ではなく、入力規則どおり処理経路だけを保存する。 */
    'WB状態': state, '最終更新日時': now, '最終更新主体': 'GAS'
  }, updates || {}));
  writeStanaviProcessLog_('工程状態変更', recordId, '成功', beforeState + ' → ' + state + '｜' + reason, actor);
  return { ok: true, recordId: recordId, beforeState: beforeState, state: state, message: reason };
}

function moveStanaviWorkflowToResearch_(recordId, actor, reason, memo) {
  const reviewer = assertStanaviWorkflowActor_(actor);
  if (!String(reason || '').trim()) throw new Error('再調査理由を入力してください。');
  return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.RESEARCH, reviewer, '要再調査', {
    '要再調査理由': String(reason).trim(), '人間確認メモ': String(memo || '').trim()
  });
}

/** 対象外は削除ではなく公開停止。Bにある候補も残して公開状態だけを止める。 */
function excludeStanaviWorkflowRecord_(recordId, actor, reason, memo, pin) {
  const reviewer = assertStanaviWorkflowActor_(actor);
  if (!String(reason || '').trim()) throw new Error('対象外とする理由を入力してください。');
  assertStanaviExclusionPin_(pin);
  const record = getStanaviWorkflowRecord_(recordId);
  const studioId = String((record.basic || {})['既存スタジオID'] || '').trim();
  if (studioId) {
    const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
    const headers = getStanaviHeaderMap_(bSheet);
    const idColumn = headers['スタジオID'];
    const lastRow = bSheet.getLastRow();
    if (idColumn && lastRow >= STANAVI_DB.DATA_START_ROW) {
      const ids = bSheet.getRange(STANAVI_DB.DATA_START_ROW, idColumn, lastRow - STANAVI_DB.DATA_START_ROW + 1, 1).getDisplayValues();
      const index = ids.findIndex(function(row) { return String(row[0] || '').trim() === studioId; });
      if (index >= 0) {
        const row = STANAVI_DB.DATA_START_ROW + index;
        if (headers['公開状態']) bSheet.getRange(row, headers['公開状態']).setValue(STANAVI_WORKFLOW_STATE.EXCLUDED);
        if (headers['公開更新日時']) bSheet.getRange(row, headers['公開更新日時']).setValue(new Date());
      }
    }
  }
  return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.EXCLUDED, reviewer, '対象外確定｜' + String(reason).trim(), {
    '人間確認メモ': String(memo || '').trim(), '要再調査理由': String(reason).trim()
  });
}

function completeStanaviWorkflowFirstCheck_(recordId, actor, memo) {
  const reviewer = assertStanaviWorkflowActor_(actor);
  const record = getStanaviWorkflowRecord_(recordId);
  if (String((record.basic || {})['対象判定'] || '').trim() !== '対象') throw new Error('対象判定が「対象」の案件だけを第一次確認できます。');
  assertStanaviWorkflowAlertsResolved_(record);
  const firstResult = updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.FIRST, reviewer, '第一次確認完了', {
    '第一次確認者': reviewer, '第一次確認日時': new Date(),
    '第二次確認者': '', '第二次確認日時': '',
    '人間確認メモ': String(memo || '').trim(), '要再調査理由': ''
  });
  const secondResult = completeStanaviWorkflowInternalSecondCheck_(recordId);
  return {
    ok: true,
    recordId: recordId,
    beforeState: firstResult.beforeState,
    state: secondResult.state,
    message: '第一次確認と内部二次確認が完了しました'
  };
}

/** 人の再操作を必要としない、第一次確認直後の内部自動二次確認。 */
function completeStanaviWorkflowInternalSecondCheck_(recordId) {
  const record = getStanaviWorkflowRecord_(recordId);
  const basic = record.basic || {};
  if (String(basic['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.FIRST) {
    throw new Error('一次確の案件だけを内部二次確認できます。');
  }
  if (!String(basic['第一次確認者'] || '').trim() || !basic['第一次確認日時']) {
    throw new Error('第一次確認者または第一次確認日時がないため、内部二次確認できません。');
  }
  if (String(basic['対象判定'] || '').trim() !== '対象') throw new Error('対象判定が「対象」ではないため、内部二次確認できません。');
  assertStanaviWorkflowAlertsResolved_(record);
  const officialUrl = getStanaviWorkflowValue_(basic, ['公式URL正規化候補', '公式URL取得値']);
  const studioName = getStanaviWorkflowValue_(basic, ['スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値']);
  if (!officialUrl || !studioName) throw new Error('スタジオ名と公式URLが確定していないため、内部二次確認できません。');
  return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.SECOND, 'GAS（内部自動確認）', '内部二次確認完了', {
    '第二次確認者': 'GAS（内部自動確認）',
    '第二次確認日時': new Date(),
    '要再調査理由': ''
  });
}

/**
 * 正式スタジオIDは、正本だけでなく公開待ちとWB採番済み案件も含めて採番する。
 * 公開前の案件がスタナビDB_基本にまだ存在しない期間でも、同じIDを再発行しない。
 */
function generateStanaviFormalStudioId_() {
  const sources = [
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.BASIC), header: 'スタジオID' },
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A), header: 'スタジオID' },
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B), header: 'スタジオID' },
    { sheet: getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC), header: '既存スタジオID' }
  ];
  let maxNumber = 0;
  sources.forEach(function(source) {
    const headers = getStanaviHeaderMap_(source.sheet);
    const column = headers[source.header];
    if (!column) throw new Error(source.sheet.getName() + 'に' + source.header + '列がありません。');
    const lastRow = source.sheet.getLastRow();
    if (lastRow < STANAVI_DB.DATA_START_ROW) return;
    source.sheet.getRange(STANAVI_DB.DATA_START_ROW, column, lastRow - STANAVI_DB.DATA_START_ROW + 1, 1)
      .getDisplayValues()
      .forEach(function(row) {
        const match = String(row[0] || '').trim().match(/^ST(\d+)$/);
        if (match) maxNumber = Math.max(maxNumber, Number(match[1]));
      });
  });
  return 'ST' + String(maxNumber + 1).padStart(5, '0');
}

function normalizeStanaviIdentityUrl_(value) {
  return String(value || '').trim().toLowerCase()
    .replace(/^https?:\/\//, '')
    .replace(/^www\./, '')
    .replace(/#.*$/, '')
    .replace(/\/$/, '');
}

function getStanaviIdentityUrlFromRow_(row, headers) {
  for (let i = 0; i < headers.length; i++) {
    const value = String((row || {})[headers[i]] || '').trim();
    if (value) return value;
  }
  return '';
}

/** 同じ正式IDを別URLのスタジオへ流用する事故を、公開B書込み前に止める。 */
function assertStanaviFormalStudioIdOwnership_(studioId, recordId, officialUrl) {
  const expectedUrl = normalizeStanaviIdentityUrl_(officialUrl);
  const sources = [
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.BASIC), id: 'スタジオID', urls: ['公式URL'], label: 'スタナビDB_基本' },
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A), id: 'スタジオID', urls: ['公式URL'], label: '公開DB_A' },
    { sheet: getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B), id: 'スタジオID', urls: ['公式URL'], label: '公開DB_B' },
    { sheet: getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC), id: '既存スタジオID', urls: ['公式URL正規化候補', '公式URL取得値'], recordId: 'WBレコードID', label: 'WB_基本' }
  ];
  sources.forEach(function(source) {
    getStanaviSheetObjects_(source.sheet).forEach(function(row) {
      if (String(row[source.id] || '').trim() !== studioId) return;
      if (source.recordId && String(row[source.recordId] || '').trim() === String(recordId || '').trim()) return;
      const foundUrl = normalizeStanaviIdentityUrl_(getStanaviIdentityUrlFromRow_(row, source.urls));
      if (!foundUrl || !expectedUrl || foundUrl !== expectedUrl) {
        throw new Error(source.label + 'で正式スタジオID「' + studioId + '」が別案件に使用されています。公開DB_Bへの書込みを停止しました。');
      }
    });
  });
}

function buildStanaviPublicBUpdates_(record, studioId, bHeaders) {
  const basic = record.basic || {};
  const officialUrl = getStanaviWorkflowValue_(basic, ['公式URL正規化候補', '公式URL取得値']);
  const studioName = getStanaviWorkflowValue_(basic, ['スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値']);
  const access = (record.access || []).find(function(row) { return row['代表駅候補'] === '代表'; }) || (record.access || [])[0] || {};
  const prices = record.prices || [];
  const still = prices.find(function(row) { return row['料金区分候補'] === 'スチール'; }) || {};
  const movie = prices.find(function(row) { return row['料金区分候補'] === 'ムービー'; }) || {};
  const tags = (record.tagCandidates || []).filter(function(row) { return row['採用状態'] === '採用'; }).map(function(row) { return row['候補標準タグ名'] || row['正規化候補語']; }).filter(Boolean).join(' / ');
  const updates = {};
  function put(header, value) { if (bHeaders[header]) updates[header] = value == null ? '' : value; }
  put('スタジオID', studioId); put('スタジオ名', studioName); put('公式URL', officialUrl);
  put('検索エリア', basic['市区町村正規化候補'] || ''); put('住所', getStanaviWorkflowValue_(basic, ['住所正規化候補', '住所取得値']));
  put('代表駅', access['駅名確定候補'] || ''); put('代表路線', access['路線名確定候補'] || ''); put('代表徒歩分数', access['徒歩分数候補'] || '');
  put('スチール通常料金', still['通常料金数値候補'] || ''); put('スチール最低利用時間', still['最低利用時間数値候補'] || ''); put('ムービー通常料金', movie['通常料金数値候補'] || ''); put('ムービー最低利用時間', movie['最低利用時間数値候補'] || '');
  put('通常営業時間', getStanaviWorkflowValue_(basic, ['通常営業時間正規化候補', '通常営業時間公式表記'])); put('広さ', basic['広さ数値候補'] || basic['広さ公式表記'] || ''); put('天井高', basic['天井高数値候補'] || basic['天井高公式表記'] || ''); put('利用人数情報', basic['利用人数公式表記'] || ''); put('階数情報', basic['階数取得値'] || '');
  [['エレベーター','エレベーター確定候補'],['白ホリ','白ホリ確定候補'],['自然光','自然光確定候補'],['遮光','遮光確定候補'],['同録','同録確定候補'],['Wi-Fi','Wi-Fi確定候補'],['メイクルーム','メイクルーム確定候補'],['控室','控室確定候補'],['キッチン','キッチン確定候補'],['シャワー','シャワー確定候補'],['バスタブ','バスタブ確定候補'],['駐車場','駐車場確定候補']].forEach(function(pair) { put(pair[0], basic[pair[1]] || ''); });
  put('駐車可能台数', basic['駐車可能台数候補'] || ''); put('検索用タグ', tags); put('公開状態', STANAVI_WORKFLOW_STATE.B_CANDIDATE); put('公開更新日時', new Date());
  return updates;
}

function sendStanaviWorkflowToPublicB_(recordId, actor) {
  const reviewer = assertStanaviWorkflowActor_(actor);
  const record = getStanaviWorkflowRecord_(recordId);
  const basic = record.basic || {};
  if (String(basic['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.SECOND) throw new Error('二次確の案件だけを公開候補へ送れます。');
  assertStanaviWorkflowAlertsResolved_(record);
  const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
  const bHeaders = getStanaviHeaderMap_(bSheet);
  const officialUrl = getStanaviWorkflowValue_(basic, ['公式URL正規化候補', '公式URL取得値']);
  const studioName = getStanaviWorkflowValue_(basic, ['スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値']);
  if (!officialUrl || !studioName) throw new Error('スタジオ名と公式URLは公開DB_B送付前に確定してください。');
  let studioId = String(basic['既存スタジオID'] || '').trim();
  if (!studioId) studioId = generateStanaviFormalStudioId_();
  assertStanaviFormalStudioIdOwnership_(studioId, recordId, officialUrl);
  const bObjects = getStanaviSheetObjects_(bSheet);
  const sameIdRows = bObjects.filter(function(row) { return String(row['スタジオID'] || '').trim() === studioId; });
  if (sameIdRows.length > 1) throw new Error('公開DB_Bに同じ正式スタジオIDが複数あるため送付できません。');
  if (sameIdRows.length === 1 && normalizeStanaviIdentityUrl_(sameIdRows[0]['公式URL']) !== normalizeStanaviIdentityUrl_(officialUrl)) {
    throw new Error('公開DB_Bの正式スタジオID「' + studioId + '」は別URLのスタジオに使用されています。上書きを停止しました。');
  }
  const otherUrlRows = bObjects.filter(function(row) {
    return String(row['公式URL'] || '').trim() === officialUrl && String(row['スタジオID'] || '').trim() !== studioId;
  });
  if (otherUrlRows.length > 0) throw new Error('同じ公式URLを持つ別スタジオが公開DB_Bに存在するため送付できません。');
  const updates = buildStanaviPublicBUpdates_(record, studioId, bHeaders);
  let targetRow = 0;
  if (sameIdRows.length === 1) {
    const ids = bSheet.getRange(STANAVI_DB.DATA_START_ROW, bHeaders['スタジオID'], Math.max(0, bSheet.getLastRow() - STANAVI_DB.DATA_START_ROW + 1), 1).getDisplayValues();
    const index = ids.findIndex(function(row) { return String(row[0] || '').trim() === studioId; });
    if (index < 0) throw new Error('公開DB_Bの既存スナップショット行を取得できません。');
    targetRow = STANAVI_DB.DATA_START_ROW + index;
  } else {
    targetRow = Math.max(bSheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
  }
  Object.keys(updates).forEach(function(header) {
    bSheet.getRange(targetRow, bHeaders[header]).setValue(updates[header]);
  });
  return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.B_CANDIDATE, reviewer, '公開DB_B送付', { '既存スタジオID': studioId, 'B送付日時': new Date() });
}

/**
 * 2026-07-18に発生した公開DB_Bの同一ID上書きを復旧する。
 * 対象3件と現在の衝突状態を全て事前確認し、条件が違う場合は一切書き込まない。
 * 成功時は3件へ別々の正式スタジオIDを付け、公開DB_Bを3行へ復元する。
 */
function repairStanaviPublicBOverwrite20260718() {
  const targetRecordIds = ['WR000001', 'WR000002', 'WR000017'];
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('別のワークベンチ処理が実行中です。');

  const wbSheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
  const aSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A);
  const masterSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.BASIC);
  const logSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PROCESS_LOG);
  const wbHeaders = getStanaviHeaderMap_(wbSheet);
  const bHeaders = getStanaviHeaderMap_(bSheet);
  const rowSnapshots = [];
  let bSnapshot = null;
  let originalBLastRow = 0;
  let originalLogLastRow = 0;

  try {
    ['WBレコードID', '既存スタジオID', 'WB状態'].forEach(function(header) {
      if (!wbHeaders[header]) throw new Error('WB_基本に' + header + '列がありません。');
    });
    ['スタジオID', 'スタジオ名', '公式URL', '公開状態'].forEach(function(header) {
      if (!bHeaders[header]) throw new Error('公開DB_Bに' + header + '列がありません。');
    });

    const wbIdValues = wbSheet.getRange(
      STANAVI_DB.DATA_START_ROW,
      wbHeaders['WBレコードID'],
      Math.max(0, wbSheet.getLastRow() - STANAVI_DB.DATA_START_ROW + 1),
      1
    ).getDisplayValues();
    const targetRows = targetRecordIds.map(function(recordId) {
      const index = wbIdValues.findIndex(function(row) { return String(row[0] || '').trim() === recordId; });
      if (index < 0) throw new Error('復旧対象がWB_基本にありません: ' + recordId);
      return STANAVI_DB.DATA_START_ROW + index;
    });
    const records = targetRecordIds.map(function(recordId) { return getStanaviWorkflowRecord_(recordId); });
    const duplicateIds = records.map(function(record) { return String((record.basic || {})['既存スタジオID'] || '').trim(); });
    const duplicateId = duplicateIds[0];
    if (!duplicateId || duplicateIds.some(function(id) { return id !== duplicateId; })) {
      throw new Error('復旧対象3件が同じ正式スタジオIDで衝突している状態ではありません。処理を停止しました。');
    }
    records.forEach(function(record, index) {
      if (String((record.basic || {})['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.B_CANDIDATE) {
        throw new Error(targetRecordIds[index] + 'が「次回候」ではないため復旧できません。');
      }
    });
    const targetUrls = records.map(function(record) {
      const url = getStanaviWorkflowValue_(record.basic || {}, ['公式URL正規化候補', '公式URL取得値']);
      const normalized = normalizeStanaviIdentityUrl_(url);
      if (!normalized) throw new Error('復旧対象に公式URLがありません。');
      return normalized;
    });
    if (new Set(targetUrls).size !== targetUrls.length) throw new Error('復旧対象3件の公式URLが重複しています。');

    function collectIds(sheet, idHeader, skipRow) {
      const headers = getStanaviHeaderMap_(sheet);
      const idColumn = headers[idHeader];
      if (!idColumn) throw new Error(sheet.getName() + 'に' + idHeader + '列がありません。');
      const lastRow = sheet.getLastRow();
      if (lastRow < STANAVI_DB.DATA_START_ROW) return [];
      return sheet.getRange(STANAVI_DB.DATA_START_ROW, idColumn, lastRow - STANAVI_DB.DATA_START_ROW + 1, 1)
        .getDisplayValues()
        .map(function(row, index) { return { row: STANAVI_DB.DATA_START_ROW + index, id: String(row[0] || '').trim() }; })
        .filter(function(item) { return item.id && !(skipRow && skipRow(item.row)); });
    }

    const bLastRow = bSheet.getLastRow();
    const bRowCount = Math.max(0, bLastRow - STANAVI_DB.DATA_START_ROW + 1);
    const bDisplay = bRowCount > 0 ? bSheet.getRange(STANAVI_DB.DATA_START_ROW, 1, bRowCount, bSheet.getLastColumn()).getDisplayValues() : [];
    const affectedBRows = [];
    bDisplay.forEach(function(row, index) {
      const rowId = String(row[bHeaders['スタジオID'] - 1] || '').trim();
      const rowUrl = normalizeStanaviIdentityUrl_(row[bHeaders['公式URL'] - 1]);
      if (rowId === duplicateId || targetUrls.indexOf(rowUrl) >= 0) {
        affectedBRows.push({ row: STANAVI_DB.DATA_START_ROW + index, id: rowId, url: rowUrl });
      }
    });
    if (affectedBRows.length !== 1 || affectedBRows[0].id !== duplicateId || targetUrls.indexOf(affectedBRows[0].url) < 0) {
      throw new Error('公開DB_Bの現在状態が確認時と異なります。自動復旧は実行していません。');
    }

    const usedIds = new Set();
    collectIds(masterSheet, 'スタジオID').forEach(function(item) { usedIds.add(item.id); });
    collectIds(aSheet, 'スタジオID').forEach(function(item) { usedIds.add(item.id); });
    collectIds(bSheet, 'スタジオID', function(row) { return affectedBRows.some(function(item) { return item.row === row; }); }).forEach(function(item) { usedIds.add(item.id); });
    collectIds(wbSheet, '既存スタジオID', function(row) { return targetRows.indexOf(row) >= 0; }).forEach(function(item) { usedIds.add(item.id); });

    const assignedIds = [];
    let candidateNumber = 1;
    while (assignedIds.length < records.length) {
      const candidateId = 'ST' + String(candidateNumber).padStart(5, '0');
      if (!usedIds.has(candidateId)) {
        assignedIds.push(candidateId);
        usedIds.add(candidateId);
      }
      candidateNumber++;
    }

    targetRows.forEach(function(row) {
      rowSnapshots.push({
        row: row,
        values: wbSheet.getRange(row, 1, 1, wbSheet.getLastColumn()).getValues()[0],
        formulas: wbSheet.getRange(row, 1, 1, wbSheet.getLastColumn()).getFormulas()[0]
      });
    });
    originalBLastRow = bSheet.getLastRow();
    originalLogLastRow = logSheet.getLastRow();
    bSnapshot = {
      values: bSheet.getDataRange().getValues(),
      formulas: bSheet.getDataRange().getFormulas()
    };

    records.forEach(function(record, index) {
      const updates = buildStanaviPublicBUpdates_(record, assignedIds[index], bHeaders);
      const targetUrl = targetUrls[index];
      const existing = affectedBRows.find(function(item) { return item.url === targetUrl; });
      const targetRow = existing ? existing.row : Math.max(bSheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
      Object.keys(updates).forEach(function(header) {
        bSheet.getRange(targetRow, bHeaders[header]).setValue(updates[header]);
      });
      updateStanaviWorkflowState_(targetRecordIds[index], STANAVI_WORKFLOW_STATE.B_CANDIDATE, 'GAS（公開B復旧）', '公開DB_B採番重複復旧', {
        '既存スタジオID': assignedIds[index]
      });
    });
    SpreadsheetApp.flush();

    const verifiedB = getStanaviSheetObjects_(bSheet);
    assignedIds.forEach(function(studioId, index) {
      const bMatches = verifiedB.filter(function(row) { return String(row['スタジオID'] || '').trim() === studioId; });
      if (bMatches.length !== 1 || normalizeStanaviIdentityUrl_(bMatches[0]['公式URL']) !== targetUrls[index]) {
        throw new Error('復旧後の公開DB_B検証に失敗しました: ' + studioId);
      }
      const verifiedRecord = getStanaviWorkflowRecord_(targetRecordIds[index]);
      if (String((verifiedRecord.basic || {})['既存スタジオID'] || '').trim() !== studioId) {
        throw new Error('復旧後のWB_基本検証に失敗しました: ' + targetRecordIds[index]);
      }
    });
    const result = {
      ok: true,
      message: '公開DB_Bの上書き3件を復旧しました。',
      repaired: targetRecordIds.map(function(recordId, index) {
        return {
          recordId: recordId,
          studioId: assignedIds[index],
          studioName: getStanaviWorkflowValue_(records[index].basic || {}, ['スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値'])
        };
      })
    };
    console.log(JSON.stringify(result));
    return result;
  } catch (error) {
    if (bSnapshot) {
      try {
        rowSnapshots.forEach(function(snapshot) {
          restoreStanaviReviewWorkbenchSnapshotRow_(wbSheet, snapshot.row, snapshot.values, snapshot.formulas);
        });
        rollbackStanaviWorkflowAppendedRows_(bSheet, originalBLastRow);
        bSheet.getRange(1, 1, bSnapshot.values.length, bSnapshot.values[0].length).setValues(bSnapshot.values);
        bSnapshot.formulas.forEach(function(row, rowIndex) {
          row.forEach(function(formula, columnIndex) {
            if (formula) bSheet.getRange(rowIndex + 1, columnIndex + 1).setFormula(formula);
          });
        });
        rollbackStanaviWorkflowAppendedRows_(logSheet, originalLogLastRow);
        SpreadsheetApp.flush();
      } catch (rollbackError) {
        throw new Error('公開DB_Bの復旧に失敗し、元状態の復元も完了できませんでした。原因: ' + error.message + ' / 復元エラー: ' + rollbackError.message);
      }
    }
    throw new Error('公開DB_Bの復旧は実行されていません。原因: ' + error.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 公開候補をWB保管庫へ差し戻す。
 *
 * 公開DB_Bの行は監査用スナップショットとして残し、公開状態だけを審査中へ戻す。
 * 公開DB_Aは書き込まず、同じスタジオIDがAにある場合は安全のため拒否する。
 * この関数単体ではロールバックを持たない。必ず runStanaviReviewWorkflowAction_ から呼ぶこと。
 */
function returnStanaviWorkflowFromPublicB_(recordId, actor, reason, memo) {
  const reviewer = assertStanaviWorkflowActor_(actor);
  const returnReason = String(reason || '').trim();
  if (!returnReason) throw new Error('公開候補を保管庫へ戻す理由を入力してください。');

  const record = getStanaviWorkflowRecord_(recordId);
  const basic = record.basic || {};
  if (String(basic['WB状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.B_CANDIDATE) {
    throw new Error('次回候の案件だけを公開候補から保管庫へ戻せます。');
  }

  const studioId = String(basic['既存スタジオID'] || '').trim();
  if (!studioId) throw new Error('正式スタジオIDがないため公開候補を特定できません。');

  const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
  const aSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A);
  const bHeaders = getStanaviHeaderMap_(bSheet);
  const aHeaders = getStanaviHeaderMap_(aSheet);
  if (!bHeaders['スタジオID'] || !bHeaders['公開状態'] || !bHeaders['公開更新日時']) {
    throw new Error('公開DB_Bに差戻しに必要な列がありません。');
  }
  if (!aHeaders['スタジオID']) throw new Error('公開DB_AにスタジオID列がありません。');

  const bRows = getStanaviSheetObjects_(bSheet).filter(function(row) {
    return String(row['スタジオID'] || '').trim() === studioId;
  });
  if (bRows.length !== 1) throw new Error('公開DB_Bの対象は1件である必要があります。現在 ' + bRows.length + ' 件です。');
  if (String(bRows[0]['公開状態'] || '').trim() !== STANAVI_WORKFLOW_STATE.B_CANDIDATE) {
    throw new Error('公開DB_Bの公開状態が「次回候」ではありません。');
  }

  const aRows = getStanaviSheetObjects_(aSheet).filter(function(row) {
    return String(row['スタジオID'] || '').trim() === studioId;
  });
  if (aRows.length > 0) throw new Error('公開DB_Aに同じ正式スタジオIDがあるため、公開候補の差戻しは実行しません。');

  const bIdColumn = bHeaders['スタジオID'];
  const bIds = bSheet.getRange(STANAVI_DB.DATA_START_ROW, bIdColumn, Math.max(0, bSheet.getLastRow() - STANAVI_DB.DATA_START_ROW + 1), 1).getDisplayValues();
  const bIndex = bIds.findIndex(function(row) { return String(row[0] || '').trim() === studioId; });
  if (bIndex < 0) throw new Error('公開DB_Bの対象行を取得できません。');
  const bRow = STANAVI_DB.DATA_START_ROW + bIndex;

  /* 次回候だけを通常公開の抽出対象とするため、監査用B行の状態も審査中へ戻す。 */
  bSheet.getRange(bRow, bHeaders['公開状態']).setValue(STANAVI_WORKFLOW_STATE.REVIEWING);
  bSheet.getRange(bRow, bHeaders['公開更新日時']).setValue(new Date());

  const previousMemo = String(basic['人間確認メモ'] || '').trim();
  const returnMemo = String(memo || '').trim() || ('公開候補から保管庫へ差戻し：' + returnReason);
  const combinedMemo = previousMemo ? previousMemo + '\n' + returnMemo : returnMemo;
  return updateStanaviWorkflowState_(recordId, STANAVI_WORKFLOW_STATE.REVIEWING, reviewer, '公開候補差戻し｜' + returnReason, {
    '第一次確認者': '',
    '第一次確認日時': '',
    '第二次確認者': '',
    '第二次確認日時': '',
    'B送付日時': '',
    '人間確認メモ': combinedMemo,
    '要再調査理由': ''
  });
}

/**
 * WB_基本の都道府県・市区町村マスタ照合状態で、
 * AI収集保存APIの標準値「未確認」を受け入れられるようにする。
 * 既存の許可値は維持し、「未確認」がない場合だけ追加する。
 */
function applyStanaviMasterMatchStatusValidation() {
  const sheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = sheet
    .getRange(
      STANAVI_WB_READ_API.HEADER_ROW,
      1,
      1,
      sheet.getLastColumn()
    )
    .getDisplayValues()[0]
    .map(String);
  const targetHeaders = [
    '都道府県マスタ照合状態',
    '市区町村マスタ照合状態'
  ];

  targetHeaders.forEach(function(header) {
    const column = headers.indexOf(header) + 1;
    if (!column) {
      throw new Error('WB_基本に' + header + '列がありません。');
    }

    const validationRange = sheet.getRange(
      STANAVI_WB_READ_API.DATA_START_ROW,
      column,
      sheet.getMaxRows() - STANAVI_WB_READ_API.DATA_START_ROW + 1,
      1
    );
    const rules = validationRange.getDataValidations();
    let allowedValues = [];

    for (let rowIndex = 0; rowIndex < rules.length; rowIndex += 1) {
      const rule = rules[rowIndex][0];
      if (!rule) continue;
      if (
        rule.getCriteriaType() !==
        SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST
      ) {
        continue;
      }
      const criteriaValues = rule.getCriteriaValues();
      allowedValues = Array.isArray(criteriaValues[0])
        ? criteriaValues[0].map(String)
        : [];
      if (allowedValues.length) break;
    }

    if (!allowedValues.length) {
      throw new Error(
        header + 'の既存入力規則から許可値を取得できません。'
      );
    }
    if (allowedValues.indexOf('未確認') < 0) {
      allowedValues.push('未確認');
    }

    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(allowedValues, true)
      .setAllowInvalid(false)
      .setHelpText(
        'マスタ照合状態の標準値です。HTML・ワークベンチ・GAS経由で更新します。'
      )
      .build();

    validationRange.clearDataValidations();
    validationRange.setDataValidation(rule);
  });

  SpreadsheetApp.flush();
  return {
    ok: true,
    message: 'マスタ照合状態の入力規則へ「未確認」を追加しました。'
  };
}

/**
 * AI収集が次に書き込むWB_基本の行について、
 * マスタ照合状態の入力規則が実際に付いている列と許可値を確認する。
 */
function checkStanaviMasterMatchStatusValidation() {
  const sheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = sheet
    .getRange(
      STANAVI_WB_READ_API.HEADER_ROW,
      1,
      1,
      sheet.getLastColumn()
    )
    .getDisplayValues()[0]
    .map(String);
  const nextRow = sheet.getLastRow() + 1;

  if (nextRow > sheet.getMaxRows()) {
    throw new Error(
      '次回保存行がシート最大行を超えています。保存予定行: ' + nextRow
    );
  }

  const rules = sheet
    .getRange(nextRow, 1, 1, sheet.getLastColumn())
    .getDataValidations()[0];
  const results = [];

  rules.forEach(function(rule, index) {
    if (!rule) return;
    const header = headers[index] || '(見出しなし)';
    const helpText = String(rule.getHelpText() || '');
    if (
      header !== '都道府県マスタ照合状態' &&
      header !== '市区町村マスタ照合状態' &&
      helpText.indexOf('マスタ照合状態') < 0
    ) {
      return;
    }

    const criteriaType = rule.getCriteriaType();
    const criteriaValues = rule.getCriteriaValues();
    let allowedValues = [];
    if (
      criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST &&
      Array.isArray(criteriaValues[0])
    ) {
      allowedValues = criteriaValues[0].map(String);
    }

    results.push({
      cell: sheet.getRange(nextRow, index + 1).getA1Notation(),
      header: header,
      helpText: helpText,
      criteriaType: String(criteriaType),
      allowedValues: allowedValues,
      acceptsUnconfirmed: allowedValues.indexOf('未確認') >= 0
    });
  });

  console.log(JSON.stringify({
    sheet: sheet.getName(),
    nextRow: nextRow,
    rules: results
  }, null, 2));

  if (!results.length) {
    throw new Error(
      '次回保存行にマスタ照合状態の入力規則が見つかりません。'
    );
  }

  return {
    ok: true,
    sheet: sheet.getName(),
    nextRow: nextRow,
    rules: results
  };
}

/** 既存WBの旧W系入力規則を、日本語工程状態へ安全に更新する。 */
function applyStanaviWorkflowStateValidation() {
  const sheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const headers = sheet.getRange(STANAVI_WB_READ_API.HEADER_ROW, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(String);
  const column = headers.indexOf('WB状態') + 1;
  if (!column) throw new Error('WB_基本にWB状態列がありません。');
  const lastRow = Math.max(sheet.getLastRow(), STANAVI_WB_READ_API.DATA_START_ROW);
  const valueRange = sheet.getRange(STANAVI_WB_READ_API.DATA_START_ROW, column, lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1, 1);
  const values = valueRange.getValues();
  values.forEach(function(row) {
    if (String(row[0] || '').trim() === 'W1' || !String(row[0] || '').trim()) row[0] = STANAVI_WORKFLOW_STATE.REVIEW_WAIT;
    if (String(row[0] || '').trim() === 'W2') row[0] = STANAVI_WORKFLOW_STATE.REVIEWING;
  });
  const validationRange = sheet.getRange(
    STANAVI_WB_READ_API.DATA_START_ROW,
    column,
    sheet.getMaxRows() - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    1
  );
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(Object.keys(STANAVI_WORKFLOW_STATE).map(function(key) { return STANAVI_WORKFLOW_STATE[key]; }), true)
    .setAllowInvalid(false)
    .setHelpText('HTML・ワークベンチ・GAS経由で使用する標準値です。')
    .build();
  validationRange.clearDataValidations();
  valueRange.setValues(values);
  validationRange.setDataValidation(rule);
  SpreadsheetApp.flush();
  return { ok: true, message: 'WB状態の入力規則を既存行と次回追加用の空行へ更新しました。' };
}

/* ================================================================
 * 公開管理｜通常公開
 * 管理パネル（?page=control）だけから呼び出す。
 * 特別公開は本実装に含めない。
 * ================================================================ */
const STANAVI_PUBLISH_SETTINGS = Object.freeze({
  MINIMUM_COUNT: '通常公開最低件数',
  PIN_PROPERTY: 'STANAVI_PUBLISH_PIN_HASH',
  DEFAULT_MINIMUM_COUNT: 3
});

function getStanaviPublishManagementDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
  const aSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A);
  const settings = getStanaviPublishSettingsMap_();
  const candidates = getStanaviPublishCandidateRows_(bSheet);
  const minimumCount = getStanaviPublishMinimumCount_(settings);
  return {
    ok: true,
    currentPublicDatabase: String(settings['現在の公開DB'] || '').trim(),
    minimumCount: minimumCount,
    pinConfigured: !!String(PropertiesService.getScriptProperties().getProperty(STANAVI_PUBLISH_SETTINGS.PIN_PROPERTY) || '').trim(),
    candidateCount: candidates.length,
    canPublishByCount: candidates.length >= minimumCount,
    /*
     * google.script.run の戻り値に Date を含めることはできない。
     * 公開更新日時はシートから Date として取得される場合があるため、
     * 管理パネルへ渡す直前に必ず文字列へ正規化する。
     */
    candidates: candidates.map(function(item) {
      return {
        studioId: String(item.row['スタジオID'] || ''),
        studioName: String(item.row['スタジオ名'] || ''),
        area: String(item.row['検索エリア'] || ''),
        updatedAt: formatStanaviPublishDashboardDate_(item.row['公開更新日時'])
      };
    }),
    publicACount: getStanaviSheetObjects_(aSheet).length,
    publicBCount: getStanaviSheetObjects_(bSheet).length,
    message: candidates.length >= minimumCount
      ? '通常公開の件数条件を満たしています。'
      : '通常公開にはあと ' + (minimumCount - candidates.length) + ' 件必要です。'
  };
}

function formatStanaviPublishDashboardDate_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  return String(value == null ? '' : value);
}

function getStanaviPublishSettingsMap_() {
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.SETTINGS);
  const lastRow = sheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return {};
  const values = sheet.getRange(STANAVI_DB.DATA_START_ROW, 1, lastRow - STANAVI_DB.DATA_START_ROW + 1, Math.max(3, sheet.getLastColumn())).getDisplayValues();
  return values.reduce(function(map, row) {
    const key = String(row[0] || '').trim();
    if (key) map[key] = String(row[1] || '').trim();
    return map;
  }, {});
}

function getStanaviPublishMinimumCount_(settings) {
  const source = settings || getStanaviPublishSettingsMap_();
  const value = Number(source[STANAVI_PUBLISH_SETTINGS.MINIMUM_COUNT]);
  return Number.isInteger(value) && value >= 1 && value <= 999 ? value : STANAVI_PUBLISH_SETTINGS.DEFAULT_MINIMUM_COUNT;
}

function setStanaviPublishMinimumCount(payload) {
  const input = payload || {};
  assertStanaviPublishPin_(input.pin);
  const count = Number(input.minimumCount);
  if (!Number.isInteger(count) || count < 1 || count > 999) throw new Error('通常公開の最低件数は1〜999の整数で入力してください。');
  const sheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.SETTINGS);
  const lastRow = sheet.getLastRow();
  const rows = lastRow >= STANAVI_DB.DATA_START_ROW ? sheet.getRange(STANAVI_DB.DATA_START_ROW, 1, lastRow - STANAVI_DB.DATA_START_ROW + 1, 3).getDisplayValues() : [];
  const index = rows.findIndex(function(row) { return String(row[0] || '').trim() === STANAVI_PUBLISH_SETTINGS.MINIMUM_COUNT; });
  const targetRow = index >= 0 ? STANAVI_DB.DATA_START_ROW + index : Math.max(lastRow + 1, STANAVI_DB.DATA_START_ROW);
  sheet.getRange(targetRow, 1, 1, 3).setValues([[STANAVI_PUBLISH_SETTINGS.MINIMUM_COUNT, count, '通常公開を実行できる公開候補の最低件数']]);
  writeStanaviProcessLog_('公開設定変更', STANAVI_PUBLISH_SETTINGS.MINIMUM_COUNT, '成功', '通常公開最低件数を ' + count + ' 件に変更', String(input.actor || '管理パネル').trim() || '管理パネル');
  return getStanaviPublishManagementDashboard();
}

function registerStanaviPublishPin(payload) {
  const input = payload || {};
  const newPin = String(input.newPin || '');
  const confirmation = String(input.confirmPin || '');
  if (!/^\d{4,12}$/.test(newPin)) throw new Error('公開用PINは4〜12桁の数字で入力してください。');
  if (newPin !== confirmation) throw new Error('公開用PINの確認入力が一致しません。');
  const properties = PropertiesService.getScriptProperties();
  const existing = String(properties.getProperty(STANAVI_PUBLISH_SETTINGS.PIN_PROPERTY) || '').trim();
  if (existing) assertStanaviPublishPin_(input.currentPin);
  properties.setProperty(STANAVI_PUBLISH_SETTINGS.PIN_PROPERTY, sha256StanaviExclusionPin_(newPin));
  writeStanaviProcessLog_('公開認証PIN設定', '公開管理', '成功', existing ? '公開用PINを変更' : '公開用PINを初回設定', String(input.actor || '管理パネル').trim() || '管理パネル');
  return { ok: true, pinConfigured: true, message: '公開用PINを設定しました。' };
}

function assertStanaviPublishPin_(pin) {
  const expected = String(PropertiesService.getScriptProperties().getProperty(STANAVI_PUBLISH_SETTINGS.PIN_PROPERTY) || '').trim();
  if (!expected) throw new Error('公開用PINが未設定です。管理パネルで設定してから実行してください。');
  if (sha256StanaviExclusionPin_(String(pin || '')) !== expected) throw new Error('公開用PINが一致しません。');
}

function getStanaviPublishCandidateRows_(bSheet) {
  const headers = getStanaviHeaderMap_(bSheet);
  const lastRow = bSheet.getLastRow();
  if (lastRow < STANAVI_DB.DATA_START_ROW) return [];
  const rows = bSheet.getRange(STANAVI_DB.DATA_START_ROW, 1, lastRow - STANAVI_DB.DATA_START_ROW + 1, bSheet.getLastColumn()).getValues();
  const formulas = bSheet.getRange(STANAVI_DB.DATA_START_ROW, 1, lastRow - STANAVI_DB.DATA_START_ROW + 1, bSheet.getLastColumn()).getFormulas();
  const objects = rows.map(function(values, index) {
    const row = {};
    Object.keys(headers).forEach(function(header) { row[header] = values[headers[header] - 1]; });
    return { rowNumber: STANAVI_DB.DATA_START_ROW + index, row: row, values: values, formulas: formulas[index] };
  });
  return objects.filter(function(item) { return String(item.row['公開状態'] || '').trim() === STANAVI_WORKFLOW_STATE.B_CANDIDATE; });
}

function publishStanaviNormalBatch(payload) {
  const input = payload || {};
  const actor = assertStanaviWorkflowActor_(input.actor);
  assertStanaviPublishPin_(input.pin);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('別の公開処理が実行中です。');
  const bSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_B);
  const aSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PUBLIC_A);
  const basicSheet = getStanaviRequiredSheet_(STANAVI_WB_READ_API.SHEETS.BASIC);
  const settingsSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.SETTINGS);
  const logSheet = getStanaviRequiredSheet_(STANAVI_DB.SHEETS.PROCESS_LOG);
  const snapshot = [bSheet, aSheet, basicSheet, settingsSheet, logSheet].map(snapshotStanaviPublishSheet_);
  try {
    const settings = getStanaviPublishSettingsMap_();
    if (String(settings['現在の公開DB'] || '').trim() !== 'A') throw new Error('現在の公開DBがAではないため、通常公開を実行しません。');
    const candidates = getStanaviPublishCandidateRows_(bSheet);
    const minimumCount = getStanaviPublishMinimumCount_(settings);
    if (candidates.length < minimumCount) throw new Error('通常公開には最低 ' + minimumCount + ' 件必要です。現在 ' + candidates.length + ' 件です。');
    const bHeaders = getStanaviHeaderMap_(bSheet);
    const aHeaders = getStanaviHeaderMap_(aSheet);
    const basicHeaders = getStanaviHeaderMap_(basicSheet);
    if (!bHeaders['スタジオID'] || !bHeaders['公開状態'] || !aHeaders['スタジオID'] || !aHeaders['公開状態']) throw new Error('公開DBに必要な列がありません。');
    candidates.forEach(function(candidate) {
      if (candidate.formulas.some(function(formula) { return !!formula; })) throw new Error('公開DB_Bの候補行に数式があるため、自動公開は実行しません。');
    });
    const duplicateCandidateIds = {};
    candidates.forEach(function(candidate) {
      const studioId = String(candidate.row['スタジオID'] || '').trim();
      if (!studioId) throw new Error('公開候補に正式スタジオIDがありません。');
      if (duplicateCandidateIds[studioId]) {
        throw new Error('公開DB_Bに同じスタジオIDの公開候補が重複しています: ' + studioId);
      }
      duplicateCandidateIds[studioId] = true;
    });
    const aObjects = getStanaviSheetObjects_(aSheet);
    const now = new Date();
    candidates.forEach(function(candidate) {
      const studioId = String(candidate.row['スタジオID'] || '').trim();
      if (!studioId) throw new Error('公開候補に正式スタジオIDがありません。');
      const existingIndex = aObjects.findIndex(function(row) { return String(row['スタジオID'] || '').trim() === studioId; });
      const aRow = existingIndex >= 0 ? STANAVI_DB.DATA_START_ROW + existingIndex : Math.max(aSheet.getLastRow() + 1, STANAVI_DB.DATA_START_ROW);
      const rowValues = new Array(aSheet.getLastColumn()).fill('');
      Object.keys(aHeaders).forEach(function(header) {
        rowValues[aHeaders[header] - 1] = header === '公開状態' ? STANAVI_WORKFLOW_STATE.LIVE : header === '公開更新日時' ? now : candidate.row[header] == null ? '' : candidate.row[header];
      });
      aSheet.getRange(aRow, 1, 1, rowValues.length).setValues([rowValues]);
      bSheet.getRange(candidate.rowNumber, bHeaders['公開状態']).setValue(STANAVI_WORKFLOW_STATE.LIVE);
      bSheet.getRange(candidate.rowNumber, bHeaders['公開更新日時']).setValue(now);
    });
    /* WBは既存スタジオID列から更新する。 */
    const basicRows = getStanaviSheetObjects_(basicSheet);
    candidates.forEach(function(candidate) {
      const studioId = String(candidate.row['スタジオID'] || '').trim();
      const wbIndex = basicRows.findIndex(function(row) { return String(row['既存スタジオID'] || '').trim() === studioId; });
      if (wbIndex < 0) throw new Error('WB保管庫に正式スタジオID ' + studioId + ' がありません。');
      const wbRecordId = String(basicRows[wbIndex]['WBレコードID'] || '').trim();
      updateStanaviWorkflowState_(wbRecordId, STANAVI_WORKFLOW_STATE.LIVE, actor, '通常公開完了', { '公開日時': now });
    });
    writeStanaviProcessLog_('通常公開', '公開バッチ', '成功', candidates.length + '件を公開DB_Aへ反映', actor);
    SpreadsheetApp.flush();
    return { ok: true, count: candidates.length, message: candidates.length + '件を通常公開しました。' };
  } catch (error) {
    snapshot.forEach(restoreStanaviPublishSheet_);
    SpreadsheetApp.flush();
    throw new Error('通常公開は完了していません。変更内容を復元しました。原因: ' + error.message);
  } finally {
    lock.releaseLock();
  }
}

function snapshotStanaviPublishSheet_(sheet) {
  const range = sheet.getDataRange();
  return { sheet: sheet, lastRow: sheet.getLastRow(), values: range.getValues(), formulas: range.getFormulas() };
}

function restoreStanaviPublishSheet_(snapshot) {
  const sheet = snapshot.sheet;
  const currentLastRow = sheet.getLastRow();
  if (currentLastRow > snapshot.lastRow) sheet.deleteRows(snapshot.lastRow + 1, currentLastRow - snapshot.lastRow);
  sheet.getRange(1, 1, snapshot.values.length, snapshot.values[0].length).setValues(snapshot.values);
  snapshot.formulas.forEach(function(row, rowIndex) {
    row.forEach(function(formula, columnIndex) {
      if (formula) sheet.getRange(rowIndex + 1, columnIndex + 1).setFormula(formula);
    });
  });
}
