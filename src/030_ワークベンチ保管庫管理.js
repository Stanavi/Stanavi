/**
 * スタナビ｜ワークベンチ保管庫構造 v1.4
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * このファイル単独ではなく、100～190の一式で使用してください。
 */

/**
 * 初回実行関数。
 * 既存シート・既存データは削除しない。
 */
function setupStanaviWorkbenchRepository() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const definitions = getStanaviWorkbenchRepositoryDefinitions_();

  definitions.forEach(function(definition) {
    const sheet = ss.getSheetByName(definition.name) || ss.insertSheet(definition.name);
    setupStanaviWorkbenchRepositorySheet_(sheet, definition);
  });

  SpreadsheetApp.flush();

  ss.toast(
    'ワークベンチデータ保管庫の4シートを作成しました。',
    'スタナビ',
    8
  );
}

/**
 * 保管庫4シートの構造確認。
 * データは変更しない。
 */
function checkStanaviWorkbenchRepositoryStructure() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const definitions = getStanaviWorkbenchRepositoryDefinitions_();
  const issues = [];

  definitions.forEach(function(definition) {
    const sheet = ss.getSheetByName(definition.name);

    if (!sheet) {
      issues.push('不足シート: ' + definition.name);
      return;
    }

    const actualHeaders = sheet
      .getRange(STANAVI_WB.HEADER_ROW, 1, 1, definition.headers.length)
      .getDisplayValues()[0];

    definition.headers.forEach(function(header, index) {
      if (actualHeaders[index] !== header) {
        issues.push(
          definition.name + ' / ' +
          stanaviWbColumnNumberToLetter_(index + 1) +
          '列: 「' + header + '」が必要です。'
        );
      }
    });
  });

  const message = issues.length
    ? '構造確認で ' + issues.length + ' 件の差異がありました。\n\n' + issues.join('\n')
    : 'ワークベンチデータ保管庫の構造は正常です。';

  SpreadsheetApp.getUi().alert(
    '保管庫構造確認',
    message,
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return {
    ok: issues.length === 0,
    issues: issues
  };
}

function getStanaviWorkbenchRepositoryDefinitions_() {
  return [
    {
      name: STANAVI_WB.SHEETS.JOB,
      title: STANAVI_WB.HEADER_TITLE + '｜入力案件',
      note: '1回の入力・収集・再調査＝1行｜直接編集禁止',
      frozenColumns: 2,
      headers: [
        '入力案件ID',
        '入力経路',
        '入力種別',
        '指定エリア',
        '指定都道府県',
        '指定市区町村',
        '依頼件数上限',
        'スキーマバージョン',
        'プロンプトバージョン',
        '開始日時',
        '完了日時',
        '案件状態',
        '発見件数',
        '受入件数',
        '除外件数',
        '要確認件数',
        'エラー件数',
        '続き有無',
        '続き情報',
        '実行主体',
        '処理メッセージ',
        '作成日時',
        '最終更新日時',
        'レコード状態'
      ],
      widths: [120, 120]
    },
    {
      name: STANAVI_WB.SHEETS.BASIC,
      title: STANAVI_WB.HEADER_TITLE + '｜基本',
      note: '独立して借りられる撮影スペース1件＝1行｜直接編集禁止',
      frozenColumns: 3,
      headers: [
        'WBレコードID',
        '入力案件ID',
        '既存スタジオID',
        '入力経路',
        '入力種別',
        'WB状態',
        '収集状態',
        '対象判定',
        '箱単位判定',
        '対象一致状態',
        'エリア一致状態',
        '公式サイト確認状態',
        '重複判定',
        '人間確認要否',
        '優先確認度',
        'スタジオ名取得値',
        'スタジオ名公式表記',
        'スタジオ名正規化候補',
        '公式URL取得値',
        '公式URL正規化候補',
        '住所取得値',
        '住所公式表記',
        '住所正規化候補',
        '都道府県取得値',
        '都道府県正規化候補',
        '都道府県マスタ照合状態',
        '市区町村取得値',
        '市区町村正規化候補',
        '市区町村マスタ照合状態',
        '建物名取得値',
        '階数取得値',
        '棟・区画取得値',
        '通常営業時間取得値',
        '通常営業時間公式表記',
        '通常営業時間正規化候補',
        '主取得元URL',
        '主情報源ID',
        '全体照合状態',
        '不一致件数',
        '未確認項目数',
        '要確認概要',
        'AI判定概要',
        '取得日',
        '保管日時',
        '最終更新日時',
        '最終更新主体',
        '最新更新ID',
        'レコード状態'
      ],
      widths: [120, 120, 110]
    },
    {
      name: STANAVI_WB.SHEETS.SOURCE,
      title: STANAVI_WB.HEADER_TITLE + '｜情報根拠',
      note: '1情報源＝1行｜公式ページ・料金ページ等を個別管理｜直接編集禁止',
      frozenColumns: 3,
      headers: [
        'WB情報源ID',
        'WBレコードID',
        '入力案件ID',
        '対象項目',
        '情報源URL',
        '正規化URL',
        'ページタイトル',
        '情報源区分',
        '公式区分',
        '対象スタジオ名',
        '対象一致状態',
        '取得日',
        '確認状態',
        'ページ更新日',
        '原文抜粋',
        '取得内容概要',
        '補足',
        '表示順',
        '作成日時',
        '最終更新日時',
        'レコード状態'
      ],
      widths: [120, 120, 120]
    },
    {
      name: STANAVI_WB.SHEETS.MATCH,
      title: STANAVI_WB.HEADER_TITLE + '｜照合',
      note: '1照合・1不一致・1確認事項＝1行｜直接編集禁止',
      frozenColumns: 3,
      headers: [
        'WB照合ID',
        'WBレコードID',
        '入力案件ID',
        '対象項目',
        '照合種別',
        '情報源A_ID',
        '情報源A_値',
        '情報源B_ID',
        '情報源B_値',
        '照合状態',
        'AI採用候補',
        '採用候補理由',
        '人間確認要否',
        '確認優先度',
        '問題種別',
        '問題内容',
        '推奨確認方法',
        '人間確定結果',
        '人間確認メモ',
        '確認者',
        '確認日時',
        '作成日時',
        '最終更新日時',
        'レコード状態'
      ],
      widths: [120, 120, 120]
    }
  ];
}

function setupStanaviWorkbenchRepositorySheet_(sheet, definition) {
  stanaviWbEnsureSheetSize_(
    sheet,
    STANAVI_WB.DATA_START_ROW + 50,
    definition.headers.length
  );

  sheet.setFrozenRows(STANAVI_WB.HEADER_ROW);
  sheet.setFrozenColumns(definition.frozenColumns || 0);
  sheet.setHiddenGridlines(true);

  const titleRange = sheet.getRange(1, 1, 1, definition.headers.length);
  const noteRange = sheet.getRange(2, 1, 1, definition.headers.length);
  const headerRange = sheet.getRange(
    STANAVI_WB.HEADER_ROW,
    1,
    1,
    definition.headers.length
  );

  sheet.getRange(1, 1).setValue(definition.title);
  sheet.getRange(2, 1).setValue(definition.note);
  headerRange.setValues([definition.headers]);

  titleRange
    .setBackground(STANAVI_WB.NAVY)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(14)
    .setVerticalAlignment('middle');

  noteRange
    .setBackground(STANAVI_WB.SUB_BG)
    .setFontColor(STANAVI_WB.MUTED)
    .setFontSize(10)
    .setVerticalAlignment('middle');

  headerRange
    .setBackground(STANAVI_WB.HEADER_BG)
    .setFontColor(STANAVI_WB.NAVY)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      STANAVI_WB.BORDER,
      SpreadsheetApp.BorderStyle.SOLID
    );

  sheet.setRowHeight(1, 34);
  sheet.setRowHeight(2, 24);
  sheet.setRowHeight(STANAVI_WB.HEADER_ROW, 42);

  definition.widths.forEach(function(width, index) {
    sheet.setColumnWidth(index + 1, width);
  });

  for (
    let column = definition.widths.length + 1;
    column <= definition.headers.length;
    column++
  ) {
    sheet.setColumnWidth(column, 135);
  }

  const existingFilter = sheet.getFilter();
  if (existingFilter) {
    existingFilter.remove();
  }

  sheet
    .getRange(
      STANAVI_WB.HEADER_ROW,
      1,
      Math.max(sheet.getMaxRows() - STANAVI_WB.HEADER_ROW + 1, 2),
      definition.headers.length
    )
    .createFilter();

  stanaviWbApplyColumnRules_(sheet, definition);
  stanaviWbProtectSheet_(sheet, definition.headers.length);
}

function stanaviWbApplyColumnRules_(sheet, definition) {
  const rowCount = Math.max(
    sheet.getMaxRows() - STANAVI_WB.DATA_START_ROW + 1,
    1
  );
  const headerMap = {};

  definition.headers.forEach(function(header, index) {
    headerMap[header] = index + 1;
  });

  [
    '入力案件ID',
    'WBレコードID',
    '既存スタジオID',
    'WB情報源ID',
    'WB照合ID',
    '主情報源ID',
    '情報源A_ID',
    '情報源B_ID',
    '最新更新ID',
    '公式URL取得値',
    '公式URL正規化候補',
    '主取得元URL',
    '情報源URL',
    '正規化URL'
  ].forEach(function(header) {
    stanaviWbSetColumnFormat_(sheet, headerMap, header, '@', rowCount);
  });

  [
    '依頼件数上限',
    '発見件数',
    '受入件数',
    '除外件数',
    '要確認件数',
    'エラー件数',
    '不一致件数',
    '未確認項目数',
    '表示順'
  ].forEach(function(header) {
    stanaviWbSetColumnFormat_(sheet, headerMap, header, '0', rowCount);
  });

  ['取得日', 'ページ更新日'].forEach(function(header) {
    stanaviWbSetColumnFormat_(sheet, headerMap, header, 'yyyy/mm/dd', rowCount);
  });

  [
    '開始日時',
    '完了日時',
    '作成日時',
    '保管日時',
    '最終更新日時',
    '確認日時'
  ].forEach(function(header) {
    stanaviWbSetColumnFormat_(
      sheet,
      headerMap,
      header,
      'yyyy/mm/dd hh:mm:ss',
      rowCount
    );
  });

  stanaviWbSetValidation_(
    sheet,
    headerMap,
    'レコード状態',
    ['有効', '無効'],
    rowCount
  );

  if (definition.name === STANAVI_WB.SHEETS.JOB) {
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '入力経路',
      ['AI収集', '再調査', '手動登録', '掲載申請', '一括取込', 'その他'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '入力種別',
      ['新規収集', '既存更新', '再確認', '申請受付', '手動追加', '移行取込'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '案件状態',
      ['J0', 'J1', 'J2', 'J3', 'J4', 'J5', 'J6', 'JE', 'JR', 'JX'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '続き有無',
      ['TRUE', 'FALSE'],
      rowCount
    );
  }

  if (definition.name === STANAVI_WB.SHEETS.BASIC) {
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      'WB状態',
      ['審査待', '審査中', '一次確', '再調査', '対象外', '次回候', '二次確', '公開中'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '収集状態',
      ['未開始', '収集中', '収集完了', '収集不完全', '一部失敗', '要再調査'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '対象判定',
      ['対象', '対象外', '要確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '箱単位判定',
      ['確定', '分割候補', '統合候補', '要確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '対象一致状態',
      ['一致', '補完', '不一致', '要確認', '未確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      'エリア一致状態',
      ['一致', '隣接地域', '不一致', '要確認', '未確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '公式サイト確認状態',
      ['確認済み', '未確認', '不一致', '要再確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '重複判定',
      ['新規', '既存一致', '更新候補', '重複疑い', '別スタジオ', '要人間確認', '未照合'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '人間確認要否',
      ['必要', '不要'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '優先確認度',
      ['高', '中', '低', 'なし'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '全体照合状態',
      ['一致', '補完', '不一致', '未確認', '要再確認', '対象外'],
      rowCount
    );
  }

  if (definition.name === STANAVI_WB.SHEETS.SOURCE) {
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '情報源区分',
      [
        '公式スタジオページ',
        '公式料金ページ',
        '公式設備ページ',
        '公式アクセスページ',
        '公式利用規約',
        '公式PDF',
        '公式SNS',
        '公式ブランドページ',
        '公式運営会社ページ',
        'ポータルサイト',
        'その他'
      ],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '公式区分',
      ['公式', '準公式', '非公式', '未確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '対象一致状態',
      ['一致', '補完', '不一致', '要確認', '未確認'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '確認状態',
      ['確認済み', '未確認', '要再確認', '取得失敗', 'ページ不存在', '対象外'],
      rowCount
    );
  }

  if (definition.name === STANAVI_WB.SHEETS.MATCH) {
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '照合種別',
      [
        '情報源間照合',
        '既存DB照合',
        'マスタ照合',
        '対象スタジオ照合',
        'エリア照合',
        'URL照合',
        '箱単位照合',
        'その他'
      ],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '照合状態',
      ['一致', '補完', '不一致', '未確認', '要再確認', '対象外'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '人間確認要否',
      ['必要', '不要'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '確認優先度',
      ['高', '中', '低'],
      rowCount
    );
    stanaviWbSetValidation_(
      sheet,
      headerMap,
      '問題種別',
      [
        '値不一致',
        '対象混在疑い',
        '旧情報疑い',
        '移転疑い',
        '名称変更疑い',
        '公式URL不明',
        'マスタ未登録',
        '重複疑い',
        '情報不足',
        '取得失敗',
        'その他'
      ],
      rowCount
    );
  }
}

function stanaviWbSetColumnFormat_(sheet, headerMap, header, format, rowCount) {
  const column = headerMap[header];
  if (!column) return;

  sheet
    .getRange(STANAVI_WB.DATA_START_ROW, column, rowCount, 1)
    .setNumberFormat(format);
}

function stanaviWbSetValidation_(sheet, headerMap, header, values, rowCount) {
  const column = headerMap[header];
  if (!column) return;

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .setHelpText('HTML・ワークベンチ・GAS経由で使用する標準値です。')
    .build();

  sheet
    .getRange(STANAVI_WB.DATA_START_ROW, column, rowCount, 1)
    .setDataValidation(rule);
}

function stanaviWbProtectSheet_(sheet, columnCount) {
  const description =
    'スタナビ未公開データ保管庫｜HTML・ワークベンチ・GAS経由で更新';

  const protections = sheet.getProtections(
    SpreadsheetApp.ProtectionType.SHEET
  );

  let protection = protections.find(function(item) {
    return item.getDescription() === description;
  });

  if (!protection) {
    protection = sheet.protect().setDescription(description);
  }

  // 開発中は内容を確認できるよう、警告のみ。
  protection.setWarningOnly(true);

  sheet
    .getRange(1, 1, sheet.getMaxRows(), columnCount)
    .setFontFamily('Arial')
    .setFontColor(STANAVI_WB.TEXT);

  sheet
    .getRange(1, 1, 1, columnCount)
    .setFontColor('#FFFFFF');

  sheet
    .getRange(2, 1, 1, columnCount)
    .setFontColor(STANAVI_WB.MUTED);
}

function stanaviWbEnsureSheetSize_(sheet, minimumRows, minimumColumns) {
  if (sheet.getMaxRows() < minimumRows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      minimumRows - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < minimumColumns) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      minimumColumns - sheet.getMaxColumns()
    );
  }
}

function stanaviWbColumnNumberToLetter_(column) {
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
 * 新DB対応用の保管領域を追加する。
 *
 * 安全性：
 * - 既存シートを削除しない
 * - 既存行を削除しない
 * - 既存見出しを上書きしない
 * - 不足列のみ末尾へ追加
 */
function setupStanaviWorkbenchRepositoryExpansion() {
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(30000)) {
    throw new Error(
      '別の保管庫処理が実行中です。完了後にもう一度実行してください。'
    );
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const existingExtensions =
      getStanaviWorkbenchExistingSheetExtensions_();
    const newDefinitions =
      getStanaviWorkbenchExpansionDefinitions_();

    const result = {
      addedSheets: [],
      existingSheets: [],
      addedColumns: [],
      existingColumns: [],
      warnings: []
    };

    existingExtensions.forEach(function(extension) {
      const sheet = ss.getSheetByName(extension.name);

      if (!sheet) {
        throw new Error(
          '前提シート「' + extension.name + '」がありません。' +
          '先に setupStanaviWorkbenchRepository() を実行してください。'
        );
      }

      appendMissingStanaviWbColumns_(
        sheet,
        extension.columns.map(function(column) {
          return column.header;
        }),
        result
      );

      applyStanaviWbColumnDefinitions_(
        sheet,
        getStanaviWbHeaderMap_(sheet),
        extension.columns
      );
    });

    newDefinitions.forEach(function(definition) {
      let sheet = ss.getSheetByName(definition.name);

      if (!sheet) {
        sheet = ss.insertSheet(definition.name);
        result.addedSheets.push(definition.name);
      } else {
        result.existingSheets.push(definition.name);
      }

      setupStanaviWbExpansionSheet_(sheet, definition, result);
    });

    SpreadsheetApp.flush();

    const message = [
      '新規シート: ' + result.addedSheets.length + '件',
      '追加列: ' + result.addedColumns.length + '件',
      '既存データの削除: 0件'
    ].join('\n');

    ss.toast(
      message,
      'スタナビ｜WB新DB対応',
      8
    );

    console.log(JSON.stringify(result, null, 2));
    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 拡張後の構造を確認する。
 * データ・見出しは変更しない。
 */
function checkStanaviWorkbenchRepositoryExpansion() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const issues = [];

  getStanaviWorkbenchExistingSheetExtensions_()
    .forEach(function(extension) {
      const sheet = ss.getSheetByName(extension.name);

      if (!sheet) {
        issues.push('不足シート: ' + extension.name);
        return;
      }

      const headerMap = getStanaviWbHeaderMap_(sheet);

      extension.columns.forEach(function(column) {
        const header = column.header;
        if (!headerMap[header]) {
          issues.push(
            extension.name + ' / 不足列: ' + header
          );
        }
      });
    });

  getStanaviWorkbenchExpansionDefinitions_()
    .forEach(function(definition) {
      const sheet = ss.getSheetByName(definition.name);

      if (!sheet) {
        issues.push('不足シート: ' + definition.name);
        return;
      }

      const headerMap = getStanaviWbHeaderMap_(sheet);

      definition.headers.forEach(function(header) {
        if (!headerMap[header]) {
          issues.push(
            definition.name + ' / 不足列: ' + header
          );
        }
      });
    });

  const result = {
    ok: issues.length === 0,
    issues: issues
  };

  const message = result.ok
    ? 'ワークベンチ新DB対応保管庫の構造は正常です。'
    : '構造確認で ' + issues.length +
      '件の差異がありました。\n\n' +
      issues.join('\n');

  SpreadsheetApp.getUi().alert(
    'WB新DB対応 構造確認',
    message,
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  console.log(JSON.stringify(result, null, 2));
  return result;
}

/**
 * 既存シートへ末尾追加する列。
 * 既存列の順番は一切変更しない。
 */
function getStanaviWorkbenchExistingSheetExtensions_() {
  return [
    {
      name: STANAVI_WB_EXPANSION.SHEETS.BASIC,
      columns: getStanaviWbBasicExpansionColumns_()
    },
    {
      name: STANAVI_WB_EXPANSION.SHEETS.MATCH,
      columns: getStanaviWbMatchExpansionColumns_()
    }
  ];
}

/**
 * 新規5シートの定義。
 * 初期4シートと同様に、列名・型・入力規則を同時に定義する。
 */
function getStanaviWorkbenchExpansionDefinitions_() {
  return [
    {
      name: STANAVI_WB_EXPANSION.SHEETS.ACCESS,
      title: 'スタナビ未公開データ保管庫｜アクセス',
      note: '1駅・1路線＝1行｜ワークベンチ経由で確認・修正',
      frozenColumns: 3,
      columns: getStanaviWbAccessColumns_(),
      widths: [120, 120, 120, 120]
    },
    {
      name: STANAVI_WB_EXPANSION.SHEETS.PRICE,
      title: 'スタナビ未公開データ保管庫｜料金',
      note: '1料金区分＝1行｜取得値と人間確定候補を分離',
      frozenColumns: 3,
      columns: getStanaviWbPriceColumns_(),
      widths: [120, 120, 120, 120]
    },
    {
      name: STANAVI_WB_EXPANSION.SHEETS.TAG,
      title: 'スタナビ未公開データ保管庫｜タグ候補',
      note: 'AI自由語をタグ辞書へ照合し、人間が採否を確定',
      frozenColumns: 3,
      columns: getStanaviWbTagColumns_(),
      widths: [130, 120, 120]
    },
    {
      name: STANAVI_WB_EXPANSION.SHEETS.CONDITION,
      title: 'スタナビ未公開データ保管庫｜利用条件',
      note: '予約・追加料金・制限等を1条件1行で管理',
      frozenColumns: 3,
      columns: getStanaviWbConditionColumns_(),
      widths: [120, 120, 120, 120]
    },
    {
      name: STANAVI_WB_EXPANSION.SHEETS.NOTE,
      title: 'スタナビ未公開データ保管庫｜補足・注意',
      note: '公開情報と運営内部情報を区分して管理',
      frozenColumns: 3,
      columns: getStanaviWbNoteColumns_(),
      widths: [120, 120, 120, 120]
    }
  ].map(function(definition) {
    definition.headers = definition.columns.map(function(column) {
      return column.header;
    });
    return definition;
  });
}

function getStanaviWbBasicExpansionColumns_() {
  return [
    wbTextColumn_('広さ取得値'),
    wbNumberColumn_('広さ数値候補'),
    wbTextColumn_('広さ公式表記'),
    wbTextColumn_('天井高取得値'),
    wbNumberColumn_('天井高数値候補'),
    wbTextColumn_('天井高公式表記'),
    wbTextColumn_('利用人数取得値'),
    wbTextColumn_('利用人数種別候補'),
    wbNumberColumn_('利用人数下限候補'),
    wbNumberColumn_('利用人数上限候補'),
    wbTextColumn_('利用人数公式表記'),
    wbTextColumn_('エレベーター取得値'),
    wbEquipmentColumn_('エレベーター確定候補'),
    wbTextColumn_('白ホリ取得値'),
    wbEquipmentColumn_('白ホリ確定候補'),
    wbTextColumn_('自然光取得値'),
    wbEquipmentColumn_('自然光確定候補'),
    wbTextColumn_('遮光取得値'),
    wbEquipmentColumn_('遮光確定候補'),
    wbTextColumn_('同録取得値'),
    wbEquipmentColumn_('同録確定候補'),
    wbTextColumn_('Wi-Fi取得値'),
    wbEquipmentColumn_('Wi-Fi確定候補'),
    wbTextColumn_('メイクルーム取得値'),
    wbEquipmentColumn_('メイクルーム確定候補'),
    wbTextColumn_('控室取得値'),
    wbEquipmentColumn_('控室確定候補'),
    wbTextColumn_('キッチン取得値'),
    wbEquipmentColumn_('キッチン確定候補'),
    wbTextColumn_('シャワー取得値'),
    wbEquipmentColumn_('シャワー確定候補'),
    wbTextColumn_('バスタブ取得値'),
    wbEquipmentColumn_('バスタブ確定候補'),
    wbTextColumn_('駐車場取得値'),
    wbEquipmentColumn_('駐車場確定候補'),
    wbNumberColumn_('駐車可能台数候補'),
    wbTextColumn_('第一次確認者'), wbDateTimeColumn_('第一次確認日時'),
    wbTextColumn_('要再調査理由'), wbTextColumn_('人間確認メモ'),
    wbDateTimeColumn_('B送付日時')
  ];
}

function getStanaviWbMatchExpansionColumns_() {
  return [
    wbTextColumn_('アラートコード'),
    wbListColumn_(
      'アラート区分',
      ['修正必須', '確認必須', '確認推奨', '情報不足', '期限注意', 'システム']
    ),
    wbListColumn_(
      'アラート状態',
      ['未対応', '確認中', '解決済', '対象外', '保留']
    ),
    wbTextColumn_('解決方法'),
    wbDateTimeColumn_('解決日時'),
    wbListColumn_(
      '関連データ種別',
      ['基本', 'アクセス', '料金', 'タグ候補', '利用条件', '補足注意', '情報根拠', '照合', 'その他']
    ),
    wbTextColumn_('関連データID'),
    wbTextColumn_('画面移動先')
  ];
}

function getStanaviWbAccessColumns_() {
  return [
    wbTextColumn_('WBアクセスID'),
    wbTextColumn_('WBレコードID'),
    wbTextColumn_('入力案件ID'),
    wbTextColumn_('既存アクセスID'),
    wbTextColumn_('駅路線レコードID'),
    wbTextColumn_('鉄道事業者正式名'),
    wbTextColumn_('駅名取得値'),
    wbTextColumn_('駅名確定候補'),
    wbTextColumn_('路線名取得値'),
    wbTextColumn_('路線名確定候補'),
    wbTextColumn_('徒歩分数取得値'),
    wbNumberColumn_('徒歩分数候補'),
    wbListColumn_('代表駅候補', ['代表', '候補', '対象外']),
    wbNumberColumn_('表示順'),
    wbConfirmationColumn_('確認状態'),
    wbHumanReviewColumn_('人間確認要否'),
    wbDateTimeColumn_('作成日時'),
    wbDateTimeColumn_('最終更新日時'),
    wbRecordStateColumn_('レコード状態')
  ];
}

function getStanaviWbPriceColumns_() {
  return [
    wbTextColumn_('WB料金ID'),
    wbTextColumn_('WBレコードID'),
    wbTextColumn_('入力案件ID'),
    wbTextColumn_('既存料金ID'),
    wbTextColumn_('料金区分取得値'),
    wbListColumn_('料金区分候補', ['スチール', 'ムービー', '共通', 'その他', '未確認']),
    wbTextColumn_('通常料金取得値'),
    wbNumberColumn_('通常料金数値候補'),
    wbTextColumn_('最低利用時間取得値'),
    wbNumberColumn_('最低利用時間数値候補'),
    wbTextColumn_('公式料金表記'),
    wbTextColumn_('適用条件'),
    wbConfirmationColumn_('確認状態'),
    wbHumanReviewColumn_('人間確認要否'),
    wbDateTimeColumn_('作成日時'),
    wbDateTimeColumn_('最終更新日時'),
    wbRecordStateColumn_('レコード状態')
  ];
}

function getStanaviWbTagColumns_() {
  return [
    wbTextColumn_('WBタグ候補ID'),
    wbTextColumn_('WBレコードID'),
    wbTextColumn_('入力案件ID'),
    wbListColumn_('候補種別', ['特徴', '利用目的', '設備', 'テイスト', 'その他']),
    wbTextColumn_('AI取得語'),
    wbTextColumn_('正規化候補語'),
    wbTextColumn_('候補タグID'),
    wbTextColumn_('候補標準タグ名'),
    wbTextColumn_('候補理由'),
    wbTextColumn_('公式根拠'),
    wbListColumn_('辞書照合状態', ['一致', '同義語一致', '候補あり', '一致なし', '未確認']),
    wbListColumn_('採用状態', ['未確認', '採用', '不採用', '新タグ検討']),
    wbHumanReviewColumn_('人間確認要否'),
    wbTextColumn_('確認者'),
    wbDateTimeColumn_('確認日時'),
    wbDateTimeColumn_('作成日時'),
    wbDateTimeColumn_('最終更新日時'),
    wbRecordStateColumn_('レコード状態')
  ];
}

function getStanaviWbConditionColumns_() {
  return [
    wbTextColumn_('WB条件ID'),
    wbTextColumn_('WBレコードID'),
    wbTextColumn_('入力案件ID'),
    wbTextColumn_('既存条件ID'),
    wbTextColumn_('対象項目'),
    wbTextColumn_('対象利用目的'),
    wbTextColumn_('対象料金区分'),
    wbListColumn_(
      '条件種別',
      ['要予約', '別料金', '利用制限', '時間制限', '人数制限', '曜日条件', '撮影内容制限', 'その他']
    ),
    wbTextColumn_('条件内容取得値'),
    wbTextColumn_('条件内容確定候補'),
    wbPublishColumn_('公開候補'),
    wbPublishColumn_('カード判定候補'),
    wbConfirmationColumn_('確認状態'),
    wbHumanReviewColumn_('人間確認要否'),
    wbDateTimeColumn_('作成日時'),
    wbDateTimeColumn_('最終更新日時'),
    wbRecordStateColumn_('レコード状態')
  ];
}

function getStanaviWbNoteColumns_() {
  return [
    wbTextColumn_('WB情報ID'),
    wbTextColumn_('WBレコードID'),
    wbTextColumn_('入力案件ID'),
    wbTextColumn_('既存情報ID'),
    wbListColumn_(
      '情報区分',
      ['公開補足', '公開注意', '収集注意', '審査注意', '再調査メモ', 'その他']
    ),
    wbTextColumn_('対象項目'),
    wbTextColumn_('内容取得値'),
    wbTextColumn_('内容確定候補'),
    wbPublishColumn_('公開候補'),
    wbPublishColumn_('検索利用候補'),
    wbConfirmationColumn_('確認状態'),
    wbHumanReviewColumn_('人間確認要否'),
    wbDateTimeColumn_('作成日時'),
    wbDateTimeColumn_('最終更新日時'),
    wbRecordStateColumn_('レコード状態')
  ];
}

function wbTextColumn_(header) {
  return { header: header, numberFormat: '@' };
}

function wbNumberColumn_(header) {
  return { header: header, numberFormat: '0.##' };
}

function wbDateTimeColumn_(header) {
  return { header: header, numberFormat: 'yyyy-mm-dd hh:mm:ss' };
}

function wbListColumn_(header, allowedValues) {
  return {
    header: header,
    allowedValues: allowedValues
  };
}

function wbEquipmentColumn_(header) {
  return wbListColumn_(
    header,
    ['あり', 'なし', '未確認', '条件付き']
  );
}

function wbConfirmationColumn_(header) {
  return wbListColumn_(
    header,
    ['未確認', '確認中', '確認済み', '要再確認', '対象外']
  );
}

function wbHumanReviewColumn_(header) {
  return wbListColumn_(header, ['必要', '不要']);
}

function wbRecordStateColumn_(header) {
  return wbListColumn_(header, ['有効', '無効', '削除予定']);
}

function wbPublishColumn_(header) {
  return wbListColumn_(header, ['可', '不可', '未確認']);
}

function setupStanaviWbExpansionSheet_(
  sheet,
  definition,
  result
) {
  ensureStanaviWbExpansionSheetSize_(
    sheet,
    STANAVI_WB_EXPANSION.DATA_START_ROW +
      STANAVI_WB_EXPANSION.MIN_DATA_ROWS,
    definition.headers.length
  );

  sheet.setFrozenRows(STANAVI_WB_EXPANSION.HEADER_ROW);
  sheet.setFrozenColumns(definition.frozenColumns || 0);
  sheet.setHiddenGridlines(true);

  if (sheet.getRange(1, 1).isBlank()) {
    sheet.getRange(1, 1).setValue(definition.title);
  }

  if (sheet.getRange(2, 1).isBlank()) {
    sheet.getRange(2, 1).setValue(definition.note);
  }

  appendMissingStanaviWbColumns_(
    sheet,
    definition.headers,
    result
  );

  const lastColumn = Math.max(
    sheet.getLastColumn(),
    definition.headers.length
  );

  sheet
    .getRange(1, 1, 1, lastColumn)
    .setBackground(STANAVI_WB_EXPANSION.NAVY)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(14)
    .setVerticalAlignment('middle');

  sheet
    .getRange(2, 1, 1, lastColumn)
    .setBackground(STANAVI_WB_EXPANSION.SUB_BG)
    .setFontColor(STANAVI_WB_EXPANSION.MUTED)
    .setFontSize(10)
    .setVerticalAlignment('middle');

  sheet
    .getRange(
      STANAVI_WB_EXPANSION.HEADER_ROW,
      1,
      1,
      lastColumn
    )
    .setBackground(STANAVI_WB_EXPANSION.HEADER_BG)
    .setFontColor(STANAVI_WB_EXPANSION.NAVY)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      STANAVI_WB_EXPANSION.BORDER,
      SpreadsheetApp.BorderStyle.SOLID
    );

  sheet.setRowHeight(1, 34);
  sheet.setRowHeight(2, 24);
  sheet.setRowHeight(STANAVI_WB_EXPANSION.HEADER_ROW, 42);

  definition.widths.forEach(function(width, index) {
    sheet.setColumnWidth(index + 1, width);
  });

  for (
    let column = definition.widths.length + 1;
    column <= lastColumn;
    column++
  ) {
    sheet.setColumnWidth(column, 130);
  }

  ensureStanaviWbExpansionFilter_(sheet, lastColumn);

  const headerMap = getStanaviWbHeaderMap_(sheet);

  resetStanaviWbExpansionColumnRules_(
    sheet,
    headerMap,
    definition.columns
  );

  protectStanaviWbExpansionSheet_(sheet);
}

function appendMissingStanaviWbColumns_(
  sheet,
  requiredHeaders,
  result
) {
  const headerMap = getStanaviWbHeaderMap_(sheet);
  let lastHeaderColumn =
    getStanaviWbLastHeaderColumn_(sheet);

  requiredHeaders.forEach(function(header) {
    if (headerMap[header]) {
      result.existingColumns.push(
        sheet.getName() + ' / ' + header
      );
      return;
    }

    /*
     * タイトル・説明がA列に存在していても、
     * 見出し行が空ならA列から開始する。
     *
     * sheet.getLastColumn() は使わない。
     * 見出し行だけを基準に追加位置を決める。
     */
    const newColumn = lastHeaderColumn + 1;

    if (sheet.getMaxColumns() < newColumn) {
      sheet.insertColumnsAfter(
        sheet.getMaxColumns(),
        newColumn - sheet.getMaxColumns()
      );
    }

    sheet
      .getRange(
        STANAVI_WB_EXPANSION.HEADER_ROW,
        newColumn
      )
      .setValue(header);

    sheet.setColumnWidth(newColumn, 130);

    result.addedColumns.push(
      sheet.getName() + ' / ' + header
    );

    headerMap[header] = newColumn;
    lastHeaderColumn = newColumn;
  });
}

/**
 * 見出し行で最後に値が入っている列番号を返す。
 * タイトル行・説明行は判定に使用しない。
 */
function getStanaviWbLastHeaderColumn_(sheet) {
  const maxColumns = Math.max(
    sheet.getMaxColumns(),
    1
  );

  const headers = sheet
    .getRange(
      STANAVI_WB_EXPANSION.HEADER_ROW,
      1,
      1,
      maxColumns
    )
    .getDisplayValues()[0];

  for (
    let index = headers.length - 1;
    index >= 0;
    index--
  ) {
    if (String(headers[index] || '').trim()) {
      return index + 1;
    }
  }

  return 0;
}

function getStanaviWbHeaderMap_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet
    .getRange(
      STANAVI_WB_EXPANSION.HEADER_ROW,
      1,
      1,
      lastColumn
    )
    .getDisplayValues()[0];

  const map = {};

  headers.forEach(function(header, index) {
    const normalized = String(header || '').trim();

    if (normalized && !map[normalized]) {
      map[normalized] = index + 1;
    }
  });

  return map;
}

/**
 * 追加5シートの入力規則を列定義どおりに再設定する。
 *
 * 変更対象：
 * - 入力規則
 * - 数値・日時等の表示形式
 *
 * 変更しないもの：
 * - セル値
 * - 見出し
 * - 行・列
 * - シート名
 * - フィルタ
 * - 保護設定
 *
 * 実行関数：
 * repairStanaviWorkbenchExpansionColumnRules()
 */
function repairStanaviWorkbenchExpansionColumnRules() {
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(30000)) {
    throw new Error(
      '別の保管庫処理が実行中です。完了後にもう一度実行してください。'
    );
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const definitions =
      getStanaviWorkbenchExpansionDefinitions_();

    const result = {
      ok: true,
      repairedSheets: [],
      missingSheets: [],
      missingHeaders: [],
      changedValues: 0
    };

    definitions.forEach(function(definition) {
      const sheet = ss.getSheetByName(
        definition.name
      );

      if (!sheet) {
        result.ok = false;
        result.missingSheets.push(
          definition.name
        );
        return;
      }

      const headerMap =
        getStanaviWbHeaderMap_(sheet);

      definition.columns.forEach(
        function(columnDefinition) {
          if (
            !headerMap[
              columnDefinition.header
            ]
          ) {
            result.ok = false;
            result.missingHeaders.push(
              definition.name +
              ' / ' +
              columnDefinition.header
            );
          }
        }
      );

      if (
        result.missingHeaders.some(
          function(item) {
            return item.indexOf(
              definition.name + ' / '
            ) === 0;
          }
        )
      ) {
        return;
      }

      resetStanaviWbExpansionColumnRules_(
        sheet,
        headerMap,
        definition.columns
      );

      result.repairedSheets.push(
        definition.name
      );
    });

    SpreadsheetApp.flush();

    console.log(
      JSON.stringify(result, null, 2)
    );

    SpreadsheetApp.getUi().alert(
      'WB追加5シート 入力規則再設定',
      result.ok
        ? [
            '完了',
            '',
            '再設定シート: ' +
              result.repairedSheets.length +
              '件',
            'セル値の変更: 0件',
            '見出し・行・列の変更: 0件'
          ].join('\n')
        : [
            '未完了',
            '',
            '不足シート: ' +
              result.missingSheets.length +
              '件',
            '不足見出し: ' +
              result.missingHeaders.length +
              '件',
            '',
            '実行ログを確認してください。'
          ].join('\n'),
      SpreadsheetApp.getUi().ButtonSet.OK
    );

    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 対象シートの入力規則を一度すべて解除し、
 * 現在の見出し位置を基準に列定義を再適用する。
 *
 * セル値は変更しない。
 */
function resetStanaviWbExpansionColumnRules_(
  sheet,
  headerMap,
  columns
) {
  const rowCount = Math.max(
    sheet.getMaxRows() -
      STANAVI_WB_EXPANSION.DATA_START_ROW + 1,
    1
  );

  /*
   * 初回生成時に右へずれた入力規則が
   * 定義列の外側へ残っている可能性もあるため、
   * データ領域の全列から入力規則だけを解除する。
   */
  sheet
    .getRange(
      STANAVI_WB_EXPANSION.DATA_START_ROW,
      1,
      rowCount,
      sheet.getMaxColumns()
    )
    .clearDataValidations();

  applyStanaviWbColumnDefinitions_(
    sheet,
    headerMap,
    columns
  );
}

function applyStanaviWbColumnDefinitions_(
  sheet,
  headerMap,
  columns
) {
  const rowCount = Math.max(
    sheet.getMaxRows() -
      STANAVI_WB_EXPANSION.DATA_START_ROW + 1,
    1
  );

  columns.forEach(function(definition) {
    const column = headerMap[definition.header];

    if (!column) {
      return;
    }

    const range = sheet.getRange(
      STANAVI_WB_EXPANSION.DATA_START_ROW,
      column,
      rowCount,
      1
    );

    // 初期4シートと同様に、列定義を正として再設定する。
    range.clearDataValidations();

    if (definition.numberFormat) {
      range.setNumberFormat(definition.numberFormat);
    }

    if (definition.allowedValues) {
      const rule = SpreadsheetApp
        .newDataValidation()
        .requireValueInList(
          definition.allowedValues,
          true
        )
        .setAllowInvalid(false)
        .setHelpText(
          'HTML・ワークベンチ・GAS経由で使用する標準値です。'
        )
        .build();

      range.setDataValidation(rule);
    }
  });
}

function ensureStanaviWbExpansionSheetSize_(
  sheet,
  minRows,
  minColumns
) {
  if (sheet.getMaxRows() < minRows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      minRows - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < minColumns) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      minColumns - sheet.getMaxColumns()
    );
  }
}

function ensureStanaviWbExpansionFilter_(
  sheet,
  columnCount
) {
  const existingFilter = sheet.getFilter();

  if (existingFilter) {
    const range = existingFilter.getRange();

    if (
      range.getRow() === STANAVI_WB_EXPANSION.HEADER_ROW &&
      range.getColumn() === 1 &&
      range.getNumColumns() === columnCount
    ) {
      return;
    }

    existingFilter.remove();
  }

  const filterRowCount = Math.max(
    sheet.getMaxRows() -
      STANAVI_WB_EXPANSION.HEADER_ROW + 1,
    2
  );

  sheet
    .getRange(
      STANAVI_WB_EXPANSION.HEADER_ROW,
      1,
      filterRowCount,
      columnCount
    )
    .createFilter();
}

function protectStanaviWbExpansionSheet_(sheet) {
  const description =
    'スタナビ未公開データ保管庫｜ワークベンチ・GAS経由で更新';

  const protections = sheet.getProtections(
    SpreadsheetApp.ProtectionType.SHEET
  );

  let protection = protections.find(function(item) {
    return item.getDescription() === description;
  });

  if (!protection) {
    protection = sheet
      .protect()
      .setDescription(description);
  }

  protection.setWarningOnly(true);
}