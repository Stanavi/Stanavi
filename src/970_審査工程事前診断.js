/**
 * 970_審査工程事前診断.gs
 * スタナビ｜審査工程の書込み前・読取専用総合診断
 *
 * この関数はシート、セル、入力規則、数式を一切変更しない。
 * PLAY STUDIO 撮影スペースの工程復帰・第一次確認・公開候補送付の前に、
 * 実際の値と規則を確認するためだけに使用する。
 */

function diagnoseStanaviReviewWorkflowBeforeWrite() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetName = 'PLAY STUDIO 撮影スペース';
  const report = {
    ok: true,
    readOnly: true,
    executedAt: new Date().toISOString(),
    targetStudioName: targetName,
    sheets: {},
    findings: [],
    nextAction: 'この結果を確認するまで、復帰・第一次確認・公開候補への書込みは実行しない。'
  };

  const basic = diagnoseStanaviSheet_(ss, 'WB_基本', targetName, true);
  report.sheets.WB_基本 = basic;
  if (!basic.exists) report.findings.push('WB_基本が見つかりません。');
  if (basic.matchCount !== 1) report.findings.push('対象スタジオ名の一致件数は ' + basic.matchCount + ' 件です。WBレコードIDを一意に特定できません。');

  const recordId = basic.matchedRecordId || '';
  report.recordId = recordId;
  report.sheets.公開DB_B = diagnoseStanaviSheet_(ss, '公開DB_B', recordId, false);
  report.sheets.公開DB_A = diagnoseStanaviSheet_(ss, '公開DB_A', recordId, false);
  report.sheets.スタナビDB_処理ログ = diagnoseStanaviProcessLog_(ss, recordId);

  if (basic.targetRow) {
    const stateCell = basic.cells.find(function(cell) { return cell.header === 'WB状態'; });
    if (stateCell) {
      report.workflowState = stateCell.value;
      report.stateValidation = stateCell.validation;
      if (!validationAllowsValue_(stateCell.validation, '審査中')) {
        report.findings.push('WB状態セルは「審査中」を許可していません。');
      }
    }
  }

  console.log(JSON.stringify(report, null, 2));
  return report;
}

function diagnoseStanaviSheet_(ss, sheetName, keyValue, isBasic) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { exists: false, sheetName: sheetName };
  const headerRow = 3;
  const dataStartRow = 4;
  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  const headers = sheet.getRange(headerRow, 1, 1, lastColumn).getDisplayValues()[0].map(String);
  const keyHeader = isBasic ? 'スタジオ名正規化候補' : 'WBレコードID';
  const fallbackHeader = isBasic ? 'スタジオ名公式表記' : 'スタジオID';
  const keyColumn = headers.indexOf(keyHeader) + 1 || headers.indexOf(fallbackHeader) + 1;
  const result = { exists: true, sheetName: sheetName, headerRow: headerRow, dataStartRow: dataStartRow, headers: headers, matchCount: 0, targetRow: 0, cells: [], nextWriteRow: lastRow + 1 };
  if (lastRow < dataStartRow || !keyColumn) return result;
  const values = sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastColumn).getDisplayValues();
  const matches = values.map(function(row, index) { return { row: row, rowNumber: dataStartRow + index }; }).filter(function(item) {
    if (isBasic) {
      return ['スタジオ名正規化候補','スタジオ名公式表記','スタジオ名取得値'].some(function(header) {
        const column = headers.indexOf(header);
        return column >= 0 && String(item.row[column] || '').trim() === String(keyValue || '').trim();
      });
    }
    return String(item.row[keyColumn - 1] || '').trim() === String(keyValue || '').trim();
  });
  result.matchCount = matches.length;
  if (matches.length !== 1) return result;
  result.targetRow = matches[0].rowNumber;
  const range = sheet.getRange(result.targetRow, 1, 1, lastColumn);
  const rawValues = range.getValues()[0];
  const displayValues = range.getDisplayValues()[0];
  const formulas = range.getFormulas()[0];
  const validations = range.getDataValidations()[0];
  result.cells = headers.map(function(header, index) {
    return {
      header: header,
      column: index + 1,
      a1: sheet.getRange(result.targetRow, index + 1).getA1Notation(),
      value: displayValues[index],
      rawValue: serializeStanaviDiagnosticValue_(rawValues[index]),
      formula: formulas[index] || '',
      validation: serializeStanaviDiagnosticValidation_(validations[index])
    };
  });
  const idIndex = headers.indexOf('WBレコードID');
  result.matchedRecordId = idIndex >= 0 ? String(displayValues[idIndex] || '').trim() : '';
  return result;
}

function diagnoseStanaviProcessLog_(ss, recordId) {
  const result = diagnoseStanaviSheet_(ss, 'スタナビDB_処理ログ', recordId, false);
  if (!result.exists) return result;
  const sheet = ss.getSheetByName('スタナビDB_処理ログ');
  const row = Math.max(sheet.getLastRow() + 1, 4);
  const width = sheet.getLastColumn();
  const headers = sheet.getRange(3, 1, 1, width).getDisplayValues()[0].map(String);
  const validations = sheet.getRange(row, 1, 1, width).getDataValidations()[0];
  result.nextWriteRow = row;
  result.nextWriteValidations = headers.map(function(header, index) {
    return { header: header, column: index + 1, a1: sheet.getRange(row, index + 1).getA1Notation(), validation: serializeStanaviDiagnosticValidation_(validations[index]) };
  });
  return result;
}

function serializeStanaviDiagnosticValidation_(rule) {
  if (!rule) return { exists: false };
  let criteriaValues = [];
  try {
    criteriaValues = (rule.getCriteriaValues() || []).map(serializeStanaviDiagnosticValue_);
  } catch (error) {
    criteriaValues = ['取得失敗: ' + error.message];
  }
  return { exists: true, type: String(rule.getCriteriaType()), values: criteriaValues, allowInvalid: rule.getAllowInvalid(), helpText: rule.getHelpText() || '' };
}

function serializeStanaviDiagnosticValue_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  if (value && typeof value.getA1Notation === 'function') return { range: value.getSheet().getName() + '!' + value.getA1Notation() };
  if (Array.isArray(value)) return value.map(serializeStanaviDiagnosticValue_);
  return value == null ? '' : String(value);
}

function validationAllowsValue_(validation, value) {
  if (!validation || !validation.exists) return true;
  if (validation.type !== 'VALUE_IN_LIST') return true;
  const list = Array.isArray(validation.values[0]) ? validation.values[0] : validation.values;
  return list.map(String).indexOf(String(value)) >= 0;
}

/** 実行ログ上限を超えないよう、工程処理で触るセルだけを表示する。 */
function diagnoseStanaviReviewWorkflowWriteCells() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const basic = diagnoseStanaviSheet_(ss, 'WB_基本', 'PLAY STUDIO 撮影スペース', true);
  const recordId = basic.matchedRecordId || '';
  const headers = [
    'WBレコードID', '入力案件ID', 'WB状態', '第一次確認者', '第一次確認日時',
    '要再調査理由', '人間確認メモ', '最終更新日時', '最終更新主体',
    'B公開候補ID', 'B送付日時', '既存スタジオID'
  ];
  const compact = {
    ok: basic.exists && basic.matchCount === 1,
    readOnly: true,
    recordId: recordId,
    targetRow: basic.targetRow || 0,
    workflowCells: (basic.cells || []).filter(function(cell) { return headers.indexOf(cell.header) >= 0; }),
    publicB: diagnoseStanaviSheet_(ss, '公開DB_B', recordId, false),
    publicA: diagnoseStanaviSheet_(ss, '公開DB_A', recordId, false),
    processLog: diagnoseStanaviProcessLog_(ss, recordId)
  };
  /* 公開DBの全セルは不要なので、存在・一致件数・次行規則だけに縮小する。 */
  ['publicB','publicA'].forEach(function(key) {
    const value = compact[key];
    compact[key] = { exists: value.exists, matchCount: value.matchCount, targetRow: value.targetRow, nextWriteRow: value.nextWriteRow };
  });
  compact.processLog = {
    exists: compact.processLog.exists,
    matchCount: compact.processLog.matchCount,
    nextWriteRow: compact.processLog.nextWriteRow,
    nextWriteValidations: compact.processLog.nextWriteValidations
  };
  console.log(JSON.stringify(compact, null, 2));
  return compact;
}

/**
 * 公開候補差戻しのための読取専用事前診断。
 *
 * 対象: PLAY STUDIO 撮影スペース（現時点では ST00001 を想定しない）
 *
 * この関数は、WB保管庫・公開DB_B・公開DB_A・処理ログを一切変更しない。
 * 実行結果で「公開候補にある対象」「公開DB_Aが空」「WB状態」を実測してから、
 * 公開候補差戻しAPIを作成・実行する。
 */
function diagnoseStanaviPublicCandidateReturnPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetName = 'PLAY STUDIO 撮影スペース';
  const basic = diagnoseStanaviSheet_(ss, 'WB_基本', targetName, true);
  const basicByHeader = {};
  (basic.cells || []).forEach(function(cell) { basicByHeader[cell.header] = cell; });
  const studioId = String((basicByHeader['既存スタジオID'] || {}).value || '').trim();
  const wbState = String((basicByHeader['WB状態'] || {}).value || '').trim();
  const b = studioId ? diagnoseStanaviSheet_(ss, '公開DB_B', studioId, false) : { exists: false, reason: 'WB_基本の既存スタジオIDが空です。' };
  const a = studioId ? diagnoseStanaviSheet_(ss, '公開DB_A', studioId, false) : { exists: false, reason: 'WB_基本の既存スタジオIDが空です。' };
  const bByHeader = {};
  (b.cells || []).forEach(function(cell) { bByHeader[cell.header] = cell; });
  const report = {
    ok: basic.exists && basic.matchCount === 1 && !!studioId,
    readOnly: true,
    executedAt: new Date().toISOString(),
    targetStudioName: targetName,
    recordId: basic.matchedRecordId || '',
    studioId: studioId,
    wb: {
      matchCount: basic.matchCount || 0,
      targetRow: basic.targetRow || 0,
      state: wbState,
      stateCell: basicByHeader['WB状態'] || null,
      firstReviewer: (basicByHeader['第一次確認者'] || {}).value || '',
      firstConfirmedAt: (basicByHeader['第一次確認日時'] || {}).value || '',
      bSentAt: (basicByHeader['B送付日時'] || {}).value || ''
    },
    publicB: {
      exists: !!b.exists,
      matchCount: b.matchCount || 0,
      targetRow: b.targetRow || 0,
      studioId: (bByHeader['スタジオID'] || {}).value || '',
      studioName: (bByHeader['スタジオ名'] || {}).value || '',
      publicState: (bByHeader['公開状態'] || {}).value || '',
      publicStateCell: bByHeader['公開状態'] || null,
      updatedAt: (bByHeader['公開更新日時'] || {}).value || ''
    },
    publicA: {
      exists: !!a.exists,
      matchCount: a.matchCount || 0,
      targetRow: a.targetRow || 0
    },
    processLog: {
      nextWriteRow: diagnoseStanaviProcessLog_(ss, basic.matchedRecordId || '').nextWriteRow || 0
    },
    proposedReturn: {
      wbState: '審査中',
      preservesStudioId: true,
      touchesPublicA: false,
      deletesPublicBRow: false
    },
    phase: '',
    blockers: [],
    nextAction: '結果を確認するまで、公開候補差戻しの書込みは実行しない。'
  };

  const bState = String((bByHeader['公開状態'] || {}).value || '').trim();
  if (basic.matchCount !== 1) report.blockers.push('WB保管庫で対象レコードを一意に特定できません。');
  if (!studioId) report.blockers.push('WB保管庫に正式スタジオIDがありません。');
  if ((b.matchCount || 0) !== 1) report.blockers.push('公開DB_Bで正式スタジオIDの一致件数が1件ではありません。');
  if ((a.matchCount || 0) !== 0) report.blockers.push('公開DB_Aに同じ正式スタジオIDが存在します。差戻しは実行しません。');

  if (wbState === '次回候' && bState === '次回候') {
    report.phase = '公開候補差戻し前';
    report.nextAction = report.blockers.length ? '阻害条件を解消するまで、公開候補差戻しは実行しない。' : '公開候補差戻しを実行できる状態です。';
  } else if (wbState === '審査中' && bState === '審査中') {
    report.phase = '公開候補差戻し後';
    if ((report.wb.firstReviewer || '') !== '') report.blockers.push('差戻し後なのに第一次確認者が残っています。');
    if ((report.wb.firstConfirmedAt || '') !== '') report.blockers.push('差戻し後なのに第一次確認日時が残っています。');
    if ((report.wb.bSentAt || '') !== '') report.blockers.push('差戻し後なのにB送付日時が残っています。');
    report.nextAction = report.blockers.length ? '差戻し後の状態に不整合があります。書込みは行わず確認してください。' : '公開候補差戻し後の状態は正常です。第一次確認から新工程をテストできます。';
  } else {
    report.phase = '不整合または対象外の工程状態';
    report.blockers.push('WB状態と公開DB_Bの公開状態の組み合わせが差戻し前後の想定と一致しません。WB: ' + (wbState || '空欄') + ' / B: ' + (bState || '空欄'));
    report.nextAction = '書込みは行わず、工程状態の組み合わせを確認してください。';
  }
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 第二次確認と公開候補送付の実装前に、対象レコードの実セルを読取確認する。
 * 変更は一切行わない。
 */
function diagnoseStanaviSecondCheckImplementationPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const basic = diagnoseStanaviSheet_(ss, 'WB_基本', 'PLAY STUDIO 撮影スペース', true);
  const byHeader = {};
  (basic.cells || []).forEach(function(cell) { byHeader[cell.header] = cell; });
  const studioId = String((byHeader['既存スタジオID'] || {}).value || '').trim();
  const b = studioId ? diagnoseStanaviSheet_(ss, '公開DB_B', studioId, false) : { exists: false, matchCount: 0, cells: [] };
  const a = studioId ? diagnoseStanaviSheet_(ss, '公開DB_A', studioId, false) : { exists: false, matchCount: 0, cells: [] };
  const bByHeader = {};
  (b.cells || []).forEach(function(cell) { bByHeader[cell.header] = cell; });
  const requiredHeaders = [
    'WBレコードID', 'WB状態', '既存スタジオID',
    '第一次確認者', '第一次確認日時',
    '第二次確認者', '第二次確認日時',
    'B送付日時', '公開日時', '人間確認メモ', '最終更新日時', '最終更新主体'
  ];
  const report = {
    ok: basic.exists && basic.matchCount === 1,
    readOnly: true,
    executedAt: new Date().toISOString(),
    recordId: basic.matchedRecordId || '',
    studioId: studioId,
    wb: {
      targetRow: basic.targetRow || 0,
      cells: requiredHeaders.map(function(header) { return byHeader[header] || { header: header, missing: true }; })
    },
    publicB: {
      exists: !!b.exists,
      matchCount: b.matchCount || 0,
      targetRow: b.targetRow || 0,
      publicState: (bByHeader['公開状態'] || {}).value || '',
      publicStateCell: bByHeader['公開状態'] || null
    },
    publicA: { exists: !!a.exists, matchCount: a.matchCount || 0, targetRow: a.targetRow || 0 },
    processLog: { nextWriteRow: diagnoseStanaviProcessLog_(ss, basic.matchedRecordId || '').nextWriteRow || 0 },
    findings: [],
    nextAction: '結果を確認するまで、第二次確認・公開候補送付の書込みは実行しない。'
  };
  if (basic.matchCount !== 1) report.findings.push('WB保管庫で対象を一意に特定できません。');
  requiredHeaders.forEach(function(header) {
    if (!byHeader[header]) report.findings.push('WB_基本に「' + header + '」列がありません。');
  });
  if (String((byHeader['WB状態'] || {}).value || '').trim() !== '審査中') {
    report.findings.push('現在のWB状態は審査中ではありません。現在値: ' + ((byHeader['WB状態'] || {}).value || '空欄'));
  }
  if ((b.matchCount || 0) !== 1) report.findings.push('公開DB_Bの既存スナップショット件数は1件ではありません。');
  if ((a.matchCount || 0) !== 0) report.findings.push('公開DB_Aに同じ正式スタジオIDが存在します。');
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 公開管理（通常公開・特別公開）実装前の読取専用診断。
 * 公開DB_A/B、設定、処理ログを一切変更しない。
 */
function diagnoseStanaviPublishManagementPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bSheet = ss.getSheetByName('公開DB_B');
  const aSheet = ss.getSheetByName('公開DB_A');
  const settingsSheet = ss.getSheetByName('スタナビDB_設定');
  const result = {
    ok: !!bSheet && !!aSheet && !!settingsSheet,
    readOnly: true,
    executedAt: new Date().toISOString(),
    publicB: diagnoseStanaviPublishSheet_(bSheet),
    publicA: diagnoseStanaviPublishSheet_(aSheet),
    settings: diagnoseStanaviPublishSettings_(settingsSheet),
    processLog: diagnoseStanaviProcessLog_(ss, 'ST00001'),
    findings: [],
    nextAction: 'この結果を確認するまで、通常公開・特別公開・公開DB_Aへの書込みは実行しない。'
  };
  if (!bSheet) result.findings.push('公開DB_Bがありません。');
  if (!aSheet) result.findings.push('公開DB_Aがありません。');
  if (!settingsSheet) result.findings.push('スタナビDB_設定がありません。');
  console.log(JSON.stringify(result, null, 2));
  return result;
}

function diagnoseStanaviPublishSheet_(sheet) {
  if (!sheet) return { exists: false };
  const headerRow = 3;
  const dataStartRow = 4;
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(headerRow, 1, 1, lastColumn).getDisplayValues()[0].map(String);
  const rows = lastRow >= dataStartRow ? sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastColumn).getDisplayValues() : [];
  const objects = rows.map(function(row, index) {
    const item = { row: dataStartRow + index };
    headers.forEach(function(header, column) { item[header] = row[column]; });
    return item;
  });
  const candidate = objects.filter(function(row) { return String(row['公開状態'] || '').trim() === '次回候'; });
  const stateColumn = headers.indexOf('公開状態') + 1;
  const stateValidation = stateColumn && lastRow >= dataStartRow ? serializeStanaviDiagnosticValidation_(sheet.getRange(dataStartRow, stateColumn).getDataValidation()) : { exists: false };
  return {
    exists: true,
    headerRow: headerRow,
    dataStartRow: dataStartRow,
    headers: headers,
    totalRecordCount: objects.length,
    candidateCount: candidate.length,
    candidates: candidate.map(function(row) {
      return { row: row.row, studioId: row['スタジオID'] || '', studioName: row['スタジオ名'] || '', publicState: row['公開状態'] || '', updatedAt: row['公開更新日時'] || '' };
    }),
    publicStateValidation: stateValidation
  };
}

function diagnoseStanaviPublishSettings_(sheet) {
  if (!sheet) return { exists: false };
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const rows = lastRow >= 4 ? sheet.getRange(4, 1, lastRow - 3, lastColumn).getDisplayValues() : [];
  return {
    exists: true,
    headers: sheet.getRange(3, 1, 1, lastColumn).getDisplayValues()[0].map(String),
    rows: rows.map(function(row, index) { return { row: index + 4, settingName: row[0] || '', settingValue: row[1] || '', description: row[2] || '' }; })
  };
}

/**
 * 駅マスター等の実装前に、現在のシート構成・入力規則を読取確認する。
 *
 * 変更しないもの:
 * - シート、行、列、セル値、数式、入力規則、保護設定
 * - WB保管庫、公開DB_A/B、正本DB
 *
 * この診断結果を確認してから、NOWで必要なマスターの種類・配置・入力規則を確定する。
 */
function diagnoseStanaviMasterFoundationPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const sheetReports = sheets.map(diagnoseStanaviMasterSheet_);
  const candidateMasters = sheetReports.filter(function(sheet) {
    return /マスター|master|駅|路線|エリア|タグ/i.test(sheet.sheetName);
  });
  const expectedMasterKeywords = [
    { key: 'station', label: '駅マスター', patterns: ['駅マスター', '駅'] },
    { key: 'route', label: '路線マスター', patterns: ['路線マスター', '路線'] },
    { key: 'area', label: 'エリアマスター', patterns: ['エリアマスター', 'エリア'] },
    { key: 'tag', label: 'タグマスター', patterns: ['タグマスター', 'タグ'] }
  ];
  const masterPresence = expectedMasterKeywords.map(function(master) {
    const matches = sheetReports.filter(function(sheet) {
      return master.patterns.some(function(pattern) {
        return sheet.sheetName.indexOf(pattern) >= 0;
      });
    });
    return {
      key: master.key,
      label: master.label,
      exists: matches.length > 0,
      matchedSheets: matches.map(function(sheet) { return sheet.sheetName; })
    };
  });
  const report = {
    ok: true,
    readOnly: true,
    executedAt: new Date().toISOString(),
    spreadsheetName: ss.getName(),
    sheetCount: sheetReports.length,
    sheets: sheetReports,
    masterCandidateSheets: candidateMasters,
    masterPresence: masterPresence,
    workbenchInputRules: {
      basic: diagnoseStanaviMasterInputRules_(ss, 'WB_基本'),
      access: diagnoseStanaviMasterInputRules_(ss, 'WB_アクセス')
    },
    findings: [],
    nextAction: 'この結果を確認するまで、マスター用シート・列・入力規則は新設／変更しない。'
  };

  if (!report.workbenchInputRules.basic.exists) {
    report.findings.push('WB_基本が見つかりません。');
  }
  if (!report.workbenchInputRules.access.exists) {
    report.findings.push('WB_アクセスが見つかりません。');
  }
  masterPresence.forEach(function(master) {
    if (!master.exists) {
      report.findings.push(master.label + 'に該当する既存シートは確認できません。');
    }
  });

  console.log(JSON.stringify(report, null, 2));
  return report;
}

/** シートの構成だけを要約する。値・規則の変更は行わない。 */
function diagnoseStanaviMasterSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const previewRowCount = Math.min(5, Math.max(1, lastRow));
  const previewColumnCount = Math.min(30, Math.max(1, lastColumn));
  const preview = sheet.getRange(1, 1, previewRowCount, previewColumnCount).getDisplayValues();
  const headerCandidates = preview.map(function(row, index) {
    return {
      row: index + 1,
      values: row.map(function(value) { return String(value || '').trim(); }).filter(Boolean)
    };
  }).filter(function(row) { return row.values.length > 0; });

  return {
    sheetName: sheet.getName(),
    hidden: sheet.isSheetHidden(),
    maxRows: sheet.getMaxRows(),
    maxColumns: sheet.getMaxColumns(),
    lastRow: lastRow,
    lastColumn: lastColumn,
    headerCandidates: headerCandidates
  };
}

/**
 * WB入力欄の現在の入力規則を一覧化する。
 * 実データ行がない場合も、通常の入力開始行（4行目）だけを読取確認する。
 */
function diagnoseStanaviMasterInputRules_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { exists: false, sheetName: sheetName };

  const headerRow = 3;
  const dataRow = 4;
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) return { exists: true, sheetName: sheetName, headers: [], validations: [] };

  const headers = sheet.getRange(headerRow, 1, 1, lastColumn).getDisplayValues()[0]
    .map(function(value) { return String(value || '').trim(); });
  const validations = sheet.getRange(dataRow, 1, 1, lastColumn).getDataValidations()[0];

  return {
    exists: true,
    sheetName: sheetName,
    headerRow: headerRow,
    dataRow: dataRow,
    headers: headers,
    validations: headers.map(function(header, index) {
      return {
        header: header,
        column: index + 1,
        a1: sheet.getRange(dataRow, index + 1).getA1Notation(),
        validation: serializeStanaviDiagnosticValidation_(validations[index])
      };
    }).filter(function(item) { return item.validation.exists; })
  };
}

/**
 * マスター基盤診断のログ表示用・要約版。
 * 32シート以上でもログを切らずに、設計判断に必要な結果だけを返す。
 * シート、セル、入力規則は一切変更しない。
 */
function diagnoseStanaviMasterFoundationSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const names = sheets.map(function(sheet) { return sheet.getName(); });
  const candidates = sheets.filter(function(sheet) {
    return /マスター|master|駅|路線|エリア|タグ/i.test(sheet.getName());
  }).map(function(sheet) {
    const summary = diagnoseStanaviMasterSheet_(sheet);
    return {
      sheetName: summary.sheetName,
      hidden: summary.hidden,
      lastRow: summary.lastRow,
      lastColumn: summary.lastColumn,
      headerCandidates: summary.headerCandidates
    };
  });
  const required = [
    { key: 'station', label: '駅マスター', patterns: ['駅マスター', '駅'] },
    { key: 'route', label: '路線マスター', patterns: ['路線マスター', '路線'] },
    { key: 'area', label: 'エリアマスター', patterns: ['エリアマスター', 'エリア'] },
    { key: 'tag', label: 'タグ辞書', patterns: ['タグ辞書', 'タグマスター'] }
  ].map(function(master) {
    const matchedSheets = names.filter(function(name) {
      return master.patterns.some(function(pattern) { return name.indexOf(pattern) >= 0; });
    });
    return { key: master.key, label: master.label, exists: matchedSheets.length > 0, matchedSheets: matchedSheets };
  });
  const report = {
    ok: true,
    readOnly: true,
    executedAt: new Date().toISOString(),
    spreadsheetName: ss.getName(),
    sheetCount: names.length,
    allSheetNames: names,
    masterCandidateSheets: candidates,
    requiredMasterPresence: required,
    workbenchInputRules: {
      basic: diagnoseStanaviMasterInputRules_(ss, 'WB_基本'),
      access: diagnoseStanaviMasterInputRules_(ss, 'WB_アクセス')
    },
    nextAction: '結果確認後に、NOWで必要な駅・路線・エリア・タグのマスター構成を確定する。'
  };
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 現行フローの運用データ初期化前・読取専用診断。
 *
 * 初期化対象:
 * - AI収集・WB保管庫・公開DB・正本DBのテスト案件と関連ログ
 *
 * 初期化対象外:
 * - シート、見出し、入力規則、保護、設定、マスター、旧シート
 *
 * この関数は一切書き込まない。結果確認後にだけ、対象を確定した初期化関数を作る。
 */
function diagnoseStanaviOperationalDataResetPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targets = [
    { sheetName: 'WB_入力案件', group: 'WB保管庫' },
    { sheetName: 'WB_基本', group: 'WB保管庫' },
    { sheetName: 'WB_情報根拠', group: 'WB保管庫' },
    { sheetName: 'WB_照合', group: 'WB保管庫' },
    { sheetName: 'WB_アクセス', group: 'WB保管庫' },
    { sheetName: 'WB_料金', group: 'WB保管庫' },
    { sheetName: 'WB_タグ候補', group: 'WB保管庫' },
    { sheetName: 'WB_利用条件', group: 'WB保管庫' },
    { sheetName: 'WB_補足注意', group: 'WB保管庫' },
    { sheetName: '公開DB_A', group: '公開DB' },
    { sheetName: '公開DB_B', group: '公開DB' },
    { sheetName: 'スタナビDB_基本', group: '正本DB' },
    { sheetName: 'スタナビDB_アクセス', group: '正本DB' },
    { sheetName: 'スタナビDB_料金', group: '正本DB' },
    { sheetName: 'スタナビDB_スタジオタグ', group: '正本DB' },
    { sheetName: 'スタナビDB_利用条件', group: '正本DB' },
    { sheetName: 'スタナビDB_補足注意', group: '正本DB' },
    { sheetName: 'スタナビDB_情報根拠', group: '正本DB' },
    { sheetName: 'スタナビDB_更新履歴', group: '履歴・ログ' },
    { sheetName: 'スタナビDB_更新差分', group: '履歴・ログ' },
    { sheetName: 'スタナビDB_処理ログ', group: '履歴・ログ' }
  ];
  const reports = targets.map(function(target) {
    return diagnoseStanaviResetTargetSheet_(ss, target.sheetName, target.group);
  });
  const report = {
    ok: reports.every(function(item) { return item.exists; }),
    readOnly: true,
    executedAt: new Date().toISOString(),
    policy: {
      clears: '現行フローで作成したテスト記録・収集済み案件・公開候補・正本DBテストデータ・関連ログ',
      preserves: [
        '全シート', '1〜3行目のタイトル・見出し', '入力規則', '数式', '保護設定',
        '設定マスター', 'スタナビDB_設定', 'スタナビDB_タグ辞書', '旧シート'
      ]
    },
    targetSheets: reports,
    totals: {
      targetSheetCount: reports.length,
      existingDataRows: reports.reduce(function(total, item) { return total + item.nonEmptyDataRowCount; }, 0),
      formulaCellCount: reports.reduce(function(total, item) { return total + item.formulaCellCount; }, 0)
    },
    blockers: reports.filter(function(item) { return item.formulaCellCount > 0; }).map(function(item) {
      return item.sheetName + ' のデータ領域に数式 ' + item.formulaCellCount + ' 個があります。初期化方法を個別に確認します。';
    }),
    nextAction: 'この結果を確認するまで、データ初期化は実行しない。'
  };
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/** 初期化候補シートの実データだけを数える。書込みは行わない。 */
function diagnoseStanaviResetTargetSheet_(ss, sheetName, group) {
  const sheet = ss.getSheetByName(sheetName);
  const result = {
    group: group,
    sheetName: sheetName,
    exists: !!sheet,
    headerRow: 3,
    dataStartRow: 4,
    lastRow: 0,
    lastColumn: 0,
    nonEmptyDataRowCount: 0,
    formulaCellCount: 0,
    sampleRows: []
  };
  if (!sheet) return result;

  result.lastRow = sheet.getLastRow();
  result.lastColumn = sheet.getLastColumn();
  if (result.lastRow < result.dataStartRow || result.lastColumn < 1) return result;

  const rowCount = result.lastRow - result.dataStartRow + 1;
  const range = sheet.getRange(result.dataStartRow, 1, rowCount, result.lastColumn);
  const values = range.getDisplayValues();
  const formulas = range.getFormulas();
  const headers = sheet.getRange(result.headerRow, 1, 1, result.lastColumn).getDisplayValues()[0]
    .map(function(value) { return String(value || '').trim(); });
  const idIndex = headers.findIndex(function(header) {
    return /(^|_)(ID|id)$/.test(header) || /ID$/.test(header);
  });
  const nameIndex = headers.findIndex(function(header) {
    return header === 'スタジオ名' || header === 'スタジオ名正規化候補' || header === '入力案件ID';
  });

  values.forEach(function(row, index) {
    const isNonEmpty = row.some(function(value) { return String(value || '').trim() !== ''; });
    if (!isNonEmpty) return;
    result.nonEmptyDataRowCount += 1;
    if (result.sampleRows.length < 3) {
      result.sampleRows.push({
        row: result.dataStartRow + index,
        id: idIndex >= 0 ? String(row[idIndex] || '').trim() : '',
        name: nameIndex >= 0 ? String(row[nameIndex] || '').trim() : ''
      });
    }
  });
  formulas.forEach(function(row) {
    row.forEach(function(formula) {
      if (String(formula || '').trim() !== '') result.formulaCellCount += 1;
    });
  });
  return result;
}

/**
 * 現行フローのテスト運用データを一括初期化する。
 *
 * 保持するもの:
 * - 全シート、1〜3行目のタイトル・見出し、書式、入力規則、保護設定
 * - 設定マスター、スタナビDB_設定、スタナビDB_タグ辞書、旧シート
 *
 * 消去するもの:
 * - 現行フローのWB保管庫、公開DB、正本DBテストデータ、関連履歴・ログの4行目以降の値
 *
 * 安全性:
 * - 実行前に対象範囲の数式有無を確認し、数式が1つでもあれば中止
 * - 実行前の値をメモリ上へ保持し、失敗時は全対象範囲を復元
 * - シート削除・行削除・列削除・入力規則変更はしない
 */
function resetStanaviOperationalTestData() {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetNames = [
    'WB_入力案件', 'WB_基本', 'WB_情報根拠', 'WB_照合', 'WB_アクセス',
    'WB_料金', 'WB_タグ候補', 'WB_利用条件', 'WB_補足注意',
    '公開DB_A', '公開DB_B',
    'スタナビDB_基本', 'スタナビDB_アクセス', 'スタナビDB_料金',
    'スタナビDB_スタジオタグ', 'スタナビDB_利用条件', 'スタナビDB_補足注意',
    'スタナビDB_情報根拠',
    'スタナビDB_更新履歴', 'スタナビDB_更新差分', 'スタナビDB_処理ログ'
  ];
  const snapshots = [];

  try {
    targetNames.forEach(function(sheetName) {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) throw new Error('初期化対象シートが見つかりません: ' + sheetName);

      const dataStartRow = 4;
      const lastRow = sheet.getLastRow();
      const lastColumn = sheet.getLastColumn();
      if (lastRow < dataStartRow || lastColumn < 1) {
        snapshots.push({ sheetName: sheetName, hasDataRange: false, clearedRows: 0 });
        return;
      }

      const rowCount = lastRow - dataStartRow + 1;
      const range = sheet.getRange(dataStartRow, 1, rowCount, lastColumn);
      const values = range.getValues();
      const formulas = range.getFormulas();
      const formulaCount = formulas.reduce(function(total, row) {
        return total + row.filter(function(formula) { return String(formula || '').trim() !== ''; }).length;
      }, 0);
      if (formulaCount > 0) {
        throw new Error(sheetName + ' の初期化対象範囲に数式が ' + formulaCount + ' 件あります。初期化を中止しました。');
      }

      const nonEmptyRowCount = values.filter(function(row) {
        return row.some(function(value) { return String(value == null ? '' : value).trim() !== ''; });
      }).length;
      snapshots.push({
        sheetName: sheetName,
        hasDataRange: true,
        range: range,
        values: values,
        clearedRows: nonEmptyRowCount
      });
    });

    snapshots.forEach(function(snapshot) {
      if (snapshot.hasDataRange) snapshot.range.clearContent();
    });
    SpreadsheetApp.flush();

    const remaining = snapshots.filter(function(snapshot) {
      if (!snapshot.hasDataRange) return false;
      return snapshot.range.getDisplayValues().some(function(row) {
        return row.some(function(value) { return String(value || '').trim() !== ''; });
      });
    });
    if (remaining.length > 0) {
      throw new Error('初期化後も値が残っているシートがあります: ' + remaining.map(function(item) { return item.sheetName; }).join(', '));
    }

    const result = {
      ok: true,
      resetAt: new Date().toISOString(),
      clearedSheetCount: snapshots.filter(function(snapshot) { return snapshot.clearedRows > 0; }).length,
      clearedDataRowCount: snapshots.reduce(function(total, snapshot) { return total + snapshot.clearedRows; }, 0),
      sheets: snapshots.map(function(snapshot) {
        return { sheetName: snapshot.sheetName, clearedRows: snapshot.clearedRows };
      }),
      preserved: [
        '全シート', '1〜3行目のタイトル・見出し', '書式', '入力規則', '保護設定',
        '設定マスター', 'スタナビDB_設定', 'スタナビDB_タグ辞書', '旧シート'
      ]
    };
    console.log(JSON.stringify(result, null, 2));
    return result;
  } catch (error) {
    snapshots.forEach(function(snapshot) {
      if (snapshot.hasDataRange && snapshot.values) {
        snapshot.range.setValues(snapshot.values);
      }
    });
    SpreadsheetApp.flush();
    throw error;
  } finally {
    lock.releaseLock();
  }
}
