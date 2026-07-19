/**
 * ================================================================
 * 310_駅路線マスター同期管理.gs
 * スタナビ｜駅・路線内部参照マスター 同期管理 v1.0
 *
 * 前提：
 * - 000_システム共通定義.gs に STANAVI_STATION_ROUTE_REFERENCE が定義済み
 * - 外部正本「駅路線データ」は3行目ヘッダー、4行目以降データ
 *
 * 主な実行関数：
 *   syncStanaviStationRouteReferenceMaster()
 *
 * 監査関数：
 *   auditStanaviStationRouteReferenceMaster()
 *
 * 総合テスト：
 *   testStanaviStationRouteReferenceMasterSync()
 *
 * 方針：
 * - 外部正本は読み取り専用。書込み処理を持たない。
 * - 正式候補（確認済み・有効）のみ同期する。
 * - TMPシートを作成し、書込み後の再監査PASS後だけ本番へ入れ替える。
 * - 同期失敗時は既存の正常な本番シートを維持する。
 * - 本番シートは警告のみではなく、通常編集不可の保護を設定する。
 * ================================================================
 */

/**
 * 外部正本から内部参照マスターへ安全に同期する。
 *
 * 実行結果はオブジェクトで返し、実行ログにもJSONで出力する。
 */
function syncStanaviStationRouteReferenceMaster() {
  return syncStanaviStationRouteReferenceMaster_({
    testMode: false
  });
}

/**
 * 内部参照マスターを読み取り専用で監査する。
 * データ・シート構造は変更しない。
 */
function auditStanaviStationRouteReferenceMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const sheet = ss.getSheetByName(config.REFERENCE_SHEET_NAME);

  if (!sheet) {
    const missingResult = {
      ok: false,
      auditName: 'スタナビ内部 駅・路線参照マスター監査',
      auditedAt: formatStanaviStationRouteDateTime_(new Date()),
      sheetName: config.REFERENCE_SHEET_NAME,
      errors: [
        '内部参照マスター「' +
          config.REFERENCE_SHEET_NAME +
          '」がありません。先に syncStanaviStationRouteReferenceMaster() を実行してください。'
      ],
      warnings: []
    };

    console.log(JSON.stringify(missingResult, null, 2));
    return missingResult;
  }

  const result = auditStanaviStationRouteReferenceSheet_(sheet, {
    expectedRows: config.EXPECTED_ACTIVE_ROWS,
    expectedMunicipalities: config.EXPECTED_MUNICIPALITIES,
    requireProtection: true
  });

  result.auditName = 'スタナビ内部 駅・路線参照マスター監査';
  result.auditedAt = formatStanaviStationRouteDateTime_(new Date());

  console.log(JSON.stringify(result, null, 2));
  return result;
}

/**
 * 正常同期・異常データ拒否・既存版非破壊を1回で確認する。
 *
 * テスト内容：
 * 1. 通常同期
 * 2. 本番シート監査
 * 3. メモリ上のテストデータへ重複IDを作り、監査が失敗することを確認
 * 4. 異常系確認後も本番シートの内容が変化していないことを確認
 * 5. TMP・BACKUPシートが残っていないことを確認
 */
function testStanaviStationRouteReferenceMasterSync() {
  const startedAt = new Date();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = STANAVI_STATION_ROUTE_REFERENCE;

  const syncResult = syncStanaviStationRouteReferenceMaster_({
    testMode: true
  });

  if (!syncResult.ok) {
    const failedResult = {
      ok: false,
      testName: '駅・路線参照マスター同期 総合テスト',
      startedAt: formatStanaviStationRouteDateTime_(startedAt),
      finishedAt: formatStanaviStationRouteDateTime_(new Date()),
      syncResult: syncResult,
      errors: ['正常同期が失敗したため、後続テストを中止しました。'],
      warnings: []
    };

    console.log(JSON.stringify(failedResult, null, 2));
    return failedResult;
  }

  const productionSheet = ss.getSheetByName(
    config.REFERENCE_SHEET_NAME
  );

  if (!productionSheet) {
    throw new Error(
      '正常同期後に内部参照マスターが見つかりません。'
    );
  }

  const beforeDigest =
    buildStanaviStationRouteSheetDigest_(productionSheet);

  const productionRows =
    readStanaviStationRouteReferenceRows_(productionSheet);

  const invalidRows = productionRows.map(function(row) {
    return row.slice();
  });

  if (invalidRows.length < 2) {
    throw new Error(
      '異常系テストに必要な2件以上の参照データがありません。'
    );
  }

  invalidRows[1][0] = invalidRows[0][0];

  const invalidAudit =
    auditStanaviStationRouteReferenceRows_(invalidRows, {
      expectedRows: config.EXPECTED_ACTIVE_ROWS,
      expectedMunicipalities: config.EXPECTED_MUNICIPALITIES
    });

  const afterDigest =
    buildStanaviStationRouteSheetDigest_(productionSheet);

  const tempSheetExists = Boolean(
    ss.getSheetByName(config.TEMP_SHEET_NAME)
  );

  const backupSheetExists =
    ss.getSheets().some(function(sheet) {
      return sheet
        .getName()
        .indexOf(config.REFERENCE_SHEET_NAME + '_BACKUP_') === 0;
    });

  const errors = [];

  if (invalidAudit.ok) {
    errors.push(
      '異常データの監査が成功扱いになりました。重複IDを拒否できていません。'
    );
  }

  if (invalidAudit.duplicateRecordIds === 0) {
    errors.push(
      '異常系テストで重複IDが検出されませんでした。'
    );
  }

  if (beforeDigest !== afterDigest) {
    errors.push(
      '異常系テスト後に本番参照マスターの内容が変化しました。'
    );
  }

  if (tempSheetExists) {
    errors.push(
      '総合テスト後にTMPシートが残っています。'
    );
  }

  if (backupSheetExists) {
    errors.push(
      '総合テスト後にBACKUPシートが残っています。'
    );
  }

  const finalAudit =
    auditStanaviStationRouteReferenceSheet_(productionSheet, {
      expectedRows: config.EXPECTED_ACTIVE_ROWS,
      expectedMunicipalities: config.EXPECTED_MUNICIPALITIES,
      requireProtection: true
    });

  if (!finalAudit.ok) {
    errors.push(
      '総合テスト終了時の本番監査が失敗しました。'
    );
  }

  const result = {
    ok: errors.length === 0,
    testName: '駅・路線参照マスター同期 総合テスト',
    startedAt: formatStanaviStationRouteDateTime_(startedAt),
    finishedAt: formatStanaviStationRouteDateTime_(new Date()),
    syncResult: syncResult,
    invalidDataTest: {
      ok: !invalidAudit.ok &&
        invalidAudit.duplicateRecordIds > 0,
      detectedDuplicateRecordIds:
        invalidAudit.duplicateRecordIds,
      productionUnchanged:
        beforeDigest === afterDigest
    },
    cleanupTest: {
      tempSheetRemaining: tempSheetExists,
      backupSheetRemaining: backupSheetExists
    },
    finalAudit: finalAudit,
    errors: errors,
    warnings: []
  };

  console.log(JSON.stringify(result, null, 2));
  return result;
}

/**
 * 同期本体。
 */
function syncStanaviStationRouteReferenceMaster_(options) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const startedAt = new Date();
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(30000)) {
    const lockResult = {
      ok: false,
      syncName: '駅・路線内部参照マスター同期',
      startedAt: formatStanaviStationRouteDateTime_(startedAt),
      finishedAt: formatStanaviStationRouteDateTime_(new Date()),
      errors: [
        '別のスプレッドシート処理が実行中です。完了後にもう一度実行してください。'
      ],
      warnings: []
    };

    console.log(JSON.stringify(lockResult, null, 2));
    return lockResult;
  }

  let tempSheet = null;
  let backupSheet = null;
  let productionSheet = null;
  let productionRenamed = false;
  let tempPromoted = false;

  try {
    const destinationSs = SpreadsheetApp.getActiveSpreadsheet();

    deleteStaleStanaviStationRouteTempSheet_(destinationSs);

    const sourceResult =
      readStanaviStationRouteSourceMaster_();

    const sourceAudit =
      auditStanaviStationRouteSourceRows_(
        sourceResult.rows,
        sourceResult.physicalDataRows
      );

    if (!sourceAudit.ok) {
      throw new Error(
        '外部正本の監査に失敗しました。\n' +
          sourceAudit.errors.join('\n')
      );
    }

    const syncDate = new Date();

    const referenceRows =
      convertStanaviStationRouteSourceRows_(
        sourceResult.rows,
        syncDate
      );

    const memoryAudit =
      auditStanaviStationRouteReferenceRows_(
        referenceRows,
        {
          expectedRows: config.EXPECTED_ACTIVE_ROWS,
          expectedMunicipalities:
            config.EXPECTED_MUNICIPALITIES
        }
      );

    if (!memoryAudit.ok) {
      throw new Error(
        '内部参照形式への変換後監査に失敗しました。\n' +
          memoryAudit.errors.join('\n')
      );
    }

    tempSheet = destinationSs.insertSheet(
      config.TEMP_SHEET_NAME
    );

    setupStanaviStationRouteReferenceSheet_(
      tempSheet,
      referenceRows,
      syncDate
    );

    SpreadsheetApp.flush();

    const tempAudit =
      auditStanaviStationRouteReferenceSheet_(
        tempSheet,
        {
          expectedRows: config.EXPECTED_ACTIVE_ROWS,
          expectedMunicipalities:
            config.EXPECTED_MUNICIPALITIES,
          requireProtection: true
        }
      );

    if (!tempAudit.ok) {
      throw new Error(
        'TMPシート書込み後の監査に失敗しました。\n' +
          tempAudit.errors.join('\n')
      );
    }

    productionSheet = destinationSs.getSheetByName(
      config.REFERENCE_SHEET_NAME
    );

    if (productionSheet) {
      const existingAudit =
        auditStanaviStationRouteReferenceSheet_(
          productionSheet,
          {
            expectedRows: null,
            expectedMunicipalities: null,
            requireProtection: false
          }
        );

      const backupName =
        buildStanaviStationRouteBackupSheetName_();

      productionSheet.setName(backupName);
      productionRenamed = true;
      backupSheet = productionSheet;

      if (!existingAudit.ok) {
        sourceAudit.warnings.push(
          '旧内部参照マスターには監査差異がありましたが、' +
          '今回の新規同期版は全監査PASSのため入替えを続行しました。'
        );
      }
    }

    tempSheet.setName(config.REFERENCE_SHEET_NAME);
    tempPromoted = true;
    productionSheet = tempSheet;
    tempSheet = null;

    SpreadsheetApp.flush();

    const finalAudit =
      auditStanaviStationRouteReferenceSheet_(
        productionSheet,
        {
          expectedRows: config.EXPECTED_ACTIVE_ROWS,
          expectedMunicipalities:
            config.EXPECTED_MUNICIPALITIES,
          requireProtection: true
        }
      );

    if (!finalAudit.ok) {
      throw new Error(
        '本番切替後の最終監査に失敗しました。\n' +
          finalAudit.errors.join('\n')
      );
    }

    if (backupSheet) {
      destinationSs.deleteSheet(backupSheet);
      backupSheet = null;
      productionRenamed = false;
    }

    SpreadsheetApp.flush();

    const result = {
      ok: true,
      syncName: '駅・路線内部参照マスター同期',
      version: config.VERSION,
      testMode: Boolean(options && options.testMode),
      startedAt: formatStanaviStationRouteDateTime_(startedAt),
      finishedAt: formatStanaviStationRouteDateTime_(new Date()),
      source: {
        spreadsheetId: config.SOURCE_SPREADSHEET_ID,
        sheetName: config.SOURCE_SHEET_NAME,
        physicalDataRows: sourceResult.physicalDataRows,
        validSourceRows: sourceAudit.validRows,
        excludedSourceRows: sourceAudit.excludedRows
      },
      destination: {
        spreadsheetId: destinationSs.getId(),
        sheetName: config.REFERENCE_SHEET_NAME,
        syncedRows: finalAudit.validRows,
        municipalities: finalAudit.municipalities,
        operators: finalAudit.operators,
        routes: finalAudit.routes,
        stations: finalAudit.stations,
        protected: finalAudit.protected
      },
      sourceAudit: sourceAudit,
      memoryAudit: memoryAudit,
      tempAudit: tempAudit,
      finalAudit: finalAudit,
      existingNormalVersionMaintainedOnFailure: true,
      externalMasterWriteCount: 0,
      errors: [],
      warnings: sourceAudit.warnings || []
    };

    console.log(JSON.stringify(result, null, 2));

    destinationSs.toast(
      '駅・路線参照マスター ' +
        finalAudit.validRows +
        '件を同期しました。',
      'スタナビ',
      8
    );

    return result;
  } catch (error) {
    const destinationSs =
      SpreadsheetApp.getActiveSpreadsheet();

    const rollbackErrors = [];

    try {
      if (
        tempPromoted &&
        productionSheet &&
        backupSheet
      ) {
        const failedName =
          config.REFERENCE_SHEET_NAME + '_FAILED_' +
          Utilities.formatDate(
            new Date(),
            config.TIMEZONE,
            'yyyyMMdd_HHmmss'
          );

        productionSheet.setName(failedName);
        backupSheet.setName(
          config.REFERENCE_SHEET_NAME
        );
        productionRenamed = false;

        destinationSs.deleteSheet(
          destinationSs.getSheetByName(failedName)
        );

        productionSheet = backupSheet;
        backupSheet = null;
      } else if (
        productionRenamed &&
        backupSheet &&
        !destinationSs.getSheetByName(
          config.REFERENCE_SHEET_NAME
        )
      ) {
        backupSheet.setName(
          config.REFERENCE_SHEET_NAME
        );
        productionRenamed = false;
        productionSheet = backupSheet;
        backupSheet = null;
      }
    } catch (rollbackError) {
      rollbackErrors.push(
        '本番シートのロールバックに失敗: ' +
          rollbackError.message
      );
    }

    try {
      const staleTemp = destinationSs.getSheetByName(
        config.TEMP_SHEET_NAME
      );

      if (staleTemp) {
        destinationSs.deleteSheet(staleTemp);
      }
    } catch (tempDeleteError) {
      rollbackErrors.push(
        'TMPシート削除に失敗: ' +
          tempDeleteError.message
      );
    }

    try {
      if (
        backupSheet &&
        backupSheet.getName() !==
          config.REFERENCE_SHEET_NAME
      ) {
        const currentProduction =
          destinationSs.getSheetByName(
            config.REFERENCE_SHEET_NAME
          );

        if (!currentProduction) {
          backupSheet.setName(
            config.REFERENCE_SHEET_NAME
          );
        }
      }
    } catch (backupRestoreError) {
      rollbackErrors.push(
        'BACKUPシート復元に失敗: ' +
          backupRestoreError.message
      );
    }

    SpreadsheetApp.flush();

    const result = {
      ok: false,
      syncName: '駅・路線内部参照マスター同期',
      version: config.VERSION,
      testMode: Boolean(options && options.testMode),
      startedAt: formatStanaviStationRouteDateTime_(startedAt),
      finishedAt: formatStanaviStationRouteDateTime_(new Date()),
      existingNormalVersionMaintained:
        Boolean(
          destinationSs.getSheetByName(
            config.REFERENCE_SHEET_NAME
          )
        ),
      externalMasterWriteCount: 0,
      errors: [
        error && error.message
          ? error.message
          : String(error)
      ].concat(rollbackErrors),
      warnings: []
    };

    console.log(JSON.stringify(result, null, 2));
    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 外部正本を読み込む。
 * この関数は外部正本に対してget系メソッドだけを使用する。
 */
function readStanaviStationRouteSourceMaster_() {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  let sourceSs;

  try {
    sourceSs = SpreadsheetApp.openById(
      config.SOURCE_SPREADSHEET_ID
    );
  } catch (error) {
    throw new Error(
      '外部正本スプレッドシートを開けません。' +
      '権限・ID・接続状態を確認してください。詳細: ' +
      error.message
    );
  }

  const sourceSheet = sourceSs.getSheetByName(
    config.SOURCE_SHEET_NAME
  );

  if (!sourceSheet) {
    throw new Error(
      '外部正本にシート「' +
        config.SOURCE_SHEET_NAME +
        '」がありません。'
    );
  }

  const lastColumn = sourceSheet.getLastColumn();
  const lastRow = sourceSheet.getLastRow();

  if (lastColumn < config.SOURCE_REQUIRED_HEADERS.length) {
    throw new Error(
      '外部正本の列数が不足しています。'
    );
  }

  const headers = sourceSheet
    .getRange(
      config.HEADER_ROW,
      1,
      1,
      lastColumn
    )
    .getDisplayValues()[0]
    .map(normalizeStanaviStationRouteSyncText_);

  const headerMap = {};

  headers.forEach(function(header, index) {
    if (header && !headerMap[header]) {
      headerMap[header] = index;
    }
  });

  const missingHeaders =
    config.SOURCE_REQUIRED_HEADERS.filter(
      function(header) {
        return headerMap[header] === undefined;
      }
    );

  if (missingHeaders.length > 0) {
    throw new Error(
      '外部正本の必須ヘッダーが不足しています: ' +
        missingHeaders.join(', ')
    );
  }

  const physicalDataRows = Math.max(
    lastRow - config.DATA_START_ROW + 1,
    0
  );

  if (physicalDataRows === 0) {
    throw new Error(
      '外部正本にデータ行がありません。'
    );
  }

  const values = sourceSheet
    .getRange(
      config.DATA_START_ROW,
      1,
      physicalDataRows,
      lastColumn
    )
    .getValues();

  const rows = values
    .filter(function(row) {
      return row.some(function(value) {
        return normalizeStanaviStationRouteSyncText_(value);
      });
    })
    .map(function(row, index) {
      return {
        sourceRowNumber:
          config.DATA_START_ROW + index,
        recordId:
          normalizeStanaviStationRouteSyncText_(
            row[
              headerMap['駅路線レコードID']
            ]
          ),
        prefecture:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['都道府県']]
          ),
        municipality:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['市区町村']]
          ),
        operatorFormalName:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['鉄道事業者名']]
          ),
        routeFormalName:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['路線名']]
          ),
        stationName:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['駅名']]
          ),
        stationNormalizedCandidate:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['駅名正規化候補']]
          ),
        officialSourceUrl:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['公式根拠URL']]
          ),
        officialSourcePageName:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['公式根拠ページ名']]
          ),
        confirmationStatus:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['確認状態']]
          ),
        confirmationDate:
          row[headerMap['確認日']],
        note:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['備考']]
          ),
        recordState:
          normalizeStanaviStationRouteSyncText_(
            row[headerMap['レコード状態']]
          )
      };
    });

  return {
    rows: rows,
    physicalDataRows: physicalDataRows
  };
}

/**
 * 外部正本の読込結果を監査する。
 */
function auditStanaviStationRouteSourceRows_(
  rows,
  physicalDataRows
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const errors = [];
  const warnings = [];
  const activeRows = [];
  let excludedRows = 0;

  rows.forEach(function(row) {
    const isActive =
      row.confirmationStatus ===
        config.SOURCE_CONFIRMED_STATUS &&
      row.recordState ===
        config.SOURCE_ACTIVE_STATE;

    if (isActive) {
      activeRows.push(row);
    } else {
      excludedRows++;
    }
  });

  const referenceLikeRows =
    activeRows.map(function(row) {
      return [
        row.recordId,
        row.prefecture,
        row.municipality,
        row.operatorFormalName,
        getStanaviStationRouteOperatorDisplayName_(
          row.operatorFormalName
        ),
        row.routeFormalName,
        buildStanaviStationRouteDisplayName_(
          row.routeFormalName
        ),
        row.stationName,
        buildStanaviStationDisplayName_(
          row.stationName
        ),
        row.stationNormalizedCandidate,
        row.officialSourceUrl,
        row.officialSourcePageName,
        row.confirmationStatus,
        row.confirmationDate,
        new Date(),
        row.recordState
      ];
    });

  const activeAudit =
    auditStanaviStationRouteReferenceRows_(
      referenceLikeRows,
      {
        expectedRows: config.EXPECTED_ACTIVE_ROWS,
        expectedMunicipalities:
          config.EXPECTED_MUNICIPALITIES
      }
    );

  errors.push.apply(errors, activeAudit.errors);
  warnings.push.apply(
    warnings,
    activeAudit.warnings
  );

  if (physicalDataRows !== rows.length) {
    warnings.push(
      '物理データ行数 ' +
        physicalDataRows +
        '件のうち、完全空行を除いた読込行は ' +
        rows.length +
        '件です。'
    );
  }

  return {
    ok: errors.length === 0,
    physicalDataRows: physicalDataRows,
    loadedRows: rows.length,
    validRows: activeRows.length,
    excludedRows: excludedRows,
    confirmedActiveRows: activeRows.length,
    municipalities: activeAudit.municipalities,
    operators: activeAudit.operators,
    routes: activeAudit.routes,
    stations: activeAudit.stations,
    invalidRecordIds:
      activeAudit.invalidRecordIds,
    duplicateRecordIds:
      activeAudit.duplicateRecordIds,
    duplicateMasterKeys:
      activeAudit.duplicateMasterKeys,
    blankRequiredRows:
      activeAudit.blankRequiredRows,
    unsupportedOperators:
      activeAudit.unsupportedOperators,
    errors: errors,
    warnings: warnings
  };
}

/**
 * 外部正本データを内部参照マスター16列へ変換する。
 */
function convertStanaviStationRouteSourceRows_(
  sourceRows,
  syncDate
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;

  return sourceRows
    .filter(function(row) {
      return (
        row.confirmationStatus ===
          config.SOURCE_CONFIRMED_STATUS &&
        row.recordState ===
          config.SOURCE_ACTIVE_STATE
      );
    })
    .map(function(row) {
      const operatorDisplayName =
        getStanaviStationRouteOperatorDisplayName_(
          row.operatorFormalName
        );

      return [
        row.recordId,
        row.prefecture,
        row.municipality,
        row.operatorFormalName,
        operatorDisplayName,
        row.routeFormalName,
        buildStanaviStationRouteDisplayName_(
          row.routeFormalName
        ),
        row.stationName,
        buildStanaviStationDisplayName_(
          row.stationName
        ),
        row.stationNormalizedCandidate,
        row.officialSourceUrl,
        row.officialSourcePageName,
        row.confirmationStatus,
        normalizeStanaviStationRouteDate_(
          row.confirmationDate
        ),
        syncDate,
        row.recordState
      ];
    });
}

/**
 * 内部参照マスターのシート構造・データ・保護を設定する。
 */
function setupStanaviStationRouteReferenceSheet_(
  sheet,
  rows,
  syncDate
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const headers =
    Array.prototype.slice.call(
      config.REFERENCE_HEADERS
    );
  const columnCount = headers.length;
  const requiredRows = Math.max(
    config.DATA_START_ROW + rows.length - 1,
    config.DATA_START_ROW + 20
  );

  ensureStanaviStationRouteSheetSize_(
    sheet,
    requiredRows,
    columnCount
  );

  sheet.clear();
  sheet.clearConditionalFormatRules();

  const filter = sheet.getFilter();
  if (filter) {
    filter.remove();
  }

  sheet.setFrozenRows(config.HEADER_ROW);
  sheet.setFrozenColumns(3);
  sheet.setHiddenGridlines(true);

  sheet.getRange(1, 1).setValue(config.TITLE);
  sheet.getRange(2, 1).setValue(
    config.NOTE +
      '｜最終同期: ' +
      formatStanaviStationRouteDateTime_(
        syncDate
      )
  );

  sheet
    .getRange(
      config.HEADER_ROW,
      1,
      1,
      columnCount
    )
    .setValues([headers]);

  if (rows.length > 0) {
    sheet
      .getRange(
        config.DATA_START_ROW,
        1,
        rows.length,
        columnCount
      )
      .setValues(rows);
  }

  applyStanaviStationRouteReferenceStyle_(
    sheet,
    rows.length,
    columnCount
  );

  applyStanaviStationRouteReferenceFormats_(
    sheet,
    rows.length
  );

  protectStanaviStationRouteReferenceSheet_(
    sheet
  );
}

/**
 * 内部参照マスターの装飾。
 */
function applyStanaviStationRouteReferenceStyle_(
  sheet,
  dataRowCount,
  columnCount
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;

  sheet
    .getRange(1, 1, 1, columnCount)
    .setBackground(config.NAVY)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(14)
    .setVerticalAlignment('middle');

  sheet
    .getRange(2, 1, 1, columnCount)
    .setBackground(config.SUB_BG)
    .setFontColor(config.MUTED)
    .setFontSize(10)
    .setVerticalAlignment('middle');

  sheet
    .getRange(
      config.HEADER_ROW,
      1,
      1,
      columnCount
    )
    .setBackground(config.HEADER_BG)
    .setFontColor(config.NAVY)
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
      config.BORDER,
      SpreadsheetApp.BorderStyle.SOLID
    );

  sheet.setRowHeight(1, 34);
  sheet.setRowHeight(2, 24);
  sheet.setRowHeight(config.HEADER_ROW, 42);

  const widths = [
    120,
    90,
    100,
    190,
    130,
    150,
    150,
    110,
    110,
    140,
    240,
    170,
    100,
    105,
    155,
    100
  ];

  widths.forEach(function(width, index) {
    sheet.setColumnWidth(index + 1, width);
  });

  const dataAreaRows = Math.max(
    sheet.getMaxRows() -
      config.DATA_START_ROW + 1,
    1
  );

  sheet
    .getRange(
      config.DATA_START_ROW,
      1,
      dataAreaRows,
      columnCount
    )
    .setFontFamily('Arial')
    .setFontColor(config.TEXT)
    .setVerticalAlignment('middle');

  const filterRowCount = Math.max(
    sheet.getMaxRows() -
      config.HEADER_ROW + 1,
    2
  );

  sheet
    .getRange(
      config.HEADER_ROW,
      1,
      filterRowCount,
      columnCount
    )
    .createFilter();
}

/**
 * 内部参照マスターの表示形式。
 */
function applyStanaviStationRouteReferenceFormats_(
  sheet,
  dataRowCount
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const rowCount = Math.max(
    sheet.getMaxRows() -
      config.DATA_START_ROW + 1,
    1
  );

  [
    1, 2, 3, 4, 5, 6, 7, 8,
    9, 10, 11, 12, 13, 16
  ].forEach(function(column) {
    sheet
      .getRange(
        config.DATA_START_ROW,
        column,
        rowCount,
        1
      )
      .setNumberFormat('@');
  });

  sheet
    .getRange(
      config.DATA_START_ROW,
      14,
      rowCount,
      1
    )
    .setNumberFormat('yyyy/mm/dd');

  sheet
    .getRange(
      config.DATA_START_ROW,
      15,
      rowCount,
      1
    )
    .setNumberFormat('yyyy/mm/dd hh:mm:ss');
}

/**
 * 内部参照マスターへ通常編集不可の保護を設定する。
 */
function protectStanaviStationRouteReferenceSheet_(
  sheet
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const protections = sheet.getProtections(
    SpreadsheetApp.ProtectionType.SHEET
  );

  protections.forEach(function(protection) {
    protection.remove();
  });

  const protection = sheet
    .protect()
    .setDescription(
      config.PROTECTION_DESCRIPTION
    );

  protection.setWarningOnly(false);

  const effectiveUser =
    Session.getEffectiveUser();

  if (
    effectiveUser &&
    effectiveUser.getEmail()
  ) {
    protection.addEditor(effectiveUser);
  }

  const editors = protection.getEditors();

  editors.forEach(function(editor) {
    if (
      !effectiveUser ||
      editor.getEmail() !==
        effectiveUser.getEmail()
    ) {
      protection.removeEditor(editor);
    }
  });

  if (protection.canDomainEdit()) {
    protection.setDomainEdit(false);
  }
}

/**
 * 内部参照マスターシートを監査する。
 */
function auditStanaviStationRouteReferenceSheet_(
  sheet,
  options
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const errors = [];
  const warnings = [];
  const expectedHeaders =
    Array.prototype.slice.call(
      config.REFERENCE_HEADERS
    );

  const actualHeaders = sheet
    .getRange(
      config.HEADER_ROW,
      1,
      1,
      expectedHeaders.length
    )
    .getDisplayValues()[0]
    .map(normalizeStanaviStationRouteSyncText_);

  expectedHeaders.forEach(function(header, index) {
    if (actualHeaders[index] !== header) {
      errors.push(
        'ヘッダー不一致: ' +
          (index + 1) +
          '列目は「' +
          header +
          '」が必要です。'
      );
    }
  });

  const rows =
    readStanaviStationRouteReferenceRows_(
      sheet
    );

  const rowAudit =
    auditStanaviStationRouteReferenceRows_(
      rows,
      {
        expectedRows:
          options &&
          options.expectedRows !== undefined
            ? options.expectedRows
            : null,
        expectedMunicipalities:
          options &&
          options.expectedMunicipalities !==
            undefined
            ? options.expectedMunicipalities
            : null
      }
    );

  errors.push.apply(errors, rowAudit.errors);
  warnings.push.apply(
    warnings,
    rowAudit.warnings
  );

  const protections = sheet.getProtections(
    SpreadsheetApp.ProtectionType.SHEET
  );

  const matchingProtection =
    protections.find(function(protection) {
      return (
        protection.getDescription() ===
        config.PROTECTION_DESCRIPTION
      );
    });

  const protectedStrictly = Boolean(
    matchingProtection &&
    !matchingProtection.isWarningOnly()
  );

  if (
    options &&
    options.requireProtection &&
    !protectedStrictly
  ) {
    errors.push(
      '内部参照マスターが通常編集不可で保護されていません。'
    );
  }

  return {
    ok: errors.length === 0,
    sheetName: sheet.getName(),
    validRows: rowAudit.validRows,
    municipalities: rowAudit.municipalities,
    operators: rowAudit.operators,
    routes: rowAudit.routes,
    stations: rowAudit.stations,
    invalidRecordIds:
      rowAudit.invalidRecordIds,
    duplicateRecordIds:
      rowAudit.duplicateRecordIds,
    duplicateMasterKeys:
      rowAudit.duplicateMasterKeys,
    blankRequiredRows:
      rowAudit.blankRequiredRows,
    unsupportedOperators:
      rowAudit.unsupportedOperators,
    protected: protectedStrictly,
    errors: errors,
    warnings: warnings
  };
}

/**
 * 内部参照マスター16列の配列を監査する。
 */
function auditStanaviStationRouteReferenceRows_(
  rows,
  options
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const errors = [];
  const warnings = [];
  const recordIdPattern =
    new RegExp(config.RECORD_ID_PATTERN);

  const recordIdSet = {};
  const masterKeySet = {};
  const municipalities = {};
  const operators = {};
  const routes = {};
  const stations = {};

  let invalidRecordIds = 0;
  let duplicateRecordIds = 0;
  let duplicateMasterKeys = 0;
  let blankRequiredRows = 0;
  let unsupportedOperators = 0;

  rows.forEach(function(row, index) {
    const rowNumber =
      config.DATA_START_ROW + index;

    const recordId =
      normalizeStanaviStationRouteSyncText_(
        row[0]
      );
    const prefecture =
      normalizeStanaviStationRouteSyncText_(
        row[1]
      );
    const municipality =
      normalizeStanaviStationRouteSyncText_(
        row[2]
      );
    const operatorFormalName =
      normalizeStanaviStationRouteSyncText_(
        row[3]
      );
    const operatorDisplayName =
      normalizeStanaviStationRouteSyncText_(
        row[4]
      );
    const routeFormalName =
      normalizeStanaviStationRouteSyncText_(
        row[5]
      );
    const routeDisplayName =
      normalizeStanaviStationRouteSyncText_(
        row[6]
      );
    const stationName =
      normalizeStanaviStationRouteSyncText_(
        row[7]
      );
    const stationDisplayName =
      normalizeStanaviStationRouteSyncText_(
        row[8]
      );
    const officialSourceUrl =
      normalizeStanaviStationRouteSyncText_(
        row[10]
      );
    const officialSourcePageName =
      normalizeStanaviStationRouteSyncText_(
        row[11]
      );
    const confirmationStatus =
      normalizeStanaviStationRouteSyncText_(
        row[12]
      );
    const confirmationDate = row[13];
    const syncDate = row[14];
    const recordState =
      normalizeStanaviStationRouteSyncText_(
        row[15]
      );

    const requiredValues = [
      recordId,
      prefecture,
      municipality,
      operatorFormalName,
      operatorDisplayName,
      routeFormalName,
      routeDisplayName,
      stationName,
      stationDisplayName,
      officialSourceUrl,
      officialSourcePageName,
      confirmationStatus,
      confirmationDate,
      syncDate,
      recordState
    ];

    if (
      requiredValues.some(function(value) {
        return (
          value === '' ||
          value === null ||
          value === undefined
        );
      })
    ) {
      blankRequiredRows++;
      errors.push(
        '必須項目空欄: ' +
          rowNumber +
          '行目'
      );
    }

    if (!recordIdPattern.test(recordId)) {
      invalidRecordIds++;
      errors.push(
        '駅路線レコードID形式不正: ' +
          rowNumber +
          '行目 / ' +
          recordId
      );
    }

    if (recordIdSet[recordId]) {
      duplicateRecordIds++;
      errors.push(
        '駅路線レコードID重複: ' +
          recordId
      );
    } else {
      recordIdSet[recordId] = true;
    }

    const masterKey = [
      operatorFormalName,
      routeFormalName,
      stationName
    ].join('｜');

    if (masterKeySet[masterKey]) {
      duplicateMasterKeys++;
      errors.push(
        '事業者・路線・駅の組合せ重複: ' +
          masterKey
      );
    } else {
      masterKeySet[masterKey] = true;
    }

    if (
      !Object.prototype.hasOwnProperty.call(
        config.OPERATOR_DISPLAY_NAMES,
        operatorFormalName
      )
    ) {
      unsupportedOperators++;
      errors.push(
        '表示辞書未登録の鉄道事業者: ' +
          operatorFormalName
      );
    } else if (
      config.OPERATOR_DISPLAY_NAMES[
        operatorFormalName
      ] !== operatorDisplayName
    ) {
      errors.push(
        '鉄道事業者表示名不一致: ' +
          operatorFormalName +
          ' → ' +
          operatorDisplayName
      );
    }

    if (
      confirmationStatus !==
      config.SOURCE_CONFIRMED_STATUS
    ) {
      errors.push(
        '確認状態が確認済みではありません: ' +
          recordId
      );
    }

    if (
      recordState !==
      config.SOURCE_ACTIVE_STATE
    ) {
      errors.push(
        'レコード状態が有効ではありません: ' +
          recordId
      );
    }

    municipalities[municipality] = true;
    operators[operatorFormalName] = true;
    routes[
      operatorFormalName +
        '｜' +
        routeFormalName
    ] = true;
    stations[stationName] = true;
  });

  const expectedRows =
    options &&
    options.expectedRows !== undefined
      ? options.expectedRows
      : null;

  const expectedMunicipalities =
    options &&
    options.expectedMunicipalities !==
      undefined
      ? options.expectedMunicipalities
      : null;

  if (
    expectedRows !== null &&
    rows.length !== expectedRows
  ) {
    errors.push(
      '正式候補件数不一致: 期待 ' +
        expectedRows +
        '件 / 実際 ' +
        rows.length +
        '件'
    );
  }

  const municipalityCount =
    Object.keys(municipalities).length;

  if (
    expectedMunicipalities !== null &&
    municipalityCount !==
      expectedMunicipalities
  ) {
    errors.push(
      '市区町村数不一致: 期待 ' +
        expectedMunicipalities +
        '区 / 実際 ' +
        municipalityCount +
        '区'
    );
  }

  return {
    ok: errors.length === 0,
    validRows: rows.length,
    municipalities: municipalityCount,
    operators: Object.keys(operators).length,
    routes: Object.keys(routes).length,
    stations: Object.keys(stations).length,
    invalidRecordIds: invalidRecordIds,
    duplicateRecordIds:
      duplicateRecordIds,
    duplicateMasterKeys:
      duplicateMasterKeys,
    blankRequiredRows:
      blankRequiredRows,
    unsupportedOperators:
      unsupportedOperators,
    errors: errors,
    warnings: warnings
  };
}

/**
 * 内部参照シートから空行を除いた16列データを読む。
 */
function readStanaviStationRouteReferenceRows_(
  sheet
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const lastRow = sheet.getLastRow();

  if (lastRow < config.DATA_START_ROW) {
    return [];
  }

  const rowCount =
    lastRow -
    config.DATA_START_ROW + 1;

  return sheet
    .getRange(
      config.DATA_START_ROW,
      1,
      rowCount,
      config.REFERENCE_HEADERS.length
    )
    .getValues()
    .filter(function(row) {
      return row.some(function(value) {
        return normalizeStanaviStationRouteSyncText_(
          value
        );
      });
    });
}

/**
 * 事業者正式名から表示名を返す。
 * 未登録は空文字を返し、監査でエラーにする。
 */
function getStanaviStationRouteOperatorDisplayName_(
  operatorFormalName
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const normalized =
    normalizeStanaviStationRouteSyncText_(
      operatorFormalName
    );

  return Object.prototype.hasOwnProperty.call(
    config.OPERATOR_DISPLAY_NAMES,
    normalized
  )
    ? config.OPERATOR_DISPLAY_NAMES[
        normalized
      ]
    : '';
}

/**
 * 路線表示名。
 * 現段階では正式名をそのまま使用する。
 */
function buildStanaviStationRouteDisplayName_(
  routeFormalName
) {
  return normalizeStanaviStationRouteSyncText_(
    routeFormalName
  );
}

/**
 * 駅表示名。「駅」で終わっていなければ付加する。
 */
function buildStanaviStationDisplayName_(
  stationName
) {
  const normalized =
    normalizeStanaviStationRouteSyncText_(
      stationName
    );

  if (!normalized) {
    return '';
  }

  return /駅$/.test(normalized)
    ? normalized
    : normalized + '駅';
}

/**
 * 値を文字列として正規化する。
 */
function normalizeStanaviStationRouteSyncText_(
  value
) {
  if (
    value === null ||
    value === undefined
  ) {
    return '';
  }

  return String(value)
    .replace(/\u3000/g, ' ')
    .trim();
}

/**
 * 日付をシート保存可能なDateへ正規化する。
 */
function normalizeStanaviStationRouteDate_(
  value
) {
  if (value instanceof Date) {
    return Number.isNaN(value.getTime())
      ? ''
      : value;
  }

  if (!value) {
    return '';
  }

  const date = new Date(value);

  return Number.isNaN(date.getTime())
    ? ''
    : date;
}

/**
 * 日時をログ表示用文字列に変換する。
 */
function formatStanaviStationRouteDateTime_(
  value
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const date =
    value instanceof Date
      ? value
      : new Date(value);

  if (Number.isNaN(date.getTime())) {
    return '';
  }

  return Utilities.formatDate(
    date,
    config.TIMEZONE,
    'yyyy/MM/dd HH:mm:ss'
  );
}

/**
 * シートサイズを不足分だけ拡張する。
 */
function ensureStanaviStationRouteSheetSize_(
  sheet,
  minimumRows,
  minimumColumns
) {
  if (sheet.getMaxRows() < minimumRows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      minimumRows -
        sheet.getMaxRows()
    );
  }

  if (
    sheet.getMaxColumns() <
    minimumColumns
  ) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      minimumColumns -
        sheet.getMaxColumns()
    );
  }
}

/**
 * 前回失敗等で残ったTMPシートを削除する。
 * 本番シートには触れない。
 */
function deleteStaleStanaviStationRouteTempSheet_(
  ss
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const tempSheet = ss.getSheetByName(
    config.TEMP_SHEET_NAME
  );

  if (tempSheet) {
    ss.deleteSheet(tempSheet);
  }
}

/**
 * バックアップ用の一意なシート名を作る。
 */
function buildStanaviStationRouteBackupSheetName_() {
  const config = STANAVI_STATION_ROUTE_REFERENCE;

  return (
    config.REFERENCE_SHEET_NAME +
    '_BACKUP_' +
    Utilities.formatDate(
      new Date(),
      config.TIMEZONE,
      'yyyyMMdd_HHmmss'
    )
  );
}

/**
 * 本番シートの内容確認用ダイジェストを作る。
 * 異常系テスト前後で本番が変化していないことを確認する。
 */
function buildStanaviStationRouteSheetDigest_(
  sheet
) {
  const config = STANAVI_STATION_ROUTE_REFERENCE;
  const lastRow = Math.max(
    sheet.getLastRow(),
    config.HEADER_ROW
  );

  const values = sheet
    .getRange(
      1,
      1,
      lastRow,
      config.REFERENCE_HEADERS.length
    )
    .getDisplayValues();

  const text = JSON.stringify(values);
  const digest =
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      text,
      Utilities.Charset.UTF_8
    );

  return digest
    .map(function(byte) {
      const value =
        byte < 0 ? byte + 256 : byte;

      return ('0' + value.toString(16))
        .slice(-2);
    })
    .join('');
}
