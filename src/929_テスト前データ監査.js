/**
 * ================================================================
 * 929_テスト前データ監査.gs
 * スタナビ｜統合テスト前の読取専用監査
 *
 * シートへの書込み・削除・更新は一切行わない。
 * ================================================================
 */
function auditStanaviBeforeSafeIntegrationTest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    STANAVI_WB_IMPORT.SHEETS.JOB,
    STANAVI_WB_IMPORT.SHEETS.BASIC,
    STANAVI_WB_IMPORT.SHEETS.SOURCE,
    STANAVI_WB_IMPORT.SHEETS.MATCH,
    STANAVI_WB_EXPANSION.SHEETS.ACCESS,
    STANAVI_WB_EXPANSION.SHEETS.PRICE,
    STANAVI_WB_EXPANSION.SHEETS.TAG,
    STANAVI_WB_EXPANSION.SHEETS.CONDITION,
    STANAVI_WB_EXPANSION.SHEETS.NOTE
  ];
  const markers = ['STANAVI_TEST_', '__STANAVI_TEST__', 'CODEX_TEST_'];
  const report = {
    ok: true,
    readOnly: true,
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    checkedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'),
    sheets: [],
    existingTestMarkers: []
  };

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      report.ok = false;
      report.sheets.push({sheetName: sheetName, exists: false});
      return;
    }
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    const dataStartRow = Number(STANAVI_WB_IMPORT.DATA_START_ROW || 4);
    const dataRowCount = Math.max(lastRow - dataStartRow + 1, 0);
    report.sheets.push({
      sheetName: sheetName,
      exists: true,
      lastRow: lastRow,
      lastColumn: lastColumn,
      dataRowCount: dataRowCount
    });
    if (!lastRow || !lastColumn) return;
    const values = sheet.getRange(1, 1, lastRow, lastColumn).getDisplayValues();
    values.forEach(function(row, rowIndex) {
      row.forEach(function(value, columnIndex) {
        const text = String(value || '');
        markers.forEach(function(marker) {
          if (text.indexOf(marker) !== -1) {
            report.existingTestMarkers.push({
              sheetName: sheetName,
              row: rowIndex + 1,
              column: columnIndex + 1,
              marker: marker,
              value: text.slice(0, 120)
            });
          }
        });
      });
    });
  });

  if (report.existingTestMarkers.length) report.ok = false;
  console.log(JSON.stringify(report, null, 2));
  return report;
}

