/**
 * ================================================================
 * 500_管理パネル出力.gs
 * スタナビ｜管理パネル出力
 *
 * Webアプリ入口 doGet(e) は
 * 400_Webアプリルーター.gs に一本化する。
 * ================================================================
 */

function buildStanaviControlCenterOutput_() {
  return HtmlService
    .createHtmlOutputFromFile('501_管理パネル画面')
    .setTitle('スタナビ管理パネル')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1, viewport-fit=cover'
    );
}

function getStanaviWebAppUrlForNavigation() {
  return ScriptApp.getService().getUrl();
}

function getStanaviMasterDatabaseUrlForNavigation() {
  const spreadsheet =
    SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error(
      'マスターデータベースのスプレッドシートを取得できませんでした。'
    );
  }

  return spreadsheet.getUrl();
}
