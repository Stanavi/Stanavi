/**
 * ================================================================
 * 400_Webアプリルーター.gs
 * スタナビ｜テスト用お試しキット
 *
 * 公開検索画面だけを配信する固定デモ専用ルーター。
 * URLパラメータを指定されても管理・収集・審査画面は公開しない。
 * ================================================================
 */

function doGet() {
  const template = HtmlService.createTemplateFromFile('420_公開検索画面');
  template.webAppUrl = ScriptApp.getService().getUrl();

  const demoStyle = [
    '<style>',
    '.stanavi-demo-banner{padding:9px 18px;background:#e1ad2f;color:#08264b;',
    'font-weight:900;text-align:center;letter-spacing:.02em}',
    '.brand-nav,.mobile-menu,.site-footer,.stanavi-cookie-bar{display:none!important}',
    '</style>'
  ].join('');
  const demoBanner = '<div class="stanavi-demo-banner">テスト用お試しキット｜48件の架空デモデータ</div>';
  const html = template.evaluate().getContent()
    .replace('</head>', demoStyle + '</head>')
    .replace('<body>', '<body>' + demoBanner)
    .replace(/公式サイトを見る →/g, 'デモ詳細を見る →');

  return HtmlService.createHtmlOutput(html)
    .setTitle('スタナビ｜テスト用お試しキット')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
