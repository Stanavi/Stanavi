/**
 * ================================================================
 * 932_タグ候補選択・タグマスター読取テスト.gs
 *
 * 読み取り専用テスト。
 * WB各シート、タグマスターともに更新しない。
 * ================================================================
 */
function testStanaviReviewTagMasterReadOnly() {
  const result = searchStanaviReviewTagMaster('自然光', 12);

  assertStanaviReviewTagTrial_(result && result.ok === true, '検索結果ok');
  assertStanaviReviewTagTrial_(Array.isArray(result.results), '検索結果配列');
  assertStanaviReviewTagTrial_(result.results.length >= 1, '自然光が1件以上');

  const naturalLight = result.results.filter(function(item) {
    return String(item.standardName || '').trim() === '自然光';
  })[0];

  assertStanaviReviewTagTrial_(Boolean(naturalLight), '標準タグ名「自然光」');
  assertStanaviReviewTagTrial_(
    ['登録済み', '照合前'].indexOf(naturalLight.masterState) !== -1,
    '検索対象状態'
  );
  assertStanaviReviewTagTrial_(
    normalizeStanaviReviewTagToken_('Ｗｉ－Ｆｉ') === 'wifi',
    '全角・ハイフン正規化'
  );

  const output = {
    ok: true,
    readOnly: true,
    testCount: 6,
    spreadsheetId: STANAVI_REVIEW_TAG_MASTER.SPREADSHEET_ID,
    matchedTag: naturalLight.standardName,
    masterState: naturalLight.masterState,
    message: 'タグマスター接続と検索語正規化を読み取り専用で確認しました。'
  };

  console.log(JSON.stringify(output, null, 2));
  return output;
}

function assertStanaviReviewTagTrial_(condition, label) {
  if (!condition) throw new Error('タグ候補試用テスト失敗: ' + label);
}
