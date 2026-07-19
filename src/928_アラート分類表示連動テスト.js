/**
 * ================================================================
 * 928_アラート分類表示連動テスト.gs
 * スタナビ｜審査ワークベンチ アラート共通分類テスト
 * ================================================================
 */
function testStanaviReviewWorkbenchAlertClassificationAll() {
  if (
    typeof getStanaviReviewWorkbenchAlertCandidates_ !== 'function' ||
    typeof classifyStanaviReviewWorkbenchAlertV2_ !== 'function'
  ) {
    throw new Error(
      '200_審査ワークベンチAPI.gsが旧版です。' +
      '200を全文置換し、分類関数の重複がないことを確認してください。'
    );
  }
  const cases = [
    ['prices','price','料金情報'],['price','price','料金情報'],['fee','price','料金情報'],
    ['料金','price','料金情報'],['最低利用時間','price','最低利用時間'],
    ['access','access','アクセス情報'],['station','access','駅'],['route','access','路線'],
    ['walk','access','徒歩分数'],['駅','access','駅'],['路線','access','路線'],['徒歩','access','徒歩分数'],
    ['equipment','equipment','設備情報'],['自然光','equipment','自然光'],['Wi-Fi','equipment','Wi-Fi'],
    ['tag','tag','タグ候補'],['tags','tag','タグ候補'],['利用目的','tag','利用目的'],['テイスト','tag','テイスト'],
    ['condition','condition','利用条件'],['conditions','condition','利用条件'],['利用条件','condition','利用条件'],
    ['notes','condition','補足・注意'],['補足','condition','補足・注意'],['注意','condition','補足・注意'],
    ['スタジオ名','basic','スタジオ名'],['公式URL','basic','公式URL'],['住所','basic','住所'],
    ['営業時間','basic','営業時間'],['広さ','basic','広さ'],['天井高','basic','天井高'],['利用人数','basic','利用人数'],
    ['basic.address','basic','住所'],['basic.official_url','basic','公式URL'],
    ['basic[studio_name]','basic','スタジオ名'],['equipment.natural_light','equipment','自然光'],
    ['equipment.wifi','equipment','Wi-Fi'],['access.station','access','駅'],
    ['access.route_name','access','路線'],['access.walk_minutes','access','徒歩分数'],
    ['prices.regular_price','price','通常料金'],['prices.minimum_hours','price','最低利用時間'],
    ['tags.purpose','tag','利用目的'],['conditions.condition','condition','利用条件'],
    ['conditions.notes','condition','補足・注意'],['review.match','review','照合']
  ];
  const errors = [];
  cases.forEach(function(item) {
    const result = classifyStanaviReviewWorkbenchAlertV2_({'対象項目':item[0]});
    if (result.tabKey !== item[1] || result.displayName !== item[2]) {
      errors.push(item[0] + ': expected=' + item[1] + '/' + item[2] + ', actual=' + result.tabKey + '/' + result.displayName);
    }
  });
  const unknown = classifyStanaviReviewWorkbenchAlertV2_({'対象項目':'unknown_field_x'});
  if (unknown.tabKey !== 'review' || unknown.fieldKey !== 'unclassified') {
    errors.push('判別不能が未分類になりません。');
  }
  const relatedHint = classifyStanaviReviewWorkbenchAlertV2_({
    '関連データ種別':'基本',
    '対象項目':'address'
  });
  if (relatedHint.tabKey !== 'basic' || relatedHint.fieldKey !== 'address') {
    errors.push('関連データ種別を使った住所分類が不正です。');
  }
  const conflictingPath = classifyStanaviReviewWorkbenchAlertV2_({
    '対象項目':'basic.station'
  });
  if (conflictingPath.tabKey !== 'review' || conflictingPath.fieldKey !== 'unclassified') {
    errors.push('名前空間と矛盾する項目を別タブへ誤分類しました。');
  }
  const open = normalizeStanaviReviewWorkbenchAlert_({
    'WB照合ID':'WM_TEST_1','対象項目':'prices','照合状態':'要再確認',
    '人間確認要否':'必要','確認優先度':'高','問題内容':'料金未確認'
  });
  const unknownAlert = normalizeStanaviReviewWorkbenchAlert_({
    'WB照合ID':'WM_TEST_2','対象項目':'unknown_field_x','照合状態':'未確認',
    '人間確認要否':'必要'
  });
  const addressAlert = normalizeStanaviReviewWorkbenchAlert_({
    'WB照合ID':'WM_TEST_3','対象項目':'basic.address','照合状態':'未確認',
    '人間確認要否':'必要','問題内容':'住所確認'
  });
  if (
    addressAlert['対象タブキー'] !== 'basic' ||
    addressAlert['対象項目キー'] !== 'address' ||
    addressAlert['画面表示項目名'] !== '住所' ||
    addressAlert['分類状態'] !== '分類済み'
  ) {
    errors.push('basic.addressの正規化結果が不正です。');
  }
  if (
    unknownAlert['画面表示項目名'] !== '未分類項目' ||
    unknownAlert['内部対象項目名'] !== 'unknown_field_x' ||
    unknownAlert['分類状態'] !== '未分類'
  ) {
    errors.push('未分類項目の日本語表示または内部名保持が不正です。');
  }
  const summary = summarizeStanaviReviewWorkbenchAlerts_([open,unknownAlert,addressAlert]);
  if (summary.open !== 3 || summary.byTab.price !== 1 || summary.byTab.review !== 1 || summary.byTab.basic !== 1) {
    errors.push('タブ別件数が不正です: ' + JSON.stringify(summary.byTab));
  }
  if (isStanaviReviewWorkbenchOpenIssue_({'対象項目':'prices','確認状態':'確認済み','人間確認要否':'必要'})) {
    errors.push('確認済みが未解決として判定されました。');
  }
  if (isStanaviReviewWorkbenchOpenIssue_({'対象項目':'access','アラート状態':'対象外','人間確認要否':'必要'})) {
    errors.push('対象外が未解決として判定されました。');
  }
  if (errors.length) throw new Error(errors.join('\n'));
  return {
    ok:true,
    classificationCount:cases.length,
    message:'別名・内部パス分類、日本語表示、未分類、タブ件数、確認済み・対象外の除外を確認しました。'
  };
}
