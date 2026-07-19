/**
 * ================================================================
 * 927_AI収集プロンプト境界テスト.gs
 * スタナビ｜モデル非依存収集プロンプトの静的境界テスト
 * ================================================================
 */
function testStanaviCollectionPromptBoundaryAll() {
  const prompt = getStanaviCollectionJsonPrompt_();
  const required = [
    '次の3条件をすべて満たす',
    '公式サイト、公式予約ページ、または運営者による公式情報',
    '独立利用単位、料金、設備、最低利用時間、営業時間、詳細住所の完全確認は候補化の必須条件ではない',
    '除外してよいのは、明確な閉業、対象エリア外、撮影用途ではない、公式情報が存在しない、明確な重複',
    '候補発見と詳細確認を同時に行って候補を狭めない',
    '重複か判断できない場合は除外せず',
    'unit_statusを「要確認」',
    '特定のAI製品名に依存しない',
    '利用環境で使用できる検索・ウェブ閲覧機能を必ず実行する',
    '対象エリア 撮影スタジオ',
    '検索機能を利用できない',
    '同一公式URLだけでは重複と判定しない',
    'conditions は condition_type, raw_value, source_ids を使う',
    'returned_countがrequested_limit未満なのにhas_moreをtrueとして早期終了しない',
    '幅・奥行き・撮影の引きは広さとして記録しない',
    'STANAVI_COLLECTION_JSON_1.2_RECALL_SAFE',
    'JSON以外の文章、Markdown、CSVを返さない'
  ];
  const forbidden = [
    '次の4条件をすべて満たす',
    '判断に迷う場合は新規候補として返さず',
    '同一候補か判断に迷う場合は新規候補として返さず'
  ];
  const errors = [];
  required.forEach(function(text) {
    if (prompt.indexOf(text) === -1) errors.push('必須文言なし: ' + text);
  });
  forbidden.forEach(function(text) {
    if (prompt.indexOf(text) !== -1) errors.push('旧除外文言が残存: ' + text);
  });
  if (errors.length) throw new Error(errors.join('\n'));
  return {
    ok: true,
    testCount: required.length + forbidden.length,
    message: '収集率優先境界、モデル非依存指示、JSON固定条件を確認しました。'
  };
}
