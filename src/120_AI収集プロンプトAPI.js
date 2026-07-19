/**
 * 120_AI収集固定プロンプトAPI.gs
 * スタナビ｜新規収集・既存案件更新プロンプト生成
 */

function buildStanaviNewCollectionPrompt(targetArea) {
  const area = String(targetArea || '').trim();
  if (!area) throw new Error('エリアを入力してください。例：渋谷区');

  const existing = getStanaviExistingStudiosForArea_(area);
  const list = existing.length
    ? existing.map(function(item, index) {
        return (index + 1) + '. ' + [item.name, item.url, item.address, item.space].filter(Boolean).join('｜');
      }).join('\n')
    : '（このエリアの保管済みレコードはありません）';

  return {
    ok: true,
    targetArea: area,
    existingCount: existing.length,
    prompt: getStanaviCollectionJsonPrompt_() + '\n\n' + [
      '────────────────────',
      '■ 今回の新規収集指示',
      '────────────────────',
      '対象エリア：' + area,
      'collection_type は必ず「新規収集」にしてください。',
      'このエリアで、下記の保管済み一覧と明確に同一ではない新規候補を最大20件返してください。',
      'スタジオ名・住所・利用区画がすべて一致する明確な重複だけを除外してください。同一公式URLだけでは除外しないでください。',
      '同一住所だけでは重複と判定しないでください。表記揺れや独立利用単位を判断できない候補も除外せず、review_itemsへ確認事項を記録してください。',
      '同一施設内の別区画は、独立利用を確認できた場合は別候補とし、不明な場合も候補として人間確認工程へ渡してください。',
      '',
      '■ このエリアの保管済み一覧',
      list
    ].join('\n')
  };
}

function getStanaviExistingStudiosForArea_(targetArea) {
  const area = normalizeStanaviCollectionArea_(targetArea);
  return readStanaviWbRows_(STANAVI_WB_READ_API.SHEETS.BASIC)
    .filter(function(row) {
      if (isStanaviWbExcludedState_(String(row['レコード状態'] || '').trim())) return false;
      const municipality = normalizeStanaviCollectionArea_(row['市区町村正規化候補'] || row['市区町村取得値']);
      const address = normalizeStanaviCollectionArea_(row['住所正規化候補'] || row['住所取得値']);
      return municipality === area || address.indexOf(area) !== -1;
    })
    .map(function(row) {
      return {
        name: String(row['スタジオ名公式表記'] || row['スタジオ名取得値'] || '').trim(),
        url: String(row['公式URL正規化候補'] || row['公式URL取得値'] || '').trim(),
        address: String(row['住所公式表記'] || row['住所取得値'] || '').trim(),
        space: [row['建物名取得値'], row['階数取得値'], row['棟・区画取得値']].filter(Boolean).join(' ')
      };
    });
}

function normalizeStanaviCollectionArea_(value) {
  return String(value == null ? '' : value).normalize('NFKC').replace(/[\s　]/g, '').trim();
}

/** AI収集画面の既存案件選択肢。 */
function getStanaviExistingCollectionUpdateList() {
  const rows = filterStanaviWbBasicRecords_(
    readStanaviWbRows_(STANAVI_WB_READ_API.SHEETS.BASIC)
  );
  return {
    ok: true,
    records: rows.map(function(row) {
      return {
        recordId: String(row['WBレコードID'] || '').trim(),
        studioName: getFirstStanaviWbValue_(row, [
          'スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値'
        ]),
        officialUrl: getFirstStanaviWbValue_(row, [
          '公式URL正規化候補', '公式URL取得値'
        ]),
        address: getFirstStanaviWbValue_(row, [
          '住所正規化候補', '住所公式表記', '住所取得値'
        ]),
        status: String(row['WB状態'] || '').trim(),
        unconfirmedCount: Number(row['未確認項目数'] || 0)
      };
    })
  };
}

/** 選択した1件だけを公式情報で再調査するプロンプト。 */
function buildStanaviExistingCollectionPrompt(recordId) {
  const targetId = String(recordId || '').trim();
  if (!targetId) throw new Error('更新対象の既存案件を選択してください。');
  const record = getStanaviWorkbenchRepositoryRecord(targetId);
  if (!record || !record.ok || !record.recordId) {
    throw new Error('更新対象の既存案件を読み込めません。');
  }

  const basic = record.basic || {};
  const identity = {
    wb_record_id: record.recordId,
    studio_name: getFirstStanaviWbValue_(basic, [
      'スタジオ名正規化候補', 'スタジオ名公式表記', 'スタジオ名取得値'
    ]),
    official_url: getFirstStanaviWbValue_(basic, [
      '公式URL正規化候補', '公式URL取得値'
    ]),
    address: getFirstStanaviWbValue_(basic, [
      '住所正規化候補', '住所公式表記', '住所取得値'
    ]),
    municipality: getFirstStanaviWbValue_(basic, [
      '市区町村正規化候補', '市区町村取得値'
    ]),
    current_values: {
      regular_business_hours: getFirstStanaviWbValue_(basic, [
        '通常営業時間正規化候補', '通常営業時間公式表記', '通常営業時間取得値'
      ]),
      size: getFirstStanaviWbValue_(basic, ['広さ公式表記', '広さ取得値', '広さ数値候補']),
      ceiling: getFirstStanaviWbValue_(basic, ['天井高公式表記', '天井高取得値', '天井高数値候補']),
      capacity: getFirstStanaviWbValue_(basic, ['利用人数公式表記', '利用人数取得値', '利用人数上限候補']),
      equipment: [
        '自然光', '白ホリ', '遮光', '同録', 'Wi-Fi', 'メイクルーム',
        '控室', 'キッチン', 'シャワー', 'バスタブ', '駐車場', 'エレベーター'
      ].reduce(function(result, name) {
        result[name] = String(basic[name + '確定候補'] || '未確認').trim();
        return result;
      }, {}),
      access_count: (record.access || []).length,
      price_count: (record.prices || []).length,
      tag_count: (record.tagCandidates || []).length,
      condition_count: (record.conditions || []).length,
      note_count: (record.notes || []).length
    }
  };

  return {
    ok: true,
    recordId: record.recordId,
    studioName: identity.studio_name,
    prompt: getStanaviCollectionJsonPrompt_() + '\n\n' + [
      '────────────────────',
      '■ 今回の既存案件更新指示（最優先）',
      '────────────────────',
      'これは新規候補の探索ではありません。下記の1箱だけを公式情報で再調査してください。',
      '別スタジオ、同一施設内の別区画、新規候補は返さないでください。',
      'studios は必ず1件、job.collection_type は必ず「既存案件更新」にしてください。',
      'schema_version、項目名、階層、型は STANAVI_COLLECTION_1.0 から変更しないでください。',
      '現在値があっても公式情報を再確認し、確認できた事実をJSONへ記録してください。',
      '現在値と異なる場合も推測で合わせず、公式情報で確認できた新しい値を記録してください。',
      '不明は未確認とし、既存値を根拠に推測しないでください。',
      '設備12項目はすべて出力し、確認できない設備は「未確認」にしてください。',
      'basic.official_url と sources[].url はMarkdownリンクにせず、https:// から始まる生のURL文字列だけを記録してください。',
      'URLへ utm_source などの追跡用パラメータを付けないでください。',
      'JSON以外の文章は返さないでください。',
      '',
      '■ 更新対象（この1件以外は禁止）',
      JSON.stringify(identity, null, 2)
    ].join('\n')
  };
}

function getStanaviCollectionJsonPrompt_() {
  return [
    'あなたは「スタナビ」の情報収集・整理担当です。',
    '対象エリア内の撮影スタジオ候補を広く発見し、「1箱＝1レコード」の候補データとして整理してください。',
    'AIは候補発見・情報整理・審査補助までを担当します。掲載可否・公開判断は必ず人間が行います。',
    '不足情報があっても候補化条件を満たすものは除外せず、人間確認工程へ渡す候補データとして整理してください。',
    '',
    '【必須原則】',
    '・公式サイト、公式料金表、公式予約ページ、公式利用規約を最優先にする。',
    '・推測は禁止。不明な文字列は空文字、数値は null、配列は [] にする。',
    '・SNS、口コミ、まとめサイトは根拠に使用しない。',
    '・値には可能な限り根拠URL、根拠文章、source_id を対応付ける。',
    '・数値は半角数字に統一し、単位と原文の意味を保持する。',
      '・JSON以外の文章、Markdown、CSVを返さない。',
      '・basic.official_url と sources[].url はMarkdownリンクにせず、https:// から始まる生のURL文字列だけを入れる。utm_source等の追跡用パラメータは付けない。',
    '・既存の STANAVI_COLLECTION_1.0 の項目名・階層・型を変更せず、新しいキーを追加しない。',
    '・この指示は特定のAI製品名に依存しない。利用環境で使用できる検索・ウェブ閲覧機能を必ず実行する。',
    '・検索・ウェブ閲覧機能を利用できない場合は、内部知識や推測で候補を作らず、statusを「PARTIAL」、studiosを[]とし、errorsへ「検索機能を利用できない」と記録する。',
    '・外部の検索結果、まとめサイト、掲載サイトは候補発見の手掛かりにだけ使用できる。候補化と値の根拠には、運営者の公式サイト・公式予約ページ・公式利用規約を使用する。',
    '・sources.official_statusを「公式」にできるのは、運営者自身のドメインまたは運営者が管理する公式予約ページだけとする。外部掲載サイトを「公式」にしない。',
    '',
    '【実行順序】',
    '1. まず検索・ウェブ閲覧機能を起動し、対象エリア内の候補を広く発見する。',
    '検索語は少なくとも「対象エリア 撮影スタジオ」「対象エリア レンタル撮影スペース」「対象エリア ハウススタジオ」「対象エリア 撮影ロケーション」「対象エリア 白ホリスタジオ」を個別に試す。',
    'Google検索を利用できる場合はGoogle検索で実行し、それ以外の検索機能を利用できる場合も同等の複数検索を実行する。最初の検索結果数件だけで探索を終了しない。',
    '2. 各候補について公式サイト、公式予約ページまたは公式運営情報を確認する。',
    '3. 撮影用途と対象エリアを確認し、候補化条件を満たすものを残す。',
    '4. 料金・設備・アクセス等を確認できる範囲で補足する。',
    '5. 不明点をreview_itemsへ移し、最後に指定JSONだけを出力する。',
    '候補発見と詳細確認を同時に行って候補を狭めない。候補一覧を作ってから詳細情報を補足する。',
    '新規収集は、returned_countがrequested_limitに達するか、指定した複数検索をすべて実行して追加候補がなくなるまで探索を続ける。',
    'returned_countがrequested_limit未満なのにhas_moreをtrueとして早期終了しない。検索が中断された場合はstatusを「PARTIAL」とし、理由をerrorsへ記録する。',
    '',
    '【AI候補化条件】',
    '次の3条件をすべて満たすものを候補として返す。',
    '・公式サイト、公式予約ページ、または運営者による公式情報が存在する。',
    '・撮影スタジオ、ハウススタジオ、レンタル撮影スペース等として公式情報で確認できる。',
    '・対象エリア内である。',
    '独立利用単位、料金、設備、最低利用時間、営業時間、詳細住所の完全確認は候補化の必須条件ではない。不明でも上記3条件を満たす候補を除外しない。',
    '除外してよいのは、明確な閉業、対象エリア外、撮影用途ではない、公式情報が存在しない、明確な重複のいずれかに該当する場合だけとする。',
    '',
    '【1箱＝1レコード】',
    '・同一施設内でも独立して借りられることを確認できた別スペースは別レコードにする。',
    '・公式に区分されたAスタジオ、Bスタジオ等は、各区画を独立利用できる場合は個別レコードにする。',
    '・独立利用できるか不明な場合は除外せず、unit_statusを「要確認」とし、review_itemsへ確認事項を記録する。',
    '・独立利用できない共用部分、設備、撮影コーナーは単独候補にしない。',
    '',
    '【料金情報】',
    '料金はスタナビの主要検索項目として優先的に確認する。',
    '・公式料金を確認できた場合は prices に記録する。',
    '・問い合わせ制を公式確認できた場合は normal_price を null とし、official_text と condition に原文の意味を保持する。',
    '・料金を確認できない場合は prices を [] とし、候補から除外せず review_items に料金確認事項を追加する。',
    '・料金を推測、換算、補完しない。税別・税込、時間単位、最低利用時間等の条件を保持する。',
    '',
    '【設備情報】',
    '対象設備は、自然光／白ホリ／遮光／同録／Wi-Fi／メイクルーム／控室／キッチン／シャワー／バスタブ／駐車場／エレベーターとする。',
    '各対象設備は equipment に equipment_name ごとに記録し、raw_value は次の基準で判定する。',
    '・公式情報に設備があると明示されている場合だけ「あり」。',
    '・公式情報に設備がないと明示されている場合だけ「なし」。',
    '・公式情報で確認できない場合は「未確認」。',
    '「未確認」を「なし」と解釈しない。推測による「あり」「なし」は禁止する。',
    '利用可能だが予約・料金・時間帯等の条件がある場合は「条件付き」とし、その条件をofficial_textへ記録する。',
    '「あり」「なし」「条件付き」の場合は official_text と source_ids を付け、confirmation_status を「確認済み」にする。',
    '「未確認」の場合は official_text を空文字、source_ids を []、confirmation_status を「未確認」にする。',
    '',
    '【利用条件】',
    '最低利用時間、予約条件、利用制限、時間外利用、商用利用条件は、公式情報で確認できた場合のみ conditions に記録する。',
    '確認できない利用条件があっても候補から除外せず、必要な確認事項を review_items に追加する。',
    '',
    '【人間確認】',
    '料金、利用条件、設備、住所詳細等の不足情報は review_items に記録する。',
    'review_items は field_name, issue_type, issue_detail, priority, recommended_check, related_source_ids を使う。',
    '確認事項がない場合は review_items を [] にする。',
    '',
    '【マスタ照合状態】',
    'basic.prefecture.master_match_status と basic.municipality.master_match_status は、スタナビ内部マスタとの照合結果専用とする。',
    'AI収集段階では内部マスタ照合を行わないため、両項目は必ず「未確認」にする。',
    '公式住所を確認できても「確認済み」や「一致」へ変更しない。公式情報の確認状態は confirmation_status で表す。',
    '',
    '【重複除外】',
    'スタジオ名・住所・利用区画がすべて一致するものを明確な重複とする。',
    '同一公式URLだけでは重複と判定しない。1つの公式一覧URLにAスタジオ、Bスタジオ等の独立区画が掲載される場合は、区画ごとに別候補として返す。',
    '同一住所だけ、同一建物だけ、名称の一部一致だけでは重複と判定しない。',
    '独立利用できる別の箱であることを確認できる場合は、同一施設内の別候補として返す。',
    '重複か判断できない場合は除外せず、duplicate_statusを「要確認」とし、review_itemsへ確認事項を記録する。',
    '',
    '【出力JSONの必須形式】',
    '{',
    '  "schema_version":"STANAVI_COLLECTION_1.0",',
    '  "status":"SUCCESS",',
    '  "job":{"target_area":"","collection_type":"新規収集","collection_date":"YYYY-MM-DD","requested_limit":20,"prompt_version":"STANAVI_COLLECTION_JSON_1.2_RECALL_SAFE"},',
    '  "summary":{"discovered_count":0,"returned_count":0,"excluded_count":0,"error_count":0,"has_more":false},',
    '  "excluded_candidates":[],"errors":[],',
    '  "studios":[{',
    '    "candidate_id":"C001","existing_studio_id":"","candidate_status":"候補","target_status":"対象","unit_status":"確定","subject_match_status":"一致","area_match_status":"一致","official_site_status":"確認済み","duplicate_status":"未照合","requires_human_review":true,',
    '    "basic":{"studio_name":{"raw_value":"","official_text":"","normalized_value":"","source_ids":["S1"]},"official_url":"","address":{"raw_value":"","official_text":"","normalized_value":"","source_ids":["S1"]},"prefecture":{"raw_value":"","normalized_value":"","master_match_status":"未確認"},"municipality":{"raw_value":"","normalized_value":"","master_match_status":"未確認"},"building_name":"","floor":"","space_name":"","regular_business_hours":{"raw_value":"","official_text":"","normalized_value":"","source_ids":[]}},',
    '    "sources":[{"source_id":"S1","url":"","source_type":"公式スタジオページ","official_status":"公式","confirmation_status":"確認済み","target_studio_name":"","evidence_text":""}],',
    '    "access":[],"prices":[],"measurements":[],"equipment":[],"tag_candidates":[],"purpose_candidates":[],"conditions":[],"notes":[],"conflicts":[],"review_items":[]',
    '  }]',
    '}',
    '',
    'access は station_name, route_name, walk_minutes, representative, official_text, source_ids, confirmation_status を使う。',
    'prices は price_type, normal_price, minimum_usage_hours, official_text, condition, source_ids, confirmation_status を使う。normal_priceは料金数値またはnull、minimum_usage_hoursは最低利用時間の数値またはnullにする。price_type は「スチール／ムービー／共通／その他／未確認」のいずれかとし、パック名・曜日等はconditionへ記録する。',
    'measurements は measurement_type（広さ／天井高／利用人数）, raw_value, normalized_value, official_text, source_ids, confirmation_status を使う。normalized_valueは数値とし、広さは公式に床面積が確認できた場合だけ㎡単位、天井高はcm単位、利用人数は人数で記録する。幅・奥行き・撮影の引きは広さとして記録しない。',
    'equipment は equipment_name（自然光／白ホリ／遮光／同録／Wi-Fi／メイクルーム／控室／キッチン／シャワー／バスタブ／駐車場／エレベーター）, raw_value, official_text, source_ids, confirmation_status を使い、12項目をすべて1回ずつ出力する。',
    'tag_candidates は tag_name, tag_type, reason, official_evidence, source_ids を使う。tag_type は「特徴／利用目的／設備／テイスト」のいずれかにする。',
    'purpose_candidates は tag_name, tag_type, reason, official_evidence, source_ids を使い、tag_typeは必ず「利用目的」にする。',
    'conditions は condition_type, raw_value, source_ids を使う。condition_type は「要予約／別料金／利用制限／時間制限／人数制限／曜日条件／撮影内容制限／その他」のいずれかにする。val、tag_name、tag_type、reason、official_evidence は使用しない。',
    'notes は note_type, raw_value, source_ids を使う。note_type は「公開補足／公開注意／収集注意／審査注意／再調査メモ／その他」のいずれかにする。',
    'access、prices、measurements、equipment の confirmation_status は「確認済み／未確認」のいずれかにする。確認済みの場合はofficial_textとsource_idsを必ず付ける。',
    'summary.returned_count は studios 件数と必ず一致させる。',
    '候補が0件の場合もJSON形式を維持し、studios を []、summary.returned_count を 0 にする。'
  ].join('\n');
}
