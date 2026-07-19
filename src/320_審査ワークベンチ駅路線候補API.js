/**
 * ================================================================
 * 320_審査ワークベンチ駅路線候補API.gs
 * スタナビ｜審査ワークベンチ 駅・路線候補API v1.0
 *
 * 役割：
 * - 審査ワークベンチHTMLから145の候補検索を呼び出す
 * - 駅路線レコードIDから選択済み候補を再取得する
 * - HTMLへ返す値を必要項目に限定する
 *
 * 依存：
 * - 300_駅路線照合サービス.gs
 *
 * 公開関数：
 *   searchStanaviReviewStationRouteCandidates(payload)
 *   getStanaviReviewStationRouteCandidateById(stationRouteRecordId)
 *
 * 確認関数：
 *   testStanaviReviewStationRouteCandidateApi()
 *
 * 注意：
 * - 読み取り専用
 * - WB_アクセス、M_駅路線参照、外部正本へ書き込まない
 * ================================================================
 */

/**
 * 審査ワークベンチ用の駅・路線候補検索。
 *
 * payload:
 * {
 *   query: string,
 *   municipality?: string,
 *   limit?: number
 * }
 *
 * @param {Object} payload
 * @return {Object}
 */
function searchStanaviReviewStationRouteCandidates(payload) {
  assertStanaviReviewStationRouteService_();

  const input = payload || {};
  const query = normalizeStanaviReviewStationRouteText_(
    input.query
  );
  const municipality =
    normalizeStanaviReviewStationRouteText_(
      input.municipality
    );

  if (!query) {
    return {
      ok: false,
      query: '',
      municipality: municipality,
      totalMatched: 0,
      returnedCount: 0,
      candidates: [],
      message: '駅名、路線名、駅路線レコードIDのいずれかを入力してください。'
    };
  }

  const limit = normalizeStanaviReviewStationRouteLimit_(
    input.limit
  );

  const result = searchStanaviStationRouteCandidates({
    query: query,
    municipality: municipality,
    limit: limit
  });

  if (!result || result.ok !== true) {
    return {
      ok: false,
      query: query,
      municipality: municipality,
      totalMatched: 0,
      returnedCount: 0,
      candidates: [],
      message:
        result && result.message
          ? String(result.message)
          : '駅・路線候補を検索できませんでした。'
    };
  }

  const candidates = (
    Array.isArray(result.candidates)
      ? result.candidates
      : []
  ).map(
    normalizeStanaviReviewStationRouteCandidate_
  );

  return {
    ok: true,
    sourceType: 'スタナビ内部参照マスター',
    query: query,
    municipality: municipality,
    totalMatched: Number(
      result.totalMatched || candidates.length
    ),
    returnedCount: candidates.length,
    candidates: candidates,
    message: candidates.length
      ? ''
      : '一致する駅・路線候補がありません。'
  };
}

/**
 * 駅路線レコードIDから選択済み候補を1件取得する。
 *
 * @param {string} stationRouteRecordId
 * @return {Object}
 */
function getStanaviReviewStationRouteCandidateById(
  stationRouteRecordId
) {
  assertStanaviReviewStationRouteService_();

  const recordId =
    normalizeStanaviReviewStationRouteText_(
      stationRouteRecordId
    );

  if (!/^SR\d{6}$/.test(recordId)) {
    return {
      ok: false,
      recordId: recordId,
      candidate: null,
      message:
        '駅路線レコードIDの形式が不正です。'
    };
  }

  const result =
    searchStanaviReviewStationRouteCandidates({
      query: recordId,
      limit: 10
    });

  if (!result.ok) {
    return {
      ok: false,
      recordId: recordId,
      candidate: null,
      message: result.message
    };
  }

  const matches = result.candidates.filter(
    function(candidate) {
      return candidate.stationRouteRecordId ===
        recordId;
    }
  );

  if (matches.length !== 1) {
    return {
      ok: false,
      recordId: recordId,
      candidate: null,
      message:
        '駅路線レコードIDを一意に確認できません。該当 ' +
        matches.length +
        '件'
    };
  }

  return {
    ok: true,
    recordId: recordId,
    candidate: matches[0],
    message: ''
  };
}

/**
 * 候補APIの総合確認。
 * シート・データは変更しない。
 */
function testStanaviReviewStationRouteCandidateApi() {
  const results = [];

  function check_(name, condition, detail) {
    results.push({
      name: name,
      passed: condition === true,
      detail: detail || ''
    });

    if (condition !== true) {
      throw new Error(
        'FAIL: ' +
        name +
        (detail ? ' / ' + detail : '')
      );
    }
  }

  const searchResult =
    searchStanaviReviewStationRouteCandidates({
      query: '大手町',
      limit: 10
    });

  check_(
    '検索API：正常終了',
    searchResult.ok === true
  );

  check_(
    '検索API：大手町5候補',
    searchResult.returnedCount === 5,
    '実際 ' + searchResult.returnedCount + '件'
  );

  check_(
    '検索API：候補に駅路線レコードID',
    searchResult.candidates.every(
      function(candidate) {
        return /^SR\d{6}$/.test(
          candidate.stationRouteRecordId
        );
      }
    )
  );

  check_(
    '検索API：公式根拠を保持',
    searchResult.candidates.every(
      function(candidate) {
        return Boolean(candidate.officialUrl);
      }
    )
  );

  const idResult =
    getStanaviReviewStationRouteCandidateById(
      'SR000250'
    );

  check_(
    'ID取得API：正常終了',
    idResult.ok === true
  );

  check_(
    'ID取得API：JR山手線新宿',
    idResult.candidate &&
    idResult.candidate.operatorFormalName ===
      '東日本旅客鉄道株式会社' &&
    idResult.candidate.routeFormalName ===
      '山手線' &&
    idResult.candidate.stationName ===
      '新宿'
  );

  const blankResult =
    searchStanaviReviewStationRouteCandidates({
      query: ''
    });

  check_(
    '異常系：空検索を拒否',
    blankResult.ok === false &&
    blankResult.candidates.length === 0
  );

  const invalidIdResult =
    getStanaviReviewStationRouteCandidateById(
      'SR999999'
    );

  check_(
    '異常系：存在しないIDを拒否',
    invalidIdResult.ok === false &&
    invalidIdResult.candidate === null
  );

  const failed = results.filter(
    function(result) {
      return !result.passed;
    }
  );

  const report = {
    ok: failed.length === 0,
    testName:
      '審査WB 駅・路線候補API総合テスト',
    checked: results.length,
    passed: results.length - failed.length,
    failed: failed.length,
    results: results,
    writeCount: 0,
    message: failed.length ? 'FAIL' : 'PASS'
  };

  console.log(JSON.stringify(report, null, 2));
  return report;
}

function assertStanaviReviewStationRouteService_() {
  if (
    typeof searchStanaviStationRouteCandidates !==
    'function'
  ) {
    throw new Error(
      '300_駅路線照合サービス.gs が読み込まれていません。'
    );
  }
}

function normalizeStanaviReviewStationRouteCandidate_(
  candidate
) {
  const source = candidate || {};

  return {
    stationRouteRecordId:
      normalizeStanaviReviewStationRouteText_(
        source.stationRouteRecordId ||
        source.recordId
      ),
    prefecture:
      normalizeStanaviReviewStationRouteText_(
        source.prefecture
      ),
    municipality:
      normalizeStanaviReviewStationRouteText_(
        source.municipality
      ),
    operatorFormalName:
      normalizeStanaviReviewStationRouteText_(
        source.operatorFormalName ||
        source.operatorName
      ),
    operatorDisplayName:
      normalizeStanaviReviewStationRouteText_(
        source.operatorDisplayName
      ),
    routeFormalName:
      normalizeStanaviReviewStationRouteText_(
        source.routeFormalName ||
        source.routeName
      ),
    routeDisplayName:
      normalizeStanaviReviewStationRouteText_(
        source.displayRouteName ||
        source.routeDisplayName
      ),
    stationName:
      normalizeStanaviReviewStationRouteText_(
        source.stationName
      ),
    stationDisplayName:
      normalizeStanaviReviewStationRouteText_(
        source.displayStationName
      ),
    displayLabel:
      normalizeStanaviReviewStationRouteText_(
        source.displayLabel
      ),
    officialUrl:
      normalizeStanaviReviewStationRouteText_(
        source.officialUrl
      ),
    officialPageName:
      normalizeStanaviReviewStationRouteText_(
        source.officialPageName
      ),
    confirmationStatus:
      normalizeStanaviReviewStationRouteText_(
        source.confirmationStatus
      ),
    syncedAt:
      normalizeStanaviReviewStationRouteText_(
        source.syncedAt
      )
  };
}

function normalizeStanaviReviewStationRouteText_(
  value
) {
  return value === null ||
    value === undefined
    ? ''
    : String(value).trim();
}

function normalizeStanaviReviewStationRouteLimit_(
  value
) {
  const number = Number(value);

  if (!Number.isInteger(number)) {
    return 20;
  }

  return Math.min(
    Math.max(number, 1),
    50
  );
}
