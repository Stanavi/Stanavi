/**
 * ================================================================
 * 300_駅路線照合サービス.gs
 * スタナビ｜駅・路線内部参照マスター検索
 *
 * 役割：
 * - M_駅路線参照を読み取り専用で検索する
 * - 審査ワークベンチの駅候補検索へ返す
 * - 駅路線レコードIDの実在確認に使用する
 *
 * 重要：
 * - M_駅路線参照への書き込みは行わない
 * - 確認済みかつ有効な行だけを候補として返す
 * - 審査ワークベンチAPIの関数はこのファイルへ置かない
 * ================================================================
 */

const STANAVI_STATION_ROUTE_LOOKUP = Object.freeze({
  SHEET_NAME: 'M_駅路線参照',
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  DEFAULT_LIMIT: 20,
  MAX_LIMIT: 50
});

/**
 * 230から呼ばれる共通検索入口。
 *
 * @param {Object|string} request
 * @return {Object}
 */
function searchStanaviStationRouteCandidates(request) {
  const input = typeof request === 'string'
    ? { query: request }
    : (request || {});
  const query = normalizeStanaviStationRouteText_(input.query);
  const municipality = normalizeStanaviStationRouteText_(
    input.municipality
  );
  const limit = Math.min(
    Math.max(
      Number(input.limit) ||
      STANAVI_STATION_ROUTE_LOOKUP.DEFAULT_LIMIT,
      1
    ),
    STANAVI_STATION_ROUTE_LOOKUP.MAX_LIMIT
  );

  if (!query) {
    return {
      ok: true,
      query: '',
      municipality: municipality,
      count: 0,
      candidates: [],
      message: '駅名・路線名・SR IDを入力してください。'
    };
  }

  const rows = readStanaviStationRouteMasterRows_();
  const idQuery = /^SR\d{6}$/.test(query.toUpperCase());
  const queryTokens = getStanaviStationRouteQueryTokens_(query);
  const municipalityToken = normalizeStanaviStationRouteStrict_(
    municipality
  );

  const matched = rows.map(function(row) {
    if (
      String(row['確認状態'] || '').trim() !== '確認済み' ||
      String(row['レコード状態'] || '').trim() !== '有効'
    ) {
      return null;
    }

    const candidate = buildStanaviStationRouteCandidate_(row);

    if (idQuery) {
      return candidate.stationRouteRecordId === query.toUpperCase()
        ? { candidate: candidate, score: 0 }
        : null;
    }

    const score = scoreStanaviStationRouteCandidate_(
      candidate,
      queryTokens
    );

    if (score === null) return null;

    /*
     * 駅は区境を越えて最寄りになるため、市区町村不一致では除外しない。
     * 案件と同じ市区町村の候補だけを、同条件時に上位へ並べる。
     */
    const municipalityPenalty =
      municipalityToken &&
      normalizeStanaviStationRouteStrict_(candidate.municipality) !==
        municipalityToken
        ? 1
        : 0;

    return {
      candidate: candidate,
      score: score,
      municipalityPenalty: municipalityPenalty
    };
  }).filter(Boolean);

  matched.sort(function(a, b) {
    if (a.score !== b.score) return a.score - b.score;
    if (a.municipalityPenalty !== b.municipalityPenalty) {
      return a.municipalityPenalty - b.municipalityPenalty;
    }
    const stationCompare = a.candidate.stationName.localeCompare(
      b.candidate.stationName,
      'ja'
    );
    if (stationCompare !== 0) return stationCompare;
    return a.candidate.routeFormalName.localeCompare(
      b.candidate.routeFormalName,
      'ja'
    );
  });

  const candidates = matched.slice(0, limit).map(function(item) {
    return item.candidate;
  });

  return {
    ok: true,
    query: query,
    municipality: municipality,
    count: candidates.length,
    candidates: candidates,
    message: candidates.length
      ? candidates.length + '件の駅・路線候補が見つかりました。'
      : '一致する駅・路線候補がありません。'
  };
}

/**
 * 旧互換入口。現行の公開入口は320が所有する。
 * Apps Scriptのグローバル名前空間衝突を避けるため内部名で保持する。
 */
function searchStanaviReviewStationRouteCandidatesLegacy_(request) {
  return searchStanaviStationRouteCandidates(request);
}

function readStanaviStationRouteMasterRows_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(
    STANAVI_STATION_ROUTE_LOOKUP.SHEET_NAME
  );

  if (!sheet) {
    throw new Error(
      'M_駅路線参照シートが見つかりません。'
    );
  }

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (
    lastRow < STANAVI_STATION_ROUTE_LOOKUP.DATA_START_ROW ||
    lastColumn < 1
  ) {
    return [];
  }

  const headers = sheet.getRange(
    STANAVI_STATION_ROUTE_LOOKUP.HEADER_ROW,
    1,
    1,
    lastColumn
  ).getDisplayValues()[0].map(function(value) {
    return String(value || '').trim();
  });

  const required = [
    '駅路線レコードID',
    '都道府県',
    '市区町村',
    '鉄道事業者正式名',
    '鉄道事業者表示名',
    '路線正式名',
    '路線表示名',
    '駅名',
    '駅表示名',
    '駅名正規化候補',
    '公式根拠URL',
    '公式根拠ページ名',
    '確認状態',
    'レコード状態'
  ];

  required.forEach(function(header) {
    if (headers.indexOf(header) === -1) {
      throw new Error(
        'M_駅路線参照に必要な列がありません: ' +
        header
      );
    }
  });

  const values = sheet.getRange(
    STANAVI_STATION_ROUTE_LOOKUP.DATA_START_ROW,
    1,
    lastRow - STANAVI_STATION_ROUTE_LOOKUP.DATA_START_ROW + 1,
    lastColumn
  ).getDisplayValues();

  return values.map(function(row) {
    const result = {};
    headers.forEach(function(header, index) {
      if (header) result[header] = row[index];
    });
    return result;
  }).filter(function(row) {
    return String(row['駅路線レコードID'] || '').trim();
  });
}

function buildStanaviStationRouteCandidate_(row) {
  const stationName = normalizeStanaviStationRouteText_(
    row['駅名'] || row['駅名正規化候補']
  );
  const stationDisplayName = normalizeStanaviStationRouteText_(
    row['駅表示名'] || (stationName ? stationName + '駅' : '')
  );
  const routeFormalName = normalizeStanaviStationRouteText_(
    row['路線正式名']
  );
  const routeDisplayName = normalizeStanaviStationRouteText_(
    row['路線表示名'] || routeFormalName
  );

  return {
    stationRouteRecordId: normalizeStanaviStationRouteText_(
      row['駅路線レコードID']
    ),
    recordId: normalizeStanaviStationRouteText_(
      row['駅路線レコードID']
    ),
    prefecture: normalizeStanaviStationRouteText_(row['都道府県']),
    municipality: normalizeStanaviStationRouteText_(row['市区町村']),
    operatorFormalName: normalizeStanaviStationRouteText_(
      row['鉄道事業者正式名']
    ),
    operatorName: normalizeStanaviStationRouteText_(
      row['鉄道事業者正式名']
    ),
    operatorDisplayName: normalizeStanaviStationRouteText_(
      row['鉄道事業者表示名']
    ),
    routeFormalName: routeFormalName,
    routeName: routeFormalName,
    routeDisplayName: routeDisplayName,
    stationName: stationName,
    stationDisplayName: stationDisplayName,
    normalizedStationName: normalizeStanaviStationRouteText_(
      row['駅名正規化候補'] || stationName
    ),
    officialUrl: normalizeStanaviStationRouteText_(
      row['公式根拠URL']
    ),
    officialPageName: normalizeStanaviStationRouteText_(
      row['公式根拠ページ名']
    ),
    confirmationState: normalizeStanaviStationRouteText_(
      row['確認状態']
    ),
    recordState: normalizeStanaviStationRouteText_(
      row['レコード状態']
    ),
    displayLabel: [
      stationDisplayName || stationName,
      routeDisplayName || routeFormalName
    ].filter(Boolean).join('｜')
  };
}

function getStanaviStationRouteQueryTokens_(query) {
  const rawTokens = String(query || '').normalize('NFKC')
    .trim()
    .split(/[\s　]+/)
    .filter(Boolean);

  return rawTokens.map(function(token) {
    return {
      strict: normalizeStanaviStationRouteStrict_(token),
      loose: normalizeStanaviStationRouteLoose_(token)
    };
  }).filter(function(token) {
    return token.strict || token.loose;
  });
}

function scoreStanaviStationRouteCandidate_(candidate, queryTokens) {
  if (!queryTokens.length) return null;

  const strictFields = [
    candidate.stationRouteRecordId,
    candidate.stationName,
    candidate.stationDisplayName,
    candidate.normalizedStationName,
    candidate.routeFormalName,
    candidate.routeDisplayName,
    candidate.operatorFormalName,
    candidate.operatorDisplayName,
    candidate.municipality,
    candidate.prefecture,
    candidate.officialPageName
  ].map(normalizeStanaviStationRouteStrict_).filter(Boolean);

  const looseFields = [
    candidate.stationName,
    candidate.stationDisplayName,
    candidate.normalizedStationName,
    candidate.routeFormalName,
    candidate.routeDisplayName,
    candidate.operatorFormalName,
    candidate.operatorDisplayName,
    candidate.municipality
  ].map(normalizeStanaviStationRouteLoose_).filter(Boolean);

  let totalScore = 0;

  for (let i = 0; i < queryTokens.length; i++) {
    const token = queryTokens[i];
    let best = 99;

    strictFields.forEach(function(field) {
      if (field === token.strict) best = Math.min(best, 0);
      else if (field.indexOf(token.strict) === 0) best = Math.min(best, 1);
      else if (field.indexOf(token.strict) !== -1) best = Math.min(best, 2);
    });

    if (token.loose) {
      looseFields.forEach(function(field) {
        if (field === token.loose) best = Math.min(best, 0);
        else if (field.indexOf(token.loose) === 0) best = Math.min(best, 1);
        else if (field.indexOf(token.loose) !== -1) best = Math.min(best, 2);
      });
    }

    if (best === 99) return null;
    totalScore += best;
  }

  const stationStrict = normalizeStanaviStationRouteStrict_(
    candidate.stationName
  );
  const routeStrict = normalizeStanaviStationRouteStrict_(
    candidate.routeFormalName
  );

  queryTokens.forEach(function(token) {
    if (token.strict === stationStrict) totalScore -= 4;
    if (token.strict === routeStrict) totalScore -= 2;
  });

  return totalScore;
}

function normalizeStanaviStationRouteText_(value) {
  return String(value == null ? '' : value).trim();
}

function normalizeStanaviStationRouteStrict_(value) {
  return normalizeStanaviStationRouteText_(value)
    .normalize('NFKC')
    .toLocaleLowerCase('ja')
    .replace(/[\s　・･._＿\-‐‑‒–—―／/\\:：()（）\[\]【】]/g, '');
}

function normalizeStanaviStationRouteLoose_(value) {
  return normalizeStanaviStationRouteStrict_(value)
    .replace(/東京地下鉄株式会社|東京地下鉄|東京メトロ/g, '')
    .replace(/東京都交通局|都営地下鉄|都営/g, '')
    .replace(/東日本旅客鉄道株式会社|東日本旅客鉄道|jr東日本|jr/g, '')
    .replace(/西日本旅客鉄道株式会社|西日本旅客鉄道|jr西日本/g, '')
    .replace(/株式会社/g, '')
    .replace(/駅$/g, '');
}
