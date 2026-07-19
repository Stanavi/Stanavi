/**
 * ================================================================
 * 410_公開検索API.gs
 * スタナビ｜テスト用お試しキット 固定デモAPI
 *
 * - 48件の架空デモデータをコード内で生成する
 * - スプレッドシート、外部API、ログ、メールへ接続しない
 * - 管理・収集・審査用の関数を持たない
 * ================================================================
 */

const STANAVI_DEMO_PURPOSES = [
  '人物・ポートレート', '商品・広告', 'ファッション', '料理・フード',
  'ムービー・映像', 'インタビュー・配信', 'コスプレ', '家族・記念'
];

const STANAVI_DEMO_AREAS = [
  { area: '港区', town: '南青山', station: '外苑前' },
  { area: '渋谷区', town: '神宮前', station: '明治神宮前' },
  { area: '新宿区', town: '新宿', station: '新宿三丁目' },
  { area: '目黒区', town: '中目黒', station: '中目黒' },
  { area: '世田谷区', town: '三軒茶屋', station: '三軒茶屋' },
  { area: '品川区', town: '北品川', station: '北品川' },
  { area: '千代田区', town: '神田', station: '神田' },
  { area: '中央区', town: '日本橋', station: '日本橋' }
];

const STANAVI_DEMO_FILTERS = [
  ['chromakey', 'クロマキー', 'tag'],
  ['largeEntrance', '大型搬入口', 'tag'],
  ['exclusiveUse', '一棟利用', 'tag'],
  ['soundRecording', '同録', 'facility'],
  ['blackout', '遮光', 'facility'],
  ['allHours', '24時間利用', 'facility'],
  ['vehicleEntrance', '車両搬入口', 'tag'],
  ['liveStreaming', 'ライブ配信', 'tag'],
  ['wide', '広め', 'number', 'size', 60],
  ['waitingRoom', '控室', 'facility'],
  ['highCeiling', '天井高め', 'number', 'ceiling', 3.5],
  ['streamingEquipment', '配信設備', 'tag'],
  ['rooftop', '屋上', 'tag'],
  ['whiteHori', '白ホリ', 'facility'],
  ['makeup', 'メイクルーム', 'facility'],
  ['interview', 'インタビュー撮影', 'tag'],
  ['naturalLight', '自然光', 'facility'],
  ['parking', '駐車場', 'facility'],
  ['garden', '庭', 'tag'],
  ['wifi', 'Wi-Fi', 'facility'],
  ['fashion', 'ファッション撮影', 'tag'],
  ['product', '商品撮影', 'tag'],
  ['cooking', '料理撮影', 'tag'],
  ['bathtub', 'バスタブ', 'facility'],
  ['kitchen', 'キッチン', 'facility'],
  ['barrierFree', 'バリアフリー', 'facility'],
  ['shower', 'シャワー', 'facility'],
  ['pet', 'ペット撮影', 'tag'],
  ['wedding', 'ウェディング撮影', 'tag'],
  ['cyclorama', '曲面背景', 'tag']
];

const STANAVI_DEMO_FILTER_ORDER = {
  '人物・ポートレート': ['naturalLight','whiteHori','makeup','fashion','wide','highCeiling','garden','rooftop','waitingRoom','parking','barrierFree','shower','bathtub','pet','wedding','product','exclusiveUse','allHours','wifi','blackout','kitchen','largeEntrance','vehicleEntrance','cyclorama'],
  '商品・広告': ['product','whiteHori','cyclorama','wide','highCeiling','largeEntrance','vehicleEntrance','blackout','naturalLight','kitchen','parking','makeup','wifi','exclusiveUse','allHours','fashion','cooking','rooftop','garden','waitingRoom','barrierFree','soundRecording','shower','bathtub'],
  'ファッション': ['fashion','whiteHori','cyclorama','naturalLight','makeup','wide','highCeiling','waitingRoom','rooftop','garden','blackout','largeEntrance','vehicleEntrance','parking','exclusiveUse','allHours','wifi','shower','bathtub','product','pet','wedding','barrierFree','soundRecording'],
  '料理・フード': ['cooking','kitchen','product','naturalLight','wide','highCeiling','parking','largeEntrance','vehicleEntrance','waitingRoom','makeup','wifi','allHours','exclusiveUse','garden','barrierFree','whiteHori','blackout','soundRecording','shower','bathtub','fashion','rooftop','liveStreaming'],
  'ムービー・映像': ['chromakey','largeEntrance','exclusiveUse','soundRecording','blackout','allHours','vehicleEntrance','liveStreaming','wide','waitingRoom','highCeiling','streamingEquipment','rooftop','whiteHori','makeup','interview','naturalLight','parking','garden','wifi','fashion','product','cooking','bathtub'],
  'インタビュー・配信': ['interview','soundRecording','streamingEquipment','liveStreaming','wifi','blackout','waitingRoom','makeup','allHours','naturalLight','highCeiling','wide','chromakey','parking','barrierFree','exclusiveUse','kitchen','whiteHori','rooftop','garden','product','fashion','shower','bathtub'],
  'コスプレ': ['whiteHori','cyclorama','fashion','makeup','waitingRoom','naturalLight','blackout','wide','highCeiling','shower','bathtub','garden','rooftop','exclusiveUse','allHours','parking','wifi','pet','wedding','product','largeEntrance','vehicleEntrance','barrierFree','kitchen'],
  '家族・記念': ['naturalLight','garden','pet','wedding','barrierFree','parking','makeup','waitingRoom','kitchen','wide','wifi','exclusiveUse','whiteHori','rooftop','shower','bathtub','allHours','highCeiling','fashion','product','cooking','blackout','largeEntrance','vehicleEntrance']
};

let STANAVI_DEMO_STUDIO_CACHE = null;

function getStanaviWebInitialData() {
  return {
    activePublicDatabase: '固定デモデータ（48件）',
    areas: STANAVI_DEMO_AREAS.map(function(item) { return item.area; }),
    purposes: STANAVI_DEMO_PURPOSES.slice(),
    priceRanges: [
      { value: '', label: '指定なし' },
      { value: '5000', label: '5,000円以下' },
      { value: '10000', label: '10,000円以下' },
      { value: '15000', label: '15,000円以下' },
      { value: '20000', label: '20,000円以下' },
      { value: '30000', label: '30,000円以下' },
      { value: '50000', label: '50,000円以下' }
    ],
    filterGroups: []
  };
}

function searchStanaviWeb(criteria) {
  const safe = validateStanaviDemoCriteria_(criteria || {});
  const feeType = isStanaviDemoMoviePurpose_(safe.purpose) ? 'movie' : 'steel';
  const allPurposeCandidates = getStanaviDemoStudios_()
    .filter(function(studio) {
      return studio.purposes.indexOf(safe.purpose) !== -1 && studio[feeType + 'Price'] != null;
    })
    .map(function(studio) {
      return evaluateStanaviDemoStudio_(studio, safe, feeType);
    });
  const regular = allPurposeCandidates.filter(function(studio) {
    return matchesStanaviDemoBase_(studio, safe);
  });
  const firstSorted = regular.slice().sort(compareStanaviDemoInitial_);
  const refinedSorted = regular.filter(function(studio) {
    return studio.demoMatchCount > 0;
  }).sort(compareStanaviDemoRefined_);
  const expandedSorted = allPurposeCandidates.filter(function(studio) {
    return !matchesStanaviDemoBase_(studio, safe) && studio.demoMatchCount > 0;
  }).map(function(studio) {
    studio.relaxedConditions = [];
    if (safe.area && studio.area !== safe.area) studio.relaxedConditions.push('エリア');
    if (safe.price && studio.displayPriceNumber > Number(safe.price)) studio.relaxedConditions.push('料金');
    return studio;
  }).sort(compareStanaviDemoRefined_);
  const hasToppings = safe.extraFilters.length > 0;
  const exactTotal = refinedSorted.filter(function(studio) {
    return studio.demoMatchCount === safe.extraFilters.length;
  }).length;
  const refinedResults = hasToppings
    ? refinedSorted.slice(0, 12).map(function(studio) { return prepareStanaviDemoCard_(studio, safe.extraFilters); })
    : [];
  const alternativeResults = hasToppings && refinedResults.length === 0
    ? expandedSorted.slice(0, 6).map(function(studio) { return prepareStanaviDemoCard_(studio, safe.extraFilters); })
    : [];

  return {
    activePublicDatabase: '固定デモデータ（48件）',
    criteria: safe,
    filterGroups: buildStanaviDemoFilterGroups_(safe.purpose),
    firstResults: firstSorted.slice(0, 3).map(function(studio) { return prepareStanaviDemoCard_(studio, []); }),
    firstTotal: regular.length,
    refinedResults: refinedResults,
    refinedTotal: hasToppings ? refinedSorted.length : 0,
    refinedExactTotal: hasToppings ? exactTotal : 0,
    refinedPartialTotal: hasToppings ? refinedSorted.length - exactTotal : 0,
    refinedHiddenZeroTotal: hasToppings ? regular.length - refinedSorted.length : 0,
    alternativeResults: alternativeResults,
    alternativeTotal: alternativeResults.length
  };
}

function getStanaviPublicRuntimeConfig() {
  return { analyticsMeasurementId: '', policyVersion: 'demo-kit-1' };
}

function recordStanaviPublicEvent() {
  return { ok: true, demo: true };
}

function submitStanaviPublicInquiry() {
  throw new Error('テスト用お試しキットではお問い合わせ送信を停止しています。');
}

function getStanaviDemoStudios_() {
  if (STANAVI_DEMO_STUDIO_CACHE) return STANAVI_DEMO_STUDIO_CACHE;
  const themes = [
    ['WHITE', ['白壁','商品撮影','ファッション撮影']],
    ['LOFT', ['大型搬入口','車両搬入口','ムービー撮影']],
    ['GARDEN', ['庭','自然光','ペット撮影']],
    ['KITCHEN', ['キッチン','料理撮影','商品撮影']],
    ['STREAM', ['配信設備','ライブ配信','インタビュー撮影']],
    ['ROOFTOP', ['屋上','ウェディング撮影','ファッション撮影']],
    ['CYCLORAMA', ['曲面背景','白ホリ','商品撮影']],
    ['HOUSE', ['一棟利用','自然光','家族撮影']]
  ];
  const studios = [];

  for (let index = 0; index < 48; index++) {
    const area = STANAVI_DEMO_AREAS[index % STANAVI_DEMO_AREAS.length];
    const theme = themes[index % themes.length];
    const purposes = [
      STANAVI_DEMO_PURPOSES[index % 8],
      STANAVI_DEMO_PURPOSES[(index + 2) % 8],
      STANAVI_DEMO_PURPOSES[(index + 5) % 8]
    ];
    const size = 28 + (index % 12) * 8;
    const ceiling = Number((2.4 + (index % 7) * 0.4).toFixed(1));
    const facilities = {
      naturalLight: index % 4 === 0 ? 'conditional' : 'match',
      whiteHori: index % 4 === 0 || index % 7 === 0 ? 'match' : 'unknown',
      soundRecording: index % 5 === 0 ? 'match' : (index % 2 === 0 ? 'conditional' : 'missing'),
      blackout: index % 3 === 0 ? 'match' : (index % 2 === 0 ? 'conditional' : 'unknown'),
      allHours: index % 6 === 0 ? 'match' : 'unknown',
      waitingRoom: index % 3 !== 0 ? 'match' : 'unknown',
      makeup: index % 2 === 0 ? 'match' : 'conditional',
      parking: index % 4 === 1 ? 'match' : 'unknown',
      wifi: index % 5 !== 1 ? 'match' : 'unknown',
      bathtub: index % 13 === 0 ? 'match' : 'missing',
      kitchen: index % 8 === 3 ? 'match' : 'unknown',
      barrierFree: index % 7 === 2 ? 'match' : 'unknown',
      shower: index % 9 === 0 ? 'match' : 'unknown'
    };
    const tags = theme[1].slice();
    if (index % 6 === 0) tags.push('クロマキー');
    if (index % 7 === 0) tags.push('一棟利用');
    if (index % 5 === 0) tags.push('インタビュー撮影');
    if (index % 4 === 0) tags.push('ファッション撮影');
    if (index % 3 === 0) tags.push('商品撮影');
    if (index % 8 === 3) tags.push('料理撮影');
    if (index % 10 === 0) tags.push('ペット撮影');
    if (index % 11 === 0) tags.push('ウェディング撮影');

    studios.push({
      id: 'DEMO' + String(index + 1).padStart(3, '0'),
      name: 'STANAVI DEMO ' + theme[0] + ' ' + String(index + 1).padStart(2, '0'),
      facilityName: 'STANAVI DEMO ' + theme[0] + ' ' + String(index + 1).padStart(2, '0'),
      spaceName: index % 3 === 0 ? 'Main Studio' : '',
      url: 'https://example.com/',
      area: area.area,
      town: area.town,
      address: '東京都' + area.area + area.town + '（架空デモ住所）',
      station: area.station,
      walkNumber: 1 + (index % 9),
      steelPrice: 5000 + (index % 10) * 2500,
      moviePrice: 8000 + (index % 12) * 3000,
      steelMinHours: 1 + (index % 3),
      movieMinHours: 1 + (index % 4),
      size: size,
      ceiling: ceiling,
      capacity: 5 + (index % 8) * 5 + '名',
      purposes: purposes,
      facilities: facilities,
      tags: tags,
      demoPurposeRank: 100 - (index % 6) * 5
    });
  }
  STANAVI_DEMO_STUDIO_CACHE = studios;
  return STANAVI_DEMO_STUDIO_CACHE;
}

function validateStanaviDemoCriteria_(criteria) {
  const purpose = String(criteria.purpose || '').trim();
  const area = String(criteria.area || '').trim();
  const price = String(criteria.price || '').trim();
  if (STANAVI_DEMO_PURPOSES.indexOf(purpose) === -1) throw new Error('利用目的を選択してください。');
  if (area && STANAVI_DEMO_AREAS.map(function(item) { return item.area; }).indexOf(area) === -1) {
    throw new Error('エリア条件が不正です。');
  }
  if (price && (!/^\d+$/.test(price) || Number(price) < 0)) throw new Error('料金条件が不正です。');
  const allowed = {};
  STANAVI_DEMO_FILTERS.forEach(function(item) { allowed[item[0]] = true; });
  const extraFilters = Array.isArray(criteria.extraFilters)
    ? criteria.extraFilters.map(String).filter(function(key, index, values) {
        return allowed[key] && values.indexOf(key) === index;
      })
    : [];
  return { purpose: purpose, area: area, price: price, extraFilters: extraFilters };
}

function isStanaviDemoMoviePurpose_(purpose) {
  return purpose === 'ムービー・映像' || purpose === 'インタビュー・配信';
}

function matchesStanaviDemoBase_(studio, criteria) {
  return (!criteria.area || studio.area === criteria.area) &&
    (!criteria.price || studio.displayPriceNumber <= Number(criteria.price));
}

function evaluateStanaviDemoStudio_(source, criteria, feeType) {
  const studio = Object.assign({}, source);
  studio.displayPriceType = feeType;
  studio.displayPriceLabel = feeType === 'movie' ? 'ムービー料金' : 'スチール料金';
  studio.displayPriceNumber = source[feeType + 'Price'];
  studio.displayMinHoursNumber = source[feeType + 'MinHours'];
  studio.cardAreaText = [studio.area, studio.town, studio.station + ' 徒歩' + studio.walkNumber + '分'].join(' | ');
  studio.toppingStatuses = criteria.extraFilters.map(function(key) {
    return getStanaviDemoToppingStatus_(studio, key);
  });
  studio.demoMatchCount = studio.toppingStatuses.filter(function(status) {
    return status.state === 'match' || status.state === 'conditional';
  }).length;
  studio.demoWeightedScore = studio.toppingStatuses.reduce(function(total, status) {
    return total + (status.state === 'match' ? 1 : (status.state === 'conditional' ? 0.9 : 0));
  }, 0);
  return studio;
}

function compareStanaviDemoInitial_(a, b) {
  return b.demoPurposeRank - a.demoPurposeRank ||
    a.displayPriceNumber - b.displayPriceNumber ||
    a.walkNumber - b.walkNumber || a.id.localeCompare(b.id);
}

function compareStanaviDemoRefined_(a, b) {
  return b.demoMatchCount - a.demoMatchCount ||
    b.demoWeightedScore - a.demoWeightedScore || compareStanaviDemoInitial_(a, b);
}

function prepareStanaviDemoCard_(source, extraFilters) {
  const studio = Object.assign({}, source);
  studio.cardFacilities = buildStanaviDemoFacilities_(studio).slice(0, 2);
  studio.cardTags = buildStanaviDemoTags_(studio).slice(0, 4);
  studio.toppingSummary = {
    selectedCount: extraFilters.length,
    matchedCount: source.demoMatchCount || 0,
    exact: extraFilters.length > 0 && source.demoMatchCount === extraFilters.length
  };
  delete studio.demoMatchCount;
  delete studio.demoWeightedScore;
  delete studio.demoPurposeRank;
  delete studio.facilities;
  delete studio.tags;
  delete studio.purposes;
  return studio;
}

function buildStanaviDemoFacilities_(studio) {
  const definitions = [
    ['naturalLight','自然光','あり'], ['soundRecording','同録','可能'],
    ['blackout','遮光','可能'], ['whiteHori','白ホリ','あり'],
    ['makeup','メイクルーム','あり'], ['waitingRoom','控室','あり'],
    ['wifi','Wi-Fi','あり'], ['parking','駐車場','あり'],
    ['kitchen','キッチン','あり'], ['bathtub','バスタブ','あり']
  ];
  return definitions.filter(function(item) {
    const state = studio.facilities[item[0]];
    return state === 'match' || state === 'conditional';
  }).map(function(item) {
    return {
      key: item[0], label: item[1],
      value: studio.facilities[item[0]] === 'conditional' ? '条件付き' : item[2]
    };
  });
}

function buildStanaviDemoTags_(studio) {
  const values = studio.tags.slice();
  values.push('広さ ' + studio.size + '㎡');
  values.push('天井高 ' + studio.ceiling + 'm');
  values.push('利用人数 ' + studio.capacity);
  return values.map(function(value) { return { label: '特徴', value: value }; });
}

function getStanaviDemoToppingStatus_(studio, key) {
  const definition = STANAVI_DEMO_FILTERS.filter(function(item) { return item[0] === key; })[0];
  if (!definition) return { key: key, label: key, state: 'unknown', statusLabel: '情報なし' };
  let state = 'unknown';
  let statusLabel = '情報なし';
  if (definition[2] === 'facility') {
    state = studio.facilities[definition[0]] || 'unknown';
    statusLabel = state === 'match'
      ? (definition[0] === 'soundRecording' || definition[0] === 'blackout' ? '可能' : 'あり')
      : state === 'conditional' ? '条件付き' : state === 'missing' ? 'なし' : '情報なし';
  } else if (definition[2] === 'number') {
    const number = Number(studio[definition[3]] || 0);
    state = number >= Number(definition[4]) ? 'match' : 'missing';
    statusLabel = state === 'match' ? String(number) + (definition[3] === 'size' ? '㎡' : 'm') : '基準未満';
  } else {
    const normalizedLabel = normalizeStanaviDemoText_(definition[1]);
    const matched = studio.tags.some(function(tag) {
      return normalizeStanaviDemoText_(tag).indexOf(normalizedLabel) !== -1;
    });
    state = matched ? 'match' : 'unknown';
    statusLabel = matched ? '該当' : '情報なし';
  }
  return { key: key, label: definition[1], state: state, statusLabel: statusLabel };
}

function buildStanaviDemoFilterGroups_(purpose) {
  const preferred = (STANAVI_DEMO_FILTER_ORDER[purpose] || []).slice();
  STANAVI_DEMO_FILTERS.forEach(function(item) {
    if (preferred.indexOf(item[0]) === -1) preferred.push(item[0]);
  });
  const items = preferred.slice(0, 24).map(function(key) {
    const definition = STANAVI_DEMO_FILTERS.filter(function(item) { return item[0] === key; })[0];
    return { key: key, label: definition[1] };
  });
  return [{ title: 'おすすめ条件', items: items }];
}

function normalizeStanaviDemoText_(value) {
  return String(value == null ? '' : value).normalize('NFKC').toLowerCase().replace(/[\s・･,，、。\.\-ー_／/（）()]+/g, '');
}
