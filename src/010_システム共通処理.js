/**
 * スタナビ｜ワークベンチ共通関数
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * このファイル単独ではなく、100～190の一式で使用してください。
 */

function getStanaviNestedValue_(object, path) {
  let current = object;

  for (let index = 0; index < path.length; index++) {
    if (
      current === null ||
      current === undefined ||
      typeof current !== 'object'
    ) {
      return null;
    }

    current = current[path[index]];
  }

  return current;
}

function normalizeStanaviWbImportValue_(value) {
  if (value === null || value === undefined) {
    return '';
  }

  return String(value).trim();
}

function valueOrBlankStanaviWbImport_(value) {
  if (value === null || value === undefined) {
    return '';
  }

  if (typeof value === 'object') {
    return stringifyStanaviCellValue_(value);
  }

  return value;
}

function valueOrDefaultStanaviWbImport_(value, defaultValue) {
  const normalized = normalizeStanaviWbImportValue_(value);
  return normalized || defaultValue;
}

function stringifyStanaviCellValue_(value) {
  if (value === null || value === undefined) {
    return '';
  }

  if (Array.isArray(value)) {
    return value.map(function(item) {
      return typeof item === 'object'
        ? JSON.stringify(item)
        : String(item);
    }).join(' / ');
  }

  if (typeof value === 'object') {
    return JSON.stringify(value);
  }

  return String(value);
}

function numberOrZeroStanaviWbImport_(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function numberOrBlankStanaviWbImport_(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  const number = Number(value);
  return Number.isFinite(number) ? number : '';
}

function parseStanaviDateOrBlank_(value) {
  if (!value) {
    return '';
  }

  const date = new Date(value);

  return Number.isNaN(date.getTime()) ? '' : date;
}

function normalizeStanaviWbUrl_(value) {
  const url = normalizeStanaviWbImportValue_(value);

  if (!url) {
    return '';
  }

  return url
    .replace(/^http:\/\//i, 'https://')
    .replace(/\/+$/, '')
    .replace(/[?&](utm_[^=]+|fbclid|gclid)=[^&]*/gi, '')
    .replace(/[?&]$/, '');
}

function mapStanaviInputType_(value) {
  const normalized = normalizeStanaviWbImportValue_(value);

  const map = {
    '新規収集': '新規収集',
    '再調査': '再確認',
    '掲載申請確認': '申請受付',
    '手動追加': '手動追加',
    '既存更新': '既存更新'
  };

  return map[normalized] || '新規収集';
}

function mapStanaviTargetStatus_(value) {
  const allowed = ['対象', '対象外', '要確認'];
  return allowed.indexOf(value) >= 0 ? value : '要確認';
}

function mapStanaviUnitStatus_(value) {
  const map = {
    '確定': '確定',
    '分割候補': '分割候補',
    '統合候補': '統合候補',
    '要確認': '要確認'
  };

  return map[value] || '要確認';
}

function mapStanaviMatchStatus_(value) {
  const allowed = [
    '一致',
    '補完',
    '不一致',
    '未確認',
    '要再確認',
    '対象外'
  ];

  return allowed.indexOf(value) >= 0 ? value : '未確認';
}

function mapStanaviAreaStatus_(value) {
  const allowed = [
    '一致',
    '隣接地域',
    '不一致',
    '要確認',
    '未確認'
  ];

  return allowed.indexOf(value) >= 0 ? value : '未確認';
}

function mapStanaviOfficialSiteStatus_(value) {
  const allowed = [
    '確認済み',
    '未確認',
    '不一致',
    '要再確認'
  ];

  return allowed.indexOf(value) >= 0 ? value : '未確認';
}

function mapStanaviDuplicateStatus_(value) {
  const allowed = [
    '新規',
    '既存一致',
    '更新候補',
    '重複疑い',
    '別スタジオ',
    '要人間確認',
    '未照合'
  ];

  return allowed.indexOf(value) >= 0 ? value : '未照合';
}

function mapStanaviSourceType_(value) {
  const allowed = [
    '公式スタジオページ',
    '公式料金ページ',
    '公式設備ページ',
    '公式アクセスページ',
    '公式利用規約',
    '公式PDF',
    '公式SNS',
    '公式ブランドページ',
    '公式運営会社ページ',
    'ポータルサイト',
    'その他'
  ];

  return allowed.indexOf(value) >= 0 ? value : 'その他';
}

function mapStanaviOfficialStatus_(value) {
  const allowed = ['公式', '準公式', '非公式', '未確認'];
  return allowed.indexOf(value) >= 0 ? value : '未確認';
}

function mapStanaviSourceConfirmationStatus_(value) {
  const allowed = [
    '確認済み',
    '未確認',
    '要再確認',
    '取得失敗',
    'ページ不存在',
    '対象外'
  ];

  return allowed.indexOf(value) >= 0 ? value : '未確認';
}

function mapStanaviReviewPriority_(value) {
  const allowed = ['高', '中', '低'];
  return allowed.indexOf(value) >= 0 ? value : '中';
}

function mapStanaviIssueType_(value) {
  const allowed = [
    '値不一致',
    '対象混在疑い',
    '旧情報疑い',
    '移転疑い',
    '名称変更疑い',
    '公式URL不明',
    'マスタ未登録',
    '重複疑い',
    '情報不足',
    '取得失敗',
    'その他'
  ];

  return allowed.indexOf(value) >= 0 ? value : 'その他';
}

function inferStanaviReviewMatchType_(reviewItem) {
  const issueType = normalizeStanaviWbImportValue_(
    reviewItem.issue_type
  );

  if (issueType === '重複疑い') {
    return '既存DB照合';
  }

  if (issueType === 'マスタ未登録') {
    return 'マスタ照合';
  }

  if (
    issueType === '対象混在疑い' ||
    issueType === '名称変更疑い'
  ) {
    return '対象スタジオ照合';
  }

  if (issueType === '公式URL不明') {
    return 'URL照合';
  }

  return 'その他';
}

function getStanaviReviewPriority_(reviewItems) {
  if (!reviewItems.length) {
    return 'なし';
  }

  if (reviewItems.some(function(item) {
    return item.priority === '高';
  })) {
    return '高';
  }

  if (reviewItems.some(function(item) {
    return item.priority === '中';
  })) {
    return '中';
  }

  return '低';
}

function getStanaviOverallMatchStatus_(studio) {
  const conflicts = Array.isArray(studio.conflicts)
    ? studio.conflicts
    : [];

  if (conflicts.length > 0) {
    return '不一致';
  }

  if (studio.requires_human_review === true) {
    return '要再確認';
  }

  return mapStanaviMatchStatus_(studio.subject_match_status);
}

function countStanaviReviewRequired_(studios) {
  const items = Array.isArray(studios) ? studios : [];

  return items.filter(function(studio) {
    return (
      studio.requires_human_review === true ||
      (Array.isArray(studio.review_items) &&
       studio.review_items.length > 0) ||
      (Array.isArray(studio.conflicts) &&
       studio.conflicts.length > 0)
    );
  }).length;
}

function countStanaviUnconfirmedBasicFields_(studio) {
  const values = [
    getStanaviNestedValue_(
      studio,
      ['basic', 'studio_name', 'raw_value']
    ),
    getStanaviNestedValue_(studio, ['basic', 'official_url']),
    getStanaviNestedValue_(
      studio,
      ['basic', 'address', 'raw_value']
    ),
    getStanaviNestedValue_(
      studio,
      ['basic', 'prefecture', 'raw_value']
    ),
    getStanaviNestedValue_(
      studio,
      ['basic', 'municipality', 'raw_value']
    )
  ];

  return values.filter(function(value) {
    return !normalizeStanaviWbImportValue_(value);
  }).length;
}

function buildStanaviReviewSummary_(reviewItems) {
  if (!reviewItems.length) {
    return '';
  }

  return reviewItems.map(function(item) {
    return [
      valueOrBlankStanaviWbImport_(item.priority),
      valueOrBlankStanaviWbImport_(item.field_name),
      valueOrBlankStanaviWbImport_(item.issue_detail)
    ].filter(Boolean).join(': ');
  }).join(' / ');
}

function extractStanaviPrefecture_(area) {
  const match = String(area || '').match(
    /^(東京都|北海道|(?:京都|大阪)府|.{2,3}県)/
  );

  return match ? match[1] : '';
}

function extractStanaviMunicipality_(area) {
  const prefecture = extractStanaviPrefecture_(area);

  if (!prefecture) {
    return '';
  }

  return String(area).replace(prefecture, '').trim();
}

function collectStanaviSourceIds_(value, target) {
  if (!Array.isArray(value)) {
    return;
  }

  value.forEach(function(item) {
    const normalized = normalizeStanaviWbImportValue_(item);

    if (normalized && target.indexOf(normalized) === -1) {
      target.push(normalized);
    }
  });
}
