/**
 * ================================================================
 * 230_ワークベンチアクセス保存.gs
 * スタナビ｜アクセス情報保存
 *
 * 役割：
 * - AI返却JSONの access 配列だけを WB_アクセスへ保存
 * - 審査ワークベンチから確認済みアクセス情報を保存
 * - 駅路線レコードIDが指定された場合は駅路線接続サービスで実在確認し、
 *   正式な事業者名・路線名・駅名を内部参照マスターから引用する
 * - 基本・情報源・照合の保存は220を利用
 * - 料金・設備・タグ・条件・補足には触れない
 *
 * 本番入口：110_AI収集統合保存API.gs
 * 互換入口：importStanaviCollectionJsonWithAccess(jsonText)
 *
 * 重要：
 * - AI収集JSON、100_AI収集JSON検証の形式は変更しない
 * - AI取込時は駅路線レコードIDを自動確定しない
 * - 駅路線レコードIDの確定は人間確認後の審査保存で行う
 * - 駅路線レコードIDが空欄の場合は従来保存との互換性を維持する
 * ================================================================
 */

/**
 * 旧呼出名を110の9領域統合保存へ転送する。
 *
 * @param {string} jsonText
 * @return {Object}
 */
function importStanaviCollectionJsonWithAccess(jsonText) {
  return importStanaviCollectionJsonAll(jsonText);
}

/**
 * AI返却JSONのaccess配列だけをWB_アクセスへ保存する。
 *
 * 駅マスター照合は後段の人間確認で行うため、
 * 駅路線レコードID・鉄道事業者正式名は空欄で保存する。
 */
function saveStanaviAccessRows_(payload, baseResult) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('WB_アクセス');

  if (!sheet) {
    throw new Error('WB_アクセスシートが見つかりません。');
  }

  const studios = Array.isArray(payload.studios)
    ? payload.studios
    : [];
  const savedStudios = Array.isArray(baseResult.studios)
    ? baseResult.studios
    : [];

  if (studios.length !== savedStudios.length) {
    throw new Error(
      '基本保存件数とアクセス保存対象件数が一致しません。'
    );
  }

  const now = new Date();
  const rows = [];

  studios.forEach(function(studio, studioIndex) {
    const recordId = String(
      savedStudios[studioIndex].recordId || ''
    ).trim();

    if (!recordId) {
      throw new Error(
        'WBレコードIDを取得できません。'
      );
    }

    const accessItems = Array.isArray(studio.access)
      ? studio.access
      : [];

    accessItems.forEach(function(item, itemIndex) {
      const accessId = createStanaviWbImportId_(
        sheet,
        'WBアクセスID',
        'WA',
        rows.length
      );

      rows.push({
        'WBアクセスID': accessId,
        'WBレコードID': recordId,
        '入力案件ID': baseResult.jobId,
        '既存アクセスID': '',
        '駅路線レコードID': '',
        '鉄道事業者正式名': '',
        '駅名取得値': getStanaviAccessText_(
          item,
          ['station_name', 'station'],
          'raw_value'
        ),
        '駅名確定候補': getStanaviAccessText_(
          item,
          ['station_name', 'station'],
          'normalized_value'
        ),
        '路線名取得値': getStanaviAccessText_(
          item,
          ['route_name', 'line_name', 'line'],
          'raw_value'
        ),
        '路線名確定候補': getStanaviAccessText_(
          item,
          ['route_name', 'line_name', 'line'],
          'normalized_value'
        ),
        '徒歩分数取得値': stringifyStanaviCellValue_(
          getStanaviAccessFirstValue_(
            item,
            [
              'walk_minutes',
              'walking_minutes',
              'walk'
            ]
          )
        ),
        '徒歩分数候補': getStanaviAccessNumber_(
          getStanaviAccessFirstValue_(
            item,
            [
              'walk_minutes',
              'walking_minutes',
              'walk'
            ]
          )
        ),
        '代表駅候補': mapStanaviAccessRepresentative_(
          getStanaviAccessFirstValue_(
            item,
            [
              'is_representative',
              'representative'
            ]
          )
        ),
        '表示順': getStanaviAccessNumber_(
          getStanaviAccessFirstValue_(
            item,
            ['display_order', 'order']
          )
        ) || itemIndex + 1,
        '確認状態': mapStanaviAccessConfirmation_(
          getStanaviAccessFirstValue_(
            item,
            [
              'confirmation_status',
              'match_status',
              'status'
            ]
          )
        ),
        '人間確認要否': getStanaviAccessHumanReview_(
          item
        ),
        '作成日時': now,
        '最終更新日時': now,
        'レコード状態': '有効'
      });
    });
  });

  appendStanaviWbImportRecords_(sheet, rows);

  return rows.length;
}

function getStanaviAccessFirstValue_(object, keys) {
  if (!object || typeof object !== 'object') {
    return '';
  }

  for (let index = 0; index < keys.length; index++) {
    const value = object[keys[index]];

    if (
      value !== undefined &&
      value !== null &&
      value !== ''
    ) {
      return value;
    }
  }

  return '';
}

function getStanaviAccessText_(item, keys, preferredKey) {
  const value = getStanaviAccessFirstValue_(item, keys);

  if (
    value &&
    typeof value === 'object' &&
    !Array.isArray(value)
  ) {
    return valueOrBlankStanaviWbImport_(
      value[preferredKey] ||
      value.raw_value ||
      value.normalized_value ||
      value.official_text ||
      value.value
    );
  }

  return valueOrBlankStanaviWbImport_(value);
}

function getStanaviAccessNumber_(value) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  if (
    typeof value === 'number' &&
    Number.isFinite(value)
  ) {
    return value;
  }

  if (
    value &&
    typeof value === 'object' &&
    !Array.isArray(value)
  ) {
    value =
      value.numeric_value ||
      value.normalized_value ||
      value.value ||
      value.raw_value ||
      '';
  }

  const normalized = String(value)
    .replace(/[０-９]/g, function(character) {
      return String.fromCharCode(
        character.charCodeAt(0) - 0xFEE0
      );
    })
    .replace(/,/g, '');

  const match = normalized.match(/-?\d+(?:\.\d+)?/);

  return match ? Number(match[0]) : '';
}

function mapStanaviAccessRepresentative_(value) {
  if (value === true) {
    return '代表';
  }

  if (value === false) {
    return '候補';
  }

  const normalized = String(value || '')
    .trim()
    .toLowerCase();

  if (
    normalized === 'true' ||
    normalized.indexOf('代表') !== -1
  ) {
    return '代表';
  }

  if (
    normalized.indexOf('対象外') !== -1
  ) {
    return '対象外';
  }

  return '候補';
}

function mapStanaviAccessConfirmation_(value) {
  const normalized = String(value || '').trim();

  if (
    normalized === '確認済み' ||
    normalized === '確認済' ||
    normalized === '一致'
  ) {
    return '確認済み';
  }

  if (
    normalized === '要再確認' ||
    normalized === '不一致'
  ) {
    return '要再確認';
  }

  if (normalized === '対象外') {
    return '対象外';
  }

  if (normalized === '確認中') {
    return '確認中';
  }

  return '未確認';
}

function getStanaviAccessHumanReview_(item) {
  if (
    item &&
    item.requires_human_review === false
  ) {
    return '不要';
  }

  const status = mapStanaviAccessConfirmation_(
    getStanaviAccessFirstValue_(
      item,
      [
        'confirmation_status',
        'match_status',
        'status'
      ]
    )
  );

  return status === '確認済み' ? '不要' : '必要';
}

/**
 * アクセス保存失敗時に、同じ入力案件IDの追加行を取り消す。
 */
function rollbackStanaviAccessImport_(jobId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    'WB_アクセス',
    'WB_照合',
    'WB_情報根拠',
    'WB_基本',
    'WB_入力案件'
  ];

  sheetNames.forEach(function(sheetName) {
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      return;
    }

    deleteStanaviAccessRowsByJobId_(sheet, jobId);
  });
}

function deleteStanaviAccessRowsByJobId_(sheet, jobId) {
  const headers = getStanaviWbImportHeaders_(sheet);
  const jobColumn = headers.indexOf('入力案件ID') + 1;

  if (!jobColumn) {
    return;
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 4) {
    return;
  }

  const values = sheet
    .getRange(
      4,
      jobColumn,
      lastRow - 3,
      1
    )
    .getDisplayValues();

  for (
    let index = values.length - 1;
    index >= 0;
    index--
  ) {
    if (
      String(values[index][0] || '').trim() ===
      String(jobId || '').trim()
    ) {
      sheet.deleteRow(index + 4);
    }
  }
}

/**
 * 審査ワークベンチからアクセス情報を保存する。
 *
 * rows内で使用できる駅マスター関連キー：
 * - stationRouteRecordId
 * - operatorFormalName
 *
 * stationRouteRecordIdがある場合：
 * - 300でIDの実在を確認
 * - 事業者正式名・路線正式名・駅正式名はマスター値を採用
 *
 * stationRouteRecordIdがない場合：
 * - 現行UIとの互換性のため従来どおり文字列候補を保存
 * - 鉄道事業者正式名は空欄
 */
function saveStanaviReviewWorkbenchAccess_(
  ss,
  recordId,
  inputCaseId,
  rows,
  now
) {
  const sheet = ss.getSheetByName(
    STANAVI_WB_READ_API.SHEETS.ACCESS
  );

  if (!sheet) {
    throw new Error(
      'WB_アクセスシートが見つかりません。'
    );
  }

  const headers =
    getStanaviWbImportHeaders_(sheet);

  const required = [
    'WBアクセスID',
    'WBレコードID',
    '入力案件ID',
    '駅路線レコードID',
    '鉄道事業者正式名',
    '駅名確定候補',
    '路線名確定候補',
    '徒歩分数候補',
    '代表駅候補',
    '表示順',
    '確認状態',
    '作成日時',
    '最終更新日時',
    'レコード状態'
  ];

  required.forEach(function(header) {
    if (headers.indexOf(header) === -1) {
      throw new Error(
        'WB_アクセスに必要な列がありません: ' +
        header
      );
    }
  });

  const width = headers.length;
  const lastRow = sheet.getLastRow();
  const count = Math.max(
    lastRow -
      STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );

  const values = count
    ? sheet
        .getRange(
          STANAVI_WB_READ_API.DATA_START_ROW,
          1,
          count,
          width
        )
        .getValues()
    : [];

  const existing = {};

  values.forEach(function(row, index) {
    const item = {};

    headers.forEach(function(header, column) {
      item[header] = row[column];
    });

    if (
      String(
        item['WBレコードID'] || ''
      ).trim() === recordId
    ) {
      existing[
        String(
          item['WBアクセスID'] || ''
        ).trim()
      ] = {
        row:
          STANAVI_WB_READ_API.DATA_START_ROW +
          index,
        item: item
      };
    }
  });

  let nextRow = Math.max(
    sheet.getLastRow() + 1,
    STANAVI_WB_READ_API.DATA_START_ROW
  );

  let nextIdNumber = Number(
    createStanaviWbImportId_(
      sheet,
      'WBアクセスID',
      'WA'
    ).replace(/^WA/, '')
  );

  const incomingRows = Array.isArray(rows)
    ? rows
    : [];

  incomingRows.forEach(function(raw, index) {
    const accessId =
      normalizeStanaviReviewAccessText_(
        raw.accessId
      );

    const old =
      accessId
        ? existing[accessId]
        : null;

    if (accessId && !old) {
      throw new Error(
        '対象のWBアクセスIDが見つかりません: ' +
        accessId
      );
    }

    const id =
      accessId ||
      (
        'WA' +
        String(nextIdNumber++)
          .padStart(6, '0')
      );

    const walk =
      normalizeStanaviReviewAccessNonNegativeInteger_(
        raw.walkMinutes,
        '徒歩分数'
      );

    const order =
      normalizeStanaviReviewAccessPositiveInteger_(
        raw.displayOrder,
        index + 1
      );

    const representative =
      ['代表', '候補', '対象外'].indexOf(
        String(raw.representative || '')
      ) !== -1
        ? String(raw.representative)
        : '候補';

    const confirmation =
      [
        '確認済み',
        '未確認',
        '確認中',
        '要再確認',
        '対象外'
      ].indexOf(
        String(raw.confirmationState || '')
      ) !== -1
        ? String(raw.confirmationState)
        : '未確認';

    const state =
      String(
        raw.recordState || '有効'
      ) === '無効'
        ? '無効'
        : '有効';

    const stationRouteRecordId =
      normalizeStanaviReviewAccessText_(
        raw.stationRouteRecordId ||
        raw.recordId
      );

    /*
     * 全体保存では、アクセスを編集していない場合も同じ行が送られる。
     * 既存の駅路線ID・駅名・路線名が変わっていなければ保存済みの
     * マスター値を再利用し、300への不要な再照合を行わない。
     * 新規選択または変更されたIDだけを300で実在確認する。
     */
    const masterRecord =
      stationRouteRecordId
        ? canReuseStanaviReviewStationRoute_(
            old,
            stationRouteRecordId,
            raw
          )
          ? buildStanaviReviewStationRouteFromExisting_(
              old.item
            )
          : getStanaviReviewStationRouteById_(
              stationRouteRecordId
            )
        : null;

    const record = old
      ? Object.assign({}, old.item)
      : {};

    Object.assign(record, {
      'WBアクセスID': id,
      'WBレコードID': recordId,
      '入力案件ID': inputCaseId,
      '駅路線レコードID':
        masterRecord
          ? masterRecord.recordId
          : '',
      '鉄道事業者正式名':
        masterRecord
          ? masterRecord.operatorFormalName
          : '',
      '駅名確定候補':
        masterRecord
          ? masterRecord.stationName
          : normalizeStanaviReviewAccessText_(
              raw.stationName
            ),
      '路線名確定候補':
        masterRecord
          ? masterRecord.routeFormalName
          : normalizeStanaviReviewAccessText_(
              raw.routeName
            ),
      '徒歩分数候補': walk,
      '代表駅候補': representative,
      '表示順': order,
      '確認状態': confirmation,
      '人間確認要否':
        confirmation === '確認済み' &&
        Boolean(masterRecord)
          ? '不要'
          : '必要',
      '作成日時':
        old
          ? old.item['作成日時'] || now
          : now,
      '最終更新日時': now,
      'レコード状態': state
    });

    const output = headers.map(function(header) {
      return record[header] === undefined
        ? ''
        : record[header];
    });

    const rowNumber =
      old
        ? old.row
        : nextRow++;

    sheet
      .getRange(
        rowNumber,
        1,
        1,
        width
      )
      .setValues([output]);
  });
}

/**
 * 既存アクセス行の駅路線マスター値をそのまま再利用できるか確認する。
 */
function canReuseStanaviReviewStationRoute_(
  old,
  stationRouteRecordId,
  raw
) {
  if (!old || !old.item) return false;

  const existing = old.item;
  const existingId = normalizeStanaviReviewAccessText_(
    existing['駅路線レコードID']
  );

  if (!existingId || existingId !== stationRouteRecordId) {
    return false;
  }

  const incomingStation = normalizeStanaviReviewAccessText_(
    raw.stationName
  );
  const incomingRoute = normalizeStanaviReviewAccessText_(
    raw.routeName
  );
  const incomingOperator = normalizeStanaviReviewAccessText_(
    raw.operatorFormalName
  );
  const existingStation = normalizeStanaviReviewAccessText_(
    existing['駅名確定候補']
  );
  const existingRoute = normalizeStanaviReviewAccessText_(
    existing['路線名確定候補']
  );
  const existingOperator = normalizeStanaviReviewAccessText_(
    existing['鉄道事業者正式名']
  );

  return (
    incomingStation === existingStation &&
    incomingRoute === existingRoute &&
    (
      !incomingOperator ||
      incomingOperator === existingOperator
    )
  );
}

function buildStanaviReviewStationRouteFromExisting_(
  existing
) {
  return {
    recordId: normalizeStanaviReviewAccessText_(
      existing['駅路線レコードID']
    ),
    operatorFormalName: normalizeStanaviReviewAccessText_(
      existing['鉄道事業者正式名']
    ),
    routeFormalName: normalizeStanaviReviewAccessText_(
      existing['路線名確定候補']
    ),
    stationName: normalizeStanaviReviewAccessText_(
      existing['駅名確定候補']
    )
  };
}

/**
 * 駅路線レコードIDを300で検索し、完全一致の1件を返す。
 * 見つからない・重複の場合は保存を中止する。
 */
function getStanaviReviewStationRouteById_(
  stationRouteRecordId
) {
  if (
    typeof searchStanaviStationRouteCandidates !==
    'function'
  ) {
    throw new Error(
      '300_駅路線照合サービスが読み込まれていません。'
    );
  }

  const id =
    normalizeStanaviReviewAccessText_(
      stationRouteRecordId
    );

  if (!/^SR\d{6}$/.test(id)) {
    throw new Error(
      '駅路線レコードIDの形式が不正です: ' +
      id
    );
  }

  const result =
    searchStanaviStationRouteCandidates({
      query: id,
      limit: 10
    });

  if (!result || result.ok !== true) {
    throw new Error(
      '駅路線レコードIDの検索に失敗しました: ' +
      id
    );
  }

  const candidates =
    Array.isArray(result.candidates)
      ? result.candidates.filter(
          function(candidate) {
            return (
              String(
                candidate.stationRouteRecordId ||
                candidate.recordId ||
                ''
              ).trim() === id
            );
          }
        )
      : [];

  if (candidates.length !== 1) {
    throw new Error(
      '駅路線レコードIDを内部参照マスターで一意に確認できません: ' +
      id +
      ' / 該当 ' +
      candidates.length +
      '件'
    );
  }

  const candidate = candidates[0];

  return {
    recordId: id,
    operatorFormalName:
      normalizeStanaviReviewAccessText_(
        candidate.operatorFormalName ||
        candidate.operatorName
      ),
    routeFormalName:
      normalizeStanaviReviewAccessText_(
        candidate.routeFormalName ||
        candidate.routeName
      ),
    stationName:
      normalizeStanaviReviewAccessText_(
        candidate.stationName
      )
  };
}

function normalizeStanaviReviewAccessText_(
  value
) {
  return value == null
    ? ''
    : String(value).trim();
}

function normalizeStanaviReviewAccessNonNegativeInteger_(
  value,
  label
) {
  const text =
    normalizeStanaviReviewAccessText_(
      value
    )
      .normalize('NFKC')
      .replace(/分/g, '')
      .trim();

  if (text === '') {
    return '';
  }

  const number = Number(text);

  if (
    !Number.isInteger(number) ||
    number < 0
  ) {
    throw new Error(
      label +
      'は0以上の整数で入力してください。'
    );
  }

  return number;
}

function normalizeStanaviReviewAccessPositiveInteger_(
  value,
  fallback
) {
  const number = Number(
    normalizeStanaviReviewAccessText_(
      value
    ).normalize('NFKC')
  );

  return (
    Number.isInteger(number) &&
    number > 0
  )
    ? number
    : fallback;
}
