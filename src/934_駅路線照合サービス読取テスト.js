/**
 * ================================================================
 * 934_駅路線照合サービス読取テスト.gs
 *
 * 読み取り専用。
 * M_駅路線参照、WB_アクセスともに変更しない。
 * ================================================================
 */
function testStanaviStationRouteLookupReadOnly() {
  assertStanaviStationRouteTest_(
    typeof searchStanaviStationRouteCandidates === 'function',
    '300共通検索関数'
  );
  assertStanaviStationRouteTest_(
    typeof searchStanaviReviewStationRouteCandidates === 'function',
    '300画面検索関数'
  );

  const rows = readStanaviStationRouteMasterRows_();
  assertStanaviStationRouteTest_(rows.length > 0, '内部参照マスター行');

  const activeById = {};
  rows.forEach(function(row) {
    if (
      String(row['確認状態'] || '').trim() === '確認済み' &&
      String(row['レコード状態'] || '').trim() === '有効'
    ) {
      activeById[String(row['駅路線レコードID'] || '').trim()] = row;
    }
  });

  const byId = searchStanaviStationRouteCandidates({
    query: 'SR000001',
    limit: 10
  });
  assertStanaviStationRouteTest_(byId.ok === true, 'SR ID検索ok');
  assertStanaviStationRouteTest_(
    byId.candidates.length === 1 &&
    byId.candidates[0].stationRouteRecordId === 'SR000001',
    'SR000001完全一致'
  );

  const byName = searchStanaviReviewStationRouteCandidates({
    query: '広尾駅 東京メトロ日比谷線',
    municipality: '渋谷区',
    limit: 20
  });
  assertStanaviStationRouteTest_(byName.ok === true, '駅路線名検索ok');
  assertStanaviStationRouteTest_(
    byName.candidates.some(function(candidate) {
      return candidate.stationRouteRecordId === 'SR000128';
    }),
    '区境を越える広尾駅・日比谷線候補'
  );

  const limited = searchStanaviStationRouteCandidates({
    query: '大手町',
    municipality: '千代田区',
    limit: 2
  });
  assertStanaviStationRouteTest_(
    limited.candidates.length > 0 &&
    limited.candidates.length <= 2,
    '検索上限'
  );

  const blank = searchStanaviStationRouteCandidates({query: ''});
  assertStanaviStationRouteTest_(
    blank.ok === true && blank.candidates.length === 0,
    '空検索'
  );

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const accessSheet = ss.getSheetByName('WB_アクセス');
  if (!accessSheet) throw new Error('WB_アクセスが見つかりません。');
  const headers = getStanaviWbImportHeaders_(accessSheet);
  const lastRow = accessSheet.getLastRow();
  const count = Math.max(
    lastRow - STANAVI_WB_READ_API.DATA_START_ROW + 1,
    0
  );
  const values = count
    ? accessSheet.getRange(
        STANAVI_WB_READ_API.DATA_START_ROW,
        1,
        count,
        headers.length
      ).getDisplayValues()
    : [];

  let linkedRows = 0;
  const mismatches = [];

  values.forEach(function(row) {
    const item = {};
    headers.forEach(function(header, index) {
      item[header] = row[index];
    });

    const id = String(item['駅路線レコードID'] || '').trim();
    if (!id) return;
    linkedRows += 1;

    const master = activeById[id];
    if (!master) {
      mismatches.push(id + ': マスターに確認済み・有効行がありません。');
      return;
    }

    const comparisons = [
      ['駅名', item['駅名確定候補'], master['駅名']],
      ['路線名', item['路線名確定候補'], master['路線正式名']],
      ['事業者', item['鉄道事業者正式名'], master['鉄道事業者正式名']]
    ];

    comparisons.forEach(function(comparison) {
      if (
        String(comparison[1] || '').trim() !==
        String(comparison[2] || '').trim()
      ) {
        mismatches.push(
          id + ' ' + comparison[0] + ': WB=' +
          comparison[1] + ' / master=' + comparison[2]
        );
      }
    });
  });

  assertStanaviStationRouteTest_(linkedRows > 0, '既存駅路線接続行');
  if (mismatches.length) {
    throw new Error(
      '既存アクセスと駅路線マスターの不一致:\n' +
      mismatches.join('\n')
    );
  }

  const output = {
    ok: true,
    readOnly: true,
    testCount: 10 + linkedRows,
    masterRowCount: rows.length,
    activeMasterCount: Object.keys(activeById).length,
    existingLinkedRows: linkedRows,
    existingMatchedRows: linkedRows,
    sampleId: byId.candidates[0],
    sampleSearch: byName.candidates.filter(function(candidate) {
      return candidate.stationRouteRecordId === 'SR000128';
    })[0],
    message: '300駅路線検索と既存アクセスの完全一致を読み取り専用で確認しました。'
  };

  console.log(JSON.stringify(output, null, 2));
  return output;
}

function assertStanaviStationRouteTest_(condition, label) {
  if (!condition) {
    throw new Error('駅路線照合テスト失敗: ' + label);
  }
}
