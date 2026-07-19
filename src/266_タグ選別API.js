/**
 * ================================================================
 * 266_タグ選別API.gs
 * スタナビ｜タグ選別画面 接続API
 *
 * 役割：
 * - WB_タグ候補を直接読み、未登録語を画面用に集約する
 * - 全角・半角、空白、英字大小、一般的な記号差を重複判定で吸収する
 * - 登録済みタグ・同義語・不採用語を選別対象から除外する
 * - 新規登録、既存タグ統合、不採用を人間の明示操作で保存する
 *
 * 重要：
 * - 候補語そのものは画面・APIのどちらでも書き換えない
 * - 「未登録のまま」は保存しない
 * - 新規・統合後も、案件側の採用状態は「未確認」のまま維持する
 * - 既存DBの列構成は変更しない
 * ================================================================
 */

const STANAVI_TAG_SELECTION_266 = Object.freeze({
  WB_SPREADSHEET_ID: 'REPLACE_WITH_WORKBENCH_SPREADSHEET_ID',
  MASTER_SPREADSHEET_ID: 'REPLACE_WITH_TAG_MASTER_SPREADSHEET_ID',
  WB_TAG_SHEET: 'WB_タグ候補',
  WB_BASIC_SHEET: 'WB_基本',
  WB_EVIDENCE_SHEET: 'WB_情報根拠',
  MASTER_SHEET: '01_タグマスター',
  SYNONYM_SHEET: '02_同義語',
  REJECTED_SHEET: '04_タグ不採用ボックス',
  LEGACY_REJECTED_SHEET: '04_新タグ候補',
  WB_HEADER_ROW: 3,
  WB_DATA_START_ROW: 4,
  MASTER_HEADER_ROW: 5,
  MASTER_DATA_START_ROW: 6,
  MAX_SIMILAR_TAGS: 5,
  CLASSIFICATIONS: [
    '基礎設備',
    '撮影・通信設備',
    '部屋・撮影セット',
    '屋外・建物スペース',
    '固定家具・特徴物',
    '撮影・利用目的',
    'その他'
  ]
});

/** 202_タグ選別画面を開く。 */
function showStanaviTagSelectionPage() {
  const output = HtmlService
    .createHtmlOutputFromFile('202_タグ選別画面')
    .setWidth(1500)
    .setHeight(900);

  SpreadsheetApp.getUi().showModelessDialog(
    output,
    'スタナビ｜タグ選別'
  );
}

/**
 * 202画面の初期表示データ。
 * 読み取り専用。シートへの書き込みは行わない。
 */
function getStanaviTagSelectionPageData() {
  const context = buildStanaviTagSelectionContext266_();

  return {
    ok: true,
    readOnly: true,
    candidates: context.candidates,
    registeredTags: context.registeredTags.map(function(tag) {
      return {
        tagId: tag.tagId,
        name: tag.name,
        classification: tag.classification
      };
    }),
    counts: {
      activeWorkbenchRows: context.activeWorkbenchRows.length,
      unregisteredGroups: context.candidates.length,
      registeredTags: context.registeredTags.length,
      rejectedWords: context.rejectedKeys.size
    },
    classifications: STANAVI_TAG_SELECTION_266.CLASSIFICATIONS.slice(),
    navigationUrls: {
      dictionary: buildStanaviTagMasterUrl266_()
    },
    writesPerformed: false,
    message: 'WBタグ候補から未登録語を読み取り専用で集約しました。'
  };
}

/**
 * 選別処理の保存入口。
 * action: new | merge | reject
 * 「未登録のまま」は画面だけで閉じるため、この関数へ送らない。
 */
function processStanaviTagSelection(payload) {
  const input = payload || {};
  const action = String(input.action || '').trim();
  const candidateKey = normalizeStanaviTagSelectionKey266_(input.candidateKey);

  if (['new', 'merge', 'reject'].indexOf(action) === -1) {
    throw new Error('選別処理が正しくありません。');
  }
  if (!candidateKey) {
    throw new Error('対象の未登録語を確認できません。');
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const context = buildStanaviTagSelectionContext266_();
    const candidate = context.candidates.find(function(item) {
      return item.candidateKey === candidateKey;
    });

    if (!candidate) {
      throw new Error('この候補はすでに処理済みか、現在のWBタグ候補に存在しません。画面を再読み込みしてください。');
    }

    if (action === 'new') {
      return registerNewStanaviTag266_(candidate, input.classification, context);
    }
    if (action === 'merge') {
      return mergeStanaviTagCandidate266_(candidate, input.tagId, context);
    }
    return rejectStanaviTagCandidate266_(candidate, context);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 画面メニュー用。
 * タグ辞書はURLを返し、ワークベンチは既存200の画面を開く。
 * 管理パネルは既存側の正式入口確定後に接続する。
 */
function getStanaviTagSelectionNavigation(target) {
  const destination = String(target || '').trim();

  if (destination === 'dictionary') {
    return {
      ok: true,
      url: buildStanaviTagMasterUrl266_(),
      message: 'タグ辞書を開きます。'
    };
  }

  if (destination === 'workbench') {
    return buildStanaviTagSelectionWebNavigation266_(
      'review',
      '審査ワークベンチを開きます。'
    );
  }

  if (destination === 'control') {
    return buildStanaviTagSelectionWebNavigation266_(
      'control',
      '管理パネルを開きます。'
    );
  }

  return {
    ok: false,
    message: '管理パネルの正式な画面入口を確認後に接続します。'
  };
}

function buildStanaviTagSelectionWebNavigation266_(page, message) {
  if (typeof getStanaviWebAppUrlForNavigation !== 'function') {
    return {
      ok: false,
      message: '500_管理パネル出力.gsのWebアプリURL取得関数を確認できません。'
    };
  }

  const result = getStanaviWebAppUrlForNavigation();
  const baseUrl = typeof result === 'string'
    ? result
    : String((result && result.url) || '');

  if (!baseUrl) {
    return {
      ok: false,
      message: 'WebアプリのURLを取得できませんでした。'
    };
  }

  return {
    ok: true,
    url: baseUrl +
      (baseUrl.indexOf('?') >= 0 ? '&' : '?') +
      'page=' + encodeURIComponent(String(page || '')),
    message: message
  };
}

/**
 * 保存処理の事前確認。
 * 実データへ書かず、新規・統合・不採用で必要な列とIDだけを検証する。
 */
function testStanaviTagSelectionSavePreview266() {
  const context = buildStanaviTagSelectionContext266_();
  const candidate = context.candidates.find(function(item) {
    return item.word === 'キッチンスタジオ';
  }) || context.candidates[0];
  if (!candidate) throw new Error('保存プレビューに使える未登録語がありません。');

  const preview = {
    candidate: candidate.word,
    recordIds: candidate.recordIds,
    candidateRows: candidate.candidateRowNumbers,
    nextTagId: nextStanaviTagSelectionId266_(
      context.masterTable.rows.map(function(row) { return row['タグID']; }),
      'TG',
      5
    ),
    nextCandidateManagementId: nextStanaviTagSelectionId266_(
      context.masterTable.rows.map(function(row) { return row['候補管理ID']; }),
      'TC',
      4
    ),
    mergeTargetExample: candidate.similarTags[0] || null,
    rejectedSheetName: context.rejectedSheet ? context.rejectedSheet.getName() : '',
    writesPerformed: false
  };

  const requiredWorkbenchHeaders = ['候補タグID', '候補標準タグ名', '辞書照合状態', '採用状態', '人間確認要否'];
  const requiredMasterHeaders = ['候補管理ID', 'タグID', '標準タグ名', '内部分類', '状態'];
  const requiredSynonymHeaders = ['同義語ID', '同義語・表記揺れ', '標準タグ名', '状態'];
  const requiredRejectedHeaders = ['候補ID', '取得語', '判定', '代表案件'];

  const checks = [
    buildStanaviTagSelectionCheck266_('WBタグ候補の保存列', requiredWorkbenchHeaders.every(function(header) {
      return context.wbTagTable.headers.indexOf(header) !== -1;
    })),
    buildStanaviTagSelectionCheck266_('タグマスターの新規登録列', requiredMasterHeaders.every(function(header) {
      return context.masterTable.headers.indexOf(header) !== -1;
    })),
    buildStanaviTagSelectionCheck266_('同義語の統合列', requiredSynonymHeaders.every(function(header) {
      return context.synonymTable.headers.indexOf(header) !== -1;
    })),
    buildStanaviTagSelectionCheck266_('不採用ボックスの記録列', requiredRejectedHeaders.every(function(header) {
      return context.rejectedTable.headers.indexOf(header) !== -1;
    })),
    buildStanaviTagSelectionCheck266_('全角半角の重複吸収',
      normalizeStanaviTagSelectionKey266_('Ｗｉ－Ｆｉ') === normalizeStanaviTagSelectionKey266_('wi-fi')),
    buildStanaviTagSelectionCheck266_('空白の重複吸収',
      normalizeStanaviTagSelectionKey266_('キッチン　スタジオ') === normalizeStanaviTagSelectionKey266_('キッチンスタジオ')),
    buildStanaviTagSelectionCheck266_('案件側は未確認のまま', candidate.candidateRowNumbers.every(function(rowNumber) {
      const row = context.activeWorkbenchRows.find(function(item) { return item.__rowNumber === rowNumber; });
      return row && String(row['採用状態'] || '').trim() === '未確認';
    }))
  ];

  const report = {
    ok: checks.every(function(check) { return check.ok; }),
    readOnly: true,
    preview: preview,
    checks: checks,
    failedChecks: checks.filter(function(check) { return !check.ok; }),
    writesPerformed: false
  };
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 既存の照合前タグと04_新タグ候補を、直接読込した26候補と比較する。
 * 削除・改名の前に必ず実行する読み取り専用監査。
 */
function testStanaviTagSelectionMigrationAudit266() {
  const context = buildStanaviTagSelectionContext266_();
  const candidateKeys = new Set(context.candidates.map(function(item) { return item.candidateKey; }));

  const pendingMaster = context.masterTable.rows.filter(function(row) {
    return String(row['状態'] || '').trim() === '照合前';
  }).map(function(row) {
    const name = String(row['標準タグ名'] || '').trim();
    return {
      candidateManagementId: String(row['候補管理ID'] || '').trim(),
      tagId: String(row['タグID'] || '').trim(),
      name: name,
      coveredByWorkbench: candidateKeys.has(normalizeStanaviTagSelectionKey266_(name))
    };
  });

  const legacyRows = context.rejectedTable.rows.filter(function(row) {
    return String(row['取得語'] || '').trim() && String(row['判定'] || '').trim() !== '不採用';
  }).map(function(row) {
    const word = String(row['取得語'] || '').trim();
    return {
      candidateId: String(row['候補ID'] || '').trim(),
      word: word,
      coveredByWorkbench: candidateKeys.has(normalizeStanaviTagSelectionKey266_(word))
    };
  });

  const missingPending = pendingMaster.filter(function(row) { return !row.coveredByWorkbench; });
  const missingLegacy = legacyRows.filter(function(row) { return !row.coveredByWorkbench; });
  const report = {
    ok: missingPending.length === 0 && missingLegacy.length === 0,
    readOnly: true,
    directWorkbenchCandidateGroups: context.candidates.length,
    pendingMasterCount: pendingMaster.length,
    pendingMasterCoveredCount: pendingMaster.length - missingPending.length,
    pendingMasterMissing: missingPending,
    legacyCandidateCount: legacyRows.length,
    legacyCandidateCoveredCount: legacyRows.length - missingLegacy.length,
    legacyCandidateMissing: missingLegacy,
    rejectedCount: context.rejectedKeys.size,
    writesPerformed: false,
    message: '照合前タグと旧新タグ候補を、WBタグ候補の直接読込結果と比較しました。'
  };
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/** 読み取り専用の接続確認。266内に固定し、別テスト番号を増やさない。 */
function testStanaviTagSelectionReadOnly266() {
  const result = getStanaviTagSelectionPageData();
  const sample = result.candidates.slice(0, 5).map(function(item) {
    return {
      word: item.word,
      count: item.count,
      studioName: item.studioName,
      url: item.url,
      similarTags: item.similarTags.map(function(tag) {
        return tag.tagId + ' ' + tag.name;
      })
    };
  });

  const report = {
    ok: true,
    readOnly: true,
    counts: result.counts,
    sample: sample,
    classifications: result.classifications,
    writesPerformed: false,
    checks: [
      buildStanaviTagSelectionCheck266_('未登録語が1件以上', result.counts.unregisteredGroups > 0),
      buildStanaviTagSelectionCheck266_('登録済みタグが1件以上', result.counts.registeredTags > 0),
      buildStanaviTagSelectionCheck266_('候補語が変更されていない', result.candidates.every(function(item) {
        return item.word && item.originalWords.indexOf(item.word) !== -1;
      })),
      buildStanaviTagSelectionCheck266_('候補キー重複なし', !hasStanaviTagSelectionDuplicates266_(result.candidates.map(function(item) {
        return item.candidateKey;
      })))
    ]
  };

  report.failedChecks = report.checks.filter(function(check) { return !check.ok; });
  report.ok = report.failedChecks.length === 0;
  console.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * 旧04シートを不採用ボックスへ改名する管理関数。
 * 読み取りテスト完了後に、人が明示実行するまで呼ばない。
 */
function renameStanaviTagRejectedSheet266() {
  return prepareStanaviTagRejectedSheet266();
}

/**
 * 04の旧候補がすべてWBタグ候補から再表示できる場合だけ、
 * 未確認行を空にして不採用ボックスへ改名する。
 * すでに不採用の行がある場合は、その行だけを残す。
 */
function prepareStanaviTagRejectedSheet266() {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const context = buildStanaviTagSelectionContext266_();
    const sheet = context.rejectedSheet;
    if (!sheet) throw new Error('04_新タグ候補が見つかりません。');

    const candidateKeys = new Set(context.candidates.map(function(item) { return item.candidateKey; }));
    const nonRejectedRows = context.rejectedTable.rows.filter(function(row) {
      return String(row['取得語'] || '').trim() && String(row['判定'] || '').trim() !== '不採用';
    });
    const missing = nonRejectedRows.filter(function(row) {
      return !candidateKeys.has(normalizeStanaviTagSelectionKey266_(row['取得語']));
    });
    if (missing.length) {
      throw new Error('WBタグ候補から再表示できない旧候補があるため、不採用ボックスへ変更しません：' +
        missing.map(function(row) { return String(row['取得語'] || '').trim(); }).join('、'));
    }

    const rejectedRows = context.rejectedTable.rows.filter(function(row) {
      return String(row['取得語'] || '').trim() && String(row['判定'] || '').trim() === '不採用';
    });
    const headers = context.rejectedTable.headers;
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    if (lastRow >= STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW) {
      sheet.getRange(
        STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW,
        1,
        lastRow - STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW + 1,
        lastColumn
      ).clearContent();
    }

    if (rejectedRows.length) {
      const values = rejectedRows.map(function(row) {
        return buildStanaviTagSelectionAppendRow266_(headers, row);
      });
      sheet.getRange(
        STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW,
        1,
        values.length,
        headers.length
      ).setValues(values);
    }

    if (sheet.getName() !== STANAVI_TAG_SELECTION_266.REJECTED_SHEET) {
      sheet.setName(STANAVI_TAG_SELECTION_266.REJECTED_SHEET);
    }
    sheet.getRange('A1').setValue('スタナビ｜タグ不採用ボックス');
    sheet.getRange('A2').setValue('タグ選別画面で不採用にした言葉だけを、再表示防止のため記録します。');

    return {
      ok: true,
      sheetName: sheet.getName(),
      clearedOldCandidateRows: nonRejectedRows.length,
      preservedRejectedRows: rejectedRows.length,
      writesPerformed: true,
      message: '旧候補' + nonRejectedRows.length + '件をWBタグ候補から再表示できることを確認し、不採用ボックスへ変更しました。'
    };
  } finally {
    lock.releaseLock();
  }
}

/** 旧名称との互換用。実処理はprepareStanaviTagRejectedSheet266で行う。 */
function renameStanaviTagRejectedSheet266Legacy_() {
  const masterSs = SpreadsheetApp.openById(STANAVI_TAG_SELECTION_266.MASTER_SPREADSHEET_ID);
  const current = masterSs.getSheetByName(STANAVI_TAG_SELECTION_266.REJECTED_SHEET);
  if (current) {
    return { ok: true, renamed: false, sheetName: current.getName(), message: '不採用ボックスはすでに存在します。' };
  }

  const legacy = masterSs.getSheetByName(STANAVI_TAG_SELECTION_266.LEGACY_REJECTED_SHEET);
  if (!legacy) {
    throw new Error('04_新タグ候補が見つかりません。');
  }

  legacy.setName(STANAVI_TAG_SELECTION_266.REJECTED_SHEET);
  return {
    ok: true,
    renamed: true,
    sheetName: STANAVI_TAG_SELECTION_266.REJECTED_SHEET,
    message: '04_新タグ候補を04_タグ不採用ボックスへ改名しました。'
  };
}

function buildStanaviTagSelectionContext266_() {
  const wbSs = SpreadsheetApp.openById(STANAVI_TAG_SELECTION_266.WB_SPREADSHEET_ID);
  const masterSs = SpreadsheetApp.openById(STANAVI_TAG_SELECTION_266.MASTER_SPREADSHEET_ID);

  const wbTagSheet = requireStanaviTagSelectionSheet266_(wbSs, STANAVI_TAG_SELECTION_266.WB_TAG_SHEET);
  const wbBasicSheet = requireStanaviTagSelectionSheet266_(wbSs, STANAVI_TAG_SELECTION_266.WB_BASIC_SHEET);
  const wbEvidenceSheet = requireStanaviTagSelectionSheet266_(wbSs, STANAVI_TAG_SELECTION_266.WB_EVIDENCE_SHEET);
  const masterSheet = requireStanaviTagSelectionSheet266_(masterSs, STANAVI_TAG_SELECTION_266.MASTER_SHEET);
  const synonymSheet = requireStanaviTagSelectionSheet266_(masterSs, STANAVI_TAG_SELECTION_266.SYNONYM_SHEET);
  const rejectedSheet = masterSs.getSheetByName(STANAVI_TAG_SELECTION_266.REJECTED_SHEET) ||
    masterSs.getSheetByName(STANAVI_TAG_SELECTION_266.LEGACY_REJECTED_SHEET);

  const wbTagTable = readStanaviTagSelectionTable266_(
    wbTagSheet,
    STANAVI_TAG_SELECTION_266.WB_HEADER_ROW,
    STANAVI_TAG_SELECTION_266.WB_DATA_START_ROW
  );
  const wbBasicTable = readStanaviTagSelectionTable266_(
    wbBasicSheet,
    STANAVI_TAG_SELECTION_266.WB_HEADER_ROW,
    STANAVI_TAG_SELECTION_266.WB_DATA_START_ROW
  );
  const evidenceTable = readStanaviTagSelectionTable266_(
    wbEvidenceSheet,
    STANAVI_TAG_SELECTION_266.WB_HEADER_ROW,
    STANAVI_TAG_SELECTION_266.WB_DATA_START_ROW
  );
  const masterTable = readStanaviTagSelectionTable266_(
    masterSheet,
    STANAVI_TAG_SELECTION_266.MASTER_HEADER_ROW,
    STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW
  );
  const synonymTable = readStanaviTagSelectionTable266_(
    synonymSheet,
    STANAVI_TAG_SELECTION_266.MASTER_HEADER_ROW,
    STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW
  );
  const rejectedTable = rejectedSheet
    ? readStanaviTagSelectionTable266_(
        rejectedSheet,
        STANAVI_TAG_SELECTION_266.MASTER_HEADER_ROW,
        STANAVI_TAG_SELECTION_266.MASTER_DATA_START_ROW
      )
    : { headers: [], rows: [] };

  const registeredTags = masterTable.rows.filter(function(row) {
    return String(row['状態'] || '').trim() === '登録済み' &&
      String(row['タグID'] || '').trim() &&
      String(row['標準タグ名'] || '').trim();
  }).map(function(row) {
    return {
      tagId: String(row['タグID']).trim(),
      name: String(row['標準タグ名']).trim(),
      classification: String(row['内部分類'] || '').trim(),
      key: normalizeStanaviTagSelectionKey266_(row['標準タグ名'])
    };
  });

  const registeredById = new Map();
  const registeredByName = new Map();
  registeredTags.forEach(function(tag) {
    registeredById.set(tag.tagId, tag);
    registeredByName.set(tag.key, tag);
  });

  const standardNameToTag = new Map();
  registeredTags.forEach(function(tag) {
    standardNameToTag.set(normalizeStanaviTagSelectionKey266_(tag.name), tag);
  });

  const synonymKeys = new Map();
  synonymTable.rows.forEach(function(row) {
    if (String(row['状態'] || '').trim() !== '有効') return;
    const synonym = String(row['同義語・表記揺れ'] || '').trim();
    const standardName = String(row['標準タグ名'] || '').trim();
    const tag = standardNameToTag.get(normalizeStanaviTagSelectionKey266_(standardName));
    if (synonym && tag) synonymKeys.set(normalizeStanaviTagSelectionKey266_(synonym), tag);
  });

  const rejectedKeys = new Set();
  rejectedTable.rows.forEach(function(row) {
    if (String(row['判定'] || '').trim() !== '不採用') return;
    const word = String(row['取得語'] || '').trim();
    if (word) rejectedKeys.add(normalizeStanaviTagSelectionKey266_(word));
  });

  const basicByRecordId = buildStanaviTagSelectionBasicMap266_(wbBasicTable.rows);
  const evidenceByRecordId = buildStanaviTagSelectionEvidenceMap266_(evidenceTable.rows);
  const activeWorkbenchRows = wbTagTable.rows.filter(function(row) {
    return String(row['レコード状態'] || '').trim() === '有効' &&
      String(row['WBタグ候補ID'] || '').trim() &&
      String(row['WBレコードID'] || '').trim();
  });

  const groups = new Map();
  activeWorkbenchRows.forEach(function(row) {
    const linkedTagId = String(row['候補タグID'] || '').trim();
    const matchState = String(row['辞書照合状態'] || '').trim();
    if (linkedTagId && registeredById.has(linkedTagId)) return;
    if (matchState === '一致' || matchState === '同義語一致') return;

    const rawWord = firstStanaviTagSelectionValue266_(row, [
      'AI取得語',
      '正規化候補語',
      '候補標準タグ名'
    ]);
    const key = normalizeStanaviTagSelectionKey266_(rawWord);
    if (!key || rejectedKeys.has(key) || registeredByName.has(key) || synonymKeys.has(key)) return;

    if (!groups.has(key)) {
      groups.set(key, {
        candidateKey: key,
        word: rawWord,
        originalWords: [],
        recordIds: [],
        candidateRowNumbers: [],
        officialBases: [],
        reasons: []
      });
    }

    const group = groups.get(key);
    pushStanaviTagSelectionUnique266_(group.originalWords, String(row['AI取得語'] || rawWord).trim());
    pushStanaviTagSelectionUnique266_(group.recordIds, String(row['WBレコードID'] || '').trim());
    pushStanaviTagSelectionUnique266_(group.candidateRowNumbers, Number(row.__rowNumber));
    pushStanaviTagSelectionUnique266_(group.officialBases, String(row['公式根拠'] || '').trim());
    pushStanaviTagSelectionUnique266_(group.reasons, String(row['候補理由'] || '').trim());
  });

  const candidates = Array.from(groups.values()).map(function(group) {
    const recordId = group.recordIds[0] || '';
    const basic = basicByRecordId.get(recordId) || {};
    const evidence = evidenceByRecordId.get(recordId) || {};
    const studioName = basic.studioName || evidence.studioName || '名称未確認';
    const url = basic.primaryUrl || evidence.url || '';

    return {
      candidateKey: group.candidateKey,
      word: group.word,
      count: group.recordIds.length,
      studioName: studioName,
      recordIds: group.recordIds.slice(),
      candidateRowNumbers: group.candidateRowNumbers.slice(),
      url: url,
      originalExpression: group.officialBases.length
        ? group.officialBases.slice(0, 4).join(' / ')
        : group.originalWords.join(' / '),
      originalWords: group.originalWords.slice(),
      officialBasis: group.reasons.filter(function(value, index, array) {
        return value && array.indexOf(value) === index;
      }).slice(0, 4).join(' / '),
      similarTags: findSimilarStanaviRegisteredTags266_(group.word, registeredTags)
    };
  }).sort(function(a, b) {
    return b.count - a.count || a.word.localeCompare(b.word, 'ja');
  });

  return {
    wbSs: wbSs,
    masterSs: masterSs,
    wbTagSheet: wbTagSheet,
    masterSheet: masterSheet,
    synonymSheet: synonymSheet,
    rejectedSheet: rejectedSheet,
    wbTagTable: wbTagTable,
    masterTable: masterTable,
    synonymTable: synonymTable,
    rejectedTable: rejectedTable,
    registeredTags: registeredTags,
    registeredById: registeredById,
    registeredByName: registeredByName,
    synonymKeys: synonymKeys,
    rejectedKeys: rejectedKeys,
    activeWorkbenchRows: activeWorkbenchRows,
    basicByRecordId: basicByRecordId,
    candidates: candidates
  };
}

function registerNewStanaviTag266_(candidate, classificationValue, context) {
  const classification = String(classificationValue || '').trim();
  if (STANAVI_TAG_SELECTION_266.CLASSIFICATIONS.indexOf(classification) === -1) {
    throw new Error('新規登録する分類を選択してください。');
  }

  const exactExisting = context.registeredByName.get(candidate.candidateKey);
  if (exactExisting) {
    throw new Error('同じ言葉の登録済みタグがあります。新規ではなく統合を選んでください：' + exactExisting.tagId);
  }

  const tagId = nextStanaviTagSelectionId266_(
    context.masterTable.rows.map(function(row) { return row['タグID']; }),
    'TG',
    5
  );
  const candidateManagementId = nextStanaviTagSelectionId266_(
    context.masterTable.rows.map(function(row) { return row['候補管理ID']; }),
    'TC',
    4
  );
  const today = formatStanaviTagSelectionDate266_(new Date());
  const examples = candidate.recordIds.slice(0, 3).map(function(recordId) {
    const basic = context.basicByRecordId.get(recordId) || {};
    return recordId + (basic.studioName ? ' ' + basic.studioName : '');
  }).join(' / ');

  const row = buildStanaviTagSelectionAppendRow266_(context.masterTable.headers, {
    '候補管理ID': candidateManagementId,
    'タグID': tagId,
    '標準タグ名': candidate.word,
    '内部分類': classification,
    '状態': '登録済み',
    '70件該当数': candidate.count,
    '該当案件例': examples,
    'AI収集対象': '可',
    '検索利用': '可',
    'カード表示': '未決定',
    '自動生成元': 'WB_タグ候補',
    '備考': 'タグ選別画面で人間が新規登録',
    '最終更新日': today,
    '重複確認': '重複なし'
  });

  const appendRowNumber = context.masterSheet.getLastRow() + 1;
  context.masterSheet.getRange(appendRowNumber, 1, 1, row.length).setValues([row]);

  try {
    updateStanaviWorkbenchCandidateLinks266_(
      context.wbTagSheet,
      context.wbTagTable.headers,
      candidate.candidateRowNumbers,
      tagId,
      candidate.word,
      '一致'
    );
  } catch (error) {
    context.masterSheet.deleteRow(appendRowNumber);
    throw error;
  }

  return {
    ok: true,
    action: 'new',
    tagId: tagId,
    standardTagName: candidate.word,
    linkedRows: candidate.candidateRowNumbers.length,
    writesPerformed: true,
    message: '「' + candidate.word + '」を' + tagId + 'として登録し、過去候補へ接続しました。案件側は未確認のままです。'
  };
}

function mergeStanaviTagCandidate266_(candidate, tagIdValue, context) {
  const tagId = String(tagIdValue || '').trim();
  const target = context.registeredById.get(tagId);
  if (!target) throw new Error('統合先の登録済みタグを確認できません。');

  const synonymKey = normalizeStanaviTagSelectionKey266_(candidate.word);
  const existingSynonym = context.synonymKeys.get(synonymKey);
  if (existingSynonym && existingSynonym.tagId !== tagId) {
    throw new Error('この言葉は別の登録済みタグの同義語です：' + existingSynonym.tagId);
  }

  let synonymRowNumber = 0;
  if (!existingSynonym && synonymKey !== target.key) {
    const synonymId = nextStanaviTagSelectionId266_(
      context.synonymTable.rows.map(function(row) { return row['同義語ID']; }),
      'SY',
      4
    );
    const row = buildStanaviTagSelectionAppendRow266_(context.synonymTable.headers, {
      '同義語ID': synonymId,
      '同義語・表記揺れ': candidate.word,
      '標準タグ名': target.name,
      '種別': '同義語',
      '状態': '有効',
      '備考': 'タグ選別画面で人間が統合',
      '重複確認': '重複なし'
    });
    synonymRowNumber = context.synonymSheet.getLastRow() + 1;
    context.synonymSheet.getRange(synonymRowNumber, 1, 1, row.length).setValues([row]);
  }

  try {
    updateStanaviWorkbenchCandidateLinks266_(
      context.wbTagSheet,
      context.wbTagTable.headers,
      candidate.candidateRowNumbers,
      target.tagId,
      target.name,
      synonymKey === target.key ? '一致' : '同義語一致'
    );
  } catch (error) {
    if (synonymRowNumber) context.synonymSheet.deleteRow(synonymRowNumber);
    throw error;
  }

  return {
    ok: true,
    action: 'merge',
    tagId: target.tagId,
    standardTagName: target.name,
    linkedRows: candidate.candidateRowNumbers.length,
    writesPerformed: true,
    message: '「' + candidate.word + '」を' + target.tagId + '「' + target.name + '」へ統合しました。案件側は未確認のままです。'
  };
}

function rejectStanaviTagCandidate266_(candidate, context) {
  const sheet = context.rejectedSheet;
  if (!sheet) {
    throw new Error('不採用ボックスが見つかりません。266_タグ選別API.gsのrenameStanaviTagRejectedSheet266を先に確認してください。');
  }

  const existing = context.rejectedTable.rows.find(function(row) {
    return String(row['判定'] || '').trim() === '不採用' &&
      normalizeStanaviTagSelectionKey266_(row['取得語']) === candidate.candidateKey;
  });
  if (existing) {
    return { ok: true, action: 'reject', writesPerformed: false, message: 'この言葉はすでに不採用ボックスにあります。' };
  }

  const candidateId = nextStanaviTagSelectionId266_(
    context.rejectedTable.rows.map(function(row) { return row['候補ID']; }),
    'NC',
    4
  );
  const representative = candidate.recordIds.slice(0, 3).map(function(recordId) {
    const basic = context.basicByRecordId.get(recordId) || {};
    return recordId + (basic.studioName ? ' ' + basic.studioName : '');
  }).join(' / ');
  const row = buildStanaviTagSelectionAppendRow266_(context.rejectedTable.headers, {
    '候補ID': candidateId,
    '取得語': candidate.word,
    '出現案件数': candidate.count,
    '取得元': 'WB_タグ候補',
    '公式根拠': candidate.officialBasis,
    '判定': '不採用',
    '統合先標準タグ': '',
    '代表案件': representative,
    '備考': 'タグ選別画面で不採用。再表示防止用。',
    '最終更新日': formatStanaviTagSelectionDate266_(new Date())
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  return {
    ok: true,
    action: 'reject',
    writesPerformed: true,
    message: '「' + candidate.word + '」を不採用ボックスへ記録しました。次回から選別画面に表示しません。'
  };
}

function updateStanaviWorkbenchCandidateLinks266_(sheet, headers, rowNumbers, tagId, standardName, matchState) {
  const tagIdColumn = headers.indexOf('候補タグID') + 1;
  const nameColumn = headers.indexOf('候補標準タグ名') + 1;
  const stateColumn = headers.indexOf('辞書照合状態') + 1;
  const updatedAtColumn = headers.indexOf('最終更新日時') + 1;

  if (!tagIdColumn || !nameColumn || !stateColumn) {
    throw new Error('WB_タグ候補の接続列を確認できません。');
  }

  const columns = [tagIdColumn, nameColumn, stateColumn];
  if (updatedAtColumn) columns.push(updatedAtColumn);
  const snapshots = rowNumbers.map(function(rowNumber) {
    return {
      rowNumber: rowNumber,
      values: columns.map(function(columnNumber) {
        return sheet.getRange(rowNumber, columnNumber).getValue();
      })
    };
  });

  try {
    const now = new Date();
    rowNumbers.forEach(function(rowNumber) {
      sheet.getRange(rowNumber, tagIdColumn).setValue(tagId);
      sheet.getRange(rowNumber, nameColumn).setValue(standardName);
      sheet.getRange(rowNumber, stateColumn).setValue(matchState);
      if (updatedAtColumn) sheet.getRange(rowNumber, updatedAtColumn).setValue(now);
    });
  } catch (error) {
    snapshots.forEach(function(snapshot) {
      columns.forEach(function(columnNumber, index) {
        sheet.getRange(snapshot.rowNumber, columnNumber).setValue(snapshot.values[index]);
      });
    });
    throw error;
  }
}

function buildStanaviTagSelectionBasicMap266_(rows) {
  const map = new Map();
  rows.forEach(function(row) {
    if (String(row['レコード状態'] || '').trim() !== '有効') return;
    const recordId = String(row['WBレコードID'] || '').trim();
    if (!recordId) return;
    map.set(recordId, {
      studioName: firstStanaviTagSelectionValue266_(row, [
        'スタジオ名公式表記',
        'スタジオ名取得値',
        'スタジオ名正規化候補'
      ]),
      primaryUrl: firstStanaviTagSelectionValue266_(row, [
        '主取得元URL',
        '公式URL正規化候補',
        '公式URL取得値'
      ])
    });
  });
  return map;
}

function buildStanaviTagSelectionEvidenceMap266_(rows) {
  const candidates = new Map();
  rows.forEach(function(row) {
    if (String(row['レコード状態'] || '').trim() !== '有効') return;
    const recordId = String(row['WBレコードID'] || '').trim();
    const url = firstStanaviTagSelectionValue266_(row, ['正規化URL', '情報源URL']);
    if (!recordId || !url) return;
    const official = String(row['公式区分'] || '').trim() === '公式';
    const type = String(row['情報源区分'] || '').trim();
    const order = Number(row['表示順'] || 9999);
    const score = (official ? 100 : 0) +
      (type === '公式スタジオページ' ? 30 : 0) +
      (type === '公式アクセスページ' ? 20 : 0) +
      Math.max(0, 10 - order);
    const item = {
      url: url,
      studioName: String(row['対象スタジオ名'] || '').trim(),
      score: score
    };
    if (!candidates.has(recordId) || candidates.get(recordId).score < score) {
      candidates.set(recordId, item);
    }
  });
  return candidates;
}

function findSimilarStanaviRegisteredTags266_(word, registeredTags) {
  return registeredTags.map(function(tag) {
    return {
      tagId: tag.tagId,
      name: tag.name,
      classification: tag.classification,
      score: scoreStanaviTagSimilarity266_(word, tag.name)
    };
  }).filter(function(tag) {
    return tag.score >= 32;
  }).sort(function(a, b) {
    return b.score - a.score || a.tagId.localeCompare(b.tagId);
  }).slice(0, STANAVI_TAG_SELECTION_266.MAX_SIMILAR_TAGS);
}

function scoreStanaviTagSimilarity266_(leftValue, rightValue) {
  const left = normalizeStanaviTagSelectionKey266_(leftValue);
  const right = normalizeStanaviTagSelectionKey266_(rightValue);
  if (!left || !right) return 0;
  if (left === right) return 100;
  if (left.indexOf(right) !== -1 || right.indexOf(left) !== -1) {
    const ratio = Math.min(left.length, right.length) / Math.max(left.length, right.length);
    return Math.round(72 + ratio * 22);
  }

  const leftPairs = buildStanaviTagBigrams266_(left);
  const rightPairs = buildStanaviTagBigrams266_(right);
  if (!leftPairs.length || !rightPairs.length) return 0;
  let overlap = 0;
  const pool = rightPairs.slice();
  leftPairs.forEach(function(pair) {
    const index = pool.indexOf(pair);
    if (index !== -1) {
      overlap += 1;
      pool.splice(index, 1);
    }
  });
  return Math.round((2 * overlap / (leftPairs.length + rightPairs.length)) * 100);
}

function buildStanaviTagBigrams266_(value) {
  if (value.length < 2) return [value];
  const pairs = [];
  for (let index = 0; index < value.length - 1; index += 1) {
    pairs.push(value.slice(index, index + 2));
  }
  return pairs;
}

function normalizeStanaviTagSelectionKey266_(value) {
  let text = String(value == null ? '' : value).trim();
  if (!text) return '';
  if (typeof text.normalize === 'function') text = text.normalize('NFKC');
  return text
    .toLowerCase()
    .replace(/[\s\u3000]+/g, '')
    .replace(/[・･.,，．_\-‐‑‒–—―ー/／\\()（）「」『』【】\[\]{}｛｝:：;；+＋]/g, '');
}

function readStanaviTagSelectionTable266_(sheet, headerRow, dataStartRow) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1 || lastRow < headerRow) return { headers: [], rows: [] };

  const headers = sheet.getRange(headerRow, 1, 1, lastColumn).getDisplayValues()[0].map(function(value) {
    return String(value || '').trim();
  });
  if (lastRow < dataStartRow) return { headers: headers, rows: [] };

  const values = sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastColumn).getValues();
  const rows = values.map(function(row, index) {
    const object = { __rowNumber: dataStartRow + index };
    headers.forEach(function(header, columnIndex) {
      if (header) object[header] = row[columnIndex];
    });
    return object;
  }).filter(function(row) {
    return headers.some(function(header) { return header && String(row[header] || '').trim(); });
  });

  return { headers: headers, rows: rows };
}

function requireStanaviTagSelectionSheet266_(spreadsheet, sheetName) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) throw new Error('シート「' + sheetName + '」が見つかりません。');
  return sheet;
}

function buildStanaviTagSelectionAppendRow266_(headers, valuesByHeader) {
  return headers.map(function(header) {
    return Object.prototype.hasOwnProperty.call(valuesByHeader, header)
      ? valuesByHeader[header]
      : '';
  });
}

function firstStanaviTagSelectionValue266_(row, headers) {
  for (let index = 0; index < headers.length; index += 1) {
    const value = String(row[headers[index]] == null ? '' : row[headers[index]]).trim();
    if (value) return value;
  }
  return '';
}

function pushStanaviTagSelectionUnique266_(array, value) {
  if (value === '' || value == null) return;
  if (array.indexOf(value) === -1) array.push(value);
}

function nextStanaviTagSelectionId266_(values, prefix, digits) {
  let max = 0;
  values.forEach(function(value) {
    const text = String(value || '').trim();
    const match = text.match(new RegExp('^' + prefix + '(\\d+)$'));
    if (match) max = Math.max(max, Number(match[1]));
  });
  return prefix + String(max + 1).padStart(digits, '0');
}

function formatStanaviTagSelectionDate266_(date) {
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone() || 'Asia/Tokyo',
    'yyyy/MM/dd'
  );
}

function buildStanaviTagMasterUrl266_() {
  return 'https://docs.google.com/spreadsheets/d/' +
    STANAVI_TAG_SELECTION_266.MASTER_SPREADSHEET_ID +
    '/edit#gid=958948029';
}

function buildStanaviTagSelectionCheck266_(name, ok) {
  return { name: name, ok: Boolean(ok) };
}

function hasStanaviTagSelectionDuplicates266_(values) {
  const seen = new Set();
  return values.some(function(value) {
    if (seen.has(value)) return true;
    seen.add(value);
    return false;
  });
}
