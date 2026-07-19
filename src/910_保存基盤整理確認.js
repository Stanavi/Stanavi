/**
 * ================================================================
 * 910_保存基盤整理確認.gs
 * スタナビ｜審査ワークベンチ保存基盤 整理確認
 *
 * 実行関数：
 * checkStanaviReviewWorkbenchSaveArchitecture()
 *
 * 注意：
 * - データ変更なし
 * - シート変更なし
 * - 保存実行なし
 * ================================================================
 */

function checkStanaviReviewWorkbenchSaveArchitecture() {

  var result = {
    ok: true,
    checks: [],
    errors: []
  };

  function check_(name, condition) {
    result.checks.push({
      name: name,
      ok: condition
    });

    if (!condition) {
      result.ok = false;
    }
  }

  try {

    check_(
      '保存入口：総合保存関数',
      typeof saveStanaviReviewWorkbenchAll === 'function'
    );

    check_(
      '旧入口：基本保存関数廃止',
      typeof saveStanaviReviewWorkbenchBasic === 'undefined'
    );

    check_(
      '130基本保存',
      typeof saveStanaviReviewWorkbenchBasic_ === 'function'
    );

    check_(
      '150アクセス保存',
      typeof saveStanaviReviewWorkbenchAccess_ === 'function'
    );

    check_(
      '160料金保存',
      typeof saveStanaviReviewWorkbenchPrices_ === 'function'
    );

    check_(
      '170設備保存',
      typeof saveStanaviReviewWorkbenchEquipment_ === 'function'
    );

    check_(
      '180その他保存',
      typeof saveStanaviReviewWorkbenchOther_ === 'function'
    );

    var definitions =
      getStanaviReviewWorkbenchSaveAreaDefinitions_();

    var keys = definitions.map(function(definition) {
      return definition.key;
    });

    [
      'basic',
      'access',
      'price',
      'tag',
      'condition',
      'note'
    ].forEach(function(key) {
      check_(
        'Snapshot対象：' + key,
        keys.indexOf(key) !== -1
      );
    });

    check_(
      '300保存API存在',
      typeof runStanaviReviewWorkbenchSaveTransaction_ === 'function'
    );

    check_(
      'Snapshot取得処理存在',
      typeof captureStanaviReviewWorkbenchSaveSnapshot_ === 'function'
    );

    check_(
      'Snapshot復元処理存在',
      typeof restoreStanaviReviewWorkbenchSaveSnapshot_ === 'function'
    );

  } catch (error) {

    result.ok = false;

    result.errors.push(
      String(error.message || error)
    );

  }

  result.message = result.ok ? 'PASS' : 'FAIL';

  Logger.log(
    JSON.stringify(result, null, 2)
  );

  return result;
}
