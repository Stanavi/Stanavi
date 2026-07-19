/**
 * ================================================================
 * 250_ワークベンチ設備保存.gs
 * スタナビ｜審査ワークベンチ設備保存
 *
 * 論理責務：設備12項目の正規化と保存
 * 物理保存先：WB_基本の設備確定候補列
 * 呼出元：200_審査ワークベンチ出力.gs
 * ================================================================
 */
function saveStanaviReviewWorkbenchEquipment_(
  basicSheet,
  recordId,
  equipment
) {
  const input = equipment || {};
  const updates = {
    '自然光確定候補': normalizeStanaviReviewEquipment_(input.naturalLight),
    '白ホリ確定候補': normalizeStanaviReviewEquipment_(input.whiteHori),
    '遮光確定候補': normalizeStanaviReviewEquipment_(input.blackout),
    '同録確定候補': normalizeStanaviReviewEquipment_(input.soundRecording),
    'Wi-Fi確定候補': normalizeStanaviReviewEquipment_(input.wifi),
    'メイクルーム確定候補': normalizeStanaviReviewEquipment_(input.makeupRoom),
    '控室確定候補': normalizeStanaviReviewEquipment_(input.waitingRoom),
    'キッチン確定候補': normalizeStanaviReviewEquipment_(input.kitchen),
    'シャワー確定候補': normalizeStanaviReviewEquipment_(input.shower),
    'バスタブ確定候補': normalizeStanaviReviewEquipment_(input.bathtub),
    '駐車場確定候補': normalizeStanaviReviewEquipment_(input.parking),
    'エレベーター確定候補': normalizeStanaviReviewEquipment_(input.elevator)
  };

  updateStanaviReviewBasicFieldsOnly_(
    basicSheet,
    recordId,
    updates
  );
}

function normalizeStanaviReviewEquipment_(value) {
  const normalized = String(
    value == null ? '' : value
  ).trim();

  return [
    'あり',
    'なし',
    '条件付き',
    '未確認'
  ].indexOf(normalized) !== -1
    ? normalized
    : '未確認';
}
