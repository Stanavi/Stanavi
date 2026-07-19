/**
 * スタナビ｜ワークベンチ共通定義
 *
 * 同一GASプロジェクト内の他のWBファイルと接続して使用します。
 * このファイル単独ではなく、100～190の一式で使用してください。
 */

/**
 * ================================================================
 * スタナビ｜未公開データ共通保管庫 v1
 * 追加先：60_Database.gs の末尾
 *
 * 今回の範囲：
 * - WB_入力案件
 * - WB_基本
 * - WB_情報根拠
 * - WB_照合
 * の4シートを新規作成・整形する。
 *
 * 既存シート、既存データ、旧ワークベンチには触れない。
 * JSON取込・保存APIは次工程で追加する。
 * ================================================================
 */

const STANAVI_WB = Object.freeze({
  HEADER_TITLE: 'スタナビ未公開データ保管庫',
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  NAVY: '#0B1F3A',
  HEADER_BG: '#E8EEF5',
  SUB_BG: '#F8FAFC',
  BORDER: '#C9D6E3',
  TEXT: '#1F2937',
  MUTED: '#52627A',

  SHEETS: Object.freeze({
    JOB: 'WB_入力案件',
    BASIC: 'WB_基本',
    SOURCE: 'WB_情報根拠',
    MATCH: 'WB_照合'
  })
});

/**
 * ================================================================
 * スタナビ｜AI返却JSON 共通保存API v1
 * 追加先：60_Database.gs の末尾
 *
 * 前提：
 * - WB_入力案件
 * - WB_基本
 * - WB_情報根拠
 * - WB_照合
 * が setupStanaviWorkbenchRepository() で作成済み
 *
 * 今回の範囲：
 * - AI返却JSONの解析
 * - 必須構造の検証
 * - ID発行
 * - 4シートへの保存
 * - 失敗時の今回追加行の取消
 *
 * 旧「詳細結果」「審査管理」「正本DB」には書き込まない。
 * ================================================================
 */

const STANAVI_WB_IMPORT = Object.freeze({
  SCHEMA_VERSION: 'STANAVI_COLLECTION_1.0',
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  SHEETS: Object.freeze({
    JOB: 'WB_入力案件',
    BASIC: 'WB_基本',
    SOURCE: 'WB_情報根拠',
    MATCH: 'WB_照合'
  }),
  PREFIXES: Object.freeze({
    JOB: 'IN',
    RECORD: 'WR',
    SOURCE: 'WS',
    MATCH: 'WC'
  })
});

/**
 * ================================================================
 * スタナビ｜ワークベンチ保管庫 新DB対応拡張 v1
 * 追加先：60_Database.gs の末尾
 *
 * 実行関数：
 *   setupStanaviWorkbenchRepositoryExpansion()
 *
 * 確認関数：
 *   checkStanaviWorkbenchRepositoryExpansion()
 *
 * 方針：
 * - 既存4シートと既存データを削除しない
 * - 既存列の順番を変更しない
 * - WB_基本 / WB_照合の不足列は末尾へ追加する
 * - 新規5シートだけを追加する
 * - 正本DB、旧詳細結果、旧審査管理には書き込まない
 * ================================================================
 */

const STANAVI_WB_EXPANSION = Object.freeze({
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  MIN_DATA_ROWS: 50,
  NAVY: '#0B1F3A',
  HEADER_BG: '#E8EEF5',
  SUB_BG: '#F8FAFC',
  BORDER: '#C9D6E3',
  TEXT: '#1F2937',
  MUTED: '#52627A',

  SHEETS: Object.freeze({
    BASIC: 'WB_基本',
    MATCH: 'WB_照合',
    ACCESS: 'WB_アクセス',
    PRICE: 'WB_料金',
    TAG: 'WB_タグ候補',
    CONDITION: 'WB_利用条件',
    NOTE: 'WB_補足注意'
  })
});

/**
 * ================================================================
 * スタナビ｜ワークベンチ保管庫 統合読込API v1
 * 追加先：60_Database.gs の末尾
 *
 * 主な関数：
 *   getStanaviWorkbenchRepositorySummary()
 *   getStanaviWorkbenchRepositoryRecord(indexOrRecordId)
 *
 * 実機確認関数：
 *   testStanaviWorkbenchRepositoryRead()
 *
 * 方針：
 * - HTMLはまだ変更しない
 * - 読込専用（シートへ書き込まない）
 * - WB_基本の表示順を基準に前後移動できる
 * - WBレコードIDで関連7領域をまとめる
 * - Dateを含め、google.script.runで返せる値へ変換する
 * ================================================================
 */

const STANAVI_WB_READ_API = Object.freeze({
  HEADER_ROW: 3,
  DATA_START_ROW: 4,
  TIMEZONE: 'Asia/Tokyo',

  SHEETS: Object.freeze({
    BASIC: 'WB_基本',
    ACCESS: 'WB_アクセス',
    PRICE: 'WB_料金',
    TAG: 'WB_タグ候補',
    CONDITION: 'WB_利用条件',
    NOTE: 'WB_補足注意',
    SOURCE: 'WB_情報根拠',
    MATCH: 'WB_照合'
  }),

  RECORD_ID_HEADER: 'WBレコードID',
  INPUT_CASE_ID_HEADER: '入力案件ID',
  RECORD_STATE_HEADER: 'レコード状態',

  ACTIVE_STATES: Object.freeze([
    '',
    '有効',
    '未確認',
    '確認中',
    '要確認',
    '作業中'
  ])
});

/**
 * ================================================================
 * スタナビ｜駅・路線内部参照マスター 共通定義 v1
 *
 * 対象：
 * - 外部正本「駅路線データ」
 * - スタナビ内部参照シート「M_駅路線参照」
 *
 * 方針：
 * - 外部正本は読み取り専用
 * - スタナビから外部正本へ書き込まない
 * - 内部参照マスターは同期処理だけで更新する
 * - 同期失敗時は既存の正常版を維持する
 * - 145は内部参照マスターのみを検索・照合する
 * ================================================================
 */

const STANAVI_STATION_ROUTE_REFERENCE = Object.freeze({
  VERSION: '1.0',

  TIMEZONE: 'Asia/Tokyo',

  SOURCE_SPREADSHEET_ID:
    'REPLACE_WITH_STATION_MASTER_SPREADSHEET_ID',

  SOURCE_SHEET_NAME: '駅路線データ',

  REFERENCE_SHEET_NAME: 'M_駅路線参照',

  TEMP_SHEET_NAME: 'M_駅路線参照_TMP',

  HEADER_ROW: 3,

  DATA_START_ROW: 4,

  TITLE: 'スタナビ｜駅・路線内部参照マスター',

  NOTE:
    '外部正本から同期した参照専用データ｜直接編集禁止｜修正は外部正本で実施',

  PROTECTION_DESCRIPTION:
    'スタナビ｜駅・路線内部参照マスター｜同期処理のみ更新',

  EXPECTED_ACTIVE_ROWS: 726,

  EXPECTED_MUNICIPALITIES: 23,

  RECORD_ID_PATTERN: '^SR\\d{6}$',

  SOURCE_REQUIRED_HEADERS: Object.freeze([
    '駅路線レコードID',
    '都道府県',
    '市区町村',
    '鉄道事業者名',
    '路線名',
    '駅名',
    '駅名正規化候補',
    '公式根拠URL',
    '公式根拠ページ名',
    '確認状態',
    '確認日',
    '備考',
    'レコード状態'
  ]),

  REFERENCE_HEADERS: Object.freeze([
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
    '確認日',
    '同期日時',
    'レコード状態'
  ]),

  SOURCE_CONFIRMED_STATUS: '確認済み',

  SOURCE_ACTIVE_STATE: '有効',

  NAVY: '#0B1F3A',

  HEADER_BG: '#E8EEF5',

  SUB_BG: '#F8FAFC',

  BORDER: '#C9D6E3',

  TEXT: '#1F2937',

  MUTED: '#52627A',

  OPERATOR_DISPLAY_NAMES: Object.freeze({
    '東日本旅客鉄道株式会社': 'JR',
    '東海旅客鉄道株式会社': 'JR',
    '東京地下鉄株式会社': '東京メトロ',
    '東京都交通局': '都営地下鉄',
    '京王電鉄株式会社': '京王',
    '小田急電鉄株式会社': '小田急',
    '東急電鉄株式会社': '東急',
    '西武鉄道株式会社': '西武',
    '東武鉄道株式会社': '東武',
    '京成電鉄株式会社': '京成',
    '京浜急行電鉄株式会社': '京急',
    '東京モノレール株式会社': '東京モノレール',
    '東京臨海高速鉄道株式会社': 'りんかい線',
    '首都圏新都市鉄道株式会社': 'つくばエクスプレス',
    '北総鉄道株式会社': '北総',
    '埼玉高速鉄道株式会社': '埼玉高速鉄道',
    '株式会社ゆりかもめ': 'ゆりかもめ'
  })
});
