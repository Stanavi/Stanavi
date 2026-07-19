# Review-copy Adjustments

This document records the differences between the retrieved Apps Script snapshot and this private review package.

## Identifier replacement

Real spreadsheet IDs were replaced in the following files:

- `000_システム共通定義.js`
- `265_タグ候補選択・タグマスター参照API.js`
- `266_タグ選別API.js`
- `941_タグマスター・WB候補接続読取テスト.js`
- `994_旧テストレコード安全削除.js`

Only identifier string values were changed. The surrounding processing structure is retained for code review.

## Apps Script namespace cleanup

Apps Script loads server files into one global namespace. Two duplicate names in the retrieved snapshot were isolated in the review copy:

- The legacy adapter in `300_駅路線照合サービス.js` received an internal legacy name. The current workbench endpoint remains owned by `320_審査ワークベンチ駅路線候補API.js`.
- The private text-normalization helper in `310_駅路線マスター同期管理.js` received a module-specific name, and its internal references were updated.

These changes do not affect the fixed public demo route or demo search behavior.

## Current filename normalization

The project was renumbered during development, while several header comments, dependency notes, and diagnostic labels still named earlier file numbers. In this review copy those human-readable references were normalized to the current 55-file naming scheme.

Legacy function names and fixture markers used by existing tests were retained where changing them could affect compatibility. No application logic was changed by this documentation cleanup.

## Excluded local metadata

- `.clasp.json` is not included.
- Local OAuth credentials are not included.
- Script properties are not exported into this repository.
