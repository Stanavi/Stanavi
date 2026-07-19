# STANAVI — Safe Review Kit

STANAVI is a Japanese filming-studio discovery and guidance service. It helps users narrow down studios in three steps—purpose, area, and budget—and then refine the results with optional “topping” preferences such as natural light, sound recording, blackout capability, white cyclorama, or bathtub availability.

This repository is a **safe review kit** prepared for contest and portfolio evaluation. It contains the current Google Apps Script source structure while keeping the runnable public demo isolated from production data.

## What reviewers can experience

- Search by filming purpose, area, and budget.
- Compare studio cards with purpose-appropriate still or movie pricing.
- Add up to 24 purpose-related topping conditions.
- See exact matches, partial matches, and clearly labelled unmatched conditions.
- Receive expanded alternatives when the original area or budget is too restrictive.
- Review a workflow that combines AI-assisted collection with human verification before publication.

The public demo uses 48 fictional studios generated in code. It does not read or modify the production spreadsheets.

## Recommended review order

1. Open the separately supplied Web App URL and try the search flow.
2. Read [`docs/REVIEW_GUIDE.md`](docs/REVIEW_GUIDE.md).
3. Start with these public-search files:
   - `src/400_Webアプリルーター.js`
   - `src/410_公開検索API.js`
   - `src/420_公開検索画面.html`
4. Continue with the collection, human-review, publishing, and management layers described in [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md).

## Repository layout

```text
src/                Current Apps Script source (55 files)
appsscript.json      Apps Script manifest
docs/                Architecture, review guide, and security notes
```

Apps Script server files are exported as `.js`; they correspond to `.gs` files in the Apps Script editor.

## Safety of this review kit

- Production, workbench, tag-master, and station-master spreadsheet IDs are replaced with descriptive placeholders.
- No API key, OpenAI API key, service-account secret, private key, password, or authentication token is included.
- No personal email address is hard-coded.
- The demo search API uses fixed fictional data and disables analytics/event recording.
- Source files outside the public-search route are included for code review, but production-only connections cannot work without separately supplied IDs and configuration.

See [`docs/SECURITY.md`](docs/SECURITY.md) before reusing or deploying this source.
The exact review-copy adjustments are listed in [`docs/SANITIZATION.md`](docs/SANITIZATION.md).

## Current review limitations

- The user interface is primarily Japanese.
- Studio names, addresses, prices, and features in the demo are fictional.
- The demo is intended for product-flow evaluation, not real reservations.
- Production integrations and operational data are intentionally unavailable.

---

## 日本語概要

このリポジトリは、スタナビのコンテスト・ポートフォリオ審査向け安全版です。公開デモはコード内で生成する架空の48スタジオだけを使用し、本番スプレッドシートには接続しません。

利用目的・エリア・料金による初期検索に加え、自然光、同録、遮光、白ホリ、バスタブなどのこだわり条件をトッピングできます。完全一致だけでなく部分一致や条件を広げた候補も、どの条件が一致したかを示して案内します。

AI収集、人による審査、段階的な公開管理、公開検索までのコード構成は審査用に残し、実IDと秘密情報だけを除去しています。

