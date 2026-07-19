# Reviewer Guide

## Fast product walkthrough

The separately supplied Web App URL is the safest and fastest way to review the product experience. No Google account or production data is required.

Suggested scenarios:

1. Select **ムービー・映像** to see purpose-appropriate movie prices and initial candidates.
2. Add **同録** and **遮光** to compare full and partial topping matches.
3. Combine a narrow area or budget with several toppings to see expanded alternatives and the conditions that were relaxed.
4. Try a topping that no studio has. Cards with zero matching toppings remain hidden, avoiding misleading recommendations.

## Code walkthrough

### Public experience

- `400_Webアプリルーター.js` — restricts the review deployment to the public search page.
- `410_公開検索API.js` — generates fictional demo studios and implements initial/topping search behavior.
- `420_公開検索画面.html` — responsive search UI, cards, topping chips, consent UI, and result states.
- `425_公開案内・法務・お問い合わせ画面.html` — public information/legal/contact page implementation retained for architecture review.

### AI-assisted collection

- `100`–`130` — JSON validation, collection import, safe update handling, prompt generation, and storage.

### Human review workbench

- `200`–`266` — unified read/save APIs, workbench UI, field-level confirmation, alerts, access/pricing/equipment/conditions, and tag selection.

### Publishing and operations

- `300`–`320` — station and railway normalization.
- `500`–`502` — management panel and integrated operations API.
- `900`–`996` — diagnostics, boundary tests, integration tests, and recovery/reset tools.

## Design intent

STANAVI does not treat every optional preference as a strict filter. Initial search respects the user's three major conditions. Topping search then favors studios matching more selected preferences, shows matched/unmatched status, and can present clearly labelled expanded alternatives. This keeps the result set useful without implying that a studio has features it does not have.

## Notes for source review

- Files retain their operational numbering because the number ranges express system ownership and processing order.
- Real spreadsheet identifiers are replaced with `REPLACE_WITH_...` placeholders.
- The public demo path is self-contained; administrative code is present to demonstrate the broader system design.

