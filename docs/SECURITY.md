# Security Notes

## Removed from this repository

The review package intentionally excludes or replaces:

- spreadsheet IDs for the production/workbench, tag master, and station master;
- `.clasp.json` and local OAuth configuration;
- script properties and deployment-specific secrets;
- API keys, OpenAI API keys, service-account credentials, private keys, passwords, and tokens;
- personal notification email addresses.

Placeholders use names such as:

```text
REPLACE_WITH_WORKBENCH_SPREADSHEET_ID
REPLACE_WITH_TAG_MASTER_SPREADSHEET_ID
REPLACE_WITH_STATION_MASTER_SPREADSHEET_ID
```

## Deployment warning

This repository is prepared for private code review. Do not deploy the complete source as a production system without:

1. creating isolated spreadsheets and access controls;
2. setting configuration through an approved secret-management process;
3. reviewing every callable Apps Script function;
4. limiting Web App access appropriately;
5. re-running secret scanning and authorization review.

The supplied public demo should remain isolated from production data. The fixed demo API is the intended execution path for contest review.

## Reporting

For the private review period, security findings should be reported to the repository owner through the contest's designated communication channel. Do not include credentials or personal information in an issue.

