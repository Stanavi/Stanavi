# Architecture

## Production concept

```text
AI-assisted discovery
        ↓
Validation and safe import
        ↓
Human review workbench
        ↓
Publication candidate database (B)
        ↓
Controlled public database (A)
        ↓
Public search and topping search
```

AI is used to discover and organize candidate information, but information is not published solely by AI. The workbench supports field-level confirmation, evidence review, alerts, tag decisions, and staged publication.

## Review-kit execution path

```text
Public Web App
    ↓
400 router
    ↓
420 public search UI
    ↓ google.script.run
410 fixed demo API
    ↓
48 fictional studios generated in memory
```

The review kit bypasses spreadsheet access for public search. Analytics and inquiry/event persistence are disabled in the demo API.

## Number ranges

| Range | Responsibility |
|---|---|
| `000`–`030` | Shared definitions, common processing, database and workbench foundations |
| `100`–`130` | AI collection, validation, prompts, safe import and update |
| `200`–`266` | Human-review workbench, alerts, field saves and tags |
| `300`–`320` | Station/railway normalization and workbench support |
| `400`–`425` | Public routing, search API, search UI and public information pages |
| `500`–`502` | Management panel and operations integration |
| `900`–`996` | Diagnostics, integration tests, boundary tests and recovery tools |

## Search behavior

The initial search uses three major dimensions:

1. filming purpose;
2. area;
3. budget.

The topping stage uses purpose-related preferences. For each candidate, the API derives individual topping statuses and a weighted match score. The UI distinguishes:

- full matches;
- partial matches;
- conditionally available features;
- explicitly unmatched preferences;
- alternatives found by relaxing area or budget.

Cards with no matching selected topping are not displayed. This preserves breadth without presenting unavailable features as if they were available.

## Operational safeguards represented in the source

- staged publication rather than direct AI publication;
- field-level human confirmation states;
- pre-publication checks and minimum publication count;
- snapshot/recovery and integration-test utilities;
- separation between operational data and public search data;
- explicit consent before optional analytics.

