# ClientHunter AI v1 (Sanitized Public Release)

A **zero-auto-send** B2B prospecting and CRM automation system built on **Google Sheets, Google Apps Script, Node.js, and the Gmail API**.

> **Privacy & Safety Note:** This public release contains **only** the code, OAuth manifest, regression test suite, and a 100% synthetic sample CSV. All real prospect data and personal drafts have been excluded.

## Architecture & Files
- `Code.gs` — Hardened Google Apps Script (tab setup, duplicate prevention, exact-email unsubscribe suppression, draft-only Gmail generation, sent sync, direction-aware reply tracking).
- `prospect_hunter.js` — Discovery and 0–100 lead scoring engine.
- `test_clienthunter_audit.js` — Regression test suite covering 8 critical CRM safety rules.
- `appsscript.json` — Least-privilege Google OAuth manifest.
- `sample_leads.csv` — Synthetic example rows showing the expected CRM schema.

## Core Safeguards
- **Zero Auto-Send:** Every outbound email stays in Gmail **Drafts** for human review.
- **Exact-Email Suppression:** Unsubscribes suppress only that contact without accidentally blocking sibling contacts at the same company.
- **Idempotent Reply Tracking:** Keyed by `Thread_ID` and `ScriptProperties`, ignoring owner outgoing messages.

## Run Tests Locally
```bash
node test_clienthunter_audit.js
```
