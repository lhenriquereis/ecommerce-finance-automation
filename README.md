# E-commerce Finance Automation

A lightweight cash-flow management web application built with **Google Apps Script, Google Sheets and vanilla JavaScript**. Designed for small e-commerce operations that need a single source of truth for marketplace withdrawals and expenses without additional infrastructure costs.

[![Tests](https://github.com/lhenriquereis/ecommerce-finance-automation/actions/workflows/tests.yml/badge.svg)](https://github.com/lhenriquereis/ecommerce-finance-automation/actions/workflows/tests.yml)

## Business problem

Manual monthly aggregation makes it difficult to track incoming cash, expenses and partner contributions. This project replaces repeated manual calculations with transaction-level records, automated reporting and a responsive web dashboard while keeping the spreadsheet usable as an independent input channel.

## Features

- Monthly and annual cash-flow views, including multiple years and previous-month comparisons.
- Three column chart modes: withdrawals, expenses, and a side-by-side comparison.
- Create, edit and delete app-created transactions, with stable IDs, locking and optimistic conflict checks.
- Read direct spreadsheet entries; edit those entries in Sheets.
- Separate archived monthly balances from new individual withdrawals, preventing historical double-counting.
- Email allowlist checked server-side, input validation and configurable spreadsheet ID.
- Portuguese-language UI, Brazilian real formatting and integer-cent calculations.

## Architecture

```mermaid
flowchart LR
    A[Web dashboard] <--> B[Apps Script service]
    B <--> C[Google Sheets: expenses and withdrawals]
    D[Historical monthly balances] --> B
    C --> E[Monthly and annual spreadsheet summaries]
    D --> E
```

## Try the offline demo

Open [`demo/index.html`](demo/index.html) in a browser after cloning/downloading the repository. It contains **synthetic data only**, uses an in-memory adapter, supports demonstration transactions and resets on reload. No Google account, API key, server or paid subscription is required. The demo adapter is not a security or production integration test.

## Repository structure

| Path | Purpose |
| --- | --- |
| `app/Code.gs` | Apps Script backend and access control |
| `app/Index.html` | Responsive dashboard and transaction interface |
| `app/appsscript.json` | Example Apps Script runtime and OAuth scopes |
| `demo/index.html` | Standalone synthetic-data demonstration |
| `samples/` | Fictional CSV inputs and JSON fixture |
| `tests/` | Node.js unit and contract tests |
| `.github/workflows/tests.yml` | Automated test workflow |

## Deploy with Google Apps Script

1. Create a **new, dedicated** Google spreadsheet; use Brazil locale and a consistent timezone (UTC or America/Sao_Paulo). Do not point this public template at a production ledger.
2. Import the three semicolon-delimited UTF-8 CSV files from `samples/` as separate sheets named exactly `Gastos`, `Saques`, `Faturamento`. Enable conversion of text to dates and numbers. Verify that date cells are actual dates and value cells are numeric. Keep columns A:E and N:T in transaction sheets and D:F in the archive as provided. Alternatively create the same headers and enter your own data. Hide technical columns F:T as desired.
3. Create a standalone Apps Script project and paste `app/Code.gs` and `app/Index.html` into `Code.gs` and `Index.html`. Optionally use the supplied manifest. Set the script timezone to America/Sao_Paulo.
4. Under Project Settings → Script properties, set `SPREADSHEET_ID` to your own spreadsheet ID and `ALLOWED_EMAILS` to your own comma-separated authorized Google addresses. Keep these out of Git. Keep spreadsheet sharing restricted to the intended editors.
5. Deploy as a web app, execute as the user accessing the app, and require a Google account. Each authorized user must have appropriate spreadsheet access and authorize required scopes. Never deploy anonymous access to a financial ledger. Test both permitted and denied accounts and mobile access before production use.

The backend validates sheet headers and loads archived balances from `Faturamento!D:F`. The public sample includes source tabs; optional spreadsheet summaries can be built with `SUMIFS` over date ranges (see `samples/README.md`). The web dashboard calculates its summaries directly from the sources. No production spreadsheet, deployment URL, real partner names, financial records or credentials are included.

## Tests

Requires Node.js 22 or newer; no dependencies to install.

```bash
npm test
```

Tests run locally and in GitHub Actions. The production Google OAuth/mobile flow must be validated separately; marketplace APIs are not integrated.

## Financial interpretation and limitations

This is **provisional cash flow**, not recognized revenue, net profit or an accounting ledger. Inventory purchases are recorded as cash outflows rather than cost of goods sold. Historical withdrawals may be monthly aggregates; recipients may be unknown. Do not subtract marketplace advertising costs again if already deducted from the wallet. The app does not calculate partner debts or profit distributions. Direct spreadsheet edits do not acquire Apps Script's lock, so coordinate concurrent edits. Automated marketplace imports, direct-sheet entry ID assignment and full mobile authentication validation are future work. Google quotas and service limits apply.

## Portfolio context

An independent, anonymized demonstration inspired by operational finance automation for e-commerce. All included figures and identities are fictional. No claim of measured savings or production security certification is made.
