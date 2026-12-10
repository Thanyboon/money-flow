# MONEY FLOW v1.8.0 — Enhanced Bill Foundation

This package is based on MONEY FLOW v1.7.2 and preserves the existing Google Sheets table names and records.

## Included in this package
- Enhanced bill editor with service charge percentage, additional fixed amount, percentage/fixed discounts.
- Fee allocation selector (proportional or equal) and manual currency conversion rate.
- Per-line payer selection (select payer before adding each line).
- Extended Apps Script schema for bill fee/currency/payer fields. Existing `Bills` and `BillItems` headers are extended by appending missing columns; existing rows are not cleared.
- Existing group/member data and existing bill data remain in the same sheets.

## Important deployment status
This is **not yet a production-certified release**. The editor and schema extension have been syntax-checked, but the following requested functions are not complete/verified in this package: full multi-payer settlement ledger, net-debt optimization and admin confirmation flow, PromptPay EMV QR generation and member PromptPay storage, proportional per-person liability editor, and live Apps Script/Google Sheets integration tests.

Do not replace the live GitHub Pages app or deploy this backend as the production version until those items are implemented and tested. No database initialization or sheet reset is required or included.

## Apps Script schema update
The `Code.gs` file is based on the Apps Script source supplied in this conversation. It extends the existing `Bills` and `BillItems` schemas. The existing `ensureBillColumns_()` and `ensureBillItemColumns_()` functions append missing headers during `bootstrap_()`; they do not overwrite existing rows.

## Checks performed
- Front-end inline JavaScript syntax check with Node.js: passed.
- Apps Script source syntax check: pending Apps Script runtime validation.
- Live Sheets/API tests: not performed.
