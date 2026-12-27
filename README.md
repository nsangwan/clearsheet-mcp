# ClearSheet MCP

ClearSheet checks JSON spreadsheets and produces Excel workbooks with cached formula values, standalone SVG charts and a printable HTML report. The target origin is `https://clearsheet.pistacks.com`.

## Cline

Follow the [Cline installation guide](llms-install.md) to connect over Streamable HTTP and verify a two-row workbook for free. No local build or npm install is required. [Marketplace icon (400×400 PNG)](https://clearsheet.pistacks.com/icon-400.png)

## Claude Code, Codex, and Cursor plugins

Install ClearSheet directly from this repository as a native plugin:

```sh
# Claude Code
claude plugin marketplace add nsangwan/clearsheet-mcp
claude plugin install clearsheet@clearsheet

# Codex
codex plugin marketplace add nsangwan/clearsheet-mcp
codex plugin add clearsheet@clearsheet
```

Or connect any Streamable HTTP MCP client directly to `https://clearsheet.pistacks.com/mcp` (Cursor plugin manifests are included under `.cursor-plugin/` and `plugins/clearsheet/`).

## Local development

Use Node 22 with `PATH="/usr/local/bin:$PATH"` on the PiStack Mac.

```sh
npm ci
npm run types
npm run typecheck
npm test
npm run build
npm run dev -- --local --port 5108
```

The build runs Wrangler in dry-run mode. Local preview uses local SQLite state. Polar validation still calls the live Polar API when you submit a license. Automated tests mock Polar and exercise the Worker and Durable Object through the Cloudflare Vitest plugin.

## Try the sample

Open [ClearSheet](https://clearsheet.pistacks.com/) and click **Verify sample workbook · Free** to check the [sample spec](public/sample.json). The initial preview is static. Verification and compilation of unchanged built-in samples are free. A successful custom workbook compile costs one credit.

```sh
curl -sS http://localhost:5108/api/v1/verify \
  -H 'Content-Type: application/json' --data-binary @public/sample.json
curl -sS http://localhost:5108/api/v1/compile \
  -H 'Content-Type: application/json' --data-binary @public/sample.json > result.json
node -e 'const r=require("./result.json"); if(!r.ok)throw Error(JSON.stringify(r.verification));require("fs").writeFileSync("Revenue.xlsx",Buffer.from(r.xlsxBase64,"base64"))'
```

## Workbook input

```json
{
  "asOf": "2026-12-15",
  "sheets": [
    {
      "name": "Summary",
      "header": true,
      "autoFilter": true,
      "columnWidths": [20, 16],
      "rows": [["Region", "Sales"], ["East", 30], ["West", 40]],
      "cells": {"B4": {"formula": "SUM(B2:B3)", "format": "currency", "bold": true}}
    }
  ],
  "assertions": [
    {"label": "Reconciles", "cell": "Summary!B4", "equals": 70, "tolerance": 0.01},
    {"label": "Positive", "formula": "Summary!B4>0"}
  ],
  "charts": [{"type": "bar", "range": "Summary!A1:B3", "title": "Regional sales"}],
  "report": true
}
```

Rows begin at A1. Sparse cells may supplement rows without overlapping them. Use numbers, booleans, strings, null, or a cell object with either `value` or `formula`. Strings beginning with `=` are formulas. Wrap untrusted text in `{"value":"=literal"}` to preserve it as text. Display formats are `currency` ($), `eur` (€), `gbp` (£), `aud` (A$), `percent`, `number` and `date`. Dates use Excel serial values.

The parser accepts Excel A1 syntax, absolute and mixed references, quoted cross-sheet references, rectangular ranges, comparisons, arithmetic, unary signs, percent and concatenation. The supported functions are SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTIF, SUMIF, SUMIFS, IF, IFERROR, AND, OR, NOT, ROUND, ROUNDUP, ROUNDDOWN, ABS, INT, MOD, NPV, IRR, PMT, VLOOKUP, INDEX, MATCH, CONCAT, LEFT, RIGHT, LEN, TEXT and TODAY.

Verification covers this evaluator and your supplied assertions. It cannot establish that business assumptions are correct. Use explicit boolean assertions for invariants. The engine uses finite JavaScript numbers, case-insensitive comparisons and US formatting. Use equally sized criteria and sum ranges. Approximate lookups assume sorted data. TEXT supports common numeric masks such as `$#,##0.00` and `0.0%`, plus yyyy-mm-dd, mm/dd/yyyy and dd/mm/yyyy for modern dates. IRR uses Newton iteration and can return #NUM! on nonconvergence. Arrays, external links, macros, named ranges and full-column references are outside the supported syntax. Blank in-bounds references are valid. Missing sheets and addresses outside A1:XFD1048576 produce #REF!. TODAY uses the current UTC day unless asOf is pinned. Excel may recalculate volatile formulas when the workbook opens.

Requests are capped at 512,000 bytes, 32 sheets, 10,000 populated cell entries, 150,000 expanded references, 1,024 tokens per expression, 100 assertions, 8 charts and 8 MB of XLSX. Each chart accepts up to 40 categories and 6 series. Range charts use the first row for series names and first column for category labels. Types include bar, line, stacked_bar and kpi_cards.

## HTTP contract

POST JSON with Content-Type application/json. Successful responses include `ok: true`. Verification failures return HTTP 200 with `ok: false`, errors or failed assertions and zero charge. Malformed specs return 400. Insufficient credits return 402 without a workbook.

| Route | Behavior |
| --- | --- |
| POST /api/v1/verify | Free. Returns evaluated values by Sheet!Cell and verification including dependency graph counts. |
| POST /api/v1/compile | Same input. Returns verification, creditsCharged, creditsRemaining, xlsxBase64, chartsSvg and optional htmlReport. Check verification.checksumSha256 against decoded bytes. |
| POST /api/v1/chart | Free. Send `{"type":"line","labels":["Jan","Feb"],"series":[{"name":"Orders","values":[2,5]}]}` or `{"chart":{"type":"bar","range":"Summary!A1:B3"},"sheets":[...]}`. Returns svg. |
| GET /api/v1/credits/balance | Returns creditsRemaining. |
| POST /api/v1/credits/recover | With a private workspace key, send `{"orderId":"<Polar order UUID>","email":"<checkout email>"}`. This claims the pack. A repeat in that workspace adds zero. Unknown, revoked, mismatched and other-workspace receipts return the same error. |
| POST /api/v1/credits/redeem | Requires a workspace key. Send `{"licenseKey":"CS5H-…"}` or a CS2K license. A repeat in the same workspace adds zero. A different workspace receives 409. |
| POST /mcp | Stateless Streamable HTTP with JSON responses. Notifications receive 202. GET returns 405. |
| GET /.well-known/mcp.json | Remote details, tool metadata and input schemas. The registry record is available at /server.json. |

Connect the client to `https://clearsheet.pistacks.com/mcp`. See [the ClawHub skill](clawhub/SKILL.md) for the four operations. Cline can also call `verify_workbook_spec` as an alias for `verify_spreadsheet_formulas`. Tool results are serialized JSON in the first text content item. Use a client able to handle the base64 output size.

## Credits and operations

Generate a high-entropy private workspace key, or copy the one generated by the web app. Use `Authorization: Bearer <workspace-key>` or `X-Client-Key` on every request to share the balance. Anonymous callers use the Cloudflare connecting IP and may share a balance behind NAT. Save the private key securely before redeeming a pack. Browser storage is local and losing the key loses access to the balance.

New identities start with zero credits. Built-in samples and previews are free. Each custom audit report download requires a workspace bearer key and costs one credit. A successful compile spends one credit after all output has been generated. Compiles are billable on each invocation, so avoid automatic retries after ambiguous network failures. The single global SQLite ledger atomically prevents negative balances and duplicate license grants. It stores identity and license digests, balances and paid order identifiers. Workbook contents are processed in memory. Caller-generated identities can be rotated, so configure edge rate limits for public use, especially compile and redemption.

Polar CS5H grants 500 non-expiring credits for $10 and CS2K grants 2,000 for $29. These are one-time packs. Set `POLAR_WEBHOOK_SECRET` as a Worker secret. Select Polar API version `2026-10` for the webhook endpoint to match license validation. Subscribe `/api/webhooks/polar` to `order.paid`, `order.refunded`, `benefit_grant.created`, `benefit_grant.updated` and `benefit_grant.revoked`. Optionally set `POLAR_CS5H_BENEFIT_ID` and `POLAR_CS2K_BENEFIT_ID` for additional license checks.

Only a signed payment for a configured product funds an order. License redemption requires Polar validation and a signed grant linking the license to the order. Receipt recovery uses a digest of the order UUID and email. Either path binds the same pack to one workspace. Free and legacy balances are consumed first. A refund (including partial) or license benefit revocation permanently cancels that order's unused credits.

For historical orders, reconcile legacy pooled balances manually before replaying missing events. Previously recorded orders require replay of payment and grant for unused license redemption. Receipt recovery is disabled for these orders because old license claims were stored separately. Refunds cannot automatically attribute purchases already pooled in a legacy balance.

Checkout redirects count activated browser link navigations only, excluding bookmarks and address-bar visits. Both packs and both route prefixes share one 30-second host cookie. Clients without Fetch Metadata still reach Polar. The ledger retries paid events with the SHA-256 hex digest of the order ID as the Idempotency-Key. Ops must deduplicate that key across retries.

The Worker forwards X-PiStack-Internal to PiStack Ops. Exact built-in samples emit sample_run regardless of X-ClearSheet-Sample. Executed custom inputs emit real_run followed by own_data_success on verified workbooks or successful standalone charts. Invalid inputs rejected before execution do not count. MCP balance checks, initialize, ping and tools/list emit only mcp_call. Ops receives the method or executed tool name in toolName and the recognized client in clientInfo.name. Localhost and tests suppress telemetry by default. The production custom domain is declared in wrangler.jsonc. Deployment and registry publication are separate release steps.
