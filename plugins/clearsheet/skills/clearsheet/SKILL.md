---
name: clearsheet
description: Verify Excel formulas and reconciliation assertions for free, compile cached .xlsx workbooks with SHA-256 checksums, and render SVG charts and printable reports through ClearSheet MCP.
---

# ClearSheet

Use the hosted Streamable HTTP endpoint `https://clearsheet.pistacks.com/mcp`. If the user has a paid Polar credit pack, pass their workspace key via `X-Client-Key` or `Authorization: Bearer` from secure client configuration—never paste keys into tool arguments, logs, chat, or generated files.

## Workflow

1. Call `check_credit_balance` with `{}` when you need to confirm remaining compile credits (new identities start with 100 free credits).
2. Build a workbook spec with `sheets` (rows starting at `A1` or sparse `cells`), wrap untrusted text strings in `{"value": "..."}`, include explicit `assertions` for totals/reconciliations, and pin `asOf` when formulas use `TODAY()`.
3. Call `verify_spreadsheet_formulas` (free). Parse the JSON text response and check `verification.zeroErrorProof`, `errors`, `assertions`, and `values`. Fix any failing cell or cycle before compiling.
4. For a standalone chart without compiling a workbook, call `render_verified_svg_chart` (free) and save the returned UTF-8 SVG.
5. When the user wants an `.xlsx` file, call `compile_verified_xlsx` once with the verified spec (1 credit on success; 0 credits if verification fails). Avoid blind retries after ambiguous network timeouts.
6. Confirm `ok: true` and `verification.zeroErrorProof: true`, decode `xlsxBase64`, verify SHA-256 against `verification.checksumSha256`, and save the `.xlsx`, any `chartsSvg`, and optional `htmlReport`.
