# Install ClearSheet MCP in Cline

Use the hosted Streamable HTTP endpoint `https://clearsheet.pistacks.com/mcp`. No local build, npm install, or API key is required.

## Connect

Open Cline’s MCP settings and edit `cline_mcp_settings.json`. Merge the `clearsheet` entry into the existing `mcpServers` object. Preserve other servers and settings.

```json
{
  "mcpServers": {
    "clearsheet": {
      "type": "streamableHttp",
      "url": "https://clearsheet.pistacks.com/mcp",
      "disabled": false,
      "autoApprove": []
    }
  }
}
```

Save the file and wait for Cline to connect. See [Cline’s remote server configuration](https://docs.cline.bot/mcp/mcp-overview).

## Verify with one call

Call `verify_workbook_spec` once on `clearsheet` with these arguments.

```json
{
  "sheets": [
    { "name": "Sample", "rows": [[2], ["=A1*3"]] }
  ]
}
```

Expect `result.isError` to be `false`. Parse `result.content[0].text` as JSON and check for these fields. The response also includes the remaining balance and other verification details.

```json
{
  "ok": true,
  "verification": { "zeroErrorProof": true, "formulaCount": 1 },
  "values": { "Sample!A1": 2, "Sample!A2": 6 },
  "creditsCharged": 0
}
```

Stop after verification. A successful compile costs one credit. Verification is free, and a failed verification during compilation costs zero credits.

## Optional paid credits

Each new identity starts with 100 free credits. Without a key, callers sharing an IP address share a balance. Polar packs add 500 credits for $10 (`CS5H`) or 2,000 for $29 (`CS2K`).

ClearSheet does not accept `X-License-Key` on `/mcp`. Redeem the Polar license once in the ClearSheet workbench. To use that balance in Cline, add the following property inside `mcpServers.clearsheet`, using the private workspace key from the same workbench. Keep the key out of chat and version control.

```json
{
  "headers": {
    "X-Client-Key": "<private-workspace-key>"
  }
}
```
