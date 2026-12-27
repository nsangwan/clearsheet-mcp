import { hash } from "../src/engine/xlsxWriter";
import { describe, expect, it } from "vitest";
import { env } from "cloudflare:workers";
import {
  createExecutionContext,
  runInDurableObject,
  waitOnExecutionContext,
} from "cloudflare:test";
import { zipSync, strToU8 } from "fflate";
import worker from "../src/index";
import {
  decodeXmlText,
  decodeExcelEscapes,
  parseXlsxBytes,
  parseDelimitedBytes,
  AuditIntakeError,
} from "../src/audit/xlsxReader";
import {
  translateSharedFormula,
  toR1C1Shape,
} from "../src/audit/formulaTokenizer";
import { evaluateWorkbookForAudit } from "../src/audit/auditEvaluator";
import { auditWorkbook } from "../src/audit/formulaAudit";
import {
  computeFinancialVariance,
  diffWorkbooks,
} from "../src/audit/workbookDiff";
import { generateSampleAuditWorkbooks } from "../src/audit/sampleWorkbooks";
import {
  buildAuditReportXlsx,
  buildExceptionsCsv,
  buildRedlineMarkdown,
  buildSignOffDossierHtml,
  serializeCsvCell,
} from "../src/audit/exporters";
import { writeAuditReportXlsx } from "../src/audit/auditXlsxWriter";

describe("Pillar 1: XML decoding, OOXML safety, and shared-formula tokenizer", () => {
  it("decodes predefined XML entities and numeric character refs exactly once", () => {
    expect(decodeXmlText("A1&amp;B1 &lt; 10 &gt; 0 &quot;hi&quot; &apos;x&apos;")).toBe(
      `A1&B1 < 10 > 0 "hi" 'x'`,
    );
    expect(decodeXmlText("&#65;&#x42;&#x63;")).toBe("ABc");
    // Must never double-decode
    expect(decodeXmlText("&amp;#65;&amp;lt;")).toBe("&#65;&lt;");
    expect(decodeExcelEscapes("Line1_x000A_Line2")).toBe("Line1\nLine2");
  });

  it("preserves leading zeros and whitespace in shared strings and rejects DOCTYPE/OLE2/xlsm", async () => {
    const zipWithStrings = zipSync({
      "[Content_Types].xml": strToU8(
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`,
      ),
      "_rels/.rels": strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      ),
      "xl/workbook.xml": strToU8(
        `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      ),
      "xl/_rels/workbook.xml.rels": strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
      ),
      "xl/sharedStrings.xml": strToU8(
        `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t xml:space="preserve"> 00123 </t></si><si><r><t>Hello </t></r><r><t>&#65;&amp;B</t></r></si></sst>`,
      ),
      "xl/worksheets/sheet1.xml": strToU8(
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="str"><f>A1&amp;B1</f><v> 00123 Hello A&amp;B</v></c></row></sheetData></worksheet>`,
      ),
    });

    const wb = await parseXlsxBytes(zipWithStrings, "test.xlsx");
    expect(wb.date1904).toBe(true);
    expect(wb.sheets[0].cells["A1"].value).toBe(" 00123 ");
    expect(wb.sheets[0].cells["B1"].value).toBe("Hello A&B");
    expect(wb.sheets[0].cells["C1"].formula).toBe("A1&B1");

    // Reject OLE2 encrypted / .xls
    await expect(
      parseXlsxBytes(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0, 0, 0, 0]), "enc.xlsx"),
    ).rejects.toThrow(AuditIntakeError);

    // Reject macro-enabled xlsm
    const xlsmZip = zipSync({
      "xl/vbaProject.bin": strToU8("VBA"),
      "xl/workbook.xml": strToU8("<workbook/>"),
    });
    await expect(parseXlsxBytes(xlsmZip, "macro.xlsm")).rejects.toThrow(
      AuditIntakeError,
    );

    // Reject DOCTYPE XXE
    const xxeZip = zipSync({
      "xl/workbook.xml": strToU8(
        `<!DOCTYPE foo [<!ENTITY xxe "boom">]><workbook/>`,
      ),
    });
    await expect(parseXlsxBytes(xxeZip, "xxe.xlsx")).rejects.toThrow(
      AuditIntakeError,
    );
  });

  it("translates shared formulas respecting $, quoted sheets, escaped apostrophes, and string literals", () => {
    expect(translateSharedFormula("SUM($B2:C$5)", 4, 2, 5, 4)).toBe(
      "SUM($B4:D$5)",
    );
    expect(
      translateSharedFormula(`'Owner''s Plan'!B2 + "B2"`, 3, 2, 3, 5),
    ).toBe(`'Owner''s Plan'!B5 + "B2"`);
    expect(translateSharedFormula("A1", 2, 2, 1, 1)).toBe("#REF!");
    expect(toR1C1Shape("SUM(B2:B5)", 2, 6)).toBe("SUM(R[-4]C[0]:R[-1]C[0])");
  });

  it("parses CSV with EU/US decimals and accounting negatives without auto-totals", async () => {
    const csv = 'Account,Code,Amount\nRevenue,00421,"(1,250.50)"\nCost,00422,"€ 2.400,25"\n';
    const wb = await parseDelimitedBytes(strToU8(csv), "ledger.csv");
    expect(wb.sheets[0].cells["B2"].value).toBe("00421");
    expect(wb.sheets[0].cells["C2"].value).toBe(-1250.5);
    expect(wb.sheets[0].cells["C3"].value).toBe(2400.25);
    expect(wb.sheets[0].maxRow).toBe(3); // No auto-total row added
  });
});

describe("Pillar 1: Evaluation coverage, hardcode audit, and confidence-aware diff", () => {
  it("classifies unsupported modern Excel functions without false #NAME? blockers", async () => {
    const xlsx = writeAuditReportXlsx([
      {
        name: "Model",
        rows: [
          [
            { kind: "literal", value: 10 },
            { kind: "report_formula", formula: "XLOOKUP(10,A1:A1,A1:A1)", cachedValue: 10 },
            { kind: "report_formula", formula: "B1*2", cachedValue: 20 },
            { kind: "report_formula", formula: "TODAY()", cachedValue: 46000 },
            { kind: "report_formula", formula: "A1+5", cachedValue: 99 }, // Stale cache!
          ],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "modern.xlsx");
    const evalRep = evaluateWorkbookForAudit(wb);
    expect(evalRep.outcomes.get("Model!B1")?.status).toBe("unsupported");
    expect(evalRep.outcomes.get("Model!C1")?.status).toBe("unsupported_dependency");
    expect(evalRep.outcomes.get("Model!D1")?.status).toBe("volatile");
    expect(evalRep.outcomes.get("Model!E1")?.status).toBe("verified");
    expect(evalRep.outcomes.get("Model!E1")?.value).toBe(15);

    const audit = auditWorkbook(wb);
    expect(audit.findings.some((f) => f.category === "cached_excel_error")).toBe(false);
    expect(audit.findings.some((f) => f.category === "stale_cache" && f.cell === "E1")).toBe(true);
  });

  it("handles zero-baseline percentage variance and section-aware duplicate labels cleanly", async () => {
    const policy = { minAbsDelta: 100, minPctDelta: 0.01, mode: "AND" as const };
    expect(computeFinancialVariance(0, 0, policy)).toMatchObject({
      pctDelta: 0,
      pctDisplay: "0%",
      isMaterial: false,
    });
    expect(computeFinancialVariance(0, 1000, policy)).toMatchObject({
      pctDelta: null,
      pctDisplay: "New / N/A",
      isMaterial: true,
    });
    expect(computeFinancialVariance(1000, 1000.4, policy).isMaterial).toBe(false);

    // Section-aware composite key test: Revenue > Other vs Expenses > Other
    const makeSheet = (insertNewDiv: boolean) =>
      writeAuditReportXlsx([
        {
          name: "PnL",
          rows: [
            [{ kind: "literal", value: "Item" }, { kind: "literal", value: "Amount" }],
            [{ kind: "literal", value: "Revenue" }],
            [{ kind: "literal", value: "Enterprise" }, { kind: "literal", value: 5000 }],
            [{ kind: "literal", value: "Other" }, { kind: "literal", value: 300 }],
            ...(insertNewDiv
              ? [
                  [
                    { kind: "literal" as const, value: "New Division" },
                    { kind: "literal" as const, value: 900 },
                  ],
                ]
              : []),
            [{ kind: "literal" as const, value: "Expenses" }],
            [
              { kind: "literal" as const, value: "Other" },
              { kind: "literal" as const, value: insertNewDiv ? 450 : 200 },
            ],
          ],
        },
      ]);

    const wb1 = await parseXlsxBytes(makeSheet(false), "v1.xlsx");
    const wb2 = await parseXlsxBytes(makeSheet(true), "v2.xlsx");
    const diff = diffWorkbooks(wb1, wb2, { materiality: policy });
    // Expenses > Other changed from 200 -> 450 (+250), Revenue > Other stayed 300 (no false variance!)
    expect(diff.variances).toHaveLength(1);
    expect(diff.variances[0].v1Value).toBe(200);
    expect(diff.variances[0].v2Value).toBe(450);
    expect(diff.variances[0].alignmentConfidence).toBe("unique_key");
  });

  it("audits and diffs the 4-tab sample model pair with expected blockers and material variances", async () => {
    const sample = generateSampleAuditWorkbooks();
    const v1 = await parseXlsxBytes(sample.v1Bytes, sample.v1Name);
    const v2 = await parseXlsxBytes(sample.v2Bytes, sample.v2Name);
    const audit = auditWorkbook(v2);
    const diff = diffWorkbooks(v1, v2);

    expect(v2.sheets).toHaveLength(4);
    expect(v2.sheets.find((s) => s.name === "Staging")?.visibility).toBe("hidden");
    expect(audit.findings.some((f) => f.category === "cached_excel_error" && f.cell === "F4")).toBe(true);
    expect(audit.findings.some((f) => f.category === "formula_plug" && f.cell === "E6")).toBe(true);
    expect(audit.findings.some((f) => f.category === "external_link" && f.sheet === "Assumptions")).toBe(true);
    expect(audit.findings.some((f) => f.category === "suspected_hardcoded_override" && f.cell === "E5")).toBe(true);
    expect(diff.diffFindings.some((f) => f.category === "formula_replaced_by_hardcode" && f.cell === "E5")).toBe(true);
    // $0.40 rounding noise on Q2 Subscription Revenue is immaterial
    const q2Sub = diff.variances.find(
      (v) => v.v2Sheet === "Summary" && v.v2Cell === "C2",
    );
    expect(q2Sub?.isMaterial).toBe(false);
  });
});

describe("Pillar 3: Deliverables safety and executable-content boundary", () => {
  it("writes formula-live audit .xlsx with literal evidence cells and neutralizes CSV/HTML payloads", async () => {
    const sample = generateSampleAuditWorkbooks();
    const v1 = await parseXlsxBytes(sample.v1Bytes, sample.v1Name);
    const v2 = await parseXlsxBytes(sample.v2Bytes, sample.v2Name);
    const audit = auditWorkbook(v2);
    const diff = diffWorkbooks(v1, v2);
    const summary = {
      workspaceId: "ws_test12345678",
      revision: 2,
      mode: "diff" as const,
      v1FileName: v1.fileName,
      v2FileName: v2.fileName,
      v1Sha256: v1.sha256,
      v2Sha256: v2.sha256,
      sheetCount: v2.sheets.length,
      cellCount: v2.cellCount,
      formulaCount: v2.formulaCount,
      evaluationCoverage: audit.coverage,
      materiality: { minAbsDelta: 100, minPctDelta: 0.01, mode: "AND" as const },
      sheetMappings: {},
      keyColumns: {},
      counts: {
        totalFindings: audit.findings.length + diff.diffFindings.length,
        openBlockers: 2,
        openHigh: 3,
        openMedium: 1,
        approvedOverrides: 0,
        needsFix: 0,
        materialVariances: diff.variances.filter((v) => v.isMaterial).length,
        immaterialVariances: 1,
        ambiguousVariances: 0,
        structuralChanges: diff.structuralChanges.length,
      },
      netMaterialDelta: diff.netMaterialDelta,
      technicalReadiness: "blocked" as const,
      reviewerSignOff: { status: "pending" as const },
      truncated: { findingsCapped: false, variancesCapped: false },
    };
    const bundle = {
      summary,
      findings: [...audit.findings, ...diff.diffFindings],
      variances: diff.variances,
      structuralChanges: diff.structuralChanges,
      decisions: [],
    };

    const xlsxBytes = buildAuditReportXlsx(bundle);
    const reparsed = await parseXlsxBytes(xlsxBytes, "audit-report.xlsx");
    expect(reparsed.sheets.map((s) => s.name)).toEqual([
      "Executive Summary",
      "Material Variances",
      "Formula & Hardcode Audit",
      "Structural Changes",
      "Sign-Off Log",
    ]);
    // Formula evidence column G in Formula & Hardcode Audit must NEVER be an executable <f>
    const auditSheet = reparsed.sheets[2];
    for (const [addr, cell] of Object.entries(auditSheet.cells)) {
      if (addr.startsWith("G") && cell.row > 1) {
        expect(cell.formula).toBeUndefined();
      }
    }
    // Material Variances change % formula uses financially accurate zero-baseline guard
    const varSheet = reparsed.sheets[1];
    expect(varSheet.cells["G2"]?.formula).toContain('IF(D2=0,IF(E2=0,0,"N/A")');

    // Defensive CSV serialization
    expect(serializeCsvCell("=CMD|' /C calc'!A0")).toBe("'=CMD|' /C calc'!A0");
    expect(serializeCsvCell('=HYPERLINK("http://evil", "click")')).toBe(
      `"'=HYPERLINK(""http://evil"", ""click"")"`,
    );
    expect(serializeCsvCell("  +SUM(A1:A2)")).toBe("'  +SUM(A1:A2)");
    expect(serializeCsvCell("\t-100")).toBe("'\t-100");
    expect(serializeCsvCell(1250.5, true)).toBe("1250.5");

    const csv = buildExceptionsCsv(bundle);
    expect(csv).toContain("RecordType,ID,Severity");

    const md = buildRedlineMarkdown(bundle);
    expect(md).toContain("Model-Owner Queries");

    const html = buildSignOffDossierHtml({
      ...bundle,
      decisions: [
        {
          id: "dec_1",
          proposalId: "prop_1",
          revision: 2,
          decision: "apply",
          kind: "signoff_note",
          summary: `<script>alert(1)</script>`,
          args: {},
          createdAt: "2026-12-26T00:00:00Z",
        },
      ],
    });
    expect(html).toContain("default-src 'none'");
    expect(html).not.toContain("<script>alert(1)</script>");
    expect(html).toContain("&lt;script&gt;alert(1)&lt;/script&gt;");
  });
});

describe("Pillar 2: Worker audit routes, capability auth, and transactional CAS proposals", () => {
  const origin = "https://clearsheet.pistacks.com";

  async function callWorker(
    path: string,
    init?: RequestInit,
  ): Promise<Response> {
    const ctx = createExecutionContext();
    const res = await worker.fetch(
      new Request(origin + path, init) as Request<unknown, IncomingRequestCfProperties>,
      env,
      ctx,
    );
    await waitOnExecutionContext(ctx);
    return res;
  }

  it("charges one credit for each uploaded report and withholds every unpaid format", async () => {
    const form = new FormData();
    form.set("file1", new File(["Name,Value\nTest,42\n"], "sample.csv"));
    const created = await callWorker("/api/audit/workspaces", { method: "POST", body: form });
    const { workspaceId, accessToken } = await created.json<any>();
    const key = crypto.randomUUID();
    const id = await hash("key:" + key);
    const ledger = env.BILLING_LEDGER.getByName("global-v1");
    const get = (format: string) => callWorker(`/api/audit/workspaces/${workspaceId}/export/${format}`, {
      headers: { Authorization: "Bearer " + key, "X-Audit-Token": accessToken, "X-ClearSheet-Sample": "1" },
    });
    const formats = ["xlsx", "md", "csv", "html"];
    for (const format of formats) {
      const denied = await get(format);
      expect(denied.status).toBe(402);
      expect(denied.headers.has("Content-Disposition")).toBe(false);
      expect(await denied.json()).toMatchObject({ creditsCharged: 0, upgrade: {
        receiptLookup: expect.stringContaining("/recover"), wiseB2bUrl: expect.stringContaining("Wise"),
      } });
    }
    const receipt = crypto.randomUUID();
    await ledger.paid(crypto.randomUUID(), "CS5H", receipt);
    await ledger.redeem(id, { receipt });
    for (const format of formats) expect((await get(format)).status).toBe(200);
    expect(await ledger.balance(id)).toBe(496);
  });

  it("enforces capability-token auth, sets __Host- Secure cookie, applies CAS proposals, exports, and deletes", async () => {
    // 1. Create sample workspace
    const createRes = await callWorker("/api/audit/workspaces", {
      method: "POST",
      headers: { "Content-Type": "application/json", Origin: origin },
      body: JSON.stringify({ sample: true }),
    });
    expect(createRes.status).toBe(201);
    const setCookie = createRes.headers.get("Set-Cookie") ?? "";
    expect(setCookie).toContain("__Host-clearsheet_audit=");
    expect(setCookie).toContain("Secure");
    expect(setCookie).toContain("HttpOnly");
    expect(setCookie).toContain("SameSite=Strict");
    expect(setCookie).toContain("Path=/");
    expect(setCookie).not.toContain("Domain=");

    const created = (await createRes.json()) as {
      ok: boolean;
      workspaceId: string;
      accessToken: string;
      summary: { revision: number; counts: { openBlockers: number; approvedOverrides: number } };
      findings: Array<{ id: string; severity: string }>;
    };
    expect(created.ok).toBe(true);
    expect(created.summary.revision).toBe(1);

    const wsId = created.workspaceId;
    const token = created.accessToken;

    // 2. Unauthenticated access rejected with 401
    const unauth = await callWorker(`/api/audit/workspaces/${wsId}`);
    expect(unauth.status).toBe(401);
    const unauthAgent = await callWorker(`/agents/sheet-advisor/${wsId}`);
    expect(unauthAgent.status).toBe(401);

    // Cross-origin rejected with 403
    const crossOrigin = await callWorker(`/api/audit/workspaces/${wsId}`, {
      headers: { Origin: "https://evil.example", "X-Audit-Token": token },
    });
    expect(crossOrigin.status).toBe(403);

    // 3. Create a server-recorded proposal inside the DO
    const targetFinding = created.findings.find((f) => f.severity === "blocker")!;
    const stub = env.SHEET_ADVISOR.get(env.SHEET_ADVISOR.idFromName(wsId));
    const proposal = await runInDurableObject(stub, (instance) =>
      instance.createProposal(
        "override_disposition",
        {
          findingId: targetFinding.id,
          disposition: "approved_intentional",
          rationale: "Confirmed Q4 accrual override with CFO",
        },
        "Approve intentional Q4 override",
      ),
    );

    // 4. Stale expectedRevision rejected with 409
    const staleRes = await callWorker(`/api/audit/workspaces/${wsId}/actions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Audit-Token": token,
      },
      body: JSON.stringify({
        proposalId: proposal.id,
        decision: "apply",
        expectedRevision: 99,
        idempotencyKey: "idem-stale",
      }),
    });
    expect(staleRes.status).toBe(409);

    // 5. Valid CAS confirmation increments revision and updates openBlockers/approvedOverrides
    const applyRes = await callWorker(`/api/audit/workspaces/${wsId}/actions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Audit-Token": token,
      },
      body: JSON.stringify({
        proposalId: proposal.id,
        decision: "apply",
        expectedRevision: 1,
        idempotencyKey: "idem-1",
      }),
    });
    expect(applyRes.status).toBe(200);
    const applied = (await applyRes.json()) as {
      ok: boolean;
      summary: { revision: number; counts: { openBlockers: number; approvedOverrides: number } };
    };
    expect(applied.summary.revision).toBe(2);
    expect(applied.summary.counts.approvedOverrides).toBe(1);
    expect(applied.summary.counts.openBlockers).toBe(
      created.summary.counts.openBlockers - 1,
    );

    // 6. Idempotent replay returns 200 with replayed: true
    const replayRes = await callWorker(`/api/audit/workspaces/${wsId}/actions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Audit-Token": token,
      },
      body: JSON.stringify({
        proposalId: proposal.id,
        decision: "apply",
        expectedRevision: 1,
        idempotencyKey: "idem-1",
      }),
    });
    expect(replayRes.status).toBe(200);
    expect(((await replayRes.json()) as { replayed: boolean }).replayed).toBe(true);

    // 7. Re-applying same proposal with new idempotency key fails 409 (already applied)
    const dupRes = await callWorker(`/api/audit/workspaces/${wsId}/actions`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Audit-Token": token,
      },
      body: JSON.stringify({
        proposalId: proposal.id,
        decision: "apply",
        expectedRevision: 2,
        idempotencyKey: "idem-2",
      }),
    });
    expect(dupRes.status).toBe(409);

    // 8. Export all 4 deliverables at committed revision v2
    for (const fmt of ["xlsx", "md", "csv", "html"] as const) {
      const exp = await callWorker(`/api/audit/workspaces/${wsId}/export/${fmt}`, {
        headers: { "X-Audit-Token": token },
      });
      expect(exp.status).toBe(200);
      expect(exp.headers.get("Content-Disposition")).toContain(`v2`);
      expect(exp.headers.get("X-Content-Type-Options")).toBe("nosniff");
      if (fmt === "html") {
        expect(exp.headers.get("Content-Security-Policy")).toContain("default-src 'none'");
      }
    }

    // 9. Reset chat & delete workspace
    const resetRes = await callWorker(`/api/audit/workspaces/${wsId}/reset-chat`, {
      method: "POST",
      headers: { "X-Audit-Token": token },
    });
    expect(resetRes.status).toBe(200);

    const delRes = await callWorker(`/api/audit/workspaces/${wsId}`, {
      method: "DELETE",
      headers: { "X-Audit-Token": token },
    });
    expect(delRes.status).toBe(200);

    // Subsequent read returns 401
    const afterDel = await callWorker(`/api/audit/workspaces/${wsId}`, {
      headers: { "X-Audit-Token": token },
    });
    expect(afterDel.status).toBe(401);
  });
});

describe("Regression suite for P0/P1 adversarial review findings", () => {
  it("P0-02: excludes ALL rows in an ambiguous duplicate label group from netMaterialDelta", async () => {
    const mk = (a: number, b: number) =>
      writeAuditReportXlsx([
        {
          name: "Sheet1",
          rows: [
            [{ kind: "literal", value: "Item" }, { kind: "literal", value: "Amount" }],
            [{ kind: "literal", value: "Anchor1" }, { kind: "literal", value: 10 }],
            [{ kind: "literal", value: "Other" }, { kind: "literal", value: a }],
            [{ kind: "literal", value: "Other" }, { kind: "literal", value: b }],
          ],
        },
      ]);
    const v1 = await parseXlsxBytes(mk(100, 200), "v1.xlsx");
    const v2 = await parseXlsxBytes(mk(400, 500), "v2.xlsx");
    const diff = diffWorkbooks(v1, v2);
    expect(diff.variances.length).toBe(2);
    expect(diff.variances.every((v) => v.alignmentConfidence === "ambiguous")).toBe(true);
    expect(diff.netMaterialDelta).toBe(0);
  });

  it("P0-03: retains late blocker findings even after 1,000 earlier lower-severity findings", async () => {
    const rows: Array<Array<{ kind: "literal"; value: string | number } | { kind: "report_formula"; formula: string; cachedValue: string | number }>> = [];
    // Generate 1,020 hidden/external/plug findings then a late #REF! error
    for (let i = 1; i <= 1020; i++) {
      rows.push([
        { kind: "literal", value: i },
        { kind: "report_formula", formula: `SUM(A${i}:A${i})+5`, cachedValue: i + 5 },
      ]);
    }
    const baseZip = writeAuditReportXlsx([{ name: "Big", rows }]);
    const wb = await parseXlsxBytes(baseZip, "big.xlsx");
    // Inject a late cached #REF! error at row 1025
    wb.sheets[0].cells["B1025"] = {
      addr: "B1025",
      col: 2,
      row: 1025,
      type: "error",
      value: "#REF!",
      errorCode: "#REF!",
      formula: "Missing!A1",
      hasCachedValue: true,
      cachedValue: "#REF!",
      formatKind: "general",
    };
    const res = auditWorkbook(wb);
    expect(res.findingsCapped).toBe(true);
    expect(res.findings.some((f) => f.severity === "blocker" && f.cell === "B1025")).toBe(true);
  });

  it("P1-03 & P1-04: unsupported SUM(1:1)/IFERROR(#N/A,0) do not fabricate blockers and differently named CSVs diff cleanly", async () => {
    const xlsx = writeAuditReportXlsx([
      {
        name: "S1",
        rows: [
          [
            { kind: "literal", value: 10 },
            { kind: "report_formula", formula: "SUM(1:1)", cachedValue: 10 },
            { kind: "report_formula", formula: "IFERROR(#N/A,0)", cachedValue: 0 },
          ],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "syntax.xlsx");
    const audit = auditWorkbook(wb);
    expect(audit.findings.filter((f) => f.severity === "blocker")).toHaveLength(0);

    const csv1 = await parseDelimitedBytes(strToU8("Item,Sales\nWidget,100\n"), "v1.csv");
    const csv2 = await parseDelimitedBytes(strToU8("Item,Sales\nWidget,900\n"), "v2.csv");
    const diff = diffWorkbooks(csv1, csv2);
    expect(diff.variances).toHaveLength(1);
    expect(diff.variances[0].signedDelta).toBe(800);
    expect(diff.variances[0].isMaterial).toBe(true);
  });

  it("P1-05 & P0-04/P1-11: detects mapped dependency changes on identical formula text and exports matching COUNTIFS/SUMIFS KPIs", async () => {
    const v1 = await parseXlsxBytes(
      writeAuditReportXlsx([
        {
          name: "Model",
          rows: [
            [{ kind: "literal", value: "Item" }, { kind: "literal", value: "Val" }],
            [{ kind: "literal", value: "Revenue" }, { kind: "literal", value: 500 }],
            [{ kind: "literal", value: "Carry" }, { kind: "report_formula", formula: "B2", cachedValue: 500 }],
          ],
        },
      ]),
      "v1.xlsx",
    );
    const v2 = await parseXlsxBytes(
      writeAuditReportXlsx([
        {
          name: "Model",
          rows: [
            [{ kind: "literal", value: "Item" }, { kind: "literal", value: "Val" }],
            [{ kind: "literal", value: "Inserted" }, { kind: "literal", value: 500 }],
            [{ kind: "literal", value: "Revenue" }, { kind: "literal", value: 500 }],
            // Identical text =B2, but Revenue shifted to row 3!
            [{ kind: "literal", value: "Carry" }, { kind: "report_formula", formula: "B2", cachedValue: 500 }],
          ],
        },
      ]),
      "v2.xlsx",
    );
    const diff = diffWorkbooks(v1, v2);
    const carryVar = diff.variances.find((v) => v.rowLabel === "Carry");
    expect(carryVar?.formulaEquivalence).toBe("changed_dependency_set");

    // Verify exported XLSX uses COUNTIFS for Open Blockers and SUMIFS excluding ambiguous for Net Material Impact
    const sample = generateSampleAuditWorkbooks();
    const sv1 = await parseXlsxBytes(sample.v1Bytes, sample.v1Name);
    const sv2 = await parseXlsxBytes(sample.v2Bytes, sample.v2Name);
    const audit = auditWorkbook(sv2);
    const sdiff = diffWorkbooks(sv1, sv2);
    const reportBytes = buildAuditReportXlsx({
      summary: {
        workspaceId: "ws_kpi_check_01",
        revision: 1,
        mode: "diff",
        v1FileName: sv1.fileName,
        v2FileName: sv2.fileName,
        v1Sha256: sv1.sha256,
        v2Sha256: sv2.sha256,
        sheetCount: sv2.sheets.length,
        cellCount: sv2.cellCount,
        formulaCount: sv2.formulaCount,
        evaluationCoverage: audit.coverage,
        materiality: { minAbsDelta: 100, minPctDelta: 0.01, mode: "AND" },
        sheetMappings: {},
        keyColumns: {},
        counts: {
          totalFindings: audit.findings.length + sdiff.diffFindings.length,
          openBlockers: 2,
          openHigh: 3,
          openMedium: 1,
          approvedOverrides: 0,
          needsFix: 0,
          materialVariances: sdiff.variances.filter((v) => v.isMaterial).length,
          immaterialVariances: 1,
          ambiguousVariances: 0,
          structuralChanges: sdiff.structuralChanges.length,
        },
        netMaterialDelta: sdiff.netMaterialDelta,
        technicalReadiness: "blocked",
        reviewerSignOff: { status: "pending" },
        truncated: { findingsCapped: false, variancesCapped: false },
      },
      findings: [...audit.findings, ...sdiff.diffFindings],
      variances: sdiff.variances,
      structuralChanges: sdiff.structuralChanges,
      decisions: [],
    });
    const parsedReport = await parseXlsxBytes(reportBytes, "report.xlsx");
    const exec = parsedReport.sheets[0];
    expect(exec.cells["B9"]?.formula).toContain("COUNTIFS(");
    expect(exec.cells["B9"]?.formula).toContain("<>approved_intentional");
    expect(exec.cells["B12"]?.formula).toContain("SUMIFS(");
    expect(exec.cells["B12"]?.formula).toContain("<>ambiguous");
  });
});
