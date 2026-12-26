import {
  AUDIT_PARSER_VERSION,
  AUDIT_RULES_VERSION,
  type AuditFinding,
  type AuditWorkspaceSummary,
  type DecisionRecord,
  type ReportCell,
  type StructuralChange,
  type VarianceItem,
} from "./types";
import { writeAuditReportXlsx, type AuditReportSheet } from "./auditXlsxWriter";

export type AuditExportBundleInput = {
  summary: AuditWorkspaceSummary;
  findings: AuditFinding[];
  variances: VarianceItem[];
  structuralChanges: StructuralChange[];
  decisions: DecisionRecord[];
  exportedAt?: string;
};

const lit = (
  value: string | number | boolean | null,
  opts?: { format?: "currency" | "percent" | "number" | "date"; bold?: boolean },
): ReportCell => ({
  kind: "literal",
  value,
  format: opts?.format,
  bold: opts?.bold,
});

const rFormula = (
  formula: string,
  cachedValue: string | number | boolean,
  opts?: { format?: "currency" | "percent" | "number" | "date"; bold?: boolean },
): ReportCell => ({
  kind: "report_formula",
  formula,
  cachedValue,
  format: opts?.format,
  bold: opts?.bold,
});

/**
 * 1. Multi-tab Formula-Live Audit Report (.xlsx)
 * - 5 tabs: Executive Summary, Material Variances, Formula & Hardcode Audit, Structural Changes, Sign-Off Log
 * - Strict ReportCell boundary (all workbook formulas/text are literal; only trusted KPI/variance formulas execute)
 * - Financially accurate zero-baseline formula: =IF(D2=0,IF(E2=0,0,"N/A"),(E2-D2)/ABS(D2))
 */
export function buildAuditReportXlsx(input: AuditExportBundleInput): Uint8Array {
  const { summary, findings, variances, structuralChanges, decisions } = input;
  const exportedAt = input.exportedAt ?? new Date().toISOString();

  // Tab 2: Material Variances
  const varRows: ReportCell[][] = [
    [
      lit("Sheet (v2)", { bold: true }),
      lit("Cell (v2)", { bold: true }),
      lit("Row Label", { bold: true }),
      lit("Baseline (v1)", { bold: true }),
      lit("Revised (v2)", { bold: true }),
      lit("Delta", { bold: true }),
      lit("Change %", { bold: true }),
      lit("Materiality", { bold: true }),
      lit("Alignment", { bold: true }),
      lit("v1 Formula (Literal)", { bold: true }),
      lit("v2 Formula (Literal)", { bold: true }),
      lit("Note", { bold: true }),
    ],
  ];

  const staleCells = new Set(
    findings
      .filter((f) => f.category === "stale_cache" && f.cell)
      .map((f) => `${f.sheet}!${f.cell}`.toUpperCase()),
  );
  const materialOrFlagged = variances.filter(
    (v) =>
      v.isMaterial ||
      v.isFormulaToHardcode ||
      v.formulaEquivalence === "changed_expression" ||
      v.formulaEquivalence === "changed_dependency_set",
  );
  const varList = materialOrFlagged.length > 0 ? materialOrFlagged : variances;

  varList.forEach((v, idx) => {
    const r = idx + 2;
    const numericBoth =
      typeof v.v1Value === "number" && typeof v.v2Value === "number";
    const deltaCell: ReportCell = numericBoth
      ? rFormula(`E${r}-D${r}`, v.signedDelta ?? 0, { format: "number" })
      : lit(v.signedDelta);
    const pctCell: ReportCell = numericBoth
      ? rFormula(
          `IF(D${r}=0,IF(E${r}=0,0,"N/A"),(E${r}-D${r})/ABS(D${r}))`,
          v.pctDelta === null ? "N/A" : v.pctDelta,
          { format: v.pctDelta === null ? undefined : "percent" },
        )
      : lit(v.pctDisplay);
    const isStale = staleCells.has(`${v.v2Sheet}!${v.v2Cell}`.toUpperCase());
    const noteText = [
      v.note ?? "",
      isStale ? "WARNING: Stale cached value — verify evaluated result in Formula Audit" : "",
    ]
      .filter(Boolean)
      .join(" | ");

    varRows.push([
      lit(v.v2Sheet),
      lit(v.v2Cell),
      lit(v.rowLabel),
      lit(v.v1Value, typeof v.v1Value === "number" ? { format: "number" } : undefined),
      lit(v.v2Value, typeof v.v2Value === "number" ? { format: "number" } : undefined),
      deltaCell,
      pctCell,
      lit(
        v.isMaterial
          ? "Material"
          : v.isFormulaToHardcode
            ? "Formula->Hardcode"
            : v.formulaEquivalence === "changed_expression" ||
                v.formulaEquivalence === "changed_dependency_set"
              ? "Formula Change"
              : "Immaterial",
      ),
      lit(v.alignmentConfidence),
      lit(v.v1Formula ?? ""),
      lit(v.v2Formula ?? ""),
      lit(noteText),
    ]);
  });

  if (summary.truncated.variancesCapped) {
    varRows.push([
      lit("NOTICE", { bold: true }),
      lit(""),
      lit("Variance rows were capped at the workspace limit (2,000 rows)."),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
    ]);
  }

  // Tab 3: Formula & Hardcode Audit
  const auditRows: ReportCell[][] = [
    [
      lit("Finding ID", { bold: true }),
      lit("Severity", { bold: true }),
      lit("Category", { bold: true }),
      lit("Sheet", { bold: true }),
      lit("Cell", { bold: true }),
      lit("Title", { bold: true }),
      lit("Formula (Literal)", { bold: true }),
      lit("Expected Formula (Literal)", { bold: true }),
      lit("Cached Value", { bold: true }),
      lit("Evaluated Value", { bold: true }),
      lit("Disposition", { bold: true }),
      lit("Reviewer Rationale", { bold: true }),
    ],
  ];

  for (const f of findings) {
    auditRows.push([
      lit(f.id),
      lit(f.severity),
      lit(f.category),
      lit(f.sheet),
      lit(f.cell ?? ""),
      lit(f.title),
      lit(f.formula ?? ""),
      lit(f.expectedFormula ?? ""),
      lit(f.cachedValue ?? ""),
      lit(f.evaluatedValue ?? ""),
      lit(f.disposition),
      lit(f.rationale ?? ""),
    ]);
  }

  if (summary.truncated.findingsCapped) {
    auditRows.push([
      lit("NOTICE", { bold: true }),
      lit("info"),
      lit("truncation"),
      lit("Workbook"),
      lit(""),
      lit("Findings were capped at the workspace limit (1,000 findings)."),
      lit(""),
      lit(""),
      lit(""),
      lit(""),
      lit("open"),
      lit(""),
    ]);
  }

  // Tab 4: Structural Changes
  const structRows: ReportCell[][] = [
    [
      lit("Change ID", { bold: true }),
      lit("Severity", { bold: true }),
      lit("Kind", { bold: true }),
      lit("Sheet", { bold: true }),
      lit("Detail", { bold: true }),
    ],
  ];
  for (const sc of structuralChanges) {
    structRows.push([
      lit(sc.id),
      lit(sc.severity),
      lit(sc.kind),
      lit(sc.sheet),
      lit(sc.detail),
    ]);
  }

  // Tab 5: Sign-Off Log
  const logRows: ReportCell[][] = [
    [
      lit("Timestamp (UTC)", { bold: true }),
      lit("Revision", { bold: true }),
      lit("Decision", { bold: true }),
      lit("Action Kind", { bold: true }),
      lit("Summary", { bold: true }),
      lit("Proposal ID", { bold: true }),
    ],
  ];
  for (const d of decisions) {
    logRows.push([
      lit(d.createdAt),
      lit(d.revision),
      lit(d.decision),
      lit(d.kind),
      lit(d.summary),
      lit(d.proposalId),
    ]);
  }
  logRows.push([
    lit(exportedAt),
    lit(summary.revision),
    lit("export"),
    lit("manifest"),
    lit(
      `Audit Review Artifact (not a certified financial statement) · Parser ${AUDIT_PARSER_VERSION} · Rules ${AUDIT_RULES_VERSION} · v1 SHA-256 ${summary.v1Sha256}${summary.v2Sha256 ? ` · v2 SHA-256 ${summary.v2Sha256}` : ""}`,
    ),
    lit(""),
  ]);

  // Tab 1: Executive Summary (with live cross-sheet KPI formulas)
  const auditLastRow = Math.max(2, findings.length + 1);
  const varLastRow = Math.max(2, varList.length + 1);
  const hasFindings = findings.length > 0;
  const hasVars = varList.length > 0;

  const execRows: ReportCell[][] = [
    [
      lit("ClearSheet Model Audit & Diff — Executive Summary", { bold: true }),
      lit("Value", { bold: true }),
      lit("Notes", { bold: true }),
    ],
    [lit("Workspace ID"), lit(summary.workspaceId), lit(`Committed Revision v${summary.revision}`)],
    [lit("Exported At (UTC)"), lit(exportedAt), lit(`Mode: ${summary.mode}`)],
    [lit("Baseline Workbook"), lit(summary.v1FileName), lit(`SHA-256: ${summary.v1Sha256}`)],
    [
      lit("Revised Workbook"),
      lit(summary.v2FileName ?? "Single-workbook audit"),
      lit(summary.v2Sha256 ? `SHA-256: ${summary.v2Sha256}` : ""),
    ],
    [
      lit("Technical Readiness", { bold: true }),
      lit(summary.technicalReadiness.toUpperCase(), { bold: true }),
      lit("Derived strictly from unresolved blocker/high findings"),
    ],
    [
      lit("Reviewer Sign-Off Status", { bold: true }),
      lit(summary.reviewerSignOff.status.toUpperCase(), { bold: true }),
      lit(summary.reviewerSignOff.note ?? "No sign-off note recorded yet"),
    ],
    [
      lit("Total Audit Findings"),
      hasFindings
        ? rFormula(`COUNTA('Formula & Hardcode Audit'!A2:A${auditLastRow})`, findings.length, { format: "number" })
        : lit(0, { format: "number" }),
      lit("Formula errors, suspected hardcodes, plugs, links, cache issues"),
    ],
    [
      lit("Open Blockers"),
      hasFindings
        ? rFormula(
            `COUNTIFS('Formula & Hardcode Audit'!B2:B${auditLastRow},"blocker",'Formula & Hardcode Audit'!K2:K${auditLastRow},"<>approved_intentional")`,
            summary.counts.openBlockers,
            { format: "number" },
          )
        : lit(0, { format: "number" }),
      lit(`Unresolved open blockers: ${summary.counts.openBlockers}`),
    ],
    [
      lit("Approved Intentional Overrides"),
      hasFindings
        ? rFormula(
            `COUNTIF('Formula & Hardcode Audit'!K2:K${auditLastRow},"approved_intentional")`,
            summary.counts.approvedOverrides,
            { format: "number" },
          )
        : lit(0, { format: "number" }),
      lit("Confirmed via human-in-the-loop review"),
    ],
    [
      lit("Material Variances"),
      hasVars
        ? rFormula(
            `COUNTIF('Material Variances'!H2:H${varLastRow},"Material")`,
            summary.counts.materialVariances,
            { format: "number" },
          )
        : lit(0, { format: "number" }),
      lit(
        `Threshold: >= ${summary.materiality.minAbsDelta} ${summary.materiality.mode} >= ${(summary.materiality.minPctDelta * 100).toFixed(2)}%`,
      ),
    ],
    [
      lit("Net Material Variance Impact"),
      hasVars
        ? rFormula(
            `SUMIFS('Material Variances'!F2:F${varLastRow},'Material Variances'!H2:H${varLastRow},"Material",'Material Variances'!I2:I${varLastRow},"<>ambiguous")`,
            summary.netMaterialDelta,
            { format: "number" },
          )
        : lit(0, { format: "number" }),
      lit("Excludes ambiguous duplicate-label alignments (matches live Excel recalc)"),
    ],
    [
      lit("Formula Evaluation Coverage"),
      lit(
        `${summary.evaluationCoverage.verifiedCount} / ${summary.evaluationCoverage.totalFormulas} verified`,
      ),
      lit(
        `Unsupported: ${summary.evaluationCoverage.unsupportedCount + summary.evaluationCoverage.unsupportedDependencyCount}, External: ${summary.evaluationCoverage.externalCount}, Volatile: ${summary.evaluationCoverage.volatileCount}`,
      ),
    ],
  ];

  const sheets: AuditReportSheet[] = [
    {
      name: "Executive Summary",
      columnWidths: [34, 28, 56],
      headerRow: true,
      rows: execRows,
    },
    {
      name: "Material Variances",
      columnWidths: [18, 12, 26, 16, 16, 16, 14, 14, 18, 28, 28, 34],
      headerRow: true,
      rows: varRows,
    },
    {
      name: "Formula & Hardcode Audit",
      columnWidths: [14, 12, 26, 18, 12, 36, 28, 28, 16, 16, 20, 34],
      headerRow: true,
      rows: auditRows,
    },
    {
      name: "Structural Changes",
      columnWidths: [20, 12, 22, 18, 54],
      headerRow: true,
      rows: structRows,
    },
    {
      name: "Sign-Off Log",
      columnWidths: [24, 10, 14, 22, 54, 18],
      headerRow: true,
      rows: logRows,
    },
  ];

  return writeAuditReportXlsx(sheets);
}

/**
 * 2. Defensive Exceptions CSV (.csv)
 * - Neutralizes leading =, +, -, @, \t, \r, \n (including after leading whitespace) on textual columns
 * - RFC 4180 quoting with embedded "" escaping
 */
export function serializeCsvCell(
  value: string | number | boolean | null | undefined,
  isTrustedNumeric = false,
): string {
  if (value === null || value === undefined) return "";
  if (isTrustedNumeric && typeof value === "number" && Number.isFinite(value)) {
    return String(value);
  }
  let text = String(value);
  // Neutralize formula triggers even when preceded by ASCII whitespace or control chars
  if (/^[\s\x00-\x1f]*[=+\-@\t\r\n]/.test(text)) {
    text = "'" + text;
  }
  if (/[",\r\n]/.test(text)) {
    return `"${text.replaceAll('"', '""')}"`;
  }
  return text;
}

export function buildExceptionsCsv(input: AuditExportBundleInput): string {
  const { summary, findings, variances } = input;
  const exportedAt = input.exportedAt ?? new Date().toISOString();
  const findingDispByLoc = new Map<string, string>();
  for (const f of findings) {
    if (f.category === "formula_replaced_by_hardcode" && f.cell) {
      findingDispByLoc.set(`${f.sheet}!${f.cell}`.toUpperCase(), f.disposition);
    }
  }
  const header = [
    "RecordType",
    "ID",
    "Severity",
    "Category",
    "Sheet",
    "Cell",
    "LabelOrTitle",
    "BaselineValue",
    "RevisedOrCachedValue",
    "SignedDelta",
    "ChangePct",
    "Formula",
    "Disposition",
    "RationaleOrNote",
  ].join(",");

  const lines = [header];
  // Reproducibility manifest row (always literal, full SHA-256 hashes, policy & coverage)
  lines.push(
    [
      serializeCsvCell("manifest"),
      serializeCsvCell(summary.workspaceId),
      serializeCsvCell("info"),
      serializeCsvCell("reproducibility_manifest"),
      serializeCsvCell("Workbook"),
      serializeCsvCell(`v${summary.revision}`),
      serializeCsvCell(
        `${AUDIT_PARSER_VERSION} / ${AUDIT_RULES_VERSION} / Exported ${exportedAt}`,
      ),
      serializeCsvCell(summary.v1Sha256),
      serializeCsvCell(summary.v2Sha256 ?? ""),
      serializeCsvCell(summary.netMaterialDelta, true),
      serializeCsvCell(
        `Abs>=${summary.materiality.minAbsDelta} ${summary.materiality.mode} Pct>=${(summary.materiality.minPctDelta * 100).toFixed(2)}%`,
      ),
      serializeCsvCell(
        `Coverage ${summary.evaluationCoverage.verifiedCount}/${summary.evaluationCoverage.totalFormulas}`,
      ),
      serializeCsvCell(summary.technicalReadiness),
      serializeCsvCell(
        `Truncated findings=${summary.truncated.findingsCapped} variances=${summary.truncated.variancesCapped}`,
      ),
    ].join(","),
  );

  for (const f of findings) {
    lines.push(
      [
        serializeCsvCell("finding"),
        serializeCsvCell(f.id),
        serializeCsvCell(f.severity),
        serializeCsvCell(f.category),
        serializeCsvCell(f.sheet),
        serializeCsvCell(f.cell ?? ""),
        serializeCsvCell(f.title),
        serializeCsvCell(""),
        serializeCsvCell(f.cachedValue),
        serializeCsvCell(""),
        serializeCsvCell(""),
        serializeCsvCell(f.formula ?? f.expectedFormula ?? ""),
        serializeCsvCell(f.disposition),
        serializeCsvCell(f.rationale ?? f.detail),
      ].join(","),
    );
  }

  for (const v of variances.filter((x) => x.isMaterial || x.isFormulaToHardcode)) {
    const confidentF2h =
      v.isFormulaToHardcode &&
      v.alignmentConfidence !== "ambiguous" &&
      v.alignmentConfidence !== "coordinate_fallback";
    const locKey = `${v.v2Sheet}!${v.v2Cell}`.toUpperCase();
    const disp = findingDispByLoc.get(locKey) ?? "unreviewed";
    lines.push(
      [
        serializeCsvCell("material_variance"),
        serializeCsvCell(v.id),
        serializeCsvCell(confidentF2h ? "blocker" : v.isFormulaToHardcode ? "medium" : "high"),
        serializeCsvCell(
          v.isFormulaToHardcode ? "formula_replaced_by_hardcode" : "material_variance",
        ),
        serializeCsvCell(v.v2Sheet),
        serializeCsvCell(v.v2Cell),
        serializeCsvCell(`${v.rowLabel} (${v.colLabel})`),
        serializeCsvCell(v.v1Value, typeof v.v1Value === "number"),
        serializeCsvCell(v.v2Value, typeof v.v2Value === "number"),
        serializeCsvCell(v.signedDelta, typeof v.signedDelta === "number"),
        serializeCsvCell(v.pctDisplay),
        serializeCsvCell(v.v2Formula ?? v.v1Formula ?? ""),
        serializeCsvCell(disp),
        serializeCsvCell(
          v.note ?? `Alignment: ${v.alignmentConfidence} · Rev ${summary.revision}`,
        ),
      ].join(","),
    );
  }

  return lines.join("\r\n") + "\r\n";
}

function escapeMdCell(s: unknown): string {
  return String(s ?? "")
    .replaceAll("\r\n", " ")
    .replaceAll("\n", " ")
    .replaceAll("\r", " ")
    .replaceAll("|", "\\|")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll("`", "'");
}

/**
 * 3. Reviewer-Ready Redline & Model-Owner Query Pack (.md)
 */
export function buildRedlineMarkdown(input: AuditExportBundleInput): string {
  const { summary, findings, variances, structuralChanges, decisions } = input;
  const exportedAt = input.exportedAt ?? new Date().toISOString();

  const lines: string[] = [
    `# Model Audit & Redline Query Pack — ${escapeMdCell(summary.v2FileName ?? summary.v1FileName)}`,
    "",
    `- **Workspace:** \`${summary.workspaceId}\` (Committed Revision \`v${summary.revision}\`)`,
    `- **Exported (UTC):** ${exportedAt}`,
    `- **Baseline:** ${escapeMdCell(summary.v1FileName)} (SHA-256: \`${summary.v1Sha256}\`)`,
    ...(summary.v2FileName
      ? [
          `- **Revised:** ${escapeMdCell(summary.v2FileName)} (SHA-256: \`${summary.v2Sha256 ?? ""}\`)`,
        ]
      : []),
    `- **Sheet Mappings:** \`${escapeMdCell(JSON.stringify(summary.sheetMappings))}\` · **Key Columns:** \`${escapeMdCell(JSON.stringify(summary.keyColumns))}\``,
    `- **Technical Readiness:** **${summary.technicalReadiness.toUpperCase()}** (${summary.counts.openBlockers} open blockers, ${summary.counts.openHigh} open high-severity findings)`,
    `- **Reviewer Sign-Off:** **${summary.reviewerSignOff.status.toUpperCase()}**${summary.reviewerSignOff.note ? ` — ${escapeMdCell(summary.reviewerSignOff.note)}` : ""}`,
    `- **Materiality Policy:** Abs >= ${summary.materiality.minAbsDelta} ${summary.materiality.mode} Pct >= ${(summary.materiality.minPctDelta * 100).toFixed(2)}%`,
    `- **Evaluation Coverage:** ${summary.evaluationCoverage.verifiedCount}/${summary.evaluationCoverage.totalFormulas} formulas verified (${summary.evaluationCoverage.unsupportedCount + summary.evaluationCoverage.unsupportedDependencyCount} unsupported, ${summary.evaluationCoverage.externalCount} external, ${summary.evaluationCoverage.volatileCount} volatile)`,
    ...(summary.truncated.findingsCapped || summary.truncated.variancesCapped
      ? [
          `- **Truncation Notice:** Workspace retention limits were reached (findingsCapped=${summary.truncated.findingsCapped}, variancesCapped=${summary.truncated.variancesCapped}). Additional lower-priority items were omitted.`,
        ]
      : []),
    "",
  ];

  const blockers = findings.filter(
    (f) => f.severity === "blocker" && f.disposition !== "approved_intentional",
  );
  const highs = findings.filter(
    (f) => f.severity === "high" && f.disposition !== "approved_intentional",
  );
  const approved = findings.filter(
    (f) => f.disposition === "approved_intentional",
  );

  lines.push("## 1. Model-Owner Queries (Action Required)", "");
  const actionItems = [...blockers, ...highs];
  if (actionItems.length === 0) {
    lines.push("No unresolved Blocker or High-severity formula findings.", "");
  } else {
    actionItems.slice(0, 50).forEach((f, idx) => {
      const loc = f.cell ? `${f.sheet}!${f.cell}` : f.sheet;
      lines.push(
        `${idx + 1}. **[${f.severity.toUpperCase()}] ${escapeMdCell(loc)}** — ${escapeMdCell(f.title)}`,
      );
      lines.push(`   - *Evidence:* ${escapeMdCell(f.detail)}`);
      if (f.formula) lines.push(`   - *Formula:* \`${escapeMdCell(f.formula)}\``);
      if (f.expectedFormula)
        lines.push(`   - *Expected Formula:* \`${escapeMdCell(f.expectedFormula)}\``);
      lines.push(
        `   - *Question for Model Owner:* Please confirm whether \`${escapeMdCell(loc)}\` is an intentional adjustment or should be restored to formula integrity before sign-off.`,
      );
    });
    if (actionItems.length > 50) {
      lines.push(
        "",
        `> *Showing first 50 of ${actionItems.length} action items. Download the Audit Report (.xlsx) or Exceptions (.csv) for the complete list.*`,
      );
    }
    lines.push("");
  }

  const matVars = variances.filter((v) => v.isMaterial || v.isFormulaToHardcode);
  if (matVars.length > 0) {
    lines.push("## 2. Material Variances (Baseline vs Revised)", "");
    lines.push(
      "| Sheet!Cell | Line Item | Baseline | Revised | Delta | Change % | Alignment |",
    );
    lines.push("|---|---|---:|---:|---:|---:|---|");
    for (const v of matVars.slice(0, 60)) {
      lines.push(
        `| ${escapeMdCell(`${v.v2Sheet}!${v.v2Cell}`)} | ${escapeMdCell(`${v.rowLabel} (${v.colLabel})`)} | ${escapeMdCell(v.v1Value)} | ${escapeMdCell(v.v2Value)} | ${escapeMdCell(v.signedDelta)} | ${escapeMdCell(v.pctDisplay)} | ${escapeMdCell(v.alignmentConfidence)} |`,
      );
    }
    if (matVars.length > 60) {
      lines.push(
        "",
        `> *Showing first 60 of ${matVars.length} material variances. Download the Audit Report (.xlsx) or Exceptions (.csv) for the complete list.*`,
      );
    }
    lines.push("");
  }

  if (structuralChanges.length > 0) {
    lines.push("## 3. Structural Workbook Changes", "");
    for (const sc of structuralChanges.slice(0, 40)) {
      lines.push(
        `- **[${sc.severity.toUpperCase()}] ${escapeMdCell(sc.sheet)}** (${sc.kind}): ${escapeMdCell(sc.detail)}`,
      );
    }
    if (structuralChanges.length > 40) {
      lines.push(
        "",
        `> *Showing first 40 of ${structuralChanges.length} structural changes.*`,
      );
    }
    lines.push("");
  }

  if (approved.length > 0) {
    lines.push("## 4. Approved Intentional Overrides", "");
    for (const f of approved) {
      lines.push(
        `- **${escapeMdCell(f.cell ? `${f.sheet}!${f.cell}` : f.sheet)}**: ${escapeMdCell(f.title)} — *Rationale:* ${escapeMdCell(f.rationale ?? "Approved by reviewer")}`,
      );
    }
    lines.push("");
  }

  const hasOpenAmbiguousFinding = findings.some(
    (f) =>
      f.category === "ambiguous_alignment" &&
      f.disposition !== "approved_intentional",
  );
  lines.push("## 5. Sign-Off Checklist & Reproducibility Manifest", "");
  if (summary.mode === "single") {
    lines.push(
      "- *Scope Note:* Single-workbook formula & structural integrity audit only — no second workbook comparison or external general-ledger tie-out was performed.",
    );
  }
  lines.push(
    `- [${summary.counts.openBlockers === 0 ? "x" : " "}] All formula errors and formula-to-hardcode regressions resolved or documented`,
  );
  lines.push(
    `- [${summary.counts.ambiguousVariances === 0 && !hasOpenAmbiguousFinding ? "x" : " "}] All duplicate-label row alignments verified`,
  );
  lines.push(
    `- [${summary.reviewerSignOff.status === "ready" ? "x" : " "}] Final reviewer sign-off recorded (${decisions.length} logged decisions)`,
  );
  lines.push(
    "",
    `> *Audit review artifact generated by ClearSheet (${AUDIT_PARSER_VERSION} / ${AUDIT_RULES_VERSION}). Not an independently certified financial statement.*`,
  );

  return lines.join("\n") + "\n";
}

function escapeHtml(s: unknown): string {
  return String(s ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

/**
 * 4. Printable Model Audit Sign-Off Dossier (.html)
 * Strict CSP: default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'
 */
export function buildSignOffDossierHtml(input: AuditExportBundleInput): string {
  const { summary, findings, variances, structuralChanges, decisions } = input;
  const exportedAt = input.exportedAt ?? new Date().toISOString();
  const matVars = variances.filter((v) => v.isMaterial || v.isFormulaToHardcode);

  const findingRowsHtml =
    findings.length === 0
      ? `<tr><td colspan="6">No formula integrity findings flagged.</td></tr>`
      : findings
          .slice(0, 100)
          .map(
            (f) => `<tr>
  <td><span class="sev sev-${escapeHtml(f.severity)}">${escapeHtml(f.severity.toUpperCase())}</span></td>
  <td><code>${escapeHtml(f.cell ? `${f.sheet}!${f.cell}` : f.sheet)}</code></td>
  <td>${escapeHtml(f.title)}</td>
  <td><code>${escapeHtml(f.formula ?? f.expectedFormula ?? "—")}</code></td>
  <td>${escapeHtml(f.disposition)}</td>
  <td>${escapeHtml(f.rationale ?? f.detail)}</td>
</tr>`,
          )
          .join("\n");

  const staleHtmlCells = new Set(
    findings
      .filter((f) => f.category === "stale_cache" && f.cell)
      .map((f) => `${f.sheet}!${f.cell}`.toUpperCase()),
  );
  const varianceRowsHtml =
    matVars.length === 0
      ? `<tr><td colspan="7">${summary.mode === "single" ? "Single-workbook audit only — upload a second workbook to compare variances." : "No material numeric variances detected under current threshold."}</td></tr>`
      : matVars
          .slice(0, 100)
          .map((v) => {
            const isStale = staleHtmlCells.has(
              `${v.v2Sheet}!${v.v2Cell}`.toUpperCase(),
            );
            return `<tr>
  <td><code>${escapeHtml(`${v.v2Sheet}!${v.v2Cell}`)}</code></td>
  <td>${escapeHtml(`${v.rowLabel} · ${v.colLabel}`)}${isStale ? ` <span class="sev sev-high">STALE CACHE</span>` : ""}</td>
  <td class="num">${escapeHtml(v.v1Value ?? "—")}</td>
  <td class="num">${escapeHtml(v.v2Value ?? "—")}</td>
  <td class="num">${escapeHtml(v.signedDelta ?? "—")}</td>
  <td class="num">${escapeHtml(v.pctDisplay)}</td>
  <td>${escapeHtml(v.alignmentConfidence)}</td>
</tr>`;
          })
          .join("\n");

  const decisionRowsHtml =
    decisions.length === 0
      ? `<tr><td colspan="4">No interactive reviewer decisions recorded yet.</td></tr>`
      : decisions
          .map(
            (d) => `<tr>
  <td>${escapeHtml(d.createdAt)}</td>
  <td>v${escapeHtml(d.revision)}</td>
  <td>${escapeHtml(d.decision.toUpperCase())}</td>
  <td>${escapeHtml(d.summary)}</td>
</tr>`,
          )
          .join("\n");

  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ClearSheet Audit Sign-Off Dossier — ${escapeHtml(summary.v2FileName ?? summary.v1FileName)}</title>
<style>
  body { font: 14px/1.5 -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #0f172a; background: #ffffff; margin: 28px auto; max-width: 1040px; padding: 0 20px; font-variant-numeric: tabular-nums; }
  header { border-bottom: 2px solid #081521; padding-bottom: 14px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: baseline; flex-wrap: wrap; gap: 10px; }
  h1 { font-size: 22px; margin: 0; }
  h2 { font-size: 16px; margin: 24px 0 8px; border-bottom: 1px solid #cbd5e1; padding-bottom: 4px; }
  .meta { font-size: 12.5px; color: #475569; }
  .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin: 16px 0; }
  .kpi { border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px 12px; background: #f8fafc; }
  .kpi small { display: block; font-size: 11px; text-transform: uppercase; letter-spacing: 0.06em; color: #64748b; }
  .kpi strong { font-size: 18px; color: #0f172a; }
  table { width: 100%; border-collapse: collapse; font-size: 12.5px; margin-top: 8px; }
  th, td { border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; vertical-align: top; }
  th { background: #e8eef5; font-weight: 700; }
  td.num { text-align: right; white-space: nowrap; }
  code { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 11.5px; word-break: break-all; }
  .sev { display: inline-block; padding: 1px 6px; border-radius: 4px; font-size: 11px; font-weight: 700; }
  .sev-blocker { background: #fee4e2; color: #b42318; }
  .sev-high { background: #fef3c7; color: #92400e; }
  .sev-medium { background: #e0f2fe; color: #075985; }
  .sev-info { background: #f1f5f9; color: #475569; }
  footer { margin-top: 28px; padding-top: 12px; border-top: 1px solid #cbd5e1; font-size: 11.5px; color: #64748b; }
  @media print { body { margin: 0; max-width: none; } table { page-break-inside: auto; } tr { page-break-inside: avoid; } }
</style>
</head>
<body>
<header>
  <div>
    <h1>Model Audit &amp; Diff Sign-Off Dossier</h1>
    <div class="meta">Baseline: ${escapeHtml(summary.v1FileName)}${summary.v2FileName ? ` &rarr; Revised: ${escapeHtml(summary.v2FileName)}` : ""}</div>
  </div>
  <div class="meta">Workspace <code>${escapeHtml(summary.workspaceId)}</code> &middot; Rev v${escapeHtml(summary.revision)} &middot; ${escapeHtml(exportedAt)}</div>
</header>

<section class="kpis">
  <div class="kpi"><small>Technical Readiness</small><strong>${escapeHtml(summary.technicalReadiness.toUpperCase())}</strong></div>
  <div class="kpi"><small>Reviewer Sign-Off</small><strong>${escapeHtml(summary.reviewerSignOff.status.toUpperCase())}</strong></div>
  <div class="kpi"><small>Open Blockers</small><strong>${escapeHtml(summary.counts.openBlockers)}</strong></div>
  <div class="kpi"><small>Material Variances</small><strong>${escapeHtml(summary.counts.materialVariances)}</strong></div>
  <div class="kpi"><small>Approved Overrides</small><strong>${escapeHtml(summary.counts.approvedOverrides)}</strong></div>
  <div class="kpi"><small>Formula Coverage</small><strong>${escapeHtml(summary.evaluationCoverage.verifiedCount)} / ${escapeHtml(summary.evaluationCoverage.totalFormulas)}</strong></div>
</section>

<h2>Formula Integrity &amp; Hardcode Audit (${escapeHtml(findings.length)}${findings.length > 100 ? ", showing first 100" : ""})</h2>
<table>
  <thead><tr><th>Severity</th><th>Location</th><th>Finding</th><th>Formula</th><th>Disposition</th><th>Evidence / Rationale</th></tr></thead>
  <tbody>${findingRowsHtml}</tbody>
</table>

<h2>Material Value Variances (${escapeHtml(matVars.length)}${matVars.length > 100 ? ", showing first 100" : ""} &middot; Threshold: &ge; ${escapeHtml(summary.materiality.minAbsDelta)} ${escapeHtml(summary.materiality.mode)} &ge; ${escapeHtml((summary.materiality.minPctDelta * 100).toFixed(2))}%)</h2>
<table>
  <thead><tr><th>Location</th><th>Line Item</th><th>Baseline</th><th>Revised</th><th>Delta</th><th>Change %</th><th>Alignment</th></tr></thead>
  <tbody>${varianceRowsHtml}</tbody>
</table>

<h2>Structural Changes (${escapeHtml(structuralChanges.length)})</h2>
<ul>
${structuralChanges.length === 0 ? `<li>${summary.mode === "single" ? "Single-workbook audit only — no second version provided for structural diffing." : "No structural workbook changes detected."}</li>` : structuralChanges.map((sc) => `<li><strong>[${escapeHtml(sc.severity.toUpperCase())}] ${escapeHtml(sc.sheet)}</strong>: ${escapeHtml(sc.detail)}</li>`).join("\n")}
</ul>

<h2>Reviewer Decision &amp; Sign-Off Log</h2>
<table>
  <thead><tr><th>UTC Timestamp</th><th>Revision</th><th>Decision</th><th>Summary</th></tr></thead>
  <tbody>${decisionRowsHtml}</tbody>
</table>

<footer>
  ${summary.truncated.findingsCapped || summary.truncated.variancesCapped ? `<div style="color:#b42318;font-weight:700;margin-bottom:6px;">Truncation Notice: Workspace retention limits were reached (findingsCapped=${escapeHtml(summary.truncated.findingsCapped)}, variancesCapped=${escapeHtml(summary.truncated.variancesCapped)}). Additional lower-priority items were omitted.</div>` : ""}
  <div>Reproducibility Manifest: Parser <code>${escapeHtml(AUDIT_PARSER_VERSION)}</code> &middot; Rules <code>${escapeHtml(AUDIT_RULES_VERSION)}</code> &middot; v1 SHA-256 <code>${escapeHtml(summary.v1Sha256)}</code>${summary.v2Sha256 ? ` &middot; v2 SHA-256 <code>${escapeHtml(summary.v2Sha256)}</code>` : ""}</div>
  <div>Audit review artifact generated by ClearSheet. Intended for internal model review and sign-off documentation.</div>
</footer>
</body>
</html>`;
}
