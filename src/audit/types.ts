export type ScalarValue = string | number | boolean | null;

export type SheetVisibility = "visible" | "hidden" | "veryHidden";

export type CellFormatKind =
  | "general"
  | "number"
  | "currency"
  | "percent"
  | "date"
  | "text";

export type EvaluationStatus =
  | "verified"
  | "unsupported"
  | "unsupported_dependency"
  | "external_dependency"
  | "volatile"
  | "budget_exceeded"
  | "excel_error"
  | "evaluation_error";

export type ParsedCell = {
  addr: string;
  col: number; // 1-based
  row: number; // 1-based
  type: "number" | "string" | "boolean" | "error" | "blank";
  value: ScalarValue;
  formula?: string; // without leading '='
  isArrayFormula?: boolean;
  isSharedFormula?: boolean;
  hasCachedValue: boolean;
  cachedValue: ScalarValue;
  errorCode?: string;
  numFmtId?: number;
  formatKind: CellFormatKind;
  bold?: boolean;
};

export type MergedRange = {
  ref: string;
  startCol: number;
  startRow: number;
  endCol: number;
  endRow: number;
};

export type ParsedSheet = {
  name: string;
  index: number;
  visibility: SheetVisibility;
  maxRow: number;
  maxCol: number;
  cells: Record<string, ParsedCell>; // keyed by uppercase A1
  mergedRanges: MergedRange[];
  hiddenRows: number[];
  hiddenCols: number[];
};

export type ParsedWorkbook = {
  fileName: string;
  format: "xlsx" | "csv" | "tsv";
  sha256: string;
  byteLength: number;
  date1904: boolean;
  calcMode: "auto" | "manual" | "autoNoTable" | "unknown";
  iterate: boolean;
  externalLinks: string[];
  sheets: ParsedSheet[];
  cellCount: number;
  formulaCount: number;
  parserVersion: string;
};

export type FindingSeverity = "blocker" | "high" | "medium" | "info";

export type FindingCategory =
  | "cached_excel_error"
  | "circular_ref"
  | "formula_replaced_by_hardcode"
  | "suspected_hardcoded_override"
  | "formula_plug"
  | "external_link"
  | "stale_cache"
  | "cache_unavailable"
  | "hidden_sheet"
  | "merged_formula_hazard"
  | "date_epoch_mismatch"
  | "date_epoch_1904"
  | "ambiguous_alignment";

export type FindingDisposition = "open" | "approved_intentional" | "needs_fix";

export type AuditFinding = {
  id: string;
  severity: FindingSeverity;
  category: FindingCategory;
  sheet: string;
  cell?: string; // e.g. "D14" or range
  title: string;
  detail: string;
  formula?: string;
  expectedFormula?: string;
  cachedValue?: ScalarValue;
  evaluatedValue?: ScalarValue;
  confidence?: number;
  disposition: FindingDisposition;
  rationale?: string;
};

export type EvaluationCoverage = {
  totalFormulas: number;
  verifiedCount: number;
  unsupportedCount: number;
  unsupportedDependencyCount: number;
  externalCount: number;
  volatileCount: number;
  budgetExceededCount: number;
  excelErrorCount: number;
  evaluationErrorCount: number;
};

export type AlignmentConfidence =
  | "explicit"
  | "unique_key"
  | "anchored"
  | "ambiguous"
  | "coordinate_fallback";

export type FormulaEquivalence =
  | "exact_match"
  | "structurally_equivalent"
  | "changed_dependency_set"
  | "changed_expression"
  | "indeterminate";

export type MaterialityPolicy = {
  minAbsDelta: number;
  minPctDelta: number; // fraction, e.g. 0.01 = 1%
  mode: "AND" | "OR";
};

export type SheetAlignmentInfo = {
  v1Sheet: string | null;
  v2Sheet: string | null;
  status: "matched" | "mapped" | "added" | "removed";
  keyColumn: number | null;
  rowsMatched: number;
  rowsInserted: number;
  rowsDeleted: number;
  ambiguousRows: number;
  confidence: AlignmentConfidence;
};

export type VarianceItem = {
  id: string;
  v1Sheet: string;
  v2Sheet: string;
  v1Cell: string;
  v2Cell: string;
  rowLabel: string;
  colLabel: string;
  alignmentConfidence: AlignmentConfidence;
  v1Value: ScalarValue;
  v2Value: ScalarValue;
  v1Formula?: string;
  v2Formula?: string;
  formulaEquivalence?: FormulaEquivalence;
  absDelta: number | null;
  signedDelta: number | null;
  pctDelta: number | null; // null when baseline === 0 and revised !== 0
  pctDisplay: string; // e.g. "+12.5%", "0%", "New / N/A", "Unavailable"
  isMaterial: boolean;
  isFormulaToHardcode: boolean;
  note?: string;
};

export type StructuralChange = {
  id: string;
  kind:
    | "sheet_added"
    | "sheet_removed"
    | "sheet_mapped"
    | "hidden_sheet"
    | "very_hidden_sheet"
    | "rows_inserted"
    | "rows_deleted"
    | "date_epoch_mismatch"
    | "merged_formula_hazard";
  sheet: string;
  detail: string;
  severity: FindingSeverity;
};

export type AuditWorkspaceSummary = {
  workspaceId: string;
  revision: number;
  mode: "single" | "diff";
  v1FileName: string;
  v2FileName?: string;
  v1Sha256: string;
  v2Sha256?: string;
  sheetCount: number;
  cellCount: number;
  formulaCount: number;
  evaluationCoverage: EvaluationCoverage;
  materiality: MaterialityPolicy;
  sheetMappings: Record<string, string>; // v1Sheet -> v2Sheet
  keyColumns: Record<string, number>; // v2Sheet -> 1-based col
  counts: {
    totalFindings: number;
    openBlockers: number;
    openHigh: number;
    openMedium: number;
    approvedOverrides: number;
    needsFix: number;
    materialVariances: number;
    immaterialVariances: number;
    ambiguousVariances: number;
    structuralChanges: number;
  };
  netMaterialDelta: number;
  technicalReadiness: "blocked" | "review_needed" | "ready";
  reviewerSignOff: {
    status: "pending" | "ready" | "conditional" | "blocked";
    authorRole?: string;
    note?: string;
    updatedAt?: string;
  };
  truncated: {
    findingsCapped: boolean;
    variancesCapped: boolean;
  };
};

export type ActionProposalKind =
  | "override_disposition"
  | "sheet_alignment"
  | "materiality_threshold"
  | "signoff_note";

export type ActionProposal = {
  id: string;
  workspaceId: string;
  sourceRevision: number;
  kind: ActionProposalKind;
  args: Record<string, ScalarValue>;
  summary: string;
  status: "pending" | "applied" | "dismissed" | "expired";
  createdAt: string;
  expiresAt: string;
};

export type DecisionRecord = {
  id: string;
  proposalId: string;
  revision: number;
  decision: "apply" | "dismiss";
  kind: ActionProposalKind;
  summary: string;
  args: Record<string, ScalarValue>;
  createdAt: string;
};

export type ReportCell =
  | {
      kind: "literal";
      value: ScalarValue;
      format?: "currency" | "percent" | "number" | "date";
      bold?: boolean;
    }
  | {
      kind: "report_formula";
      formula: string; // without leading '='
      cachedValue: string | number | boolean;
      format?: "currency" | "percent" | "number" | "date";
      bold?: boolean;
    };

export const AUDIT_PARSER_VERSION = "clearsheet-audit-2.0.0";
export const AUDIT_RULES_VERSION = "rules-2.0.0";

export const DEFAULT_MATERIALITY: MaterialityPolicy = {
  minAbsDelta: 100,
  minPctDelta: 0.01,
  mode: "AND",
};

export const AUDIT_LIMITS = {
  maxFileBytes: 2 * 1024 * 1024, // 2 MB per file
  maxAggregateUploadBytes: 4 * 1024 * 1024, // 4 MB aggregate
  maxDecompressedXmlBytes: 12 * 1024 * 1024, // 12 MB aggregate
  maxZipEntries: 150,
  maxSheets: 32,
  maxCellsPerWorkbook: 25_000,
  maxXmlDepth: 64,
  maxXmlElementsPerWorkbook: 200_000,
  maxFormulaLength: 8_192,
  maxCellTextLength: 32_767,
  maxEvaluatedFormulas: 5_000,
  maxExpandedRefs: 150_000,
  maxCalculatedTextChars: 500_000,
  maxFindings: 1_000,
  maxVariances: 2_000,
  maxChatMessageChars: 2_000,
  maxChatTurnsPerWorkspace: 25,
  workspaceTtlMs: 24 * 60 * 60 * 1000,
} as const;
