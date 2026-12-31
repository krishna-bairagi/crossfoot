/**
 * Crossfoot Core Types — Exact-Decimal BigInt Financial Engine,
 * Rounding-Interval Proofs, PDF Spatial Geometry, XLSX AST Audit & Tie-Out.
 */

export const CROSSFOOT_VERSION = "16.0.0";

/** Fixed-point BigInt scale: 1.000000 = 1_000_000n micro-units (zero IEEE-754 drift). */
export const DECIMAL_SCALE = 1_000_000n;
export const DECIMAL_SCALE_DIGITS = 6;

export type RoundingMode =
  | "half-away-from-zero"
  | "half-up"
  | "half-to-even"
  | "truncate";

export type NumberLocale = "US" | "EU" | "AUTO";

export interface RoundingInterval {
  /** Lower bound in micro-units (10^6 per 1.0) */
  lo: bigint;
  /** Upper bound in micro-units (10^6 per 1.0) */
  hi: bigint;
  loInclusive: boolean;
  hiInclusive: boolean;
}

export interface ParsedFinancialNumber {
  raw: string;
  /** Exact parsed value in micro-units, already multiplied by suffix & banner scale */
  valueMicro: bigint;
  /** Unscaled mantissa value in micro-units before K/M/B or banner multiplier */
  displayedValueMicro: bigint;
  /** Quantum of 1 ULP in displayed precision, scaled to actual units (in micro-units) */
  unitStepMicro: bigint;
  /** Effective scale multiplier applied (1, 1000, 1_000_000, 1_000_000_000) */
  scaleMultiplier: bigint;
  displayedDecimals: number;
  isPercent: boolean;
  isBps: boolean;
  isZeroDash: boolean;
  isNegativeParen: boolean;
  currency?: string;
  localeUsed: "US" | "EU";
  strippedSuperscript?: string;
  /** Precomputed rounding interval under the requested RoundingMode */
  interval: RoundingInterval;
  /** RT10-02: When true (e.g. iXBRL facts with explicit XBRL scale/decimals), do not reparse `raw` in `runCrossfootAudit` */
  preserveExactInterval?: boolean;
}

export interface PdfBBox {
  /** 1-indexed page number */
  page: number;
  /** Normalized canonical top-left coordinates in PDF points (origin top-left after CropBox + /Rotate!) */
  x: number;
  y: number;
  w: number;
  h: number;
  /** Page dimensions in canonical rotated points */
  pageWidth: number;
  pageHeight: number;
}

export interface PdfNumericCell {
  id: string;
  page: number;
  rowIndex: number;
  colIndex: number;
  rowLabel: string;
  colHeader: string;
  rawText: string;
  parsed: ParsedFinancialNumber;
  bbox: PdfBBox;
  /** Scale multiplier inferred from table banner or row-level override (e.g. EPS = 1) */
  appliedScale: bigint;
  scaleSource: "suffix" | "banner" | "row_override" | "none";
  isSubtotal: boolean;
  isTotal: boolean;
  underlineKind: "none" | "single" | "double";
  extractionConfidence: "EXACT" | "ASSUMED_UNIT" | "MANUAL_SNIP";
}

export interface PdfTableRow {
  rowIndex: number;
  label: string;
  labelBBox?: PdfBBox;
  isSubtotal: boolean;
  isTotal: boolean;
  underlineKind: "none" | "single" | "double";
  rowScaleOverride?: bigint;
  cells: PdfNumericCell[];
}

export interface PdfExtractedTable {
  id: string;
  page: number;
  title: string;
  bannerScale: bigint;
  bannerText?: string;
  headers: string[];
  rows: PdfTableRow[];
}

export interface PdfNarrativeClaim {
  id: string;
  page: number;
  label: string;
  contextSnippet: string;
  rawText: string;
  parsed: ParsedFinancialNumber;
  bbox: PdfBBox;
}

export interface PdfExtractionResult {
  fileName: string;
  sha256Hex: string;
  pageCount: number;
  isScannedOrLowText: boolean;
  scannedPages: number[];
  brokenCmapPages: number[];
  detectedLocale: "US" | "EU";
  tables: PdfExtractedTable[];
  narrativeClaims: PdfNarrativeClaim[];
  allNumericCells: PdfNumericCell[];
  warnings: string[];
}

export interface XlsxCellModel {
  sheet: string;
  address: string; // e.g. "B12"
  row: number; // 1-indexed
  col: number; // 1-indexed
  rawType: "number" | "string" | "formula" | "boolean" | "error" | "empty";
  formula?: string;
  /** Cached value stored in `<v>` */
  cachedValue?: number | string | boolean | null;
  /** Independently evaluated value from MIT-safe AST evaluator */
  evaluatedValue?: number | string | boolean | null;
  /** Exact micro-unit value for numeric cells */
  valueMicro?: bigint;
  /** Number format code (e.g. `#,##0.0,,"M"`) */
  numFmt?: string;
  /** Display scale implied by Excel custom numFmt commas (1, 1000, 1_000_000) */
  numFmtScale: bigint;
  isPercentFmt: boolean;
  /** RT64-02: True when CSV/XLSX cell uses basis-points format ("bps") */
  isBpsFmt?: boolean;
  /** RT64-02: True when CSV token already applied an inline K/M/B/T suffix scale */
  inlineSuffixScaled?: boolean;
  /** RT64-02: True when CSV token was a zero-dash placeholder ("—", "–", "-") */
  isZeroDash?: boolean;
  /** RT14-01: True when cell uses a built-in (14..22, 45..47) or custom date/time number format */
  isDateFmt?: boolean;
  staleCheckStatus: "OK" | "STALE_CACHE" | "STALE_CHECK_UNSUPPORTED" | "EVAL_ERROR" | "N/A";
  rowLabel?: string;
  colHeader?: string;
}

export interface XlsxSheetModel {
  name: string;
  hidden: boolean;
  rowCount: number;
  colCount: number;
  cells: Map<string, XlsxCellModel>; // key: "B12"
  headersByCol: Map<number, string>;
  labelsByRow: Map<number, string>;
  /** RT11-09: Hidden 1-indexed row numbers for SUBTOTAL(109, ...) parity in What-If sensitivity */
  hiddenRows?: Set<number>;
}

export type XlsxStructuralFindingKind =
  | "SKIPPED_TRAILING_ROW"
  | "HARDCODED_OVERRIDE"
  | "DOUBLE_COUNTED_SUBTOTAL"
  | "FORMULA_PATTERN_BREAK"
  | "STALE_CACHED_VALUE"
  | "FORMULA_ERROR"
  | "CIRCULAR_REFERENCE"
  | "VOLATILE_FUNCTION"
  | "MAGIC_CONSTANT_IN_FORMULA";

export interface XlsxStructuralFinding {
  id: string;
  kind: XlsxStructuralFindingKind;
  severity: "RED" | "AMBER";
  sheet: string;
  address: string;
  rowLabel: string;
  formula?: string;
  title: string;
  detail: string;
  expectedValueMicro?: bigint;
  actualValueMicro?: bigint;
  deltaMicro?: bigint;
}

export interface XlsxWorkbookModel {
  fileName: string;
  sha256Hex: string;
  sheets: XlsxSheetModel[];
  definedNames: Map<string, string>;
  structuralFindings: XlsxStructuralFinding[];
  unsupportedFormulaCount: number;
  warnings: string[];
}

export type TieOutClassification =
  | "EXACT_MATCH"
  | "ROUNDING_PLAUSIBLE"
  | "ROUNDING_TIEBREAK_BOUNDARY"
  | "SIGN_FLIP"
  | "UNIT_SCALE_FLIP"
  | "TRANSPOSITION_MOD9"
  | "MATERIAL_BREAK"
  | "IMMATERIAL_VARIANCE"
  | "UNMATCHED_PDF";

export type AuditSeverity = "RED" | "AMBER" | "GREEN";

export interface TieOutResult {
  id: string;
  severity: AuditSeverity;
  classification: TieOutClassification;
  matchMethod: "MANUAL_SNIP" | "MAPPING_RECIPE" | "EXACT_LABEL" | "SYNONYM" | "NUMERIC_FINGERPRINT" | "UNMATCHED";
  label: string;
  period?: string;
  pdfPage: number;
  pdfRaw: string;
  pdfBBox: PdfBBox;
  pdfValueMicro: bigint;
  pdfInterval: RoundingInterval;
  pdfScale: bigint;
  excelSheet?: string;
  excelAddress?: string;
  excelFormula?: string;
  excelRowLabel?: string;
  excelValueMicro?: bigint;
  /** Exact delta = pdfValueMicro - excelValueMicro */
  deltaMicro?: bigint;
  /** Minimum distance strictly outside rounding interval (0n if rounding-compatible!) */
  outsideRoundingMicro?: bigint;
  /** Percent delta in basis points (e.g. -620 = -6.20%) */
  deltaBps?: number;
  proofSummary: string;
  explanation: string;
}

export interface FootingCheckResult {
  id: string;
  severity: AuditSeverity;
  kind:
    | "VERTICAL_FOOTING"
    | "HORIZONTAL_CROSSFOOT"
    | "BALANCE_SHEET_IDENTITY"
    | "CASH_FLOW_TIE"
    | "INCOME_STATEMENT_IDENTITY";
  page: number;
  tableId?: string;
  title: string;
  reportedTotalMicro: bigint;
  computedInterval: RoundingInterval;
  outsideRoundingMicro: bigint;
  proofSummary: string;
  bbox?: PdfBBox;
}

export interface ReviewerSignOff {
  findingId: string;
  decision: "APPROVED" | "DISMISSED" | "FLAGGED_FOR_CLIENT";
  initials: string;
  note: string;
  timestampIso: string;
}

export interface MappingRecipeEntry {
  pdfLabelNormalized: string;
  pdfPeriodNormalized?: string;
  excelSheet: string;
  excelAddress: string;
}

export interface MappingRecipe {
  schemaVersion: "crossfoot.recipe.v1";
  name: string;
  createdAtIso: string;
  roundingMode: RoundingMode;
  materialityMicro: bigint;
  materialityBps?: number;
  entries: MappingRecipeEntry[];
}

export interface EngagementMetadata {
  clientName?: string;
  engagementPeriod?: string;
  preparedBy?: string;
  reviewer?: string;
}

export interface CrossfootAuditOptions {
  roundingMode?: RoundingMode;
  locale?: NumberLocale;
  /** Materiality threshold in micro-units (e.g. $1,000 = 1000n * DECIMAL_SCALE; default $0 = 0n) */
  materialityMicro?: bigint;
  /** Optional relative materiality in basis points (e.g. 50 = 0.50%) */
  materialityBps?: number;
  /** Optional interactive per-table scale overrides keyed by `table.id` (e.g. `{ "p1_t1": 1000n }`) */
  tableScaleOverrides?: Record<string, bigint>;
  engagement?: EngagementMetadata;
  recipe?: MappingRecipe;
  manualSnips?: Array<{
    id: string;
    label: string;
    pdfPage: number;
    pdfRaw: string;
    pdfBBox: PdfBBox;
    pdfScale?: bigint;
    excelSheet: string;
    excelAddress: string;
  }>;
}

export interface CrossfootReport {
  toolVersion: string;
  generatedAtIso: string;
  roundingMode: RoundingMode;
  materialityMicro: bigint;
  materialityBps?: number;
  pdfFileName: string;
  pdfSha256Hex: string;
  xlsxFileName: string;
  xlsxSha256Hex: string;
  isScannedPdf: boolean;
  scannedPages: number[];
  engagement?: EngagementMetadata;
  summary: {
    totalChecks: number;
    redBreaks: number;
    amberReviews: number;
    greenVerified: number;
    roundingCompatibleCount: number;
    xlsxStructuralIssues: number;
    footingBreaks: number;
    totalMaterialVarianceMicro: bigint;
  };
  tieOuts: TieOutResult[];
  footingChecks: FootingCheckResult[];
  xlsxFindings: XlsxStructuralFinding[];
  signOffs: ReviewerSignOff[];
  warnings: string[];
  elapsedMs: number;
}

export interface RolloverDiffItem {
  label: string;
  kind: "PRIOR_RESTATED" | "PERSISTENT_OVERRIDE" | "NEW_BREAK" | "RESOLVED_BREAK";
  severity: "RED" | "AMBER" | "GREEN";
  priorSummary: string;
  currentSummary: string;
}

export interface RolloverDiffResult {
  priorPackName: string;
  currentPackName: string;
  items: RolloverDiffItem[];
}

export interface CrossPdfConflict {
  id: string;
  severity: "RED" | "AMBER";
  matchBasis: "SAME_EXCEL_CELL" | "SAME_CONCEPT_PERIOD";
  label: string;
  period?: string;
  excelRef?: string;
  docAFileName: string;
  docAPage: number;
  docARaw: string;
  docAValueMicro: bigint;
  docBFileName: string;
  docBPage: number;
  docBRaw: string;
  docBValueMicro: bigint;
  outsideRoundingMicro: bigint;
  proofSummary: string;
}

export interface BinderAuditReport {
  toolVersion: string;
  generatedAtIso: string;
  roundingMode: RoundingMode;
  materialityMicro: bigint;
  materialityBps?: number;
  xlsxFileName: string;
  xlsxSha256Hex: string;
  engagement?: EngagementMetadata;
  summary: {
    pdfCount: number;
    totalChecks: number;
    totalRedBreaks: number;
    totalAmberReviews: number;
    totalGreenVerified: number;
    crossPdfConflicts: number;
    xlsxStructuralIssues: number;
    totalMaterialVarianceMicro: bigint;
  };
  documents: CrossfootReport[];
  crossPdfConflicts: CrossPdfConflict[];
  elapsedMs: number;
}

export type ModelDiffKind =
  | "FORMULA_HARDCODED"
  | "ERROR_INTRODUCED"
  | "FORMULA_CHANGED"
  | "VALUE_CHANGED"
  | "ADDED_SHEET"
  | "REMOVED_SHEET"
  | "ADDED_CELL"
  | "REMOVED_CELL";

export interface ModelDiffItem {
  id: string;
  severity: AuditSeverity;
  kind: ModelDiffKind;
  sheet: string;
  address: string;
  rowLabel: string;
  priorDisplay: string;
  currentDisplay: string;
  priorFormula?: string;
  currentFormula?: string;
  deltaMicro?: bigint;
  deltaBps?: number;
  summary: string;
}

export interface ModelDiffReport {
  toolVersion: string;
  generatedAtIso: string;
  priorFileName: string;
  priorSha256Hex: string;
  currentFileName: string;
  currentSha256Hex: string;
  materialityMicro: bigint;
  materialityBps: number;
  truncated: boolean;
  summary: {
    totalChanges: number;
    redCount: number;
    amberCount: number;
    greenCount: number;
    formulaHardcodedCount: number;
    errorIntroducedCount: number;
    formulaChangedCount: number;
    valueChangedCount: number;
    sheetChangesCount: number;
    totalAbsDeltaMicro: bigint;
  };
  items: ModelDiffItem[];
  elapsedMs: number;
}

export type PdfDiffKind =
  | "SIGN_FLIPPED"
  | "SCALE_CHANGED"
  | "FOOTING_REGRESSION"
  | "VALUE_CHANGED"
  | "LINE_REMOVED"
  | "LINE_ADDED";

export interface PdfDiffItem {
  id: string;
  severity: AuditSeverity;
  kind: PdfDiffKind;
  label: string;
  period?: string;
  priorPage?: number;
  currentPage?: number;
  priorRaw?: string;
  currentRaw?: string;
  priorValueMicro?: bigint;
  currentValueMicro?: bigint;
  deltaMicro?: bigint;
  deltaBps?: number;
  summary: string;
}

export interface PdfDiffReport {
  toolVersion: string;
  generatedAtIso: string;
  priorFileName: string;
  priorSha256Hex: string;
  currentFileName: string;
  currentSha256Hex: string;
  materialityMicro: bigint;
  materialityBps: number;
  truncated: boolean;
  /** RT6-03: Surface scanned / low-text / broken-CMap warnings instead of silent false-green 0 diffs! */
  priorScannedPages: number[];
  currentScannedPages: number[];
  warnings: string[];
  summary: {
    totalChanges: number;
    redCount: number;
    amberCount: number;
    greenCount: number;
    signFlippedCount: number;
    scaleChangedCount: number;
    valueChangedCount: number;
    footingRegressionCount: number;
    linesAddedCount: number;
    linesRemovedCount: number;
    totalAbsDeltaMicro: bigint;
  };
  items: PdfDiffItem[];
  elapsedMs: number;
}

export interface ShareManifestV1 {
  v: 1;
  t: string; // generatedAtIso
  rm: RoundingMode;
  pf: string; // pdfFileName
  ph: string; // pdfSha256Hex (first 16 or 64)
  xf: string; // xlsxFileName
  xh: string; // xlsxSha256Hex
  s: { r: number; a: number; g: number; f: number; x: number };
  items: Array<{
    id: string;
    sev: AuditSeverity;
    cls: string;
    lbl: string;
    pg: number;
    pr: string;
    ex?: string;
    pf: string;
    so?: { d: string; i: string; n: string };
    /** Optional client-side cropped PDF evidence snippet (`data:image/webp|png;base64,...`, <=64KB) */
    img?: string;
  }>;
}
