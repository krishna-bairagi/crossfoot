/**
 * Crossfoot v3.6.0 — Institutional ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue Rollforward,
 * RPO / Billings Waterfall, Contract Asset & Multi-Element SSP Allocation Audit Engine (Round 26 Hardened)!
 *
 * Deterministically audits SaaS & Enterprise Big 4 ASC 606 / IFRS 15 revenue workpapers (both vertical
 * period-row AND horizontal period-column layouts + multi-element SSP allocation schedules):
 *  1. Deferred Revenue Rollforward & Inter-Period Carryforward (`DEFERRED_REV_ROLLFORWARD`):
 *     Ending Deferred Revenue === Beginning Deferred Revenue + Billings - Recognized Revenue + ΔContract Asset (+ Adj),
 *     plus signed Beg(t) === End(t-1) (excluding summary rollup columns — RT26-06!) and non-negativity proof!
 *  2. Calculated Billings Reconciliation (`BILLINGS_RECONCILIATION`):
 *     Reported Billings === Recognized Revenue + ΔDeferred Revenue - ΔContract Asset (- Adj) (RT26-04!)
 *  3. Remaining Performance Obligations (RPO / cRPO) Waterfall & Floor (`RPO_WATERFALL_BRIDGE`):
 *     - Ending RPO === Beginning RPO + New Bookings - Recognized Revenue - Cancellations (+ RPO Adj) (RT26-05!)
 *     - Current RPO (cRPO) + Non-Current RPO === Total Ending RPO (with strict >= 0 & cRPO <= Total guards!)
 *     - Institutional Floor Proof: Total RPO >= Ending Deferred Revenue (ASC 606-10-50-13!)
 *  4. RPO = Deferred Revenue + Unbilled Backlog Bridge (`RPO_DEFERRED_BACKLOG_BRIDGE`):
 *     Total Ending RPO === Ending Deferred Revenue + Unbilled Backlog (Contracted Not Yet Billed)!
 *  5. Current / Non-Current Deferred Revenue Split (`DEFERRED_REV_SHORT_LONG_SPLIT`):
 *     Current (Short-Term) DefRev + Non-Current (Long-Term) DefRev === Total Ending DefRev (non-negative & Current <= Total!)
 *  6. ASC 606-10-32-31 Relative Standalone Selling Price (SSP) Allocation (`ASC606_SSP_ALLOCATION`):
 *     Proves Sum(Allocated Transaction Price) === Total Transaction Price, non-negative/positive SSPs (RT26-14!),
 *     and each performance obligation's Allocated Price === Total Transaction Price * (SSP_i / Sum(SSP))!
 *  7. Contract Asset / Unbilled AR Rollforward (`CONTRACT_ASSET_ROLLFORWARD`):
 *     Ending Contract Asset === Beginning Contract Asset + Unbilled Revenue Recognized - Transferred to Billed AR!
 *  8. Fail-closed `REVREC_EVAL_ERROR` halting across schedule cells & strict non-RevRec / 3-statement exclusion (RT26-13!)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type RevRecCheckKind =
  | "DEFERRED_REV_ROLLFORWARD"
  | "BILLINGS_RECONCILIATION"
  | "RPO_WATERFALL_BRIDGE"
  | "RPO_DEFERRED_BACKLOG_BRIDGE"
  | "DEFERRED_REV_SHORT_LONG_SPLIT"
  | "ASC606_SSP_ALLOCATION"
  | "CONTRACT_ASSET_ROLLFORWARD"
  | "REVREC_EVAL_ERROR";

export type RevRecCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface RevRecCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RevRecAuditCheck {
  id: string;
  kind: RevRecCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: RevRecCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: RevRecCellRef[];
}

export interface RevRecPeriodSnapshot {
  period: string;
  periodIndex: number;
  beginningDeferredRev?: number;
  billings?: number;
  recognizedRevenue?: number;
  deferredRevAdjustment?: number;
  endingDeferredRev?: number;
  currentDeferredRev?: number;
  nonCurrentDeferredRev?: number;
  beginningRpo?: number;
  newBookings?: number;
  rpoAdjustment?: number;
  endingRpo?: number;
  currentRpo?: number;
  nonCurrentRpo?: number;
  unbilledBacklog?: number;
  beginningContractAsset?: number;
  unbilledRevRecognized?: number;
  transferredToAr?: number;
  endingContractAsset?: number;
  refs: RevRecCellRef[];
}

export interface SspObligationRow {
  obligation: string;
  ssp: number;
  allocatedPrice: number;
  expectedAllocatedPrice: number;
  sspWeightPct: number;
  refs: RevRecCellRef[];
}

export interface RevRecSummaryMetrics {
  standardLabel: "ASC 606 / IFRS 15";
  periodCount: number;
  latestPeriod?: string;
  totalRecognizedRevenue?: number;
  totalBillings?: number;
  latestEndingDeferredRev?: number;
  latestEndingRpo?: number;
  latestCurrentRpo?: number;
  latestUnbilledBacklog?: number;
  latestEndingContractAsset?: number;
  bookToBillRatio?: number;
  sspObligationCount: number;
  sspTotalTransactionPrice?: number;
}

export interface RevRecAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: RevRecSummaryMetrics;
  schedule: RevRecPeriodSnapshot[];
  sspAllocations: SspObligationRow[];
  checks: RevRecAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface RevRecAuditOptions {
  materiality?: number;
}

type RevRecSeriesKey =
  | "BEG_DEF_REV"
  | "BILLINGS"
  | "RECOGNIZED_REV"
  | "DEF_REV_ADJ"
  | "DEF_REV_CREDIT_MEMO"
  | "END_DEF_REV"
  | "CURRENT_DEF_REV"
  | "NON_CURRENT_DEF_REV"
  | "BEG_RPO"
  | "NEW_BOOKINGS"
  | "RPO_ADJ"
  | "RPO_CANCEL"
  | "END_RPO"
  | "CURRENT_RPO"
  | "NON_CURRENT_RPO"
  | "UNBILLED_BACKLOG"
  | "BEG_CONTRACT_ASSET"
  | "UNBILLED_REV_REC"
  | "TRANSFERRED_TO_AR"
  | "END_CONTRACT_ASSET";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";

interface ExtractedCell {
  value: number;
  rawNumber: number;
  ref: RevRecCellRef;
  extraRefs?: RevRecCellRef[];
}

const SHEET_STRONG_REVREC_HINT_RE =
  /\b(asc\s*606|ifrs\s*15|rev(?:enue)?\s+rec(?:ognition)?|deferred\s+rev(?:enue)?\s+(?:roll|sched|water|bridge)|rpo\s+(?:sched|water|bridge)|billings\s+water|ssp\s+alloc|contract\s+liabilit)\b/i;
const ZERO_PERIOD_RE = /^(?:0|period\s*0|year\s*0|yr\s*0|opening|commencement|inception)\b/i;
const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
}

function formatMoney(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.005 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

function detectSheetScaleMultiplier(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (
    /\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(
      lower,
    )
  ) {
    return 1_000_000_000;
  }
  if (
    /\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(
      lower,
    )
  ) {
    return 1_000_000;
  }
  if (
    /\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

// RT26-21: Scope currency detection to top-5 banner/header cells so memo footnotes mentioning `EUR` don't flip a USD schedule!
function detectSheetCurrency(bannerText: string): string {
  if (/\bEUR\b|€/.test(bannerText)) return "EUR";
  if (/\bGBP\b|£/.test(bannerText)) return "GBP";
  return "USD";
}

function getPeriodGranularity(raw: string): PeriodGranularity | null {
  const s = normLabel(raw);
  if (!s) return null;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]+\d{2,4}$/i.test(s)) return "MONTH";
  if (/^(?:month|mo|m)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "MONTH";
  if (/^q[1-4](?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s) || /^(?:q|qtr|quarter)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "QUARTER";
  if (/^(?:h[12]|ytd)(?:\s*['’]?\d{2,4})?$/i.test(s)) return "HALF";
  if (/^(?:fy\s*)?20\d{2}[ae]?$/i.test(s) || /^(?:year|yr|fy)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "YEAR";
  if (/^(?:period|per)\s*\d+$/i.test(s)) return "GENERIC";
  return null;
}

function isPeriodLabel(raw: string): boolean {
  return getPeriodGranularity(raw) !== null;
}

const ACCUMULATED_ADJUSTMENT_KEYS = new Set<RevRecSeriesKey>([
  "DEF_REV_ADJ",
  "DEF_REV_CREDIT_MEMO",
  "RPO_ADJ",
  "RPO_CANCEL",
]);

function classifyRevRecSeriesLabel(rawLabel: string): RevRecSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // Check NON_CURRENT before CURRENT (since `-` creates a word boundary before `current`!)
  if (/\b(non[\s-]?current|long[\s-]?term)\s+(?:deferred\s+rev(?:enue)?|contract\s+liabilit|unearned\s+rev(?:enue)?)/.test(s)) {
    return "NON_CURRENT_DEF_REV";
  }
  if (/\b(current|short[\s-]?term)\s+(?:deferred\s+rev(?:enue)?|contract\s+liabilit|unearned\s+rev(?:enue)?)/.test(s)) {
    return "CURRENT_DEF_REV";
  }

  if (/\b(non[\s-]?current|long[\s-]?term)\s+(?:rpo|remaining\s+performance\s+obligations?)\b|\bncrpo\b/.test(s)) {
    return "NON_CURRENT_RPO";
  }
  if (/\b(current|short[\s-]?term)\s+(?:rpo|remaining\s+performance\s+obligations?)\b|\bcrpo\b/.test(s)) {
    return "CURRENT_RPO";
  }

  // Deferred Revenue / Contract Liability rollforward
  if (/\b(beg(?:inning)?|opening|start(?:ing)?)\s+(?:deferred\s+rev(?:enue)?|contract\s+liabilit|unearned\s+rev(?:enue)?)/.test(s)) {
    return "BEG_DEF_REV";
  }
  if (
    /\b(end(?:ing)?|closing)\s+(?:deferred\s+rev(?:enue)?|contract\s+liabilit|unearned\s+rev(?:enue)?)/.test(s) ||
    /^total\s+(?:deferred\s+rev(?:enue)?|contract\s+liabilit|unearned\s+rev(?:enue)?)/.test(s)
  ) {
    return "END_DEF_REV";
  }
  // RT26-05: Split subtractive credit memos/refunds from signed FX/acquisition adjustments
  if (/\b(credit\s+memos?|refunds?|billing\s+credits?|deferred\s+rev(?:enue)?\s+churn)\b/.test(s)) {
    return "DEF_REV_CREDIT_MEMO";
  }
  if (/\b(deferred\s+rev(?:enue)?|contract\s+liabilit)\s+(?:fx|adj(?:ustment)?|other|acq(?:uisition)?|reclass)/.test(s)) {
    return "DEF_REV_ADJ";
  }

  // RPO Waterfall
  if (/\b(beg(?:inning)?|opening|start(?:ing)?)\s+(?:rpo|remaining\s+performance\s+obligations?)\b/.test(s)) {
    return "BEG_RPO";
  }
  if (
    /\b(end(?:ing)?|closing)\s+(?:rpo|remaining\s+performance\s+obligations?)\b/.test(s) ||
    /^total\s+(?:rpo|remaining\s+performance\s+obligations?)\b/.test(s)
  ) {
    return "END_RPO";
  }
  // RT26-05: Separate inherently subtractive cancellations/de-bookings from signed RPO FX adjustments!
  if (/\b(rpo\s+cancel(?:lation)?s?|contract\s+cancel(?:lation)?s?|de[\s-]?bookings?|rpo\s+churn)\b/.test(s)) {
    return "RPO_CANCEL";
  }
  if (/\b(rpo\s+(?:fx|adj(?:ustment)?|other|acq(?:uisition)?))\b/.test(s)) {
    return "RPO_ADJ";
  }
  if (/\b(unbilled\s+backlog|unbilled\s+rpo|contracted\s+not\s+yet\s+billed|unbilled\s+contract\s+backlog)\b/.test(s)) {
    return "UNBILLED_BACKLOG";
  }
  if (/\b(new\s+bookings?|total\s+bookings?|contract\s+additions?|net\s+new\s+bookings?|tcv\s+bookings?|rpo\s+additions?)\b/.test(s)) {
    return "NEW_BOOKINGS";
  }

  // Contract Asset / Unbilled AR Rollforward
  if (/\b(beg(?:inning)?|opening|start(?:ing)?)\s+(?:contract\s+asset|unbilled\s+(?:ar|receivable))/.test(s)) {
    return "BEG_CONTRACT_ASSET";
  }
  if (/\b(end(?:ing)?|closing)\s+(?:contract\s+asset|unbilled\s+(?:ar|receivable))/.test(s)) {
    return "END_CONTRACT_ASSET";
  }
  if (/\b(unbilled\s+rev(?:enue)?\s+(?:recognized|additions?)|contract\s+asset\s+additions?)\b/.test(s)) {
    return "UNBILLED_REV_REC";
  }
  if (/\b(transferred\s+to\s+(?:billed\s+)?(?:ar|receivables?)|billed\s+from\s+contract\s+asset|reclass(?:ified)?\s+to\s+ar)\b/.test(s)) {
    return "TRANSFERRED_TO_AR";
  }

  // Billings & Recognized Revenue
  if (/\b(calculated\s+billings?|total\s+billings?|invoiced\s+billings?|customer\s+billings?|billings?|invoiced)\b/.test(s)) {
    return "BILLINGS";
  }
  if (/\b(recognized\s+rev(?:enue)?|gaap\s+rev(?:enue)?|rev(?:enue)?\s+recognized|subscription\s+rev(?:enue)?|^total\s+rev(?:enue)?$|^rev(?:enue)?$)\b/.test(s)) {
    return "RECOGNIZED_REV";
  }
  return null;
}

function getNumericFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
}): number | null {
  const v =
    cell.evaluatedValue !== undefined
      ? cell.evaluatedValue
      : cell.cachedValue !== undefined
        ? cell.cachedValue
        : cell.rawValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getErrorFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
  rawType?: string;
  staleCheckStatus?: string;
}): string | null {
  const lit = isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue) ?? isErrorVal(cell.rawValue);
  if (lit) return lit;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function getStringFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
}): string | null {
  const v =
    cell.evaluatedValue !== undefined
      ? cell.evaluatedValue
      : cell.cachedValue !== undefined
        ? cell.cachedValue
        : cell.rawValue;
  if (typeof v === "string" && v.trim()) return v.trim();
  return null;
}

function detectSignFactor(values: Array<number | undefined>): 1 | -1 {
  const nonZero = values.filter((v): v is number => v !== undefined && Math.abs(v) > 1e-9);
  if (nonZero.length > 0 && nonZero.every((v) => v < 0)) return -1;
  return 1;
}

function addOrMergeSeriesCell(
  map: Map<RevRecSeriesKey, ExtractedCell>,
  key: RevRecSeriesKey,
  cell: ExtractedCell,
): void {
  const existing = map.get(key);
  if (!existing) {
    map.set(key, cell);
  } else if (ACCUMULATED_ADJUSTMENT_KEYS.has(key)) {
    // RT26-05: Sum multiple adjustment / cancellation columns or rows per period, retaining all refs!
    existing.value += cell.value;
    existing.rawNumber += cell.rawNumber;
    existing.extraRefs = [...(existing.extraRefs ?? []), cell.ref];
  }
}

function allCellRefs(c?: ExtractedCell): RevRecCellRef[] {
  if (!c) return [];
  return [c.ref, ...(c.extraRefs ?? [])];
}

interface ParsedSspRow {
  obligation: string;
  ssp: ExtractedCell;
  allocated: ExtractedCell;
}

interface ParsedSheetRevRecData {
  sheetName: string;
  currency: string;
  scale: number;
  sheetText: string;
  periods: {
    period: string;
    periodIndex: number;
    granularity: PeriodGranularity;
    isRollupSummary: boolean;
    values: Map<RevRecSeriesKey, ExtractedCell>;
  }[];
  sspRows: ParsedSspRow[];
  declaredTransactionPrice?: ExtractedCell;
  evalErrors: { ref: RevRecCellRef; err: string }[];
  score: number;
}

function parseSheetForRevRec(sh: XlsxSheetModel): ParsedSheetRevRecData {
  const rowsMap = new Map<number, { col: number; address: string; cell: any }[]>();
  const textSnippets: string[] = [sh.name];
  const bannerSnippets: string[] = [sh.name];

  for (const c of sh.cells.values()) {
    const arr = rowsMap.get(c.row) ?? [];
    arr.push({ col: c.col, address: c.address, cell: c });
    rowsMap.set(c.row, arr);
    const s = getStringFromCell(c);
    if (s) {
      if (textSnippets.length < 400) textSnippets.push(s);
      if (c.row <= 5 && bannerSnippets.length < 40) bannerSnippets.push(s);
    }
  }
  for (const arr of rowsMap.values()) arr.sort((a, b) => a.col - b.col);

  const sheetText = textSnippets.join(" | ");
  const bannerText = bannerSnippets.join(" | ");
  const scale = detectSheetScaleMultiplier(bannerText);
  const currency = detectSheetCurrency(bannerText);

  const evalErrors: { ref: RevRecCellRef; err: string }[] = [];
  const seenErrAddrs = new Set<string>();
  const pushErr = (address: string, label: string | undefined, err: string) => {
    const key = `${sh.name}!${address}`;
    if (seenErrAddrs.has(key)) return;
    seenErrAddrs.add(key);
    evalErrors.push({ ref: { sheet: sh.name, address, label }, err });
  };

  const sortedRowNums = [...rowsMap.keys()].sort((a, b) => a - b);

  // 1) Detect optional ASC 606 Multi-Element SSP Allocation Table FIRST so vertical period parser stops before it (RT26-11)!
  const sspRows: ParsedSspRow[] = [];
  let declaredTransactionPrice: ExtractedCell | undefined;

  let sspHeaderRow = -1;
  let sspCol = -1;
  let allocCol = -1;
  for (const r of sortedRowNums) {
    const rowCells = rowsMap.get(r)!;
    let sc = -1;
    let ac = -1;
    for (const item of rowCells) {
      const s = getStringFromCell(item.cell);
      if (!s) continue;
      const low = normLabel(s).toLowerCase();
      if (/\b(standalone\s+selling\s+price|ssp)\b/.test(low) && !/alloc|%|\bweight\b/.test(low)) sc = item.col;
      if (/\b(allocated\s+(?:transaction\s+)?price|allocated\s+rev(?:enue)?|allocated\s+amount)\b/.test(low)) ac = item.col;
    }
    if (sc >= 0 && ac >= 0) {
      sspHeaderRow = r;
      sspCol = sc;
      allocCol = ac;
      break;
    }
  }

  // RT26-11: Only search for `Total Transaction Price` / `Contract Transaction Price` adjacent to SSP table (avoid stealing unrelated `TCV` KPI cells!)
  if (sspHeaderRow >= 0) {
    for (const r of sortedRowNums) {
      if (r < sspHeaderRow - 5 || r > sspHeaderRow) continue;
      const rowCells = rowsMap.get(r)!;
      for (let i = 0; i < rowCells.length; i++) {
        const s = getStringFromCell(rowCells[i]!.cell);
        if (!s) continue;
        if (/\b(total\s+transaction\s+price|contract\s+transaction\s+price|total\s+contract\s+value)\b/i.test(s)) {
          for (let j = i + 1; j < rowCells.length; j++) {
            const cand = rowCells[j]!;
            const err = getErrorFromCell(cand.cell);
            if (err) {
              pushErr(cand.address, s, err);
              break;
            }
            const num = getNumericFromCell(cand.cell);
            if (num !== null && !declaredTransactionPrice) {
              declaredTransactionPrice = {
                value: num * scale,
                rawNumber: num,
                ref: { sheet: sh.name, address: cand.address, label: normLabel(s) },
              };
              break;
            }
          }
        }
      }
    }

    const minCol = Math.min(sspCol, allocCol);
    const maxCol = Math.max(sspCol, allocCol);
    for (const r of sortedRowNums) {
      if (r <= sspHeaderRow) continue;
      const rowCells = rowsMap.get(r)!;
      const lbl = rowCells
        .filter((x) => x.col < minCol)
        .map((x) => getStringFromCell(x.cell) ?? "")
        .filter(Boolean)
        .join(" ")
        .trim();
      if (/^(?:total|sum|grand\s+total)\b/i.test(lbl)) {
        for (const item of rowCells) {
          if (item.col < minCol || item.col > maxCol) continue;
          const err = getErrorFromCell(item.cell);
          if (err) pushErr(item.address, lbl, err);
        }
        const totAllocCell = rowCells.find((x) => x.col === allocCol);
        const totNum = totAllocCell ? getNumericFromCell(totAllocCell.cell) : null;
        if (totNum !== null && !declaredTransactionPrice && totAllocCell) {
          declaredTransactionPrice = {
            value: totNum * scale,
            rawNumber: totNum,
            ref: { sheet: sh.name, address: totAllocCell.address, label: lbl },
          };
        }
        break;
      }
      const scItem = rowCells.find((x) => x.col === sspCol);
      const acItem = rowCells.find((x) => x.col === allocCol);
      const scErr = scItem ? getErrorFromCell(scItem.cell) : null;
      const acErr = acItem ? getErrorFromCell(acItem.cell) : null;
      if (scErr && scItem) pushErr(scItem.address, lbl || `SSP Row ${r}`, scErr);
      if (acErr && acItem) pushErr(acItem.address, lbl || `SSP Row ${r}`, acErr);
      const scNum = scItem ? getNumericFromCell(scItem.cell) : null;
      const acNum = acItem ? getNumericFromCell(acItem.cell) : null;
      if (scNum === null || acNum === null || !scItem || !acItem) {
        if (sspRows.length > 0 && !lbl) break;
        continue;
      }
      sspRows.push({
        obligation: lbl || `PO #${sspRows.length + 1}`,
        ssp: { value: scNum * scale, rawNumber: scNum, ref: { sheet: sh.name, address: scItem.address, label: `${lbl} — SSP` } },
        allocated: { value: acNum * scale, rawNumber: acNum, ref: { sheet: sh.name, address: acItem.address, label: `${lbl} — Allocated` } },
      });
    }
  }

  // 2A) Try VERTICAL table layout: header row has >= 2 RevRecSeriesKey columns; subsequent rows are periods!
  const verticalPeriods: {
    period: string;
    periodIndex: number;
    granularity: PeriodGranularity;
    isRollupSummary: boolean;
    values: Map<RevRecSeriesKey, ExtractedCell>;
  }[] = [];
  let bestHeaderRow = -1;
  let bestColMap = new Map<number, { key: RevRecSeriesKey; label: string }>();
  for (const r of sortedRowNums) {
    if (r === sspHeaderRow) continue;
    const rowCells = rowsMap.get(r)!;
    const colMap = new Map<number, { key: RevRecSeriesKey; label: string }>();
    for (const item of rowCells) {
      const s = getStringFromCell(item.cell);
      if (!s) continue;
      const sKey = classifyRevRecSeriesLabel(s);
      if (sKey && (ACCUMULATED_ADJUSTMENT_KEYS.has(sKey) || ![...colMap.values()].some((v) => v.key === sKey))) {
        colMap.set(item.col, { key: sKey, label: normLabel(s) });
      }
    }
    if (colMap.size >= 2 && colMap.size > bestColMap.size) {
      bestColMap = colMap;
      bestHeaderRow = r;
    }
  }

  const verticalErrors: { address: string; label?: string; err: string }[] = [];
  if (bestHeaderRow >= 0 && bestColMap.size >= 2) {
    const minSeriesCol = Math.min(...bestColMap.keys());
    let pIdx = 0;
    for (const r of sortedRowNums) {
      if (r <= bestHeaderRow) continue;
      // RT26-11: Stop vertical period table before SSP table / transaction price header block!
      if (sspHeaderRow >= 0 && r >= sspHeaderRow - 1 && verticalPeriods.length > 0) break;
      const rowCells = rowsMap.get(r)!;
      const labelCandidate = rowCells
        .filter((x) => x.col < minSeriesCol)
        .map((x) => getStringFromCell(x.cell) ?? (getNumericFromCell(x.cell) !== null ? String(getNumericFromCell(x.cell)) : ""))
        .filter(Boolean)
        .join(" ")
        .trim();

      if (/^(?:total|sum|grand\s+total|check|subtotal|summary)\b/i.test(labelCandidate)) {
        for (const item of rowCells) {
          const err = getErrorFromCell(item.cell);
          if (err) verticalErrors.push({ address: item.address, label: labelCandidate, err });
        }
        if (verticalPeriods.length > 0 && /^(?:total|grand\s+total|sum)\b/i.test(labelCandidate)) break;
        continue;
      }
      if (ZERO_PERIOD_RE.test(labelCandidate)) continue;

      const values = new Map<RevRecSeriesKey, ExtractedCell>();
      let hasAnyNumeric = false;
      for (const item of rowCells) {
        const err = getErrorFromCell(item.cell);
        if (err) {
          const mappedLbl = bestColMap.get(item.col)?.label ?? "schedule cell";
          verticalErrors.push({ address: item.address, label: `${labelCandidate || `Period ${pIdx + 1}`} ${mappedLbl}`, err });
          continue;
        }
        const mapped = bestColMap.get(item.col);
        if (!mapped) continue;
        const num = getNumericFromCell(item.cell);
        if (num !== null) {
          hasAnyNumeric = true;
          addOrMergeSeriesCell(values, mapped.key, {
            value: num * scale,
            rawNumber: num,
            ref: { sheet: sh.name, address: item.address, label: `${labelCandidate || `Period ${pIdx + 1}`} — ${mapped.label}` },
          });
        }
      }
      if (!hasAnyNumeric) {
        if (verticalPeriods.length > 0) break;
        continue;
      }
      pIdx++;
      const periodStr = labelCandidate || `Period ${pIdx}`;
      verticalPeriods.push({
        period: periodStr,
        periodIndex: pIdx,
        granularity: getPeriodGranularity(periodStr) ?? "GENERIC",
        isRollupSummary: false,
        values,
      });
    }
  }

  // 2B) Try HORIZONTAL table layout: header row has period labels (`Q1 2025`, `FY 2025`, ...), rows are RevRecSeriesKeys!
  let horizontalPeriods: {
    period: string;
    periodIndex: number;
    granularity: PeriodGranularity;
    isRollupSummary: boolean;
    values: Map<RevRecSeriesKey, ExtractedCell>;
  }[] = [];
  let bestPeriodRow = -1;
  let bestPeriodCols: { col: number; label: string; granularity: PeriodGranularity }[] = [];
  for (const r of sortedRowNums) {
    const rowCells = rowsMap.get(r)!;
    const pCols: { col: number; label: string; granularity: PeriodGranularity }[] = [];
    for (const item of rowCells) {
      const s = getStringFromCell(item.cell);
      if (s && isPeriodLabel(s) && !ZERO_PERIOD_RE.test(s)) {
        pCols.push({ col: item.col, label: normLabel(s), granularity: getPeriodGranularity(s)! });
      }
    }
    if (pCols.length >= 2 && pCols.length > bestPeriodCols.length) {
      bestPeriodCols = pCols;
      bestPeriodRow = r;
    }
  }

  const horizontalErrors: { address: string; label?: string; err: string }[] = [];
  if (bestPeriodRow >= 0 && bestPeriodCols.length >= 2) {
    const minPCol = bestPeriodCols[0]!.col;
    const periodBuckets = bestPeriodCols.map((pc, idx) => ({
      col: pc.col,
      period: pc.label,
      periodIndex: idx + 1,
      granularity: pc.granularity,
      values: new Map<RevRecSeriesKey, ExtractedCell>(),
    }));
    const colToBucket = new Map(periodBuckets.map((b) => [b.col, b]));

    for (const r of sortedRowNums) {
      if (r <= bestPeriodRow) continue;
      if (sspHeaderRow >= 0 && r >= sspHeaderRow - 1) break;
      const rowCells = rowsMap.get(r)!;
      const labelCell = rowCells.find((x) => x.col < minPCol && getStringFromCell(x.cell) !== null);
      const labelStr = labelCell ? getStringFromCell(labelCell.cell)! : "";
      const sKey = labelStr ? classifyRevRecSeriesLabel(labelStr) : null;
      if (!sKey) continue; // RT26-21: Scope horizontal errors strictly to matched RevRec rows!

      for (const item of rowCells) {
        if (item.col < minPCol) continue;
        const err = getErrorFromCell(item.cell);
        if (err) {
          horizontalErrors.push({ address: item.address, label: labelStr || `Row ${r}`, err });
          continue;
        }
        const bucket = colToBucket.get(item.col);
        if (!bucket) continue;
        const num = getNumericFromCell(item.cell);
        if (num !== null) {
          addOrMergeSeriesCell(bucket.values, sKey, {
            value: num * scale,
            rawNumber: num,
            ref: { sheet: sh.name, address: item.address, label: `${bucket.period} — ${normLabel(labelStr)}` },
          });
        }
      }
    }
    horizontalPeriods = periodBuckets
      .filter((b) => b.values.size > 0)
      .map((b, i) => ({
        period: b.period,
        periodIndex: i + 1,
        granularity: b.granularity,
        isRollupSummary: false,
        values: b.values,
      }));
  }

  const verticalScore = verticalPeriods.reduce((acc, p) => acc + p.values.size, 0);
  const horizontalScore = horizontalPeriods.reduce((acc, p) => acc + p.values.size, 0);
  const useVertical = verticalScore >= horizontalScore;
  const periods = useVertical ? verticalPeriods : horizontalPeriods;

  // RT26-06: Mark annual/half-year summary rollup columns (`FY 2025` / `H1` / `YTD`) when mixed with finer quarterly/monthly periods!
  const hasSubAnnual = periods.some((p) => p.granularity === "MONTH" || p.granularity === "QUARTER");
  if (hasSubAnnual) {
    for (const p of periods) {
      if (p.granularity === "YEAR" || p.granularity === "HALF") {
        p.isRollupSummary = true;
      }
    }
  }

  const chosenErrors = useVertical ? verticalErrors : horizontalErrors;
  for (const e of chosenErrors) pushErr(e.address, e.label, e.err);

  // RT26-13: Require an ACTUAL reconcilable ASC 606 pairing (never activate on standalone Billings+Revenue or BS-only DefRev split!)
  const hasReconcilableRevRec = periods.some(
    (p) =>
      (p.values.has("BEG_DEF_REV") && p.values.has("END_DEF_REV")) ||
      (p.values.has("BILLINGS") && (p.values.has("BEG_DEF_REV") || p.values.has("END_DEF_REV"))) ||
      (p.values.has("BEG_RPO") && p.values.has("END_RPO")) ||
      (p.values.has("END_RPO") && (p.values.has("CURRENT_RPO") || p.values.has("UNBILLED_BACKLOG") || p.values.has("END_DEF_REV"))) ||
      (p.values.has("BEG_CONTRACT_ASSET") && p.values.has("END_CONTRACT_ASSET")),
  );
  const hasStrongHint = SHEET_STRONG_REVREC_HINT_RE.test(sheetText);
  const hasSspTable = sspRows.length >= 2;

  const isGenuineRevRecSheet = hasReconcilableRevRec || hasSspTable;
  const totalScore = isGenuineRevRecSheet
    ? (hasStrongHint ? 35 : 0) +
      (hasSspTable ? 25 + sspRows.length * 4 : 0) +
      periods.reduce((acc, p) => acc + p.values.size, 0) +
      (hasReconcilableRevRec ? 30 : 0)
    : 0;

  return {
    sheetName: sh.name,
    currency,
    scale,
    sheetText,
    periods,
    sspRows,
    declaredTransactionPrice,
    evalErrors,
    score: totalScore,
  };
}

/**
 * Execute the Crossfoot v3.6.0 Institutional ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit Engine.
 */
export function runRevRecAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: RevRecAuditOptions,
): RevRecAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "revrec_schedule";
  const warnings: string[] = [];
  const checks: RevRecAuditCheck[] = [];

  const defaultMetrics: RevRecSummaryMetrics = {
    standardLabel: "ASC 606 / IFRS 15",
    periodCount: 0,
    sspObligationCount: 0,
  };

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    warnings.push("ASC 606 / IFRS 15 Revenue Recognition Audit requires an Excel workbook (.xlsx / .csv) with a deferred revenue, RPO, billings, or SSP schedule.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: defaultMetrics,
      schedule: [],
      sspAllocations: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  let best: ParsedSheetRevRecData | null = null;
  for (const sh of input.xlsxModel.sheets) {
    const parsed = parseSheetForRevRec(sh);
    if (parsed.score > 0 && (!best || parsed.score > best.score)) {
      best = parsed;
    }
  }

  if (!best || (best.periods.length === 0 && best.sspRows.length < 2)) {
    warnings.push("No ASC 606 / IFRS 15 deferred revenue rollforward, RPO waterfall, billings bridge, or SSP allocation table detected.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: defaultMetrics,
      schedule: [],
      sspAllocations: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  const currency = best.currency;
  const sheetName = best.sheetName;
  const tol =
    typeof opts?.materiality === "number" && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? Math.max(opts.materiality, 1e-6)
      : Math.max(1.0, best.scale * 0.01);

  let checkIdx = 0;
  const pushCheck = (c: Omit<RevRecAuditCheck, "id">) => {
    checkIdx++;
    checks.push({ id: `REV-${checkIdx}`, sheet: sheetName, ...c });
  };

  // 0) Fail-closed formula evaluation errors
  for (const e of best.evalErrors) {
    pushCheck({
      kind: "REVREC_EVAL_ERROR",
      title: `Formula Evaluation Error (${e.err}) in ${e.ref.sheet}!${e.ref.address}`,
      status: "FAIL",
      severity: "RED",
      detail: `Cell ${e.ref.sheet}!${e.ref.address} (${e.ref.label ?? "revrec schedule"}) evaluated to ${e.err} — halting sign-off until resolved.`,
      refs: [e.ref],
    });
  }

  // Normalize column-level presentation sign conventions ONCE per schedule
  const revSignFactor = detectSignFactor(best.periods.map((p) => p.values.get("RECOGNIZED_REV")?.value));
  const transferSignFactor = detectSignFactor(best.periods.map((p) => p.values.get("TRANSFERRED_TO_AR")?.value));
  const cancelSignFactor = detectSignFactor(best.periods.map((p) => p.values.get("RPO_CANCEL")?.value));
  const creditMemoSignFactor = detectSignFactor(best.periods.map((p) => p.values.get("DEF_REV_CREDIT_MEMO")?.value));

  const schedule: RevRecPeriodSnapshot[] = best.periods.map((p) => {
    const refs: RevRecCellRef[] = [];
    for (const v of p.values.values()) refs.push(...allCellRefs(v));
    const rawRev = p.values.get("RECOGNIZED_REV")?.value;
    const defAdjVal =
      (p.values.get("DEF_REV_ADJ")?.value ?? 0) -
      (p.values.get("DEF_REV_CREDIT_MEMO") !== undefined
        ? p.values.get("DEF_REV_CREDIT_MEMO")!.value * creditMemoSignFactor
        : 0);
    const hasDefAdj = p.values.has("DEF_REV_ADJ") || p.values.has("DEF_REV_CREDIT_MEMO");
    const rpoAdjVal =
      (p.values.get("RPO_ADJ")?.value ?? 0) -
      (p.values.get("RPO_CANCEL") !== undefined
        ? p.values.get("RPO_CANCEL")!.value * cancelSignFactor
        : 0);
    const hasRpoAdj = p.values.has("RPO_ADJ") || p.values.has("RPO_CANCEL");
    return {
      period: p.period,
      periodIndex: p.periodIndex,
      beginningDeferredRev: p.values.get("BEG_DEF_REV")?.value,
      billings: p.values.get("BILLINGS")?.value,
      // RT26-21: Normalize recognizedRevenue consistently with totalRecognizedRevenue
      recognizedRevenue: rawRev !== undefined ? rawRev * revSignFactor : undefined,
      deferredRevAdjustment: hasDefAdj ? defAdjVal : undefined,
      endingDeferredRev: p.values.get("END_DEF_REV")?.value,
      currentDeferredRev: p.values.get("CURRENT_DEF_REV")?.value,
      nonCurrentDeferredRev: p.values.get("NON_CURRENT_DEF_REV")?.value,
      beginningRpo: p.values.get("BEG_RPO")?.value,
      newBookings: p.values.get("NEW_BOOKINGS")?.value,
      rpoAdjustment: hasRpoAdj ? rpoAdjVal : undefined,
      endingRpo: p.values.get("END_RPO")?.value,
      currentRpo: p.values.get("CURRENT_RPO")?.value,
      nonCurrentRpo: p.values.get("NON_CURRENT_RPO")?.value,
      unbilledBacklog: p.values.get("UNBILLED_BACKLOG")?.value,
      beginningContractAsset: p.values.get("BEG_CONTRACT_ASSET")?.value,
      unbilledRevRecognized: p.values.get("UNBILLED_REV_REC")?.value,
      transferredToAr:
        p.values.get("TRANSFERRED_TO_AR") !== undefined
          ? p.values.get("TRANSFERRED_TO_AR")!.value * transferSignFactor
          : undefined,
      endingContractAsset: p.values.get("END_CONTRACT_ASSET")?.value,
      refs,
    };
  });

  let prevEndDef: ExtractedCell | undefined;
  let prevEndRpo: ExtractedCell | undefined;
  let prevEndCa: ExtractedCell | undefined;
  let totalRev = 0;
  let revCount = 0;
  let totalBillings = 0;
  let billCount = 0;

  for (const p of best.periods) {
    const begDef = p.values.get("BEG_DEF_REV");
    const bill = p.values.get("BILLINGS");
    const rev = p.values.get("RECOGNIZED_REV");
    const defAdj = p.values.get("DEF_REV_ADJ");
    const defCredit = p.values.get("DEF_REV_CREDIT_MEMO");
    const endDef = p.values.get("END_DEF_REV");
    const curDef = p.values.get("CURRENT_DEF_REV");
    const nonCurDef = p.values.get("NON_CURRENT_DEF_REV");
    const begRpo = p.values.get("BEG_RPO");
    const bookings = p.values.get("NEW_BOOKINGS");
    const rpoAdj = p.values.get("RPO_ADJ");
    const rpoCancel = p.values.get("RPO_CANCEL");
    const endRpo = p.values.get("END_RPO");
    const curRpo = p.values.get("CURRENT_RPO");
    const nonCurRpo = p.values.get("NON_CURRENT_RPO");
    const backlog = p.values.get("UNBILLED_BACKLOG");
    const begCa = p.values.get("BEG_CONTRACT_ASSET");
    const unbRec = p.values.get("UNBILLED_REV_REC");
    const xferAr = p.values.get("TRANSFERRED_TO_AR");
    const endCa = p.values.get("END_CONTRACT_ASSET");

    const revPos = rev !== undefined ? rev.value * revSignFactor : undefined;
    const xferPos = xferAr !== undefined ? xferAr.value * transferSignFactor : undefined;
    const cancelPos = rpoCancel !== undefined ? rpoCancel.value * cancelSignFactor : 0;
    const creditPos = defCredit !== undefined ? defCredit.value * creditMemoSignFactor : 0;
    const netDefAdj = (defAdj?.value ?? 0) - creditPos;
    const netRpoAdj = (rpoAdj?.value ?? 0) - cancelPos;

    // RT26-06: Never double-count annual rollup columns (`FY 2025` after `Q1..Q4`) in additive totals!
    if (!p.isRollupSummary) {
      if (revPos !== undefined) {
        totalRev += revPos;
        revCount++;
      }
      if (bill !== undefined) {
        totalBillings += bill.value;
        billCount++;
      }
    }

    // 1A) Inter-period Deferred Revenue Carryforward (RT26-06: skip rollup summary columns!)
    if (!p.isRollupSummary && prevEndDef && begDef) {
      const diff = begDef.value - prevEndDef.value;
      if (Math.abs(diff) > tol) {
        pushCheck({
          kind: "DEFERRED_REV_ROLLFORWARD",
          period: p.period,
          title: `Deferred Revenue Carryforward Break (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: prevEndDef.value,
          actualValue: begDef.value,
          formattedExpected: formatMoney(prevEndDef.value, currency),
          formattedActual: formatMoney(begDef.value, currency),
          detail: `${p.period} Beginning Deferred Revenue (${formatMoney(begDef.value, currency)}) does not match prior Ending Deferred Revenue (${formatMoney(prevEndDef.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
          refs: [begDef.ref, prevEndDef.ref],
        });
      }
    }

    // RT26-04: Account for ΔContract Asset (Unbilled AR) when present in ASC 606 dual-balance schedules!
    const hasDeltaCa = begCa !== undefined && endCa !== undefined;
    const deltaCa = hasDeltaCa ? endCa.value - begCa.value : 0;

    // 1B) Deferred Revenue Rollforward + 2) Calculated Billings Reconciliation
    if (begDef && bill && rev && revPos !== undefined && endDef) {
      // Standard single-balance: EndDef = BegDef + Billings - Rev + Adj
      // Dual-balance with Contract Asset: EndDef = BegDef + Billings - Rev + ΔContractAsset + Adj
      const expectedEndNoCa = begDef.value + bill.value - revPos + netDefAdj;
      const expectedEndWithCa = expectedEndNoCa + deltaCa;
      // If dual-balance ties WITH ΔContract Asset (or doesn't tie without it), use the ASC 606 dual-balance identity!
      const useCaInBridge =
        hasDeltaCa &&
        Math.abs(endDef.value - expectedEndWithCa) <= Math.abs(endDef.value - expectedEndNoCa);
      const effectiveDeltaCa = useCaInBridge ? deltaCa : 0;
      const expectedEnd = expectedEndNoCa + effectiveDeltaCa;
      const actualEnd = endDef.value;
      const diff = actualEnd - expectedEnd;
      const nonNegOk = actualEnd >= -tol && begDef.value >= -tol;
      const pass = nonNegOk && Math.abs(diff) <= tol;
      const refs = [endDef.ref, begDef.ref, bill.ref, rev.ref, ...allCellRefs(defAdj), ...allCellRefs(defCredit)];
      if (useCaInBridge && begCa && endCa) refs.push(begCa.ref, endCa.ref);
      const negNote = !nonNegOk ? " (Negative Deferred Revenue balance detected!)" : "";
      const caNote = useCaInBridge && Math.abs(effectiveDeltaCa) > 1e-6 ? ` + ΔContract Asset (${formatMoney(effectiveDeltaCa, currency)})` : "";
      const adjNote = Math.abs(netDefAdj) > 1e-6 ? ` + Net Adj (${formatMoney(netDefAdj, currency)})` : "";
      pushCheck({
        kind: "DEFERRED_REV_ROLLFORWARD",
        period: p.period,
        title: `Deferred Revenue Rollforward (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: actualEnd,
        formattedExpected: formatMoney(expectedEnd, currency),
        formattedActual: formatMoney(actualEnd, currency),
        detail: pass
          ? `${p.period} Ending Deferred Revenue (${formatMoney(actualEnd, currency)}) ties: Beg (${formatMoney(begDef.value, currency)}) + Billings (${formatMoney(bill.value, currency)}) - Revenue (${formatMoney(revPos, currency)})${caNote}${adjNote}.`
          : `${p.period} Ending Deferred Revenue (${formatMoney(actualEnd, currency)}) breaks rollforward (expected ${formatMoney(expectedEnd, currency)}, variance = ${formatMoney(diff, currency)}).${negNote}`,
        refs,
      });

      // 2) Calculated Billings Reconciliation: Billings === Recognized Revenue + ΔDeferred Revenue - ΔContract Asset - Adj
      const calcBillings = revPos + (endDef.value - begDef.value) - effectiveDeltaCa - netDefAdj;
      const bDiff = bill.value - calcBillings;
      const bPass = Math.abs(bDiff) <= tol;
      const bRefs = [bill.ref, rev.ref, begDef.ref, endDef.ref, ...allCellRefs(defAdj), ...allCellRefs(defCredit)];
      if (useCaInBridge && begCa && endCa) bRefs.push(begCa.ref, endCa.ref);
      const bCaNote = useCaInBridge && Math.abs(effectiveDeltaCa) > 1e-6 ? ` - ΔContract Asset (${formatMoney(effectiveDeltaCa, currency)})` : "";
      const bAdjNote = Math.abs(netDefAdj) > 1e-6 ? ` - Net Adj (${formatMoney(netDefAdj, currency)})` : "";
      pushCheck({
        kind: "BILLINGS_RECONCILIATION",
        period: p.period,
        title: `Calculated Billings Reconciliation (${p.period})`,
        status: bPass ? "PASS" : "FAIL",
        severity: bPass ? "GREEN" : "RED",
        expectedValue: calcBillings,
        actualValue: bill.value,
        formattedExpected: formatMoney(calcBillings, currency),
        formattedActual: formatMoney(bill.value, currency),
        detail: bPass
          ? `${p.period} Reported Billings (${formatMoney(bill.value, currency)}) reconciles to Recognized Revenue (${formatMoney(revPos, currency)}) + ΔDeferred Revenue (${formatMoney(endDef.value - begDef.value, currency)})${bCaNote}${bAdjNote}.`
          : `${p.period} Reported Billings (${formatMoney(bill.value, currency)}) diverges from GAAP Calculated Billings (${formatMoney(calcBillings, currency)}) by ${formatMoney(bDiff, currency)}.`,
        refs: bRefs,
      });
    } else {
      // RT26-21: Standalone negative balance checks when rollforward columns are partial
      if (begDef && begDef.value < -tol) {
        pushCheck({
          kind: "DEFERRED_REV_ROLLFORWARD",
          period: p.period,
          title: `Negative Beginning Deferred Revenue (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: begDef.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(begDef.value, currency),
          detail: `${p.period} Beginning Deferred Revenue (${formatMoney(begDef.value, currency)}) is negative.`,
          refs: [begDef.ref],
        });
      }
      if (endDef && endDef.value < -tol) {
        pushCheck({
          kind: "DEFERRED_REV_ROLLFORWARD",
          period: p.period,
          title: `Negative Ending Deferred Revenue (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: endDef.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(endDef.value, currency),
          detail: `${p.period} Ending Deferred Revenue (${formatMoney(endDef.value, currency)}) is negative.`,
          refs: [endDef.ref],
        });
      }
    }

    // 5) Current / Non-Current Deferred Revenue Split
    if (curDef && nonCurDef && endDef) {
      const actualSum = curDef.value + nonCurDef.value;
      const diff = actualSum - endDef.value;
      const boundsOk = curDef.value >= -tol && nonCurDef.value >= -tol && curDef.value <= endDef.value + tol;
      const pass = boundsOk && Math.abs(diff) <= tol;
      const boundsNote = !boundsOk ? " (Negative portion or Current > Total Deferred Revenue!)" : "";
      pushCheck({
        kind: "DEFERRED_REV_SHORT_LONG_SPLIT",
        period: p.period,
        title: `Current / Non-Current Deferred Revenue Split (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: endDef.value,
        actualValue: actualSum,
        formattedExpected: formatMoney(endDef.value, currency),
        formattedActual: formatMoney(actualSum, currency),
        detail: pass
          ? `${p.period} Current (${formatMoney(curDef.value, currency)}) + Non-Current (${formatMoney(nonCurDef.value, currency)}) equals Total Ending Deferred Revenue (${formatMoney(endDef.value, currency)}).`
          : `${p.period} Current + Non-Current Deferred Revenue (${formatMoney(actualSum, currency)}) breaks Total (${formatMoney(endDef.value, currency)}); variance = ${formatMoney(diff, currency)}.${boundsNote}`,
        refs: [endDef.ref, curDef.ref, nonCurDef.ref],
      });
    }

    // 3A) Inter-period RPO Carryforward (RT26-06: skip rollup summary columns!)
    if (!p.isRollupSummary && prevEndRpo && begRpo) {
      const diff = begRpo.value - prevEndRpo.value;
      if (Math.abs(diff) > tol) {
        pushCheck({
          kind: "RPO_WATERFALL_BRIDGE",
          period: p.period,
          title: `RPO Carryforward Break (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: prevEndRpo.value,
          actualValue: begRpo.value,
          formattedExpected: formatMoney(prevEndRpo.value, currency),
          formattedActual: formatMoney(begRpo.value, currency),
          detail: `${p.period} Beginning RPO (${formatMoney(begRpo.value, currency)}) does not match prior Ending RPO (${formatMoney(prevEndRpo.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
          refs: [begRpo.ref, prevEndRpo.ref],
        });
      }
    }

    // 3B) RPO Waterfall: End RPO === Beg RPO + New Bookings - Recognized Revenue - Cancellations (+ RPO Adj)
    if (begRpo && bookings && rev && revPos !== undefined && endRpo) {
      const expectedEndRpo = begRpo.value + bookings.value - revPos + netRpoAdj;
      const diff = endRpo.value - expectedEndRpo;
      const nonNegOk = endRpo.value >= -tol && begRpo.value >= -tol;
      const pass = nonNegOk && Math.abs(diff) <= tol;
      const refs = [endRpo.ref, begRpo.ref, bookings.ref, rev.ref, ...allCellRefs(rpoAdj), ...allCellRefs(rpoCancel)];
      const negNote = !nonNegOk ? " (Negative RPO balance detected!)" : "";
      const cancelNote = cancelPos !== 0 ? ` - Cancellations (${formatMoney(cancelPos, currency)})` : "";
      const adjNote = (rpoAdj?.value ?? 0) !== 0 ? ` + Adj (${formatMoney(rpoAdj!.value, currency)})` : "";
      pushCheck({
        kind: "RPO_WATERFALL_BRIDGE",
        period: p.period,
        title: `RPO Waterfall Rollforward (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedEndRpo,
        actualValue: endRpo.value,
        formattedExpected: formatMoney(expectedEndRpo, currency),
        formattedActual: formatMoney(endRpo.value, currency),
        detail: pass
          ? `${p.period} Ending RPO (${formatMoney(endRpo.value, currency)}) ties: Beg RPO (${formatMoney(begRpo.value, currency)}) + Bookings (${formatMoney(bookings.value, currency)}) - Revenue (${formatMoney(revPos, currency)})${cancelNote}${adjNote}.`
          : `${p.period} Ending RPO (${formatMoney(endRpo.value, currency)}) breaks waterfall (expected ${formatMoney(expectedEndRpo, currency)}, variance = ${formatMoney(diff, currency)}).${negNote}`,
        refs,
      });
    } else {
      if (begRpo && begRpo.value < -tol) {
        pushCheck({
          kind: "RPO_WATERFALL_BRIDGE",
          period: p.period,
          title: `Negative Beginning RPO (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: begRpo.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(begRpo.value, currency),
          detail: `${p.period} Beginning RPO (${formatMoney(begRpo.value, currency)}) is negative.`,
          refs: [begRpo.ref],
        });
      }
      if (endRpo && endRpo.value < -tol) {
        pushCheck({
          kind: "RPO_WATERFALL_BRIDGE",
          period: p.period,
          title: `Negative Ending RPO (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: endRpo.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(endRpo.value, currency),
          detail: `${p.period} Ending RPO (${formatMoney(endRpo.value, currency)}) is negative.`,
          refs: [endRpo.ref],
        });
      }
    }

    // 3C) Current RPO (cRPO) + Non-Current RPO === Total Ending RPO
    if (curRpo && nonCurRpo && endRpo) {
      const actualSum = curRpo.value + nonCurRpo.value;
      const diff = actualSum - endRpo.value;
      const boundsOk = curRpo.value >= -tol && nonCurRpo.value >= -tol && curRpo.value <= endRpo.value + tol;
      const pass = boundsOk && Math.abs(diff) <= tol;
      pushCheck({
        kind: "RPO_WATERFALL_BRIDGE",
        period: p.period,
        title: `cRPO / Non-Current RPO Split (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: endRpo.value,
        actualValue: actualSum,
        formattedExpected: formatMoney(endRpo.value, currency),
        formattedActual: formatMoney(actualSum, currency),
        detail: pass
          ? `${p.period} cRPO (${formatMoney(curRpo.value, currency)}) + Non-Current RPO (${formatMoney(nonCurRpo.value, currency)}) equals Total RPO (${formatMoney(endRpo.value, currency)}).`
          : `${p.period} cRPO + Non-Current RPO (${formatMoney(actualSum, currency)}) breaks Total RPO (${formatMoney(endRpo.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
        refs: [endRpo.ref, curRpo.ref, nonCurRpo.ref],
      });
    }

    // 3D) Institutional RPO Floor Proof: Total RPO >= Ending Deferred Revenue (ASC 606-10-50-13!)
    if (endRpo && endDef) {
      const pass = endRpo.value + tol >= endDef.value;
      pushCheck({
        kind: "RPO_WATERFALL_BRIDGE",
        period: p.period,
        title: `ASC 606 RPO >= Deferred Revenue Floor (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: endDef.value,
        actualValue: endRpo.value,
        formattedExpected: `>= ${formatMoney(endDef.value, currency)}`,
        formattedActual: formatMoney(endRpo.value, currency),
        detail: pass
          ? `${p.period} Total RPO (${formatMoney(endRpo.value, currency)}) is >= Ending Deferred Revenue (${formatMoney(endDef.value, currency)}), implying ${formatMoney(endRpo.value - endDef.value, currency)} of unbilled backlog.`
          : `${p.period} Total RPO (${formatMoney(endRpo.value, currency)}) is BELOW Ending Deferred Revenue (${formatMoney(endDef.value, currency)}) by ${formatMoney(endDef.value - endRpo.value, currency)} — impossible under ASC 606-10-50-13!`,
        refs: [endRpo.ref, endDef.ref],
      });
    }

    // 4) RPO === Deferred Revenue + Unbilled Backlog Bridge
    if (endRpo && endDef && backlog) {
      const expectedRpo = endDef.value + backlog.value;
      const diff = endRpo.value - expectedRpo;
      const pass = backlog.value >= -tol && Math.abs(diff) <= tol;
      pushCheck({
        kind: "RPO_DEFERRED_BACKLOG_BRIDGE",
        period: p.period,
        title: `RPO = Deferred Revenue + Unbilled Backlog (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedRpo,
        actualValue: endRpo.value,
        formattedExpected: formatMoney(expectedRpo, currency),
        formattedActual: formatMoney(endRpo.value, currency),
        detail: pass
          ? `${p.period} Total RPO (${formatMoney(endRpo.value, currency)}) equals Deferred Revenue (${formatMoney(endDef.value, currency)}) + Unbilled Backlog (${formatMoney(backlog.value, currency)}).`
          : `${p.period} Total RPO (${formatMoney(endRpo.value, currency)}) does not equal Deferred Revenue + Unbilled Backlog (${formatMoney(expectedRpo, currency)}); variance = ${formatMoney(diff, currency)}.`,
        refs: [endRpo.ref, endDef.ref, backlog.ref],
      });
    }

    // 7) Contract Asset / Unbilled AR Rollforward
    if (!p.isRollupSummary && prevEndCa && begCa) {
      const diff = begCa.value - prevEndCa.value;
      if (Math.abs(diff) > tol) {
        pushCheck({
          kind: "CONTRACT_ASSET_ROLLFORWARD",
          period: p.period,
          title: `Contract Asset Carryforward Break (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: prevEndCa.value,
          actualValue: begCa.value,
          formattedExpected: formatMoney(prevEndCa.value, currency),
          formattedActual: formatMoney(begCa.value, currency),
          detail: `${p.period} Beginning Contract Asset (${formatMoney(begCa.value, currency)}) does not match prior Ending Contract Asset (${formatMoney(prevEndCa.value, currency)}).`,
          refs: [begCa.ref, prevEndCa.ref],
        });
      }
    }
    if (begCa && unbRec && xferAr && xferPos !== undefined && endCa) {
      const expectedEndCa = begCa.value + unbRec.value - xferPos;
      const diff = endCa.value - expectedEndCa;
      const nonNegOk = endCa.value >= -tol && begCa.value >= -tol;
      const pass = nonNegOk && Math.abs(diff) <= tol;
      pushCheck({
        kind: "CONTRACT_ASSET_ROLLFORWARD",
        period: p.period,
        title: `Contract Asset / Unbilled AR Rollforward (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedEndCa,
        actualValue: endCa.value,
        formattedExpected: formatMoney(expectedEndCa, currency),
        formattedActual: formatMoney(endCa.value, currency),
        detail: pass
          ? `${p.period} Ending Contract Asset (${formatMoney(endCa.value, currency)}) ties: Beg (${formatMoney(begCa.value, currency)}) + Unbilled Recognized (${formatMoney(unbRec.value, currency)}) - Transferred to AR (${formatMoney(xferPos, currency)}).`
          : `${p.period} Ending Contract Asset (${formatMoney(endCa.value, currency)}) breaks rollforward (expected ${formatMoney(expectedEndCa, currency)}, variance = ${formatMoney(diff, currency)}).${!nonNegOk ? " (Negative Contract Asset balance detected!)" : ""}`,
        refs: [endCa.ref, begCa.ref, unbRec.ref, xferAr.ref],
      });
    } else {
      if (begCa && begCa.value < -tol) {
        pushCheck({
          kind: "CONTRACT_ASSET_ROLLFORWARD",
          period: p.period,
          title: `Negative Beginning Contract Asset (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: begCa.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(begCa.value, currency),
          detail: `${p.period} Beginning Contract Asset (${formatMoney(begCa.value, currency)}) is negative.`,
          refs: [begCa.ref],
        });
      }
      if (endCa && endCa.value < -tol) {
        pushCheck({
          kind: "CONTRACT_ASSET_ROLLFORWARD",
          period: p.period,
          title: `Negative Ending Contract Asset (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: endCa.value,
          formattedExpected: `>= ${formatMoney(0, currency)}`,
          formattedActual: formatMoney(endCa.value, currency),
          detail: `${p.period} Ending Contract Asset (${formatMoney(endCa.value, currency)}) is negative.`,
          refs: [endCa.ref],
        });
      }
    }

    if (!p.isRollupSummary) {
      prevEndDef = endDef;
      prevEndRpo = endRpo;
      prevEndCa = endCa;
    }
  }

  // 6) ASC 606-10-32-31 Multi-Element Relative SSP Allocation Proof (RT26-14 hardened!)
  const sspAllocations: SspObligationRow[] = [];
  let sspTotalTxnPrice: number | undefined;
  if (best.sspRows.length >= 2) {
    const sumSsp = best.sspRows.reduce((acc, r) => acc + r.ssp.value, 0);
    const sumAlloc = best.sspRows.reduce((acc, r) => acc + r.allocated.value, 0);
    sspTotalTxnPrice = best.declaredTransactionPrice?.value ?? sumAlloc;
    const hasNegSsp = best.sspRows.some((r) => r.ssp.value < -tol);

    if (best.declaredTransactionPrice) {
      const diff = sumAlloc - best.declaredTransactionPrice.value;
      const pass = Math.abs(diff) <= tol;
      pushCheck({
        kind: "ASC606_SSP_ALLOCATION",
        period: "Contract",
        title: "ASC 606 Total Allocated Transaction Price Proof",
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: best.declaredTransactionPrice.value,
        actualValue: sumAlloc,
        formattedExpected: formatMoney(best.declaredTransactionPrice.value, currency),
        formattedActual: formatMoney(sumAlloc, currency),
        detail: pass
          ? `Sum of Allocated Prices across ${best.sspRows.length} performance obligations (${formatMoney(sumAlloc, currency)}) equals Total Transaction Price (${formatMoney(best.declaredTransactionPrice.value, currency)}).`
          : `Sum of Allocated Prices (${formatMoney(sumAlloc, currency)}) does not equal Total Transaction Price (${formatMoney(best.declaredTransactionPrice.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
        refs: [best.declaredTransactionPrice.ref, ...best.sspRows.map((r) => r.allocated.ref)],
      });
    }

    if (hasNegSsp || sumSsp <= tol) {
      pushCheck({
        kind: "ASC606_SSP_ALLOCATION",
        period: "Contract",
        title: "Invalid Non-Positive Standalone Selling Price (SSP)",
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: sumSsp,
        formattedExpected: `> ${formatMoney(0, currency)}`,
        formattedActual: formatMoney(sumSsp, currency),
        detail: `Standalone Selling Prices contain negative values or sum to ${formatMoney(sumSsp, currency)} <= 0 — relative SSP allocation under ASC 606-10-32-31 requires non-negative SSPs with positive total.`,
        refs: best.sspRows.map((r) => r.ssp.ref),
      });
    } else {
      const hasDiscount = sumSsp > sspTotalTxnPrice + tol;
      for (const row of best.sspRows) {
        const weight = row.ssp.value / sumSsp;
        const expectedAlloc = sspTotalTxnPrice * weight;
        const diff = row.allocated.value - expectedAlloc;
        const pass = Math.abs(diff) <= Math.max(tol, Math.abs(expectedAlloc) * 0.0005);
        sspAllocations.push({
          obligation: row.obligation,
          ssp: row.ssp.value,
          allocatedPrice: row.allocated.value,
          expectedAllocatedPrice: expectedAlloc,
          sspWeightPct: weight,
          refs: [row.ssp.ref, row.allocated.ref],
        });
        const discountHint = !pass && hasDiscount ? " (Verify whether ASC 606-10-32-37 specific discount allocation exception applies.)" : "";
        pushCheck({
          kind: "ASC606_SSP_ALLOCATION",
          period: "Contract",
          title: `ASC 606 Relative SSP Allocation (${row.obligation})`,
          status: pass ? "PASS" : "FAIL",
          severity: pass ? "GREEN" : "RED",
          expectedValue: expectedAlloc,
          actualValue: row.allocated.value,
          formattedExpected: formatMoney(expectedAlloc, currency),
          formattedActual: formatMoney(row.allocated.value, currency),
          detail: pass
            ? `${row.obligation} Allocated Price (${formatMoney(row.allocated.value, currency)}) matches ${(weight * 100).toFixed(2)}% relative SSP share of ${formatMoney(sspTotalTxnPrice, currency)}.`
            : `${row.obligation} Allocated Price (${formatMoney(row.allocated.value, currency)}) deviates from ${(weight * 100).toFixed(2)}% relative SSP share (${formatMoney(expectedAlloc, currency)}) by ${formatMoney(diff, currency)} (ASC 606-10-32-31).${discountHint}`,
          refs: [row.allocated.ref, row.ssp.ref],
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: RevRecAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const nonRollupSnaps = schedule.filter((_, idx) => !best!.periods[idx]!.isRollupSummary);
  const lastSnap = nonRollupSnaps[nonRollupSnaps.length - 1] ?? schedule[schedule.length - 1];
  const metrics: RevRecSummaryMetrics = {
    standardLabel: "ASC 606 / IFRS 15",
    periodCount: nonRollupSnaps.length || schedule.length,
    latestPeriod: lastSnap?.period,
    totalRecognizedRevenue: revCount > 0 ? totalRev : undefined,
    totalBillings: billCount > 0 ? totalBillings : undefined,
    latestEndingDeferredRev: lastSnap?.endingDeferredRev,
    latestEndingRpo: lastSnap?.endingRpo,
    latestCurrentRpo: lastSnap?.currentRpo,
    latestUnbilledBacklog:
      lastSnap?.unbilledBacklog ??
      (lastSnap?.endingRpo !== undefined && lastSnap?.endingDeferredRev !== undefined
        ? lastSnap.endingRpo - lastSnap.endingDeferredRev
        : undefined),
    latestEndingContractAsset: lastSnap?.endingContractAsset,
    bookToBillRatio: revCount > 0 && billCount > 0 && totalRev > 0 ? totalBillings / totalRev : undefined,
    sspObligationCount: sspAllocations.length,
    sspTotalTransactionPrice: sspTotalTxnPrice,
  };

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: sheetName,
    currency,
    overallStatus,
    metrics,
    schedule,
    sspAllocations,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/**
 * Render an institutional Big 4 / Technical Accounting ASC 606 / IFRS 15 Revenue Recognition Audit Memo (Markdown).
 */
export function buildRevRecAuditMemoMarkdown(
  report: RevRecAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit Workpaper");
  lines.push("");
  lines.push(`- **Source Workbook:** \`${mdEsc(report.sourceName)}\``);
  if (report.sheetEvaluated) lines.push(`- **Schedule Sheet:** \`${mdEsc(report.sheetEvaluated)}\``);
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdEsc(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdEsc(engagement.reviewer)}`);
  lines.push(`- **Accounting Standard:** **${report.metrics.standardLabel}**`);
  lines.push(`- **Overall Audit Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency}`);
  lines.push("");

  lines.push("## Executive Summary");
  lines.push("| Metric | Value |");
  lines.push("| --- | --- |");
  if (report.metrics.totalRecognizedRevenue !== undefined) {
    lines.push(`| Total Recognized Revenue (${report.metrics.periodCount} periods) | ${formatMoney(report.metrics.totalRecognizedRevenue, report.currency)} |`);
  }
  if (report.metrics.totalBillings !== undefined) {
    lines.push(`| Total Billings | ${formatMoney(report.metrics.totalBillings, report.currency)} |`);
  }
  if (report.metrics.bookToBillRatio !== undefined) {
    lines.push(`| Billings-to-Revenue Ratio | ${report.metrics.bookToBillRatio.toFixed(2)}x |`);
  }
  if (report.metrics.latestEndingDeferredRev !== undefined) {
    lines.push(`| Ending Deferred Revenue (${mdEsc(report.metrics.latestPeriod ?? "Latest")}) | ${formatMoney(report.metrics.latestEndingDeferredRev, report.currency)} |`);
  }
  if (report.metrics.latestEndingRpo !== undefined) {
    lines.push(`| Ending Total RPO | ${formatMoney(report.metrics.latestEndingRpo, report.currency)} |`);
  }
  if (report.metrics.latestCurrentRpo !== undefined) {
    lines.push(`| Ending Current RPO (cRPO) | ${formatMoney(report.metrics.latestCurrentRpo, report.currency)} |`);
  }
  if (report.metrics.latestUnbilledBacklog !== undefined) {
    lines.push(`| Unbilled Backlog (RPO - DefRev) | ${formatMoney(report.metrics.latestUnbilledBacklog, report.currency)} |`);
  }
  if (report.metrics.latestEndingContractAsset !== undefined) {
    lines.push(`| Ending Contract Asset (Unbilled AR) | ${formatMoney(report.metrics.latestEndingContractAsset, report.currency)} |`);
  }
  if (report.metrics.sspObligationCount > 0) {
    lines.push(`| ASC 606 SSP Performance Obligations | ${report.metrics.sspObligationCount} (Total Txn Price: ${formatMoney(report.metrics.sspTotalTransactionPrice ?? 0, report.currency)}) |`);
  }
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Deterministic ASC 606 / IFRS 15 Audit Checks");
    lines.push("| ID | Status | Period | Check | Expected | Actual | Detail |");
    lines.push("| --- | :---: | --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      lines.push(
        `| ${c.id} | **${c.status}** | ${mdEsc(c.period ?? "—")} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.warnings.length > 0) {
    lines.push("## Warnings & Scope Notes");
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 606 / IFRS 15 verification)._`);
  return lines.join("\n");
}
