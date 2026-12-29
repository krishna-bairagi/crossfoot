/**
 * Crossfoot v5.0.0 — Institutional ASC 820 / IFRS 13 Fair Value Measurement Hierarchy
 * (Level 1 / Level 2 / Level 3 + NAV Practical Expedient), Level 3 Recurring Rollforward
 * & Quantitative Unobservable Input Bounds Audit Engine!
 *
 * Hardened against Round 40 Staff Red-Team Audit (`RT40-01` .. `RT40-18`):
 *  - Path A (Multi-Table Fair Value Hierarchy — Assets & Liabilities, 2-Row Stacked Headers, Category Subtotals):
 *    1. Horizontal Cross-Foot (`FV_HIERARCHY_HORIZONTAL_PROOF`): L1 + L2 + L3 + NAV + Netting === Total Fair Value!
 *    2. Vertical Column Roll-Up (`FV_HIERARCHY_VERTICAL_PROOF`): Category Subtotals verified without double-counting into Section Totals!
 *    3. Level 3 Concentration Governance Watch (`FV_LEVEL3_CONCENTRATION_WATCH`): >25% watch on Assets/General ONLY (never false-flags Liabilities!).
 *  - Path B (Multi-Section Stacked & Columnar Level 3 Recurring Rollforward — ASC 820-10-50-2(c)):
 *    4. Combined SEC 10-K net lines (`Purchases, sales, issuances and settlements, net`, `Transfers in/out, net`),
 *       Liability credit-negative sign conventions, Realized+Unrealized Earnings Split Proof, Chronological Carryforward,
 *       Columnar asset-class horizontal/vertical proofs, and Path A <-> Path B Level 3 Ending Tie-Out!
 *  - Path C (Multi-Table Quantitative Unobservable Inputs — ASC 820-10-50-2(bbb)):
 *    5. Explicit `Unobservable Input` column detection, exact unit classification (`PERCENT_DECIMAL` / `PERCENT_WHOLE` / `BPS` / `CURRENCY` / `MULTIPLE`),
 *       strict `Min <= Weighted Average <= Max` bounds, zero false activation on non-FV tables!
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export type FairValueCheckKind =
  | "FV_HIERARCHY_HORIZONTAL_PROOF"
  | "FV_HIERARCHY_VERTICAL_PROOF"
  | "FV_LEVEL3_ROLLFORWARD_PROOF"
  | "FV_UNOBSERVABLE_INPUT_BOUNDS"
  | "FV_LEVEL3_CONCENTRATION_WATCH"
  | "FV_EVAL_ERROR";

export type FairValueInputUnitKind =
  | "PERCENT_DECIMAL"
  | "PERCENT_WHOLE"
  | "BPS"
  | "CURRENCY"
  | "MULTIPLE"
  | "NUMBER";

export interface FairValueCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface FairValueAuditCheck {
  id: string;
  kind: FairValueCheckKind;
  accountKey?: string;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: FairValueCellRef[];
}

export interface FairValueHierarchyRowSummary {
  sheet: string;
  currency: string;
  section: "ASSETS" | "LIABILITIES" | "GENERAL";
  label: string;
  isTotalRow: boolean;
  level1: number;
  level2: number;
  level3: number;
  navExpedient: number;
  netting: number;
  expectedTotal: number;
  reportedTotal: number;
  variance: number;
  status: "PASS" | "FAIL";
  refs: FairValueCellRef[];
}

export interface FairValueLevel3PeriodSnapshot {
  sheet: string;
  currency: string;
  section: "ASSETS" | "LIABILITIES" | "GENERAL";
  period: string;
  periodIndex: number;
  begLevel3?: number;
  gainsLossesPnl?: number;
  realizedGainsPnl?: number;
  unrealizedGainsPnl?: number;
  gainsLossesOci?: number;
  purchases?: number;
  issuances?: number;
  sales?: number;
  settlements?: number;
  netActivity?: number;
  transfersIn?: number;
  transfersOut?: number;
  netTransfers?: number;
  fxOther?: number;
  endLevel3?: number;
  unrealizedStillHeld?: number;
  refs: FairValueCellRef[];
}

export interface FairValueInputBoundSummary {
  sheet: string;
  inputLabel: string;
  minVal: number;
  maxVal: number;
  weightedAvg?: number;
  isPercent: boolean;
  unitKind: FairValueInputUnitKind;
  status: "PASS" | "FAIL";
  refs: FairValueCellRef[];
}

export interface FairValueAuditMetrics {
  standardLabel: string;
  hasHierarchyTable: boolean;
  hasLevel3Rollforward: boolean;
  hasUnobservableInputs: boolean;
  hierarchyRowCount: number;
  level3PeriodCount: number;
  inputBoundCount: number;
  latestTotalFairValue?: number;
  latestTotalFairValueCurrency?: string;
  latestLevel1?: number;
  latestLevel2?: number;
  latestLevel3?: number;
  latestLevel3Currency?: string;
  latestLevel3SharePct?: number;
}

export interface FairValueAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: FairValueAuditMetrics;
  hierarchyRows: FairValueHierarchyRowSummary[];
  level3Schedule: FairValueLevel3PeriodSnapshot[];
  inputBounds: FairValueInputBoundSummary[];
  checks: FairValueAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface FairValueAuditOptions {
  materiality?: number;
}

type L3SeriesKey =
  | "BEG_L3"
  | "GAINS_PNL"
  | "REALIZED_PNL"
  | "UNREALIZED_PNL"
  | "GAINS_OCI"
  | "PURCHASES"
  | "ISSUANCES"
  | "SALES"
  | "SETTLEMENTS"
  | "NET_ACTIVITY"
  | "TRANSFERS_IN"
  | "TRANSFERS_OUT"
  | "NET_TRANSFERS"
  | "FX_OTHER"
  | "END_L3"
  | "UNREALIZED_STILL_HELD";

const ADDITIVE_L3_KEYS = new Set<L3SeriesKey>([
  "GAINS_PNL",
  "REALIZED_PNL",
  "UNREALIZED_PNL",
  "GAINS_OCI",
  "PURCHASES",
  "ISSUANCES",
  "SALES",
  "SETTLEMENTS",
  "NET_ACTIVITY",
  "TRANSFERS_IN",
  "TRANSFERS_OUT",
  "NET_TRANSFERS",
  "FX_OTHER",
]);

interface ExtractedFvCell {
  value: number;
  rawNumber: number;
  scale: number;
  label: string;
  ref: FairValueCellRef;
  extraRefs?: FairValueCellRef[];
}

function allRefs(c?: ExtractedFvCell): FairValueCellRef[] {
  if (!c) return [];
  return [c.ref, ...(c.extraRefs ?? [])];
}

function detectCurrency(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/.test(text)) return "GBP";
  if (/\b(?:JPY|¥)\b|¥/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bSGD\b|S\$/i.test(text)) return "SGD";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bBRL\b|R\$/i.test(text)) return "BRL";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bUSD\b|US\$|\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(ccy: string): string {
  switch (ccy) {
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
      return "¥";
    case "CHF":
      return "CHF ";
    case "HKD":
      return "HK$";
    case "SGD":
      return "S$";
    case "NZD":
      return "NZ$";
    case "MXN":
      return "MX$";
    case "BRL":
      return "R$";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    default:
      return "$";
  }
}

function fmtCurrency(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

/** RT40-04: Unit-faithful formatter — zero 100x corruption on whole percentages, >250% volatilities, bps, or currency! */
function fmtInputVal(val: number, unitKind: FairValueInputUnitKind, ccy = "USD"): string {
  switch (unitKind) {
    case "PERCENT_DECIMAL":
      return `${(val * 100).toFixed(2)}%`;
    case "PERCENT_WHOLE":
      return `${val.toFixed(2)}%`;
    case "BPS":
      return `${val.toFixed(0)} bps`;
    case "CURRENCY":
      return `${currencySymbol(ccy)}${val.toFixed(2)}`;
    case "MULTIPLE":
      return `${val.toFixed(2)}x`;
    default:
      return `${val.toFixed(2)}`;
  }
}

function detectUnitScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (
    /(?:\bin\s+(?:thousands|000s?|'000|1000s?)\b|\$k\b|\(\s*\$?\s*(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*(?:k|000s?|'000|1000s?|thousands?)\s*\))/i.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function isPercentFormatCode(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function isCurrencyFormatCode(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return /[$€£¥]/.test(cleaned);
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  return "";
}

function getCellErrorString(cell: XlsxCellModel): string | null {
  const errRe = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!)$/i;
  if (typeof cell.evaluatedValue === "string" && errRe.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && errRe.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function isLikelyPeriodHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 48) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
    return true;
  }
  return false;
}

/** RT40-05: Ignore single-row A1 title banners when detecting whether labels live in Column A vs Column B! */
function detectLabelColumn(grid: Map<string, XlsxCellModel>, maxRow: number): number {
  let col1DataStrings = 0;
  let col2DataStrings = 0;
  const startR = maxRow >= 4 ? 3 : 1;
  for (let r = startR; r <= Math.min(maxRow, 50); r++) {
    const c1 = grid.get(`${r}:1`);
    const c2 = grid.get(`${r}:2`);
    if (c1 && getStringFromCell(c1)) col1DataStrings += 1;
    if (c2 && getStringFromCell(c2)) col2DataStrings += 1;
  }
  if (col1DataStrings === 0 && col2DataStrings >= 2) return 2;
  return 1;
}

interface HierarchyLayout {
  headerRow: number;
  headerRows: number[];
  labelCol: number;
  level1Col?: { col: number; label: string };
  level2Col?: { col: number; label: string };
  level3Col?: { col: number; label: string };
  navCol?: { col: number; label: string };
  nettingCol?: { col: number; label: string };
  totalCol: { col: number; label: string };
}

/** RT40-05 + RT40-06: Detect ALL Fair Value Hierarchy tables on a sheet (up to row 120), including 2-row stacked 10-K headers! */
function detectAllHierarchyLayouts(
  grid: Map<string, XlsxCellModel>,
  maxRow: number,
  maxCol: number,
  labelCol: number,
): HierarchyLayout[] {
  const layouts: HierarchyLayout[] = [];
  const rowHasNumeric = (r: number): boolean => {
    for (let c = labelCol + 1; c <= Math.min(maxCol, 24); c++) {
      const cell = grid.get(`${r}:${c}`);
      if (cell && getNumericFromCell(cell) !== null) return true;
    }
    return false;
  };

  let r = 1;
  while (r <= Math.min(maxRow, 120)) {
    if (rowHasNumeric(r)) {
      r += 1;
      continue;
    }

    const tryParseHeader = (rowsToMerge: number[]): HierarchyLayout | null => {
      let level1Col: HierarchyLayout["level1Col"];
      let level2Col: HierarchyLayout["level2Col"];
      let level3Col: HierarchyLayout["level3Col"];
      let navCol: HierarchyLayout["navCol"];
      let nettingCol: HierarchyLayout["nettingCol"];
      let bestTotalCol: { col: number; label: string; prio: number } | undefined;

      for (let c = labelCol + 1; c <= Math.min(maxCol, 24); c++) {
        const parts: string[] = [];
        for (const hr of rowsToMerge) {
          const cell = grid.get(`${hr}:${c}`);
          const st = cell ? getStringFromCell(cell) : "";
          if (st) parts.push(st);
        }
        const s = parts.join(" ").trim();
        if (!s) continue;
        const low = s.toLowerCase();

        if (/\blevel\s*1\b/i.test(low) && !level1Col) {
          level1Col = { col: c, label: s };
        } else if (/\blevel\s*2\b/i.test(low) && !level2Col) {
          level2Col = { col: c, label: s };
        } else if (/\blevel\s*3\b/i.test(low) && !level3Col) {
          level3Col = { col: c, label: s };
        } else if (/\b(?:nav|net\s+asset\s+value|practical\s+expedient|measured\s+at\s+nav)\b/i.test(low) && !navCol) {
          navCol = { col: c, label: s };
        } else if (/\b(?:netting|collateral|counterparty\s+netting|cash\s+collateral)\b/i.test(low) && !nettingCol) {
          nettingCol = { col: c, label: s };
        } else {
          // RT40-05: Prioritize "Total Fair Value" (prio 3) > "Fair Value" / "Total" (prio 2) > "Total Carrying Value" (prio 1)!
          let prio = 0;
          if (/\b(?:total\s+(?:fair\s+value|measured\s+at\s+fair\s+value)|total\s+estimated\s+fair\s+value)\b/i.test(low)) {
            prio = 3;
          } else if (/^(?:total|fair\s+value|estimated\s+fair\s+value)(?:\s*\(?\$?\)?)?$/i.test(low.trim())) {
            prio = 2;
          } else if (/\btotal\s+carrying\b/i.test(low)) {
            prio = 1;
          }
          if (prio > 0 && (!bestTotalCol || prio >= bestTotalCol.prio)) {
            // Never let lower-priority "Total Carrying Value" overwrite "Total Fair Value"!
            if (!bestTotalCol || prio > bestTotalCol.prio || (prio === bestTotalCol.prio && prio >= 2)) {
              bestTotalCol = { col: c, label: s, prio };
            }
          }
        }
      }

      const levelCount = (level1Col ? 1 : 0) + (level2Col ? 1 : 0) + (level3Col ? 1 : 0);
      if (levelCount >= 2 && bestTotalCol) {
        return {
          headerRow: rowsToMerge[rowsToMerge.length - 1]!,
          headerRows: rowsToMerge,
          labelCol,
          level1Col,
          level2Col,
          level3Col,
          navCol,
          nettingCol,
          totalCol: { col: bestTotalCol.col, label: bestTotalCol.label },
        };
      }
      return null;
    };

    // First try single-row header; if not found and r+1 is also non-numeric, try 2-row stacked header (r + r+1)!
    const single = tryParseHeader([r]);
    if (single) {
      layouts.push(single);
      r += 1;
      continue;
    }
    if (r + 1 <= maxRow && !rowHasNumeric(r + 1)) {
      const stacked = tryParseHeader([r, r + 1]);
      if (stacked) {
        layouts.push(stacked);
        r += 2;
        continue;
      }
    }
    r += 1;
  }
  return layouts;
}

interface UnobservableInputLayout {
  headerRow: number;
  labelCol: number;
  inputLabelCol?: number;
  minCol: { col: number; label: string };
  maxCol: { col: number; label: string };
  weightedAvgCol?: { col: number; label: string };
}

/** RT40-10 + RT40-11 + RT40-15: Detect ALL candidate Min/Max/Weighted-Avg tables, find explicit Unobservable Input column, and NEVER match "Low Risk" / "High Yield"! */
function detectAllUnobservableInputLayouts(
  grid: Map<string, XlsxCellModel>,
  maxRow: number,
  maxCol: number,
  labelCol: number,
  skipRows: Set<number>,
): UnobservableInputLayout[] {
  const layouts: UnobservableInputLayout[] = [];
  for (let r = 1; r <= Math.min(maxRow, 160); r++) {
    if (skipRows.has(r)) continue;
    let minCol: { col: number; label: string } | undefined;
    let maxColObj: { col: number; label: string } | undefined;
    let weightedAvgCol: { col: number; label: string } | undefined;
    let inputLabelCol: number | undefined;

    for (let c = labelCol; c <= Math.min(maxCol, 20); c++) {
      const cell = grid.get(`${r}:${c}`);
      const s = cell ? getStringFromCell(cell) : "";
      if (!s) continue;
      const low = s.toLowerCase().trim();

      if (
        c > labelCol &&
        /\b(?:unobservable\s+inputs?|valuation\s+inputs?|significant\s+inputs?|key\s+inputs?|inputs?|assumptions?)\b/i.test(low) &&
        !inputLabelCol
      ) {
        inputLabelCol = c;
      } else if (
        c > labelCol &&
        (/^(?:min(?:imum)?|range\s+low|low(?:\s+end|\s+range)?)(?:\s*\([^)]*\))?$/i.test(low) ||
          /\b(?:min(?:imum)?\s+(?:value|input|rate|range)|range\s*[-:]\s*min)\b/i.test(low)) &&
        !minCol
      ) {
        minCol = { col: c, label: s };
      } else if (
        c > labelCol &&
        (/^(?:max(?:imum)?|range\s+high|high(?:\s+end|\s+range)?)(?:\s*\([^)]*\))?$/i.test(low) ||
          /\b(?:max(?:imum)?\s+(?:value|input|rate|range)|range\s*[-:]\s*max)\b/i.test(low)) &&
        !maxColObj
      ) {
        maxColObj = { col: c, label: s };
      } else if (
        c > labelCol &&
        (/\b(?:weighted\s+avg\.?|weighted\s+average|wtd\.?\s*avg\.?)\b/i.test(low) ||
          /^(?:average|avg\.?|mean|median)(?:\s*\([^)]*\))?$/i.test(low)) &&
        !weightedAvgCol
      ) {
        weightedAvgCol = { col: c, label: s };
      }
    }

    if (minCol && maxColObj) {
      layouts.push({
        headerRow: r,
        labelCol,
        inputLabelCol,
        minCol,
        maxCol: maxColObj,
        weightedAvgCol,
      });
    }
  }
  return layouts;
}

function classifyL3Label(label: string): L3SeriesKey | null {
  const l = label.toLowerCase().trim();
  if (!l || /%|\b(?:ratio|pct|percent|weight|share\s+of)\b/i.test(l)) return null;

  // ASC 820-10-50-2(d): Change in unrealized gains/(losses) still held at reporting date (check BEFORE generic unrealized P&L!)
  if (/\b(?:still\s+held|held\s+at\s+(?:reporting\s+date|period\s+end|year\s+end|end\s+of\s+period))\b/i.test(l)) {
    return "UNREALIZED_STILL_HELD";
  }

  // Beginning / Ending Level 3 Balance
  if (/\b(?:beginning|opening)\s+(?:level\s*3|l3|fair\s+value)?\s*balance\b|\bbalance\s+(?:at|as\s+of)\s+(?:beginning|january\s+1|jan\s+1)\b|\b(?:beginning|opening)\s+level\s*3\b/i.test(l)) {
    return "BEG_L3";
  }
  if (/\b(?:ending|closing)\s+(?:level\s*3|l3|fair\s+value)?\s*balance\b|\bbalance\s+(?:at|as\s+of)\s+(?:end|december\s+31|dec\s+31)\b|\b(?:ending|closing)\s+level\s*3\b/i.test(l)) {
    return "END_L3";
  }

  // Gains / Losses in OCI vs P&L (Earnings)
  if (/\b(?:other\s+comprehensive|\boci\b)\b/i.test(l) && /\b(?:gains?|loss(?:es)?|changes?|fair\s+value|revaluations?)\b/i.test(l)) {
    return "GAINS_OCI";
  }
  // Check single-side Realized / Unrealized P&L BEFORE generic GAINS_PNL!
  if (/\brealized\s+(?:gains?|loss(?:es)?)\b/i.test(l) && !/\bunrealized\b/i.test(l)) {
    return "REALIZED_PNL";
  }
  if (/\bunrealized\s+(?:gains?|loss(?:es)?)\b/i.test(l) && !/\brealized\b/i.test(l)) {
    return "UNREALIZED_PNL";
  }
  if (
    /\b(?:total\s+)?(?:realized\s+and\s+unrealized|net)\s+(?:gains?|loss(?:es)?)\b|\b(?:gains?|loss(?:es)?)\s*(?:\(loss(?:es)?\)|\/\(loss(?:es)?\))?\s*(?:included\s+in|in|recognized\s+in)\s+(?:earnings|net\s+income|p&l|profit|income\s+statement)\b/i.test(
      l,
    )
  ) {
    return "GAINS_PNL";
  }

  // RT40-02: Combined SEC 10-K Net Transfers & Combined Net Activity lines (MUST be matched BEFORE single-sided rules!)
  const hasTrIn = /\btransfers?\s+in(?:to)?\b|\binto\s+level\s*3\b/i.test(l);
  const hasTrOut = /\btransfers?\s+out\b|\bout\s+of\s+level\s*3\b|\(\s*out\s*\)/i.test(l);
  if ((hasTrIn && hasTrOut) || /\bnet\s+transfers?\b/i.test(l)) {
    return "NET_TRANSFERS";
  }
  if (hasTrIn && !hasTrOut) return "TRANSFERS_IN";
  if (hasTrOut && !hasTrIn) return "TRANSFERS_OUT";

  const hasPurch = /\bpurchases?\b/i.test(l);
  const hasIssu = /\bissuances?\b/i.test(l);
  const hasSales = /\bsales?\b/i.test(l);
  const hasSettl = /\b(?:settlements?|redemptions?|maturities)\b/i.test(l);
  const actFlagCount = (hasPurch ? 1 : 0) + (hasIssu ? 1 : 0) + (hasSales ? 1 : 0) + (hasSettl ? 1 : 0);
  if (actFlagCount >= 2) {
    return "NET_ACTIVITY";
  }
  if (hasPurch) return "PURCHASES";
  if (hasIssu) return "ISSUANCES";
  if (hasSales) return "SALES";
  if (hasSettl) return "SETTLEMENTS";

  // FX Translation / Other Level 3 Activity
  if (/\b(?:foreign\s+currency|fx\s+translation|currency\s+translation|acquisitions?|divestitures?|other\s+(?:changes?|activity|adjustments?))\b/i.test(l)) {
    return "FX_OTHER";
  }

  return null;
}

function outflowMagnitude(cell?: ExtractedFvCell): number {
  if (!cell) return 0;
  return cell.value > 0 ? -cell.value : cell.value;
}

function inflowMagnitude(cell?: ExtractedFvCell): number {
  if (!cell) return 0;
  return cell.value < 0 ? -cell.value : cell.value;
}

function isQuantitativeInputLabel(label: string): boolean {
  return /\b(?:discount\s+rate|wacc|exit\s+multiple|ebitda\s+multiple|revenue\s+multiple|terminal\s+growth|volatility|cap(?:italization)?\s+rate|prepayment|default\s+rate|recovery\s+rate|loss\s+severity|credit\s+spread|yield|marketability\s+discount|dlom|minority\s+discount|illiquidity|growth\s+rate|margin|multiple|share\s+price)\b/i.test(
    label,
  );
}

/** RT40-04: Classify a Quantitative Unobservable Input row's display/export unit cleanly across ALL cells in the row! */
function classifyInputUnitKind(
  label: string,
  minCell: XlsxCellModel | undefined,
  maxCell: XlsxCellModel | undefined,
  avgCell: XlsxCellModel | undefined,
  minNum: number,
  maxNum: number,
  avgNum: number | null,
): FairValueInputUnitKind {
  if (isPercentFormatCode(minCell?.numFmt) || isPercentFormatCode(maxCell?.numFmt) || isPercentFormatCode(avgCell?.numFmt)) {
    return "PERCENT_DECIMAL";
  }
  if (/\b(?:bps|basis\s+points?)\b/i.test(label)) return "BPS";
  if (
    isCurrencyFormatCode(minCell?.numFmt) ||
    isCurrencyFormatCode(maxCell?.numFmt) ||
    /\b(?:price|per\s+share|dollar|\$|usd|eur|gbp)\b/i.test(label)
  ) {
    return "CURRENCY";
  }
  if (/\b(?:multiple|ev\/|ebitda|revenue\s+mult|p\/e)\b/i.test(label)) return "MULTIPLE";
  if (
    /\b(?:rate|wacc|volatility|yield|growth|margin|spread|discount|prepayment|default|recovery|severity|dlom|%)\b/i.test(label)
  ) {
    const vals = [Math.abs(minNum), Math.abs(maxNum), ...(avgNum !== null ? [Math.abs(avgNum)] : [])];
    const rowMax = Math.max(...vals);
    const hasExplicitPctParen = /\(\s*%\s*\)/i.test(label);
    // If label explicitly says "(%)" and max >= 1.0, user entered whole percentage points (e.g. 1.5, 2.5 or -2, 3)!
    if (hasExplicitPctParen && rowMax >= 1.0) return "PERCENT_WHOLE";
    // Otherwise if every value in the row is <= 1.0 (e.g. 0.095..0.145), it's decimal percentage; if > 1.0 (e.g. 9.5..14.5), whole percentage!
    return rowMax <= 1.0 ? "PERCENT_DECIMAL" : "PERCENT_WHOLE";
  }
  return "NUMBER";
}

export function runFairValueAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: FairValueAuditOptions = {},
): FairValueAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): FairValueAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 820 / IFRS 13",
      hasHierarchyTable: false,
      hasLevel3Rollforward: false,
      hasUnobservableInputs: false,
      hierarchyRowCount: 0,
      level3PeriodCount: 0,
      inputBoundCount: 0,
    },
    hierarchyRows: [],
    level3Schedule: [],
    inputBounds: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) return emptyReport();

  let wbBanner = "";
  for (const sh of wb.sheets) {
    if (/^_Crossfoot_/i.test(sh.name)) continue;
    wbBanner += sh.name + " ";
    for (const c of sh.cells.values()) {
      if (c.row <= 3) {
        const s = getStringFromCell(c);
        if (s) wbBanner += s + " ";
      }
    }
  }
  const wbCurrency = detectCurrency(wbBanner) ?? "USD";
  const wbScale = detectUnitScaleFromText(wbBanner);

  const checks: FairValueAuditCheck[] = [];
  const hierarchyRows: FairValueHierarchyRowSummary[] = [];
  const level3Schedule: FairValueLevel3PeriodSnapshot[] = [];
  const inputBounds: FairValueInputBoundSummary[] = [];
  const warnings: string[] = [];

  const pushCheck = (c: Omit<FairValueAuditCheck, "id">) => {
    checks.push({ id: `FV-${checks.length + 1}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 820 / IFRS 13";
  let anySheetMatched = false;
  let hasHierarchyTable = false;
  let hasLevel3Rollforward = false;
  let hasUnobservableInputs = false;

  let latestTotalFairValue: number | undefined;
  let latestTotalFairValueCcy: string | undefined;
  let latestLevel1: number | undefined;
  let latestLevel2: number | undefined;
  let latestHierarchyLevel3: number | undefined;
  let latestHierarchyLevel3Ccy: string | undefined;
  let latestHierarchyLevel3Ref: FairValueCellRef | undefined;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;

    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    let bannerText = sheet.name + " ";
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      grid.set(`${cell.row}:${cell.col}`, cell);
      if (cell.row <= 4) {
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIfrs13 = /\bifrs\s*13\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc820 = /\basc\s*820\b/i.test(bannerText);
    const sheetStd =
      mentionsIfrs13 && !mentionsAsc820 ? "IFRS 13" : mentionsAsc820 && !mentionsIfrs13 ? "ASC 820" : "ASC 820 / IFRS 13";
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    const labelCol = detectLabelColumn(grid, maxRow);
    const consumedRows = new Set<number>();

    // ── PATH A: Multi-Table Fair Value Measurement Hierarchy (L1/L2/L3/NAV/Netting === Total) ──
    const hLayouts = detectAllHierarchyLayouts(grid, maxRow, maxCol, labelCol);
    for (let li = 0; li < hLayouts.length; li++) {
      const hLayout = hLayouts[li]!;
      const nextLayoutFirstHeaderRow =
        li + 1 < hLayouts.length ? hLayouts[li + 1]!.headerRows[0]! : Math.min(maxRow, 250) + 1;

      hasHierarchyTable = true;
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = sheetCurrency;
      seenCurrencies.add(sheetCurrency);
      if (primaryStandard === "ASC 820 / IFRS 13" && sheetStd !== "ASC 820 / IFRS 13") {
        primaryStandard = sheetStd;
      }
      for (const hr of hLayout.headerRows) consumedRows.add(hr);

      const hCols: Array<{ key: "L1" | "L2" | "L3" | "NAV" | "NET" | "TOT"; col: number; label: string }> = [];
      if (hLayout.level1Col) hCols.push({ key: "L1", ...hLayout.level1Col });
      if (hLayout.level2Col) hCols.push({ key: "L2", ...hLayout.level2Col });
      if (hLayout.level3Col) hCols.push({ key: "L3", ...hLayout.level3Col });
      if (hLayout.navCol) hCols.push({ key: "NAV", ...hLayout.navCol });
      if (hLayout.nettingCol) hCols.push({ key: "NET", ...hLayout.nettingCol });
      hCols.push({ key: "TOT", ...hLayout.totalCol });

      // Pre-scan rows in this table to see if an explicit "Total Financial Assets" exists (so "Total Investments" acts as a category subtotal rather than prematurely resetting secAcc!)
      let tableHasExplicitTotalAssets = false;
      for (let sr = hLayout.headerRow + 1; sr < nextLayoutFirstHeaderRow; sr++) {
        const lc = grid.get(`${sr}:${hLayout.labelCol}`);
        const s = lc ? getStringFromCell(lc) : "";
        if (/\btotal\s+(?:financial\s+)?assets(?:\s+(?:measured\s+)?at\s+fair\s+value)?\b/i.test(s)) {
          tableHasExplicitTotalAssets = true;
          break;
        }
      }

      let curSection: "ASSETS" | "LIABILITIES" | "GENERAL" = "GENERAL";
      const makeAcc = () => ({
        L1: 0,
        L2: 0,
        L3: 0,
        NAV: 0,
        NET: 0,
        TOT: 0,
        count: 0,
        refsByCol: new Map<string, FairValueCellRef[]>(),
        hasErrByCol: new Set<string>(),
      });
      let secAcc = makeAcc();
      let subAcc = makeAcc();
      let pathADataCount = 0;

      for (let r = hLayout.headerRow + 1; r < nextLayoutFirstHeaderRow; r++) {
        const lblCell = grid.get(`${r}:${hLayout.labelCol}`);
        const label = lblCell ? getStringFromCell(lblCell) : "";
        if (!label) continue;

        let rowHasAnyVal = false;
        let rowHasEvalErr = false;
        let rowPeriodHits = 0;
        let rowMinMaxHits = 0;

        for (const hc of hCols) {
          const cell = grid.get(`${r}:${hc.col}`);
          if (!cell) continue;
          const err = getCellErrorString(cell);
          if (err) {
            rowHasEvalErr = true;
            rowHasAnyVal = true;
            secAcc.hasErrByCol.add(hc.key);
            subAcc.hasErrByCol.add(hc.key);
            pushCheck({
              kind: "FV_EVAL_ERROR",
              accountKey: `HIERARCHY_COL_${hc.key}_${curSection}`,
              sheet: sheet.name,
              title: `Formula Error on Fair Value Hierarchy "${label}" (${hc.label})`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: err,
              detail: `Cell ${sheet.name}!${cell.address} ("${label}" / "${hc.label}") evaluated to Excel error ${err}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label: `${label} (${hc.label})` }],
            });
          } else if (getNumericFromCell(cell) !== null) {
            rowHasAnyVal = true;
          } else {
            const st = getStringFromCell(cell);
            if (st) {
              if (isLikelyPeriodHeader(st)) rowPeriodHits += 1;
              if (/\b(?:min(?:imum)?|max(?:imum)?|weighted\s+avg|weighted\s+average)\b/i.test(st)) rowMinMaxHits += 1;
            }
          }
        }

        // Stop this table if a supplementary Level 3 Rollforward or Quantitative Inputs table begins below (and there isn't another Hierarchy table right below!)
        if (!rowHasAnyVal && pathADataCount >= 1 && (rowPeriodHits >= 1 || rowMinMaxHits >= 2)) {
          break;
        }
        if (!rowHasAnyVal) {
          if (/\b(?:financial\s+)?liabilities\b/i.test(label) && !/\bassets\b/i.test(label)) {
            curSection = "LIABILITIES";
            secAcc = makeAcc();
            subAcc = makeAcc();
          } else if (/\b(?:financial\s+)?assets\b/i.test(label) && !/\bliabilities\b/i.test(label)) {
            curSection = "ASSETS";
            secAcc = makeAcc();
            subAcc = makeAcc();
          }
          continue;
        }

        consumedRows.add(r);
        pathADataCount += 1;

        // RT40-01: Distinguish Net Assets, Top-Level Section Totals vs Intermediate Category Subtotals!
        const isNetAssetsRow = /\bnet\s+(?:financial\s+)?assets(?:\s+(?:measured\s+)?at\s+fair\s+value)?\b/i.test(label);
        const isSectionTotal =
          isNetAssetsRow ||
          /\b(?:total\s+(?:financial\s+)?assets(?:\s+(?:measured\s+)?at\s+fair\s+value)?|total\s+(?:financial\s+)?liabilities(?:\s+(?:measured\s+)?at\s+fair\s+value)?|total\s+(?:assets|liabilities)\s+(?:measured\s+)?at\s+fair\s+value|total\s+fair\s+value)\b/i.test(
            label,
          ) ||
          (!tableHasExplicitTotalAssets && /\btotal\s+investments\b/i.test(label)) ||
          /^total$/i.test(label.trim());

        const isCategorySubtotal =
          !isSectionTotal &&
          (/^subtotal\b/i.test(label.trim()) ||
            /\bsubtotal\b/i.test(label) ||
            /^total\s+(?:debt|equity|fixed\s+income|derivative|marketable|private|alternative|cash|money\s+market|government|corporate|municipal|available[\s-]*for[\s-]*sale|trading|investments)\b/i.test(
              label.trim(),
            ));

        const rowSection: "ASSETS" | "LIABILITIES" | "GENERAL" = isNetAssetsRow ? "GENERAL" : curSection;

        const vals: Record<"L1" | "L2" | "L3" | "NAV" | "NET" | "TOT", number | null> = {
          L1: null,
          L2: null,
          L3: null,
          NAV: null,
          NET: null,
          TOT: null,
        };
        const cellRefs: Partial<Record<"L1" | "L2" | "L3" | "NAV" | "NET" | "TOT", FairValueCellRef>> = {};
        for (const hc of hCols) {
          const cell = grid.get(`${r}:${hc.col}`);
          if (!cell) continue;
          const n = getNumericFromCell(cell);
          if (n !== null) {
            vals[hc.key] = n * sheetScale;
            cellRefs[hc.key] = { sheet: sheet.name, address: cell.address, label: `${label} (${hc.label})` };
          }
        }

        // Check 1A: Horizontal Cross-Foot Proof (L1 + L2 + L3 + NAV + Netting === Total Fair Value)
        if (!rowHasEvalErr && vals.TOT !== null) {
          const anyComp =
            vals.L1 !== null || vals.L2 !== null || vals.L3 !== null || vals.NAV !== null || vals.NET !== null;
          if (anyComp) {
            const l1 = vals.L1 ?? 0;
            const l2 = vals.L2 ?? 0;
            const l3 = vals.L3 ?? 0;
            const nav = vals.NAV ?? 0;
            const net = vals.NET ?? 0;
            const expTot = l1 + l2 + l3 + nav + net;
            const actTot = vals.TOT;
            const diff = Math.abs(actTot - expTot);
            const ok = diff <= moneyTol;
            const refs = Object.values(cellRefs).filter((x): x is FairValueCellRef => Boolean(x));

            hierarchyRows.push({
              sheet: sheet.name,
              currency: sheetCurrency,
              section: rowSection,
              label,
              isTotalRow: isSectionTotal || isCategorySubtotal,
              level1: l1,
              level2: l2,
              level3: l3,
              navExpedient: nav,
              netting: net,
              expectedTotal: expTot,
              reportedTotal: actTot,
              variance: actTot - expTot,
              status: ok ? "PASS" : "FAIL",
              refs,
            });

            pushCheck({
              kind: "FV_HIERARCHY_HORIZONTAL_PROOF",
              accountKey: `HIERARCHY_ROW_${rowSection}_${r}`,
              sheet: sheet.name,
              title: ok
                ? `ASC 820 Hierarchy Horizontal Proof: ${label}`
                : `ASC 820 Hierarchy Horizontal Break: ${label}`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expTot,
              actualValue: actTot,
              formattedExpected: fmtCurrency(expTot, sheetCurrency),
              formattedActual: fmtCurrency(actTot, sheetCurrency),
              detail: ok
                ? `Level 1 + Level 2 + Level 3${vals.NAV !== null ? " + NAV" : ""}${vals.NET !== null ? " + Netting" : ""} (${fmtCurrency(expTot, sheetCurrency)}) ties to ${hLayout.totalCol.label} (${fmtCurrency(actTot, sheetCurrency)}) on "${label}".`
                : `Hierarchy components sum to ${fmtCurrency(expTot, sheetCurrency)}, but ${hLayout.totalCol.label} reports ${fmtCurrency(actTot, sheetCurrency)} on "${label}" (variance ${fmtCurrency(diff, sheetCurrency)}).`,
              refs,
            });
          }
        }

        // Check 1B: Category Subtotal OR Section Total Vertical Column Roll-Up Proof!
        if (isCategorySubtotal) {
          // Verify category subtotal against subAcc, then reset subAcc WITHOUT adding into secAcc (ZERO double-counting!)
          if (subAcc.count >= 1) {
            for (const hc of hCols) {
              if (subAcc.hasErrByCol.has(hc.key)) continue;
              const repVal = vals[hc.key];
              if (repVal === null) continue;
              const expVal = subAcc[hc.key];
              const diff = Math.abs(repVal - expVal);
              const ok = diff <= moneyTol;
              const refs = [
                ...(subAcc.refsByCol.get(hc.key) ?? []),
                ...(cellRefs[hc.key] ? [cellRefs[hc.key]!] : []),
              ];
              pushCheck({
                kind: "FV_HIERARCHY_VERTICAL_PROOF",
                accountKey: `HIERARCHY_SUBCOL_${hc.key}_${rowSection}`,
                sheet: sheet.name,
                title: ok
                  ? `Fair Value Category Subtotal: ${label} (${hc.label})`
                  : `Fair Value Category Subtotal Break: ${label} (${hc.label})`,
                status: ok ? "PASS" : "FAIL",
                severity: ok ? "GREEN" : "RED",
                expectedValue: expVal,
                actualValue: repVal,
                formattedExpected: fmtCurrency(expVal, sheetCurrency),
                formattedActual: fmtCurrency(repVal, sheetCurrency),
                detail: ok
                  ? `Sum of ${subAcc.count} category line(s) in ${hc.label} (${fmtCurrency(expVal, sheetCurrency)}) ties to ${label} (${fmtCurrency(repVal, sheetCurrency)}).`
                  : `Category lines in ${hc.label} sum to ${fmtCurrency(expVal, sheetCurrency)}, but ${label} reports ${fmtCurrency(repVal, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
                refs,
              });
            }
          }
          subAcc = makeAcc();
        } else if (isSectionTotal) {
          if (!isNetAssetsRow && secAcc.count >= 1) {
            for (const hc of hCols) {
              if (secAcc.hasErrByCol.has(hc.key)) continue;
              const repVal = vals[hc.key];
              if (repVal === null) continue;
              const expVal = secAcc[hc.key];
              const diff = Math.abs(repVal - expVal);
              const ok = diff <= moneyTol;
              const refs = [
                ...(secAcc.refsByCol.get(hc.key) ?? []),
                ...(cellRefs[hc.key] ? [cellRefs[hc.key]!] : []),
              ];
              pushCheck({
                kind: "FV_HIERARCHY_VERTICAL_PROOF",
                accountKey: `HIERARCHY_COL_${hc.key}_${rowSection}`,
                sheet: sheet.name,
                title: ok
                  ? `Fair Value Column Roll-Up: ${label} (${hc.label})`
                  : `Fair Value Column Roll-Up Break: ${label} (${hc.label})`,
                status: ok ? "PASS" : "FAIL",
                severity: ok ? "GREEN" : "RED",
                expectedValue: expVal,
                actualValue: repVal,
                formattedExpected: fmtCurrency(expVal, sheetCurrency),
                formattedActual: fmtCurrency(repVal, sheetCurrency),
                detail: ok
                  ? `Sum of ${secAcc.count} instrument line(s) in ${hc.label} (${fmtCurrency(expVal, sheetCurrency)}) ties to ${label} (${fmtCurrency(repVal, sheetCurrency)}).`
                  : `Instrument lines in ${hc.label} sum to ${fmtCurrency(expVal, sheetCurrency)}, but ${label} reports ${fmtCurrency(repVal, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
                refs,
              });
            }
          }

          // Check 1C (RT40-07): Level 3 Concentration Watch (> 25% of Total Fair Value) ONLY on Assets / General — NEVER false-flag Liabilities (e.g. Contingent Consideration)!
          if (!isNetAssetsRow && vals.TOT !== null && Math.abs(vals.TOT) > moneyTol && vals.L3 !== null) {
            const l3Share = Math.abs(vals.L3) / Math.abs(vals.TOT);
            if (rowSection !== "LIABILITIES" || latestTotalFairValue === undefined) {
              latestTotalFairValue = vals.TOT;
              latestTotalFairValueCcy = sheetCurrency;
              latestLevel1 = vals.L1 ?? 0;
              latestLevel2 = vals.L2 ?? 0;
              latestHierarchyLevel3 = vals.L3;
              latestHierarchyLevel3Ccy = sheetCurrency;
              latestHierarchyLevel3Ref = cellRefs.L3;
            }
            if (rowSection !== "LIABILITIES" && l3Share > 0.25) {
              pushCheck({
                kind: "FV_LEVEL3_CONCENTRATION_WATCH",
                accountKey: `L3_CONC_${rowSection}`,
                sheet: sheet.name,
                title: `High Level 3 Valuation Concentration Watch (${(l3Share * 100).toFixed(1)}%): ${label}`,
                status: "WARNING",
                severity: "AMBER",
                expectedValue: 0.25,
                actualValue: l3Share,
                formattedExpected: "<= 25.0%",
                formattedActual: `${(l3Share * 100).toFixed(1)}%`,
                detail: `Level 3 unobservable mark-to-model fair value (${fmtCurrency(vals.L3, sheetCurrency)}) represents ${(l3Share * 100).toFixed(1)}% of ${label} (${fmtCurrency(vals.TOT, sheetCurrency)}), exceeding the 25% institutional governance watch threshold.`,
                refs: [cellRefs.L3, cellRefs.TOT].filter((x): x is FairValueCellRef => Boolean(x)),
              });
            }
          }
          secAcc = makeAcc();
          subAcc = makeAcc();
        } else {
          // Leaf instrument row -> accumulate into BOTH subAcc and secAcc!
          secAcc.count += 1;
          subAcc.count += 1;
          for (const hc of hCols) {
            const v = vals[hc.key];
            if (v !== null) {
              secAcc[hc.key] += v;
              subAcc[hc.key] += v;
              const arrS = secAcc.refsByCol.get(hc.key) ?? [];
              const arrSub = subAcc.refsByCol.get(hc.key) ?? [];
              if (cellRefs[hc.key]) {
                arrS.push(cellRefs[hc.key]!);
                arrSub.push(cellRefs[hc.key]!);
              }
              secAcc.refsByCol.set(hc.key, arrS);
              subAcc.refsByCol.set(hc.key, arrSub);
            }
          }
        }
      }
    }

    // ── PATH C: Multi-Table Quantitative Unobservable Inputs Bounds (ASC 820-10-50-2(bbb)) ──
    const fvSheetHint = /\b(?:fair\s+value|asc\s*820|ifrs\s*13|level\s*3|unobservable|valuation\s+input)\b/i.test(bannerText);
    const inLayouts = detectAllUnobservableInputLayouts(grid, maxRow, maxCol, labelCol, consumedRows);
    for (const inLayout of inLayouts) {
      let inHits = 0;
      const inConsumed = new Set<number>([inLayout.headerRow]);
      let lastInstrumentLabel = "";

      for (let r = inLayout.headerRow + 1; r <= Math.min(maxRow, 250); r++) {
        if (consumedRows.has(r)) continue;
        const primaryLblCell = grid.get(`${r}:${inLayout.labelCol}`);
        const primaryLbl = primaryLblCell ? getStringFromCell(primaryLblCell) : "";
        if (primaryLbl) lastInstrumentLabel = primaryLbl;

        const inputLblCell = inLayout.inputLabelCol ? grid.get(`${r}:${inLayout.inputLabelCol}`) : undefined;
        const inputLbl = inputLblCell ? getStringFromCell(inputLblCell) : "";
        // RT40-10: Use explicit Unobservable Input column when present (with instrument context when helpful)!
        const effectiveLabel = inputLbl || primaryLbl;
        if (!effectiveLabel) {
          if (inHits > 0) break;
          continue;
        }
        const displayLabel =
          inputLbl && lastInstrumentLabel && inputLbl.toLowerCase() !== lastInstrumentLabel.toLowerCase()
            ? `${lastInstrumentLabel} — ${inputLbl}`
            : effectiveLabel;

        // RT40-11: Check fvSheetHint || isQuantitativeInputLabel(effectiveLabel) BEFORE emitting FV_EVAL_ERROR!
        const rowQualifies = fvSheetHint || isQuantitativeInputLabel(effectiveLabel);

        const minCell = grid.get(`${r}:${inLayout.minCol.col}`);
        const maxCell = grid.get(`${r}:${inLayout.maxCol.col}`);
        const avgCell = inLayout.weightedAvgCol ? grid.get(`${r}:${inLayout.weightedAvgCol.col}`) : undefined;

        const minErr = minCell ? getCellErrorString(minCell) : null;
        const maxErr = maxCell ? getCellErrorString(maxCell) : null;
        const avgErr = avgCell ? getCellErrorString(avgCell) : null;
        if (minErr || maxErr || avgErr) {
          if (!rowQualifies) continue;
          inConsumed.add(r);
          inHits += 1;
          hasUnobservableInputs = true;
          anySheetMatched = true;
          if (primaryCurrency === null) primaryCurrency = sheetCurrency;
          seenCurrencies.add(sheetCurrency);
          const badCell = minErr ? minCell! : maxErr ? maxCell! : avgCell!;
          const badErr = minErr ?? maxErr ?? avgErr!;
          pushCheck({
            kind: "FV_EVAL_ERROR",
            accountKey: `INPUT_ERR_${r}`,
            sheet: sheet.name,
            title: `Formula Error on Unobservable Input "${displayLabel}"`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: badErr,
            detail: `Cell ${sheet.name}!${badCell.address} ("${displayLabel}") evaluated to Excel error ${badErr}.`,
            refs: [{ sheet: sheet.name, address: badCell.address, label: displayLabel }],
          });
          continue;
        }

        const minNum = minCell ? getNumericFromCell(minCell) : null;
        const maxNum = maxCell ? getNumericFromCell(maxCell) : null;
        const avgNum = avgCell ? getNumericFromCell(avgCell) : null;
        if (minNum === null && maxNum === null && avgNum === null) {
          if (inHits > 0) break;
          continue;
        }
        if (minNum === null || maxNum === null) continue;
        if (!rowQualifies) continue;

        inConsumed.add(r);
        inHits += 1;
        hasUnobservableInputs = true;
        anySheetMatched = true;
        if (primaryCurrency === null) primaryCurrency = sheetCurrency;
        seenCurrencies.add(sheetCurrency);
        if (primaryStandard === "ASC 820 / IFRS 13" && sheetStd !== "ASC 820 / IFRS 13") {
          primaryStandard = sheetStd;
        }

        const unitKind = classifyInputUnitKind(effectiveLabel, minCell, maxCell, avgCell, minNum, maxNum, avgNum);
        const isPct = unitKind === "PERCENT_DECIMAL" || unitKind === "PERCENT_WHOLE";
        const refs: FairValueCellRef[] = [
          { sheet: sheet.name, address: minCell!.address, label: `${displayLabel} (${inLayout.minCol.label})` },
          { sheet: sheet.name, address: maxCell!.address, label: `${displayLabel} (${inLayout.maxCol.label})` },
          ...(avgCell && avgNum !== null
            ? [{ sheet: sheet.name, address: avgCell.address, label: `${displayLabel} (${inLayout.weightedAvgCol!.label})` }]
            : []),
        ];
        const eps = 1e-9;
        const rangeOk = minNum <= maxNum + eps;
        const avgOk = avgNum === null || (avgNum >= minNum - eps && avgNum <= maxNum + eps);
        const ok = rangeOk && avgOk;

        inputBounds.push({
          sheet: sheet.name,
          inputLabel: displayLabel,
          minVal: minNum,
          maxVal: maxNum,
          weightedAvg: avgNum ?? undefined,
          isPercent: isPct,
          unitKind,
          status: ok ? "PASS" : "FAIL",
          refs,
        });

        pushCheck({
          kind: "FV_UNOBSERVABLE_INPUT_BOUNDS",
          accountKey: `INPUT_BOUNDS_${r}`,
          sheet: sheet.name,
          title: ok
            ? `ASC 820 Unobservable Input Bounds: ${displayLabel}`
            : !rangeOk
              ? `ASC 820 Unobservable Input Range Inversion (Min > Max): ${displayLabel}`
              : `ASC 820 Unobservable Input Weighted Average Out-of-Range: ${displayLabel}`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: avgNum !== null ? Math.min(Math.max(avgNum, minNum), maxNum) : maxNum,
          actualValue: avgNum !== null ? avgNum : minNum,
          formattedExpected: `[${fmtInputVal(minNum, unitKind, sheetCurrency)}, ${fmtInputVal(maxNum, unitKind, sheetCurrency)}]`,
          formattedActual:
            avgNum !== null
              ? fmtInputVal(avgNum, unitKind, sheetCurrency)
              : `Min ${fmtInputVal(minNum, unitKind, sheetCurrency)} > Max ${fmtInputVal(maxNum, unitKind, sheetCurrency)}`,
          detail: ok
            ? `${displayLabel}: Min (${fmtInputVal(minNum, unitKind, sheetCurrency)}) <= ${avgNum !== null ? `Weighted Avg (${fmtInputVal(avgNum, unitKind, sheetCurrency)}) <= ` : ""}Max (${fmtInputVal(maxNum, unitKind, sheetCurrency)}).`
            : !rangeOk
              ? `${displayLabel}: Reported Min (${fmtInputVal(minNum, unitKind, sheetCurrency)}) exceeds Max (${fmtInputVal(maxNum, unitKind, sheetCurrency)}).`
              : `${displayLabel}: Reported Weighted Average (${fmtInputVal(avgNum!, unitKind, sheetCurrency)}) falls outside [${fmtInputVal(minNum, unitKind, sheetCurrency)}, ${fmtInputVal(maxNum, unitKind, sheetCurrency)}].`,
          refs,
        });
      }
      if (inHits > 0) {
        for (const cr of inConsumed) consumedRows.add(cr);
      }
    }

    // ── PATH B: Multi-Period Stacked OR Columnar Level 3 Recurring Fair Value Rollforward (ASC 820-10-50-2(c)) ──
    let headerRow = -1;
    let periods: Array<{ col: number; label: string; isTotalCol?: boolean }> = [];
    let isColumnarAssetClassMode = false;

    for (let r = 1; r <= Math.min(maxRow, 160); r++) {
      if (consumedRows.has(r)) continue;
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
          rp.push({ col: c, label: `FY ${num}` });
        } else if (str && isLikelyPeriodHeader(str)) {
          rp.push({ col: c, label: str });
        }
      }
      if (rp.length > periods.length) {
        periods = rp;
        headerRow = r;
      }
    }

    // RT40-08: Support Columnar Level 3 Asset-Class Schedules (e.g. "Corporate Debt | Private Equity | Total Level 3")!
    if (periods.length === 0) {
      for (let r = 1; r <= Math.min(maxRow, 40); r++) {
        if (consumedRows.has(r)) continue;
        const cols: Array<{ col: number; label: string; isTotalCol: boolean }> = [];
        let hasNumInRow = false;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 24); c++) {
          const cell = grid.get(`${r}:${c}`);
          if (!cell) continue;
          if (getNumericFromCell(cell) !== null) {
            hasNumInRow = true;
            break;
          }
          const st = getStringFromCell(cell);
          if (st) {
            const isTot = /\b(?:total\s+level\s*3|total\s+l3|total)\b/i.test(st);
            cols.push({ col: c, label: st, isTotalCol: isTot });
          }
        }
        if (!hasNumInRow && cols.length >= 2) {
          // Verify at least 2 numeric rows appear beneath these columns
          let dataHits = 0;
          for (let dr = r + 1; dr <= Math.min(maxRow, r + 25); dr++) {
            if (consumedRows.has(dr)) continue;
            if (cols.some((col) => { const c = grid.get(`${dr}:${col.col}`); return c && getNumericFromCell(c) !== null; })) {
              dataHits += 1;
            }
          }
          if (dataHits >= 2) {
            periods = cols;
            headerRow = r;
            isColumnarAssetClassMode = true;
            break;
          }
        }
      }
    }

    if (periods.length === 0) {
      const colCounts = new Map<number, number>();
      for (let r = 1; r <= Math.min(maxRow, 200); r++) {
        if (consumedRows.has(r)) continue;
        const c1 = grid.get(`${r}:${labelCol}`);
        if (!c1 || !getStringFromCell(c1)) continue;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 20); c++) {
          const cell = grid.get(`${r}:${c}`);
          if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) {
            colCounts.set(c, (colCounts.get(c) ?? 0) + 1);
          }
        }
      }
      let bestCol = -1;
      let bestCnt = 0;
      for (const [c, cnt] of colCounts.entries()) {
        if (cnt > bestCnt) {
          bestCnt = cnt;
          bestCol = c;
        }
      }
      if (bestCol >= labelCol + 1 && bestCnt >= 3) {
        const hc = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
        periods = [{ col: bestCol, label: (hc ? getStringFromCell(hc) : "") || "Current Period" }];
        headerRow = 1;
      }
    }
    if (periods.length === 0) continue;

    // RT40-14: Require EXPLICIT Level 3 anchor (NOT generic "Fair Value"!) so Goodwill "Fair Value Assessment Summary" never false-activates Path B!
    const isExplicitL3Banner = /\b(?:level\s*3|\bl3\b|unobservable)\b/i.test(bannerText);

    // RT40-03: Segment Path B into separate sub-tables (e.g. stacked "Level 3 Assets" + "Level 3 Liabilities")!
    interface L3SubTable {
      section: "ASSETS" | "LIABILITIES" | "GENERAL";
      hasAnchor: boolean;
      matchedKeys: Set<L3SeriesKey>;
      seriesByCol: Map<number, Map<L3SeriesKey, ExtractedFvCell>>;
      errorCellsByCol: Map<number, Map<L3SeriesKey, { errCode: string; label: string; ref: FairValueCellRef }>>;
    }
    const makeSubTable = (section: "ASSETS" | "LIABILITIES" | "GENERAL"): L3SubTable => ({
      section,
      hasAnchor: isExplicitL3Banner,
      matchedKeys: new Set(),
      seriesByCol: new Map(),
      errorCellsByCol: new Map(),
    });
    const initSec: "ASSETS" | "LIABILITIES" | "GENERAL" =
      /\bl3\s+liabilities|level\s*3\s+(?:financial\s+)?liabilities\b/i.test(bannerText) && !/\bassets\b/i.test(bannerText)
        ? "LIABILITIES"
        : /\bl3\s+assets|level\s*3\s+(?:financial\s+)?assets\b/i.test(bannerText) && !/\bliabilities\b/i.test(bannerText)
          ? "ASSETS"
          : "GENERAL";
    const subTables: L3SubTable[] = [makeSubTable(initSec)];
    let curSub = subTables[0]!;

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 350); r++) {
      if (consumedRows.has(r)) continue;
      const c1 = grid.get(`${r}:${labelCol}`);
      const label = c1 ? getStringFromCell(c1) : "";
      if (!label) continue;

      const rowHasNumOrErr = periods.some((p) => {
        const cell = grid.get(`${r}:${p.col}`);
        return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
      });

      // Detect section header splitting Assets vs Liabilities rollforwards
      if (!rowHasNumOrErr) {
        if (/\b(?:level\s*3\s+)?(?:financial\s+)?liabilities\b/i.test(label) && !/\bassets\b/i.test(label)) {
          if (curSub.matchedKeys.size > 0) {
            curSub = makeSubTable("LIABILITIES");
            subTables.push(curSub);
          } else {
            curSub.section = "LIABILITIES";
          }
          if (/\blevel\s*3|\bl3\b/i.test(label)) curSub.hasAnchor = true;
          continue;
        }
        if (/\b(?:level\s*3\s+)?(?:financial\s+)?assets\b/i.test(label) && !/\bliabilities\b/i.test(label)) {
          if (curSub.matchedKeys.size > 0) {
            curSub = makeSubTable("ASSETS");
            subTables.push(curSub);
          } else {
            curSub.section = "ASSETS";
          }
          if (/\blevel\s*3|\bl3\b/i.test(label)) curSub.hasAnchor = true;
          continue;
        }
        continue;
      }

      const key = classifyL3Label(label);
      if (!key) continue;

      // RT40-03: If a second BEG_L3 appears after END_L3, cleanly start a new sub-table!
      if (key === "BEG_L3" && curSub.matchedKeys.has("END_L3")) {
        curSub = makeSubTable("GENERAL");
        subTables.push(curSub);
      }

      if (/\blevel\s*3|\bl3\b/i.test(label) || key === "TRANSFERS_IN" || key === "TRANSFERS_OUT" || key === "NET_TRANSFERS" || key === "UNREALIZED_STILL_HELD") {
        curSub.hasAnchor = true;
      }

      const rowSc = detectUnitScaleFromText(label);
      const effSc = rowSc !== 1 ? rowSc : sheetScale;

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        if (isPercentFormatCode(cell.numFmt)) continue;
        const errCode = getCellErrorString(cell);
        if (errCode) {
          let ce = curSub.errorCellsByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            curSub.errorCellsByCol.set(p.col, ce);
          }
          ce.set(key, { errCode, label, ref: { sheet: sheet.name, address: cell.address, label } });
          curSub.matchedKeys.add(key);
          continue;
        }
        const num = getNumericFromCell(cell);
        if (num === null) continue;
        const val = num * effSc;

        let colMap = curSub.seriesByCol.get(p.col);
        if (!colMap) {
          colMap = new Map();
          curSub.seriesByCol.set(p.col, colMap);
        }
        const existing = colMap.get(key);
        if (!existing) {
          colMap.set(key, {
            value: val,
            rawNumber: num,
            scale: effSc,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
          curSub.matchedKeys.add(key);
        } else if (ADDITIVE_L3_KEYS.has(key)) {
          existing.value += val;
          existing.rawNumber += num;
          existing.extraRefs = [...(existing.extraRefs ?? []), { sheet: sheet.name, address: cell.address, label }];
        }
      }
    }

    for (let stIdx = 0; stIdx < subTables.length; stIdx++) {
      const st = subTables[stIdx]!;
      const hasRollforwardCore = st.matchedKeys.has("BEG_L3") && st.matchedKeys.has("END_L3");
      if (
        !st.hasAnchor ||
        (!hasRollforwardCore && !st.matchedKeys.has("TRANSFERS_IN") && !st.matchedKeys.has("TRANSFERS_OUT") && !st.matchedKeys.has("NET_TRANSFERS"))
      ) {
        continue;
      }

      hasLevel3Rollforward = true;
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = sheetCurrency;
      seenCurrencies.add(sheetCurrency);
      if (primaryStandard === "ASC 820 / IFRS 13" && sheetStd !== "ASC 820 / IFRS 13") {
        primaryStandard = sheetStd;
      }

      const secTag = st.section === "GENERAL" && subTables.length > 1 ? `S${stIdx + 1}` : st.section;
      const secSuffix = st.section === "LIABILITIES" ? " [Liabilities]" : st.section === "ASSETS" ? " [Assets]" : "";

      const timeline: Array<{
        period: string;
        parsed: NonNullable<ReturnType<typeof parsePureTemporalPeriod>>;
        begL3?: ExtractedFvCell;
        endL3?: ExtractedFvCell;
      }> = [];
      const seenTemporalKeys = new Set<string>();

      for (const pInfo of periods) {
        const col = pInfo.col;
        const period = pInfo.label;
        const m = st.seriesByCol.get(col) ?? new Map<L3SeriesKey, ExtractedFvCell>();
        const errs = st.errorCellsByCol.get(col) ?? new Map<L3SeriesKey, { errCode: string; label: string; ref: FairValueCellRef }>();
        if (m.size === 0 && errs.size === 0) continue;

        for (const [, eInfo] of errs.entries()) {
          pushCheck({
            kind: "FV_EVAL_ERROR",
            accountKey: `L3_ROLLFORWARD_${secTag}`,
            sheet: sheet.name,
            period,
            title: `Formula Error on Level 3 Rollforward ${eInfo.label} (${period})${secSuffix}`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: eInfo.errCode,
            detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.errCode}.`,
            refs: [eInfo.ref],
          });
        }
        const hasErr = (...keys: L3SeriesKey[]) => keys.some((k) => errs.has(k));

        const snapRefs: FairValueCellRef[] = [];
        for (const v of m.values()) snapRefs.push(...allRefs(v));

        level3Schedule.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          section: st.section,
          period,
          periodIndex: level3Schedule.length,
          begLevel3: m.get("BEG_L3")?.value,
          gainsLossesPnl: m.get("GAINS_PNL")?.value,
          realizedGainsPnl: m.get("REALIZED_PNL")?.value,
          unrealizedGainsPnl: m.get("UNREALIZED_PNL")?.value,
          gainsLossesOci: m.get("GAINS_OCI")?.value,
          purchases: m.get("PURCHASES")?.value,
          issuances: m.get("ISSUANCES")?.value,
          sales: m.get("SALES")?.value,
          settlements: m.get("SETTLEMENTS")?.value,
          netActivity: m.get("NET_ACTIVITY")?.value,
          transfersIn: m.get("TRANSFERS_IN")?.value,
          transfersOut: m.get("TRANSFERS_OUT")?.value,
          netTransfers: m.get("NET_TRANSFERS")?.value,
          fxOther: m.get("FX_OTHER")?.value,
          endLevel3: m.get("END_L3")?.value,
          unrealizedStillHeld: m.get("UNREALIZED_STILL_HELD")?.value,
          refs: snapRefs,
        });

        const parsedP = !isColumnarAssetClassMode ? parsePureTemporalPeriod(period) : null;
        if (parsedP) {
          const tk = `${parsedP.granularity}:${parsedP.seq}`;
          if (seenTemporalKeys.has(tk)) {
            warnings.push(`Duplicate temporal period header "${period}" detected on Level 3 sheet "${sheet.name}"; carryforward verified on the first occurrence.`);
          } else {
            seenTemporalKeys.add(tk);
            timeline.push({
              period,
              parsed: parsedP,
              begL3: m.get("BEG_L3"),
              endL3: m.get("END_L3"),
            });
          }
        }

        // Check 2C: Realized + Unrealized === Total Level 3 Earnings Gains/(Losses)
        const totalPnl = m.get("GAINS_PNL");
        const realPnl = m.get("REALIZED_PNL");
        const unrealPnl = m.get("UNREALIZED_PNL");
        if (!hasErr("GAINS_PNL", "REALIZED_PNL", "UNREALIZED_PNL") && totalPnl && realPnl && unrealPnl) {
          const expPnl = realPnl.value + unrealPnl.value;
          const diff = Math.abs(totalPnl.value - expPnl);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "FV_LEVEL3_ROLLFORWARD_PROOF",
            accountKey: `L3_EARNINGS_SPLIT_${secTag}`,
            sheet: sheet.name,
            period,
            title: ok
              ? `Level 3 Realized + Unrealized Earnings Proof (${period})${secSuffix}`
              : `Level 3 Earnings Split Break (${period})${secSuffix}`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expPnl,
            actualValue: totalPnl.value,
            formattedExpected: fmtCurrency(expPnl, sheetCurrency),
            formattedActual: fmtCurrency(totalPnl.value, sheetCurrency),
            detail: ok
              ? `Realized (${fmtCurrency(realPnl.value, sheetCurrency)}) + Unrealized (${fmtCurrency(unrealPnl.value, sheetCurrency)}) ties to Total Level 3 Earnings Gains/(Losses) (${fmtCurrency(totalPnl.value, sheetCurrency)}).`
              : `Realized + Unrealized equals ${fmtCurrency(expPnl, sheetCurrency)}, but Total Level 3 Earnings Gains/(Losses) reports ${fmtCurrency(totalPnl.value, sheetCurrency)}.`,
            refs: [...allRefs(realPnl), ...allRefs(unrealPnl), ...allRefs(totalPnl)],
          });
        }

        // Check 2A: Level 3 Recurring Fair Value Rollforward Proof!
        const begL3 = m.get("BEG_L3");
        const endL3 = m.get("END_L3");
        const oci = m.get("GAINS_OCI");
        const purch = m.get("PURCHASES");
        const issu = m.get("ISSUANCES");
        const sales = m.get("SALES");
        const settl = m.get("SETTLEMENTS");
        const netAct = m.get("NET_ACTIVITY");
        const trIn = m.get("TRANSFERS_IN");
        const trOut = m.get("TRANSFERS_OUT");
        const netTr = m.get("NET_TRANSFERS");
        const fxO = m.get("FX_OTHER");

        const pnlContribution = totalPnl ? totalPnl.value : (realPnl?.value ?? 0) + (unrealPnl?.value ?? 0);
        const hasAnyActivity = Boolean(
          totalPnl || realPnl || unrealPnl || oci || purch || issu || sales || settl || netAct || trIn || trOut || netTr || fxO,
        );
        if (
          !hasErr(
            "BEG_L3",
            "GAINS_PNL",
            "REALIZED_PNL",
            "UNREALIZED_PNL",
            "GAINS_OCI",
            "PURCHASES",
            "ISSUANCES",
            "SALES",
            "SETTLEMENTS",
            "NET_ACTIVITY",
            "TRANSFERS_IN",
            "TRANSFERS_OUT",
            "NET_TRANSFERS",
            "FX_OTHER",
            "END_L3",
          ) &&
          begL3 &&
          endL3 &&
          hasAnyActivity
        ) {
          // RT40-09: Handle credit-negative Liability rollforwards (`Beg < 0 && End < 0`) using signed values directly instead of forcing inflow/outflow sign flips!
          const isCreditNegative = begL3.value < -moneyTol && endL3.value < -moneyTol;
          const expEndL3 = isCreditNegative
            ? begL3.value +
              pnlContribution +
              (oci?.value ?? 0) +
              (purch?.value ?? 0) +
              (issu?.value ?? 0) +
              (sales?.value ?? 0) +
              (settl?.value ?? 0) +
              (netAct?.value ?? 0) +
              (trIn?.value ?? 0) +
              (trOut?.value ?? 0) +
              (netTr?.value ?? 0) +
              (fxO?.value ?? 0)
            : begL3.value +
              pnlContribution +
              (oci?.value ?? 0) +
              inflowMagnitude(purch) +
              inflowMagnitude(issu) +
              outflowMagnitude(sales) +
              outflowMagnitude(settl) +
              (netAct?.value ?? 0) +
              inflowMagnitude(trIn) +
              outflowMagnitude(trOut) +
              (netTr?.value ?? 0) +
              (fxO?.value ?? 0);
          const diff = Math.abs(endL3.value - expEndL3);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "FV_LEVEL3_ROLLFORWARD_PROOF",
            accountKey: `L3_ROLLFORWARD_${secTag}`,
            sheet: sheet.name,
            period,
            title: ok
              ? `ASC 820 Level 3 Rollforward Proof (${period})${secSuffix}`
              : `ASC 820 Level 3 Rollforward Break (${period})${secSuffix}`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEndL3,
            actualValue: endL3.value,
            formattedExpected: fmtCurrency(expEndL3, sheetCurrency),
            formattedActual: fmtCurrency(endL3.value, sheetCurrency),
            detail: ok
              ? `Beg Level 3 (${fmtCurrency(begL3.value, sheetCurrency)}) + Gains/Losses + Activity + Transfers ties to Ending Level 3 (${fmtCurrency(endL3.value, sheetCurrency)}).`
              : `Expected Ending Level 3 ${fmtCurrency(expEndL3, sheetCurrency)}, but schedule reports ${fmtCurrency(endL3.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs: [
              ...allRefs(begL3),
              ...(totalPnl ? allRefs(totalPnl) : [...allRefs(realPnl), ...allRefs(unrealPnl)]),
              ...allRefs(oci),
              ...allRefs(purch),
              ...allRefs(issu),
              ...allRefs(sales),
              ...allRefs(settl),
              ...allRefs(netAct),
              ...allRefs(trIn),
              ...allRefs(trOut),
              ...allRefs(netTr),
              ...allRefs(fxO),
              ...allRefs(endL3),
            ],
          });
        }
      }

      // RT40-08: Columnar Asset-Class Horizontal Cross-Foot (`Sum(Asset Classes) === Total Level 3` on Beginning & Ending rows!)
      if (isColumnarAssetClassMode) {
        const totColObj = periods.find((p) => p.isTotalCol);
        const compCols = periods.filter((p) => !p.isTotalCol);
        if (totColObj && compCols.length >= 2) {
          for (const checkKey of ["BEG_L3", "END_L3"] as const) {
            const totCell = st.seriesByCol.get(totColObj.col)?.get(checkKey);
            if (!totCell) continue;
            let compSum = 0;
            let anyComp = false;
            const refs: FairValueCellRef[] = [];
            for (const cc of compCols) {
              const cell = st.seriesByCol.get(cc.col)?.get(checkKey);
              if (!cell) continue;
              anyComp = true;
              compSum += cell.value;
              refs.push(...allRefs(cell));
            }
            if (anyComp) {
              refs.push(...allRefs(totCell));
              const diff = Math.abs(totCell.value - compSum);
              const ok = diff <= moneyTol;
              const lbl = checkKey === "BEG_L3" ? "Beginning Level 3" : "Ending Level 3";
              pushCheck({
                kind: "FV_LEVEL3_ROLLFORWARD_PROOF",
                accountKey: `L3_COLUMNAR_HORIZ_${checkKey}`,
                sheet: sheet.name,
                period: totColObj.label,
                title: ok
                  ? `Level 3 Asset-Class Horizontal Cross-Foot: ${lbl}`
                  : `Level 3 Asset-Class Horizontal Break: ${lbl}`,
                status: ok ? "PASS" : "FAIL",
                severity: ok ? "GREEN" : "RED",
                expectedValue: compSum,
                actualValue: totCell.value,
                formattedExpected: fmtCurrency(compSum, sheetCurrency),
                formattedActual: fmtCurrency(totCell.value, sheetCurrency),
                detail: ok
                  ? `Sum of Level 3 asset classes (${fmtCurrency(compSum, sheetCurrency)}) ties to ${totColObj.label} (${fmtCurrency(totCell.value, sheetCurrency)}) on ${lbl}.`
                  : `Level 3 asset classes sum to ${fmtCurrency(compSum, sheetCurrency)}, but ${totColObj.label} reports ${fmtCurrency(totCell.value, sheetCurrency)}.`,
                refs,
              });
            }
          }
        }
      }

      // Check 2B: Chronological Multi-Period Level 3 Opening Carryforward Proof!
      const byGran = new Map<string, typeof timeline>();
      for (const t of timeline) {
        const arr = byGran.get(t.parsed.granularity) ?? [];
        arr.push(t);
        byGran.set(t.parsed.granularity, arr);
      }
      for (const arr of byGran.values()) {
        arr.sort((a, b) => a.parsed.seq - b.parsed.seq);
        for (let i = 0; i < arr.length - 1; i++) {
          const prev = arr[i]!;
          const next = arr[i + 1]!;
          if (next.parsed.seq !== prev.parsed.seq + 1) continue;
          if (prev.endL3 && next.begL3) {
            const diff = Math.abs(next.begL3.value - prev.endL3.value);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "FV_LEVEL3_ROLLFORWARD_PROOF",
              accountKey: `L3_ROLLFORWARD_${secTag}`,
              sheet: sheet.name,
              period: next.period,
              title: ok
                ? `Level 3 Opening Carryforward (${prev.period} -> ${next.period})${secSuffix}`
                : `Level 3 Opening Carryforward Break (${prev.period} -> ${next.period})${secSuffix}`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: prev.endL3.value,
              actualValue: next.begL3.value,
              formattedExpected: fmtCurrency(prev.endL3.value, sheetCurrency),
              formattedActual: fmtCurrency(next.begL3.value, sheetCurrency),
              detail: ok
                ? `Ending Level 3 (${prev.period}: ${fmtCurrency(prev.endL3.value, sheetCurrency)}) carries cleanly into Beginning Level 3 (${next.period}).`
                : `Prior Ending Level 3 (${prev.period}: ${fmtCurrency(prev.endL3.value, sheetCurrency)}) does not match Beginning Level 3 (${next.period}: ${fmtCurrency(next.begL3.value, sheetCurrency)}).`,
              refs: [...allRefs(prev.endL3), ...allRefs(next.begL3)],
            });
          }
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  // Pick latest Level 3 Rollforward snapshot (preferring Assets/General & Total Level 3 column when columnar!)
  const assetOrGenL3 = level3Schedule.filter((s) => s.section !== "LIABILITIES" && s.endLevel3 !== undefined);
  const preferredPool = assetOrGenL3.length > 0 ? assetOrGenL3 : level3Schedule.filter((s) => s.endLevel3 !== undefined);
  const totalColSnap = preferredPool.find((s) => /\btotal\b/i.test(s.period));
  const sortedL3 = [...preferredPool].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    if (pa && !pb) return 1;
    if (!pa && pb) return -1;
    return a.periodIndex - b.periodIndex;
  });
  const latestL3Snap = totalColSnap ?? (sortedL3.length > 0 ? sortedL3[sortedL3.length - 1] : undefined);

  // RT40-12: Path A <-> Path B Level 3 Cross-Tie (when both Hierarchy Assets/General Level 3 and Rollforward Assets/General Ending Level 3 exist in the SAME currency!)
  if (
    latestHierarchyLevel3 !== undefined &&
    latestL3Snap?.endLevel3 !== undefined &&
    latestHierarchyLevel3Ccy === latestL3Snap.currency
  ) {
    const crossTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * wbScale)
      : Math.max(1, wbScale * 0.01);
    const diff = Math.abs(latestL3Snap.endLevel3 - latestHierarchyLevel3);
    const ok = diff <= crossTol;
    const refs: FairValueCellRef[] = [
      ...(latestHierarchyLevel3Ref ? [latestHierarchyLevel3Ref] : []),
      ...latestL3Snap.refs.slice(-1),
    ];
    pushCheck({
      kind: "FV_LEVEL3_ROLLFORWARD_PROOF",
      accountKey: "L3_HIERARCHY_TIEOUT",
      sheet: latestL3Snap.sheet,
      period: latestL3Snap.period,
      title: ok
        ? `ASC 820 Hierarchy Level 3 <-> Rollforward Ending Tie-Out`
        : `ASC 820 Hierarchy Level 3 <-> Rollforward Ending Mismatch`,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: latestHierarchyLevel3,
      actualValue: latestL3Snap.endLevel3,
      formattedExpected: fmtCurrency(latestHierarchyLevel3, latestL3Snap.currency),
      formattedActual: fmtCurrency(latestL3Snap.endLevel3, latestL3Snap.currency),
      detail: ok
        ? `Fair Value Hierarchy Level 3 (${fmtCurrency(latestHierarchyLevel3, latestL3Snap.currency)}) ties to Level 3 Rollforward Ending Balance (${fmtCurrency(latestL3Snap.endLevel3, latestL3Snap.currency)}).`
        : `Fair Value Hierarchy reports Level 3 of ${fmtCurrency(latestHierarchyLevel3, latestL3Snap.currency)}, but Level 3 Rollforward Ending Balance reports ${fmtCurrency(latestL3Snap.endLevel3, latestL3Snap.currency)} (variance ${fmtCurrency(diff, latestL3Snap.currency)}).`,
      refs,
    });
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across ASC 820 / IFRS 13 fair value schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: FairValueAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const effLatestL3 = latestL3Snap?.endLevel3 ?? latestHierarchyLevel3;
  const effLatestL3Ccy = latestL3Snap?.currency ?? latestHierarchyLevel3Ccy ?? primaryCurrency ?? wbCurrency;
  // RT40-12: Compute latestLevel3SharePct strictly against the SAME effLatestL3 displayed (when currency matches latestTotalFairValueCcy)!
  const latestLevel3SharePct =
    latestTotalFairValue !== undefined &&
    Math.abs(latestTotalFairValue) > 1e-6 &&
    effLatestL3 !== undefined &&
    (latestTotalFairValueCcy ?? primaryCurrency ?? wbCurrency) === effLatestL3Ccy
      ? (Math.abs(effLatestL3) / Math.abs(latestTotalFairValue)) * 100
      : undefined;

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      hasHierarchyTable,
      hasLevel3Rollforward,
      hasUnobservableInputs,
      hierarchyRowCount: hierarchyRows.length,
      level3PeriodCount: level3Schedule.length,
      inputBoundCount: inputBounds.length,
      latestTotalFairValue,
      latestTotalFairValueCurrency: latestTotalFairValueCcy ?? primaryCurrency ?? wbCurrency,
      latestLevel1,
      latestLevel2,
      latestLevel3: effLatestL3,
      latestLevel3Currency: effLatestL3Ccy,
      latestLevel3SharePct,
    },
    hierarchyRows,
    level3Schedule,
    inputBounds,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\|/g, "\\|")
    .trim();
}

export function buildFairValueAuditMemoMarkdown(
  report: FairValueAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 820 / IFRS 13 Fair Value Hierarchy & Level 3 Rollforward Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Hierarchy Rows:** ${report.metrics.hierarchyRowCount} · **Level 3 Periods:** ${report.metrics.level3PeriodCount} · **Unobservable Inputs:** ${report.metrics.inputBoundCount}`,
  ];
  if (engagement?.engagementPeriod) {
    lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  }
  if (report.metrics.latestTotalFairValue !== undefined) {
    lines.push(
      `- **Total Fair Value (Latest):** ${fmtCurrency(report.metrics.latestTotalFairValue, report.metrics.latestTotalFairValueCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestLevel3 !== undefined) {
    lines.push(
      `- **Ending Level 3 Fair Value:** ${fmtCurrency(report.metrics.latestLevel3, report.metrics.latestLevel3Currency ?? ccy)}${report.metrics.latestLevel3SharePct !== undefined ? ` (${report.metrics.latestLevel3SharePct.toFixed(1)}% of Total FV)` : ""}`,
    );
  }
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push("", "## Audit Checks", "| ID | Period | Check | Expected | Actual | Status |", "| --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push(
    "",
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 820 / IFRS 13 fair value hierarchy & Level 3 rollforward verifier)._`,
  );
  return lines.join("\n");
}
