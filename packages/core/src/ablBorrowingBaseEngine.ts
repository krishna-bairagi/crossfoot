/**
 * Crossfoot v14.1.0 — Enterprise Platform Super-Engine #19:
 * Institutional Asset-Based Lending (ABL) Borrowing Base Certificate (BBC),
 * Eligible AR & Inventory Advance Rates, Appraised NOLV Dual-Cap,
 * Reserves, Line Cap, Excess Availability & Springing Cash Dominion Engine
 *
 * Deterministic, zero-upload verification of ABL Credit Agreement & Monthly BBC models:
 *  1. Accounts Receivable (AR) Collateral Waterfall:
 *     Gross AR − Total Ineligible AR (>90d Past Due, Cross-Aging >50%, Customer Concentration Cap,
 *     Foreign/Non-US, Contra/Intercompany, Retention/Other) === Eligible AR;
 *     AR Eligibility Rate (%); AR Borrowing Base Availability === min(Eligible AR × AR Advance Rate, AR Sublimit)
 *  2. Inventory Collateral Dual-Cap Waterfall (Classic Institutional ABL Math):
 *     Gross Inventory − Total Ineligible Inventory (WIP, Obsolete/Slow-Moving, In-Transit/Consignment) === Eligible Inventory;
 *     Cost Cap = Eligible Inventory × Cost Advance Rate;
 *     NOLV Cap = Eligible Inventory × NOLV Advance Factor (85%) × Appraised NOLV %;
 *     Inventory Availability === min(Cost Cap, NOLV Cap[, Inventory Sublimit]);
 *     Inventory Share of Gross Borrowing Base (%) Watch (>60% collateral concentration)
 *  3. Gross Borrowing Base, Reserves, Line Cap, Utilization & Excess Availability:
 *     Gross BB === AR Avail + Inventory Avail + Other Eligible Collateral (M&E / Real Estate / Qualified Cash);
 *     Total Reserves === Landlord/Rent + Dilution + Bank Product/Hedge + Payroll/Tax/Other;
 *     Net Borrowing Base === max(0, Gross BB − Total Reserves);
 *     Line Cap === min(Total Commitment, Net Borrowing Base);
 *     Total Utilization === Revolver Outstandings + Letters of Credit + Swingline;
 *     Excess Availability === Line Cap − Total Utilization (FAIL on Overadvance < 0!)
 *  4. Springing Cash Dominion, Springing FCCR Covenant & Dilution Stress:
 *     Cash Dominion Trigger === max(Line Cap × Dominion %, Dominion Floor $);
 *     FCCR Covenant Trigger === max(Line Cap × FCCR Trigger %, FCCR Trigger Floor $) + Reported FCCR >= Min FCCR (1.00x);
 *     Dilution Rate (%) === Credit Memos & Returns / Gross Billings × 100 (>5.0% watch without reserve)
 *  5. Multi-Period Monthly BBC Roll-Forward Schedule + Fail-Closed Error Gate + Multi-Page PDF Parity
 */

import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface AblCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type AblCheckKind =
  | "ABL_EVAL_ERROR"
  | "ABL_AR_WATERFALL"
  | "ABL_INV_WATERFALL"
  | "ABL_AVAILABILITY_DOMINION";

export interface AblAuditCheck {
  id: string;
  kind: AblCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "RATIO";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: AblCellRef[];
}

export interface AblBbcPeriodRow {
  periodLabel: string;
  col: number;
  grossAr?: number;
  eligibleAr?: number;
  grossInventory?: number;
  eligibleInventory?: number;
  netBorrowingBase?: number;
  totalCommitment?: number;
  effectiveLineCap?: number;
  totalUtilization?: number;
  excessAvailability?: number;
  utilizationPct?: number;
  dominionTriggerThreshold?: number;
  refs?: Partial<Record<"netBorrowingBase" | "totalCommitment" | "effectiveLineCap" | "totalUtilization" | "excessAvailability" | "dominionTriggerThreshold", AblCellRef>>;
}

export interface AblMetrics {
  currency: string;
  // AR Collateral
  grossAr?: number;
  ineligiblePastDueAr?: number;
  ineligibleCrossAgingAr?: number;
  ineligibleConcentrationAr?: number;
  ineligibleForeignAr?: number;
  ineligibleContraAr?: number;
  ineligibleOtherAr?: number;
  totalIneligibleAr?: number;
  eligibleAr?: number;
  arEligibilityPct?: number;
  arAdvanceRatePct?: number;
  arSublimit?: number;
  arAvailability?: number;
  // Inventory Collateral
  grossInventory?: number;
  ineligibleWipInv?: number;
  ineligibleObsoleteInv?: number;
  ineligibleInTransitInv?: number;
  ineligibleOtherInv?: number;
  totalIneligibleInventory?: number;
  eligibleInventory?: number;
  invEligibilityPct?: number;
  invCostAdvanceRatePct?: number;
  invNolvPct?: number;
  invNolvAdvanceFactorPct?: number;
  invEffectiveAdvanceRatePct?: number;
  invSublimit?: number;
  inventoryAvailability?: number;
  // Other Eligible Collateral & Borrowing Base
  otherCollateralAvailability?: number;
  grossBorrowingBase?: number;
  rentReserve?: number;
  dilutionReserve?: number;
  bankProductReserve?: number;
  otherReserves?: number;
  totalReserves?: number;
  netBorrowingBase?: number;
  // Commitment, Utilization, Availability & Triggers
  totalCommitment?: number;
  effectiveLineCap?: number;
  revolverOutstandings?: number;
  lettersOfCredit?: number;
  swinglineLoans?: number;
  totalUtilization?: number;
  utilizationPct?: number;
  excessAvailability?: number;
  excessAvailabilityPct?: number;
  dominionTriggerPct?: number;
  dominionTriggerFloor?: number;
  dominionTriggerThreshold?: number;
  dominionCushion?: number;
  fccrTriggerPct?: number;
  fccrTriggerFloor?: number;
  fccrTriggerThreshold?: number;
  reportedFccr?: number;
  minFccrCovenant?: number;
  grossBillings?: number;
  creditMemosReturns?: number;
  dilutionRatePct?: number;
  // Score
  ablScore: number;
  ablGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface AblAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AblMetrics;
  periodSchedule: AblBbcPeriodRow[];
  checks: AblAuditCheck[];
  warnings: string[];
}

export interface AblAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface AblAuditOptions {
  /** Minimum healthy Excess Availability % of Line Cap before Watch (default 15.0%) */
  minAvailPct?: number;
  /** Default Springing Cash Dominion trigger % of Line Cap when not specified in sheet (default 10.0%) */
  dominionPct?: number;
  /** Maximum AR Dilution Rate % before Watch (default 5.0%) */
  maxDilutionPct?: number;
  /** Materiality tolerance in currency units */
  materiality?: number;
  /** Optional explicit ISO currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  ref: AblCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface AblFieldMap {
  grossAr?: ExtractedItem;
  ineligiblePastDueAr?: ExtractedItem;
  ineligibleCrossAgingAr?: ExtractedItem;
  ineligibleConcentrationAr?: ExtractedItem;
  ineligibleForeignAr?: ExtractedItem;
  ineligibleContraAr?: ExtractedItem;
  ineligibleOtherAr?: ExtractedItem;
  totalIneligibleAr?: ExtractedItem;
  eligibleAr?: ExtractedItem;
  arEligibilityPct?: ExtractedItem;
  arAdvanceRatePct?: ExtractedItem;
  arSublimit?: ExtractedItem;
  arAvailability?: ExtractedItem;

  grossInventory?: ExtractedItem;
  ineligibleWipInv?: ExtractedItem;
  ineligibleObsoleteInv?: ExtractedItem;
  ineligibleInTransitInv?: ExtractedItem;
  ineligibleOtherInv?: ExtractedItem;
  totalIneligibleInventory?: ExtractedItem;
  eligibleInventory?: ExtractedItem;
  invEligibilityPct?: ExtractedItem;
  invCostAdvanceRatePct?: ExtractedItem;
  invNolvPct?: ExtractedItem;
  invNolvAdvanceFactorPct?: ExtractedItem;
  invEffectiveAdvanceRatePct?: ExtractedItem;
  invSublimit?: ExtractedItem;
  inventoryAvailability?: ExtractedItem;

  otherCollateralAvailability?: ExtractedItem;
  grossBorrowingBase?: ExtractedItem;
  rentReserve?: ExtractedItem;
  dilutionReserve?: ExtractedItem;
  bankProductReserve?: ExtractedItem;
  otherReserves?: ExtractedItem;
  totalReserves?: ExtractedItem;
  netBorrowingBase?: ExtractedItem;

  totalCommitment?: ExtractedItem;
  effectiveLineCap?: ExtractedItem;
  revolverOutstandings?: ExtractedItem;
  lettersOfCredit?: ExtractedItem;
  swinglineLoans?: ExtractedItem;
  totalUtilization?: ExtractedItem;
  utilizationPct?: ExtractedItem;
  excessAvailability?: ExtractedItem;
  excessAvailabilityPct?: ExtractedItem;

  dominionTriggerPct?: ExtractedItem;
  dominionTriggerFloor?: ExtractedItem;
  dominionTriggerThreshold?: ExtractedItem;
  dominionCushion?: ExtractedItem;
  fccrTriggerPct?: ExtractedItem;
  fccrTriggerFloor?: ExtractedItem;
  fccrTriggerThreshold?: ExtractedItem;
  reportedFccr?: ExtractedItem;
  minFccrCovenant?: ExtractedItem;

  grossBillings?: ExtractedItem;
  creditMemosReturns?: ExtractedItem;
  dilutionRatePct?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|GETTING_DATA)$/i;

const ABL_PCT_KEYS = new Set<keyof AblFieldMap>([
  "arEligibilityPct",
  "arAdvanceRatePct",
  "invEligibilityPct",
  "invCostAdvanceRatePct",
  "invNolvPct",
  "invNolvAdvanceFactorPct",
  "invEffectiveAdvanceRatePct",
  "utilizationPct",
  "excessAvailabilityPct",
  "dominionTriggerPct",
  "fccrTriggerPct",
  "dilutionRatePct",
]);

const ABL_RATIO_KEYS = new Set<keyof AblFieldMap>([
  "reportedFccr",
  "minFccrCovenant",
]);

const ABL_ANCHOR_KEYS = new Set<keyof AblFieldMap>([
  "eligibleAr",
  "totalIneligibleAr",
  "arAdvanceRatePct",
  "arAvailability",
  "eligibleInventory",
  "totalIneligibleInventory",
  "invCostAdvanceRatePct",
  "invNolvPct",
  "invNolvAdvanceFactorPct",
  "inventoryAvailability",
  "grossBorrowingBase",
  "netBorrowingBase",
  "effectiveLineCap",
  "excessAvailability",
  "dominionTriggerThreshold",
  "dominionTriggerPct",
  "dominionCushion",
  "dilutionReserve",
  "rentReserve",
  "bankProductReserve",
]);

function colToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function sanitizeIsoCurrency(raw?: string): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim().toUpperCase().replace(/[^A-Z]/g, "");
  return /^[A-Z]{3}$/.test(cleaned) ? cleaned : undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  const s = text.trim();
  if (!s) return undefined;
  if (/\bEUR\b|€/.test(s)) return "EUR";
  if (/\bGBP\b|£/.test(s)) return "GBP";
  if (/\bJPY\b|¥|JP¥/.test(s)) return "JPY";
  if (/\bCHF\b/.test(s)) return "CHF";
  if (/\bCAD\b|C\$|CA\$/.test(s)) return "CAD";
  if (/\bAUD\b|A\$|AU\$/.test(s)) return "AUD";
  if (/\bHKD\b|HK\$/.test(s)) return "HKD";
  if (/\bNZD\b|NZ\$/.test(s)) return "NZD";
  if (/\bUSD\b|US\$/.test(s)) return "USD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/.test(s)) return "SGD";
  if (/\bINR\b|₹/.test(s)) return "INR";
  if (/\bKRW\b|₩/.test(s)) return "KRW";
  if (/(?<![A-Za-z])\$/.test(s)) return "USD";
  return undefined;
}

function isPercentNumFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  const stripped = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  // RT131-18: Strip quoted string literals and escaped chars before matching currency symbols!
  const clean = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  if (/\[\$€|EUR/i.test(clean)) return "EUR";
  if (/\[\$£|GBP/i.test(clean)) return "GBP";
  if (/\[\$¥|JPY/i.test(clean)) return "JPY";
  if (/\[\$C\$|CAD/i.test(clean)) return "CAD";
  if (/\[\$A\$|AUD/i.test(clean)) return "AUD";
  if (/\[\$HK\$|HKD/i.test(clean)) return "HKD";
  if (/\[\$NZ\$|NZD/i.test(clean)) return "NZD";
  if (/\[\$MX\$|MXN/i.test(clean)) return "MXN";
  if (/\[\$NT\$|TWD/i.test(clean)) return "TWD";
  if (/\[\$R\$|BRL/i.test(clean)) return "BRL";
  if (/\[\$S\$|SGD/i.test(clean)) return "SGD";
  if (/\[\$CHF|CHF/i.test(clean)) return "CHF";
  if (/\[\$\$|\[\$-409\]|\bUSD\b|(?<![A-Za-z\[])\$/i.test(clean)) return "USD";
  return undefined;
}

function getNumericCellValue(cell: XlsxCellModel | undefined): {
  val: number;
  isPctFmt: boolean;
  isError: boolean;
  errCode?: string;
} | null {
  if (!cell) return null;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
    const code =
      typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue.trim())
        ? cell.evaluatedValue.trim()
        : typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue.trim())
          ? cell.cachedValue.trim()
          : "#ERROR!";
    return { val: Number.NaN, isPctFmt: false, isError: true, errCode: code };
  }
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue.trim())) {
    return { val: Number.NaN, isPctFmt: false, isError: true, errCode: cell.evaluatedValue.trim() };
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue.trim())) {
    return { val: Number.NaN, isPctFmt: false, isError: true, errCode: cell.cachedValue.trim() };
  }
  const hasFormula = Boolean(cell.formula);
  const ev = cell.evaluatedValue;
  const cv = cell.cachedValue;
  let chosen: unknown;
  if (hasFormula && ev !== undefined) {
    // Never fall back to stale cachedValue when evaluatedValue is non-finite!
    if (typeof ev === "number" && !Number.isFinite(ev)) {
      return { val: Number.NaN, isPctFmt: false, isError: true, errCode: "#NUM!" };
    }
    chosen = ev;
  } else if (ev !== undefined && ev !== null && ev !== "") {
    chosen = ev;
  } else {
    chosen = cv;
  }
  const fmtPct = isPercentNumFmt(cell.numFmt);
  if (typeof chosen === "number") {
    if (!Number.isFinite(chosen)) return { val: Number.NaN, isPctFmt: false, isError: true, errCode: "#NUM!" };
    return { val: chosen, isPctFmt: fmtPct, isError: false };
  }
  if (typeof chosen === "string") {
    const s = chosen.trim();
    if (!s || /^[—–-]+$/.test(s)) return null;
    if (EXCEL_ERR_RE.test(s)) return { val: Number.NaN, isPctFmt: false, isError: true, errCode: s };
    // RT131-02: bps = 1/10,000 (not 1/100!) so normalizePctItem (*100) gives exact 0.50% for "50 bps"!
    const bpsM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps$/i);
    if (bpsM) {
      const n = Number(bpsM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n / 10_000, isPctFmt: true, isError: false };
    }
    const pctM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%$/);
    if (pctM) {
      const n = Number(pctM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n / 100, isPctFmt: true, isError: false };
    }
    const multM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*[x×]$/i);
    if (multM) {
      const n = Number(multM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n, isPctFmt: false, isError: false };
    }
    const parsed = parseFinancialNumber(s, { allowYearLikeNumber: false });
    if (parsed) {
      const n = Number(parsed.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) {
        // RT131-06: Only divide by 100 when the raw string itself has "%"; plain decimal string "0.85" with % numFmt is ALREADY decimal!
        const literalPct = s.includes("%");
        const isPct = literalPct || fmtPct;
        return { val: literalPct ? n / 100 : n, isPctFmt: isPct, isError: false };
      }
    }
  }
  return null;
}

function classifyAblLabel(rawLabel: string): keyof AblFieldMap | undefined {
  const s = rawLabel.replace(/\s+/g, " ").trim();
  if (!s || s.length > 120) return undefined;
  const low = s.toLowerCase();

  // Reject pure explanatory headers / non-ABL lines
  if (/^(?:notes?|assumptions?|summary|comments?|description|item|line\s+item|collateral\s+summary|borrowing\s+base\s+certificate)$/.test(low)) {
    return undefined;
  }

  // ── 1. Accounts Receivable (AR) Waterfall ──
  if (/\b(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*(?:eligibility|eligible)\s*(?:rate|pct|percent|\(%\)|%)|\beligible\s*(?:ar|a\/r|receivables?)\s*(?:pct|ratio|share|\(%\)|%)/.test(low)) {
    return "arEligibilityPct";
  }
  if (/\b(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*(?:borrowing\s+base\s+)?advance\s*rate\b|\badvance\s*rate\s*(?:on\s+|-\s*)?(?:eligible\s*)?(?:ar|a\/r|receivables?)\b/.test(low)) {
    return "arAdvanceRatePct";
  }
  if (/\b(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*(?:borrowing\s+base\s+)?sub[\s-]*limit\b/.test(low)) {
    return "arSublimit";
  }
  if (/\b(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*(?:borrowing\s+base\s+)?availab(?:ility|le)\b|\b(?:eligible\s+)?(?:ar|a\/r|receivables?)\s*(?:borrowing\s+base|collateral\s+value|advance\s+amount)\b/.test(low)) {
    return "arAvailability";
  }
  // RT131-08: Match specific AR ineligible subtypes BEFORE totalIneligibleAr so "Ineligible AR - Government" never overwrites totalIneligibleAr!
  if (/\b(?:past\s*due|over\s*(?:60|90|120)\s*days?|>?\s*(?:60|90|120)\s*d(?:ays?)?|delinquent)\b/.test(low) && !/\binventory\b/.test(low)) {
    return "ineligiblePastDueAr";
  }
  if (/\bcross[\s-]*ag(?:ing|ed)\b/.test(low)) {
    return "ineligibleCrossAgingAr";
  }
  if (/\b(?:customer|debtor|account)\s*concentration(?:\s*(?:cap|excess|ineligible))?\b|\bconcentration\s*(?:excess|ineligible|cap)\b/.test(low) && !/\binventory\b/.test(low)) {
    return "ineligibleConcentrationAr";
  }
  if (/\b(?:foreign|non[\s-]*u\.?s\.?|export|international)\s*(?:ar|a\/r|accounts?\s+receivable|receivables?|ineligible)\b|\bineligible\s*(?:ar|a\/r|receivables?)\s*[-–:]\s*(?:foreign|non[\s-]*u\.?s\.?|export|international)\b/.test(low)) {
    return "ineligibleForeignAr";
  }
  // RT131-20: Require explicit AR/ineligible context so generic "Intercompany Eliminations" never false-matches!
  if (/\b(?:contra|intercompany|affiliate|related[\s-]*party)\s*(?:ar|a\/r|accounts?\s+receivable|receivables?|ineligible|offset)\b|\bineligible\s*(?:ar|a\/r|receivables?)\s*[-–:]\s*(?:contra|intercompany|affiliate|related[\s-]*party)\b/.test(low) && !/\binventory\b/.test(low)) {
    return "ineligibleContraAr";
  }
  if (/\b(?:other|gov(?:ernment)?|retention|retainage|unbilled|disputed|misc(?:ellaneous)?)\s*(?:ineligible\s*)?(?:ar|a\/r|accounts?\s+receivable|receivables?)\b|\bineligible\s*(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*[-–:]\s*(?:other|gov(?:ernment)?|retention|retainage|unbilled|disputed|misc(?:ellaneous)?)\b/.test(low)) {
    return "ineligibleOtherAr";
  }
  if (/\b(?:total\s+|less:\s*)?ineligible\s*(?:ar|a\/r|accounts?\s+receivable|receivables?)\b|\b(?:ar|a\/r|receivables?)\s*ineligibles?\s*(?:total)?\b/.test(low) && !/\b(?:past\s*due|aging|cross|concentrat|foreign|contra|intercompany|affiliate|gov(?:ernment)?|retention|retainage|unbilled|disputed|misc|other)\b/.test(low) && !/ineligible\s*(?:ar|a\/r|accounts?\s+receivable|receivables?)\s*[-–:]\s*[a-z]/.test(low)) {
    return "totalIneligibleAr";
  }
  if (/\b(?:net\s+)?eligible\s*(?:ar|a\/r|accounts?\s+receivable|receivables?)\b/.test(low) && !/(?:%|\brate\b|\bpct\b|\bavail|\bsublimit\b|\badvance\b)/.test(low)) {
    return "eligibleAr";
  }
  if (/\b(?:gross|total)\s*(?:ar|a\/r|accounts?\s+receivable|trade\s+receivables?)\b/.test(low) && !/(?:%|\bineligible\b|\beligible\b|\bavail|\brate\b|\bpct\b|\breserve\b)/.test(low)) {
    return "grossAr";
  }

  // ── 2. Inventory Dual-Cap Waterfall (Cost vs. 85% × NOLV) ──
  if (/\b(?:inv(?:entory)?)\s*(?:eligibility|eligible)\s*(?:rate|pct|percent|\(%\)|%)|\beligible\s*inv(?:entory)?\s*(?:pct|ratio|share|\(%\)|%)/.test(low)) {
    return "invEligibilityPct";
  }
  if (/\b(?:effective|blended|net)\s*inv(?:entory)?\s*advance\s*rate\b/.test(low)) {
    return "invEffectiveAdvanceRatePct";
  }
  if (/\bnolv\s*(?:advance\s*(?:factor|rate|pct|\(%\)|%)|multiplier)|\badvance\s*(?:factor|rate)\s*(?:of|on)\s*nolv\b/.test(low)) {
    return "invNolvAdvanceFactorPct";
  }
  // RT131-09: Exclude dollar NOLV appraisal lines ("Appraised NOLV Value", "NOLV Amount ($M)", "NOLV Subtotal")!
  if ((/\b(?:appraised\s+)?nolv(?:\s*(?:pct|rate|appraisal|recovery|\(%\)|%))?|\bnet\s+orderly\s+liquidation\s+value\s*(?:%|pct|rate)\b/.test(low)) && !/\b(?:factor|cap|avail|dollar|value|amount|usd|eur|gbp|cad|aud|jpy|subtotal|cushion|proceeds)\b|\$|\(\s*(?:[$€£¥]|usd|eur|gbp)/.test(low)) {
    return "invNolvPct";
  }
  if (/\binv(?:entory)?\s*(?:cost\s+)?advance\s*rate\b|\bcost\s+advance\s*rate\b|\badvance\s*rate\s*(?:on\s+|-\s*)?(?:eligible\s*)?inv(?:entory)?\b/.test(low)) {
    return "invCostAdvanceRatePct";
  }
  if (/\binv(?:entory)?\s*(?:borrowing\s+base\s+)?sub[\s-]*limit\b/.test(low)) {
    return "invSublimit";
  }
  if (/\binv(?:entory)?\s*(?:borrowing\s+base\s+)?availab(?:ility|le)\b|\b(?:eligible\s+)?inv(?:entory)?\s*(?:borrowing\s+base|collateral\s+value|advance\s+amount)\b/.test(low)) {
    return "inventoryAvailability";
  }
  // RT131-08 + RT131-20: Match specific Inventory ineligibles BEFORE totalIneligibleInventory and require inventory/ineligible context!
  if (/\b(?:wip|work[\s-]*in[\s-]*(?:process|progress))\s*(?:inv(?:entory)?|ineligible)\b|\bineligible\s*inv(?:entory)?\s*[-–:]\s*(?:wip|work[\s-]*in)/i.test(low)) {
    return "ineligibleWipInv";
  }
  if (/\b(?:obsolete|slow[\s-]*moving|excess\s*(?:&|and)\s*obsolete|e&o|damaged|shrinkage)\s*(?:inv(?:entory)?|ineligible)\b|\bineligible\s*inv(?:entory)?\s*[-–:]\s*(?:obsolete|slow|e&o|damaged|shrinkage)/i.test(low)) {
    return "ineligibleObsoleteInv";
  }
  if (/\b(?:in[\s-]*transit|consignment|off[\s-]*site|uninsured|third[\s-]*party)\s*(?:inv(?:entory)?|ineligible)\b|\bineligible\s*inv(?:entory)?\s*[-–:]\s*(?:in[\s-]*transit|consignment|off[\s-]*site|uninsured)/i.test(low)) {
    return "ineligibleInTransitInv";
  }
  if (/\b(?:other|raw\s+materials?|packaging|supplies)\s*ineligible\s*inv(?:entory)?\b|\bineligible\s*inv(?:entory)?\s*[-–:]\s*(?:other|raw|packaging|supplies)/i.test(low)) {
    return "ineligibleOtherInv";
  }
  if (/\b(?:total\s+|less:\s*)?ineligible\s*inv(?:entory)?\b|\binv(?:entory)?\s*ineligibles?\s*(?:total)?\b/.test(low) && !/\b(?:wip|work[\s-]*in|obsolete|slow|transit|consign|damaged|shrinkage|e&o|off[\s-]*site|uninsured|raw|other)\b/.test(low) && !/ineligible\s*inv(?:entory)?\s*[-–:]\s*[a-z]/.test(low)) {
    return "totalIneligibleInventory";
  }
  if (/\b(?:net\s+)?eligible\s*inv(?:entory)?\b/.test(low) && !/(?:%|\brate\b|\bpct\b|\bavail|\bsublimit\b|\badvance\b|\bnolv\b)/.test(low)) {
    return "eligibleInventory";
  }
  if (/\b(?:gross|total)\s*inv(?:entory)?\b/.test(low) && !/(?:%|\bineligible\b|\beligible\b|\bavail|\brate\b|\bpct\b|\breserve\b|\bnolv\b)/.test(low)) {
    return "grossInventory";
  }

  // ── 3. Borrowing Base, Reserves, Line Cap, Utilization & Excess Availability ──
  if (/\b(?:other\s+eligible\s+collateral|m&e|machinery|real\s+estate|qualified\s+cash)\s*(?:borrowing\s+base\s+)?availab(?:ility|le)\b/.test(low)) {
    return "otherCollateralAvailability";
  }
  if (/\b(?:gross|total)\s*borrowing\s*base(?:\s*before\s*reserves?)?\b/.test(low) && !/\b(?:net|after\s*reserves?)\b/.test(low)) {
    return "grossBorrowingBase";
  }
  if (/\b(?:landlord|rent)\s*reserves?\b/.test(low)) {
    return "rentReserve";
  }
  if (/\bdilution\s*reserves?\b/.test(low)) {
    return "dilutionReserve";
  }
  if (/\b(?:bank\s*product|hedge|swap|cash\s*manage?ment|treasury)\s*reserves?\b/.test(low)) {
    return "bankProductReserve";
  }
  if (/\b(?:other|payroll|tax|freight|customs|availability\s*block)\s*reserves?\b/.test(low)) {
    return "otherReserves";
  }
  if (/\b(?:total|aggregate|availability)\s*reserves?\b|\bless:\s*reserves?\b/.test(low) && !/\b(?:rent|landlord|dilution|bank|hedge|other)\b/.test(low)) {
    return "totalReserves";
  }
  if (/\bnet\s*borrowing\s*base\b|\bborrowing\s*base\s*(?:after|net\s+of)\s*reserves?\b/.test(low)) {
    return "netBorrowingBase";
  }
  if (/\b(?:total\s+|abl\s+|revolver\s+|facility\s+)?commitment(?:\s+amount)?\b|\bmaximum\s*(?:credit|facility)\s*(?:amount|limit)\b/.test(low) && !/\bfee\b/.test(low)) {
    return "totalCommitment";
  }
  if (/\b(?:effective\s+)?line\s*cap\b|\beffective\s*(?:credit|borrowing)\s*limit\b|\bmaximum\s*borrowing\s*availability\b/.test(low)) {
    return "effectiveLineCap";
  }
  if (/\b(?:revolver|revolving\s*(?:credit\s*)?loans?|abl\s*loans?)\s*(?:outstandings?|drawn|balance)\b|\boutstanding\s*(?:revolver|abl)\s*(?:loans?|borrowings?)\b/.test(low)) {
    return "revolverOutstandings";
  }
  if (/\bletters?\s+of\s+credit\b|\bl\/c(?:s)?\s*(?:outstandings?|exposure|issued)?\b|\blc\s*outstandings?\b/.test(low)) {
    return "lettersOfCredit";
  }
  if (/\bswingline\s*(?:loans?|outstandings?|balance)?\b/.test(low)) {
    return "swinglineLoans";
  }
  if (/\b(?:total\s+)?(?:utilization|facility\s+usage|revolver\s+utilization)\s*(?:\(%\)|%|\b(?:pct|rate|ratio)\b)/.test(low)) {
    return "utilizationPct";
  }
  if (/\b(?:total\s+)?(?:utilization|credit\s+exposure|outstandings?\s*(?:&|and|\+)\s*l\/?cs?|total\s+revolver\s+exposure)\b/.test(low) && !/%|\bpct\b|\brate\b/.test(low)) {
    return "totalUtilization";
  }
  if (/\b(?:excess|net)\s*availab(?:ility|le)\s*(?:\(%\)|%|\b(?:pct|percent|as\s*%\s*of\s*line\s*cap)\b)/.test(low)) {
    return "excessAvailabilityPct";
  }
  if (/\b(?:excess|net|remaining)\s*availab(?:ility|le)\b/.test(low) && !/(?:%|\b(?:trigger|threshold|cushion|reserve|pct|block)\b)/.test(low)) {
    return "excessAvailability";
  }

  // ── 4. Springing Cash Dominion, FCCR & Dilution ──
  if (/\b(?:cash\s*)?dominion\s*(?:trigger\s*)?(?:\(%\)|%|\b(?:pct|percent|rate)\b)/.test(low)) {
    return "dominionTriggerPct";
  }
  if (/\b(?:cash\s*)?dominion\s*(?:trigger\s*)?(?:dollar\s*)?floor\b/.test(low)) {
    return "dominionTriggerFloor";
  }
  if (/\b(?:cash\s*)?dominion\s*(?:cushion|headroom|buffer)\b/.test(low)) {
    return "dominionCushion";
  }
  if (/\b(?:springing\s*)?(?:cash\s*)?dominion\s*(?:trigger|threshold)\b/.test(low) && !/%|\bpct\b|\bfloor\b/.test(low)) {
    return "dominionTriggerThreshold";
  }
  if (/\b(?:springing\s*)?fccr\s*(?:covenant\s*)?trigger\s*(?:\(%\)|%|\b(?:pct|percent)\b)/.test(low)) {
    return "fccrTriggerPct";
  }
  if (/\b(?:springing\s*)?fccr\s*(?:covenant\s*)?trigger\s*(?:dollar\s*)?floor\b/.test(low)) {
    return "fccrTriggerFloor";
  }
  if (/\b(?:springing\s*)?fccr\s*(?:covenant\s*)?(?:trigger|threshold)\b/.test(low) && !/%|\bpct\b|\bfloor\b/.test(low)) {
    return "fccrTriggerThreshold";
  }
  if (/\b(?:min(?:imum)?|covenant|required)\s*(?:fixed\s+charge\s+coverage(?:\s+ratio)?|fccr)\b/.test(low)) {
    return "minFccrCovenant";
  }
  if (/\b(?:reported|actual|ltm|ttm|trailing)?\s*(?:fixed\s+charge\s+coverage(?:\s+ratio)?|fccr)\b/.test(low) && !/\b(?:trigger|threshold|floor|min|covenant)\b/.test(low)) {
    return "reportedFccr";
  }
  if (/\b(?:gross\s*)?(?:billings?|credit\s+sales|invoiced\s+sales)\b/.test(low)) {
    return "grossBillings";
  }
  if (/\b(?:credit\s*memos?|returns?\s*(?:&|and)\s*allowances?|dilution\s*(?:amount|dollars?))\b/.test(low) && !/(?:%|\b(?:rate|pct|reserve)\b)/.test(low)) {
    return "creditMemosReturns";
  }
  if (/\b(?:ar\s*)?dilution\s*(?:rate|pct|percent|ratio|\(%\)|%)/.test(low)) {
    return "dilutionRatePct";
  }

  return undefined;
}

function normalizePctItem(item: ExtractedItem | undefined, impliedPct?: number): number | undefined {
  if (!item || !Number.isFinite(item.rawValue)) return undefined;
  if (item.isPctFormat) return item.rawValue * 100;
  if (item.rawValue === 0) return 0;
  // RT131-14: Only treat unformatted numbers strictly inside (-1, 1) as decimal fractions (never corrupt unformatted "1.2" -> 120%!)
  if (Math.abs(item.rawValue) < 1.0) {
    // If an implied percentage is known (e.g. small dilution 0.5% written as plain 0.5 vs 0.005), pick the scale closest to impliedPct!
    if (impliedPct !== undefined && Number.isFinite(impliedPct)) {
      const asPct = item.rawValue;
      const asDec = item.rawValue * 100;
      return Math.abs(asPct - impliedPct) < Math.abs(asDec - impliedPct) ? asPct : asDec;
    }
    return item.rawValue * 100;
  }
  return item.rawValue;
}

function isPeriodHeader(text: string): boolean {
  const s = text.trim();
  if (!s || s.length > 32) return false;
  return /^(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*[\s\-']*\d{2,4}|Q[1-4][\s\-']*\d{2,4}|(?:FY|CY)?\s*20\d{2}|Month\s*\d+|M\d{1,2}|BBC\s*#?\d+|\d{1,2}\/\d{2,4}|20\d{2}-\d{2})$/i.test(
    s,
  );
}

interface SheetExtractionResult {
  sheetName: string;
  fields: AblFieldMap;
  extraArIneligibles: ExtractedItem[];
  extraInvIneligibles: ExtractedItem[];
  extraReserves: ExtractedItem[];
  periodSchedule: AblBbcPeriodRow[];
  evalErrors: Array<{ ref: AblCellRef; errCode: string; label?: string }>;
  currency?: string;
  scale: number;
  anchorCount: number;
  fieldCount: number;
}

function extractAblFromSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: AblFieldMap = {};
  const extraArIneligibles: ExtractedItem[] = [];
  const extraInvIneligibles: ExtractedItem[] = [];
  const extraReserves: ExtractedItem[] = [];
  const evalErrors: Array<{ ref: AblCellRef; errCode: string; label?: string }> = [];
  let bannerScale = 1n;
  let sheetCurrency: string | undefined;

  // Scan top 8 rows & sheet title for scale banner and currency
  const sheetNameCcy = detectCurrencyFromText(sheet.name);
  if (sheetNameCcy) sheetCurrency = sheetNameCcy;

  const byRow = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    const arr = byRow.get(cell.row);
    if (arr) arr.push(cell);
    else byRow.set(cell.row, [cell]);
  }
  const sortedRows = Array.from(byRow.keys()).sort((a, b) => a - b);

  for (const r of sortedRows) {
    if (r > 8) break;
    const cells = byRow.get(r)!;
    for (const c of cells) {
      const txt = typeof c.cachedValue === "string" ? c.cachedValue : typeof c.evaluatedValue === "string" ? c.evaluatedValue : "";
      if (!txt) continue;
      if (bannerScale === 1n) {
        const sc = detectScaleBanner(txt);
        if (sc > 1n) bannerScale = sc;
      }
      if (!sheetCurrency) {
        const cc = detectCurrencyFromText(txt);
        if (cc) sheetCurrency = cc;
      }
    }
  }

  // Detect period columns in header rows (rows 1..10)
  const periodCols = new Map<number, string>();
  for (const r of sortedRows) {
    if (r > 10) break;
    const cells = byRow.get(r)!.slice().sort((a, b) => a.col - b.col);
    const foundInRow: Array<[number, string]> = [];
    for (const c of cells) {
      const txt = typeof c.cachedValue === "string" ? c.cachedValue.trim() : typeof c.evaluatedValue === "string" ? c.evaluatedValue.trim() : "";
      if (txt && isPeriodHeader(txt)) {
        foundInRow.push([c.col, txt]);
      }
    }
    if (foundInRow.length >= 2) {
      for (const [col, lbl] of foundInRow) periodCols.set(col, lbl);
      break;
    }
  }

  const periodMap = new Map<number, AblBbcPeriodRow>();
  for (const [col, label] of periodCols.entries()) {
    periodMap.set(col, { periodLabel: label, col });
  }

  const scaleNum = Number(bannerScale);

  for (const r of sortedRows) {
    const cells = byRow.get(r)!.slice().sort((a, b) => a.col - b.col);
    // RT131-11: Skip short Column-A index markers like "(a)", "(b)", "1a", "I." and prefer the first classifiable ABL label in cols 1..4!
    let labelCell: XlsxCellModel | undefined;
    let labelText = "";
    let fallbackCell: XlsxCellModel | undefined;
    let fallbackText = "";
    for (const c of cells) {
      if (c.col > 4) break;
      const v = typeof c.evaluatedValue === "string" ? c.evaluatedValue : typeof c.cachedValue === "string" ? c.cachedValue : "";
      const t = v.trim();
      if (!t || EXCEL_ERR_RE.test(t) || /^[+-]?[$€£¥₹₩]?\s*\d[\d,.]*\s*[%x×]?$/i.test(t)) continue;
      if (/^(?:\(?[a-z0-9]{1,3}\)?\.?|[ivxlcdm]+\.?|ref|note|#)$/i.test(t)) continue;
      if (!fallbackCell) {
        fallbackCell = c;
        fallbackText = t;
      }
      if (classifyAblLabel(t)) {
        labelCell = c;
        labelText = t;
        break;
      }
    }
    if (!labelCell && fallbackCell) {
      labelCell = fallbackCell;
      labelText = fallbackText;
    }

    // Track formula errors on this row
    for (const c of cells) {
      const nv = getNumericCellValue(c);
      if (nv?.isError) {
        evalErrors.push({
          ref: { sheet: sheet.name, address: c.address, label: labelText || undefined, sourceKind: "xlsx" },
          errCode: nv.errCode || "#ERROR!",
          label: labelText || undefined,
        });
      }
    }

    if (!labelCell || !labelText) continue;
    const key = classifyAblLabel(labelText);
    if (!key) continue;

    const labelCcy = detectCurrencyFromText(labelText);
    if (!sheetCurrency && labelCcy) sheetCurrency = labelCcy;

    const isPctKey = ABL_PCT_KEYS.has(key);
    const isRatioKey = ABL_RATIO_KEYS.has(key);
    // All non-pct/non-ratio ABL fields are monetary collateral/reserve/availability amounts:
    // NEVER let a rule-threshold label like "Cross-Aging >50%" or "Concentration >15%" strip table monetary scale!
    const inlineScale = detectScaleBanner(labelText);
    const effScale = isPctKey || isRatioKey ? 1 : inlineScale > 1n ? Number(inlineScale) : scaleNum;

    // Collect numeric values to the right of labelCell
    const numericCells: Array<{ cell: XlsxCellModel; val: number; isPctFmt: boolean }> = [];
    for (const c of cells) {
      if (c.col <= labelCell.col) continue;
      const nv = getNumericCellValue(c);
      if (nv && !nv.isError && Number.isFinite(nv.val)) {
        numericCells.push({ cell: c, val: nv.val, isPctFmt: nv.isPctFmt });
        const fmtCcy = detectCurrencyFromNumFmt(c.numFmt);
        if (!sheetCurrency && fmtCcy) sheetCurrency = fmtCcy;
      }
    }
    if (numericCells.length === 0) continue;

    // Populate period schedule if period columns exist (RT131-20: capture exact cell refs & dominion trigger!)
    if (periodCols.size >= 2) {
      for (const nc of numericCells) {
        const pRow = periodMap.get(nc.cell.col);
        if (!pRow) continue;
        const scaled = isPctKey ? (nc.isPctFmt || Math.abs(nc.val) < 1.0 ? nc.val * 100 : nc.val) : nc.val * effScale;
        const cellRef: AblCellRef = { sheet: sheet.name, address: nc.cell.address, label: labelText, sourceKind: "xlsx" };
        if (!pRow.refs) pRow.refs = {};
        if (key === "grossAr") pRow.grossAr = scaled;
        else if (key === "eligibleAr") pRow.eligibleAr = scaled;
        else if (key === "grossInventory") pRow.grossInventory = scaled;
        else if (key === "eligibleInventory") pRow.eligibleInventory = scaled;
        else if (key === "netBorrowingBase") { pRow.netBorrowingBase = scaled; pRow.refs.netBorrowingBase = cellRef; }
        else if (key === "totalCommitment") { pRow.totalCommitment = scaled; pRow.refs.totalCommitment = cellRef; }
        else if (key === "effectiveLineCap") { pRow.effectiveLineCap = scaled; pRow.refs.effectiveLineCap = cellRef; }
        else if (key === "totalUtilization") { pRow.totalUtilization = scaled; pRow.refs.totalUtilization = cellRef; }
        else if (key === "excessAvailability") { pRow.excessAvailability = scaled; pRow.refs.excessAvailability = cellRef; }
        else if (key === "utilizationPct") pRow.utilizationPct = scaled;
        else if (key === "dominionTriggerThreshold") { pRow.dominionTriggerThreshold = scaled; pRow.refs.dominionTriggerThreshold = cellRef; }
      }
    }

    // Primary column: for single-column BBC take first numeric cell; for multi-period take the LATEST period column (most recent BBC!)
    const primary =
      periodCols.size >= 2
        ? numericCells.filter((nc) => periodCols.has(nc.cell.col)).at(-1) ?? numericCells[0]!
        : numericCells[0]!;

    const extracted: ExtractedItem = {
      value: primary.val * effScale,
      rawValue: primary.val,
      isPctFormat: primary.isPctFmt,
      ref: { sheet: sheet.name, address: primary.cell.address, label: labelText, sourceKind: "xlsx" },
      label: labelText,
      col: primary.cell.col,
      row: primary.cell.row,
      scale: effScale,
      currency: labelCcy || detectCurrencyFromNumFmt(primary.cell.numFmt) || sheetCurrency,
    };
    if (!fields[key]) {
      fields[key] = extracted;
    } else if (key === "ineligibleOtherAr") {
      extraArIneligibles.push(extracted);
    } else if (key === "ineligibleOtherInv") {
      extraInvIneligibles.push(extracted);
    } else if (key === "otherReserves") {
      extraReserves.push(extracted);
    }
  }

  const periodSchedule = Array.from(periodMap.values())
    .sort((a, b) => a.col - b.col)
    .filter(
      (p) =>
        p.grossAr !== undefined ||
        p.eligibleAr !== undefined ||
        p.netBorrowingBase !== undefined ||
        p.effectiveLineCap !== undefined ||
        p.excessAvailability !== undefined,
    );

  const keys = Object.keys(fields) as Array<keyof AblFieldMap>;
  const anchorCount = keys.filter((k) => ABL_ANCHOR_KEYS.has(k)).length;

  return {
    sheetName: sheet.name,
    fields,
    extraArIneligibles,
    extraInvIneligibles,
    extraReserves,
    periodSchedule,
    evalErrors,
    currency: sheetCurrency,
    scale: scaleNum,
    anchorCount,
    fieldCount: keys.length,
  };
}

function extractAblFromPdf(pdfDoc: PdfExtractionResult): SheetExtractionResult {
  const fields: AblFieldMap = {};
  const extraArIneligibles: ExtractedItem[] = [];
  const extraInvIneligibles: ExtractedItem[] = [];
  const extraReserves: ExtractedItem[] = [];
  const allPeriodRows: AblBbcPeriodRow[] = [];
  let pdfCurrency: string | undefined;
  let lastScaleNum = 1;

  for (const table of pdfDoc.tables) {
    const pageTag = `PDF p.${table.page}`;
    // RT131-03: Scope scale & periodMap strictly PER TABLE so p.1 ($M) never leaks into p.2 unscaled tables or collides period indices!
    let tableScale = table.bannerScale && table.bannerScale > 1n ? table.bannerScale : 1n;
    let tableCurrency: string | undefined;
    if (table.title) {
      const cc = detectCurrencyFromText(table.title);
      if (cc) tableCurrency = cc;
      if (tableScale === 1n) {
        const sc = detectScaleBanner(table.title);
        if (sc > 1n) tableScale = sc;
      }
    }
    const headerCells = table.headers ?? [];
    const periodCols = new Map<number, string>();
    const tablePeriodMap = new Map<number, AblBbcPeriodRow>();
    for (let ci = 0; ci < headerCells.length; ci++) {
      const h = (headerCells[ci] ?? "").trim();
      if (h && isPeriodHeader(h)) periodCols.set(ci, h);
      if (tableScale === 1n) {
        const sc = detectScaleBanner(h);
        if (sc > 1n) tableScale = sc;
      }
      if (!tableCurrency) {
        const cc = detectCurrencyFromText(h);
        if (cc) tableCurrency = cc;
      }
    }
    for (const [ci, lbl] of periodCols.entries()) {
      tablePeriodMap.set(ci, { periodLabel: lbl, col: ci + 1 });
    }
    if (!pdfCurrency && tableCurrency) pdfCurrency = tableCurrency;

    const scaleNum = Number(tableScale);
    lastScaleNum = scaleNum;
    for (let ri = 0; ri < table.rows.length; ri++) {
      const row = table.rows[ri]!;
      const label = (row.label ?? "").trim();
      if (!label) continue;
      const key = classifyAblLabel(label);
      if (!key) continue;

      const labelCcy = detectCurrencyFromText(label);
      if (!tableCurrency && labelCcy) tableCurrency = labelCcy;
      if (!pdfCurrency && labelCcy) pdfCurrency = labelCcy;

      const isPctKey = ABL_PCT_KEYS.has(key);
      const isRatioKey = ABL_RATIO_KEYS.has(key);
      const inlineScale = detectScaleBanner(label);
      const effScale = isPctKey || isRatioKey ? 1 : inlineScale > 1n ? Number(inlineScale) : scaleNum;

      const parsedVals: Array<{ colIdx: number; val: number; isPctFmt: boolean; alreadyScaled: boolean }> = [];
      for (let vi = 0; vi < row.cells.length; vi++) {
        const c = row.cells[vi]!;
        const raw = (c.rawText ?? "").trim();
        if (!raw || /^[—–-]+$/.test(raw)) continue;
        if (!tableCurrency) {
          const cc = detectCurrencyFromText(raw);
          if (cc) tableCurrency = cc;
        }
        if (!pdfCurrency && tableCurrency) pdfCurrency = tableCurrency;
        // RT131-02: bps = 1/10,000 so normalizePctItem (*100) yields exact 0.50% for "50 bps"!
        const bpsM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps$/i);
        if (bpsM) {
          const n = Number(bpsM[1]!.replace(/,/g, ""));
          if (Number.isFinite(n)) parsedVals.push({ colIdx: vi, val: n / 10_000, isPctFmt: true, alreadyScaled: true });
          continue;
        }
        const pctM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%$/);
        if (pctM) {
          const n = Number(pctM[1]!.replace(/,/g, ""));
          if (Number.isFinite(n)) parsedVals.push({ colIdx: vi, val: n / 100, isPctFmt: true, alreadyScaled: true });
          continue;
        }
        const multM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*[x×]$/i);
        if (multM) {
          const n = Number(multM[1]!.replace(/,/g, ""));
          if (Number.isFinite(n)) parsedVals.push({ colIdx: vi, val: n, isPctFmt: false, alreadyScaled: true });
          continue;
        }
        if (c.parsed) {
          const n = Number(c.parsed.valueMicro) / 1_000_000;
          if (Number.isFinite(n)) {
            const hasPct = raw.includes("%");
            // RT131-03(c): If c.appliedScale > 1n OR c.parsed.scaleMultiplier > 1n, c.parsed.valueMicro is ALREADY scaled (do NOT double-multiply by effScale!)
            const cellScaled = c.appliedScale > 1n || c.parsed.scaleMultiplier > 1n;
            parsedVals.push({ colIdx: vi, val: hasPct ? n / 100 : n, isPctFmt: hasPct, alreadyScaled: cellScaled });
          }
          continue;
        }
        const pf = parseFinancialNumber(raw, { allowYearLikeNumber: false });
        if (pf) {
          const n = Number(pf.valueMicro) / 1_000_000;
          if (Number.isFinite(n)) {
            const hasPct = raw.includes("%");
            parsedVals.push({ colIdx: vi, val: hasPct ? n / 100 : n, isPctFmt: hasPct, alreadyScaled: pf.scaleMultiplier > 1n });
          }
        }
      }
      if (parsedVals.length === 0) continue;

      if (periodCols.size >= 2) {
        for (const pv of parsedVals) {
          const pRow = tablePeriodMap.get(pv.colIdx);
          if (!pRow) continue;
          const mult = isPctKey || isRatioKey || pv.alreadyScaled ? 1 : effScale;
          const scaled = isPctKey ? (pv.isPctFmt || Math.abs(pv.val) < 1.0 ? pv.val * 100 : pv.val) : pv.val * mult;
          const cellRef: AblCellRef = { sheet: pageTag, address: `R${ri + 1}C${pv.colIdx + 1}`, label, sourceKind: "pdf" };
          if (!pRow.refs) pRow.refs = {};
          if (key === "grossAr") pRow.grossAr = scaled;
          else if (key === "eligibleAr") pRow.eligibleAr = scaled;
          else if (key === "grossInventory") pRow.grossInventory = scaled;
          else if (key === "eligibleInventory") pRow.eligibleInventory = scaled;
          else if (key === "netBorrowingBase") { pRow.netBorrowingBase = scaled; pRow.refs.netBorrowingBase = cellRef; }
          else if (key === "totalCommitment") { pRow.totalCommitment = scaled; pRow.refs.totalCommitment = cellRef; }
          else if (key === "effectiveLineCap") { pRow.effectiveLineCap = scaled; pRow.refs.effectiveLineCap = cellRef; }
          else if (key === "totalUtilization") { pRow.totalUtilization = scaled; pRow.refs.totalUtilization = cellRef; }
          else if (key === "excessAvailability") { pRow.excessAvailability = scaled; pRow.refs.excessAvailability = cellRef; }
          else if (key === "utilizationPct") pRow.utilizationPct = scaled;
          else if (key === "dominionTriggerThreshold") { pRow.dominionTriggerThreshold = scaled; pRow.refs.dominionTriggerThreshold = cellRef; }
        }
      }

      const primary = periodCols.size >= 2 ? parsedVals.at(-1)! : parsedVals[0]!;
      const finalMult = isPctKey || isRatioKey || primary.alreadyScaled ? 1 : effScale;
      const extracted: ExtractedItem = {
        value: primary.val * finalMult,
        rawValue: primary.val,
        isPctFormat: primary.isPctFmt,
        ref: { sheet: pageTag, address: `R${ri + 1}C${primary.colIdx + 1}`, label, sourceKind: "pdf" },
        label,
        col: primary.colIdx + 1,
        row: ri + 1,
        scale: finalMult,
        currency: labelCcy || tableCurrency || pdfCurrency,
      };
      if (!fields[key]) {
        fields[key] = extracted;
      } else if (key === "ineligibleOtherAr") {
        extraArIneligibles.push(extracted);
      } else if (key === "ineligibleOtherInv") {
        extraInvIneligibles.push(extracted);
      } else if (key === "otherReserves") {
        extraReserves.push(extracted);
      }
    }

    for (const p of Array.from(tablePeriodMap.values()).sort((a, b) => a.col - b.col)) {
      if (
        p.grossAr !== undefined ||
        p.eligibleAr !== undefined ||
        p.netBorrowingBase !== undefined ||
        p.effectiveLineCap !== undefined ||
        p.excessAvailability !== undefined
      ) {
        allPeriodRows.push(p);
      }
    }
  }

  const periodSchedule = allPeriodRows;
  const keys = Object.keys(fields) as Array<keyof AblFieldMap>;
  const anchorCount = keys.filter((k) => ABL_ANCHOR_KEYS.has(k)).length;

  return {
    sheetName: pdfDoc.fileName || "PDF",
    fields,
    extraArIneligibles,
    extraInvIneligibles,
    extraReserves,
    periodSchedule,
    evalErrors: [],
    currency: pdfCurrency,
    scale: lastScaleNum,
    anchorCount,
    fieldCount: keys.length,
  };
}

export function formatAblMoney(val: number, currency = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const ccy = sanitizeIsoCurrency(currency) || "USD";
  const symMap: Record<string, string> = {
    USD: "$",
    EUR: "€",
    GBP: "£",
    JPY: "¥",
    CAD: "C$",
    AUD: "A$",
    CHF: "CHF ",
    SGD: "S$",
    HKD: "HK$",
    INR: "₹",
    KRW: "₩",
  };
  const sym = symMap[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

export function runAblBorrowingBaseAudit(
  input: AblAuditInput,
  opts?: AblAuditOptions,
): AblAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const minAvailPct =
    opts?.minAvailPct !== undefined && Number.isFinite(opts.minAvailPct) && opts.minAvailPct >= 0
      ? opts.minAvailPct
      : 15.0;
  const defaultDominionPct =
    opts?.dominionPct !== undefined && Number.isFinite(opts.dominionPct) && opts.dominionPct > 0
      ? opts.dominionPct
      : 10.0;
  const maxDilutionPct =
    opts?.maxDilutionPct !== undefined && Number.isFinite(opts.maxDilutionPct) && opts.maxDilutionPct > 0
      ? opts.maxDilutionPct
      : 5.0;
  const explicitCurrency = sanitizeIsoCurrency(opts?.currency);

  const sheetResults: SheetExtractionResult[] = [];
  if (input.xlsxModel) {
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden) continue;
      if (/^_crossfoot_/i.test(sh.name)) continue;
      sheetResults.push(extractAblFromSheet(sh));
    }
  }
  if (input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractAblFromPdf(input.pdfDoc);
    if (pdfRes.fieldCount > 0) sheetResults.push(pdfRes);
  }

  // Sort candidate sheets by ABL anchor count then field count
  const candidates = sheetResults
    .filter((s) => s.anchorCount > 0 || s.fieldCount >= 3)
    .sort((a, b) => b.anchorCount - a.anchorCount || b.fieldCount - a.fieldCount);

  const totalAnchors = candidates.reduce((acc, s) => acc + s.anchorCount, 0);
  const warnings: string[] = [];

  if (candidates.length === 0 || totalAnchors === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency: explicitCurrency || "USD",
        ablScore: 0,
        ablGrade: "F",
      },
      periodSchedule: [],
      checks: [],
      warnings: [
        "No Asset-Based Lending (ABL) Borrowing Base Certificate (BBC), Eligible AR/Inventory, NOLV, or Excess Availability model detected.",
      ],
    };
  }

  // Merge fields across compatible sheets (RT131-07: guard against cross-currency merging even when primary sheet is unlabeled!)
  const primarySheet = candidates[0]!;
  const primaryCcy = explicitCurrency || primarySheet.currency;
  const effectivePrimaryCcy = primaryCcy || "USD";
  const mergedFields: AblFieldMap = { ...primarySheet.fields };
  const mergedExtraArIneligibles = [...primarySheet.extraArIneligibles];
  const mergedExtraInvIneligibles = [...primarySheet.extraInvIneligibles];
  const mergedExtraReserves = [...primarySheet.extraReserves];
  const mergedEvalErrors = [...primarySheet.evalErrors];
  let mergedSchedule = [...primarySheet.periodSchedule];

  for (let i = 1; i < candidates.length; i++) {
    const cand = candidates[i]!;
    if (cand.anchorCount === 0) continue;
    // Cross-currency isolation: do not mix EUR sheet with unlabeled (implicit USD) or USD sheet!
    if (cand.currency && cand.currency !== effectivePrimaryCcy) {
      warnings.push(
        `Skipped secondary sheet "${cand.sheetName}" (${cand.currency}) to avoid mixing currencies with primary sheet "${primarySheet.sheetName}" (${primaryCcy ?? "unlabeled/USD"}).`,
      );
      continue;
    }
    if (primaryCcy && primaryCcy !== "USD" && !cand.currency) {
      warnings.push(
        `Skipped unlabeled sheet "${cand.sheetName}" to avoid mixing implicit currency with primary ${primaryCcy} sheet "${primarySheet.sheetName}".`,
      );
      continue;
    }
    for (const k of Object.keys(cand.fields) as Array<keyof AblFieldMap>) {
      if (!mergedFields[k]) mergedFields[k] = cand.fields[k];
      else if (k === "ineligibleOtherAr" && cand.fields[k]) mergedExtraArIneligibles.push(cand.fields[k]!);
      else if (k === "ineligibleOtherInv" && cand.fields[k]) mergedExtraInvIneligibles.push(cand.fields[k]!);
      else if (k === "otherReserves" && cand.fields[k]) mergedExtraReserves.push(cand.fields[k]!);
    }
    mergedExtraArIneligibles.push(...cand.extraArIneligibles);
    mergedExtraInvIneligibles.push(...cand.extraInvIneligibles);
    mergedExtraReserves.push(...cand.extraReserves);
    mergedEvalErrors.push(...cand.evalErrors);
    if (mergedSchedule.length === 0 && cand.periodSchedule.length > 0) {
      mergedSchedule = [...cand.periodSchedule];
    }
  }

  const currency = explicitCurrency || primarySheet.currency || "USD";
  const checks: AblAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<AblAuditCheck, "id" | "severity" | "currency">) => {
    const id = `ABL-${String(seq++).padStart(2, "0")}`;
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({ ...c, id, severity, currency });
  };

  // Scale-aware materiality tolerances (exact materiality: 0 -> tight 1e-4!)
  const explicitMat = opts?.materiality;
  const maxMoneyMag = Math.max(
    1,
    ...[
      mergedFields.grossAr?.value,
      mergedFields.grossInventory?.value,
      mergedFields.grossBorrowingBase?.value,
      mergedFields.netBorrowingBase?.value,
      mergedFields.totalCommitment?.value,
      mergedFields.effectiveLineCap?.value,
    ]
      .filter((v): v is number => v !== undefined && Number.isFinite(v))
      .map(Math.abs),
  );
  const moneyTol =
    explicitMat !== undefined && Number.isFinite(explicitMat) && explicitMat >= 0
      ? explicitMat === 0
        ? 1e-4
        : explicitMat
      : Math.max(100, maxMoneyMag * 0.0005);
  const pctTol = explicitMat === 0 ? 1e-4 : 0.05; // 5 bps default, tight when mat=0
  const ratioTol = explicitMat === 0 ? 1e-4 : 0.01;

  // ── 0. Fail-Closed Formula Evaluation Error Gate (only on ABL-relevant sheets!) ──
  if (mergedEvalErrors.length > 0) {
    for (const err of mergedEvalErrors.slice(0, 10)) {
      pushCheck({
        kind: "ABL_EVAL_ERROR",
        sheetName: err.ref.sheet,
        category: "Formula Integrity",
        title: `Formula Error (${err.errCode}) at ${err.ref.sheet}!${err.ref.address}`,
        unit: "MONEY",
        status: "FAIL",
        detail: `Cell ${err.ref.sheet}!${err.ref.address}${err.label ? ` ("${err.label}")` : ""} evaluated to ${err.errCode}. Borrowing Base Certificate cannot be certified with live formula errors.`,
        refs: [err.ref],
      });
    }
  }

  // Extract normalized scalar metrics
  const grossAr = mergedFields.grossAr?.value;
  const ineligPastDue = mergedFields.ineligiblePastDueAr?.value;
  const ineligCross = mergedFields.ineligibleCrossAgingAr?.value;
  const ineligConc = mergedFields.ineligibleConcentrationAr?.value;
  const ineligForeign = mergedFields.ineligibleForeignAr?.value;
  const ineligContra = mergedFields.ineligibleContraAr?.value;
  const ineligOtherAr = mergedFields.ineligibleOtherAr?.value;
  const totalIneligibleAr = mergedFields.totalIneligibleAr?.value;
  const eligibleAr = mergedFields.eligibleAr?.value;
  const arEligibilityPct = normalizePctItem(mergedFields.arEligibilityPct);
  const arAdvanceRatePct = normalizePctItem(mergedFields.arAdvanceRatePct);
  const arSublimit = mergedFields.arSublimit?.value;
  const arAvailability = mergedFields.arAvailability?.value;

  const grossInventory = mergedFields.grossInventory?.value;
  const ineligWip = mergedFields.ineligibleWipInv?.value;
  const ineligObs = mergedFields.ineligibleObsoleteInv?.value;
  const ineligTransit = mergedFields.ineligibleInTransitInv?.value;
  const ineligOtherInv = mergedFields.ineligibleOtherInv?.value;
  const totalIneligibleInventory = mergedFields.totalIneligibleInventory?.value;
  const eligibleInventory = mergedFields.eligibleInventory?.value;
  const invEligibilityPct = normalizePctItem(mergedFields.invEligibilityPct);
  const invCostAdvanceRatePct = normalizePctItem(mergedFields.invCostAdvanceRatePct);
  const invNolvPct = normalizePctItem(mergedFields.invNolvPct);
  const invNolvAdvanceFactorPct = normalizePctItem(mergedFields.invNolvAdvanceFactorPct);
  const invEffectiveAdvanceRatePct = normalizePctItem(mergedFields.invEffectiveAdvanceRatePct);
  const invSublimit = mergedFields.invSublimit?.value;
  const inventoryAvailability = mergedFields.inventoryAvailability?.value;

  const otherCollateralAvailability = mergedFields.otherCollateralAvailability?.value;
  const grossBorrowingBase = mergedFields.grossBorrowingBase?.value;
  const rentReserve = mergedFields.rentReserve?.value;
  const dilutionReserve = mergedFields.dilutionReserve?.value;
  const bankProductReserve = mergedFields.bankProductReserve?.value;
  const otherReserves = mergedFields.otherReserves?.value;
  const totalReserves = mergedFields.totalReserves?.value;
  const netBorrowingBase = mergedFields.netBorrowingBase?.value;

  const totalCommitment = mergedFields.totalCommitment?.value;
  const effectiveLineCap = mergedFields.effectiveLineCap?.value;
  const revolverOutstandings = mergedFields.revolverOutstandings?.value;
  const lettersOfCredit = mergedFields.lettersOfCredit?.value;
  const swinglineLoans = mergedFields.swinglineLoans?.value;
  const totalUtilization = mergedFields.totalUtilization?.value;
  const utilizationPct = normalizePctItem(mergedFields.utilizationPct);
  const excessAvailability = mergedFields.excessAvailability?.value;
  const excessAvailabilityPct = normalizePctItem(mergedFields.excessAvailabilityPct);

  const dominionTriggerPct = normalizePctItem(mergedFields.dominionTriggerPct);
  const dominionTriggerFloor = mergedFields.dominionTriggerFloor?.value;
  const dominionTriggerThreshold = mergedFields.dominionTriggerThreshold?.value;
  const dominionCushion = mergedFields.dominionCushion?.value;

  const fccrTriggerPct = normalizePctItem(mergedFields.fccrTriggerPct);
  const fccrTriggerFloor = mergedFields.fccrTriggerFloor?.value;
  const fccrTriggerThreshold = mergedFields.fccrTriggerThreshold?.value;
  const reportedFccr = mergedFields.reportedFccr?.value;
  const minFccrCovenant = mergedFields.minFccrCovenant?.value;

  const grossBillings = mergedFields.grossBillings?.value;
  const creditMemosReturns = mergedFields.creditMemosReturns?.value;
  const impliedDilutionForNorm =
    grossBillings !== undefined && grossBillings > 0 && creditMemosReturns !== undefined
      ? (Math.abs(creditMemosReturns) / grossBillings) * 100
      : undefined;
  const dilutionRatePct = normalizePctItem(mergedFields.dilutionRatePct, impliedDilutionForNorm);

  // RT131-15: Explicit Domain Guards on Negative Sublimits, Negative Commitment, Negative Utilization & Out-of-Range Rates!
  if (arSublimit !== undefined && mergedFields.arSublimit && arSublimit < 0) {
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.arSublimit.ref.sheet,
      category: "AR Collateral Waterfall",
      title: "AR Sublimit Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: arSublimit,
      variance: arSublimit,
      unit: "MONEY",
      status: "FAIL",
      detail: `AR Sublimit (${formatAblMoney(arSublimit, currency)}) cannot be negative.`,
      refs: [mergedFields.arSublimit.ref],
    });
  }
  if (invSublimit !== undefined && mergedFields.invSublimit && invSublimit < 0) {
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invSublimit.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Inventory Sublimit Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: invSublimit,
      variance: invSublimit,
      unit: "MONEY",
      status: "FAIL",
      detail: `Inventory Sublimit (${formatAblMoney(invSublimit, currency)}) cannot be negative.`,
      refs: [mergedFields.invSublimit.ref],
    });
  }
  if (invCostAdvanceRatePct !== undefined && mergedFields.invCostAdvanceRatePct && (invCostAdvanceRatePct <= 0 || invCostAdvanceRatePct > 100)) {
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invCostAdvanceRatePct.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Inventory Cost Advance Rate Domain Guard (0% < Rate <= 100%)",
      expectedValue: 65,
      actualValue: invCostAdvanceRatePct,
      variance: invCostAdvanceRatePct - 65,
      unit: "PCT",
      status: "FAIL",
      detail: `Inventory Cost Advance Rate (${invCostAdvanceRatePct.toFixed(2)}%) is outside valid bounds (0%..100%).`,
      refs: [mergedFields.invCostAdvanceRatePct.ref],
    });
  }
  if (invNolvAdvanceFactorPct !== undefined && mergedFields.invNolvAdvanceFactorPct && (invNolvAdvanceFactorPct <= 0 || invNolvAdvanceFactorPct > 100)) {
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invNolvAdvanceFactorPct.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "NOLV Advance Factor Domain Guard (0% < Factor <= 100%)",
      expectedValue: 85,
      actualValue: invNolvAdvanceFactorPct,
      variance: invNolvAdvanceFactorPct - 85,
      unit: "PCT",
      status: "FAIL",
      detail: `NOLV Advance Factor (${invNolvAdvanceFactorPct.toFixed(2)}%) is outside valid bounds (0%..100%).`,
      refs: [mergedFields.invNolvAdvanceFactorPct.ref],
    });
  }
  if (totalCommitment !== undefined && mergedFields.totalCommitment && totalCommitment < 0) {
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.totalCommitment.ref.sheet,
      category: "Line Cap & Excess Availability",
      title: "Total Facility Commitment Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: totalCommitment,
      variance: totalCommitment,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total Facility Commitment (${formatAblMoney(totalCommitment, currency)}) cannot be negative.`,
      refs: [mergedFields.totalCommitment.ref],
    });
  }
  for (const [labelName, item] of [
    ["Revolver Outstandings", mergedFields.revolverOutstandings],
    ["Letters of Credit", mergedFields.lettersOfCredit],
    ["Swingline Loans", mergedFields.swinglineLoans],
    ["Total Utilization", mergedFields.totalUtilization],
  ] as Array<[string, ExtractedItem | undefined]>) {
    if (item && item.value < -moneyTol) {
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: item.ref.sheet,
        category: "Line Cap & Excess Availability",
        title: `${labelName} Domain Guard (>= 0)`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "MONEY",
        status: "FAIL",
        detail: `${labelName} (${formatAblMoney(item.value, currency)}) cannot be negative.`,
        refs: [item.ref],
      });
    }
  }
  if (dominionTriggerPct !== undefined && mergedFields.dominionTriggerPct && (dominionTriggerPct <= 0 || dominionTriggerPct > 100)) {
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.dominionTriggerPct.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Cash Dominion Trigger % Domain Guard (0% < % <= 100%)",
      expectedValue: 10,
      actualValue: dominionTriggerPct,
      variance: dominionTriggerPct - 10,
      unit: "PCT",
      status: "FAIL",
      detail: `Cash Dominion Trigger % (${dominionTriggerPct.toFixed(2)}%) is outside valid bounds (0%..100%).`,
      refs: [mergedFields.dominionTriggerPct.ref],
    });
  }
  if (fccrTriggerPct !== undefined && mergedFields.fccrTriggerPct && (fccrTriggerPct <= 0 || fccrTriggerPct > 100)) {
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.fccrTriggerPct.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Springing FCCR Trigger % Domain Guard (0% < % <= 100%)",
      expectedValue: 10,
      actualValue: fccrTriggerPct,
      variance: fccrTriggerPct - 10,
      unit: "PCT",
      status: "FAIL",
      detail: `Springing FCCR Trigger % (${fccrTriggerPct.toFixed(2)}%) is outside valid bounds (0%..100%).`,
      refs: [mergedFields.fccrTriggerPct.ref],
    });
  }

  // ── 1. Accounts Receivable (AR) Eligibility & Advance Waterfall ──
  const arIneligComponents = [
    mergedFields.ineligiblePastDueAr,
    mergedFields.ineligibleCrossAgingAr,
    mergedFields.ineligibleConcentrationAr,
    mergedFields.ineligibleForeignAr,
    mergedFields.ineligibleContraAr,
    mergedFields.ineligibleOtherAr,
    ...mergedExtraArIneligibles,
  ].filter((x): x is ExtractedItem => x !== undefined);

  if (arIneligComponents.length >= 2 && totalIneligibleAr !== undefined && mergedFields.totalIneligibleAr) {
    // Support either all-positive deductions or all-negative deductions; reject mixed sign anomalies cleanly!
    const allNonPos = arIneligComponents.every((c) => c.value <= 0) && totalIneligibleAr <= 0;
    const allNonNeg = arIneligComponents.every((c) => c.value >= 0) && totalIneligibleAr >= 0;
    const sumComp = arIneligComponents.reduce((s, c) => s + (allNonPos ? -c.value : Math.abs(c.value)), 0);
    const actualAbs = Math.abs(totalIneligibleAr);
    const variance = actualAbs - sumComp;
    const hasMixedSigns = !allNonPos && !allNonNeg;
    const pass = !hasMixedSigns && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.totalIneligibleAr.ref.sheet,
      category: "AR Collateral Waterfall",
      title: "Total Ineligible AR Sum (Granular Ineligibles Foot)",
      expectedValue: sumComp,
      actualValue: actualAbs,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: hasMixedSigns
        ? `Ineligible AR components contain inconsistent signs relative to Total Ineligible AR (${formatAblMoney(totalIneligibleAr, currency)}).`
        : pass
          ? `Granular AR ineligibles (${arIneligComponents.length} items) foot to Total Ineligible AR ${formatAblMoney(actualAbs, currency)}.`
          : `Granular AR ineligibles sum to ${formatAblMoney(sumComp, currency)} vs. reported Total Ineligible AR ${formatAblMoney(actualAbs, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [...arIneligComponents.map((c) => c.ref), mergedFields.totalIneligibleAr.ref],
    });
  }

  if (grossAr !== undefined && mergedFields.grossAr) {
    if (grossAr < 0) {
      pushCheck({
        kind: "ABL_AR_WATERFALL",
        sheetName: mergedFields.grossAr.ref.sheet,
        category: "AR Collateral Waterfall",
        title: "Gross Accounts Receivable Domain Guard",
        expectedValue: 0,
        actualValue: grossAr,
        variance: grossAr,
        unit: "MONEY",
        status: "FAIL",
        detail: `Gross Accounts Receivable (${formatAblMoney(grossAr, currency)}) cannot be negative.`,
        refs: [mergedFields.grossAr.ref],
      });
    }
  }

  const effIneligAr =
    totalIneligibleAr !== undefined
      ? Math.abs(totalIneligibleAr)
      : arIneligComponents.length > 0
        ? arIneligComponents.reduce((s, c) => s + Math.abs(c.value), 0)
        : undefined;

  if (grossAr !== undefined && grossAr >= 0 && effIneligAr !== undefined && eligibleAr !== undefined && mergedFields.grossAr && mergedFields.eligibleAr) {
    const expEligAr = grossAr - effIneligAr;
    const variance = eligibleAr - expEligAr;
    const pass = Math.abs(variance) <= moneyTol && eligibleAr >= -moneyTol && eligibleAr <= grossAr + moneyTol;
    const refs: AblCellRef[] = [mergedFields.grossAr.ref];
    if (mergedFields.totalIneligibleAr) refs.push(mergedFields.totalIneligibleAr.ref);
    else refs.push(...arIneligComponents.map((c) => c.ref));
    refs.push(mergedFields.eligibleAr.ref);
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.eligibleAr.ref.sheet,
      category: "AR Collateral Waterfall",
      title: "Eligible AR = Gross AR − Total Ineligible AR",
      expectedValue: expEligAr,
      actualValue: eligibleAr,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Gross AR (${formatAblMoney(grossAr, currency)}) − Ineligibles (${formatAblMoney(effIneligAr, currency)}) = Eligible AR (${formatAblMoney(eligibleAr, currency)}).`
        : `Expected Eligible AR ${formatAblMoney(expEligAr, currency)} vs. reported ${formatAblMoney(eligibleAr, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  } else if (grossAr !== undefined && eligibleAr !== undefined && mergedFields.grossAr && mergedFields.eligibleAr && eligibleAr > grossAr + moneyTol) {
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.eligibleAr.ref.sheet,
      category: "AR Collateral Waterfall",
      title: "Eligible AR Cannot Exceed Gross AR",
      expectedValue: grossAr,
      actualValue: eligibleAr,
      variance: eligibleAr - grossAr,
      unit: "MONEY",
      status: "FAIL",
      detail: `Reported Eligible AR (${formatAblMoney(eligibleAr, currency)}) exceeds Gross AR (${formatAblMoney(grossAr, currency)}).`,
      refs: [mergedFields.grossAr.ref, mergedFields.eligibleAr.ref],
    });
  }

  if (grossAr !== undefined && grossAr > 0 && eligibleAr !== undefined && arEligibilityPct !== undefined && mergedFields.arEligibilityPct) {
    const expPct = (eligibleAr / grossAr) * 100;
    const variance = arEligibilityPct - expPct;
    const pass = Math.abs(variance) <= pctTol;
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.arEligibilityPct.ref.sheet,
      category: "AR Collateral Waterfall",
      title: "AR Eligibility Rate (%) = Eligible AR / Gross AR",
      expectedValue: expPct,
      actualValue: arEligibilityPct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `AR Eligibility Rate reconciles at ${arEligibilityPct.toFixed(2)}% (${formatAblMoney(eligibleAr, currency)} / ${formatAblMoney(grossAr, currency)}).`
        : `Expected AR Eligibility Rate ${expPct.toFixed(2)}% vs. reported ${arEligibilityPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs: [mergedFields.eligibleAr!.ref, mergedFields.grossAr!.ref, mergedFields.arEligibilityPct.ref],
    });
  }

  if (arAdvanceRatePct !== undefined && mergedFields.arAdvanceRatePct) {
    if (arAdvanceRatePct <= 0 || arAdvanceRatePct > 100) {
      pushCheck({
        kind: "ABL_AR_WATERFALL",
        sheetName: mergedFields.arAdvanceRatePct.ref.sheet,
        category: "AR Collateral Waterfall",
        title: "AR Advance Rate Domain Guard (0% < Rate <= 100%)",
        expectedValue: 85,
        actualValue: arAdvanceRatePct,
        variance: arAdvanceRatePct - 85,
        unit: "PCT",
        status: "FAIL",
        detail: `AR Advance Rate (${arAdvanceRatePct.toFixed(2)}%) is outside valid institutional bounds (0%..100%).`,
        refs: [mergedFields.arAdvanceRatePct.ref],
      });
    } else if (arAdvanceRatePct > 90) {
      pushCheck({
        kind: "ABL_AR_WATERFALL",
        sheetName: mergedFields.arAdvanceRatePct.ref.sheet,
        category: "AR Collateral Waterfall",
        title: "Aggressive AR Advance Rate (>90% Market Standard)",
        expectedValue: 85,
        actualValue: arAdvanceRatePct,
        variance: arAdvanceRatePct - 85,
        unit: "PCT",
        status: "WARNING",
        detail: `AR Advance Rate of ${arAdvanceRatePct.toFixed(2)}% exceeds standard 85%–90% ABL institutional market ceiling; verify credit insurance or IG debtor carve-out.`,
        refs: [mergedFields.arAdvanceRatePct.ref],
      });
    }
  }

  if (eligibleAr !== undefined && arAdvanceRatePct !== undefined && arAvailability !== undefined && mergedFields.eligibleAr && mergedFields.arAdvanceRatePct && mergedFields.arAvailability) {
    const uncappedArAvail = eligibleAr * (arAdvanceRatePct / 100);
    const expArAvail = arSublimit !== undefined && arSublimit >= 0 ? Math.min(uncappedArAvail, arSublimit) : uncappedArAvail;
    const variance = arAvailability - expArAvail;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [mergedFields.eligibleAr.ref, mergedFields.arAdvanceRatePct.ref];
    if (mergedFields.arSublimit) refs.push(mergedFields.arSublimit.ref);
    refs.push(mergedFields.arAvailability.ref);
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: mergedFields.arAvailability.ref.sheet,
      category: "AR Collateral Waterfall",
      title: arSublimit !== undefined ? "AR Availability = min(Eligible AR × Advance Rate, AR Sublimit)" : "AR Borrowing Base Availability = Eligible AR × AR Advance Rate",
      expectedValue: expArAvail,
      actualValue: arAvailability,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Eligible AR (${formatAblMoney(eligibleAr, currency)}) × ${arAdvanceRatePct.toFixed(2)}%${arSublimit !== undefined ? ` capped at ${formatAblMoney(arSublimit, currency)}` : ""} = AR Availability ${formatAblMoney(arAvailability, currency)}.`
        : `Expected AR Availability ${formatAblMoney(expArAvail, currency)} vs. reported ${formatAblMoney(arAvailability, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  }

  // ── 2. Inventory Eligibility & Dual-Cap (Cost vs. 85% × NOLV) Waterfall ──
  const invIneligComponents = [
    mergedFields.ineligibleWipInv,
    mergedFields.ineligibleObsoleteInv,
    mergedFields.ineligibleInTransitInv,
    mergedFields.ineligibleOtherInv,
    ...mergedExtraInvIneligibles,
  ].filter((x): x is ExtractedItem => x !== undefined);

  if (invIneligComponents.length >= 2 && totalIneligibleInventory !== undefined && mergedFields.totalIneligibleInventory) {
    const allNonPos = invIneligComponents.every((c) => c.value <= 0) && totalIneligibleInventory <= 0;
    const allNonNeg = invIneligComponents.every((c) => c.value >= 0) && totalIneligibleInventory >= 0;
    const sumComp = invIneligComponents.reduce((s, c) => s + (allNonPos ? -c.value : Math.abs(c.value)), 0);
    const actualAbs = Math.abs(totalIneligibleInventory);
    const variance = actualAbs - sumComp;
    const hasMixedSigns = !allNonPos && !allNonNeg;
    const pass = !hasMixedSigns && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.totalIneligibleInventory.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Total Ineligible Inventory Sum (WIP/Obsolete/In-Transit Foot)",
      expectedValue: sumComp,
      actualValue: actualAbs,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: hasMixedSigns
        ? `Ineligible Inventory components contain inconsistent signs relative to Total Ineligible Inventory (${formatAblMoney(totalIneligibleInventory, currency)}).`
        : pass
          ? `Granular Inventory ineligibles (${invIneligComponents.length} items) foot to Total Ineligible Inventory ${formatAblMoney(actualAbs, currency)}.`
          : `Granular Inventory ineligibles sum to ${formatAblMoney(sumComp, currency)} vs. reported ${formatAblMoney(actualAbs, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [...invIneligComponents.map((c) => c.ref), mergedFields.totalIneligibleInventory.ref],
    });
  }

  if (grossInventory !== undefined && mergedFields.grossInventory && grossInventory < 0) {
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.grossInventory.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Gross Inventory Domain Guard",
      expectedValue: 0,
      actualValue: grossInventory,
      variance: grossInventory,
      unit: "MONEY",
      status: "FAIL",
      detail: `Gross Inventory (${formatAblMoney(grossInventory, currency)}) cannot be negative.`,
      refs: [mergedFields.grossInventory.ref],
    });
  }

  const effIneligInv =
    totalIneligibleInventory !== undefined
      ? Math.abs(totalIneligibleInventory)
      : invIneligComponents.length > 0
        ? invIneligComponents.reduce((s, c) => s + Math.abs(c.value), 0)
        : undefined;

  if (grossInventory !== undefined && grossInventory >= 0 && effIneligInv !== undefined && eligibleInventory !== undefined && mergedFields.grossInventory && mergedFields.eligibleInventory) {
    const expEligInv = grossInventory - effIneligInv;
    const variance = eligibleInventory - expEligInv;
    const pass = Math.abs(variance) <= moneyTol && eligibleInventory >= -moneyTol && eligibleInventory <= grossInventory + moneyTol;
    const refs: AblCellRef[] = [mergedFields.grossInventory.ref];
    if (mergedFields.totalIneligibleInventory) refs.push(mergedFields.totalIneligibleInventory.ref);
    else refs.push(...invIneligComponents.map((c) => c.ref));
    refs.push(mergedFields.eligibleInventory.ref);
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.eligibleInventory.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Eligible Inventory = Gross Inventory − Total Ineligible Inventory",
      expectedValue: expEligInv,
      actualValue: eligibleInventory,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Gross Inventory (${formatAblMoney(grossInventory, currency)}) − Ineligibles (${formatAblMoney(effIneligInv, currency)}) = Eligible Inventory (${formatAblMoney(eligibleInventory, currency)}).`
        : `Expected Eligible Inventory ${formatAblMoney(expEligInv, currency)} vs. reported ${formatAblMoney(eligibleInventory, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  }

  if (grossInventory !== undefined && grossInventory > 0 && eligibleInventory !== undefined && invEligibilityPct !== undefined && mergedFields.invEligibilityPct) {
    const expPct = (eligibleInventory / grossInventory) * 100;
    const variance = invEligibilityPct - expPct;
    const pass = Math.abs(variance) <= pctTol;
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invEligibilityPct.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Inventory Eligibility Rate (%) = Eligible Inventory / Gross Inventory",
      expectedValue: expPct,
      actualValue: invEligibilityPct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Inventory Eligibility Rate reconciles at ${invEligibilityPct.toFixed(2)}%.`
        : `Expected Inventory Eligibility Rate ${expPct.toFixed(2)}% vs. reported ${invEligibilityPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs: [mergedFields.eligibleInventory!.ref, mergedFields.grossInventory!.ref, mergedFields.invEligibilityPct.ref],
    });
  }

  // Dual-Cap Inventory Advance Rate: min(Cost Advance Rate, NOLV Advance Factor * Appraised NOLV %)
  const nolvFactor = invNolvAdvanceFactorPct !== undefined ? invNolvAdvanceFactorPct : invNolvPct !== undefined ? 85.0 : undefined;
  const nolvEffectiveRate = invNolvPct !== undefined && nolvFactor !== undefined ? (nolvFactor * invNolvPct) / 100 : undefined;
  const computedInvEffRate =
    invCostAdvanceRatePct !== undefined && nolvEffectiveRate !== undefined
      ? Math.min(invCostAdvanceRatePct, nolvEffectiveRate)
      : nolvEffectiveRate !== undefined
        ? nolvEffectiveRate
        : invCostAdvanceRatePct;

  if (invNolvPct !== undefined && mergedFields.invNolvPct && (invNolvPct <= 0 || invNolvPct > 120)) {
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invNolvPct.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Appraised NOLV % Domain Guard",
      expectedValue: 70,
      actualValue: invNolvPct,
      variance: invNolvPct - 70,
      unit: "PCT",
      status: "FAIL",
      detail: `Appraised NOLV (${invNolvPct.toFixed(2)}%) is outside valid institutional appraisal bounds (0%..120%).`,
      refs: [mergedFields.invNolvPct.ref],
    });
  }

  if (computedInvEffRate !== undefined && invEffectiveAdvanceRatePct !== undefined && mergedFields.invEffectiveAdvanceRatePct) {
    const variance = invEffectiveAdvanceRatePct - computedInvEffRate;
    const pass = Math.abs(variance) <= pctTol;
    const refs: AblCellRef[] = [];
    if (mergedFields.invCostAdvanceRatePct) refs.push(mergedFields.invCostAdvanceRatePct.ref);
    if (mergedFields.invNolvAdvanceFactorPct) refs.push(mergedFields.invNolvAdvanceFactorPct.ref);
    if (mergedFields.invNolvPct) refs.push(mergedFields.invNolvPct.ref);
    refs.push(mergedFields.invEffectiveAdvanceRatePct.ref);
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.invEffectiveAdvanceRatePct.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: "Effective Inventory Advance Rate = min(Cost Cap, NOLV Factor × NOLV %)",
      expectedValue: computedInvEffRate,
      actualValue: invEffectiveAdvanceRatePct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Effective Inventory Advance Rate reconciles at ${invEffectiveAdvanceRatePct.toFixed(2)}%${invCostAdvanceRatePct !== undefined && nolvEffectiveRate !== undefined ? ` = min(${invCostAdvanceRatePct.toFixed(2)}% Cost, ${nolvFactor!.toFixed(1)}% × ${invNolvPct!.toFixed(1)}% = ${nolvEffectiveRate.toFixed(2)}% NOLV)` : ""}.`
        : `Expected Effective Inventory Advance Rate ${computedInvEffRate.toFixed(2)}% vs. reported ${invEffectiveAdvanceRatePct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs,
    });
  }

  const rateForInvAvail = computedInvEffRate ?? invEffectiveAdvanceRatePct;
  if (eligibleInventory !== undefined && rateForInvAvail !== undefined && inventoryAvailability !== undefined && mergedFields.eligibleInventory && mergedFields.inventoryAvailability) {
    const uncappedInvAvail = eligibleInventory * (rateForInvAvail / 100);
    const expInvAvail = invSublimit !== undefined && invSublimit >= 0 ? Math.min(uncappedInvAvail, invSublimit) : uncappedInvAvail;
    const variance = inventoryAvailability - expInvAvail;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [mergedFields.eligibleInventory.ref];
    if (mergedFields.invCostAdvanceRatePct) refs.push(mergedFields.invCostAdvanceRatePct.ref);
    if (mergedFields.invNolvPct) refs.push(mergedFields.invNolvPct.ref);
    if (mergedFields.invNolvAdvanceFactorPct) refs.push(mergedFields.invNolvAdvanceFactorPct.ref);
    if (mergedFields.invSublimit) refs.push(mergedFields.invSublimit.ref);
    refs.push(mergedFields.inventoryAvailability.ref);
    pushCheck({
      kind: "ABL_INV_WATERFALL",
      sheetName: mergedFields.inventoryAvailability.ref.sheet,
      category: "Inventory Collateral & NOLV",
      title: invSublimit !== undefined
        ? "Inventory Availability = min(Eligible Inv × Dual-Cap Rate, Inventory Sublimit)"
        : "Inventory Availability = Eligible Inventory × Lesser of Cost & NOLV Advance Rate",
      expectedValue: expInvAvail,
      actualValue: inventoryAvailability,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Eligible Inventory (${formatAblMoney(eligibleInventory, currency)}) × ${rateForInvAvail.toFixed(2)}%${invSublimit !== undefined ? ` capped at ${formatAblMoney(invSublimit, currency)}` : ""} = Inventory Availability ${formatAblMoney(inventoryAvailability, currency)}.`
        : `Expected Inventory Availability ${formatAblMoney(expInvAvail, currency)} vs. reported ${formatAblMoney(inventoryAvailability, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  }

  // ── 3. Gross Borrowing Base, Reserves, Net Borrowing Base, Line Cap & Excess Availability ──
  if (arAvailability !== undefined && inventoryAvailability !== undefined && grossBorrowingBase !== undefined && mergedFields.grossBorrowingBase) {
    const otherAvail = otherCollateralAvailability ?? 0;
    const expGrossBb = arAvailability + inventoryAvailability + otherAvail;
    const variance = grossBorrowingBase - expGrossBb;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [mergedFields.arAvailability!.ref, mergedFields.inventoryAvailability!.ref];
    if (mergedFields.otherCollateralAvailability) refs.push(mergedFields.otherCollateralAvailability.ref);
    refs.push(mergedFields.grossBorrowingBase.ref);
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.grossBorrowingBase.ref.sheet,
      category: "Borrowing Base & Reserves",
      title: "Gross Borrowing Base = AR Availability + Inventory Availability" + (otherCollateralAvailability !== undefined ? " + Other Collateral" : ""),
      expectedValue: expGrossBb,
      actualValue: grossBorrowingBase,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `AR (${formatAblMoney(arAvailability, currency)}) + Inventory (${formatAblMoney(inventoryAvailability, currency)})${otherCollateralAvailability !== undefined ? ` + Other (${formatAblMoney(otherAvail, currency)})` : ""} = Gross BB ${formatAblMoney(grossBorrowingBase, currency)}.`
        : `Expected Gross Borrowing Base ${formatAblMoney(expGrossBb, currency)} vs. reported ${formatAblMoney(grossBorrowingBase, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });

    // Inventory share watch (>60% of Gross Borrowing Base)
    if (grossBorrowingBase > 0) {
      const invSharePct = (inventoryAvailability / grossBorrowingBase) * 100;
      if (invSharePct > 60) {
        pushCheck({
          kind: "ABL_INV_WATERFALL",
          sheetName: mergedFields.inventoryAvailability!.ref.sheet,
          category: "Inventory Collateral & NOLV",
          title: "Inventory Collateral Concentration Watch (>60% of Gross BB)",
          expectedValue: 60,
          actualValue: invSharePct,
          variance: invSharePct - 60,
          unit: "PCT",
          status: "WARNING",
          detail: `Inventory Availability represents ${invSharePct.toFixed(1)}% of Gross Borrowing Base (exceeding typical 60% ABL collateral mix benchmark).`,
          refs: [mergedFields.inventoryAvailability!.ref, mergedFields.grossBorrowingBase.ref],
        });
      }
    }
  }

  // Reserves Waterfall
  const reserveComponents = [
    mergedFields.rentReserve,
    mergedFields.dilutionReserve,
    mergedFields.bankProductReserve,
    mergedFields.otherReserves,
    ...mergedExtraReserves,
  ].filter((x): x is ExtractedItem => x !== undefined);

  if (reserveComponents.length >= 2 && totalReserves !== undefined && mergedFields.totalReserves) {
    const allNonPos = reserveComponents.every((c) => c.value <= 0) && totalReserves <= 0;
    const allNonNeg = reserveComponents.every((c) => c.value >= 0) && totalReserves >= 0;
    const sumRes = reserveComponents.reduce((s, c) => s + (allNonPos ? -c.value : Math.abs(c.value)), 0);
    const actualAbs = Math.abs(totalReserves);
    const variance = actualAbs - sumRes;
    const hasMixedSigns = !allNonPos && !allNonNeg;
    const pass = !hasMixedSigns && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.totalReserves.ref.sheet,
      category: "Borrowing Base & Reserves",
      title: "Total Availability Reserves Sum (Rent/Dilution/Bank Product Foot)",
      expectedValue: sumRes,
      actualValue: actualAbs,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: hasMixedSigns
        ? `Reserve components have inconsistent signs relative to Total Reserves (${formatAblMoney(totalReserves, currency)}).`
        : pass
          ? `Granular ABL reserves (${reserveComponents.length} items) foot to Total Reserves ${formatAblMoney(actualAbs, currency)}.`
          : `Granular reserves sum to ${formatAblMoney(sumRes, currency)} vs. reported Total Reserves ${formatAblMoney(actualAbs, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [...reserveComponents.map((c) => c.ref), mergedFields.totalReserves.ref],
    });
  }

  const effReserves =
    totalReserves !== undefined
      ? Math.abs(totalReserves)
      : reserveComponents.length > 0
        ? reserveComponents.reduce((s, c) => s + Math.abs(c.value), 0)
        : 0;

  if (grossBorrowingBase !== undefined && netBorrowingBase !== undefined && mergedFields.grossBorrowingBase && mergedFields.netBorrowingBase) {
    const expNetBb = Math.max(0, grossBorrowingBase - effReserves);
    const variance = netBorrowingBase - expNetBb;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [mergedFields.grossBorrowingBase.ref];
    if (mergedFields.totalReserves) refs.push(mergedFields.totalReserves.ref);
    else refs.push(...reserveComponents.map((c) => c.ref));
    refs.push(mergedFields.netBorrowingBase.ref);
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.netBorrowingBase.ref.sheet,
      category: "Borrowing Base & Reserves",
      title: "Net Borrowing Base = max(0, Gross Borrowing Base − Total Reserves)",
      expectedValue: expNetBb,
      actualValue: netBorrowingBase,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Gross BB (${formatAblMoney(grossBorrowingBase, currency)}) − Reserves (${formatAblMoney(effReserves, currency)}) = Net BB ${formatAblMoney(netBorrowingBase, currency)}.`
        : `Expected Net Borrowing Base ${formatAblMoney(expNetBb, currency)} vs. reported ${formatAblMoney(netBorrowingBase, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  }

  // Line Cap = min(Total Commitment, Net Borrowing Base)
  const bbForCap = netBorrowingBase ?? grossBorrowingBase;
  const computedLineCap =
    totalCommitment !== undefined && bbForCap !== undefined
      ? Math.min(totalCommitment, bbForCap)
      : effectiveLineCap ?? bbForCap ?? totalCommitment;

  if (totalCommitment !== undefined && bbForCap !== undefined && effectiveLineCap !== undefined && mergedFields.totalCommitment && mergedFields.effectiveLineCap) {
    const expCap = Math.min(totalCommitment, bbForCap);
    const variance = effectiveLineCap - expCap;
    const pass = Math.abs(variance) <= moneyTol;
    const bbRef = (mergedFields.netBorrowingBase ?? mergedFields.grossBorrowingBase)!.ref;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.effectiveLineCap.ref.sheet,
      category: "Line Cap & Excess Availability",
      title: "Effective Line Cap = min(Total Commitment, Net Borrowing Base)",
      expectedValue: expCap,
      actualValue: effectiveLineCap,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Line Cap ${formatAblMoney(effectiveLineCap, currency)} = min(Commitment ${formatAblMoney(totalCommitment, currency)}, Net BB ${formatAblMoney(bbForCap, currency)}) — ${bbForCap < totalCommitment ? "Borrowing Base Constrained" : "Commitment Constrained"}.`
        : `Expected Line Cap ${formatAblMoney(expCap, currency)} = min(${formatAblMoney(totalCommitment, currency)}, ${formatAblMoney(bbForCap, currency)}) vs. reported ${formatAblMoney(effectiveLineCap, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [mergedFields.totalCommitment.ref, bbRef, mergedFields.effectiveLineCap.ref],
    });
  }

  // Total Utilization = Revolver Outstandings + LCs + Swingline
  const utilComponents = [
    mergedFields.revolverOutstandings,
    mergedFields.lettersOfCredit,
    mergedFields.swinglineLoans,
  ].filter((x): x is ExtractedItem => x !== undefined);

  if (utilComponents.length >= 2 && totalUtilization !== undefined && mergedFields.totalUtilization) {
    const sumUtil = utilComponents.reduce((s, c) => s + c.value, 0);
    const hasNegComp = utilComponents.some((c) => c.value < -moneyTol);
    const variance = totalUtilization - sumUtil;
    const pass = !hasNegComp && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.totalUtilization.ref.sheet,
      category: "Line Cap & Excess Availability",
      title: "Total Utilization = Revolver Outstandings + Letters of Credit" + (swinglineLoans !== undefined ? " + Swingline" : ""),
      expectedValue: sumUtil,
      actualValue: totalUtilization,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: hasNegComp
        ? `Revolver utilization components contain negative balances.`
        : pass
          ? `Revolver exposure components foot to Total Utilization ${formatAblMoney(totalUtilization, currency)}.`
          : `Expected Total Utilization ${formatAblMoney(sumUtil, currency)} vs. reported ${formatAblMoney(totalUtilization, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [...utilComponents.map((c) => c.ref), mergedFields.totalUtilization.ref],
    });
  }

  const effUtilization =
    totalUtilization !== undefined
      ? totalUtilization
      : utilComponents.length > 0
        ? utilComponents.reduce((s, c) => s + c.value, 0)
        : undefined;

  if (computedLineCap !== undefined && computedLineCap > 0 && effUtilization !== undefined && utilizationPct !== undefined && mergedFields.utilizationPct) {
    const expUtilPct = (effUtilization / computedLineCap) * 100;
    const variance = utilizationPct - expUtilPct;
    const pass = Math.abs(variance) <= pctTol;
    const refs: AblCellRef[] = [];
    if (mergedFields.totalUtilization) refs.push(mergedFields.totalUtilization.ref);
    if (mergedFields.effectiveLineCap) refs.push(mergedFields.effectiveLineCap.ref);
    refs.push(mergedFields.utilizationPct.ref);
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.utilizationPct.ref.sheet,
      category: "Line Cap & Excess Availability",
      title: "Facility Utilization (%) = Total Utilization / Line Cap",
      expectedValue: expUtilPct,
      actualValue: utilizationPct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Facility Utilization reconciles at ${utilizationPct.toFixed(2)}% (${formatAblMoney(effUtilization, currency)} / ${formatAblMoney(computedLineCap, currency)}).`
        : `Expected Facility Utilization ${expUtilPct.toFixed(2)}% vs. reported ${utilizationPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs,
    });
  }

  // Excess Availability = Line Cap - Total Utilization
  const capForAvail = effectiveLineCap ?? computedLineCap;
  const computedExcessAvail =
    capForAvail !== undefined && effUtilization !== undefined ? capForAvail - effUtilization : excessAvailability;

  if (capForAvail !== undefined && effUtilization !== undefined && excessAvailability !== undefined && mergedFields.excessAvailability) {
    const expAvail = capForAvail - effUtilization;
    const variance = excessAvailability - expAvail;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [];
    if (mergedFields.effectiveLineCap) refs.push(mergedFields.effectiveLineCap.ref);
    else if (mergedFields.netBorrowingBase) refs.push(mergedFields.netBorrowingBase.ref);
    if (mergedFields.totalUtilization) refs.push(mergedFields.totalUtilization.ref);
    else refs.push(...utilComponents.map((c) => c.ref));
    refs.push(mergedFields.excessAvailability.ref);
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.excessAvailability.ref.sheet,
      category: "Line Cap & Excess Availability",
      title: "Excess Availability = Line Cap − Total Utilization",
      expectedValue: expAvail,
      actualValue: excessAvailability,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Line Cap (${formatAblMoney(capForAvail, currency)}) − Utilization (${formatAblMoney(effUtilization, currency)}) = Excess Availability ${formatAblMoney(excessAvailability, currency)}.`
        : `Expected Excess Availability ${formatAblMoney(expAvail, currency)} vs. reported ${formatAblMoney(excessAvailability, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  }

  // Overadvance (Negative Excess Availability = Mandatory Prepayment Event!)
  // RT131-12: ALWAYS verify Excess Availability % even when facility is in Overadvance!
  let hasOveradvanceBreach = false;
  let hasDominionOrFccrBreach = false;
  const effExcessAvail = excessAvailability ?? computedExcessAvail;
  if (effExcessAvail !== undefined) {
    const availRef = mergedFields.excessAvailability?.ref ?? mergedFields.effectiveLineCap?.ref ?? mergedFields.netBorrowingBase?.ref;
    if (capForAvail !== undefined && capForAvail > 0 && excessAvailabilityPct !== undefined && mergedFields.excessAvailabilityPct) {
      const effAvailPct = (effExcessAvail / capForAvail) * 100;
      const variance = excessAvailabilityPct - effAvailPct;
      const pass = Math.abs(variance) <= pctTol;
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: mergedFields.excessAvailabilityPct.ref.sheet,
        category: "Line Cap & Excess Availability",
        title: "Excess Availability (%) = Excess Availability / Line Cap",
        expectedValue: effAvailPct,
        actualValue: excessAvailabilityPct,
        variance,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Excess Availability % reconciles at ${excessAvailabilityPct.toFixed(2)}% of Line Cap.`
          : `Expected Excess Availability % ${effAvailPct.toFixed(2)}% vs. reported ${excessAvailabilityPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
        refs: [
          ...(mergedFields.excessAvailability ? [mergedFields.excessAvailability.ref] : []),
          ...(mergedFields.effectiveLineCap ? [mergedFields.effectiveLineCap.ref] : []),
          mergedFields.excessAvailabilityPct.ref,
        ],
      });
    }

    if (effExcessAvail < -moneyTol) {
      hasOveradvanceBreach = true;
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: availRef?.sheet ?? primarySheet.sheetName,
        category: "Line Cap & Excess Availability",
        title: "OVERADVANCE BREACH (Mandatory Prepayment Required)",
        expectedValue: 0,
        actualValue: effExcessAvail,
        variance: effExcessAvail,
        unit: "MONEY",
        status: "FAIL",
        detail: `Excess Availability is NEGATIVE (${formatAblMoney(effExcessAvail, currency)}): Facility is in Overadvance and requires immediate mandatory prepayment / cash collateralization.`,
        refs: availRef ? [availRef] : [],
      });
    } else if (capForAvail !== undefined && capForAvail > 0) {
      const effAvailPct = (effExcessAvail / capForAvail) * 100;
      if (effAvailPct < minAvailPct) {
        pushCheck({
          kind: "ABL_AVAILABILITY_DOMINION",
          sheetName: availRef?.sheet ?? primarySheet.sheetName,
          category: "Line Cap & Excess Availability",
          title: `Tight Liquidity Cushion (Excess Availability < ${minAvailPct.toFixed(1)}% Benchmark)`,
          expectedValue: minAvailPct,
          actualValue: effAvailPct,
          variance: effAvailPct - minAvailPct,
          unit: "PCT",
          status: "WARNING",
          detail: `Excess Availability (${formatAblMoney(effExcessAvail, currency)}, ${effAvailPct.toFixed(2)}% of Line Cap) is below the ${minAvailPct.toFixed(1)}% liquidity cushion threshold.`,
          refs: availRef ? [availRef] : [],
        });
      }
    }
  }

  // ── 4. Springing Cash Dominion, Springing FCCR Covenant & Dilution Stress ──
  // RT131-13: Only verify `max(Line Cap × Dominion %, Floor)` when Dominion % is explicitly present in sheet or passed via opts.dominionPct!
  const explicitDomPctOpt = opts?.dominionPct !== undefined && Number.isFinite(opts.dominionPct) && opts.dominionPct > 0 ? opts.dominionPct : undefined;
  const effDomPct = dominionTriggerPct ?? explicitDomPctOpt;
  let computedDomThreshold: number | undefined;
  if (capForAvail !== undefined && effDomPct !== undefined) {
    const pctAmt = capForAvail * (effDomPct / 100);
    computedDomThreshold = dominionTriggerFloor !== undefined ? Math.max(pctAmt, dominionTriggerFloor) : pctAmt;
  } else if (dominionTriggerThreshold !== undefined) {
    computedDomThreshold = dominionTriggerThreshold;
  } else if (dominionTriggerFloor !== undefined) {
    computedDomThreshold = dominionTriggerFloor;
  }

  if (computedDomThreshold !== undefined && dominionTriggerThreshold !== undefined && mergedFields.dominionTriggerThreshold && effDomPct !== undefined && capForAvail !== undefined) {
    const variance = dominionTriggerThreshold - computedDomThreshold;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: AblCellRef[] = [];
    if (mergedFields.effectiveLineCap) refs.push(mergedFields.effectiveLineCap.ref);
    if (mergedFields.dominionTriggerPct) refs.push(mergedFields.dominionTriggerPct.ref);
    if (mergedFields.dominionTriggerFloor) refs.push(mergedFields.dominionTriggerFloor.ref);
    refs.push(mergedFields.dominionTriggerThreshold.ref);
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.dominionTriggerThreshold.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Cash Dominion Trigger = max(Line Cap × Dominion %, Dollar Floor)",
      expectedValue: computedDomThreshold,
      actualValue: dominionTriggerThreshold,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Springing Cash Dominion Trigger reconciles at ${formatAblMoney(dominionTriggerThreshold, currency)}.`
        : `Expected Cash Dominion Trigger ${formatAblMoney(computedDomThreshold, currency)} vs. reported ${formatAblMoney(dominionTriggerThreshold, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs,
    });
  } else if (dominionTriggerThreshold !== undefined && dominionTriggerFloor !== undefined && mergedFields.dominionTriggerThreshold && dominionTriggerThreshold < dominionTriggerFloor - moneyTol) {
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.dominionTriggerThreshold.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Cash Dominion Trigger Floor Bound (>= Dollar Floor)",
      expectedValue: dominionTriggerFloor,
      actualValue: dominionTriggerThreshold,
      variance: dominionTriggerThreshold - dominionTriggerFloor,
      unit: "MONEY",
      status: "FAIL",
      detail: `Reported Cash Dominion Trigger (${formatAblMoney(dominionTriggerThreshold, currency)}) is below contractual Dollar Floor (${formatAblMoney(dominionTriggerFloor, currency)}).`,
      refs: [mergedFields.dominionTriggerFloor!.ref, mergedFields.dominionTriggerThreshold.ref],
    });
  }

  const effDomThreshold = dominionTriggerThreshold ?? computedDomThreshold;
  const computedDomCushion =
    effExcessAvail !== undefined && effDomThreshold !== undefined ? effExcessAvail - effDomThreshold : undefined;

  if (computedDomCushion !== undefined && dominionCushion !== undefined && mergedFields.dominionCushion) {
    const variance = dominionCushion - computedDomCushion;
    const pass = Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.dominionCushion.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Cash Dominion Cushion = Excess Availability − Dominion Trigger",
      expectedValue: computedDomCushion,
      actualValue: dominionCushion,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Cash Dominion Cushion reconciles at ${formatAblMoney(dominionCushion, currency)}.`
        : `Expected Cash Dominion Cushion ${formatAblMoney(computedDomCushion, currency)} vs. reported ${formatAblMoney(dominionCushion, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [
        ...(mergedFields.excessAvailability ? [mergedFields.excessAvailability.ref] : []),
        ...(mergedFields.dominionTriggerThreshold ? [mergedFields.dominionTriggerThreshold.ref] : []),
        mergedFields.dominionCushion.ref,
      ],
    });
  }

  if (effExcessAvail !== undefined && effDomThreshold !== undefined) {
    const cushion = effExcessAvail - effDomThreshold;
    const refs: AblCellRef[] = [];
    if (mergedFields.excessAvailability) refs.push(mergedFields.excessAvailability.ref);
    if (mergedFields.dominionTriggerThreshold) refs.push(mergedFields.dominionTriggerThreshold.ref);
    const tightWatch = capForAvail !== undefined ? capForAvail * 0.025 : 0;
    const status: "PASS" | "WARNING" | "FAIL" =
      cushion < -moneyTol ? "FAIL" : tightWatch > 0 && cushion < tightWatch ? "WARNING" : "PASS";
    if (status === "FAIL") hasDominionOrFccrBreach = true;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: refs[0]?.sheet ?? primarySheet.sheetName,
      category: "Springing Dominion & Covenants",
      title: status === "FAIL" ? "SPRINGING CASH DOMINION TRIGGERED" : "Springing Cash Dominion Trigger Test",
      expectedValue: effDomThreshold,
      actualValue: effExcessAvail,
      variance: cushion,
      unit: "MONEY",
      status,
      detail:
        status === "FAIL"
          ? `Excess Availability (${formatAblMoney(effExcessAvail, currency)}) fell BELOW Cash Dominion Trigger (${formatAblMoney(effDomThreshold, currency)}) by ${formatAblMoney(Math.abs(cushion), currency)} — Daily Cash Sweep / Blocked Account Control active!`
          : status === "WARNING"
            ? `Excess Availability (${formatAblMoney(effExcessAvail, currency)}) is within ${formatAblMoney(cushion, currency)} (<2.5% of Line Cap) of Cash Dominion Trigger (${formatAblMoney(effDomThreshold, currency)}).`
            : `Excess Availability (${formatAblMoney(effExcessAvail, currency)}) clears Cash Dominion Trigger (${formatAblMoney(effDomThreshold, currency)}) with ${formatAblMoney(cushion, currency)} headroom.`,
      refs,
    });
  }

  // Springing FCCR Covenant Test
  const computedFccrThreshold =
    capForAvail !== undefined && fccrTriggerPct !== undefined
      ? Math.max(capForAvail * (fccrTriggerPct / 100), fccrTriggerFloor ?? 0)
      : fccrTriggerThreshold ?? fccrTriggerFloor;

  if (computedFccrThreshold !== undefined && fccrTriggerThreshold !== undefined && mergedFields.fccrTriggerThreshold && fccrTriggerPct !== undefined && capForAvail !== undefined) {
    const variance = fccrTriggerThreshold - computedFccrThreshold;
    const pass = Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "ABL_AVAILABILITY_DOMINION",
      sheetName: mergedFields.fccrTriggerThreshold.ref.sheet,
      category: "Springing Dominion & Covenants",
      title: "Springing FCCR Trigger = max(Line Cap × FCCR Trigger %, Floor)",
      expectedValue: computedFccrThreshold,
      actualValue: fccrTriggerThreshold,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Springing FCCR Trigger reconciles at ${formatAblMoney(fccrTriggerThreshold, currency)}.`
        : `Expected Springing FCCR Trigger ${formatAblMoney(computedFccrThreshold, currency)} vs. reported ${formatAblMoney(fccrTriggerThreshold, currency)} (var ${formatAblMoney(variance, currency)}).`,
      refs: [
        ...(mergedFields.effectiveLineCap ? [mergedFields.effectiveLineCap.ref] : []),
        ...(mergedFields.fccrTriggerPct ? [mergedFields.fccrTriggerPct.ref] : []),
        mergedFields.fccrTriggerThreshold.ref,
      ],
    });
  }

  const effFccrThreshold = fccrTriggerThreshold ?? computedFccrThreshold;
  if (reportedFccr !== undefined && mergedFields.reportedFccr) {
    const minFccr = minFccrCovenant ?? 1.0;
    const isSpringingActive = effExcessAvail !== undefined && effFccrThreshold !== undefined ? effExcessAvail < effFccrThreshold - moneyTol : false;
    const fccrFail = reportedFccr < minFccr - ratioTol;
    const refs: AblCellRef[] = [mergedFields.reportedFccr.ref];
    if (mergedFields.minFccrCovenant) refs.push(mergedFields.minFccrCovenant.ref);
    if (mergedFields.excessAvailability) refs.push(mergedFields.excessAvailability.ref);
    if (isSpringingActive && fccrFail) {
      hasDominionOrFccrBreach = true;
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: mergedFields.reportedFccr.ref.sheet,
        category: "Springing Dominion & Covenants",
        title: "SPRINGING FCCR COVENANT BREACH (Event of Default)",
        expectedValue: minFccr,
        actualValue: reportedFccr,
        variance: reportedFccr - minFccr,
        unit: "RATIO",
        status: "FAIL",
        detail: `Springing FCCR test is ACTIVE (Excess Avail ${formatAblMoney(effExcessAvail!, currency)} < Trigger ${formatAblMoney(effFccrThreshold!, currency)}) and Reported FCCR (${reportedFccr.toFixed(2)}×) breaches minimum ${minFccr.toFixed(2)}× covenant!`,
        refs,
      });
    } else if (fccrFail) {
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: mergedFields.reportedFccr.ref.sheet,
        category: "Springing Dominion & Covenants",
        title: "Dormant FCCR Below Minimum Covenant (Springing Risk)",
        expectedValue: minFccr,
        actualValue: reportedFccr,
        variance: reportedFccr - minFccr,
        unit: "RATIO",
        status: "WARNING",
        detail: `Reported FCCR (${reportedFccr.toFixed(2)}×) is below ${minFccr.toFixed(2)}× covenant; currently dormant while Excess Availability clears the springing trigger, but any liquidity dip triggers immediate Event of Default.`,
        refs,
      });
    } else {
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: mergedFields.reportedFccr.ref.sheet,
        category: "Springing Dominion & Covenants",
        title: "Fixed Charge Coverage Ratio (FCCR) Covenant Compliance",
        expectedValue: minFccr,
        actualValue: reportedFccr,
        variance: reportedFccr - minFccr,
        unit: "RATIO",
        status: "PASS",
        detail: `Reported FCCR (${reportedFccr.toFixed(2)}×) clears minimum ${minFccr.toFixed(2)}× covenant${isSpringingActive ? " (Springing Test Active)" : " (Dormant — Trigger Not Hit)"}.`,
        refs,
      });
    }
  }

  // AR Dilution Rate & Dilution Reserve Watch
  let effDilutionPct = dilutionRatePct;
  if (grossBillings !== undefined && grossBillings > 0 && creditMemosReturns !== undefined) {
    const expDilPct = (Math.abs(creditMemosReturns) / grossBillings) * 100;
    if (dilutionRatePct !== undefined && mergedFields.dilutionRatePct) {
      const variance = dilutionRatePct - expDilPct;
      const pass = Math.abs(variance) <= pctTol;
      pushCheck({
        kind: "ABL_AR_WATERFALL",
        sheetName: mergedFields.dilutionRatePct.ref.sheet,
        category: "AR Collateral Waterfall",
        title: "AR Dilution Rate (%) = Credit Memos & Returns / Gross Billings",
        expectedValue: expDilPct,
        actualValue: dilutionRatePct,
        variance,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `AR Dilution Rate reconciles at ${dilutionRatePct.toFixed(2)}% (${formatAblMoney(Math.abs(creditMemosReturns), currency)} / ${formatAblMoney(grossBillings, currency)}).`
          : `Expected AR Dilution Rate ${expDilPct.toFixed(2)}% vs. reported ${dilutionRatePct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
        refs: [mergedFields.creditMemosReturns!.ref, mergedFields.grossBillings!.ref, mergedFields.dilutionRatePct.ref],
      });
    } else {
      effDilutionPct = expDilPct;
    }
  }

  if (effDilutionPct !== undefined && effDilutionPct > maxDilutionPct) {
    const hasDilRes = dilutionReserve !== undefined && Math.abs(dilutionReserve) > 0;
    const ref = mergedFields.dilutionRatePct?.ref ?? mergedFields.creditMemosReturns?.ref;
    pushCheck({
      kind: "ABL_AR_WATERFALL",
      sheetName: ref?.sheet ?? primarySheet.sheetName,
      category: "AR Collateral Waterfall",
      title: `Elevated AR Dilution (>${maxDilutionPct.toFixed(1)}% Standard Step-Down Trigger)`,
      expectedValue: maxDilutionPct,
      actualValue: effDilutionPct,
      variance: effDilutionPct - maxDilutionPct,
      unit: "PCT",
      status: hasDilRes ? "PASS" : "WARNING",
      detail: hasDilRes
        ? `AR Dilution (${effDilutionPct.toFixed(2)}%) exceeds ${maxDilutionPct.toFixed(1)}%, mitigated by an explicit Dilution Reserve of ${formatAblMoney(Math.abs(dilutionReserve!), currency)}.`
        : `AR Dilution (${effDilutionPct.toFixed(2)}%) exceeds ${maxDilutionPct.toFixed(1)}% threshold with no explicit Dilution Reserve; standard ABL agreements reduce AR advance rate 1-for-1 above 5%.`,
      refs: ref ? [ref] : [],
    });
  }

  // ── 5. Multi-Period Monthly BBC Roll-Forward Schedule Checks (RT131-20: with cell refs + historical Dominion test!) ──
  for (const p of mergedSchedule) {
    if (p.totalCommitment !== undefined && p.netBorrowingBase !== undefined && p.effectiveLineCap !== undefined) {
      const expCap = Math.min(p.totalCommitment, p.netBorrowingBase);
      const variance = p.effectiveLineCap - expCap;
      const pass = Math.abs(variance) <= moneyTol;
      const pRefs = [p.refs?.totalCommitment, p.refs?.netBorrowingBase, p.refs?.effectiveLineCap].filter(
        (x): x is AblCellRef => x !== undefined,
      );
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: pRefs[0]?.sheet ?? primarySheet.sheetName,
        category: "Monthly BBC Schedule",
        title: `BBC ${p.periodLabel}: Line Cap = min(Commitment, Net BB)`,
        expectedValue: expCap,
        actualValue: p.effectiveLineCap,
        variance,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${p.periodLabel} Line Cap reconciles at ${formatAblMoney(p.effectiveLineCap, currency)}.`
          : `${p.periodLabel} expected Line Cap ${formatAblMoney(expCap, currency)} vs. reported ${formatAblMoney(p.effectiveLineCap, currency)}.`,
        refs: pRefs,
      });
    }
    const pCap = p.effectiveLineCap ?? (p.totalCommitment !== undefined && p.netBorrowingBase !== undefined ? Math.min(p.totalCommitment, p.netBorrowingBase) : p.netBorrowingBase);
    if (pCap !== undefined && p.totalUtilization !== undefined && p.excessAvailability !== undefined) {
      const expAv = pCap - p.totalUtilization;
      const variance = p.excessAvailability - expAv;
      const pass = Math.abs(variance) <= moneyTol;
      const pRefs = [p.refs?.effectiveLineCap ?? p.refs?.netBorrowingBase, p.refs?.totalUtilization, p.refs?.excessAvailability].filter(
        (x): x is AblCellRef => x !== undefined,
      );
      pushCheck({
        kind: "ABL_AVAILABILITY_DOMINION",
        sheetName: pRefs[0]?.sheet ?? primarySheet.sheetName,
        category: "Monthly BBC Schedule",
        title: `BBC ${p.periodLabel}: Excess Availability = Line Cap − Utilization`,
        expectedValue: expAv,
        actualValue: p.excessAvailability,
        variance,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${p.periodLabel} Excess Availability reconciles at ${formatAblMoney(p.excessAvailability, currency)}.`
          : `${p.periodLabel} expected Excess Availability ${formatAblMoney(expAv, currency)} vs. reported ${formatAblMoney(p.excessAvailability, currency)}.`,
        refs: pRefs,
      });
      if (p.excessAvailability < -moneyTol) {
        hasOveradvanceBreach = true;
        pushCheck({
          kind: "ABL_AVAILABILITY_DOMINION",
          sheetName: p.refs?.excessAvailability?.sheet ?? primarySheet.sheetName,
          category: "Monthly BBC Schedule",
          title: `BBC ${p.periodLabel}: Historical Overadvance Event`,
          expectedValue: 0,
          actualValue: p.excessAvailability,
          variance: p.excessAvailability,
          unit: "MONEY",
          status: "FAIL",
          detail: `${p.periodLabel} recorded negative Excess Availability (${formatAblMoney(p.excessAvailability, currency)}).`,
          refs: p.refs?.excessAvailability ? [p.refs.excessAvailability] : [],
        });
      }
      const pDomThresh =
        p.dominionTriggerThreshold ??
        (effDomPct !== undefined ? Math.max(pCap * (effDomPct / 100), dominionTriggerFloor ?? 0) : undefined);
      if (pDomThresh !== undefined && p.excessAvailability < pDomThresh - moneyTol) {
        hasDominionOrFccrBreach = true;
        const dRefs = [p.refs?.excessAvailability, p.refs?.dominionTriggerThreshold].filter(
          (x): x is AblCellRef => x !== undefined,
        );
        pushCheck({
          kind: "ABL_AVAILABILITY_DOMINION",
          sheetName: dRefs[0]?.sheet ?? primarySheet.sheetName,
          category: "Monthly BBC Schedule",
          title: `BBC ${p.periodLabel}: Historical Cash Dominion Breach`,
          expectedValue: pDomThresh,
          actualValue: p.excessAvailability,
          variance: p.excessAvailability - pDomThresh,
          unit: "MONEY",
          status: "FAIL",
          detail: `${p.periodLabel} Excess Availability (${formatAblMoney(p.excessAvailability, currency)}) fell below Cash Dominion Trigger (${formatAblMoney(pDomThresh, currency)}).`,
          refs: dRefs,
        });
      }
    }
  }

  // If anchor fields were present but no formula checks fired, emit standalone recognition check so valid partial BBCs don't return empty
  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        grossAr,
        eligibleAr,
        grossInventory,
        eligibleInventory,
        grossBorrowingBase,
        netBorrowingBase,
        totalCommitment,
        effectiveLineCap: capForAvail,
        totalUtilization: effUtilization,
        excessAvailability: effExcessAvail,
        ablScore: 0,
        ablGrade: "F",
      },
      periodSchedule: mergedSchedule,
      checks: [],
      warnings: [
        "Detected isolated ABL labels without sufficient reconcilable Borrowing Base pairs (e.g. Gross/Eligible AR, Inventory NOLV, Reserves, Line Cap, or Excess Availability).",
      ],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: AblAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT131-20: Cap score & grade on severe structural breaches (Overadvance -> max 40 / F; Dominion or Springing FCCR EOD -> max 55 / F)!
  let rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 18 - warningCount * 6)));
  if (hasOveradvanceBreach) rawScore = Math.min(rawScore, 40);
  else if (hasDominionOrFccrBreach) rawScore = Math.min(rawScore, 55);
  const ablGrade: AblMetrics["ablGrade"] =
    failCount === 0 && rawScore >= 97
      ? "A+"
      : rawScore >= 90
        ? "A"
        : rawScore >= 80
          ? "B"
          : rawScore >= 70
            ? "C"
            : rawScore >= 60
              ? "D"
              : "F";

  const effAvailPctFinal =
    excessAvailabilityPct ??
    (effExcessAvail !== undefined && capForAvail !== undefined && capForAvail > 0
      ? (effExcessAvail / capForAvail) * 100
      : undefined);

  const effUtilPctFinal =
    utilizationPct ??
    (effUtilization !== undefined && capForAvail !== undefined && capForAvail > 0
      ? (effUtilization / capForAvail) * 100
      : undefined);

  return {
    version: CROSSFOOT_VERSION,
    evaluatedAtIso,
    sourceName,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      grossAr,
      ineligiblePastDueAr: ineligPastDue,
      ineligibleCrossAgingAr: ineligCross,
      ineligibleConcentrationAr: ineligConc,
      ineligibleForeignAr: ineligForeign,
      ineligibleContraAr: ineligContra,
      ineligibleOtherAr: ineligOtherAr,
      totalIneligibleAr: effIneligAr,
      eligibleAr,
      arEligibilityPct:
        arEligibilityPct ??
        (grossAr !== undefined && grossAr > 0 && eligibleAr !== undefined ? (eligibleAr / grossAr) * 100 : undefined),
      arAdvanceRatePct,
      arSublimit,
      arAvailability,
      grossInventory,
      ineligibleWipInv: ineligWip,
      ineligibleObsoleteInv: ineligObs,
      ineligibleInTransitInv: ineligTransit,
      ineligibleOtherInv: ineligOtherInv,
      totalIneligibleInventory: effIneligInv,
      eligibleInventory,
      invEligibilityPct:
        invEligibilityPct ??
        (grossInventory !== undefined && grossInventory > 0 && eligibleInventory !== undefined
          ? (eligibleInventory / grossInventory) * 100
          : undefined),
      invCostAdvanceRatePct,
      invNolvPct,
      invNolvAdvanceFactorPct: nolvFactor,
      invEffectiveAdvanceRatePct: invEffectiveAdvanceRatePct ?? computedInvEffRate,
      invSublimit,
      inventoryAvailability,
      otherCollateralAvailability,
      grossBorrowingBase,
      rentReserve,
      dilutionReserve,
      bankProductReserve,
      otherReserves,
      totalReserves: effReserves > 0 || totalReserves !== undefined ? effReserves : undefined,
      netBorrowingBase,
      totalCommitment,
      effectiveLineCap: capForAvail,
      revolverOutstandings,
      lettersOfCredit,
      swinglineLoans,
      totalUtilization: effUtilization,
      utilizationPct: effUtilPctFinal,
      excessAvailability: effExcessAvail,
      excessAvailabilityPct: effAvailPctFinal,
      dominionTriggerPct: effDomPct,
      dominionTriggerFloor,
      dominionTriggerThreshold: effDomThreshold,
      dominionCushion: dominionCushion ?? computedDomCushion,
      fccrTriggerPct,
      fccrTriggerFloor,
      fccrTriggerThreshold: effFccrThreshold,
      reportedFccr,
      minFccrCovenant,
      grossBillings,
      creditMemosReturns,
      dilutionRatePct: effDilutionPct,
      ablScore: rawScore,
      ablGrade,
    },
    periodSchedule: mergedSchedule,
    checks,
    warnings,
  };
}

export function renderAblBorrowingBaseMarkdown(
  report: AblAuditReport,
  engagement?: EngagementMetadata,
): string {
  const escMd = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/\|/g, "\\|")
      .replace(/[<>`]/g, (ch) => (ch === "<" ? "&lt;" : ch === ">" ? "&gt;" : "\\`"))
      .replace(/\[/g, "\\[")
      .replace(/\]/g, "\\]")
      .replace(/\r?\n/g, " ")
      .trim();

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatAblMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtR = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional ABL Borrowing Base Certificate (BBC) Audit Memo`,
    ``,
    `- **Engine Version:** Crossfoot v${escMd(report.version)}`,
    `- **Source Model:** ${escMd(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **Borrower / Client:** ${escMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **BBC As-Of Period:** ${escMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMd(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.ablScore}/100 (${m.ablGrade})** (${report.passCount} PASS · ${report.warningCount} WATCH · ${report.failCount} FAIL)`,
    `- **Currency:** ${escMd(ccy)}`,
    ``,
    `## Key ABL Borrowing Base & Liquidity Metrics`,
    `| Metric | Value |`,
    `|---|---|`,
    `| Gross AR / Eligible AR | ${fmtM(m.grossAr)} / ${fmtM(m.eligibleAr)} (${fmtP(m.arEligibilityPct)}) |`,
    `| AR Advance Rate / AR Availability | ${fmtP(m.arAdvanceRatePct)} / ${fmtM(m.arAvailability)} |`,
    `| Gross Inventory / Eligible Inventory | ${fmtM(m.grossInventory)} / ${fmtM(m.eligibleInventory)} (${fmtP(m.invEligibilityPct)}) |`,
    `| Inventory Dual-Cap (Cost / NOLV Eff.) / Availability | ${fmtP(m.invCostAdvanceRatePct)} / ${fmtP(m.invEffectiveAdvanceRatePct)} / ${fmtM(m.inventoryAvailability)} |`,
    `| Gross Borrowing Base / Total Reserves / Net BB | ${fmtM(m.grossBorrowingBase)} / ${fmtM(m.totalReserves)} / ${fmtM(m.netBorrowingBase)} |`,
    `| Total Commitment / Effective Line Cap | ${fmtM(m.totalCommitment)} / ${fmtM(m.effectiveLineCap)} |`,
    `| Total Utilization / Excess Availability | ${fmtM(m.totalUtilization)} (${fmtP(m.utilizationPct)}) / ${fmtM(m.excessAvailability)} (${fmtP(m.excessAvailabilityPct)}) |`,
    `| Springing Cash Dominion Trigger / Cushion | ${fmtM(m.dominionTriggerThreshold)} / ${fmtM(m.dominionCushion)} |`,
    `| Fixed Charge Coverage (FCCR) / AR Dilution | ${fmtR(m.reportedFccr)} / ${fmtP(m.dilutionRatePct)} |`,
    ``,
    `## Audit Verification Schedule`,
    `| ID | Category | Proof | Expected | Actual | Status | Detail |`,
    `|---|---|---|---|---|---|---|`,
  ];

  const fmtCell = (v: number | undefined, unit: AblAuditCheck["unit"]) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    return formatAblMoney(v, ccy);
  };

  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${fmtCell(c.expectedValue, c.unit)} | ${fmtCell(c.actualValue, c.unit)} | ${c.status} | ${escMd(c.detail)} |`,
    );
  }

  if (report.periodSchedule.length > 0) {
    lines.push(``, `## Multi-Period Monthly BBC Roll-Forward`, `| Period | Eligible AR | Eligible Inv | Net Borrowing Base | Line Cap | Utilization | Excess Availability |`, `|---|---|---|---|---|---|---|`);
    for (const p of report.periodSchedule) {
      lines.push(
        `| ${escMd(p.periodLabel)} | ${fmtM(p.eligibleAr)} | ${fmtM(p.eligibleInventory)} | ${fmtM(p.netBorrowingBase)} | ${fmtM(p.effectiveLineCap)} | ${fmtM(p.totalUtilization)} | ${fmtM(p.excessAvailability)} |`,
      );
    }
  }

  // RT131-19: Surface report.warnings explicitly in Markdown memo!
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings / Scope Notes`);
    for (const w of report.warnings) {
      lines.push(`- ${escMd(w)}`);
    }
  }

  return lines.join("\n");
}
