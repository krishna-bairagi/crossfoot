// Crossfoot HISTORIC v17.2.0 — Enterprise Platform Super-Engine #50 (50th SUPER-ENGINE!!):
// Institutional Whole-Business Securitization (WBS) Franchise & Brand Royalty Financing Engine
// (QSR, Fitness, Auto Services & Hospitality Master Issuer SPVs:
// Systemwide Sales = Units × AUV, Franchise Royalty Revenue = Systemwide Sales × Effective Royalty %,
// Securitized Net Cash Flow [SNCF] Waterfall, P&I DSCR & IO DSCR Proofs,
// 4-Tier Indenture Triggers [Cash-Trap 50%/100%, Rapid Amortization Event, Manager Termination],
// Senior WBS Leverage [Debt/SNCF], ARD Maturity Wall, 3-Month Interest Reserve Account [IRA],
// SSS Growth, Franchised Mix %, Top Franchisee Concentration & Multi-Series VFN/Class A-2 Tranche Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type FranchiseWbsCheckStatus = "PASS" | "WARN" | "FAIL";

export type FranchiseWbsCheckKind =
  | "WBS_SYSTEM_ROYALTY"
  | "WBS_SNCF_TRIGGERS"
  | "WBS_LEVERAGE_RESERVE"
  | "WBS_TRANCHE_SCHEDULE"
  | "WBS_FORMULA_INTEGRITY";

export interface FranchiseWbsCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface FranchiseWbsCheck {
  id: string;
  kind: FranchiseWbsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "COUNT";
  currency?: string;
  status: FranchiseWbsCheckStatus;
  detail: string;
  refs: FranchiseWbsCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface FranchiseWbsTrancheRow {
  trancheName: string;
  row: number;
  tableIdx: number;
  trancheClass?: string;
  parOutstanding?: number;
  couponPct?: number;
  annualInterest?: number;
  scheduledAmort?: number;
  ardYear?: number;
  refs: {
    parOutstanding?: FranchiseWbsCellRef;
    couponPct?: FranchiseWbsCellRef;
    annualInterest?: FranchiseWbsCellRef;
    scheduledAmort?: FranchiseWbsCellRef;
    ardYear?: FranchiseWbsCellRef;
  };
}

export interface FranchiseWbsMetrics {
  currency: string;
  totalUnits?: number;
  franchisedUnits?: number;
  franchisedMixPct?: number;
  avgUnitVolume?: number;
  systemwideSales?: number;
  sameStoreSalesPct?: number;
  effectiveRoyaltyRatePct?: number;
  franchiseRoyaltyRevenue?: number;
  supplyChainAndOtherMargin?: number;
  companyStoreEbitda?: number;
  managerGnaExpenses?: number;
  securitizedNetCashFlow?: number;
  annualInterestExpense?: number;
  scheduledAmortization?: number;
  totalPiDebtService?: number;
  piDscr?: number;
  ioDscr?: number;
  totalWbsNotesPar?: number;
  seniorWbsLeverage?: number;
  yearsToArd?: number;
  interestReserveRequired?: number;
  interestReserveFunded?: number;
  topFranchiseeConcentrationPct?: number;
  trancheCount: number;
  scheduleTotalPar?: number;
  scheduleTotalInterest?: number;
  scheduleTotalAmort?: number;
  scheduleTotalPi?: number;
  wbsScore: number;
  wbsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface FranchiseWbsReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: FranchiseWbsMetrics;
  checks: FranchiseWbsCheck[];
  tranches: FranchiseWbsTrancheRow[];
  warnings: string[];
}

export interface FranchiseWbsOptions {
  /** Cash-Trapping Event P&I DSCR trigger (default 1.75x for 50% trap). */
  cashTrapDscr?: number;
  /** Rapid Amortization Event (RAE) P&I DSCR trigger (default 1.20x). */
  rapidAmortDscr?: number;
  /** Manager Termination P&I DSCR trigger (default 1.10x). */
  managerTermDscr?: number;
  /** Maximum Senior WBS Leverage Debt/SNCF (default 6.50x). */
  maxSeniorLeverage?: number;
  /** Minimum Franchised Unit Mix % (default 80%). */
  minFranchisedMixPct?: number;
  /** Maximum Top Franchisee Concentration % (default 15%). */
  maxTopFranchiseePct?: number;
  /** Explicit absolute dollar materiality tolerance. */
  materiality?: number;
  /** Optional ISO-4217 currency override. */
  currency?: string;
}

const ISO_CCY_PREFIX: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CAD: "C$",
  AUD: "A$",
  CHF: "CHF ",
  CNY: "CN¥",
  INR: "₹",
  SGD: "S$",
  HKD: "HK$",
};

export function formatFranchiseWbsMoney(v: number | undefined, currency = "USD"): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const prefix = ISO_CCY_PREFIX[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  if (abs >= 1e9) return `${sign}${prefix}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${prefix}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${prefix}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${prefix}${abs.toFixed(2)}`;
}
const fmtMoney = formatFranchiseWbsMoney;

function fmtPct(v: number | undefined, dp = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dp)}%`;
}

function fmtMult(v: number | undefined, dp = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dp)}x`;
}

function colToLetter(col: number): string {
  let s = "";
  let c = col;
  while (c > 0) {
    const rem = (c - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s || "A";
}

function parseNumLoose(raw: unknown): number | undefined {
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : undefined;
  if (typeof raw !== "string") return undefined;
  const s = raw.trim();
  if (!s || /^[-—–]+$/.test(s) || /^n\/?a$/i.test(s)) return undefined;
  const bpsM = s.match(/^\(?([-+]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps?\)?$/i);
  if (bpsM) {
    const neg = s.startsWith("(") && s.endsWith(")");
    const n = Number(bpsM[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? (neg ? -n : n) / 100 : undefined;
  }
  const negParen = s.startsWith("(") && s.endsWith(")");
  let clean = negParen ? s.slice(1, -1).trim() : s;
  let unitMul = 1;
  if (/[bB](?:n)?$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e9;
    clean = clean.replace(/[bB](?:n)?$/, "").trim();
  } else if (/[mM](?:m)?$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e6;
    clean = clean.replace(/[mM](?:m)?$/, "").trim();
  } else if (/[kK]$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e3;
    clean = clean.replace(/[kK]$/, "").trim();
  }
  clean = clean
    .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|INR|SGD|HKD)\s*/i, "")
    .replace(/^[CAS]?[$€£¥₹]\s*/, "")
    .replace(/[xX×%]$/, "")
    .replace(/\s*(?:yrs?|years?|stores?|units?|locations?)$/i, "")
    .replace(/,/g, "")
    .trim();
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(clean)) return undefined;
  const val = Number(clean);
  if (!Number.isFinite(val)) return undefined;
  const signed = negParen && val > 0 ? -val : val;
  return signed * unitMul;
}

function getCellNum(cell: XlsxCellModel | undefined): number | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)) {
    return cell.evaluatedValue;
  }
  if (cell.cachedValue !== undefined && typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)) {
    return cell.cachedValue;
  }
  const strCandidate =
    typeof cell.evaluatedValue === "string"
      ? cell.evaluatedValue
      : typeof cell.cachedValue === "string"
        ? cell.cachedValue
        : undefined;
  return strCandidate !== undefined ? parseNumLoose(strCandidate) : undefined;
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

function isErrorCell(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.staleCheckStatus === "EVAL_ERROR") return true;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" && /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/.test(v.trim());
}

function isLabelString(s: string): boolean {
  const t = s.trim();
  if (!t || t.length < 2) return false;
  if (!/[A-Za-z]/.test(t)) return false;
  if (/^[-+]?[\d,.\s$€£¥₹%xX×]+$/.test(t)) return false;
  if (/^\d{4}(?:-\d{2}-\d{2})?$/.test(t)) return false;
  return true;
}

function detectLabelScale(label: string): number | undefined {
  const l = label.toLowerCase();
  const ccyPat = "(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)";
  if (new RegExp(`\\(\\s*(?:${ccyPat})?\\s*(?:in\\s+)?(?:bn|b|billions?)\\s*\\)|\\b(?:${ccyPat})\\s+(?:bn|b)\\b|\\bin\\s+billions?\\b`, "i").test(l)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${ccyPat})?\\s*(?:in\\s+)?(?:mm|m|millions?)\\s*\\)|\\b(?:${ccyPat})\\s+(?:mm|m)\\b|\\bin\\s+millions?\\b`, "i").test(l)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${ccyPat})?\\s*(?:in\\s+)?(?:k|000s?|thousands?)\\s*\\)|\\b(?:${ccyPat})\\s+(?:k|000s?)\\b|\\bin\\s+thousands?\\b`, "i").test(l)) return 1e3;
  return undefined;
}

function detectCurrency(text: string): string | undefined {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bCNY\b|CN¥/.test(text)) return "CNY";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bSGD\b|S\$/.test(text)) return "SGD";
  if (/\bHKD\b|HK\$/.test(text)) return "HKD";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return undefined;
}

// RT162-02: Scan individual title/header cells in rows 1..3 separately so detectScaleBanner's 96-char cap NEVER suppresses sheet-level ($M) banners!
function detectSheetScale(sheet: XlsxSheetModel): { scale: number; currency?: string } {
  const candidates: string[] = [sheet.name];
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 3) {
      const t = getCellText(cell);
      if (t) candidates.push(t);
    }
  }
  let scale = 1;
  let currency: string | undefined;
  for (const text of candidates) {
    if (!currency) currency = detectCurrency(text);
    if (scale === 1) {
      const sb = detectScaleBanner(text);
      if (sb > 1n) {
        scale = Number(sb);
      } else {
        const ls = detectLabelScale(text);
        if (ls && ls > 1) scale = ls;
      }
    }
  }
  return { scale: Number.isFinite(scale) && scale > 0 ? scale : 1, currency };
}

function effectiveMoneyScale(cell: XlsxCellModel | undefined, colScale: number): number {
  if (!cell) return colScale;
  if (cell.inlineSuffixScaled) return 1;
  const rawStr =
    typeof cell.evaluatedValue === "string"
      ? cell.evaluatedValue
      : typeof cell.cachedValue === "string"
        ? cell.cachedValue
        : undefined;
  if (
    rawStr !== undefined &&
    /(?:\d\s*[bBmMkK](?:n|m)?)\s*\)?$/.test(rawStr.trim()) &&
    !/[eE][+-]?\d+$/.test(rawStr.trim())
  ) {
    return 1;
  }
  return colScale;
}

function normalizePercentScalar(val: number, cell: XlsxCellModel | undefined, rawText: string, maxThreshold = 1): number {
  if (cell?.isBpsFmt) return val / 100;
  if (cell?.isPercentFmt) return val * 100;
  if (/%/.test(rawText)) return val;
  if (Math.abs(val) > 0 && Math.abs(val) <= maxThreshold && maxThreshold <= 1 && !/\bbps\b/i.test(rawText)) {
    return val * 100;
  }
  return val;
}

interface ExtractedField {
  value: number;
  ref: FranchiseWbsCellRef;
  sheetName: string;
}

// Strict domain rejection for unrelated models (including Media IP WBS, Muni Rev Bonds, Auto ABS, PoR, Corp IG, REIT, Hospital, SaaS, LBO!)
const REJECT_DOMAIN_RE =
  /(?:music\s+catalog|film\s+library|sports\s+media\s+rights|nps\s+decay|net\s+publisher\s+share|streaming\s+mix|master\s+recording|net\s+pledged\s+revenues?|additional\s+bonds\s+test|master\s+bond\s+resolution|tax[\s-]?exempt\s+revenue\s+bond|stablecoin|proof[\s_-]?of[\s_-]?reserves|merkle[\s_-]?tree|circulating\s+tokens?|auto\s+abs|equipment\s+abs|consumer\s+credit\s+abs|hard\s+credit\s+enhancement|cumulative\s+net\s+loss|60\+?\s*day\s+delinquency|saas\s+arr|net\s+dollar\s+retention|basel\s+iii|cet1\s+ratio|gpu\s+spv|h100|b200|tax[\s-]?equity\s+flip|hlbv\b|pharma\s+royalty|rnpv\b|hospital\s+(?:balance\s+sheet|health\s+system)|patient\s+service\s+revenue|\breit\b|\bffo\b|\baffo\b|general\s+obligation|\bgo\s+bonds?\b|sovereign\s+external\s+debt|imf\s+r[\s-]?g)/i;

// RT162-08: Genuine Franchise Whole-Business Securitization (WBS) anchors (require securitization/WBS terms — NEVER plain QSR 10-K, SNCF rail, or ARD logistics!)
const FRANCHISE_WBS_ANCHOR_RE =
  /(?:whole[\s-]?business\s+securitization|franchise\s+wbs|securitized\s+net\s+cash\s+flow|anticipated\s+repayment\s+date|rapid\s+amortization\s+event|wbs\s+master\s+(?:issuer|trust)|master\s+issuer\s+(?:wbs|llc|securit)|brand\s+royalty\s+securitization|wbs\s+notes?\s+(?:par|principal)|wbs\s+tranche|class\s+a-?1\s+vfn|class\s+a-?2\s+(?:senior|notes?)|senior\s+wbs\s+leverage|debt\s*\/\s*sncf)/i;

const WBS_SHEET_PRIORITY_RE =
  /(?:^|[\s_-])(?:wbs|franchise|securitiz|sncf|royalty|master[\s_-]?issuer|tranche|notes|waterfall|brand)(?=$|[\s_-])/i;

// RT162-14: Shared tranche table header detector + expanded summary metric hint regex!
function isTrancheTableHeaderRow(joinedRow: string): boolean {
  return (
    /\b(?:tranche|note\s+series|wbs\s+series|series\s*\/\s*class|series\s+name|class\s+name|series)\b/i.test(joinedRow) &&
    /\b(?:par(?:\s+outstanding)?|principal(?:\s+outstanding)?|balance(?:\s+outstanding)?|coupon|annual\s+interest|scheduled\s+amort|ard(?:\s+year)?)\b/i.test(joinedRow)
  );
}

const SUMMARY_METRIC_HINT_RE =
  /\b(?:total\s+(?:system\s+)?(?:units|stores)|franchised\s+(?:units|stores|mix)|average\s+unit\s+volume|\bauv\b|systemwide\s+sales|same[\s-]?store\s+sales|effective\s+royalty|franchise\s+royalty|supply[\s-]?chain|company[\s-]?owned\s+store|manager\s+g\s*&\s*a|securitized\s+net\s+cash\s+flow|\bsncf\b|annual\s+(?:senior\s+)?(?:wbs\s+)?interest|interest\s+expense|scheduled\s+(?:principal\s+)?amort|total\s+(?:annual\s+)?p\s*&\s*i|debt\s+service|p\s*&\s*i\s+dscr|io\s+dscr|total\s+wbs\s+notes|senior\s+wbs\s+leverage|debt\s*\/\s*sncf|years?\s+to\s+ard|interest\s+reserve|top\s+franchisee)\b/i;

function extractSummaryFromSheet(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  fields: Record<string, ExtractedField>,
  detectedCurrencyRef: { currency?: string },
): void {
  const { scale: sheetScale, currency: sheetCcy } = detectSheetScale(sheet);
  if (sheetCcy && !detectedCurrencyRef.currency) detectedCurrencyRef.currency = sheetCcy;

  const rowsMap = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    let arr = rowsMap.get(cell.row);
    if (!arr) {
      arr = [];
      rowsMap.set(cell.row, arr);
    }
    arr.push(cell);
  }
  const sortedRows = Array.from(rowsMap.keys()).sort((a, b) => a - b);

  let inTrancheTable = false;
  let trancheColIdx = 1;
  let prevTrancheRow = -1;
  for (const r of sortedRows) {
    const cells = rowsMap.get(r)!.sort((a, b) => a.col - b.col);
    const joinedRow = cells.map((c) => getCellText(c)).join(" | ");
    if (isTrancheTableHeaderRow(joinedRow)) {
      inTrancheTable = true;
      prevTrancheRow = r;
      const tc = cells.find((c) => /\b(?:tranche|note\s+series|wbs\s+series|series|class)\b/i.test(getCellText(c)));
      trancheColIdx = tc?.col ?? cells[0]?.col ?? 1;
      continue;
    }
    if (inTrancheTable) {
      const firstCell = cells.find((c) => c.col === trancheColIdx) ?? cells[0];
      const firstTxt = getCellText(firstCell);
      if (cells.length === 0 || /^(?:total|grand\s+total|all\s+tranches|combined\s+total)\b/i.test(firstTxt)) {
        inTrancheTable = false;
        continue;
      }
      const hasRowGap = prevTrancheRow >= 0 && r > prevTrancheRow + 1;
      const looksLikeSummary = cells.length <= 2 && SUMMARY_METRIC_HINT_RE.test(firstTxt);
      if (hasRowGap || looksLikeSummary) {
        inTrancheTable = false;
      } else {
        prevTrancheRow = r;
        continue;
      }
    }

    let labelCell: XlsxCellModel | undefined;
    for (const c of cells) {
      if (isLabelString(getCellText(c))) {
        labelCell = c;
        break;
      }
    }
    if (!labelCell) continue;
    const label = getCellText(labelCell);

    let valCell: XlsxCellModel | undefined;
    let rawNum: number | undefined;
    for (let i = cells.length - 1; i >= 0; i--) {
      const c = cells[i]!;
      if (c.col <= labelCell.col) break;
      const n = getCellNum(c);
      if (n !== undefined) {
        valCell = c;
        rawNum = n;
        break;
      }
    }
    if (!valCell || rawNum === undefined) continue;

    const rawText = getCellText(valCell);
    const labelScale = detectLabelScale(label);
    const moneyScale = labelScale ?? sheetScale;
    const rowCcy = detectCurrency(label) ?? detectCurrency(rawText);
    if (rowCcy && !detectedCurrencyRef.currency) detectedCurrencyRef.currency = rowCcy;
    const effScale = effectiveMoneyScale(valCell, moneyScale);

    const ref: FranchiseWbsCellRef = {
      sheet: sheet.name,
      address: `${colToLetter(valCell.col)}${valCell.row}`,
      label,
      sourceKind,
    };
    const setField = (key: string, value: number) => {
      if (fields[key] === undefined) {
        fields[key] = { value, ref, sheetName: sheet.name };
      }
    };

    const l = label.toLowerCase();
    if (/\b(?:closing\s+date|issue\s+date|ard\s+date|maturity\s+date|fiscal\s+year\s+end)\b/i.test(l)) continue;

    // 1. Franchised Mix (%) — match before unit counts
    if (/\b(?:franchised\s+(?:unit\s+|store\s+)?mix|%\s*franchised|franchised\s+share)\b/i.test(l)) {
      setField("franchisedMixPct", normalizePercentScalar(rawNum, valCell, rawText, 1.0));
      continue;
    }

    // 2. Franchised Units / Stores — RT162-09: Honor explicit labelScale like (000s)!
    if (/\b(?:franchised\s+(?:units?|stores?|restaurants?|locations?))\b/i.test(l) && !/%|mix|share|growth|sales/i.test(l)) {
      const unitScale = labelScale !== undefined ? effectiveMoneyScale(valCell, labelScale) : 1;
      setField("franchisedUnits", rawNum * unitScale);
      continue;
    }

    // 3. Total System Units / Stores — RT162-09: Honor explicit labelScale like (000s)!
    if (/\b(?:total\s+(?:system(?:wide)?\s+)?(?:units?|stores?|restaurants?|locations?)|system\s+(?:unit|store)\s+count)\b/i.test(l) && !/%|mix|share|growth|sales|auv/i.test(l)) {
      const unitScale = labelScale !== undefined ? effectiveMoneyScale(valCell, labelScale) : 1;
      setField("totalUnits", rawNum * unitScale);
      continue;
    }

    // 4. Average Unit Volume (AUV) — RT162-09: Inherit sheetScale when label lacks explicit ($) and value is compact ($M/$K scale)!
    if (/\b(?:average\s+unit\s+volume|\bauv\b|avg\.?\s+unit\s+volume)\b/i.test(l) && !/%|growth|change/i.test(l)) {
      const hasExactDollarTag = /\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*\)/i.test(l);
      let auvBaseScale = 1;
      if (labelScale !== undefined) {
        auvBaseScale = labelScale;
      } else if (!hasExactDollarTag && sheetScale > 1) {
        if ((sheetScale >= 1e6 && Math.abs(rawNum) < 100) || (sheetScale === 1e3 && Math.abs(rawNum) < 25_000)) {
          auvBaseScale = sheetScale;
        }
      }
      setField("avgUnitVolume", rawNum * effectiveMoneyScale(valCell, auvBaseScale));
      continue;
    }

    // 5. Same-Store Sales (SSS) Growth (%) — RT162-12: Only 100x-scale when cell.isPercentFmt is true (never inflate -0.5% to -50%!)
    if (/\b(?:same[\s-]?store\s+sales(?:\s+growth)?|\bsss\b(?:\s+growth)?|comp(?:arable)?\s+store\s+sales(?:\s+growth)?)\b/i.test(l)) {
      const sssVal = valCell.isBpsFmt ? rawNum / 100 : valCell.isPercentFmt ? rawNum * 100 : rawNum;
      setField("sameStoreSalesPct", sssVal);
      continue;
    }

    // 6. Systemwide Sales
    if (/\b(?:(?:total\s+)?system[\s-]?wide\s+sales|global\s+systemwide\s+sales)\b/i.test(l) && !/%|growth|change|ratio|rate/i.test(l)) {
      setField("systemwideSales", rawNum * effScale);
      continue;
    }

    // 7. Effective Franchise Royalty Rate (%)
    if (/\b(?:effective\s+(?:franchise\s+)?royalty\s+rate|weighted\s+avg\.?\s+royalty\s+rate|franchise\s+royalty\s+rate)\b/i.test(l)) {
      setField("effectiveRoyaltyRatePct", normalizePercentScalar(rawNum, valCell, rawText, 0.3));
      continue;
    }

    // 8. Franchise Royalty Revenue
    if (/\b(?:(?:total\s+)?franchise\s+royalty\s+(?:revenue|revenues|fees?|income)|continuing\s+royalty\s+revenue)\b/i.test(l) && !/%|rate|ratio|growth/i.test(l)) {
      setField("franchiseRoyaltyRevenue", rawNum * effScale);
      continue;
    }

    // 9. Supply-Chain / Ad-Fund / Licensing Margin
    if (/\b(?:supply[\s-]?chain(?:\s*(?:&|and)\s*(?:other|ad[\s-]?fund|licensing))?\s+(?:margin|ebitda|net\s+income|profit)|ad[\s-]?fund\s*(?:&|and)\s*supply[\s-]?chain|other\s+securitized\s+(?:margin|fees?|income))\b/i.test(l) && !/%|ratio/i.test(l)) {
      setField("supplyChainAndOtherMargin", rawNum * effScale);
      continue;
    }

    // 10. Company-Owned Store EBITDA / Contribution
    if (/\b(?:company[\s-]?owned\s+(?:store|restaurant|unit)\s+(?:ebitda|profit|contribution|margin))\b/i.test(l) && !/%|ratio/i.test(l)) {
      setField("companyStoreEbitda", rawNum * effScale);
      continue;
    }

    // 11. Manager / Franchisor G&A Expenses (preserve sign for non-negativity gate!)
    if (/\b(?:(?:franchisor|manager|management|securitized)\s+(?:g\s*&\s*a|management\s+fee|operating)\s*(?:expenses?|fees?|costs?)?|management\s+fee\s+expense)\b/i.test(l) && !/%|ratio/i.test(l)) {
      setField("managerGnaExpenses", rawNum * effScale);
      continue;
    }

    // 12. Securitized Net Cash Flow (SNCF)
    if (/\b(?:securitized\s+net\s+cash\s+flow|\bsncf\b|net\s+securitized\s+cash\s+flow)\b/i.test(l) && !/%|ratio|dscr|leverage|debt\s*\/|margin/i.test(l)) {
      setField("securitizedNetCashFlow", rawNum * effScale);
      continue;
    }

    // 13. P&I DSCR (match before Debt Service)
    if (/\b(?:p\s*&\s*i\s+(?:dscr|debt\s+service\s+coverage)|principal\s*(?:&|and)\s*interest\s+dscr|quarterly\s+p\s*&\s*i\s+dscr)\b/i.test(l) && !/\b(?:trigger|threshold|minimum|covenant|trap|rapid)\b/i.test(l)) {
      setField("piDscr", rawNum);
      continue;
    }

    // 14. IO DSCR (Interest-Only DSCR)
    if (/\b(?:i\s*\/?\s*o\s+(?:dscr|debt\s+service\s+coverage)|interest[\s-]?only\s+(?:dscr|coverage))\b/i.test(l) && !/\b(?:trigger|threshold|minimum|covenant)\b/i.test(l)) {
      setField("ioDscr", rawNum);
      continue;
    }

    // 15. Interest Reserve Account Required / Funded (match before Interest Expense)
    if (/\b(?:(?:interest\s+reserve(?:\s+account)?|\bira\b)\s+(?:requirement|required|minimum)|required\s+interest\s+reserve)\b/i.test(l) && !/%|funded|actual/i.test(l)) {
      setField("interestReserveRequired", rawNum * effScale);
      continue;
    }
    if (/\b(?:(?:interest\s+reserve(?:\s+account)?|\bira\b)\s+(?:funded|actual|balance|cash)|funded\s+interest\s+reserve)\b/i.test(l) && !/%|required|requirement/i.test(l)) {
      setField("interestReserveFunded", rawNum * effScale);
      continue;
    }

    // 16. Annual Senior Interest Expense (RT162-08: require WBS/Securitized/Senior/Annual prefix so generic corporate "Interest Expense" does not trigger WBS alone!)
    if (/\b(?:(?:annual\s+)?(?:senior\s+)?wbs\s+interest(?:\s+expense)?|annual\s+(?:senior\s+)?interest\s+expense|securitized\s+interest\s+expense)\b/i.test(l) && !/%|rate|reserve|ira|dscr|coverage/i.test(l)) {
      setField("annualInterestExpense", rawNum * effScale);
      continue;
    }

    // 17. Scheduled Principal Amortization
    if (/\b(?:scheduled\s+(?:principal\s+)?amortization|annual\s+scheduled\s+amort(?:ization)?|wbs\s+scheduled\s+amortization)\b/i.test(l) && !/%|rate|rapid/i.test(l)) {
      setField("scheduledAmortization", rawNum * effScale);
      continue;
    }

    // 18. Total Annual P&I Debt Service
    if (/\b(?:total\s+(?:annual\s+)?p\s*&\s*i\s+(?:debt\s+service|ds)|annual\s+p\s*&\s*i\s+(?:debt\s+service|ds)|total\s+wbs\s+debt\s+service)\b/i.test(l) && !/%|dscr|coverage|ratio/i.test(l)) {
      setField("totalPiDebtService", rawNum * effScale);
      continue;
    }

    // 19. Senior WBS Leverage (Debt / SNCF)
    if (/\b(?:(?:senior\s+)?wbs\s+leverage|debt\s*\/\s*sncf|senior\s+debt\s+to\s+sncf|securitized\s+leverage)\b/i.test(l) && !/\b(?:max|cap|limit|covenant)\b/i.test(l)) {
      setField("seniorWbsLeverage", rawNum);
      continue;
    }

    // 20. Total WBS Notes Par Outstanding
    if (/\b(?:total\s+(?:wbs|securitized)\s+(?:notes?|debt)(?:\s+(?:par|principal))?(?:\s+outstanding)?|wbs\s+notes?\s+principal\s+outstanding)\b/i.test(l) && !/%|leverage|ratio/i.test(l)) {
      setField("totalWbsNotesPar", rawNum * effScale);
      continue;
    }

    // 21. Remaining Years to ARD (Anticipated Repayment Date)
    if (/\b(?:(?:remaining\s+)?years?\s+to\s+(?:nearest\s+)?ard|time\s+to\s+ard|ard\s+remaining\s+(?:term|years?))\b/i.test(l)) {
      setField("yearsToArd", rawNum);
      continue;
    }

    // 22. Top Franchisee Concentration (%)
    if (/\b(?:top\s+(?:single\s+)?franchisee\s+concentration|largest\s+(?:master\s+)?franchisee\s+(?:share|concentration|%))\b/i.test(l)) {
      setField("topFranchiseeConcentrationPct", normalizePercentScalar(rawNum, valCell, rawText, 0.5));
      continue;
    }
  }
}

function extractTrancheScheduleFromSheet(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  outTranches: FranchiseWbsTrancheRow[],
  tableIdxRef: { idx: number },
  scheduleWarnings: string[],
): void {
  const { scale: sheetScale } = detectSheetScale(sheet);
  const rowsMap = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    let arr = rowsMap.get(cell.row);
    if (!arr) {
      arr = [];
      rowsMap.set(cell.row, arr);
    }
    arr.push(cell);
  }
  const sortedRows = Array.from(rowsMap.keys()).sort((a, b) => a - b);

  for (let i = 0; i < sortedRows.length; i++) {
    const r = sortedRows[i]!;
    const cells = rowsMap.get(r)!.sort((a, b) => a.col - b.col);
    let colName = -1;
    let colClass = -1;
    let colPar = -1;
    let colCoupon = -1;
    let colInt = -1;
    let colAmort = -1;
    let colArd = -1;
    let parScale = sheetScale;
    let intScale = sheetScale;
    let amortScale = sheetScale;

    for (const c of cells) {
      const t = getCellText(c).toLowerCase();
      if (colName < 0 && /\b(?:tranche|note\s+series|wbs\s+series|series\s*\/\s*class|series\s+name|series)\b/i.test(t)) colName = c.col;
      else if (colClass < 0 && /\b(?:class|priority|tier|facility\s+type|note\s+class)\b/i.test(t)) colClass = c.col;
      else if (
        colPar < 0 &&
        /\b(?:par(?:\s+outstanding)?|principal(?:\s+outstanding)?|balance(?:\s+outstanding)?)\b/i.test(t) &&
        !/\b(?:%|pct|percent|ratio|share|weight|reserve)\b/i.test(t) &&
        !t.includes("%")
      ) {
        colPar = c.col;
        parScale = detectLabelScale(t) ?? sheetScale;
      } else if (colCoupon < 0 && /\b(?:coupon|interest\s+rate|rate)\b/i.test(t) && !/royalty/i.test(t)) {
        colCoupon = c.col;
      } else if (
        colInt < 0 &&
        /\b(?:annual\s+interest|interest\s+expense|interest\s+payment)\b/i.test(t) &&
        !/\b(?:reserve|ira|rate|coverage|dscr|%)\b/i.test(t) &&
        !t.includes("%")
      ) {
        colInt = c.col;
        intScale = detectLabelScale(t) ?? sheetScale;
      } else if (
        colAmort < 0 &&
        /\b(?:scheduled\s+amort(?:ization)?|annual\s+amort(?:ization)?|amortization)\b/i.test(t) &&
        !/\b(?:rate|%|rapid)\b/i.test(t) &&
        !t.includes("%")
      ) {
        colAmort = c.col;
        amortScale = detectLabelScale(t) ?? sheetScale;
      } else if (colArd < 0 && /\b(?:ard(?:\s+year)?|anticipated\s+repayment(?:\s+year)?)\b/i.test(t)) {
        colArd = c.col;
      }
    }

    if (colName < 0 || (colPar < 0 && colInt < 0)) continue;

    const currentTableIdx = tableIdxRef.idx++;
    const rawRows: Array<{
      trancheName: string;
      row: number;
      trancheClass?: string;
      parCell?: XlsxCellModel;
      parRaw?: number;
      couponCell?: XlsxCellModel;
      couponRaw?: number;
      intCell?: XlsxCellModel;
      intRaw?: number;
      amortCell?: XlsxCellModel;
      amortRaw?: number;
      ardCell?: XlsxCellModel;
      ardRaw?: number;
    }> = [];

    let prevDataRow = r;
    for (let j = i + 1; j < sortedRows.length; j++) {
      const rr = sortedRows[j]!;
      if (rawRows.length > 0 && rr > prevDataRow + 1) break;
      const rCells = rowsMap.get(rr)!;
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rCells) byCol.set(c.col, c);

      const tName = getCellText(byCol.get(colName));
      if (!tName) {
        if (rawRows.length > 0) break;
        continue;
      }
      if (/^(?:total|grand\s+total|subtotal|all\s+tranches|combined\s+total)\b/i.test(tName)) {
        if (/^subtotal\b/i.test(tName)) {
          prevDataRow = rr;
          continue;
        }
        break;
      }
      if (rCells.length <= 2 && SUMMARY_METRIC_HINT_RE.test(tName)) break;

      const parCell = colPar >= 0 ? byCol.get(colPar) : undefined;
      const couponCell = colCoupon >= 0 ? byCol.get(colCoupon) : undefined;
      const intCell = colInt >= 0 ? byCol.get(colInt) : undefined;
      const amortCell = colAmort >= 0 ? byCol.get(colAmort) : undefined;
      const ardCell = colArd >= 0 ? byCol.get(colArd) : undefined;

      const parRaw = getCellNum(parCell);
      const couponRaw = getCellNum(couponCell);
      const intRaw = getCellNum(intCell);
      const amortRaw = getCellNum(amortCell);
      const ardRaw = getCellNum(ardCell);

      if (parRaw === undefined && intRaw === undefined && amortRaw === undefined && couponRaw === undefined) {
        prevDataRow = rr;
        continue;
      }

      prevDataRow = rr;
      rawRows.push({
        trancheName: tName,
        row: rr,
        trancheClass: colClass >= 0 ? getCellText(byCol.get(colClass)) || undefined : undefined,
        parCell,
        parRaw,
        couponCell,
        couponRaw,
        intCell,
        intRaw,
        amortCell,
        amortRaw,
        ardCell,
        ardRaw,
      });
    }

    if (rawRows.length === 0) continue;

    const couponNums = rawRows.filter((x) => x.couponRaw !== undefined && !x.couponCell?.isBpsFmt);
    const anyPercentFmt = couponNums.some((x) => x.couponCell?.isPercentFmt);
    const anyPercentSym = couponNums.some((x) => /%/.test(getCellText(x.couponCell)));
    const maxCouponAbs = couponNums.reduce((m, x) => Math.max(m, Math.abs(x.couponRaw!)), 0);
    const hasSmallDec = couponNums.some((x) => Math.abs(x.couponRaw!) > 0 && Math.abs(x.couponRaw!) <= 0.15 && !x.couponCell?.isPercentFmt);
    const hasPctPt = couponNums.some((x) => Math.abs(x.couponRaw!) >= 1.0 && !x.couponCell?.isPercentFmt);
    if (!anyPercentFmt && !anyPercentSym && hasSmallDec && hasPctPt) {
      scheduleWarnings.push(`Sheet "${sheet.name}" WBS tranche coupon column mixes decimal fractions with percentage points.`);
    }
    const couponIsDecimalFraction = !anyPercentSym && (anyPercentFmt || (maxCouponAbs > 0 && maxCouponAbs <= 0.15));

    for (const row of rawRows) {
      const mkRef = (cell: XlsxCellModel | undefined): FranchiseWbsCellRef | undefined =>
        cell ? { sheet: sheet.name, address: `${colToLetter(cell.col)}${cell.row}`, label: row.trancheName, sourceKind } : undefined;

      let couponPct: number | undefined;
      if (row.couponRaw !== undefined) {
        if (row.couponCell?.isBpsFmt) couponPct = row.couponRaw / 100;
        else if (row.couponCell?.isPercentFmt || couponIsDecimalFraction) couponPct = row.couponRaw * 100;
        else couponPct = row.couponRaw;
      }

      outTranches.push({
        trancheName: row.trancheName,
        row: row.row,
        tableIdx: currentTableIdx,
        trancheClass: row.trancheClass,
        parOutstanding: row.parRaw !== undefined ? row.parRaw * effectiveMoneyScale(row.parCell, parScale) : undefined,
        couponPct,
        annualInterest: row.intRaw !== undefined ? row.intRaw * effectiveMoneyScale(row.intCell, intScale) : undefined,
        scheduledAmort: row.amortRaw !== undefined ? row.amortRaw * effectiveMoneyScale(row.amortCell, amortScale) : undefined,
        ardYear: row.ardRaw !== undefined ? Math.trunc(row.ardRaw) : undefined,
        refs: {
          parOutstanding: mkRef(row.parCell),
          couponPct: mkRef(row.couponCell),
          annualInterest: mkRef(row.intCell),
          scheduledAmort: mkRef(row.amortCell),
          ardYear: mkRef(row.ardCell),
        },
      });
    }
  }
}

function pdfToSyntheticWorkbook(pdf: PdfExtractionResult): XlsxWorkbookModel {
  const sheets: XlsxSheetModel[] = [];
  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const cells = new Map<string, XlsxCellModel>();
    const sheetName = `Page ${tbl.page} Table ${tIdx + 1}`;
    let maxCol = 1;
    let rNum = 1;
    if (tbl.title) {
      cells.set("A1", {
        sheet: sheetName,
        address: "A1",
        row: 1,
        col: 1,
        rawType: "string",
        cachedValue: tbl.title,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    const effBannerText =
      tbl.bannerText ||
      (tbl.bannerScale === 1_000_000_000n
        ? "($ in billions)"
        : tbl.bannerScale === 1_000_000n
          ? "($ in millions)"
          : tbl.bannerScale === 1_000n
            ? "($ in thousands)"
            : "");
    if (effBannerText) {
      const bAddr = `A${rNum}`;
      cells.set(bAddr, {
        sheet: sheetName,
        address: bAddr,
        row: rNum,
        col: 1,
        rawType: "string",
        cachedValue: effBannerText,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    if (tbl.headers.length > 0) {
      const firstIsLabelHeader =
        /^(?:tranche|note\s+series|wbs\s+series|series|class|metric|item|description|category)/i.test(tbl.headers[0] ?? "");
      const headerStartCol = firstIsLabelHeader ? 1 : 2;
      if (!firstIsLabelHeader && tbl.headers.length >= 2) {
        const lhAddr = `A${rNum}`;
        cells.set(lhAddr, {
          sheet: sheetName,
          address: lhAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: "Tranche",
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      if (tbl.headers.length + headerStartCol - 1 > maxCol) maxCol = tbl.headers.length + headerStartCol - 1;
      for (let hIdx = 0; hIdx < tbl.headers.length; hIdx++) {
        const cPos = hIdx + headerStartCol;
        const addr = `${colToLetter(cPos)}${rNum}`;
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: "string",
          cachedValue: tbl.headers[hIdx]!,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    for (const row of tbl.rows) {
      if (row.label) {
        const lAddr = `A${rNum}`;
        cells.set(lAddr, {
          sheet: sheetName,
          address: lAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: row.label,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cell = row.cells[cIdx]!;
        const cPos = (typeof cell.colIndex === "number" && cell.colIndex >= 0 ? cell.colIndex : cIdx) + 2;
        if (cPos > maxCol) maxCol = cPos;
        const addr = `${colToLetter(cPos)}${rNum}`;
        const rawText = cell.rawText ?? "";
        const isPct = Boolean(cell.parsed?.isPercent) || /%/.test(rawText);
        const isBps = Boolean(cell.parsed?.isBps) || /\bbps\b/i.test(rawText);
        let val: string | number = rawText;
        let inlineScaled = false;
        if (cell.parsed && cell.parsed.valueMicro !== undefined) {
          let baseNum = Number(cell.parsed.valueMicro) / 1_000_000;
          // RT162-01: Undo PDF banner scale if extractor banner-scaled non-monetary unit counts, leverage, ARD years, or exact-$ / $K AUV!
          if (cell.scaleSource === "banner" && tbl.bannerScale && tbl.bannerScale > 1n && row.label) {
            const rl = row.label.toLowerCase();
            const isCountOrRatio =
              /\b(?:(?:total\s+(?:system\s+)?|franchised\s+)(?:units?|stores?|restaurants?|locations?)|system\s+(?:unit|store)\s+count|(?:senior\s+)?wbs\s+leverage|debt\s*\/\s*sncf|(?:remaining\s+)?years?\s+to\s+(?:nearest\s+)?ard|ard\s+remaining\s+(?:term|years?))\b/.test(rl) &&
              !/\b(?:in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:mm|bn|k|000s?)\s*\)/i.test(rl);
            const isAuvExact = /\b(?:average\s+unit\s+volume|\bauv\b)\b/.test(rl) && /\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*\)/i.test(rl);
            const isAuvK = /\b(?:average\s+unit\s+volume|\bauv\b)\b/.test(rl) && /\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)?\s*(?:k|000s?|thousands?)\s*\)/i.test(rl);
            if (isCountOrRatio || isAuvExact) {
              baseNum = baseNum / Number(tbl.bannerScale);
            } else if (isAuvK) {
              baseNum = (baseNum / Number(tbl.bannerScale)) * 1_000;
            }
          }
          if (isPct) {
            val = baseNum / 100;
          } else if (isBps) {
            val = baseNum;
          } else {
            val = baseNum;
            inlineScaled = cell.scaleSource !== "none" || cell.parsed.scaleMultiplier > 1n;
          }
        }
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: typeof val === "number" ? "number" : "string",
          cachedValue: val,
          numFmtScale: 1n,
          isPercentFmt: isPct,
          isBpsFmt: isBps,
          inlineSuffixScaled: inlineScaled,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    sheets.push({
      name: sheetName,
      hidden: false,
      rowCount: rNum - 1,
      colCount: maxCol,
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    });
  }
  return {
    fileName: pdf.fileName,
    sha256Hex: pdf.sha256Hex ?? "",
    sheets,
    definedNames: new Map(),
    structuralFindings: [],
    unsupportedFormulaCount: 0,
    warnings: [],
  };
}

export function runFranchiseWbsAudit(
  workbook: XlsxWorkbookModel,
  options: FranchiseWbsOptions = {},
  sourceKind: "xlsx" | "pdf" = "xlsx",
): FranchiseWbsReport {
  const clamp = (v: number | undefined, lo: number, hi: number, def: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : def;

  const cashTrapDscr = clamp(options.cashTrapDscr, 1.0, 5.0, 1.75);
  let rapidAmortDscr = clamp(options.rapidAmortDscr, 0.8, 3.0, 1.2);
  let managerTermDscr = clamp(options.managerTermDscr, 0.5, 2.5, 1.1);
  const invertedTriggers = !(managerTermDscr < rapidAmortDscr && rapidAmortDscr < cashTrapDscr);
  const maxSeniorLeverage = clamp(options.maxSeniorLeverage, 2.0, 15.0, 6.5);
  const minFranchisedMixPct = clamp(options.minFranchisedMixPct, 0, 100, 80);
  const maxTopFranchiseePct = clamp(options.maxTopFranchiseePct, 1, 100, 15);
  const explicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const evaluatedAtIso = new Date().toISOString();
  const orderedSheets = [...workbook.sheets].sort((a, b) => {
    const aP = WBS_SHEET_PRIORITY_RE.test(a.name) ? 0 : 1;
    const bP = WBS_SHEET_PRIORITY_RE.test(b.name) ? 0 : 1;
    return aP - bP;
  });

  let allText = workbook.fileName + " ";
  for (const s of orderedSheets) {
    allText += " " + s.name;
    for (const c of s.cells.values()) {
      const t = getCellText(c);
      if (t && /[A-Za-z]/.test(t)) allText += " " + t;
    }
  }

  const fields: Record<string, ExtractedField> = {};
  const detectedCcyRef: { currency?: string } = {
    currency: options.currency ? options.currency.toUpperCase() : undefined,
  };
  const tranches: FranchiseWbsTrancheRow[] = [];
  const tableIdxRef = { idx: 0 };
  const scheduleWarnings: string[] = [];

  for (const sheet of orderedSheets) {
    extractSummaryFromSheet(sheet, sourceKind, fields, detectedCcyRef);
    extractTrancheScheduleFromSheet(sheet, sourceKind, tranches, tableIdxRef, scheduleWarnings);
  }

  const hasAnchor = FRANCHISE_WBS_ANCHOR_RE.test(allText);
  const hasReject = REJECT_DOMAIN_RE.test(allText);
  const hasStrongWbsAnchor = /\b(?:whole[\s-]?business\s+securitization|securitized\s+net\s+cash\s+flow|\bsncf\b|franchise\s+wbs)\b/i.test(allText);

  const distinctPillars = [
    fields.systemwideSales !== undefined || (fields.totalUnits !== undefined && fields.avgUnitVolume !== undefined),
    fields.franchiseRoyaltyRevenue !== undefined || fields.effectiveRoyaltyRatePct !== undefined,
    fields.securitizedNetCashFlow !== undefined,
    fields.piDscr !== undefined || fields.totalPiDebtService !== undefined || fields.annualInterestExpense !== undefined,
    fields.totalWbsNotesPar !== undefined || fields.seniorWbsLeverage !== undefined || fields.interestReserveFunded !== undefined,
    tranches.length > 0,
  ].filter(Boolean).length;

  const isFranchiseWbs = hasAnchor && (!hasReject || (hasStrongWbsAnchor && distinctPillars >= 5)) && distinctPillars >= 2;
  const currency = detectedCcyRef.currency ?? "USD";

  if (!isFranchiseWbs) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: workbook.fileName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        trancheCount: 0,
        wbsScore: 0,
        wbsGrade: "N/A",
      },
      checks: [],
      tranches: [],
      warnings: [
        "No Franchise Whole-Business Securitization (WBS) schedule detected (requires Systemwide Sales / AUV, Franchise Royalty, Securitized Net Cash Flow [SNCF], P&I DSCR, WBS Notes or Tranche Schedule).",
      ],
    };
  }

  const warnings: string[] = [...scheduleWarnings];
  const checks: FranchiseWbsCheck[] = [];

  const val = (k: string): number | undefined => fields[k]?.value;
  const refOf = (k: string): FranchiseWbsCellRef | undefined => fields[k]?.ref;
  const sheetOf = (k: string): string => fields[k]?.sheetName ?? orderedSheets[0]?.name ?? "WBS";

  const totalUnits = val("totalUnits");
  const franchisedUnits = val("franchisedUnits");
  const franchisedMixRep = val("franchisedMixPct");
  const auv = val("avgUnitVolume");
  const sysSalesRep = val("systemwideSales");
  const sssPct = val("sameStoreSalesPct");
  const royaltyRatePct = val("effectiveRoyaltyRatePct");
  const royaltyRevRep = val("franchiseRoyaltyRevenue");
  const supplyMargin = val("supplyChainAndOtherMargin");
  const coStoreEbitda = val("companyStoreEbitda");
  const mgrGna = val("managerGnaExpenses");
  const sncfRep = val("securitizedNetCashFlow");
  const annInt = val("annualInterestExpense");
  const schedAmort = val("scheduledAmortization");
  const totalPiRep = val("totalPiDebtService");
  const piDscrRep = val("piDscr");
  const ioDscrRep = val("ioDscr");
  const totalPar = val("totalWbsNotesPar");
  const levRep = val("seniorWbsLeverage");
  const yearsToArd = val("yearsToArd");
  const iraReqRep = val("interestReserveRequired");
  const iraFunded = val("interestReserveFunded");
  const topFranPct = val("topFranchiseeConcentrationPct");

  const sysSalesEff = sysSalesRep ?? (totalUnits !== undefined && auv !== undefined ? totalUnits * auv : undefined);
  const totalPiEff = totalPiRep ?? (annInt !== undefined ? annInt + (schedAmort ?? 0) : undefined);

  const scaleAnchor = Math.max(
    Math.abs(sncfRep ?? 0),
    Math.abs(totalPar ?? 0),
    Math.abs(royaltyRevRep ?? 0),
    1,
  );
  // RT162-04: Per-check relative tolerance anchored to each proof's own expected value (NEVER $7B Systemwide Sales granting a $17.5M fudge factor to $30M IRA or $24M amort!)
  const checkMoneyTol = (expected: number, rel = 0.0025): number =>
    explicitMateriality !== undefined ? explicitMateriality : Math.max(10_000, Math.abs(expected) * rel);
  const moneyTol = explicitMateriality !== undefined ? explicitMateriality : Math.max(10_000, scaleAnchor * 0.0025);
  const ratioTol = 0.02;
  const pctTol = 0.35;

  const pushCheck = (c: Omit<FranchiseWbsCheck, "severity">) => {
    const severity: "GREEN" | "AMBER" | "RED" = c.status === "PASS" ? "GREEN" : c.status === "WARN" ? "AMBER" : "RED";
    checks.push({ ...c, severity });
  };

  // RT162-03: Surface inverted trigger configuration deterministically instead of silently producing contradictory PASS + 35/100 (F)!
  if (invertedTriggers) {
    warnings.push(
      `Inverted WBS trigger hierarchy supplied (managerTerm=${managerTermDscr}x, rapidAmort=${rapidAmortDscr}x, cashTrap=${cashTrapDscr}x); expected managerTerm < rapidAmort < cashTrap.`,
    );
  }

  // Strict non-negativity gate on all unsigned WBS balances/flows (RT162-10: includes standalone negative SNCF!)
  const nonNegChecks: Array<[string, string, number | undefined]> = [
    ["totalUnits", "Total Units", totalUnits],
    ["franchisedUnits", "Franchised Units", franchisedUnits],
    ["avgUnitVolume", "AUV", auv],
    ["systemwideSales", "Systemwide Sales", sysSalesRep],
    ["effectiveRoyaltyRatePct", "Royalty Rate (%)", royaltyRatePct],
    ["franchiseRoyaltyRevenue", "Franchise Royalty Revenue", royaltyRevRep],
    ["managerGnaExpenses", "Manager G&A Expenses", mgrGna],
    ["securitizedNetCashFlow", "Securitized Net Cash Flow (SNCF)", sncfRep],
    ["annualInterestExpense", "Annual Interest Expense", annInt],
    ["scheduledAmortization", "Scheduled Amortization", schedAmort],
    ["totalPiDebtService", "Total P&I Debt Service", totalPiRep],
    ["totalWbsNotesPar", "Total WBS Notes Par", totalPar],
    ["interestReserveRequired", "Interest Reserve Required", iraReqRep],
    ["interestReserveFunded", "Interest Reserve Funded", iraFunded],
    ["topFranchiseeConcentrationPct", "Top Franchisee Concentration (%)", topFranPct],
  ];
  const negItems = nonNegChecks.filter(([, , v]) => v !== undefined && v < 0);
  if (negItems.length > 0) {
    pushCheck({
      id: "WBS-NONNEGATIVE-BALANCE-PROOF",
      kind: "WBS_SYSTEM_ROYALTY",
      sheetName: sheetOf(negItems[0]![0]),
      category: "Systemwide Sales & Royalty Engine",
      title: "Non-Negative WBS Operating & Indenture Balances Sign Gate",
      expectedValue: 0,
      actualValue: negItems[0]![2],
      variance: negItems[0]![2],
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Negative WBS balance/flow detected: ${negItems.map(([, lbl, v]) => `${lbl} (${v})`).join(", ")}.`,
      refs: negItems.map(([k]) => refOf(k)).filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 1. Systemwide Sales Proof (Total Units × AUV)
  if (totalUnits !== undefined && auv !== undefined && sysSalesRep !== undefined) {
    const expSales = totalUnits * auv;
    const variance = sysSalesRep - expSales;
    const ok = totalUnits > 0 && auv > 0 && Math.abs(variance) <= checkMoneyTol(expSales, 0.005);
    pushCheck({
      id: "WBS-SYSTEMWIDE-SALES-PROOF",
      kind: "WBS_SYSTEM_ROYALTY",
      sheetName: sheetOf("systemwideSales"),
      category: "Systemwide Sales & Royalty Engine",
      title: "Systemwide Sales Physics Proof (Total Units × AUV)",
      expectedValue: expSales,
      actualValue: sysSalesRep,
      variance,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${totalUnits.toLocaleString("en-US")} units × ${fmtMoney(auv, currency)} AUV = ${fmtMoney(expSales, currency)} vs Reported ${fmtMoney(sysSalesRep, currency)}.`,
      refs: [refOf("totalUnits"), refOf("avgUnitVolume"), refOf("systemwideSales")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 2. Franchise Royalty Revenue Proof (RT162-11: Distinguish Effective Systemwide Rate vs Contractual Franchise Rate on Franchised Sales!)
  if (sysSalesEff !== undefined && royaltyRatePct !== undefined && royaltyRevRep !== undefined) {
    const rateLabel = (refOf("effectiveRoyaltyRatePct")?.label ?? "").toLowerCase();
    const isExplicitEffective = /\b(?:effective|blended|system[\s-]?wide)\b/.test(rateLabel);
    const franchisedSales =
      franchisedUnits !== undefined && auv !== undefined && franchisedUnits > 0 && auv > 0
        ? franchisedUnits * auv
        : franchisedMixRep !== undefined && franchisedMixRep > 0 && franchisedMixRep <= 100
          ? (sysSalesEff * franchisedMixRep) / 100
          : undefined;
    const expSysRoy = (sysSalesEff * royaltyRatePct) / 100;
    const expFranRoy = franchisedSales !== undefined ? (franchisedSales * royaltyRatePct) / 100 : undefined;
    const sysTol = checkMoneyTol(expSysRoy, 0.005);
    const franTol = expFranRoy !== undefined ? checkMoneyTol(expFranRoy, 0.005) : sysTol;
    const matchesFran = !isExplicitEffective && expFranRoy !== undefined && Math.abs(royaltyRevRep - expFranRoy) <= franTol;
    const matchesSys = Math.abs(royaltyRevRep - expSysRoy) <= sysTol;
    const useFranBase = matchesFran && !matchesSys;
    const expRoy = useFranBase && expFranRoy !== undefined ? expFranRoy : expSysRoy;
    const baseSales = useFranBase && franchisedSales !== undefined ? franchisedSales : sysSalesEff;
    const variance = royaltyRevRep - expRoy;
    const ok = royaltyRatePct > 0 && royaltyRatePct <= 25 && Math.abs(variance) <= (useFranBase ? franTol : sysTol);
    pushCheck({
      id: "WBS-ROYALTY-REVENUE-PROOF",
      kind: "WBS_SYSTEM_ROYALTY",
      sheetName: sheetOf("franchiseRoyaltyRevenue"),
      category: "Systemwide Sales & Royalty Engine",
      title: useFranBase
        ? "Franchise Royalty Revenue Proof (Franchised Sales × Contractual Royalty Rate)"
        : "Franchise Royalty Revenue Proof (Systemwide Sales × Effective Royalty Rate)",
      expectedValue: expRoy,
      actualValue: royaltyRevRep,
      variance,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${fmtMoney(baseSales, currency)} × ${fmtPct(royaltyRatePct)} = ${fmtMoney(expRoy, currency)} vs Reported ${fmtMoney(royaltyRevRep, currency)}.`,
      refs: [refOf("systemwideSales"), refOf("effectiveRoyaltyRatePct"), refOf("franchiseRoyaltyRevenue")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 3. Franchised Unit Mix Proof & Asset-Light Threshold (RT162-10: Reject franchisedMixPct < 0 or > 100%!)
  let computedFranMix: number | undefined;
  if (totalUnits !== undefined && franchisedUnits !== undefined) {
    if (totalUnits <= 0 || franchisedUnits < 0 || franchisedUnits > totalUnits) {
      pushCheck({
        id: "WBS-FRANCHISED-MIX-PROOF",
        kind: "WBS_SYSTEM_ROYALTY",
        sheetName: sheetOf("franchisedUnits"),
        category: "Systemwide Sales & Royalty Engine",
        title: "Franchised Unit Mix Integrity Proof",
        actualValue: franchisedUnits,
        unit: "COUNT",
        status: "FAIL",
        detail: `Invalid unit counts: Franchised Units (${franchisedUnits}) vs Total Units (${totalUnits}).`,
        refs: [refOf("franchisedUnits"), refOf("totalUnits")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else {
      computedFranMix = (franchisedUnits / totalUnits) * 100;
      if (franchisedMixRep !== undefined) {
        const variance = franchisedMixRep - computedFranMix;
        pushCheck({
          id: "WBS-FRANCHISED-MIX-PROOF",
          kind: "WBS_SYSTEM_ROYALTY",
          sheetName: sheetOf("franchisedMixPct"),
          category: "Systemwide Sales & Royalty Engine",
          title: "Franchised Mix Proof (Franchised Units / Total Units)",
          expectedValue: computedFranMix,
          actualValue: franchisedMixRep,
          variance,
          unit: "PCT",
          status: Math.abs(variance) <= pctTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtPct(computedFranMix)} vs Reported ${fmtPct(franchisedMixRep)}.`,
          refs: [refOf("franchisedUnits"), refOf("totalUnits"), refOf("franchisedMixPct")].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }
  }
  const effFranMix = computedFranMix ?? franchisedMixRep;
  if (effFranMix !== undefined) {
    const outOfRange = effFranMix < 0 || effFranMix > 100;
    const status: FranchiseWbsCheckStatus =
      outOfRange || effFranMix < minFranchisedMixPct - 15 ? "FAIL" : effFranMix < minFranchisedMixPct ? "WARN" : "PASS";
    pushCheck({
      id: "WBS-FRANCHISED-MIX-FLOOR",
      kind: "WBS_SYSTEM_ROYALTY",
      sheetName: sheetOf("franchisedMixPct"),
      category: "Systemwide Sales & Royalty Engine",
      title: `Asset-Light Franchised Mix Threshold (>= ${minFranchisedMixPct.toFixed(0)}%)`,
      expectedValue: minFranchisedMixPct,
      actualValue: effFranMix,
      variance: effFranMix - minFranchisedMixPct,
      unit: "PCT",
      status,
      detail: outOfRange
        ? `INVALID FRANCHISED MIX (${fmtPct(effFranMix)}): must be in [0%, 100%].`
        : `Franchised Mix ${fmtPct(effFranMix)} vs Target >= ${fmtPct(minFranchisedMixPct, 0)}.`,
      refs: [refOf("franchisedMixPct"), refOf("franchisedUnits"), refOf("totalUnits")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 4. Same-Store Sales (SSS) System Health Gate
  if (sssPct !== undefined) {
    const status: FranchiseWbsCheckStatus = sssPct < -5 ? "FAIL" : sssPct < -2 ? "WARN" : "PASS";
    pushCheck({
      id: "WBS-SSS-GROWTH-HEALTH",
      kind: "WBS_SYSTEM_ROYALTY",
      sheetName: sheetOf("sameStoreSalesPct"),
      category: "Systemwide Sales & Royalty Engine",
      title: "Same-Store Sales (SSS) Brand Health Check (>= -2.0%)",
      expectedValue: -2,
      actualValue: sssPct,
      variance: sssPct - -2,
      unit: "PCT",
      status,
      detail: `Same-Store Sales Growth ${fmtPct(sssPct)} (${sssPct < -5 ? "severe brand contraction!" : sssPct < -2 ? "negative comps watch" : "healthy brand demand"}).`,
      refs: [refOf("sameStoreSalesPct")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 5. Securitized Net Cash Flow (SNCF) Waterfall Proof (RT162-04 & RT162-06: per-check tol + pure-royalty cap when optional lines omitted!)
  let computedSncf: number | undefined;
  if (royaltyRevRep !== undefined && sncfRep !== undefined) {
    if (supplyMargin !== undefined || coStoreEbitda !== undefined || mgrGna !== undefined) {
      computedSncf = royaltyRevRep + (supplyMargin ?? 0) + (coStoreEbitda ?? 0) - (mgrGna ?? 0);
      const variance = sncfRep - computedSncf;
      const sncfTol = checkMoneyTol(computedSncf);
      const ok = (mgrGna === undefined || mgrGna >= 0) && Math.abs(variance) <= sncfTol;
      pushCheck({
        id: "WBS-SNCF-WATERFALL-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("securitizedNetCashFlow"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "Securitized Net Cash Flow (SNCF) Waterfall Proof (Royalties + Supply/Co-Store − Manager G&A)",
        expectedValue: computedSncf,
        actualValue: sncfRep,
        variance,
        unit: "MONEY",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `Computed SNCF ${fmtMoney(computedSncf, currency)} vs Reported ${fmtMoney(sncfRep, currency)}.`,
        refs: [
          refOf("franchiseRoyaltyRevenue"),
          refOf("supplyChainAndOtherMargin"),
          refOf("companyStoreEbitda"),
          refOf("managerGnaExpenses"),
          refOf("securitizedNetCashFlow"),
        ].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else if (sncfRep > royaltyRevRep + checkMoneyTol(royaltyRevRep)) {
      pushCheck({
        id: "WBS-SNCF-WATERFALL-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("securitizedNetCashFlow"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "Pure-Royalty SNCF Ceiling Proof (SNCF <= Franchise Royalty Revenue when no other cash sources disclosed)",
        expectedValue: royaltyRevRep,
        actualValue: sncfRep,
        variance: sncfRep - royaltyRevRep,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Reported SNCF (${fmtMoney(sncfRep, currency)}) exceeds Franchise Royalty Revenue (${fmtMoney(royaltyRevRep, currency)}) with no Supply-Chain or Company-Store EBITDA disclosed.`,
        refs: [refOf("franchiseRoyaltyRevenue"), refOf("securitizedNetCashFlow")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    }
  }
  const sncfEff = sncfRep ?? computedSncf;

  // 6. Total Annual P&I Debt Service Bridge (RT162-04 & RT162-06: per-check tol + enforce Total P&I >= Interest even if Scheduled Amort omitted!)
  if (annInt !== undefined && totalPiRep !== undefined) {
    if (schedAmort !== undefined) {
      const expPi = annInt + schedAmort;
      const variance = totalPiRep - expPi;
      const piTol = checkMoneyTol(expPi);
      const ok = annInt >= 0 && schedAmort >= 0 && Math.abs(variance) <= piTol;
      pushCheck({
        id: "WBS-TOTAL-PI-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("totalPiDebtService"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "Total Annual P&I Debt Service Proof (Interest + Scheduled Amortization)",
        expectedValue: expPi,
        actualValue: totalPiRep,
        variance,
        unit: "MONEY",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `Interest ${fmtMoney(annInt, currency)} + Scheduled Amort ${fmtMoney(schedAmort, currency)} = ${fmtMoney(expPi, currency)} vs Reported ${fmtMoney(totalPiRep, currency)}.`,
        refs: [refOf("annualInterestExpense"), refOf("scheduledAmortization"), refOf("totalPiDebtService")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else if (totalPiRep < annInt - checkMoneyTol(annInt)) {
      pushCheck({
        id: "WBS-TOTAL-PI-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("totalPiDebtService"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "Total Annual P&I Debt Service Floor Proof (Total P&I >= Annual Interest)",
        expectedValue: annInt,
        actualValue: totalPiRep,
        variance: totalPiRep - annInt,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `IMPOSSIBLE DEBT SERVICE: Total P&I Debt Service (${fmtMoney(totalPiRep, currency)}) < Annual Interest Expense (${fmtMoney(annInt, currency)}).`,
        refs: [refOf("annualInterestExpense"), refOf("totalPiDebtService")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    }
  }

  // 7. P&I DSCR Proof & 4-Tier WBS Indenture Trigger Waterfall (RT162-03: align status directly with triggered tier!)
  let computedPiDscr: number | undefined;
  if (sncfEff !== undefined && totalPiEff !== undefined) {
    if (totalPiEff <= 0) {
      pushCheck({
        id: "WBS-PI-DSCR-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("totalPiDebtService"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "P&I DSCR Proof (SNCF / Total Annual P&I Debt Service)",
        actualValue: totalPiEff,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive Total P&I Debt Service denominator (${fmtMoney(totalPiEff, currency)}).`,
        refs: [refOf("securitizedNetCashFlow"), refOf("totalPiDebtService")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else {
      computedPiDscr = sncfEff / totalPiEff;
      if (piDscrRep !== undefined) {
        const variance = piDscrRep - computedPiDscr;
        pushCheck({
          id: "WBS-PI-DSCR-PROOF",
          kind: "WBS_SNCF_TRIGGERS",
          sheetName: sheetOf("piDscr"),
          category: "SNCF Waterfall & WBS Indenture Triggers",
          title: "P&I DSCR Proof (SNCF / Total Annual P&I Debt Service)",
          expectedValue: computedPiDscr,
          actualValue: piDscrRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedPiDscr)} vs Reported ${fmtMult(piDscrRep)}.`,
          refs: [refOf("securitizedNetCashFlow"), refOf("totalPiDebtService"), refOf("piDscr")].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }
  }
  const effPiDscr = computedPiDscr ?? piDscrRep;
  if (effPiDscr !== undefined) {
    const trap100 = Math.max(rapidAmortDscr, cashTrapDscr - 0.25);
    const isMgrTerm = effPiDscr < managerTermDscr;
    const isRae = effPiDscr < rapidAmortDscr;
    const isTrap100 = effPiDscr < trap100;
    const isTrap50 = effPiDscr < cashTrapDscr;
    const status: FranchiseWbsCheckStatus =
      invertedTriggers || isMgrTerm || isRae || isTrap100 ? "FAIL" : isTrap50 ? "WARN" : "PASS";
    let detail = `P&I DSCR ${fmtMult(effPiDscr)} clears Cash-Trap (>= ${fmtMult(cashTrapDscr)}) & Rapid Amortization (>= ${fmtMult(rapidAmortDscr)}) triggers.`;
    if (invertedTriggers) {
      detail = `INVALID TRIGGER HIERARCHY: managerTerm (${fmtMult(managerTermDscr)}) < rapidAmort (${fmtMult(rapidAmortDscr)}) < cashTrap (${fmtMult(cashTrapDscr)}) violated; P&I DSCR = ${fmtMult(effPiDscr)}.`;
    } else if (isMgrTerm) {
      detail = `CRITICAL MANAGER TERMINATION & RAPID AMORTIZATION BREACH: P&I DSCR ${fmtMult(effPiDscr)} < ${fmtMult(managerTermDscr)} — Back-Up Manager replacement & 100% cash sweep triggered!`;
    } else if (isRae) {
      detail = `RAPID AMORTIZATION EVENT (RAE) BREACH: P&I DSCR ${fmtMult(effPiDscr)} < ${fmtMult(rapidAmortDscr)} — 100% mandatory principal turbo sweep!`;
    } else if (isTrap100) {
      detail = `100% CASH-TRAPPING EVENT: P&I DSCR ${fmtMult(effPiDscr)} < ${fmtMult(trap100)} — all residual equity distributions trapped!`;
    } else if (isTrap50) {
      detail = `50% CASH-TRAPPING EVENT: P&I DSCR ${fmtMult(effPiDscr)} < ${fmtMult(cashTrapDscr)} — 50% excess cash trapped in Cash Trap Reserve!`;
    }
    pushCheck({
      id: "WBS-INDENTURE-TRIGGERS",
      kind: "WBS_SNCF_TRIGGERS",
      sheetName: sheetOf("piDscr"),
      category: "SNCF Waterfall & WBS Indenture Triggers",
      title: `WBS Indenture Trigger Waterfall (Cash-Trap ${cashTrapDscr.toFixed(2)}x / RAE ${rapidAmortDscr.toFixed(2)}x / Mgr Term ${managerTermDscr.toFixed(2)}x)`,
      expectedValue: cashTrapDscr,
      actualValue: effPiDscr,
      variance: effPiDscr - cashTrapDscr,
      unit: "MULTIPLE",
      status,
      detail,
      refs: [refOf("piDscr"), refOf("securitizedNetCashFlow"), refOf("totalPiDebtService")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 8. Interest-Only (IO) DSCR Proof + RT162-06 P&I DSCR <= IO DSCR ordering invariant!
  let computedIoDscr: number | undefined;
  if (sncfEff !== undefined && annInt !== undefined) {
    if (annInt <= 0) {
      pushCheck({
        id: "WBS-IO-DSCR-PROOF",
        kind: "WBS_SNCF_TRIGGERS",
        sheetName: sheetOf("annualInterestExpense"),
        category: "SNCF Waterfall & WBS Indenture Triggers",
        title: "Interest-Only (IO) DSCR Proof (SNCF / Annual Interest Expense)",
        actualValue: annInt,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive Annual Interest Expense denominator (${fmtMoney(annInt, currency)}).`,
        refs: [refOf("securitizedNetCashFlow"), refOf("annualInterestExpense")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else {
      computedIoDscr = sncfEff / annInt;
      if (ioDscrRep !== undefined) {
        const variance = ioDscrRep - computedIoDscr;
        pushCheck({
          id: "WBS-IO-DSCR-PROOF",
          kind: "WBS_SNCF_TRIGGERS",
          sheetName: sheetOf("ioDscr"),
          category: "SNCF Waterfall & WBS Indenture Triggers",
          title: "Interest-Only (IO) DSCR Proof (SNCF / Annual Interest Expense)",
          expectedValue: computedIoDscr,
          actualValue: ioDscrRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedIoDscr)} vs Reported ${fmtMult(ioDscrRep)}.`,
          refs: [refOf("securitizedNetCashFlow"), refOf("annualInterestExpense"), refOf("ioDscr")].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }
  }
  const effIoDscr = computedIoDscr ?? ioDscrRep;
  if (effPiDscr !== undefined && effIoDscr !== undefined && effPiDscr > effIoDscr + ratioTol) {
    pushCheck({
      id: "WBS-DSCR-ORDERING-PROOF",
      kind: "WBS_SNCF_TRIGGERS",
      sheetName: sheetOf("piDscr"),
      category: "SNCF Waterfall & WBS Indenture Triggers",
      title: "DSCR Coverage Ordering Proof (P&I DSCR <= IO DSCR)",
      expectedValue: effIoDscr,
      actualValue: effPiDscr,
      variance: effPiDscr - effIoDscr,
      unit: "MULTIPLE",
      status: "FAIL",
      detail: `IMPOSSIBLE COVERAGE: P&I DSCR (${fmtMult(effPiDscr)}) exceeds Interest-Only DSCR (${fmtMult(effIoDscr)}).`,
      refs: [refOf("piDscr"), refOf("ioDscr")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 9. Senior WBS Leverage (Debt / SNCF) Proof & Cap
  let computedLev: number | undefined;
  if (totalPar !== undefined && sncfEff !== undefined) {
    if (sncfEff <= 0 || totalPar < 0) {
      pushCheck({
        id: "WBS-LEVERAGE-PROOF",
        kind: "WBS_LEVERAGE_RESERVE",
        sheetName: sncfEff <= 0 ? sheetOf("securitizedNetCashFlow") : sheetOf("totalWbsNotesPar"),
        category: "WBS Leverage, ARD Wall & Interest Reserve",
        title: "Senior WBS Leverage Proof (Total WBS Notes Par / SNCF)",
        actualValue: sncfEff <= 0 ? sncfEff : totalPar,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid leverage inputs: Par=${fmtMoney(totalPar, currency)}, SNCF=${fmtMoney(sncfEff, currency)}.`,
        refs: [refOf("totalWbsNotesPar"), refOf("securitizedNetCashFlow")].filter(Boolean) as FranchiseWbsCellRef[],
      });
    } else {
      computedLev = totalPar / sncfEff;
      if (levRep !== undefined) {
        const variance = levRep - computedLev;
        pushCheck({
          id: "WBS-LEVERAGE-PROOF",
          kind: "WBS_LEVERAGE_RESERVE",
          sheetName: sheetOf("seniorWbsLeverage"),
          category: "WBS Leverage, ARD Wall & Interest Reserve",
          title: "Senior WBS Leverage Proof (Total WBS Notes Par / SNCF)",
          expectedValue: computedLev,
          actualValue: levRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedLev)} vs Reported ${fmtMult(levRep)}.`,
          refs: [refOf("totalWbsNotesPar"), refOf("securitizedNetCashFlow"), refOf("seniorWbsLeverage")].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }
  }
  const effLev = computedLev ?? levRep;
  if (effLev !== undefined) {
    const status: FranchiseWbsCheckStatus =
      effLev < 0 || effLev > maxSeniorLeverage + 1.0 ? "FAIL" : effLev > maxSeniorLeverage ? "WARN" : "PASS";
    pushCheck({
      id: "WBS-LEVERAGE-CAP",
      kind: "WBS_LEVERAGE_RESERVE",
      sheetName: sheetOf("seniorWbsLeverage"),
      category: "WBS Leverage, ARD Wall & Interest Reserve",
      title: `Senior WBS Leverage Incurrence Cap (Debt / SNCF <= ${maxSeniorLeverage.toFixed(2)}x)`,
      expectedValue: maxSeniorLeverage,
      actualValue: effLev,
      variance: effLev - maxSeniorLeverage,
      unit: "MULTIPLE",
      status,
      detail: `Senior WBS Leverage ${fmtMult(effLev)} vs Cap ${fmtMult(maxSeniorLeverage)}.`,
      refs: [refOf("seniorWbsLeverage"), refOf("totalWbsNotesPar"), refOf("securitizedNetCashFlow")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 10. Interest Reserve Account (IRA) 3-Month Funding Adequacy Proof (RT162-04: anchored to IRA size, not $7B sales!)
  const expectedIraReq = annInt !== undefined && annInt > 0 ? annInt * 0.25 : undefined;
  if (expectedIraReq !== undefined && iraReqRep !== undefined) {
    const variance = iraReqRep - expectedIraReq;
    const iraTol = checkMoneyTol(expectedIraReq);
    const ok = iraReqRep >= 0 && Math.abs(variance) <= iraTol;
    pushCheck({
      id: "WBS-IRA-REQUIREMENT-PROOF",
      kind: "WBS_LEVERAGE_RESERVE",
      sheetName: sheetOf("interestReserveRequired"),
      category: "WBS Leverage, ARD Wall & Interest Reserve",
      title: "Interest Reserve Account (IRA) 3-Month Statutory Requirement (0.25 × Annual Interest)",
      expectedValue: expectedIraReq,
      actualValue: iraReqRep,
      variance,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `3-Month Interest Reserve ${fmtMoney(expectedIraReq, currency)} vs Reported Required ${fmtMoney(iraReqRep, currency)}.`,
      refs: [refOf("annualInterestExpense"), refOf("interestReserveRequired")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }
  const effIraReq = iraReqRep ?? expectedIraReq;
  if (effIraReq !== undefined && iraFunded !== undefined) {
    const shortfall = iraFunded - effIraReq;
    const iraTol = checkMoneyTol(effIraReq);
    const ok = effIraReq >= 0 && iraFunded >= 0 && shortfall >= -iraTol;
    pushCheck({
      id: "WBS-IRA-FUNDING-PROOF",
      kind: "WBS_LEVERAGE_RESERVE",
      sheetName: sheetOf("interestReserveFunded"),
      category: "WBS Leverage, ARD Wall & Interest Reserve",
      title: "Interest Reserve Account (IRA) Liquidity Coverage Proof",
      expectedValue: effIraReq,
      actualValue: iraFunded,
      variance: shortfall,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Funded IRA ${fmtMoney(iraFunded, currency)} covers Required ${fmtMoney(effIraReq, currency)}.`
        : `INTEREST RESERVE DEFICIENCY: Funded ${fmtMoney(iraFunded, currency)} < Required ${fmtMoney(effIraReq, currency)}.`,
      refs: [refOf("interestReserveFunded"), refOf("interestReserveRequired")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 11. Anticipated Repayment Date (ARD) Refinancing Wall Check
  if (yearsToArd !== undefined) {
    const status: FranchiseWbsCheckStatus = yearsToArd <= 0 ? "FAIL" : yearsToArd < 1.5 ? "WARN" : "PASS";
    pushCheck({
      id: "WBS-ARD-WALL",
      kind: "WBS_LEVERAGE_RESERVE",
      sheetName: sheetOf("yearsToArd"),
      category: "WBS Leverage, ARD Wall & Interest Reserve",
      title: "Anticipated Repayment Date (ARD) Refinancing Runway (>= 1.5 yrs)",
      expectedValue: 1.5,
      actualValue: yearsToArd,
      variance: yearsToArd - 1.5,
      unit: "YEARS",
      status,
      detail:
        yearsToArd <= 0
          ? `PAST ARD (${yearsToArd.toFixed(1)} yrs): +500 bps post-ARD step-up interest & mandatory Rapid Amortization active!`
          : `Remaining Years to ARD: ${yearsToArd.toFixed(1)} yrs.`,
      refs: [refOf("yearsToArd")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 12. Top Franchisee Concentration Cap
  if (topFranPct !== undefined) {
    const status: FranchiseWbsCheckStatus =
      topFranPct < 0 || topFranPct > maxTopFranchiseePct + 10 ? "FAIL" : topFranPct > maxTopFranchiseePct ? "WARN" : "PASS";
    pushCheck({
      id: "WBS-FRANCHISEE-CONCENTRATION",
      kind: "WBS_LEVERAGE_RESERVE",
      sheetName: sheetOf("topFranchiseeConcentrationPct"),
      category: "WBS Leverage, ARD Wall & Interest Reserve",
      title: `Largest Franchisee Concentration Cap (<= ${maxTopFranchiseePct.toFixed(0)}%)`,
      expectedValue: maxTopFranchiseePct,
      actualValue: topFranPct,
      variance: topFranPct - maxTopFranchiseePct,
      unit: "PCT",
      status,
      detail: `Top Franchisee Concentration ${fmtPct(topFranPct)} vs Cap ${fmtPct(maxTopFranchiseePct, 0)}.`,
      refs: [refOf("topFranchiseeConcentrationPct")].filter(Boolean) as FranchiseWbsCellRef[],
    });
  }

  // 13. Multi-Series WBS Tranche & VFN Schedule Tie-Outs & Sanity Gate
  let scheduleTotalPar: number | undefined;
  let scheduleTotalInterest: number | undefined;
  let scheduleTotalAmort: number | undefined;
  let scheduleTotalPi: number | undefined;

  if (tranches.length > 0) {
    const distinctTables = new Set(tranches.map((t) => t.tableIdx));
    if (distinctTables.size > 1) {
      warnings.push(`Aggregated ${tranches.length} WBS tranches across ${distinctTables.size} schedule tables.`);
    }

    const sanityErrors: string[] = [];
    const sanityRefs: FranchiseWbsCellRef[] = [];
    const seenKeys = new Set<string>();
    for (const t of tranches) {
      const k = `${t.tableIdx}::${t.trancheName.trim().toLowerCase().replace(/\s+/g, " ")}`;
      if (seenKeys.has(k)) {
        sanityErrors.push(`Duplicate WBS tranche "${t.trancheName}"`);
        if (t.refs.parOutstanding) sanityRefs.push(t.refs.parOutstanding);
      }
      seenKeys.add(k);
      if (t.parOutstanding !== undefined && t.parOutstanding < 0) {
        sanityErrors.push(`Negative Par on "${t.trancheName}"`);
        if (t.refs.parOutstanding) sanityRefs.push(t.refs.parOutstanding);
      }
      if (t.annualInterest !== undefined && t.annualInterest < 0) {
        sanityErrors.push(`Negative Interest on "${t.trancheName}"`);
        if (t.refs.annualInterest) sanityRefs.push(t.refs.annualInterest);
      }
      if (t.scheduledAmort !== undefined && t.scheduledAmort < 0) {
        sanityErrors.push(`Negative Amort on "${t.trancheName}"`);
        if (t.refs.scheduledAmort) sanityRefs.push(t.refs.scheduledAmort);
      }
      if (t.couponPct !== undefined && (t.couponPct < 0 || t.couponPct > 25)) {
        sanityErrors.push(`Invalid coupon ${fmtPct(t.couponPct)} on "${t.trancheName}"`);
        if (t.refs.couponPct) sanityRefs.push(t.refs.couponPct);
      }
      if (t.ardYear !== undefined && (t.ardYear < 2000 || t.ardYear > 2080)) {
        sanityErrors.push(`Implausible ARD year ${t.ardYear} on "${t.trancheName}"`);
        if (t.refs.ardYear) sanityRefs.push(t.refs.ardYear);
      }
    }
    if (sanityErrors.length > 0) {
      pushCheck({
        id: "WBS-SCHEDULE-SANITY-PROOF",
        kind: "WBS_TRANCHE_SCHEDULE",
        sheetName: sanityRefs[0]?.sheet ?? orderedSheets[0]?.name ?? "Tranches",
        category: "Multi-Series WBS Notes & VFN Schedule",
        title: "WBS Tranche Schedule Integrity (No Duplicates, Negative Balances, Invalid Coupons or ARD Years)",
        expectedValue: 0,
        actualValue: sanityErrors.length,
        variance: sanityErrors.length,
        unit: "COUNT",
        status: "FAIL",
        detail: sanityErrors.slice(0, 6).join("; "),
        refs: sanityRefs.slice(0, 10),
      });
    }

    // RT162-05: Tranche Par × Coupon vs Annual Interest cross-check (catches blatant 10x understated interest fraud!)
    const couponMismatches: Array<{ name: string; expected: number; actual: number; ref?: FranchiseWbsCellRef; severe: boolean }> = [];
    for (const t of tranches) {
      if (t.parOutstanding && t.parOutstanding > 0 && t.couponPct !== undefined && t.couponPct > 0 && t.annualInterest !== undefined && t.annualInterest >= 0) {
        const impliedInt = (t.parOutstanding * t.couponPct) / 100;
        const relDiff = Math.abs(t.annualInterest - impliedInt) / Math.max(impliedInt, 1);
        if (relDiff > 0.25) {
          couponMismatches.push({
            name: t.trancheName,
            expected: impliedInt,
            actual: t.annualInterest,
            ref: t.refs.annualInterest ?? t.refs.parOutstanding,
            severe: relDiff > 0.4,
          });
        }
      }
    }
    if (couponMismatches.length > 0) {
      const anySevere = couponMismatches.some((x) => x.severe);
      pushCheck({
        id: "WBS-TRANCHE-COUPON-PROOF",
        kind: "WBS_TRANCHE_SCHEDULE",
        sheetName: couponMismatches[0]!.ref?.sheet ?? orderedSheets[0]?.name ?? "Tranches",
        category: "Multi-Series WBS Notes & VFN Schedule",
        title: "Tranche Implied Interest Sanity Proof (Par × Coupon ≈ Annual Interest)",
        expectedValue: couponMismatches[0]!.expected,
        actualValue: couponMismatches[0]!.actual,
        variance: couponMismatches[0]!.actual - couponMismatches[0]!.expected,
        unit: "MONEY",
        currency,
        status: anySevere ? "FAIL" : "WARN",
        detail: couponMismatches
          .slice(0, 4)
          .map((x) => `${x.name}: Par×Coupon=${fmtMoney(x.expected, currency)} vs Reported Interest=${fmtMoney(x.actual, currency)}`)
          .join("; "),
        refs: couponMismatches.map((x) => x.ref).filter(Boolean) as FranchiseWbsCellRef[],
      });
    }

    const parRows = tranches.filter((t) => t.parOutstanding !== undefined);
    const intRows = tranches.filter((t) => t.annualInterest !== undefined);
    const amortRows = tranches.filter((t) => t.scheduledAmort !== undefined);

    if (parRows.length > 0) {
      scheduleTotalPar = parRows.reduce((a, t) => a + t.parOutstanding!, 0);
      if (totalPar !== undefined) {
        const variance = scheduleTotalPar - totalPar;
        pushCheck({
          id: "WBS-SCHEDULE-PAR-PROOF",
          kind: "WBS_TRANCHE_SCHEDULE",
          sheetName: parRows[0]!.refs.parOutstanding?.sheet ?? sheetOf("totalWbsNotesPar"),
          category: "Multi-Series WBS Notes & VFN Schedule",
          title: "WBS Tranche Schedule Par Tie-Out vs Summary Total Notes Par",
          expectedValue: totalPar,
          actualValue: scheduleTotalPar,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= checkMoneyTol(totalPar) ? "PASS" : "FAIL",
          detail: `Sum of ${parRows.length} WBS tranches (${fmtMoney(scheduleTotalPar, currency)}) vs Summary Par (${fmtMoney(totalPar, currency)}).`,
          refs: [refOf("totalWbsNotesPar"), ...parRows.map((t) => t.refs.parOutstanding)].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }

    if (intRows.length > 0) {
      scheduleTotalInterest = intRows.reduce((a, t) => a + t.annualInterest!, 0);
      if (annInt !== undefined) {
        const variance = scheduleTotalInterest - annInt;
        pushCheck({
          id: "WBS-SCHEDULE-INTEREST-PROOF",
          kind: "WBS_TRANCHE_SCHEDULE",
          sheetName: intRows[0]!.refs.annualInterest?.sheet ?? sheetOf("annualInterestExpense"),
          category: "Multi-Series WBS Notes & VFN Schedule",
          title: "WBS Tranche Schedule Annual Interest Tie-Out vs Summary Interest Expense",
          expectedValue: annInt,
          actualValue: scheduleTotalInterest,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= checkMoneyTol(annInt) ? "PASS" : "FAIL",
          detail: `Sum of ${intRows.length} tranche interest payments (${fmtMoney(scheduleTotalInterest, currency)}) vs Summary Interest (${fmtMoney(annInt, currency)}).`,
          refs: [refOf("annualInterestExpense"), ...intRows.map((t) => t.refs.annualInterest)].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }

    if (amortRows.length > 0) {
      scheduleTotalAmort = amortRows.reduce((a, t) => a + t.scheduledAmort!, 0);
      if (schedAmort !== undefined) {
        const variance = scheduleTotalAmort - schedAmort;
        pushCheck({
          id: "WBS-SCHEDULE-AMORT-PROOF",
          kind: "WBS_TRANCHE_SCHEDULE",
          sheetName: amortRows[0]!.refs.scheduledAmort?.sheet ?? sheetOf("scheduledAmortization"),
          category: "Multi-Series WBS Notes & VFN Schedule",
          title: "WBS Tranche Schedule Scheduled Amortization Tie-Out",
          expectedValue: schedAmort,
          actualValue: scheduleTotalAmort,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= checkMoneyTol(schedAmort) ? "PASS" : "FAIL",
          detail: `Sum of ${amortRows.length} tranche scheduled amortizations (${fmtMoney(scheduleTotalAmort, currency)}) vs Summary (${fmtMoney(schedAmort, currency)}).`,
          refs: [refOf("scheduledAmortization"), ...amortRows.map((t) => t.refs.scheduledAmort)].filter(Boolean) as FranchiseWbsCellRef[],
        });
      }
    }

    if (scheduleTotalInterest !== undefined || scheduleTotalAmort !== undefined) {
      scheduleTotalPi = (scheduleTotalInterest ?? 0) + (scheduleTotalAmort ?? 0);
    }
  }

  // 14. Formula Integrity Gate
  const touchedSheets = new Set<string>();
  for (const f of Object.values(fields)) touchedSheets.add(f.sheetName);
  for (const t of tranches) {
    const sh = t.refs.parOutstanding?.sheet ?? t.refs.annualInterest?.sheet;
    if (sh) touchedSheets.add(sh);
  }
  const errorRefs: FranchiseWbsCellRef[] = [];
  for (const sheet of orderedSheets) {
    if (!touchedSheets.has(sheet.name) && !WBS_SHEET_PRIORITY_RE.test(sheet.name)) continue;
    for (const c of sheet.cells.values()) {
      if (isErrorCell(c)) {
        errorRefs.push({
          sheet: sheet.name,
          address: c.address,
          label: `Formula Error (${getCellText(c) || "ERROR"})`,
          sourceKind,
        });
      }
    }
  }
  pushCheck({
    id: "WBS-FORMULA-INTEGRITY",
    kind: "WBS_FORMULA_INTEGRITY",
    sheetName: Array.from(touchedSheets)[0] ?? orderedSheets[0]?.name ?? "WBS",
    category: "Workbook Formula Integrity",
    title: "Zero Spreadsheet Formula Errors Across WBS Master Trust Model",
    expectedValue: 0,
    actualValue: errorRefs.length,
    variance: errorRefs.length,
    unit: "COUNT",
    status: errorRefs.length === 0 ? "PASS" : "FAIL",
    detail:
      errorRefs.length === 0
        ? "Zero spreadsheet formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!) detected."
        : `${errorRefs.length} formula error cell(s) detected: ${errorRefs.slice(0, 5).map((r) => `${r.sheet}!${r.address}`).join(", ")}.`,
    refs: errorRefs.slice(0, 10),
  });

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: "PASS" | "WARN" | "FAIL" = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let score = Math.max(0, Math.min(100, 100 - failCount * 16 - warningCount * 6));
  if (effPiDscr !== undefined && effPiDscr < managerTermDscr) score = Math.min(score, 35);
  if (failCount > 0 && score >= 85) score = 84;
  const grade: FranchiseWbsMetrics["wbsGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 68 ? "C" : score >= 55 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: workbook.fileName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      totalUnits,
      franchisedUnits,
      franchisedMixPct: effFranMix,
      avgUnitVolume: auv,
      systemwideSales: sysSalesEff,
      sameStoreSalesPct: sssPct,
      effectiveRoyaltyRatePct: royaltyRatePct,
      franchiseRoyaltyRevenue: royaltyRevRep,
      supplyChainAndOtherMargin: supplyMargin,
      companyStoreEbitda: coStoreEbitda,
      managerGnaExpenses: mgrGna,
      securitizedNetCashFlow: sncfEff,
      annualInterestExpense: annInt,
      scheduledAmortization: schedAmort,
      totalPiDebtService: totalPiEff,
      piDscr: effPiDscr,
      ioDscr: effIoDscr,
      totalWbsNotesPar: totalPar,
      seniorWbsLeverage: effLev,
      yearsToArd,
      interestReserveRequired: effIraReq,
      interestReserveFunded: iraFunded,
      topFranchiseeConcentrationPct: topFranPct,
      trancheCount: tranches.length,
      scheduleTotalPar,
      scheduleTotalInterest,
      scheduleTotalAmort,
      scheduleTotalPi,
      wbsScore: score,
      wbsGrade: grade,
    },
    checks,
    tranches,
    warnings,
  };
}

export function runFranchiseWbsAuditFromPdf(
  pdf: PdfExtractionResult,
  options: FranchiseWbsOptions = {},
): FranchiseWbsReport {
  return runFranchiseWbsAudit(pdfToSyntheticWorkbook(pdf), options, "pdf");
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u202A-\u202E\u2066-\u2069\u200B-\u200F\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/([|`*_[\]()<>])/g, "\\$1")
    .replace(/\r?\n/g, " ");
}

export function renderFranchiseWbsMarkdown(
  report: FranchiseWbsReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    "# Crossfoot Institutional Franchise Whole-Business Securitization (WBS) Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    `- **Source:** ${escapeMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Master Issuer / Brand:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Quarterly Servicer Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Franchise WBS Integrity Score **${m.wbsScore}/100 (${m.wbsGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Systemwide Sales, SNCF & WBS Indenture Metrics (${escapeMd(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Total System Units / Franchised Mix (%) | ${m.totalUnits !== undefined ? m.totalUnits.toLocaleString("en-US") : "—"} / ${fmtPct(m.franchisedMixPct)} |`,
    `| Average Unit Volume (AUV) / Systemwide Sales | ${fmtMoney(m.avgUnitVolume, ccy)} / ${fmtMoney(m.systemwideSales, ccy)} |`,
    `| Same-Store Sales (SSS) / Effective Royalty Rate | ${fmtPct(m.sameStoreSalesPct)} / ${fmtPct(m.effectiveRoyaltyRatePct)} |`,
    `| Franchise Royalty Revenue / Securitized Net Cash Flow (SNCF) | ${fmtMoney(m.franchiseRoyaltyRevenue, ccy)} / ${fmtMoney(m.securitizedNetCashFlow, ccy)} |`,
    `| Annual Interest / Scheduled Amort / Total P&I DS | ${fmtMoney(m.annualInterestExpense, ccy)} / ${fmtMoney(m.scheduledAmortization, ccy)} / ${fmtMoney(m.totalPiDebtService, ccy)} |`,
    `| P&I DSCR / IO DSCR | ${fmtMult(m.piDscr)} / ${fmtMult(m.ioDscr)} |`,
    `| Total WBS Notes Par / Senior WBS Leverage (Debt/SNCF) | ${fmtMoney(m.totalWbsNotesPar, ccy)} / ${fmtMult(m.seniorWbsLeverage)} |`,
    `| Interest Reserve (IRA) Required / Funded | ${fmtMoney(m.interestReserveRequired, ccy)} / ${fmtMoney(m.interestReserveFunded, ccy)} |`,
    `| Years to ARD / Top Franchisee Concentration | ${m.yearsToArd !== undefined ? `${m.yearsToArd.toFixed(1)} yrs` : "—"} / ${fmtPct(m.topFranchiseeConcentrationPct)} |`,
    `| Tranche Count / Schedule Total Par | ${m.trancheCount} / ${fmtMoney(m.scheduleTotalPar, ccy)} |`,
    "",
    `## Deterministic WBS Proofs (${report.checks.length} Checks)`,
    "",
    "| ID | Category | Proof | Expected | Actual | Status | Cells |",
    "| --- | --- | --- | --- | --- | --- | --- |",
  ];

  const fmtVal = (v: number | undefined, unit: FranchiseWbsCheck["unit"], uCcy?: string): string => {
    if (v === undefined) return "—";
    if (unit === "MONEY") return fmtMoney(v, uCcy ?? ccy);
    if (unit === "PCT") return fmtPct(v);
    if (unit === "MULTIPLE") return fmtMult(v);
    if (unit === "YEARS") return `${v.toFixed(1)} yrs`;
    return String(v);
  };

  for (const c of report.checks) {
    const refsStr =
      c.refs.length > 0
        ? c.refs
            .slice(0, 4)
            .map((r) => `${escapeMd(r.sheet)}!${escapeMd(r.address)}`)
            .join(", ")
        : "—";
    lines.push(
      `| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | ${escapeMd(fmtVal(c.expectedValue, c.unit, c.currency))} | ${escapeMd(fmtVal(c.actualValue, c.unit, c.currency))} | **${c.status}** | ${refsStr} |`,
    );
  }

  if (report.tranches.length > 0) {
    lines.push(
      "",
      `## Multi-Series WBS Notes & VFN Schedule (${report.tranches.length} Tranches)`,
      "",
      "| Tranche | Class | Par Outstanding | Coupon (%) | Annual Interest | Scheduled Amort | ARD Year |",
      "| --- | --- | --- | --- | --- | --- | --- |",
    );
    for (const t of report.tranches) {
      lines.push(
        `| ${escapeMd(t.trancheName)} | ${escapeMd(t.trancheClass ?? "—")} | ${fmtMoney(t.parOutstanding, ccy)} | ${fmtPct(t.couponPct)} | ${fmtMoney(t.annualInterest, ccy)} | ${fmtMoney(t.scheduledAmort, ccy)} | ${t.ardYear ?? "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }

  return lines.join("\n") + "\n";
}
