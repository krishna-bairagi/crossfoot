import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface SportsStadiumAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Stadium / Franchise Debt LTV (% of Enterprise Value). Default 45.0% (Hard League Cap Breach > 65.0%). */
  maxStadiumLtvPct?: number;
  /** Minimum Stadium Debt Service Coverage Ratio (DSCR). Default 1.50x (Hard Lock-Up / Default Breach < 1.15x). */
  minStadiumDscrX?: number;
  /** Maximum Player Payroll / Total Revenue Ratio (%). Default 55.0% (Hard Sustainability Breach > 75.0%). */
  maxPayrollRevPct?: number;
  /** Minimum Remaining Weighted-Average Broadcast/Media Contract Term (Years). Default 5.0 yrs (Hard Renewal Cliff < 2.0 yrs). */
  minMediaContractYrs?: number;
  currency?: string;
}

export type SportsStadiumCheckKind =
  | "STAD_REVENUE_PAYROLL"
  | "STAD_COVERAGE_LEVERAGE"
  | "STAD_MEDIA_OPERATIONS"
  | "STAD_CONTRACT_SCHEDULE"
  | "STAD_FORMULA_INTEGRITY";

export interface SportsStadiumCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface SportsStadiumCheck {
  id: string;
  kind: SportsStadiumCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "YEARS" | "MONTHS" | "COUNT";
  detail: string;
  refs: SportsStadiumCellRef[];
}

export interface SportsMediaContractRow {
  contractName: string;
  counterparty?: string;
  rightsCategory?: string;
  remainingYrs?: number;
  annualValue?: number;
  totalValue?: number;
  tableIdx?: number;
  ref?: SportsStadiumCellRef;
  annRef?: SportsStadiumCellRef;
}

export interface SportsStadiumMetrics {
  broadcastRightsRev?: number;
  matchdayTicketingRev?: number;
  premiumSuitesPslRev?: number;
  sponsorshipNamingRev?: number;
  totalFranchiseRev?: number;
  broadcastSharePct?: number;
  playerPayroll?: number;
  stadiumOpex?: number;
  franchiseEbitda?: number;
  payrollToRevPct?: number;
  pledgedCashFlow?: number;
  annualDebtService?: number;
  stadiumDscrX?: number;
  totalStadiumDebt?: number;
  franchiseEv?: number;
  stadiumLtvPct?: number;
  debtToEbitdaX?: number;
  mediaContractTermYrs?: number;
  dsraBalance?: number;
  dsraCoverageMonths?: number;
  attendanceOccupancyPct?: number;
  contractCount: number;
  scheduleSumAnnualValue?: number;
  maxBroadcasterSharePct?: number;
  stadScore: number;
  stadGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface SportsStadiumReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SportsStadiumMetrics;
  contracts: SportsMediaContractRow[];
  checks: SportsStadiumCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: SportsStadiumCellRef;
  rawText?: string;
}

const STAD_PRIMARY_ANCHOR_RE =
  /\bstadium[\s-]+(?:financing|bond|debt|revenue|dscr|ltv|opex)\b|\bbroadcast[\s-]+rights?\b|\bsports[\s-]+(?:media|franchise|arena)\b|\bplayer\s+payroll\b|\bpremium\s+suites?\b|\bnaming\s+rights?\b|\bpsl\s+revenue\b|\bmatchday\s+(?:&|and)?\s*ticketing\b/i;

const STAD_ANCHOR_PATTERNS: RegExp[] = [
  /\bstadium[\s-]+(?:financing|bond|debt|revenue|dscr|ltv|opex)\b|\barena[\s-]+(?:financing|bond|debt)\b/i,
  /\bbroadcast[\s-]+(?:&|and)?\s*(?:media\s+)?rights?\b|\bmedia\s+rights?\s+(?:revenue|contract|term)\b/i,
  /\bmatchday\s+(?:&|and)?\s*ticketing\b|\bgate\s+receipts?\b|\bpremium\s+suites?\b|\bpsl\b/i,
  /\bsponsorship\s+(?:&|and)?\s*naming\s+rights?\b|\bnaming\s+rights?\b/i,
  /\bplayer\s+payroll\b|\bpayroll[\s-]+to[\s-]+revenue\b|\bteam\s+payroll\b/i,
  /\bfranchise\s+(?:enterprise\s+value|ev|ebitda|revenue)\b|\bpledged\s+stadium\s+cash\s+flow\b/i,
  /\bstadium\s+dscr\b|\bstadium\s+ltv\b|\bdsra\b/i,
  /\battendance\b|\bsuite\s+occupancy\b|\bseason\s+ticket\b/i,
];

const NON_STAD_EXCLUSION_PATTERNS: RegExp[] = [
  /\bexport[\s-]+credit\b|\boecd\s+(?:arrangement|cirr)\b|\bus\s+exim\b|\beuler\s+hermes\b/i,
  /\blife[\s-]+settlements?\b|\blongevity[\s-]+swap\b|\ba\/e\s+mortality\b/i,
  /\bmusic[\s-]+catalog\b|\bnet\s+publisher'?s?\s+share\b|\bstreaming\s+royalt(?:y|ies)\b/i,
  /\bequipment[\s-]+lease\b|\bfleet[\s-]+finance\b|\baggregate\s+securitization\s+value\b/i,
  /\blitigation\s+(?:finance|funding|portfolio)\b|\bmortgage[\s-]+servicing\s+rights?\b|\bautocall(?:able)?\b/i,
  /\btimberland\b|\btimo\b|\bcatastrophe\s+bond\b|\bstudent\s+loan\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bpharma\s+royalt|\brnpv\b|\bsaas\s+arr\b|\bproof[\s-]+of[\s-]+reserves\b|\bfilm\s+library\b|\bfranchise\s+wbs\b/i,
];

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function ccySymbol(ccy: string): string {
  if (ccy === "USD") return "$";
  if (ccy === "EUR") return "€";
  if (ccy === "GBP") return "£";
  if (ccy === "JPY") return "¥";
  if (ccy === "CAD") return "C$";
  if (ccy === "AUD") return "A$";
  if (ccy === "NZD") return "NZ$";
  if (ccy === "HKD") return "HK$";
  if (ccy === "SGD") return "S$";
  return `${ccy} `;
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  if (a >= 1e12) return `${neg ? "-" : ""}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${neg ? "-" : ""}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${neg ? "-" : ""}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${neg ? "-" : ""}${sym}${(a / 1e3).toFixed(2)}K`;
  return `${neg ? "-" : ""}${sym}${isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2)}`;
}

function fmtPct(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—";
}

function fmtMult(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—";
}

function fmtYrs(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} yrs` : "—";
}

function fmtMos(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} mos` : "—";
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€|\beuros?\b/i.test(text)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\s+sterling\b/i.test(text)) return "GBP";
  if (/\bCHF\b|\bswiss\s+francs?\b/i.test(text)) return "CHF";
  if (/\bJPY\b|¥|\byen\b/i.test(text)) return "JPY";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bUSD\b|\$|\bu\.?s\.?\s*dollars?\b/i.test(text)) return "USD";
  return fallback;
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  return "";
}

function isExcelNumericPercentFormat(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v !== "number") return false;
  return (cell.numFmt ?? "").toLowerCase().includes("%");
}

function isLiteralPercentString(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" && /%/.test(v);
}

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
  isMonthsUnit: boolean;
  isYearsUnit: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined, allowDurationOrMult = false): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    if (allowDurationOrMult) {
      const xM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
      if (xM) {
        const n = Number(xM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
      }
      const yrM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:y|yr|yrs|years?)$/i);
      if (yrM) {
        const n = Number(yrM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: true };
      }
      const moM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
      if (moM) {
        const n = Number(moM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: true, isYearsUnit: false };
      }
    }
    const p = parseFinancialNumber(s, { locale: "US" });
    if (p) {
      const raw = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(raw)) {
        return { value: raw, inlineSuffixScaled: p.scaleMultiplier > 1n, isBps: p.isBps, isMonthsUnit: false, isYearsUnit: false };
      }
    }
  }
  return null;
}

function detectLabelScale(label: string): number | undefined {
  const b = detectScaleBanner(label);
  if (b !== undefined && b > 1n) return Number(b);
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:k|thousands?|000s?)\s*\)/i.test(label)) return 1_000;
  if (/\(\s*(?:in\s+)?(?:actual\s+)?(?:dollars?|usd|eur|gbp|chf|cad|aud|jpy|exact)\s*\)/i.test(label)) return 1;
  // RT174-13: Delimited bare currency-scale suffixes like "Metro Stadium Financing — $M" (never after digit or "/")
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:bn|b)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:bn|b)\b/i.test(label)) return 1_000_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:mm|mn|m)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:mm|mn|m)\b/i.test(label)) return 1_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*k(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*k\b/i.test(label)) return 1_000;
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): number | undefined {
  const nameSc = detectLabelScale(sheet.name);
  if (nameSc !== undefined) return nameSc;
  for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
    for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
      const txt = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!txt) continue;
      if (c === 1 && matchStadField(txt) && r === 1) {
        const inline = detectLabelScale(txt);
        if (inline !== undefined) return inline;
        continue;
      }
      const sc = detectLabelScale(txt);
      if (sc !== undefined) return sc;
    }
  }
  return undefined;
}

function scaleMoneyValue(rawVal: number, label: string, cellRaw: string, sheetScale: number, inlineScaled: boolean): number {
  if (inlineScaled) return rawVal;
  const lblSc = detectLabelScale(label);
  if (lblSc !== undefined) return rawVal * lblSc;
  const cellSc = detectLabelScale(cellRaw);
  if (cellSc !== undefined) return rawVal * cellSc;
  return rawVal * sheetScale;
}

function normalizePctValue(rawVal: number, excelPctFmt: boolean, litPctStr: boolean, isBps: boolean, usesDecimalRatio: boolean): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  if (usesDecimalRatio && Math.abs(rawVal) <= 2.5) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "broadcastRightsRev"
  | "matchdayTicketingRev"
  | "premiumSuitesPslRev"
  | "sponsorshipNamingRev"
  | "totalFranchiseRev"
  | "broadcastSharePct"
  | "playerPayroll"
  | "stadiumOpex"
  | "franchiseEbitda"
  | "payrollToRevPct"
  | "pledgedCashFlow"
  | "annualDebtService"
  | "stadiumDscrX"
  | "totalStadiumDebt"
  | "franchiseEv"
  | "stadiumLtvPct"
  | "debtToEbitdaX"
  | "mediaContractTermYrs"
  | "dsraBalance"
  | "dsraCoverageMonths"
  | "attendanceOccupancyPct";

const MONEY_KEYS = new Set<FieldKey>([
  "broadcastRightsRev",
  "matchdayTicketingRev",
  "premiumSuitesPslRev",
  "sponsorshipNamingRev",
  "totalFranchiseRev",
  "playerPayroll",
  "stadiumOpex",
  "franchiseEbitda",
  "pledgedCashFlow",
  "annualDebtService",
  "totalStadiumDebt",
  "franchiseEv",
  "dsraBalance",
]);

const PCT_KEYS = new Set<FieldKey>([
  "broadcastSharePct",
  "payrollToRevPct",
  "stadiumLtvPct",
  "attendanceOccupancyPct",
]);

function matchStadField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 120) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|mix|occupancy)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve(?!\s+coverage)|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost)\b|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|jpy)/i.test(l);
  // RT174-08: Guard monetary lines from non-monetary reserve/escrow/duration suffixes (except DSRA itself)
  const hasNonMoneyLineGuard =
    /\b(?:reserve|escrow|cushion|shortfall|term|tenor|years?|yrs?|months?|mos?|ratio|dscr|interest|coupon|yield|maturity|rating|spread)\b/i.test(l);

  // Ratio / Multiple / Duration fields FIRST (ZERO trailing \b after ) or %!)
  if (/\b(?:broadcast(?:ing)?(?:\s+rights?)?|media[\s-]+rights?)\s+(?:revenue\s+)?(?:share|mix)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "broadcastSharePct" };
  }
  if (/\b(?:player\s+)?payroll(?:[\s-]+(?:to|\/)[\s-]+|\s*(?:%|pct|percent)\s+of\s+)(?:total\s+)?rev(?:enue)?(?:\s*(?:\(\s*%\s*\)|%|(?:ratio|pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "payrollToRevPct" };
  }
  if (/\b(?:stadium|arena|franchise)\s+ltv(?:\s*(?:\(\s*%\s*\)|%|(?:ratio|pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "stadiumLtvPct" };
  }
  if (/\b(?:(?:stadium|arena)\s+)?(?:attendance|suite\s+occupancy|capacity\s+utilization)(?:\s+(?:rate|ratio))?(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "attendanceOccupancyPct" };
  }
  if (/\b(?:(?:stadium(?:\s+bond)?|arena(?:\s+bond)?|project|franchise)\s+dscr|debt\s+service\s+coverage\s+ratio)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "stadiumDscrX" };
  }
  if (/\b(?:(?:stadium\s+|franchise\s+)?debt\s*(?:\/|to)\s*ebitda|net\s+leverage)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "debtToEbitdaX" };
  }
  if (/\b(?:(?:remaining\s+|wa\s+|weighted[\s-]+avg\.?\s+)?(?:broadcast|media)[\s-]+(?:rights?\s+)?(?:(?:remaining\s+)?(?:contract\s+)?|contract\s+remaining\s+)(?:term|tenor)|years?\s+remaining\s+on\s+media\s+rights?)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "mediaContractTermYrs" };
  }
  if (/\b(?:dsra\s+(?:coverage|runway|months?)|debt\s+service\s+reserve\s+(?:coverage|months?))\b/i.test(l) && !hasMonetarySuffix && !/\bratio\b|\(\s*x\s*\)/i.test(l)) {
    return { key: "dsraCoverageMonths" };
  }

  // Monetary fields (RT174-01: dsraBalance BEFORE totalStadiumDebt so "Stadium Bond DSRA" is never hijacked!)
  if (/\b(?:dsra(?:\s+balance)?|debt\s+service\s+reserve\s+account(?:\s+balance)?)\b/i.test(l) && !hasPctOrBps && !/\b(?:coverage|months?|mos|dscr)\b/i.test(l)) {
    return { key: "dsraBalance" };
  }
  if (/\b(?:broadcast\s*(?:&|and)?\s*media\s+rights?(?:\s+rev(?:enue)?)?|media\s+rights?\s+rev(?:enue)?|broadcast\s+rights?(?:\s+rev(?:enue)?)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "broadcastRightsRev" };
  }
  if (/\b(?:matchday\s*(?:&|and)?\s*ticketing(?:\s+rev(?:enue)?)?|matchday\s+rev(?:enue)?|gate\s+receipts?(?:\s+rev(?:enue)?)?|ticketing\s+rev(?:enue)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "matchdayTicketingRev" };
  }
  if (/\b(?:(?:premium|luxury)\s+suites?\s*(?:&|and)?\s*psl(?:\s+rev(?:enue)?)?|(?:premium|luxury)\s+suites?(?:\s+rev(?:enue)?)?|club\s+seats?\s*(?:&|and)?\s*suites?|psl(?:\s+rev(?:enue)?)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "premiumSuitesPslRev" };
  }
  if (/\b(?:sponsorship\s*(?:&|and)?\s*naming\s+rights?(?:\s+rev(?:enue)?)?|naming\s+rights?(?:\s+rev(?:enue)?)?|commercial\s+sponsorship|sponsorship\s+rev(?:enue)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "sponsorshipNamingRev" };
  }
  if (/\b(?:total\s+(?:franchise|stadium|club|sports)\s+rev(?:enue)?|total\s+rev(?:enue)?|(?:franchise|stadium)\s+rev(?:enue)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalFranchiseRev" };
  }
  if (/\b(?:player\s+payroll|team\s+payroll|total\s+player\s+compensation)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "playerPayroll" };
  }
  if (/\b(?:stadium\s+(?:operating\s+expenses?|opex)|arena\s+(?:operating\s+expenses?|opex)|gameday\s+opex)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "stadiumOpex" };
  }
  if (/\b(?:(?:franchise|stadium|club)\s+ebitda|adjusted\s+ebitda|ebitda)\b/i.test(l) && !hasPctOrBps && !/\bdebt\s*(?:\/|to)\s*ebitda\b/i.test(l) && !hasNonMoneyLineGuard) {
    return { key: "franchiseEbitda" };
  }
  if (/\b(?:pledged\s+(?:stadium\s+)?cash\s+flow|(?:net\s+)?pledged\s+revenues?|cfads)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "pledgedCashFlow" };
  }
  if (/\b(?:annual\s+debt\s+service|total\s+(?:stadium\s+)?debt\s+service|scheduled\s+debt\s+service)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "annualDebtService" };
  }
  if (
    /\b(?:total\s+(?:stadium|arena|franchise)\s+debt|(?:stadium|arena)\s+(?:bonds?(?!\s+(?:dscr|dsra|interest|coupon|yield|maturity|tenor|rating|coverage|ratio|spread|reserve|escrow|margin|fee|service)\b)|facility\s+debt|debt)|total\s+debt)(?!\s+service\b)\b/i.test(l) &&
    !hasPctOrBps &&
    !hasNonMoneyLineGuard &&
    !/\b(?:dsra|dscr|service|interest|coupon|yield|maturity|tenor|rating|coverage|spread|margin|fee)\b/i.test(l)
  ) {
    return { key: "totalStadiumDebt" };
  }
  if (/\b(?:franchise\s+(?:enterprise\s+value|valuation|ev)|stadium\s+(?:appraised\s+value|valuation)|enterprise\s+value)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "franchiseEv" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|contract|media|stadium|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  contracts: SportsMediaContractRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: SportsStadiumCellRef[];
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: SportsStadiumAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const contracts: SportsMediaContractRow[] = [];
  const formulaErrors: SportsStadiumCellRef[] = [];
  const warnings: string[] = [];
  let periodLabel = "Current";
  let currency = opts.currency?.toUpperCase() || "";
  let allText = `${wb.fileName} `;
  let structuralText = "";
  let hiddenSkipped = 0;
  let staleCount = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) {
      hiddenSkipped++;
      continue;
    }
    allText += `${sheet.name} `;
    structuralText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
      if (s && ((cell.row <= 3 && s.length <= 160) || (cell.col === 1 && s.length <= 100))) {
        structuralText += `${s} `;
      }
    }
  }
  if (hiddenSkipped > 0) {
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Sports-Media / Stadium extraction.`);
  }
  const anchorHits = STAD_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = STAD_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitStadTitle = /\bstadium[\s-]+(?:financing|bond)\b|\bsports[\s-]+(?:media|franchise)\b|\bbroadcast[\s-]+rights?\s+securitiz/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_STAD_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitStadTitle;
  if (!currency) currency = detectCurrency(allText, "USD");

  let primarySheetScale = 1;
  for (const s of wb.sheets) {
    if (s.hidden) continue;
    const sc = detectSheetScale(s);
    if (sc !== undefined && sc > 1) {
      primarySheetScale = sc;
      break;
    }
  }

  const seenConSigs = new Set<string>();
  let conTblIdx = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale ?? primarySheetScale;
    const maxR = sheet.rowCount;
    const maxC = sheet.colCount;

    for (const cell of sheet.cells.values()) {
      const errVal = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof errVal === "string" && /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA)$/.test(errVal);
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: String(errVal ?? "ERROR"), sourceKind: "xlsx" });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchStadField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const explicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (explicitPct) {
          if (Math.abs(meta.value) >= 1.5 && Math.abs(meta.value) <= 500) wholeVotes++;
        } else if (Math.abs(meta.value) > 0 && Math.abs(meta.value) < 1.0) decVotes++;
        else if (Math.abs(meta.value) >= 1.0 && Math.abs(meta.value) <= 500) wholeVotes++;
        break;
      }
    }
    const sheetUsesDec = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|Season\s*20\d\d)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchStadField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const allowDur = matched.key === "stadiumDscrX" || matched.key === "debtToEbitdaX" || matched.key === "mediaContractTermYrs" || matched.key === "dsraCoverageMonths";
        const meta = getNumericCellMeta(cell, allowDur);
        if (!meta) continue;
        if (r === 1 && sheetScale === 1 && ownScale === undefined && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }
        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPct = /%|\b(?:pct|percent)\b/i.test(label);
          const labelBps = !excelPct && !litPct && /\(\s*bps\s*\)|\bbps\b/i.test(label);
          if (explicitPct && !excelPct && !litPct && !meta.isBps && !labelBps && val > 0 && val <= 1) {
            warnings.push(
              `Unformatted decimal (${val}) next to percentage label "${label}" at ${sheet.name}!${addr} — treated as literal ${val}%; format cell as '%' if ${(val * 100).toFixed(1)}% was intended.`,
            );
          }
          val = normalizePctValue(val, excelPct, litPct, meta.isBps || labelBps, explicitPct ? false : sheetUsesDec);
        } else if (matched.key === "mediaContractTermYrs") {
          if (meta.isMonthsUnit || /\(\s*(?:mos?|months?)\s*\)/i.test(label)) val = val / 12;
        } else if (matched.key === "dsraCoverageMonths") {
          if ((meta.isYearsUnit || /\(\s*(?:yrs?|years?)\s*\)/i.test(label)) && !meta.isMonthsUnit) val = val * 12;
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Broadcast / Media Rights & Naming-Rights Contract Schedule
    for (let r = 1; r <= maxR; r++) {
      let conCol = -1;
      let cpCol = -1;
      let catCol = -1;
      let termCol = -1;
      let termHdr = "";
      let annCol = -1;
      let totCol = -1;
      let annHdr = "";
      let totHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (conCol < 0 && /^(?:(?:media|broadcast|rights|naming|sponsorship)\s+)?(?:contract(?:\s+name)?|agreement|rights\s+package|package|deal)$/i.test(h)) conCol = c;
        else if (cpCol < 0 && /^(?:broadcaster|network|partner|counterparty|sponsor|media\s+partner)(?:\s*\/\s*(?:broadcaster|network|partner|counterparty|sponsor))?$/i.test(h)) cpCol = c;
        else if (catCol < 0 && /^(?:(?:rights|media)\s+)?(?:category|type|tier)$/i.test(h)) catCol = c;
        else if (termCol < 0 && /\b(?:remaining\s+term|term|tenor|years?\s+left)\b/i.test(h)) {
          termCol = c;
          termHdr = h;
        } else if (annCol < 0 && /\b(?:annual\s+(?:value|fee|revenue|rights|payout)|aav|annual\s+payment)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          annCol = c;
          annHdr = h;
        } else if (totCol < 0 && /\b(?:total\s+(?:contract\s+)?value|remaining\s+value|tcv)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          totCol = c;
          totHdr = h;
        }
      }

      if (conCol > 0 && annCol > 0) {
        const parsed: SportsMediaContractRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(conCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const annAddr = `${colToLetter(annCol)}${rr}`;
          const annCell = sheet.cells.get(annAddr);
          const annMeta = getNumericCellMeta(annCell);
          if (!annMeta) continue;
          const annualValue = scaleMoneyValue(annMeta.value, annHdr, parseCellRawString(annCell), sheetScale, annMeta.inlineSuffixScaled);
          let totalValue: number | undefined;
          if (totCol > 0) {
            const tc = sheet.cells.get(`${colToLetter(totCol)}${rr}`);
            const tm = getNumericCellMeta(tc);
            if (tm) totalValue = scaleMoneyValue(tm.value, totHdr, parseCellRawString(tc), sheetScale, tm.inlineSuffixScaled);
          }
          let remainingYrs: number | undefined;
          if (termCol > 0) {
            const tm = getNumericCellMeta(sheet.cells.get(`${colToLetter(termCol)}${rr}`), true);
            if (tm && tm.value > 0) {
              const inMos = /\(\s*(?:mos?|months?)\s*\)|\b(?:mos?|months?)\b/i.test(termHdr);
              remainingYrs = tm.isYearsUnit ? tm.value : tm.isMonthsUnit || inMos ? tm.value / 12 : tm.value;
            }
          }
          const annRef: SportsStadiumCellRef = { sheet: sheet.name, address: annAddr, label: `${nm} Annual Value`, sourceKind: "xlsx" };
          parsed.push({
            contractName: nm,
            counterparty: cpCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(cpCol)}${rr}`)) || undefined : undefined,
            rightsCategory: catCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(catCol)}${rr}`)) || undefined : undefined,
            remainingYrs,
            annualValue,
            totalValue,
            tableIdx: conTblIdx,
            ref: annRef,
            annRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.contractName.toLowerCase()}:${Math.round(x.annualValue ?? 0)}`).sort().join("|");
          if (!seenConSigs.has(sig)) {
            seenConSigs.add(sig);
            contracts.push(...parsed);
            conTblIdx++;
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, contracts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: SportsStadiumAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const contracts: SportsMediaContractRow[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let structuralText = "";
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) {
      allText += `${r.label} `;
      if (r.label.length <= 100) structuralText += `${r.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} `;
    if (nc.label.length <= 100) structuralText += `${nc.label} `;
  }
  const anchorHits = STAD_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = STAD_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitStadTitle = /\bstadium[\s-]+(?:financing|bond)\b|\bsports[\s-]+(?:media|franchise)\b|\bbroadcast[\s-]+rights?\s+securitiz/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_STAD_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitStadTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d)\b/i);
  if (pm) periodLabel = pm[1]!;

  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const tableCtx = `${t.title ?? ""} ${headers[0] ?? ""}`;
    const isNonContractSchedule = /\b(?:maintenance|opex|operating\s+expense|capex|debt\s+service|payroll|utilities|amortization)\b/i.test(tableCtx);
    const hasConHeader =
      headers.some((h) => /^(?:(?:media|broadcast|rights|naming|sponsorship)\s+)?(?:contract(?:\s+name)?|agreement|rights\s+package|package|deal)$/i.test(h)) ||
      /\b(?:media|broadcast|rights|sponsorship|naming)\b/i.test(t.title ?? "");
    const cpCol = headers.findIndex((h) => /^(?:broadcaster|network|partner|counterparty|sponsor|media\s+partner)(?:\s*\/\s*(?:broadcaster|network|partner|counterparty|sponsor))?$/i.test(h));
    const catCol = headers.findIndex((h) => /^(?:(?:rights|media)\s+)?(?:category|type|tier)$/i.test(h));
    const termCol = headers.findIndex((h) => /\b(?:remaining\s+term|term|tenor|years?\s+left)\b/i.test(h));
    const annCol = headers.findIndex((h) => /\b(?:annual\s+(?:value|fee|revenue|rights|payout)|aav|annual\s+payment)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const totCol = headers.findIndex((h) => /\b(?:total\s+(?:contract\s+)?value|remaining\s+value|tcv)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    if (annCol >= 0 && hasConHeader && !isNonContractSchedule) {
      const explicitAnnSc = detectLabelScale(headers[annCol]!);
      const explicitTotSc = totCol >= 0 ? detectLabelScale(headers[totCol]!) : undefined;
      const parsed: SportsMediaContractRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const ac = row.cells.find((c) => c.colIndex === annCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!ac) continue;
        let annualValue: number;
        if (ac.scaleSource === "banner" && explicitAnnSc !== undefined && explicitAnnSc !== tblScale) {
          annualValue = (Number(ac.parsed.displayedValueMicro) / 1_000_000) * explicitAnnSc;
        } else {
          annualValue = Number(ac.parsed.valueMicro) / 1_000_000;
          if (ac.parsed.scaleMultiplier <= 1n) annualValue = scaleMoneyValue(annualValue, headers[annCol]!, ac.rawText, tblScale, false);
        }
        let totalValue: number | undefined;
        if (totCol >= 0) {
          const tc = row.cells.find((c) => c.colIndex === totCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
          if (tc) {
            if (tc.scaleSource === "banner" && explicitTotSc !== undefined && explicitTotSc !== tblScale) {
              totalValue = (Number(tc.parsed.displayedValueMicro) / 1_000_000) * explicitTotSc;
            } else {
              totalValue = Number(tc.parsed.valueMicro) / 1_000_000;
              if (tc.parsed.scaleMultiplier <= 1n) totalValue = scaleMoneyValue(totalValue, headers[totCol]!, tc.rawText, tblScale, false);
            }
          }
        }
        let remainingYrs: number | undefined;
        if (termCol >= 0) {
          const termCell = row.cells.find((c) => c.colIndex === termCol && c.parsed);
          if (termCell) {
            const rawT = Number(termCell.parsed.displayedValueMicro) / 1_000_000;
            if (Number.isFinite(rawT) && rawT > 0) {
              const inMos = /\(\s*(?:mos?|months?)\s*\)|\b(?:mos?|months?)\b/i.test(headers[termCol]!);
              remainingYrs = inMos ? rawT / 12 : rawT;
            }
          }
        }
        const cpCell = cpCol >= 0 ? row.cells.find((c) => c.colIndex === cpCol) : undefined;
        const catCell = catCol >= 0 ? row.cells.find((c) => c.colIndex === catCol) : undefined;
        const annRef: SportsStadiumCellRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${annCol + 1}`, label: `${lbl} Annual Value`, sourceKind: "pdf" };
        parsed.push({
          contractName: lbl,
          counterparty: cpCell?.rawText.trim() || undefined,
          rightsCategory: catCell?.rawText.trim() || undefined,
          remainingYrs,
          annualValue,
          totalValue,
          tableIdx: pdfTblIdx,
          ref: annRef,
          annRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.contractName.toLowerCase()}:${Math.round(x.annualValue ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          contracts.push(...parsed);
          pdfTblIdx++;
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchStadField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || !c0.parsed || c0.parsed.isPercent || c0.parsed.isBps) continue;
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        if (Math.abs(rawV) >= 1.5 && Math.abs(rawV) <= 500) pdfWhole++;
        continue;
      }
      if (Math.abs(rawV) > 0 && Math.abs(rawV) < 1.0) pdfDec++;
      else if (Math.abs(rawV) >= 1.0 && Math.abs(rawV) <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec > pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchStadField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isMoney = MONEY_KEYS.has(matched.key);
      const cand = row.cells.find((c) => {
        if (!c.parsed) return false;
        return isMoney
          ? !c.parsed.isPercent && !c.parsed.isBps
          : !(c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps);
      });
      if (!cand) continue;
      const explicitSc = isMoney ? detectLabelScale(row.label) : undefined;
      let v: number;
      if (isMoney && cand.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
        v = (Number(cand.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
      } else {
        v = Number((!isMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
        if (isMoney && cand.parsed.scaleMultiplier <= 1n) {
          v = scaleMoneyValue(v, row.label, cand.rawText, tblScale, false);
        }
      }
      if (!isMoney && PCT_KEYS.has(matched.key)) {
        const explicitPct = /%|\b(?:pct|percent)\b/i.test(row.label);
        const labelBps = !cand.parsed.isPercent && /\(\s*bps\s*\)|\bbps\b/i.test(row.label);
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps || labelBps, explicitPct ? false : pdfUsesDec);
      } else if (matched.key === "mediaContractTermYrs" && /\(\s*(?:mos?|months?)\s*\)/i.test(row.label)) {
        v = v / 12;
      } else if (matched.key === "dsraCoverageMonths" && /\(\s*(?:yrs?|years?)\s*\)/i.test(row.label)) {
        v = v * 12;
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  return { fields, contracts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runSportsStadiumAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: SportsStadiumAuditOptions = {},
): SportsStadiumReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 10_000));
  const pctTol = Math.max(0.05, Math.min(5.0, finiteOpt(opts.pctTolerance, 0.35)));
  const maxStadiumLtvPct = Math.max(15, Math.min(75, finiteOpt(opts.maxStadiumLtvPct, 45.0)));
  const minStadiumDscrX = Math.max(1.1, Math.min(3.5, finiteOpt(opts.minStadiumDscrX, 1.5)));
  const maxPayrollRevPct = Math.max(25, Math.min(85, finiteOpt(opts.maxPayrollRevPct, 55.0)));
  const minMediaContractYrs = Math.max(1, Math.min(15, finiteOpt(opts.minMediaContractYrs, 5.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, contracts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const emptyReport = (reason: string): SportsStadiumReport => ({
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus: "INCOMPLETE",
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    metrics: { contractCount: 0, stadScore: 0, stadGrade: "N/A" },
    contracts: [],
    checks: [],
    warnings: [...warnings, reason],
  });

  if (hasExclusionSignal || !hasDomainAnchor || Object.keys(f).length < 2) {
    return emptyReport(
      "No Sports-Media, Stadium-Financing, or Broadcast-Rights Securitization schedule detected (requires >= 2 domain anchors such as Broadcast Rights, Matchday & Ticketing, Premium Suites / PSL, Player Payroll, Stadium DSCR / LTV, or Media Contract Term).",
    );
  }

  const checks: SportsStadiumCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "STAD-ERR",
      kind: "STAD_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors (#DIV/0!, #REF!, #VALUE!, #NAME?, #N/A, #NUM!)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} (${formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} ${e.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 8),
    });
  }

  const bcast = f.broadcastRightsRev?.value;
  const matchday = f.matchdayTicketingRev?.value;
  const suites = f.premiumSuitesPslRev?.value;
  const sponsor = f.sponsorshipNamingRev?.value;
  const totRev = f.totalFranchiseRev?.value;
  const repBcastSh = f.broadcastSharePct?.value;
  // RT174-02: Preserve exact sign (no silent Math.abs() masking) so negative payroll/opex/debtService/debt trigger STAD-NEG!
  const payroll = f.playerPayroll?.value;
  const opex = f.stadiumOpex?.value;
  const ebitda = f.franchiseEbitda?.value;
  const repPayPct = f.payrollToRevPct?.value;
  const pledgedCf = f.pledgedCashFlow?.value;
  const debtSvc = f.annualDebtService?.value;
  const repDscr = f.stadiumDscrX?.value;
  const debt = f.totalStadiumDebt?.value;
  const ev = f.franchiseEv?.value;
  const repLtv = f.stadiumLtvPct?.value;
  const repDebtEbitda = f.debtToEbitdaX?.value;
  const mediaTerm = f.mediaContractTermYrs?.value;
  const dsraBal = f.dsraBalance?.value;
  const repDsraMos = f.dsraCoverageMonths?.value;
  const occPct = f.attendanceOccupancyPct?.value;

  // STAD-NEG: Non-negative & bounded domain sanity guards (RT174-02: include payroll, opex, debtSvc, debt, debtToEbitdaX!)
  const negItems: Array<{ name: string; val: number; ref: SportsStadiumCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Broadcast Rights Revenue", f.broadcastRightsRev, false],
    ["Matchday & Ticketing Revenue", f.matchdayTicketingRev, false],
    ["Premium Suites & PSL Revenue", f.premiumSuitesPslRev, false],
    ["Sponsorship & Naming Rights", f.sponsorshipNamingRev, false],
    ["Total Franchise Revenue", f.totalFranchiseRev, true],
    ["Broadcast Share (%)", f.broadcastSharePct, false],
    ["Player Payroll", f.playerPayroll, false],
    ["Stadium OpEx", f.stadiumOpex, false],
    ["Payroll / Revenue (%)", f.payrollToRevPct, false],
    ["Annual Debt Service", f.annualDebtService, false],
    ["Stadium DSCR (x)", f.stadiumDscrX, false],
    ["Total Stadium Debt", f.totalStadiumDebt, false],
    ["Franchise Enterprise Value", f.franchiseEv, true],
    ["Stadium LTV (%)", f.stadiumLtvPct, false],
    ["Debt / EBITDA (x)", f.debtToEbitdaX, false],
    ["Media Contract Term (Yrs)", f.mediaContractTermYrs, false],
    ["DSRA Balance", f.dsraBalance, false],
    ["DSRA Coverage (Mos)", f.dsraCoverageMonths, false],
    ["Attendance / Suite Occupancy (%)", f.attendanceOccupancyPct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const [label, fld] of [
    ["Broadcast Share (%)", f.broadcastSharePct],
    ["Attendance / Suite Occupancy (%)", f.attendanceOccupancyPct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value > 105 && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const c of contracts) {
    if (c.annualValue !== undefined && c.annualValue < 0 && c.annRef) negItems.push({ name: `${c.contractName} Annual Value`, val: c.annualValue, ref: c.annRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "STAD-NEG",
      kind: "STAD_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & Stadium Domain Bounds (Revenues, EV, Term, DSRA & Occupancy)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // STAD-01A / STAD-01B: Total Franchise Revenue Bridge & Broadcast Share
  const revParts = [bcast, matchday, suites, sponsor].filter((x) => x !== undefined);
  if (totRev !== undefined && revParts.length >= 2) {
    const expRev = (bcast ?? 0) + (matchday ?? 0) + (suites ?? 0) + (sponsor ?? 0);
    const diff = Math.abs(totRev - expRev);
    const tol = Math.max(matDollars, Math.abs(totRev) * 0.002);
    checks.push({
      id: "STAD-01A",
      kind: "STAD_REVENUE_PAYROLL",
      category: "Stadium Revenue Bridge & Player Payroll Discipline",
      title: "Total Franchise Revenue = Broadcast + Matchday + Premium Suites/PSL + Sponsorship",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expRev,
      actualValue: totRev,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Revenue (${fmtMoney(totRev, currency)}) ties to stadium & broadcast revenue streams (${fmtMoney(expRev, currency)}).`
          : `STADIUM REVENUE BRIDGE BREAK: Reported (${fmtMoney(totRev, currency)}) vs sum of streams (${fmtMoney(expRev, currency)}).`,
      refs: [f.totalFranchiseRev!.ref, f.broadcastRightsRev?.ref, f.matchdayTicketingRev?.ref, f.premiumSuitesPslRev?.ref, f.sponsorshipNamingRev?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }
  const rawBcastSh = bcast !== undefined && totRev !== undefined && totRev > 0 ? (bcast / totRev) * 100 : undefined;
  const compBcastSh = rawBcastSh !== undefined && Number.isFinite(rawBcastSh) ? rawBcastSh : undefined;
  if (repBcastSh !== undefined && compBcastSh !== undefined) {
    const diff = Math.abs(repBcastSh - compBcastSh);
    checks.push({
      id: "STAD-01B",
      kind: "STAD_REVENUE_PAYROLL",
      category: "Stadium Revenue Bridge & Player Payroll Discipline",
      title: "Broadcast Revenue Share (%) = Broadcast Rights / Total Franchise Revenue",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compBcastSh,
      actualValue: repBcastSh,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Broadcast Mix (${fmtPct(repBcastSh)}) ties to ${fmtMoney(bcast, currency)} / ${fmtMoney(totRev, currency)} = ${fmtPct(compBcastSh)}.`
          : `BROADCAST MIX BREAK: Reported (${fmtPct(repBcastSh)}) vs computed ${fmtPct(compBcastSh)}.`,
      refs: [f.broadcastSharePct!.ref, f.broadcastRightsRev!.ref, f.totalFranchiseRev!.ref],
    });
  }

  // STAD-02A / STAD-02B / STAD-02: EBITDA Bridge & Player Payroll Discipline
  if (ebitda !== undefined && totRev !== undefined && (payroll !== undefined || opex !== undefined)) {
    const expEbitda = totRev - (payroll ?? 0) - (opex ?? 0);
    const diff = Math.abs(ebitda - expEbitda);
    const tol = Math.max(matDollars, Math.abs(totRev) * 0.002);
    checks.push({
      id: "STAD-02A",
      kind: "STAD_REVENUE_PAYROLL",
      category: "Stadium Revenue Bridge & Player Payroll Discipline",
      title: "Franchise EBITDA = Total Revenue − Player Payroll − Stadium OpEx",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expEbitda,
      actualValue: ebitda,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Franchise EBITDA (${fmtMoney(ebitda, currency)}) ties to Revenue (${fmtMoney(totRev, currency)}) − Payroll/OpEx (${fmtMoney(expEbitda, currency)}).`
          : `FRANCHISE EBITDA BREAK: Reported (${fmtMoney(ebitda, currency)}) vs Revenue − Payroll/OpEx (${fmtMoney(expEbitda, currency)}).`,
      refs: [f.franchiseEbitda!.ref, f.totalFranchiseRev!.ref, f.playerPayroll?.ref, f.stadiumOpex?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }
  const rawPayPct = payroll !== undefined && totRev !== undefined && totRev > 0 ? (payroll / totRev) * 100 : undefined;
  const compPayPct = rawPayPct !== undefined && Number.isFinite(rawPayPct) ? rawPayPct : undefined;
  if (repPayPct !== undefined && compPayPct !== undefined) {
    const diff = Math.abs(repPayPct - compPayPct);
    checks.push({
      id: "STAD-02B",
      kind: "STAD_REVENUE_PAYROLL",
      category: "Stadium Revenue Bridge & Player Payroll Discipline",
      title: "Player Payroll / Total Revenue (%) Reconciliation",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compPayPct,
      actualValue: repPayPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Payroll/Revenue (${fmtPct(repPayPct)}) ties to ${fmtMoney(payroll, currency)} / ${fmtMoney(totRev, currency)} = ${fmtPct(compPayPct)}.`
          : `PAYROLL RATIO BREAK: Reported (${fmtPct(repPayPct)}) vs computed ${fmtPct(compPayPct)}.`,
      refs: [f.payrollToRevPct!.ref, f.playerPayroll!.ref, f.totalFranchiseRev!.ref],
    });
  }
  const worstPayPct = repPayPct !== undefined && compPayPct !== undefined ? Math.max(repPayPct, compPayPct) : (compPayPct ?? repPayPct);
  if (worstPayPct !== undefined) {
    const st = worstPayPct > 75.0 ? "FAIL" : worstPayPct > maxPayrollRevPct ? "WARN" : "PASS";
    checks.push({
      id: "STAD-02",
      kind: "STAD_REVENUE_PAYROLL",
      category: "Stadium Revenue Bridge & Player Payroll Discipline",
      title: `Player Payroll / Revenue Cap (<= ${maxPayrollRevPct.toFixed(1)}% / Hard Sustainability Breach > 75.0%)`,
      status: st,
      expectedValue: maxPayrollRevPct,
      actualValue: worstPayPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Player Payroll (${fmtPct(worstPayPct)} of revenue) complies with league financial fair-play discipline (<= ${fmtPct(maxPayrollRevPct)}).`
          : st === "FAIL"
            ? `PAYROLL SUSTAINABILITY BREACH: Player Payroll (${fmtPct(worstPayPct)}) exceeds 75.0% UEFA/league cost-control ceiling.`
            : `Elevated Player Payroll: ${fmtPct(worstPayPct)} exceeds ${fmtPct(maxPayrollRevPct)} target cap.`,
      refs: [f.payrollToRevPct?.ref, f.playerPayroll?.ref, f.totalFranchiseRev?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }

  // STAD-03A / STAD-03: Stadium DSCR = Pledged Cash Flow (or EBITDA) / Annual Debt Service
  const cfForDscr = pledgedCf ?? ebitda;
  const cfRef = f.pledgedCashFlow?.ref ?? f.franchiseEbitda?.ref;
  const rawDscr = cfForDscr !== undefined && debtSvc !== undefined && debtSvc > 0 ? cfForDscr / debtSvc : undefined;
  const compDscr = rawDscr !== undefined && Number.isFinite(rawDscr) ? rawDscr : undefined;
  if (repDscr !== undefined && compDscr !== undefined) {
    const diff = Math.abs(repDscr - compDscr);
    checks.push({
      id: "STAD-03A",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: "Stadium DSCR (x) = Pledged Stadium Cash Flow / Annual Debt Service",
      status: diff <= 0.06 ? "PASS" : "FAIL",
      expectedValue: compDscr,
      actualValue: repDscr,
      unit: "MULT",
      detail:
        diff <= 0.06
          ? `Stadium DSCR (${fmtMult(repDscr)}) ties to ${fmtMoney(cfForDscr, currency)} / ${fmtMoney(debtSvc, currency)} = ${fmtMult(compDscr)}.`
          : `STADIUM DSCR BREAK: Reported (${fmtMult(repDscr)}) vs computed ${fmtMult(compDscr)}.`,
      refs: [f.stadiumDscrX!.ref, cfRef!, f.annualDebtService!.ref],
    });
  }
  const worstDscr = repDscr !== undefined && compDscr !== undefined ? Math.min(repDscr, compDscr) : (compDscr ?? repDscr);
  if (debt !== undefined && debt > 0 && debtSvc !== undefined && debtSvc === 0) {
    // RT174-07: Zero debt service while stadium debt > 0 is a missing/omitted debt-service defect!
    checks.push({
      id: "STAD-03",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: `Stadium Bond DSCR Floor (>= ${minStadiumDscrX.toFixed(2)}x / Hard Lock-Up < 1.15x)`,
      status: "FAIL",
      expectedValue: minStadiumDscrX,
      actualValue: 0,
      unit: "MULT",
      detail: `ZERO DEBT SERVICE WITH OUTSTANDING DEBT: Annual Debt Service is $0 while Total Stadium Debt is ${fmtMoney(debt, currency)} — DSCR cannot be validated.`,
      refs: [f.annualDebtService!.ref, f.totalStadiumDebt!.ref],
    });
  } else if (worstDscr !== undefined) {
    const st = worstDscr < 1.15 ? "FAIL" : worstDscr < minStadiumDscrX ? "WARN" : "PASS";
    checks.push({
      id: "STAD-03",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: `Stadium Bond DSCR Floor (>= ${minStadiumDscrX.toFixed(2)}x / Hard Lock-Up < 1.15x)`,
      status: st,
      expectedValue: minStadiumDscrX,
      actualValue: worstDscr,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `Stadium DSCR (${fmtMult(worstDscr)}) satisfies investment-grade arena bond coverage (>= ${fmtMult(minStadiumDscrX)}).`
          : st === "FAIL"
            ? `STADIUM DSCR LOCK-UP BREACH: Coverage (${fmtMult(worstDscr)}) fell below 1.15x cash-trap floor.`
            : `Tight Stadium Coverage: DSCR (${fmtMult(worstDscr)}) is below ${fmtMult(minStadiumDscrX)} target.`,
      refs: [f.stadiumDscrX?.ref, cfRef, f.annualDebtService?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }

  // STAD-04A / STAD-04 / STAD-04B: Franchise LTV & Debt / EBITDA
  const rawLtv = debt !== undefined && ev !== undefined && ev > 0 ? (debt / ev) * 100 : undefined;
  const compLtv = rawLtv !== undefined && Number.isFinite(rawLtv) ? rawLtv : undefined;
  if (repLtv !== undefined && compLtv !== undefined) {
    const diff = Math.abs(repLtv - compLtv);
    checks.push({
      id: "STAD-04A",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: "Stadium LTV (%) = Total Stadium Debt / Franchise Enterprise Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Stadium LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(ev, currency)} = ${fmtPct(compLtv)}.`
          : `STADIUM LTV BREAK: Reported (${fmtPct(repLtv)}) vs computed ${fmtPct(compLtv)}.`,
      refs: [f.stadiumLtvPct!.ref, f.totalStadiumDebt!.ref, f.franchiseEv!.ref],
    });
  }
  const worstLtv = repLtv !== undefined && compLtv !== undefined ? Math.max(repLtv, compLtv) : (compLtv ?? repLtv);
  if (worstLtv !== undefined) {
    const st = worstLtv > 65.0 ? "FAIL" : worstLtv > maxStadiumLtvPct ? "WARN" : "PASS";
    checks.push({
      id: "STAD-04",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: `Franchise / Stadium LTV Ceiling (<= ${maxStadiumLtvPct.toFixed(1)}% / Hard Breach > 65.0%)`,
      status: st,
      expectedValue: maxStadiumLtvPct,
      actualValue: worstLtv,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Stadium LTV (${fmtPct(worstLtv)}) is comfortably within league borrowing cap (<= ${fmtPct(maxStadiumLtvPct)}).`
          : st === "FAIL"
            ? `FRANCHISE LTV BREACH: Debt/EV (${fmtPct(worstLtv)}) exceeds 65.0% hard league debt ceiling.`
            : `Elevated Stadium LTV: ${fmtPct(worstLtv)} exceeds ${fmtPct(maxStadiumLtvPct)} target cap.`,
      refs: [f.stadiumLtvPct?.ref, f.totalStadiumDebt?.ref, f.franchiseEv?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }
  const rawDebtEbitda = debt !== undefined && ebitda !== undefined && ebitda > 0 ? debt / ebitda : undefined;
  const compDebtEbitda = rawDebtEbitda !== undefined && Number.isFinite(rawDebtEbitda) ? rawDebtEbitda : undefined;
  // RT174-07: Reconcile reported Debt/EBITDA vs computed Debt / EBITDA (STAD-04C)
  if (repDebtEbitda !== undefined && compDebtEbitda !== undefined) {
    const diff = Math.abs(repDebtEbitda - compDebtEbitda);
    checks.push({
      id: "STAD-04C",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: "Debt / EBITDA (x) = Total Stadium Debt / Franchise EBITDA",
      status: diff <= 0.1 ? "PASS" : "FAIL",
      expectedValue: compDebtEbitda,
      actualValue: repDebtEbitda,
      unit: "MULT",
      detail:
        diff <= 0.1
          ? `Debt/EBITDA (${fmtMult(repDebtEbitda)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(ebitda, currency)} = ${fmtMult(compDebtEbitda)}.`
          : `DEBT/EBITDA BREAK: Reported (${fmtMult(repDebtEbitda)}) vs computed ${fmtMult(compDebtEbitda)}.`,
      refs: [f.debtToEbitdaX!.ref, f.totalStadiumDebt!.ref, f.franchiseEbitda!.ref],
    });
  }
  const worstDebtEbitda = repDebtEbitda !== undefined && compDebtEbitda !== undefined ? Math.max(repDebtEbitda, compDebtEbitda) : (compDebtEbitda ?? repDebtEbitda);
  if (debt !== undefined && debt > 0 && ebitda !== undefined && ebitda <= 0) {
    // RT174-07: Distressed negative/zero EBITDA with positive stadium debt must FAIL STAD-04B!
    checks.push({
      id: "STAD-04B",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: "Stadium Debt / EBITDA Leverage Ceiling (<= 6.0x / Hard Cap > 9.0x)",
      status: "FAIL",
      expectedValue: 6.0,
      actualValue: undefined,
      unit: "MULT",
      detail: `DISTRESSED NEGATIVE/ZERO EBITDA: Franchise EBITDA (${fmtMoney(ebitda, currency)}) cannot service ${fmtMoney(debt, currency)} of stadium debt.`,
      refs: [f.totalStadiumDebt!.ref, f.franchiseEbitda!.ref],
    });
  } else if (worstDebtEbitda !== undefined) {
    const st = worstDebtEbitda > 9.0 ? "FAIL" : worstDebtEbitda > 6.0 ? "WARN" : "PASS";
    checks.push({
      id: "STAD-04B",
      kind: "STAD_COVERAGE_LEVERAGE",
      category: "Stadium Debt Service Coverage & Franchise Leverage",
      title: "Stadium Debt / EBITDA Leverage Ceiling (<= 6.0x / Hard Cap > 9.0x)",
      status: st,
      expectedValue: 6.0,
      actualValue: worstDebtEbitda,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `Debt/EBITDA (${fmtMult(worstDebtEbitda)}) is within investment-grade stadium credit limits (<= 6.0x).`
          : st === "FAIL"
            ? `STADIUM LEVERAGE BREACH: Debt/EBITDA (${fmtMult(worstDebtEbitda)}) exceeds 9.0x distressed leverage ceiling.`
            : `Elevated Debt/EBITDA: ${fmtMult(worstDebtEbitda)} exceeds 6.0x watch limit.`,
      refs: [f.debtToEbitdaX?.ref, f.totalStadiumDebt?.ref, f.franchiseEbitda?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }

  // STAD-05: Broadcast-Rights Remaining Contract Term Floor
  if (mediaTerm !== undefined) {
    const st = mediaTerm < 2.0 ? "FAIL" : mediaTerm < minMediaContractYrs ? "WARN" : "PASS";
    checks.push({
      id: "STAD-05",
      kind: "STAD_MEDIA_OPERATIONS",
      category: "Broadcast-Rights Term, DSRA & Venue Occupancy",
      title: `Media Rights Remaining Contract Term Floor (>= ${minMediaContractYrs.toFixed(1)} yrs / Renewal Cliff < 2.0 yrs)`,
      status: st,
      expectedValue: minMediaContractYrs,
      actualValue: mediaTerm,
      unit: "YEARS",
      detail:
        st === "PASS"
          ? `Weighted-Average Media Contract Term (${fmtYrs(mediaTerm)}) provides multi-year contracted cash-flow visibility.`
          : st === "FAIL"
            ? `BROADCAST RENEWAL CLIFF: Remaining term (${fmtYrs(mediaTerm)}) is under 2.0 years — acute RSN/media re-pricing risk.`
            : `Shortening Media Visibility: Remaining term (${fmtYrs(mediaTerm)}) is below ${fmtYrs(minMediaContractYrs)} target.`,
      refs: [f.mediaContractTermYrs!.ref],
    });
  }

  // STAD-06A / STAD-06 / STAD-06B: DSRA Liquidity Runway & Attendance/Suite Occupancy
  const rawDsraMos = dsraBal !== undefined && debtSvc !== undefined && debtSvc > 0 ? dsraBal / (debtSvc / 12) : undefined;
  const compDsraMos = rawDsraMos !== undefined && Number.isFinite(rawDsraMos) ? rawDsraMos : undefined;
  if (repDsraMos !== undefined && compDsraMos !== undefined) {
    const diff = Math.abs(repDsraMos - compDsraMos);
    checks.push({
      id: "STAD-06A",
      kind: "STAD_MEDIA_OPERATIONS",
      category: "Broadcast-Rights Term, DSRA & Venue Occupancy",
      title: "DSRA Coverage (Months) = DSRA Balance / Monthly Debt Service",
      status: diff <= 0.4 ? "PASS" : "FAIL",
      expectedValue: compDsraMos,
      actualValue: repDsraMos,
      unit: "MONTHS",
      detail:
        diff <= 0.4
          ? `DSRA Coverage (${fmtMos(repDsraMos)}) ties to ${fmtMoney(dsraBal, currency)} / (${fmtMoney(debtSvc, currency)} / 12) = ${fmtMos(compDsraMos)}.`
          : `DSRA COVERAGE BREAK: Reported (${fmtMos(repDsraMos)}) vs computed ${fmtMos(compDsraMos)}.`,
      refs: [f.dsraCoverageMonths!.ref, f.dsraBalance!.ref, f.annualDebtService!.ref],
    });
  }
  const worstDsraMos = repDsraMos !== undefined && compDsraMos !== undefined ? Math.min(repDsraMos, compDsraMos) : (compDsraMos ?? repDsraMos);
  if (worstDsraMos !== undefined) {
    const st = worstDsraMos < 6.0 ? "FAIL" : worstDsraMos < 12.0 ? "WARN" : "PASS";
    checks.push({
      id: "STAD-06",
      kind: "STAD_MEDIA_OPERATIONS",
      category: "Broadcast-Rights Term, DSRA & Venue Occupancy",
      title: "Stadium Bond DSRA Liquidity Floor (>= 12.0 mos / Hard Work-Stoppage Breach < 6.0 mos)",
      status: st,
      expectedValue: 12.0,
      actualValue: worstDsraMos,
      unit: "MONTHS",
      detail:
        st === "PASS"
          ? `DSRA (${fmtMos(worstDsraMos)}) provides full 12-month lockout/work-stoppage debt service protection.`
          : st === "FAIL"
            ? `STADIUM DSRA BREACH: Reserve (${fmtMos(worstDsraMos)}) fell below 6.0-month work-stoppage floor.`
            : `Sub-12M Stadium DSRA: ${fmtMos(worstDsraMos)} is below full 12.0-month lockout cushion.`,
      refs: [f.dsraCoverageMonths?.ref, f.dsraBalance?.ref, f.annualDebtService?.ref].filter(Boolean) as SportsStadiumCellRef[],
    });
  }
  if (occPct !== undefined) {
    const st = occPct < 70.0 ? "FAIL" : occPct < 85.0 ? "WARN" : "PASS";
    checks.push({
      id: "STAD-06B",
      kind: "STAD_MEDIA_OPERATIONS",
      category: "Broadcast-Rights Term, DSRA & Venue Occupancy",
      title: "Stadium Attendance / Suite Occupancy Floor (>= 85.0% / Weak Demand < 70.0%)",
      status: st,
      expectedValue: 85.0,
      actualValue: occPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Venue Attendance / Suite Occupancy (${fmtPct(occPct)}) confirms strong matchday & corporate hospitality demand.`
          : st === "FAIL"
            ? `VENUE DEMAND EROSION: Attendance/Occupancy (${fmtPct(occPct)}) fell below 70.0% covenant floor.`
            : `Soft Venue Utilization: ${fmtPct(occPct)} is below 85.0% target occupancy.`,
      refs: [f.attendanceOccupancyPct!.ref],
    });
  }

  // STAD-07A / STAD-07B: Media & Sponsorship Contract Schedule Tie-Out & Broadcaster Concentration
  let scheduleSumAnnualValue: number | undefined;
  let maxBroadcasterSharePct: number | undefined;

  if (contracts.length > 0) {
    const groups = new Map<number, SportsMediaContractRow[]>();
    for (const c of contracts) {
      const k = c.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(c);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    if (bcast !== undefined) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((a, x) => a + (x.annualValue ?? 0), 0);
        const d = Math.abs(s - bcast);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumAnnualValue = bestSum;
      const tol = Math.max(matDollars, Math.abs(bcast) * 0.005);
      checks.push({
        id: "STAD-07A",
        kind: "STAD_CONTRACT_SCHEDULE",
        category: "Broadcast & Media Contract Schedule",
        title: "Media Contract Schedule Sum Annual Value = Reported Broadcast Rights Revenue",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: bcast,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} media contracts sum to ${fmtMoney(bestSum, currency)}, tying to Broadcast Rights Revenue (${fmtMoney(bcast, currency)}).`
            : `MEDIA SCHEDULE BREAK: Sum of ${bestGrp.length} contracts (${fmtMoney(bestSum, currency)}) vs Broadcast Rights Revenue (${fmtMoney(bcast, currency)}).`,
        refs: [f.broadcastRightsRev!.ref, ...bestGrp.slice(0, 4).map((x) => x.annRef).filter(Boolean) as SportsStadiumCellRef[]],
      });
    } else {
      scheduleSumAnnualValue = gList[0]!.reduce((a, x) => a + (x.annualValue ?? 0), 0);
    }

    let worstCpShare = -1;
    let worstCpName = "";
    let worstCpRefs: SportsStadiumCellRef[] = [];
    for (const grp of gList) {
      const denom = bcast && bcast > 0 ? bcast : grp.reduce((a, x) => a + (x.annualValue ?? 0), 0);
      if (denom <= 0) continue;
      const byCp = new Map<string, { display: string; amt: number; refs: SportsStadiumCellRef[] }>();
      for (const c of grp) {
        const amt = c.annualValue ?? 0;
        if (!c.counterparty || amt <= 0) continue;
        const disp = c.counterparty.trim();
        if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various(?:\s+partners?)?|multiple)$/i.test(disp)) {
          continue;
        }
        const ck = disp.toLowerCase();
        const cur = byCp.get(ck) ?? { display: disp, amt: 0, refs: [] };
        cur.amt += amt;
        if (c.annRef && cur.refs.length < 4) cur.refs.push(c.annRef);
        byCp.set(ck, cur);
      }
      // RT174-03: Check concentration even when byCp.size === 1 (100% single-broadcaster risk!)
      if (byCp.size >= 1) {
        for (const e of byCp.values()) {
          const sh = (e.amt / denom) * 100;
          if (sh > worstCpShare) {
            worstCpShare = sh;
            worstCpName = e.display;
            worstCpRefs = e.refs;
          }
        }
      }
    }
    if (worstCpName && worstCpShare >= 0) {
      maxBroadcasterSharePct = worstCpShare;
      const st = maxBroadcasterSharePct > 65.0 ? "FAIL" : maxBroadcasterSharePct > 45.0 ? "WARN" : "PASS";
      checks.push({
        id: "STAD-07B",
        kind: "STAD_CONTRACT_SCHEDULE",
        category: "Broadcast & Media Contract Schedule",
        title: "Single-Broadcaster Counterparty Concentration Cap (<= 45.0% / Hard Cap 65.0%)",
        status: st,
        expectedValue: 45.0,
        actualValue: maxBroadcasterSharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest media counterparty (${worstCpName}: ${fmtPct(maxBroadcasterSharePct)}) is well diversified (<= 45.0%).`
            : st === "FAIL"
              ? `BROADCASTER CONCENTRATION BREACH: ${worstCpName} accounts for ${fmtPct(maxBroadcasterSharePct)} (> 65.0%) of media rights revenue.`
              : `Elevated Broadcaster Concentration: ${worstCpName} represents ${fmtPct(maxBroadcasterSharePct)} of media rights revenue.`,
        refs: worstCpRefs,
      });
    }
  }

  if (checks.length === 0) {
    return emptyReport("Sports-Media / Stadium anchors detected, but insufficient quantitative metrics were present to compute deterministic checks.");
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SportsStadiumReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let stadScore = Math.max(0, Math.round(100 - failCount * 20 - warningCount * 7));
  if (formulaErrors.length > 0 || negItems.length > 0) stadScore = Math.min(stadScore, 40);
  else if (failCount > 0) stadScore = Math.min(stadScore, 45);
  const stadGrade: SportsStadiumMetrics["stadGrade"] =
    stadScore >= 95 ? "A+" : stadScore >= 90 ? "A" : stadScore >= 80 ? "B" : stadScore >= 70 ? "C" : stadScore >= 60 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      broadcastRightsRev: bcast,
      matchdayTicketingRev: matchday,
      premiumSuitesPslRev: suites,
      sponsorshipNamingRev: sponsor,
      totalFranchiseRev: totRev,
      broadcastSharePct: repBcastSh ?? compBcastSh,
      playerPayroll: payroll,
      stadiumOpex: opex,
      franchiseEbitda: ebitda,
      payrollToRevPct: repPayPct ?? compPayPct,
      pledgedCashFlow: pledgedCf,
      annualDebtService: debtSvc,
      stadiumDscrX: repDscr ?? compDscr,
      totalStadiumDebt: debt,
      franchiseEv: ev,
      stadiumLtvPct: repLtv ?? compLtv,
      debtToEbitdaX: repDebtEbitda ?? compDebtEbitda,
      mediaContractTermYrs: mediaTerm,
      dsraBalance: dsraBal,
      dsraCoverageMonths: repDsraMos ?? compDsraMos,
      attendanceOccupancyPct: occPct,
      contractCount: contracts.length,
      scheduleSumAnnualValue,
      maxBroadcasterSharePct,
      stadScore,
      stadGrade,
    },
    contracts,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  // RT174-12: Replace CR/LF with spaces BEFORE stripping control chars so words are not concatenated!
  return s
    .replace(/\r?\n/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[|]/g, "\\|");
}

export function renderSportsStadiumMarkdown(report: SportsStadiumReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Sports-Media, Stadium-Financing & Broadcast-Rights Audit (v${report.version})`,
    "",
    `- **Franchise / Stadium Issuer:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.stadScore}/100 (${m.stadGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Stadium Revenue, Payroll & Securitization Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Total Franchise Revenue | ${fmtMoney(m.totalFranchiseRev, ccy)} | Broadcast Rights / Mix | ${fmtMoney(m.broadcastRightsRev, ccy)} (${fmtPct(m.broadcastSharePct)}) |`,
    `| Player Payroll / Ratio | ${fmtMoney(m.playerPayroll, ccy)} (${fmtPct(m.payrollToRevPct)}) | Franchise EBITDA | ${fmtMoney(m.franchiseEbitda, ccy)} |`,
    `| Stadium Debt / Franchise EV | ${fmtMoney(m.totalStadiumDebt, ccy)} / ${fmtMoney(m.franchiseEv, ccy)} | Stadium LTV / Debt-EBITDA | ${fmtPct(m.stadiumLtvPct)} / ${fmtMult(m.debtToEbitdaX)} |`,
    `| Stadium DSCR | ${fmtMult(m.stadiumDscrX)} | DSRA Balance / Coverage | ${fmtMoney(m.dsraBalance, ccy)} (${fmtMos(m.dsraCoverageMonths)}) |`,
    `| Media Contract Term | ${fmtYrs(m.mediaContractTermYrs)} | Attendance / Occupancy | ${fmtPct(m.attendanceOccupancyPct)} |`,
    "",
    "## Deterministic Stadium & Broadcast Proof Ledger",
    "| ID | Category | Proof | Status | Detail |",
    "|---|---|---|---|---|",
  ];
  for (const c of report.checks) {
    lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | **${c.status === "WARN" ? "WATCH" : c.status}** | ${escapeMd(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Scope Notes");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }
  return lines.join("\n");
}
