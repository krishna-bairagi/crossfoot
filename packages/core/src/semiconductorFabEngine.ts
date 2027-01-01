/**
 * Crossfoot v19.1.0 — 66th Enterprise Super-Engine (2,010 Canonical Functions!!):
 * Institutional Semiconductor-Fab, CHIPS-Act Grant & EUV Tool-CapEx Financing Engine
 *
 * Audits $10B-$40B mega-fab financings (TSMC Arizona, Intel Foundry / SCIP JV, Samsung Taylor, Micron NY/ID, SK hynix, Rapidus) across:
 *   - Fab Capital Funding Sources & Uses Bridge: Sponsor/JV Equity + Senior Project Debt + CHIPS Direct Grant + §48D ITC + Customer Prepayments = Total Fab CapEx (SFAB-01A)
 *   - Public Subsidy & Incentive Stack Ratio: (CHIPS Grant + §48D ITC) / Total Fab CapEx (SFAB-02A / SFAB-02: >= 20% target / < 10% FAIL or > 65% over-reliance WARN)
 *   - EUV Lithography & Tool-CapEx Intensity: Equipment / EUV Tool CapEx / Total Fab CapEx (SFAB-03A / SFAB-03: 55%..85% institutional cleanroom-vs-tool split; < 45% or > 92% FAIL)
 *   - Wafer-Fab Utilization Rate (SFAB-04: >= 80.0% target / < 65.0% FAIL — high fixed depreciation breakeven)
 *   - Leading-Edge Wafer / Die Yield Rate (SFAB-04B: >= 75.0% commercial ramp / < 55.0% FAIL — unbankable yield collapse)
 *   - Customer Take-or-Pay Offtake Coverage (SFAB-05A / SFAB-05: >= 60.0% target / < 35.0% FAIL — merchant fab utilization risk)
 *   - Fab Project-Debt DSCR: Fab CFADS / Annual Debt Service (SFAB-06A / SFAB-06: >= 1.40x target / < 1.15x FAIL)
 *   - Fab-Line / Tool-Package & Offtaker Schedule: CapEx Tie-Out (SFAB-07A), Wafer-Start Capacity (WSPM) Tie-Out (SFAB-07C), Single-Anchor Offtaker Concentration Cap (<= 35.0% / > 50.0% FAIL · SFAB-07B)
 *   - Formula Integrity & Non-Negative Domain Guards (SFAB-ERR, SFAB-NEG)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface SemiconductorFabAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Minimum Public Subsidy / CHIPS+ITC Stack (% of CapEx). Default 20.0% (Hard Under-Subsidized Breach < 10.0%). */
  minSubsidyPct?: number;
  /** Minimum Wafer-Fab Utilization (%). Default 80.0% (Hard Breakeven Breach < 65.0%). */
  minUtilizationPct?: number;
  /** Minimum Leading-Edge Die / Wafer Yield (%). Default 75.0% (Hard Commercial Yield Breach < 55.0%). */
  minYieldPct?: number;
  /** Minimum Fab Project-Debt DSCR (x). Default 1.40x (Hard Covenant Breach < 1.15x). */
  minDscrX?: number;
  /** Maximum Single-Anchor Offtaker Share (%). Default 35.0% (Hard Concentration Breach > 50.0%). */
  maxOfftakerSharePct?: number;
  currency?: string;
}

export type SemiconductorFabCheckKind =
  | "SFAB_CAPEX_FUNDING"
  | "SFAB_SUBSIDY_EUV"
  | "SFAB_OPS_YIELD"
  | "SFAB_DEBT_OFFTAKE"
  | "SFAB_SCHEDULE"
  | "SFAB_FORMULA_INTEGRITY";

export interface SemiconductorFabCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface SemiconductorFabCheck {
  id: string;
  kind: SemiconductorFabCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULTIPLE" | "WSPM" | "COUNT";
  detail: string;
  refs: SemiconductorFabCellRef[];
}

export interface SemiconductorFabPackageRow {
  packageName: string;
  processNode?: string;
  capexAmount?: number;
  wspmCapacity?: number;
  offtakeSharePct?: number;
  tableIdx?: number;
  ref?: SemiconductorFabCellRef;
  capexRef?: SemiconductorFabCellRef;
  wspmRef?: SemiconductorFabCellRef;
  shareRef?: SemiconductorFabCellRef;
}

export interface SemiconductorFabMetrics {
  totalFabCapex?: number;
  sponsorEquity?: number;
  seniorProjectDebt?: number;
  chipsDirectGrant?: number;
  itc48dCredit?: number;
  customerPrepayments?: number;
  totalFundingSources?: number;
  subsidySharePct?: number;
  euvToolCapex?: number;
  euvCapexSharePct?: number;
  waferCapacityWspm?: number;
  fabUtilizationPct?: number;
  waferYieldPct?: number;
  offtakeCoveragePct?: number;
  fabCfads?: number;
  annualDebtService?: number;
  fabDscrX?: number;
  packageCount: number;
  scheduleSumCapex?: number;
  scheduleSumWspm?: number;
  maxOfftakerSharePct?: number;
  semifabScore: number;
  semifabGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface SemiconductorFabReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SemiconductorFabMetrics;
  packages: SemiconductorFabPackageRow[];
  checks: SemiconductorFabCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: SemiconductorFabCellRef;
  rawText: string;
}

const SFAB_ANCHOR_PATTERNS: RegExp[] = [
  /\b(?:semiconductor\s+fab|wafer\s+fab|mega[\s-]*fab|foundry\s+jv|leading[\s-]+edge\s+fab)\b/i,
  /\b(?:chips\s+act|chips\s+direct\s+grant|section\s*48d|§\s*48d|48d\s+itc|advanced\s+manufacturing\s+investment\s+credit)\b/i,
  /\b(?:euv\s+(?:lithography|tool|scanner|capex)|asml\s+euv|high[\s-]+na\s+euv|cleanroom\s+(?:shell|capex))\b/i,
  /\b(?:wafer\s+starts?\s+per\s+month|\bwspm\b|300mm\s+wafer|wafer\s+fab\s+utilization|die\s+yield|wafer\s+yield)\b/i,
  /\b(?:fab\s+capex|foundry\s+(?:project|capex|cfads)|take[\s-]+or[\s-]+pay\s+wafer|wafer\s+offtake)\b/i,
];

const SFAB_PRIMARY_ANCHOR_RE =
  /\b(?:semiconductor\s+fab|wafer\s+fab|mega[\s-]*fab|chips\s+(?:act|direct\s+grant)|§?\s*48d\s+itc|euv\s+(?:lithography|tool|capex)|wafer\s+starts?\s+per\s+month|\bwspm\b|300mm\s+wafer|foundry\s+jv)\b/i;

const NON_SFAB_EXCLUSION_PATTERNS: RegExp[] = [
  /\b(?:cover[\s-]*2\s+stress\s+loss|skin[\s-]+in[\s-]+the[\s-]+game|mutualized\s+default\s+fund|qualifying\s+liquid\s+resources)\b/i,
  /\b(?:continuation\s+vehicle|gp\s+carry\s+rollover|nav[\s-]+loan\s+facility)\b/i,
  /\b(?:nuclear\s+ppa|hyperscale\s+lease[\s-]+abs|power\s+usage\s+effectiveness)\b/i,
  /\b(?:broadcast(?:ing)?\s+rights|player\s+payroll|stadium\s+bond|naming\s+rights)\b/i,
  /\b(?:oecd\s+cirr|eca\s+cover(?:age)?|export\s+credit\s+agency)\b/i,
  /\b(?:life\s+settlement|mortality\s+bond|longevity\s+swap|insured\s+age)\b/i,
  /\b(?:music\s+catalog|net\s+publisher'?s?\s+share|streaming\s+royalt)\b/i,
  /\b(?:collateralized\s+loan\s+obligation|clo\s+tranche|overcollateralization\s+test|weighted\s+average\s+rating\s+factor)\b/i,
  /\b(?:mortgage\s+servicing\s+rights|unpaid\s+principal\s+balance|constant\s+prepayment\s+rate)\b/i,
];

function colToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

function isExcelPctFmt(cell: XlsxCellModel | undefined): boolean {
  const fmt = cell?.numFmt ?? "";
  if (!fmt) return false;
  return fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bTWD\b|\bNT\$/i.test(text)) return "TWD";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bSGD\b|S\$/i.test(text)) return "SGD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  return fallback;
}

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "TWD": return "NT$";
    case "KRW": return "₩";
    case "CHF": return "CHF ";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "INR": return "₹";
    default: return `${ccy} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const body =
    a >= 1e12 ? `${(a / 1e12).toFixed(2)}T`
      : a >= 1e9 ? `${(a / 1e9).toFixed(2)}B`
        : a >= 1e6 ? `${(a / 1e6).toFixed(2)}M`
          : a >= 1e3 ? `${(a / 1e3).toFixed(2)}K`
            : isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

const fmtPct = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
const fmtMult = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
const fmtWspm = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${Math.round(v).toLocaleString("en-US")} WSPM` : "—");

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    const stripped = s.replace(/\s*(?:x|wspm|wafers?\/mo(?:nth)?)$/i, "").trim();
    const p = parseFinancialNumber(stripped, { locale: "US", allowYearLikeNumber: true });
    if (p) {
      const raw = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(raw)) {
        return { value: raw, inlineSuffixScaled: p.scaleMultiplier > 1n, isBps: p.isBps };
      }
    }
  }
  return null;
}

function detectLabelScale(label: string): number | undefined {
  const b = detectScaleBanner(label);
  if (b !== undefined && b > 1n) return Number(b);
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd|sgd|jpy|krw|inr)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd|sgd|jpy|krw|inr)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd|sgd|jpy|krw|inr)?\s*(?:k|thousands?|000s?)\s*\)/i.test(label)) return 1_000;
  if (/\(\s*(?:in\s+)?(?:actual\s+)?(?:dollars?|usd|eur|gbp|chf|cad|aud|twd|jpy|exact)\s*\)/i.test(label)) return 1;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*(?:bn|b)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*(?:bn|b)\b/i.test(label)) return 1_000_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*(?:mm|mn|m)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*(?:mm|mn|m)\b/i.test(label)) return 1_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*k(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd)\s*k\b/i.test(label)) return 1_000;
  return undefined;
}

function detectWspmScale(label: string): number {
  if (/\(\s*(?:k|000s?|thousands?)\s*(?:wspm|wafers?\/mo(?:nth)?)?\s*\)|\b(?:k\s+wspm|000s?\s+wspm|thousands?\s+of\s+wafers?)\b/i.test(label)) {
    return 1_000;
  }
  return 1;
}

function detectSheetScale(sheet: XlsxSheetModel): number | undefined {
  const nameSc = detectLabelScale(sheet.name);
  if (nameSc !== undefined) return nameSc;
  for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
    for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
      const txt = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!txt) continue;
      // RT178-06: Never let WSPM / wafer-count unit labels ("Installed WSPM (000s)") pollute monetary sheet scale!
      if (/\b(?:wspm|wafer\s+starts?|wafer(?:[\s-]+start)?\s+capacity)\b/i.test(txt)) continue;
      if (c === 1 && matchSemifabField(txt) && r === 1) {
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
  if (usesDecimalRatio && Math.abs(rawVal) <= 5.0) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "totalFabCapex"
  | "sponsorEquity"
  | "seniorProjectDebt"
  | "chipsDirectGrant"
  | "itc48dCredit"
  | "customerPrepayments"
  | "totalFundingSources"
  | "subsidySharePct"
  | "euvToolCapex"
  | "euvCapexSharePct"
  | "waferCapacityWspm"
  | "fabUtilizationPct"
  | "waferYieldPct"
  | "offtakeCoveragePct"
  | "fabCfads"
  | "annualDebtService"
  | "fabDscrX";

const MONEY_KEYS = new Set<FieldKey>([
  "totalFabCapex",
  "sponsorEquity",
  "seniorProjectDebt",
  "chipsDirectGrant",
  "itc48dCredit",
  "customerPrepayments",
  "totalFundingSources",
  "euvToolCapex",
  "fabCfads",
  "annualDebtService",
]);

const PCT_KEYS = new Set<FieldKey>([
  "subsidySharePct",
  "euvCapexSharePct",
  "fabUtilizationPct",
  "waferYieldPct",
  "offtakeCoveragePct",
]);

function matchSemifabField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 130) return null;
  // RT178-04: Reject Max/Min/Prior/Historical/Projected/Budget/Variance/Carryforward/Fee/Future/Pre-Tax qualifier rows so they NEVER shadow canonical metrics!
  const hasQualifierGuard =
    /\b(?:max(?:imum)?|min(?:imum)?|ceiling|floor|prior|previous|historical|projected|pro[\s-]+forma|forecast|budget(?:ed)?|baseline|variance|carryforward|carry[\s-]*over|application\s+fee|fees?|future|commitments?|before\s+tax(?:es)?|pre[\s-]*tax|scenario|stress(?:ed)?|downside|upside|target|covenant|threshold|limit|cap\b(?!ex)|unfunded|excess|deficit|shortfall|exceptions?|breach(?:es)?|count|breakeven)\b/i.test(l);
  if (hasQualifierGuard) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|rate|intensity|coverage|utilization|yield)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost|clawback|distribution)\b|\(\s*(?:(?:us|c|a|s|hk|nz|nt)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|twd|sgd|jpy|krw|inr)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l);
  const hasNonMoneyLineGuard =
    /\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|repayment|swap|covenant|payable|receivable|allowance|clawback|distribution|term|tenor|years?|yrs?|months?|mos?|ratio|coverage|intensity|utilization|yield|spread|maturity|haircut|calls?|change|release|additional)\b/i.test(l);

  // Dimensionless ratios, multiples & WSPM capacity FIRST (ZERO trailing \b after ) or %!)
  if (/\b(?:(?:fab|foundry|project)\s+dscr|debt\s+service\s+coverage\s+ratio|\bdscr\b)(?:\s*(?:\(\s*x\s*\)|x|ratio))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "fabDscrX" };
  }
  if (/\b(?:(?:public\s+|chips\s+)?subsidy\s+(?:ratio|share|coverage|support|stack)|(?:chips|grant)\s*\+\s*itc\s*(?:share|ratio|%)|incentive\s+stack\s*(?:ratio|share|%))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix && (hasPctOrBps || /\b(?:ratio|share)\b/i.test(l))) {
    return { key: "subsidySharePct" };
  }
  if (/\b(?:(?:euv|tool|equipment)\s+(?:capex\s+)?(?:share|intensity|mix|ratio)|lithography\s+capex\s+share)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "euvCapexSharePct" };
  }
  if (/\b(?:(?:wafer[\s-]+)?fab\s+utilization|capacity\s+utilization|foundry\s+utilization)(?:\s+rate)?(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "fabUtilizationPct" };
  }
  if (/\b(?:(?:leading[\s-]+edge\s+)?(?:die|wafer)\s+yield|fab\s+yield|mature\s+yield)(?:\s+rate)?(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix && !/\b(?:loss|defect|bond|dividend|treasury)\b/i.test(l)) {
    return { key: "waferYieldPct" };
  }
  if (/\b(?:(?:customer\s+|wafer\s+)?(?:take[\s-]+or[\s-]+pay\s+)?offtake\s+(?:coverage|share|ratio)|contracted\s+wafer\s+(?:coverage|share|volume\s*%))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "offtakeCoveragePct" };
  }
  if (/\b(?:(?:total\s+|installed\s+|design\s+|nameplate\s+)?wafer(?:[\s-]+start)?\s+capacity|wafer\s+starts?\s+per\s+month|(?:total\s+|installed\s+)?wspm)\b/i.test(l) && !hasMonetarySuffix && !/%|\bpct|percent|ratio|utilization|yield\b/i.test(l)) {
    return { key: "waferCapacityWspm" };
  }

  // Monetary CapEx, Funding Stack & Cash-Flow lines
  if (/\b(?:total\s+fab\s+capex|total\s+(?:foundry|project)\s+capex|total\s+fab\s+(?:project\s+)?cost|total\s+capital\s+cost)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalFabCapex" };
  }
  if (/\b(?:(?:euv|lithography|wafer[\s-]+fab)\s+(?:tool|equipment)\s+capex|equipment\s*&?\s*euv\s+capex|euv\s+lithography\s+capex|total\s+equipment\s+capex)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "euvToolCapex" };
  }
  if (/\b(?:sponsor(?:\s*\/\s*jv)?\s+equity|jv\s+partner\s+equity|foundry\s+equity(?:\s+contribution)?|equity\s+contribution)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "sponsorEquity" };
  }
  if (/\b(?:senior\s+(?:project\s+)?debt|fab\s+project\s+debt|project\s+finance\s+debt|term\s+loan\s+facility|senior\s+secured\s+debt)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "seniorProjectDebt" };
  }
  if (/\b(?:chips\s+(?:act\s+)?(?:direct\s+)?grant|direct\s+chips\s+grant|government\s+fab\s+grant|federal\s+chips\s+grant)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "chipsDirectGrant" };
  }
  if (/\b(?:(?:section|sec\.?|§)\s*48d\s+(?:itc|tax\s+credit)|48d\s+(?:itc|investment\s+tax\s+credit)|advanced\s+manufacturing\s+itc|chips\s+itc\s+credit)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "itc48dCredit" };
  }
  if (/\b(?:customer\s+(?:wafer\s+)?prepayments?|anchor\s+customer\s+deposits?|offtaker\s+prepayments?|wafer\s+supply\s+prepayments?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "customerPrepayments" };
  }
  if (/\b(?:total\s+(?:fab\s+)?funding(?:\s+sources)?|total\s+sources\s+of\s+funds|total\s+capital\s+sources)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalFundingSources" };
  }
  if (/\b(?:(?:fab|foundry|project)\s+cfads|cash\s+flow\s+available\s+for\s+debt\s+service|\bcfads\b)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "fabCfads" };
  }
  if (/\b(?:annual\s+debt\s+service|total\s+debt\s+service|scheduled\s+debt\s+service|fab\s+debt\s+service)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "annualDebtService" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|fab|project|package|line|offtaker|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  packages: SemiconductorFabPackageRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: SemiconductorFabAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const packages: SemiconductorFabPackageRow[] = [];
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const warnings: string[] = [];

  let allText = `${wb.fileName} `;
  let structuralText = "";
  let titleText = "";
  let primarySheetScale: number | undefined;
  for (const sh of wb.sheets) {
    allText += `${sh.name} `;
    structuralText += `${sh.name} `;
    titleText += `${sh.name} `;
    const shSc = detectSheetScale(sh);
    if (primarySheetScale === undefined && shSc !== undefined && shSc > 1) primarySheetScale = shSc;
    const maxR = Math.min(sh.rowCount, 120);
    const maxC = Math.min(sh.colCount, 14);
    for (let r = 1; r <= maxR; r++) {
      for (let c = 1; c <= maxC; c++) {
        const s = parseCellRawString(sh.cells.get(`${colToLetter(c)}${r}`));
        if (!s) continue;
        allText += `${s} `;
        if (c <= 2 && s.length <= 120) {
          structuralText += `${s} `;
          if (r <= 2) titleText += `${s} `;
        }
      }
    }
  }

  const anchorHits = SFAB_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = SFAB_PRIMARY_ANCHOR_RE.test(structuralText);
  // RT178-12: Restrict explicit title override to sheet name / top title rows (rows 1..2) so non-SemiFab workbooks cannot bypass exclusion guards!
  const hasExplicitTitle = /\b(?:semiconductor\s+fab|wafer\s+fab|chips\s+act\s+fab|euv\s+(?:tool|lithography)\s+capex|foundry\s+jv)\b/i.test(titleText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_SFAB_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let staleCount = 0;
  let pkgTblIdx = 0;
  const seenPkgSigs = new Set<string>();
  const nonPkgRe = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i;

  for (const sheet of wb.sheets) {
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale ?? primarySheetScale ?? 1;
    const maxR = Math.min(sheet.rowCount, 250);
    const maxC = Math.min(sheet.colCount, 18);

    for (const [addr, cell] of sheet.cells.entries()) {
      const ev = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof ev === "string" && /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(ev.trim());
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: addr, code: String(ev ?? "ERROR").trim() });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    // Scan cols 1..3 for decimal ratio convention
    let decPctEvidence = 0;
    let wholePctEvidence = 0;
    for (let r = 1; r <= maxR; r++) {
      let labelCol = -1;
      let m: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const lbl = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!lbl) continue;
        const cand = matchSemifabField(lbl);
        if (cand) {
          m = cand;
          labelCol = lc;
          break;
        }
      }
      if (!m || !PCT_KEYS.has(m.key)) continue;
      for (let c = maxC; c > labelCol; c--) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        const rawStr = parseCellRawString(cell);
        if (isExcelPctFmt(cell) || rawStr.includes("%") || meta.isBps) break;
        const a = Math.abs(meta.value);
        // RT178-08: Tighten decimal-ratio evidence to <= 1.0 so bare 2.5% stays 2.5% (not 250%!)
        if (a > 0 && a <= 1.0) decPctEvidence++;
        else if (a > 1.0) wholePctEvidence++;
        break;
      }
    }
    const sheetUsesDec = decPctEvidence > 0 && wholePctEvidence === 0;

    // 1. Parse Fab-Line / Tool-Package / Anchor-Offtaker Schedule Tables
    if (!nonPkgRe.test(sheet.name)) {
      for (let r = 1; r <= maxR; r++) {
        let nameCol = -1;
        let nodeCol = -1;
        let capexCol = -1;
        let wspmCol = -1;
        let shareCol = -1;
        let capexHdr = "";
        let wspmHdr = "";
        let shareHdr = "";
        for (let c = 1; c <= maxC; c++) {
          const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
          if (!h) continue;
          if (nameCol < 0 && /^(?:fab\s+(?:module|line|phase|package)|tool\s+package|capex\s+package|offtaker|anchor\s+customer|customer|module|line)$/i.test(h)) nameCol = c;
          else if (nodeCol < 0 && /^(?:process\s+node|node|technology|geometry|lithography)$/i.test(h)) nodeCol = c;
          else if (capexCol < 0 && /\b(?:capex|budget|tool\s+cost|investment)\b/i.test(h) && !/%|\bpct|share|intensity/i.test(h)) { capexCol = c; capexHdr = h; }
          else if (wspmCol < 0 && /\b(?:wspm|wafer\s+capacity|wafer\s+starts?)\b/i.test(h) && !/%|\bpct|utilization/i.test(h)) { wspmCol = c; wspmHdr = h; }
          else if (shareCol < 0 && /\b(?:offtake\s+share|wafer\s+share|customer\s+share|allocation\s*%?|share\s*\(\s*%\s*\)|share\s*%)\b/i.test(h)) { shareCol = c; shareHdr = h; }
        }
        if (nameCol > 0 && (capexCol > 0 || wspmCol > 0 || shareCol > 0)) {
          // RT178-08: Determine column-level decimal-ratio convention for offtake shares so bare `1` (=1%) in [45, 35, 1] NEVER becomes 100%!
          let shareColUsesDec = false;
          if (shareCol > 0) {
            let bareVals: number[] = [];
            for (let rr = r + 1; rr <= Math.min(r + 60, maxR); rr++) {
              const nm = parseCellRawString(sheet.cells.get(`${colToLetter(nameCol)}${rr}`));
              if (!nm || isSummaryRowLabel(nm)) break;
              const cell = sheet.cells.get(`${colToLetter(shareCol)}${rr}`);
              const meta = getNumericCellMeta(cell);
              if (!meta) continue;
              const rawStr = parseCellRawString(cell);
              const isBps = meta.isBps || /\bbps\b/i.test(shareHdr);
              if (!isExcelPctFmt(cell) && !rawStr.includes("%") && !isBps && meta.value !== 0) {
                bareVals.push(Math.abs(meta.value));
              }
            }
            if (bareVals.length > 0) {
              const sumBare = bareVals.reduce((a, b) => a + b, 0);
              shareColUsesDec = bareVals.every((v) => v <= 1.0) && sumBare <= 1.05;
            }
          }
          const wspmHdrScale = detectWspmScale(wspmHdr);
          const parsed: SemiconductorFabPackageRow[] = [];
          for (let rr = r + 1; rr <= Math.min(r + 60, maxR); rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(nameCol)}${rr}`));
            if (!nm) break;
            if (isSummaryRowLabel(nm)) break;

            let capexAmount: number | undefined;
            let capexRef: SemiconductorFabCellRef | undefined;
            if (capexCol > 0) {
              const addr = `${colToLetter(capexCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                capexAmount = scaleMoneyValue(meta.value, capexHdr, parseCellRawString(cell), sheetScale, meta.inlineSuffixScaled);
                capexRef = { sheet: sheet.name, address: addr, label: `${nm} CapEx`, sourceKind: "xlsx" };
              }
            }

            let wspmCapacity: number | undefined;
            let wspmRef: SemiconductorFabCellRef | undefined;
            if (wspmCol > 0) {
              const addr = `${colToLetter(wspmCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                wspmCapacity = meta.inlineSuffixScaled ? meta.value : meta.value * wspmHdrScale;
                wspmRef = { sheet: sheet.name, address: addr, label: `${nm} WSPM`, sourceKind: "xlsx" };
              }
            }

            let offtakeSharePct: number | undefined;
            let shareRef: SemiconductorFabCellRef | undefined;
            if (shareCol > 0) {
              const addr = `${colToLetter(shareCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                const rawStr = parseCellRawString(cell);
                const isBps = meta.isBps || /\bbps\b/i.test(shareHdr);
                offtakeSharePct = normalizePctValue(meta.value, isExcelPctFmt(cell), rawStr.includes("%"), isBps, shareColUsesDec);
                shareRef = { sheet: sheet.name, address: addr, label: `${nm} Offtake Share`, sourceKind: "xlsx" };
              }
            }

            if (capexAmount === undefined && wspmCapacity === undefined && offtakeSharePct === undefined) continue;
            const primaryRef = capexRef ?? wspmRef ?? shareRef!;
            parsed.push({
              packageName: nm,
              processNode: nodeCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(nodeCol)}${rr}`)) || undefined : undefined,
              capexAmount,
              wspmCapacity,
              offtakeSharePct,
              tableIdx: pkgTblIdx,
              ref: primaryRef,
              capexRef,
              wspmRef,
              shareRef,
            });
          }
          if (parsed.length > 0) {
            const sig = parsed.map((x) => `${x.packageName.toLowerCase()}:${Math.round(x.capexAmount ?? 0)}:${Math.round(x.wspmCapacity ?? 0)}`).sort().join("|");
            if (!seenPkgSigs.has(sig)) {
              seenPkgSigs.add(sig);
              packages.push(...parsed);
              pkgTblIdx++;
            }
          }
        }
      }
    }

    // 2. Scan Key-Value Rows
    for (let r = 1; r <= maxR; r++) {
      let label = "";
      let labelCol = -1;
      let matched: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!s) continue;
        const cand = matchSemifabField(s);
        if (cand) {
          label = s;
          labelCol = lc;
          matched = cand;
          break;
        }
      }
      if (!matched || fields[matched.key]) continue;

      let chosenCell: XlsxCellModel | undefined;
      let chosenAddr = "";
      let chosenMeta: ParsedNumMeta | null = null;
      for (let c = maxC; c > labelCol; c--) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        const rawStr = parseCellRawString(cell);
        if (MONEY_KEYS.has(matched.key) && (isExcelPctFmt(cell) || rawStr.includes("%") || meta.isBps)) continue;
        chosenCell = cell;
        chosenAddr = addr;
        chosenMeta = meta;
        break;
      }
      if (!chosenCell || !chosenMeta) continue;

      const rawStr = parseCellRawString(chosenCell);
      let val: number;
      if (MONEY_KEYS.has(matched.key)) {
        val = scaleMoneyValue(chosenMeta.value, label, rawStr, sheetScale, chosenMeta.inlineSuffixScaled);
      } else if (PCT_KEYS.has(matched.key)) {
        const isBpsLbl = chosenMeta.isBps || /\bbps\b/i.test(label);
        val = normalizePctValue(chosenMeta.value, isExcelPctFmt(chosenCell), rawStr.includes("%"), isBpsLbl, sheetUsesDec);
      } else if (matched.key === "waferCapacityWspm") {
        // RT178-06: Honor (k)/(000s) WSPM label scale when not already inline-scaled (e.g. "45k")!
        val = chosenMeta.inlineSuffixScaled ? chosenMeta.value : chosenMeta.value * detectWspmScale(label);
      } else {
        // fabDscrX
        val = chosenMeta.value;
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: sheet.name, address: chosenAddr, label, sourceKind: "xlsx" },
        rawText: rawStr,
      };
    }
  }

  if (staleCount > 0) {
    warnings.push(`${staleCount} workbook cell(s) have stale cached values; Crossfoot used re-evaluated formula results.`);
  }
  return { fields, packages, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: SemiconductorFabAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const packages: SemiconductorFabPackageRow[] = [];
  const warnings: string[] = [];

  let allText = `${pdf.fileName} `;
  let structuralText = "";
  let pdfTitleText = `${pdf.fileName} `;
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    pdfTitleText += `${t.title ?? ""} `;
    for (const row of t.rows) {
      allText += `${row.label} `;
      structuralText += `${row.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims ?? []) allText += `${nc.label} ${nc.contextSnippet} `;

  const anchorHits = SFAB_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = SFAB_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\b(?:semiconductor\s+fab|wafer\s+fab|chips\s+act\s+fab|euv\s+(?:tool|lithography)\s+capex|foundry\s+jv)\b/i.test(pdfTitleText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_SFAB_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let pdfTblIdx = 0;
  const seenPdfSigs = new Set<string>();

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const tableCtx = `${t.title ?? ""} ${headers[0] ?? ""}`;
    const isNonPkg = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i.test(tableCtx);
    const hasPkgHeader =
      headers.some((h) => /^(?:fab\s+(?:module|line|phase|package)|tool\s+package|capex\s+package|offtaker|anchor\s+customer|customer|module|line)$/i.test(h)) ||
      /\b(?:fab\s+(?:module|line|package)|tool\s+package|offtaker\s+schedule)\b/i.test(t.title ?? "");
    const nodeCol = headers.findIndex((h) => /^(?:process\s+node|node|technology|geometry|lithography)$/i.test(h));
    const capexCol = headers.findIndex((h) => /\b(?:capex|budget|tool\s+cost|investment)\b/i.test(h) && !/%|\bpct|share|intensity/i.test(h));
    const wspmCol = headers.findIndex((h) => /\b(?:wspm|wafer\s+capacity|wafer\s+starts?)\b/i.test(h) && !/%|\bpct|utilization/i.test(h));
    const shareCol = headers.findIndex((h) => /\b(?:offtake\s+share|wafer\s+share|customer\s+share|allocation\s*%?|share\s*\(\s*%\s*\)|share\s*%)\b/i.test(h));

    if (hasPkgHeader && !isNonPkg && (capexCol >= 0 || wspmCol >= 0 || shareCol >= 0)) {
      const explicitCapSc = capexCol >= 0 ? detectLabelScale(headers[capexCol]!) : undefined;
      const pdfWspmHdrScale = wspmCol >= 0 ? detectWspmScale(headers[wspmCol]!) : 1;
      // RT178-08: Column-level decimal-ratio detection for PDF offtake share column
      let pdfShareColUsesDec = false;
      if (shareCol >= 0) {
        const bareVals: number[] = [];
        for (const row of t.rows) {
          if (!row.label.trim() || isSummaryRowLabel(row.label)) continue;
          const sc = row.cells.find((c) => c.colIndex === shareCol && c.parsed != null);
          if (!sc || !sc.parsed) continue;
          const isBps = sc.parsed.isBps || /\bbps\b/i.test(headers[shareCol]!);
          if (!sc.parsed.isPercent && !isBps) {
            const d = Math.abs(Number(sc.parsed.displayedValueMicro) / 1_000_000);
            if (d > 0) bareVals.push(d);
          }
        }
        if (bareVals.length > 0) {
          const sumBare = bareVals.reduce((a, b) => a + b, 0);
          pdfShareColUsesDec = bareVals.every((v) => v <= 1.0) && sumBare <= 1.05;
        }
      }
      const parsed: SemiconductorFabPackageRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;

        let capexAmount: number | undefined;
        let capexRef: SemiconductorFabCellRef | undefined;
        if (capexCol >= 0) {
          const cc = row.cells.find((c) => c.colIndex === capexCol && c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps);
          if (cc && cc.parsed) {
            if (cc.scaleSource === "banner" && explicitCapSc !== undefined && explicitCapSc !== tblScale) {
              capexAmount = (Number(cc.parsed.displayedValueMicro) / 1_000_000) * explicitCapSc;
            } else {
              capexAmount = Number(cc.parsed.valueMicro) / 1_000_000;
              if (cc.parsed.scaleMultiplier <= 1n && cc.scaleSource !== "row_override") {
                capexAmount = scaleMoneyValue(capexAmount, headers[capexCol]!, cc.rawText, tblScale, false);
              }
            }
            capexRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${capexCol + 1}`, label: `${lbl} CapEx`, sourceKind: "pdf" };
          }
        }

        let wspmCapacity: number | undefined;
        let wspmRef: SemiconductorFabCellRef | undefined;
        if (wspmCol >= 0) {
          const wc = row.cells.find((c) => c.colIndex === wspmCol && c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps);
          if (wc && wc.parsed) {
            const hasInlineK = /[kmbt]\s*$/i.test(wc.rawText.trim());
            wspmCapacity = hasInlineK
              ? Number(wc.parsed.valueMicro) / 1_000_000
              : (Number(wc.parsed.displayedValueMicro) / 1_000_000) * pdfWspmHdrScale;
            wspmRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${wspmCol + 1}`, label: `${lbl} WSPM`, sourceKind: "pdf" };
          }
        }

        let offtakeSharePct: number | undefined;
        let shareRef: SemiconductorFabCellRef | undefined;
        if (shareCol >= 0) {
          const sc = row.cells.find((c) => c.colIndex === shareCol && c.parsed != null);
          if (sc && sc.parsed) {
            const disp = Number(sc.parsed.displayedValueMicro) / 1_000_000;
            const isBps = sc.parsed.isBps || /\bbps\b/i.test(headers[shareCol]!);
            offtakeSharePct = normalizePctValue(disp, false, sc.parsed.isPercent, isBps, pdfShareColUsesDec);
            shareRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${shareCol + 1}`, label: `${lbl} Offtake Share`, sourceKind: "pdf" };
          }
        }

        if (capexAmount === undefined && wspmCapacity === undefined && offtakeSharePct === undefined) continue;
        const nodeCell = nodeCol >= 0 ? row.cells.find((c) => c.colIndex === nodeCol) : undefined;
        const primaryRef = capexRef ?? wspmRef ?? shareRef!;
        parsed.push({
          packageName: lbl,
          processNode: nodeCell?.rawText.trim() || undefined,
          capexAmount,
          wspmCapacity,
          offtakeSharePct,
          tableIdx: pdfTblIdx,
          ref: primaryRef,
          capexRef,
          wspmRef,
          shareRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.packageName.toLowerCase()}:${Math.round(x.capexAmount ?? 0)}:${Math.round(x.wspmCapacity ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          packages.push(...parsed);
          pdfTblIdx++;
        }
      }
    }

    // Decimal-ratio detection for PDF table (parity with extractFromWorkbook!)
    let pdfDecEvidence = 0;
    let pdfWholeEvidence = 0;
    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchSemifabField(lbl);
      if (!matched || !PCT_KEYS.has(matched.key)) continue;
      const cell = [...row.cells].reverse().find((c) => c.parsed != null);
      if (!cell || !cell.parsed) continue;
      const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
      const isBpsLbl = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
      if (cell.parsed.isPercent || isBpsLbl) continue;
      const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
      const a = Math.abs(disp);
      if (a > 0 && a <= 1.0) pdfDecEvidence++;
      else if (a > 1.0) pdfWholeEvidence++;
    }
    const tblUsesDec = pdfDecEvidence > 0 && pdfWholeEvidence === 0;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchSemifabField(lbl);
      if (!matched || fields[matched.key]) continue;
      const cell = MONEY_KEYS.has(matched.key)
        ? [...row.cells].reverse().find((c) => c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps)
        : [...row.cells].reverse().find((c) => c.parsed != null);
      if (!cell || !cell.parsed) continue;
      let val: number;
      if (MONEY_KEYS.has(matched.key)) {
        const explicitSc = detectLabelScale(lbl);
        if (cell.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
          val = (Number(cell.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
        } else {
          val = Number(cell.parsed.valueMicro) / 1_000_000;
          if (cell.parsed.scaleMultiplier <= 1n && cell.scaleSource !== "row_override") {
            val = scaleMoneyValue(val, lbl, cell.rawText, tblScale, false);
          }
        }
      } else if (PCT_KEYS.has(matched.key)) {
        const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
        const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
        const isBpsField = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
        val = normalizePctValue(disp, false, cell.parsed.isPercent, isBpsField, tblUsesDec);
      } else if (matched.key === "waferCapacityWspm") {
        // RT178-06: Honor inline suffix ("45k") or label scale "(k WSPM)"/"(000s)" in PDF!
        const hasInlineK = /[kmbt]\s*$/i.test(cell.rawText.trim());
        val = hasInlineK
          ? Number(cell.parsed.valueMicro) / 1_000_000
          : (Number(cell.parsed.displayedValueMicro) / 1_000_000) * detectWspmScale(lbl);
      } else {
        val = Number(cell.parsed.displayedValueMicro) / 1_000_000;
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cell.colIndex + 1}`, label: lbl, sourceKind: "pdf" },
        rawText: cell.rawText,
      };
    }
  }

  return { fields, packages, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runSemiconductorFabAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: SemiconductorFabAuditOptions = {},
): SemiconductorFabReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 5_000));
  const pctTol = Math.max(0.05, Math.min(5.0, finiteOpt(opts.pctTolerance, 0.35)));
  const minSubsidyPct = Math.max(5, Math.min(60, finiteOpt(opts.minSubsidyPct, 20.0)));
  const minUtilPct = Math.max(50, Math.min(98, finiteOpt(opts.minUtilizationPct, 80.0)));
  const minYieldPct = Math.max(40, Math.min(99, finiteOpt(opts.minYieldPct, 75.0)));
  const minDscrX = Math.max(1.0, Math.min(5.0, finiteOpt(opts.minDscrX, 1.40)));
  const maxOfftakerSharePct = Math.max(10, Math.min(80, finiteOpt(opts.maxOfftakerSharePct, 35.0)));

  const bundle = "sheets" in source ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, packages, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  if (!hasDomainAnchor || hasExclusionSignal) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { packageCount: 0, semifabScore: 0, semifabGrade: "N/A" },
      packages: [],
      checks: [],
      warnings: [
        hasExclusionSignal
          ? "Workbook/PDF matches a non-Semiconductor-Fab asset class; skipped to prevent false positives."
          : "No Semiconductor-Fab / CHIPS-Act / EUV CapEx anchors detected (expected Fab CapEx, CHIPS Grant / §48D ITC, EUV Tool CapEx, WSPM, Utilization & Die Yield).",
      ],
    };
  }

  const checks: SemiconductorFabCheck[] = [];
  if (formulaErrors.length > 0) {
    checks.push({
      id: "SFAB-ERR",
      kind: "SFAB_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors (#DIV/0!, #REF!, #VALUE!, #NAME?, #N/A, #NUM!)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error(s): ${formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address}=${e.code}`).join(", ")}.`,
      refs: formulaErrors.slice(0, 4).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" as const })),
    });
  }

  const totalCapex = f.totalFabCapex?.value;
  const eq = f.sponsorEquity?.value;
  const debt = f.seniorProjectDebt?.value;
  const chipsGrant = f.chipsDirectGrant?.value;
  const itc48d = f.itc48dCredit?.value;
  const prepay = f.customerPrepayments?.value;
  const totSources = f.totalFundingSources?.value;
  const repSubPct = f.subsidySharePct?.value;
  const euvCapex = f.euvToolCapex?.value;
  const repEuvPct = f.euvCapexSharePct?.value;
  const wspm = f.waferCapacityWspm?.value;
  const utilPct = f.fabUtilizationPct?.value;
  const yieldPct = f.waferYieldPct?.value;
  const offtakePct = f.offtakeCoveragePct?.value;
  const cfads = f.fabCfads?.value;
  const debtSvc = f.annualDebtService?.value;
  const repDscr = f.fabDscrX?.value;

  // SFAB-NEG: Strict non-negative & domain bounds guard
  const negItems: Array<{ name: string; val: number; ref: SemiconductorFabCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Total Fab CapEx", f.totalFabCapex, true],
    ["Sponsor / JV Equity", f.sponsorEquity, false],
    ["Senior Project Debt", f.seniorProjectDebt, false],
    ["CHIPS Direct Grant", f.chipsDirectGrant, false],
    ["Section 48D ITC Credit", f.itc48dCredit, false],
    ["Customer Prepayments", f.customerPrepayments, false],
    ["Total Funding Sources", f.totalFundingSources, true],
    ["EUV / Tool CapEx", f.euvToolCapex, false],
    ["Wafer Capacity (WSPM)", f.waferCapacityWspm, true],
    ["Annual Debt Service", f.annualDebtService, true],
    ["Fab Utilization (%)", f.fabUtilizationPct, false],
    ["Wafer / Die Yield (%)", f.waferYieldPct, false],
    ["Offtake Coverage (%)", f.offtakeCoveragePct, false],
    ["Subsidy Share (%)", f.subsidySharePct, false],
    ["EUV CapEx Share (%)", f.euvCapexSharePct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const [label, fld] of [
    ["Fab Utilization (%) > 100%", f.fabUtilizationPct],
    ["Wafer / Die Yield (%) > 100%", f.waferYieldPct],
    ["Offtake Coverage (%) > 100%", f.offtakeCoveragePct],
    ["EUV CapEx Share (%) > 100%", f.euvCapexSharePct],
    ["Subsidy Share (%) > 100%", f.subsidySharePct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value > 100.01 && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const p of packages) {
    if (p.capexAmount !== undefined && p.capexAmount < 0 && p.capexRef) negItems.push({ name: `${p.packageName} CapEx`, val: p.capexAmount, ref: p.capexRef });
    if (p.wspmCapacity !== undefined && p.wspmCapacity < 0 && p.wspmRef) negItems.push({ name: `${p.packageName} WSPM`, val: p.wspmCapacity, ref: p.wspmRef });
    if (p.offtakeSharePct !== undefined && (p.offtakeSharePct < 0 || p.offtakeSharePct > 100.01) && p.shareRef) {
      negItems.push({ name: `${p.packageName} Offtake Share`, val: p.offtakeSharePct, ref: p.shareRef });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "SFAB-NEG",
      kind: "SFAB_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & Physical Bounds (Fab CapEx, CHIPS Grants, WSPM, Utilization & Yield)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // SFAB-01A / SFAB-01B: Fab Funding Sources & Uses Bridge (+ Funding vs CapEx Gap check!)
  const srcParts = [
    { v: eq, r: f.sponsorEquity?.ref },
    { v: debt, r: f.seniorProjectDebt?.ref },
    { v: chipsGrant, r: f.chipsDirectGrant?.ref },
    { v: itc48d, r: f.itc48dCredit?.ref },
    { v: prepay, r: f.customerPrepayments?.ref },
  ].filter((x) => x.v !== undefined);
  const targetFunding = totSources ?? totalCapex;
  const targetFundingRef = f.totalFundingSources?.ref ?? f.totalFabCapex?.ref;
  if (targetFunding !== undefined && srcParts.length >= 2) {
    const sumSrc = srcParts.reduce((a, b) => a + b.v!, 0);
    const diff = Math.abs(targetFunding - sumSrc);
    const tol = Math.max(matDollars, Math.abs(sumSrc) * 0.005);
    checks.push({
      id: "SFAB-01A",
      kind: "SFAB_CAPEX_FUNDING",
      category: "Fab Capital Stack & Sources/Uses",
      title: "Fab Sources & Uses Bridge: Equity + Debt + CHIPS Grant + §48D ITC + Prepayments = Total Fab Funding",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: sumSrc,
      actualValue: targetFunding,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Fab Funding (${fmtMoney(targetFunding, currency)}) ties cleanly to stacked capital sources (${fmtMoney(sumSrc, currency)}).`
          : `FUNDING STACK BREAK: Reported Total (${fmtMoney(targetFunding, currency)}) vs sum of sources (${fmtMoney(sumSrc, currency)}).`,
      refs: [targetFundingRef!, ...srcParts.map((x) => x.r!).filter(Boolean)],
    });
  }
  // RT178-01: When BOTH Total Funding Sources and Total Fab CapEx are present, verify Sources = Uses (no unfunded CapEx gap!)
  if (totSources !== undefined && totalCapex !== undefined) {
    const gapDiff = Math.abs(totSources - totalCapex);
    const gapTol = Math.max(matDollars, Math.abs(totalCapex) * 0.005);
    checks.push({
      id: "SFAB-01B",
      kind: "SFAB_CAPEX_FUNDING",
      category: "Fab Capital Stack & Sources/Uses",
      title: "Total Fab Funding Sources = Total Fab CapEx (Zero Unfunded Construction Gap)",
      status: gapDiff <= gapTol ? "PASS" : "FAIL",
      expectedValue: totalCapex,
      actualValue: totSources,
      unit: "MONEY",
      detail:
        gapDiff <= gapTol
          ? `Total Funding Sources (${fmtMoney(totSources, currency)}) fully funds Total Fab CapEx (${fmtMoney(totalCapex, currency)}).`
          : `UNFUNDED CAPEX GAP: Total Funding Sources (${fmtMoney(totSources, currency)}) vs Total Fab CapEx (${fmtMoney(totalCapex, currency)}).`,
      refs: [f.totalFundingSources!.ref, f.totalFabCapex!.ref],
    });
  }

  // SFAB-02A / SFAB-02: Public Subsidy & CHIPS+ITC Incentive Stack Ratio
  const badCapexDenom = totalCapex !== undefined && (!Number.isFinite(totalCapex) || totalCapex <= 0);
  const totalSubsidy =
    chipsGrant !== undefined || itc48d !== undefined ? (chipsGrant ?? 0) + (itc48d ?? 0) : undefined;
  const subRefs = [f.chipsDirectGrant?.ref, f.itc48dCredit?.ref].filter(Boolean) as SemiconductorFabCellRef[];
  const rawSubPct = totalSubsidy !== undefined && totalCapex !== undefined && totalCapex > 0 ? (totalSubsidy / totalCapex) * 100 : undefined;
  const compSubPct = rawSubPct !== undefined && Number.isFinite(rawSubPct) ? rawSubPct : undefined;
  if (repSubPct !== undefined && compSubPct !== undefined) {
    const diff = Math.abs(repSubPct - compSubPct);
    checks.push({
      id: "SFAB-02A",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: "Public Subsidy Ratio (%) = (CHIPS Grant + §48D ITC) / Total Fab CapEx",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compSubPct,
      actualValue: repSubPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Subsidy Ratio (${fmtPct(repSubPct)}) ties to ${fmtMoney(totalSubsidy, currency)} / ${fmtMoney(totalCapex, currency)} = ${fmtPct(compSubPct)}.`
          : `SUBSIDY RATIO BREAK: Reported (${fmtPct(repSubPct)}) vs computed ${fmtPct(compSubPct)}.`,
      refs: [f.subsidySharePct!.ref, ...subRefs, f.totalFabCapex!.ref],
    });
  }
  // RT178-02: Check BOTH lower bound (< 10% / < minSubsidyPct) on min(rep,comp) AND upper bound (> 65% / > 100%) on max(rep,comp)!
  const lowSubPct =
    repSubPct !== undefined && compSubPct !== undefined ? Math.min(repSubPct, compSubPct) : (compSubPct ?? repSubPct);
  const highSubPct =
    repSubPct !== undefined && compSubPct !== undefined ? Math.max(repSubPct, compSubPct) : (compSubPct ?? repSubPct);
  let effSubPct: number | undefined = badCapexDenom ? 0 : lowSubPct;
  if (badCapexDenom && (totalSubsidy !== undefined || repSubPct !== undefined)) {
    checks.push({
      id: "SFAB-02",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: `CHIPS-Act & §48D ITC Subsidy Support (>= ${minSubsidyPct.toFixed(1)}% / Under-Subsidized < 10.0%)`,
      status: "FAIL",
      expectedValue: minSubsidyPct,
      actualValue: 0,
      unit: "PCT",
      detail: `INVALID CAPEX DENOMINATOR: Total Fab CapEx (${totalCapex}) is <= 0; reported subsidy ratio cannot pass.`,
      refs: [f.totalFabCapex?.ref, f.subsidySharePct?.ref, ...subRefs].filter(Boolean) as SemiconductorFabCellRef[],
    });
  } else if (lowSubPct !== undefined && highSubPct !== undefined) {
    let st: "PASS" | "WARN" | "FAIL" = "PASS";
    if (lowSubPct < 10.0 || highSubPct > 100.01) {
      st = "FAIL";
      effSubPct = highSubPct > 100.01 ? highSubPct : lowSubPct;
    } else if (lowSubPct < minSubsidyPct || highSubPct > 65.0) {
      st = "WARN";
      effSubPct = highSubPct > 65.0 ? highSubPct : lowSubPct;
    } else {
      effSubPct = compSubPct ?? repSubPct;
    }
    checks.push({
      id: "SFAB-02",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: `CHIPS-Act & §48D ITC Subsidy Support (>= ${minSubsidyPct.toFixed(1)}% / Under-Subsidized < 10.0%)`,
      status: st,
      expectedValue: minSubsidyPct,
      actualValue: effSubPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Government subsidy stack (${fmtPct(effSubPct)} of Fab CapEx) provides bankable cost-gap offset (>= ${fmtPct(minSubsidyPct)}).`
          : highSubPct > 100.01
            ? `INVALID SUBSIDY RATIO: Public incentives (${fmtPct(highSubPct)}) exceed 100.0% of Total Fab CapEx.`
            : highSubPct > 65.0 && st === "WARN"
              ? `Elevated Government Milestone Reliance: Subsidies (${fmtPct(highSubPct)}) exceed 65.0% of Fab CapEx — disbursement-clawback risk.`
              : st === "FAIL"
                ? `SUBSIDY GAP BREACH: Public incentives (${fmtPct(lowSubPct)}) are below 10.0% — uncompetitive Western fab cost curve.`
                : `Below-Target Subsidy Stack: ${fmtPct(lowSubPct)} is below ${fmtPct(minSubsidyPct)} institutional CHIPS+ITC benchmark.`,
      refs: [f.subsidySharePct?.ref, ...subRefs, f.totalFabCapex?.ref].filter(Boolean) as SemiconductorFabCellRef[],
    });
  }

  // SFAB-03A / SFAB-03: EUV Lithography & Tool-CapEx Intensity
  const rawEuvPct = euvCapex !== undefined && totalCapex !== undefined && totalCapex > 0 ? (euvCapex / totalCapex) * 100 : undefined;
  const compEuvPct = rawEuvPct !== undefined && Number.isFinite(rawEuvPct) ? rawEuvPct : undefined;
  if (repEuvPct !== undefined && compEuvPct !== undefined) {
    const diff = Math.abs(repEuvPct - compEuvPct);
    checks.push({
      id: "SFAB-03A",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: "EUV / Tool-CapEx Share (%) = Equipment & EUV CapEx / Total Fab CapEx",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compEuvPct,
      actualValue: repEuvPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `EUV/Tool Share (${fmtPct(repEuvPct)}) ties to ${fmtMoney(euvCapex, currency)} / ${fmtMoney(totalCapex, currency)} = ${fmtPct(compEuvPct)}.`
          : `EUV CAPEX SHARE BREAK: Reported (${fmtPct(repEuvPct)}) vs computed ${fmtPct(compEuvPct)}.`,
      refs: [f.euvCapexSharePct!.ref, f.euvToolCapex!.ref, f.totalFabCapex!.ref],
    });
  }
  // RT178-07: Score EUV share severity across BOTH compEuvPct and repEuvPct (never let normal compEuvPct mask a breaching repEuvPct!)
  const euvSevRank = (v: number): number => (v < 45.0 || v > 92.0 ? 2 : v < 55.0 || v > 85.0 ? 1 : 0);
  let effEuvPct: number | undefined;
  if (badCapexDenom) {
    effEuvPct = 0;
  } else if (compEuvPct !== undefined && repEuvPct !== undefined) {
    effEuvPct = euvSevRank(repEuvPct) > euvSevRank(compEuvPct) ? repEuvPct : compEuvPct;
  } else {
    effEuvPct = compEuvPct ?? repEuvPct;
  }
  if (badCapexDenom && (euvCapex !== undefined || repEuvPct !== undefined)) {
    checks.push({
      id: "SFAB-03",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: "EUV / Wafer-Fab Equipment Share Discipline (55.0%–85.0% Institutional Split)",
      status: "FAIL",
      expectedValue: 70.0,
      actualValue: 0,
      unit: "PCT",
      detail: `INVALID CAPEX DENOMINATOR: Total Fab CapEx (${totalCapex}) is <= 0; reported EUV tool share cannot pass.`,
      refs: [f.totalFabCapex?.ref, f.euvToolCapex?.ref, f.euvCapexSharePct?.ref].filter(Boolean) as SemiconductorFabCellRef[],
    });
  } else if (effEuvPct !== undefined) {
    const st = effEuvPct < 45.0 || effEuvPct > 92.0 ? "FAIL" : effEuvPct < 55.0 || effEuvPct > 85.0 ? "WARN" : "PASS";
    checks.push({
      id: "SFAB-03",
      kind: "SFAB_SUBSIDY_EUV",
      category: "CHIPS-Act Subsidy & EUV Tool-CapEx Discipline",
      title: "EUV / Wafer-Fab Equipment Share Discipline (55.0%–85.0% Institutional Split)",
      status: st,
      expectedValue: 70.0,
      actualValue: effEuvPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `EUV & lithography equipment accounts for ${fmtPct(effEuvPct)} of Total Fab CapEx (within 55%–85% cleanroom-vs-tool norm).`
          : effEuvPct > 92.0
            ? `CLEANROOM UNDERSTATEMENT BREACH: Equipment share (${fmtPct(effEuvPct)}) exceeds 92.0% — cleanroom/MEP/sub-fab shell CapEx appears omitted.`
            : effEuvPct < 45.0
              ? `TOOL CAPEX UNDERSTATEMENT BREACH: Equipment share (${fmtPct(effEuvPct)}) is below 45.0% — EUV/lithography tool budget appears incomplete.`
              : `Atypical Cleanroom/Tool Split: Equipment share (${fmtPct(effEuvPct)}) sits outside standard 55%–85% mega-fab band.`,
      refs: [f.euvCapexSharePct?.ref, f.euvToolCapex?.ref, f.totalFabCapex?.ref].filter(Boolean) as SemiconductorFabCellRef[],
    });
  }

  // SFAB-04 & SFAB-04B: Wafer-Fab Utilization & Leading-Edge Die Yield
  if (utilPct !== undefined) {
    const st = utilPct < 65.0 || utilPct > 100.01 ? "FAIL" : utilPct < minUtilPct ? "WARN" : "PASS";
    checks.push({
      id: "SFAB-04",
      kind: "SFAB_OPS_YIELD",
      category: "Fab Utilization & Leading-Edge Yield Ramp",
      title: `Wafer-Fab Utilization Rate (>= ${minUtilPct.toFixed(1)}% / Breakeven Breach < 65.0%)`,
      status: st,
      expectedValue: minUtilPct,
      actualValue: utilPct,
      unit: "PCT",
      detail:
        utilPct > 100.01
          ? `INVALID UTILIZATION: Reported fab utilization (${fmtPct(utilPct)}) exceeds 100.0%.`
          : st === "PASS"
            ? `Wafer-fab utilization (${fmtPct(utilPct)}) clears fixed-depreciation breakeven (>= ${fmtPct(minUtilPct)}).`
            : st === "FAIL"
              ? `UTILIZATION BREACH: Fab utilization (${fmtPct(utilPct)}) fell below 65.0% — severe fixed-cost under-absorption risk.`
              : `Sub-Target Utilization: ${fmtPct(utilPct)} is below ${fmtPct(minUtilPct)} institutional foundry ramp target.`,
      refs: [f.fabUtilizationPct!.ref],
    });
  }
  if (yieldPct !== undefined) {
    const st = yieldPct < 55.0 || yieldPct > 100.01 ? "FAIL" : yieldPct < minYieldPct ? "WARN" : "PASS";
    checks.push({
      id: "SFAB-04B",
      kind: "SFAB_OPS_YIELD",
      category: "Fab Utilization & Leading-Edge Yield Ramp",
      title: `Leading-Edge Die / Wafer Yield (>= ${minYieldPct.toFixed(1)}% / Unbankable Yield < 55.0%)`,
      status: st,
      expectedValue: minYieldPct,
      actualValue: yieldPct,
      unit: "PCT",
      detail:
        yieldPct > 100.01
          ? `INVALID DIE YIELD: Reported yield (${fmtPct(yieldPct)}) exceeds 100.0%.`
          : st === "PASS"
            ? `Commercial wafer/die yield (${fmtPct(yieldPct)}) meets leading-edge ramp benchmark (>= ${fmtPct(minYieldPct)}).`
            : st === "FAIL"
              ? `YIELD COLLAPSE BREACH: Die yield (${fmtPct(yieldPct)}) is below 55.0% — gross-margin negative leading-edge ramp.`
              : `Sub-Mature Yield Ramp: ${fmtPct(yieldPct)} is below ${fmtPct(minYieldPct)} target commercial yield.`,
      refs: [f.waferYieldPct!.ref],
    });
  }

  // SFAB-05: Customer Take-or-Pay Offtake Coverage
  if (offtakePct !== undefined) {
    const st = offtakePct < 35.0 || offtakePct > 100.01 ? "FAIL" : offtakePct < 60.0 ? "WARN" : "PASS";
    checks.push({
      id: "SFAB-05",
      kind: "SFAB_DEBT_OFFTAKE",
      category: "Project-Debt DSCR & Take-or-Pay Offtake",
      title: "Customer Take-or-Pay Wafer Offtake Coverage (>= 60.0% / Merchant Risk < 35.0%)",
      status: st,
      expectedValue: 60.0,
      actualValue: offtakePct,
      unit: "PCT",
      detail:
        offtakePct > 100.01
          ? `INVALID OFFTAKE COVERAGE: Reported coverage (${fmtPct(offtakePct)}) exceeds 100.0%.`
          : st === "PASS"
            ? `Contracted take-or-pay wafer offtake (${fmtPct(offtakePct)}) anchors fab revenue stability (>= 60.0%).`
            : st === "FAIL"
              ? `MERCHANT FAB BREACH: Take-or-pay coverage (${fmtPct(offtakePct)}) is below 35.0% — excessive uncontracted foundry volume risk.`
              : `Partial Offtake Coverage: ${fmtPct(offtakePct)} is below 60.0% institutional project-finance standard.`,
      refs: [f.offtakeCoveragePct!.ref],
    });
  }

  // SFAB-06A / SFAB-06: Fab Project-Debt DSCR (CFADS / Annual Debt Service)
  const badDsDenom = debtSvc !== undefined && (!Number.isFinite(debtSvc) || debtSvc <= 0);
  const rawDscr = cfads !== undefined && debtSvc !== undefined && debtSvc > 0 ? cfads / debtSvc : undefined;
  const compDscr = rawDscr !== undefined && Number.isFinite(rawDscr) ? rawDscr : undefined;
  if (repDscr !== undefined && compDscr !== undefined) {
    const diff = Math.abs(repDscr - compDscr);
    checks.push({
      id: "SFAB-06A",
      kind: "SFAB_DEBT_OFFTAKE",
      category: "Project-Debt DSCR & Take-or-Pay Offtake",
      title: "Fab Project-Debt DSCR (x) = Fab CFADS / Annual Debt Service",
      status: diff <= 0.03 ? "PASS" : "FAIL",
      expectedValue: compDscr,
      actualValue: repDscr,
      unit: "MULTIPLE",
      detail:
        diff <= 0.03
          ? `Fab DSCR (${fmtMult(repDscr)}) ties to ${fmtMoney(cfads, currency)} / ${fmtMoney(debtSvc, currency)} = ${fmtMult(compDscr)}.`
          : `DSCR BRIDGE BREAK: Reported (${fmtMult(repDscr)}) vs computed ${fmtMult(compDscr)}.`,
      refs: [f.fabDscrX!.ref, f.fabCfads!.ref, f.annualDebtService!.ref],
    });
  }
  const worstDscr = badDsDenom
    ? 0
    : repDscr !== undefined && compDscr !== undefined
      ? Math.min(repDscr, compDscr)
      : (compDscr ?? repDscr);
  if (badDsDenom) {
    checks.push({
      id: "SFAB-06",
      kind: "SFAB_DEBT_OFFTAKE",
      category: "Project-Debt DSCR & Take-or-Pay Offtake",
      title: `Fab Project-Debt DSCR Covenant (>= ${minDscrX.toFixed(2)}x / Hard Breach < 1.15x)`,
      status: "FAIL",
      expectedValue: minDscrX,
      actualValue: 0,
      unit: "MULTIPLE",
      detail: `INVALID DEBT SERVICE DENOMINATOR: Annual Debt Service (${debtSvc}) is <= 0; reported DSCR cannot pass.`,
      refs: [f.annualDebtService?.ref, f.fabDscrX?.ref, f.fabCfads?.ref].filter(Boolean) as SemiconductorFabCellRef[],
    });
  } else if (worstDscr !== undefined) {
    const st = worstDscr < 1.15 ? "FAIL" : worstDscr < minDscrX ? "WARN" : "PASS";
    checks.push({
      id: "SFAB-06",
      kind: "SFAB_DEBT_OFFTAKE",
      category: "Project-Debt DSCR & Take-or-Pay Offtake",
      title: `Fab Project-Debt DSCR Covenant (>= ${minDscrX.toFixed(2)}x / Hard Breach < 1.15x)`,
      status: st,
      expectedValue: minDscrX,
      actualValue: worstDscr,
      unit: "MULTIPLE",
      detail:
        st === "PASS"
          ? `Fab DSCR (${fmtMult(worstDscr)}) satisfies project-finance lender covenant (>= ${fmtMult(minDscrX)}).`
          : st === "FAIL"
            ? `DSCR COVENANT BREACH: Fab DSCR (${fmtMult(worstDscr)}) fell below 1.15x lock-up / default threshold.`
            : `Tight DSCR Cushion: ${fmtMult(worstDscr)} is below ${fmtMult(minDscrX)} target project-debt coverage.`,
      refs: [f.fabDscrX?.ref, f.fabCfads?.ref, f.annualDebtService?.ref].filter(Boolean) as SemiconductorFabCellRef[],
    });
  }

  // SFAB-07A / SFAB-07B / SFAB-07C: Tool-Package CapEx, WSPM Capacity & Single-Offtaker Concentration
  let scheduleSumCapex: number | undefined;
  let scheduleSumWspm: number | undefined;
  let maxOfftakerShareFound: number | undefined;

  if (packages.length > 0) {
    const groups = new Map<number, SemiconductorFabPackageRow[]>();
    for (const p of packages) {
      const k = p.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(p);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    // SFAB-07A: CapEx schedule tie-out vs Total Fab CapEx (RT178-09: Only fall back to EUV Tool CapEx if there is a single CapEx table, so a passing EUV sub-table NEVER hides a Total Fab CapEx break!)
    if (totalCapex !== undefined) {
      const capexGroups = gList
        .map((grp) => grp.filter((x) => x.capexAmount !== undefined))
        .filter((rows) => rows.length > 0);
      if (capexGroups.length > 0) {
        let bestSum = 0;
        let bestDiff = Infinity;
        let bestRows = capexGroups[0]!;
        let matchedTarget = totalCapex;
        let matchedTargetRef = f.totalFabCapex!.ref;
        let matchedLabel = "Total Fab CapEx";
        for (const rows of capexGroups) {
          const s = rows.reduce((a, x) => a + (x.capexAmount ?? 0), 0);
          const dTot = Math.abs(s - totalCapex);
          if (dTot < bestDiff) {
            bestDiff = dTot;
            bestSum = s;
            bestRows = rows;
          }
        }
        if (capexGroups.length === 1 && euvCapex !== undefined) {
          const s = bestSum;
          const dEuv = Math.abs(s - euvCapex);
          if (dEuv < bestDiff && dEuv <= Math.max(matDollars, Math.abs(euvCapex) * 0.005)) {
            bestDiff = dEuv;
            matchedTarget = euvCapex;
            matchedTargetRef = f.euvToolCapex!.ref;
            matchedLabel = "EUV / Tool CapEx";
          }
        }
        scheduleSumCapex = bestSum;
        const tol = Math.max(matDollars, Math.abs(matchedTarget) * 0.005);
        checks.push({
          id: "SFAB-07A",
          kind: "SFAB_SCHEDULE",
          category: "Fab Module, Tool-Package & Offtaker Schedule",
          title: `Fab-Package Schedule Sum CapEx = Reported ${matchedLabel}`,
          status: bestDiff <= tol ? "PASS" : "FAIL",
          expectedValue: matchedTarget,
          actualValue: bestSum,
          unit: "MONEY",
          detail:
            bestDiff <= tol
              ? `${bestRows.length} fab/tool packages sum to ${fmtMoney(bestSum, currency)}, tying to ${matchedLabel} (${fmtMoney(matchedTarget, currency)}).`
              : `CAPEX SCHEDULE BREAK: Sum of ${bestRows.length} packages (${fmtMoney(bestSum, currency)}) vs ${matchedLabel} (${fmtMoney(matchedTarget, currency)}).`,
          refs: [matchedTargetRef, ...bestRows.slice(0, 4).map((x) => x.capexRef!).filter(Boolean)],
        });
      }
    }

    // SFAB-07C: Hoisted WSPM schedule tie-out (runs independently of CapEx!)
    if (wspm !== undefined) {
      let bestWspmSum = 0;
      let bestWspmDiff = Infinity;
      let bestWspmRows: SemiconductorFabPackageRow[] = [];
      for (const grp of gList) {
        const rows = grp.filter((x) => x.wspmCapacity !== undefined);
        if (rows.length === 0) continue;
        const s = rows.reduce((a, x) => a + (x.wspmCapacity ?? 0), 0);
        const d = Math.abs(s - wspm);
        if (d < bestWspmDiff) {
          bestWspmDiff = d;
          bestWspmSum = s;
          bestWspmRows = rows;
        }
      }
      if (bestWspmRows.length > 0) {
        scheduleSumWspm = bestWspmSum;
        const wTol = Math.max(100, Math.abs(wspm) * 0.005);
        checks.push({
          id: "SFAB-07C",
          kind: "SFAB_SCHEDULE",
          category: "Fab Module, Tool-Package & Offtaker Schedule",
          title: "Fab-Module Schedule Sum Wafer Capacity (WSPM) = Reported Total WSPM",
          status: bestWspmDiff <= wTol ? "PASS" : "FAIL",
          expectedValue: wspm,
          actualValue: bestWspmSum,
          unit: "WSPM",
          detail:
            bestWspmDiff <= wTol
              ? `${bestWspmRows.length} fab modules sum to ${fmtWspm(bestWspmSum)}, tying to Total Capacity (${fmtWspm(wspm)}).`
              : `WSPM CAPACITY SCHEDULE BREAK: Sum of ${bestWspmRows.length} modules (${fmtWspm(bestWspmSum)}) vs Total Capacity (${fmtWspm(wspm)}).`,
          refs: [f.waferCapacityWspm!.ref, ...bestWspmRows.slice(0, 4).map((x) => x.wspmRef!).filter(Boolean)],
        });
      }
    }

    // SFAB-07B & SFAB-07D: Single-Anchor Offtaker Concentration Cap + Total Offtake Schedule Cap (<= 100%) & Coverage Tie-Out!
    let worstShare = -1;
    let worstName = "";
    let worstRefs: SemiconductorFabCellRef[] = [];
    let bestShareSum: number | undefined;
    let bestShareSumRefs: SemiconductorFabCellRef[] = [];
    let overSoldSum: number | undefined;
    let overSoldRefs: SemiconductorFabCellRef[] = [];
    for (const grp of gList) {
      const shareRows = grp.filter((p) => p.offtakeSharePct !== undefined && p.offtakeSharePct > 0);
      if (shareRows.length === 0) continue;
      const grpSum = shareRows.reduce((a, x) => a + (x.offtakeSharePct ?? 0), 0);
      const grpRefs = shareRows.slice(0, 4).map((x) => x.shareRef!).filter(Boolean);
      if (grpSum > 100.01 && (overSoldSum === undefined || grpSum > overSoldSum)) {
        overSoldSum = grpSum;
        overSoldRefs = grpRefs;
      }
      if (bestShareSum === undefined || (offtakePct !== undefined && Math.abs(grpSum - offtakePct) < Math.abs(bestShareSum - offtakePct))) {
        bestShareSum = grpSum;
        bestShareSumRefs = grpRefs;
      }
      const byCust = new Map<string, { display: string; pct: number; refs: SemiconductorFabCellRef[] }>();
      for (const p of shareRows) {
        const disp = p.packageName.trim();
        if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various|multiple)$/i.test(disp)) continue;
        const key = disp.toLowerCase();
        const cur = byCust.get(key) ?? { display: disp, pct: 0, refs: [] };
        cur.pct += p.offtakeSharePct!;
        if (p.shareRef && cur.refs.length < 4) cur.refs.push(p.shareRef);
        byCust.set(key, cur);
      }
      for (const e of byCust.values()) {
        if (e.pct > worstShare) {
          worstShare = e.pct;
          worstName = e.display;
          worstRefs = e.refs;
        }
      }
    }
    if (worstName && worstShare >= 0) {
      maxOfftakerShareFound = worstShare;
      const st = maxOfftakerShareFound > 50.0 ? "FAIL" : maxOfftakerShareFound > maxOfftakerSharePct ? "WARN" : "PASS";
      checks.push({
        id: "SFAB-07B",
        kind: "SFAB_SCHEDULE",
        category: "Fab Module, Tool-Package & Offtaker Schedule",
        title: `Single-Anchor Wafer Offtaker Share Cap (<= ${maxOfftakerSharePct.toFixed(1)}% / Hard Cap > 50.0%)`,
        status: st,
        expectedValue: maxOfftakerSharePct,
        actualValue: maxOfftakerShareFound,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest wafer offtaker (${worstName}: ${fmtPct(maxOfftakerShareFound)}) is well diversified (<= ${fmtPct(maxOfftakerSharePct)}).`
            : st === "FAIL"
              ? `ANCHOR OFFTAKER CONCENTRATION BREACH: ${worstName} represents ${fmtPct(maxOfftakerShareFound)} (> 50.0%) of fab volume — acute customer-walkaway risk.`
              : `Elevated Anchor Offtaker Share: ${worstName} is ${fmtPct(maxOfftakerShareFound)} (> ${fmtPct(maxOfftakerSharePct)} target cap).`,
        refs: worstRefs,
      });
    }
    // RT178-03: Catch over-sold fab capacity (> 100%) and Offtake Schedule vs Reported Offtake Coverage mismatch!
    if (overSoldSum !== undefined) {
      checks.push({
        id: "SFAB-07D",
        kind: "SFAB_SCHEDULE",
        category: "Fab Module, Tool-Package & Offtaker Schedule",
        title: "Offtake Schedule Total Share <= 100.0% & Tie-Out to Reported Offtake Coverage",
        status: "FAIL",
        expectedValue: offtakePct ?? 100.0,
        actualValue: overSoldSum,
        unit: "PCT",
        detail: `OVER-SOLD FAB CAPACITY BREACH: Sum of customer offtake shares (${fmtPct(overSoldSum)}) exceeds 100.0% of fab capacity.`,
        refs: [f.offtakeCoveragePct?.ref, ...overSoldRefs].filter(Boolean) as SemiconductorFabCellRef[],
      });
    } else if (bestShareSum !== undefined && offtakePct !== undefined) {
      const sDiff = Math.abs(bestShareSum - offtakePct);
      checks.push({
        id: "SFAB-07D",
        kind: "SFAB_SCHEDULE",
        category: "Fab Module, Tool-Package & Offtaker Schedule",
        title: "Offtake Schedule Total Share <= 100.0% & Tie-Out to Reported Offtake Coverage",
        status: sDiff <= pctTol ? "PASS" : "FAIL",
        expectedValue: offtakePct,
        actualValue: bestShareSum,
        unit: "PCT",
        detail:
          sDiff <= pctTol
            ? `Customer offtake schedule sums to ${fmtPct(bestShareSum)}, tying to reported Take-or-Pay Offtake Coverage (${fmtPct(offtakePct)}).`
            : `OFFTAKE SCHEDULE BREAK: Customer shares sum to ${fmtPct(bestShareSum)} vs reported Take-or-Pay Offtake Coverage (${fmtPct(offtakePct)}).`,
        refs: [f.offtakeCoveragePct!.ref, ...bestShareSumRefs],
      });
    }
  }

  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { packageCount: packages.length, semifabScore: 0, semifabGrade: "N/A" },
      packages,
      checks: [],
      warnings: ["Detected Semiconductor-Fab keywords, but insufficient numeric metrics to evaluate CHIPS/EUV/DSCR proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 15 - warningCount * 5;
  if (formulaErrors.length > 0 || negItems.length > 0) score = Math.min(score, 40);
  if (checks.some((c) => (c.id === "SFAB-01A" || c.id === "SFAB-01B" || c.id === "SFAB-04" || c.id === "SFAB-04B" || c.id === "SFAB-06") && c.status === "FAIL")) {
    score = Math.min(score, 50);
  }
  score = Math.max(0, Math.min(100, Math.round(score)));
  const semifabGrade: SemiconductorFabMetrics["semifabGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: SemiconductorFabReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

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
      totalFabCapex: totalCapex,
      sponsorEquity: eq,
      seniorProjectDebt: debt,
      chipsDirectGrant: chipsGrant,
      itc48dCredit: itc48d,
      customerPrepayments: prepay,
      totalFundingSources: totSources,
      subsidySharePct: effSubPct,
      euvToolCapex: euvCapex,
      euvCapexSharePct: effEuvPct,
      waferCapacityWspm: wspm,
      fabUtilizationPct: utilPct,
      waferYieldPct: yieldPct,
      offtakeCoveragePct: offtakePct,
      fabCfads: cfads,
      annualDebtService: debtSvc,
      fabDscrX: worstDscr,
      packageCount: packages.length,
      scheduleSumCapex,
      scheduleSumWspm,
      maxOfftakerSharePct: maxOfftakerShareFound,
      semifabScore: score,
      semifabGrade,
    },
    packages,
    checks,
    warnings,
  };
}

function escMd(s: string): string {
  return s
    .replace(/[\u0000-\u001F\u007F\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/`/g, "\\`")
    .replace(/[*_~<>]/g, (ch) => `\\${ch}`);
}

export function renderSemiconductorFabMarkdown(report: SemiconductorFabReport, meta?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot Semiconductor-Fab, CHIPS-Act Grant & EUV Tool-CapEx Audit Memo`,
    ``,
    `- **Engine Version:** v${escMd(report.version)}`,
    `- **Source:** ${escMd(report.sourceName)} (${escMd(report.periodLabel)})`,
    `- **Currency:** ${escMd(ccy)}`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Foundry Sponsor:** ${escMd(meta.clientName)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${escMd(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${escMd(meta.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** — Fab Financing Integrity Score **${m.semifabScore}/100 (${m.semifabGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Mega-Fab Capital Stack, CHIPS/EUV & Operations Metrics (${escMd(ccy)})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Total Fab CapEx | ${fmtMoney(m.totalFabCapex, ccy)} |`,
    `| EUV / Tool CapEx (Share %) | ${fmtMoney(m.euvToolCapex, ccy)} (${fmtPct(m.euvCapexSharePct)}) |`,
    `| CHIPS Direct Grant / §48D ITC (Subsidy %) | ${fmtMoney(m.chipsDirectGrant, ccy)} / ${fmtMoney(m.itc48dCredit, ccy)} (${fmtPct(m.subsidySharePct)}) |`,
    `| Sponsor Equity / Project Debt / Prepayments | ${fmtMoney(m.sponsorEquity, ccy)} / ${fmtMoney(m.seniorProjectDebt, ccy)} / ${fmtMoney(m.customerPrepayments, ccy)} |`,
    `| Wafer Capacity / Utilization / Die Yield | ${fmtWspm(m.waferCapacityWspm)} / ${fmtPct(m.fabUtilizationPct)} / ${fmtPct(m.waferYieldPct)} |`,
    `| Take-or-Pay Offtake / Fab Project DSCR | ${fmtPct(m.offtakeCoveragePct)} / ${fmtMult(m.fabDscrX)} |`,
    `| Packages / Largest Offtaker Share | ${m.packageCount} / ${fmtPct(m.maxOfftakerSharePct)} |`,
    ``,
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Refs |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  const fmtVal = (v: number | undefined, unit: SemiconductorFabCheck["unit"]) => {
    if (v === undefined) return "—";
    if (unit === "MONEY") return fmtMoney(v, ccy);
    if (unit === "PCT") return fmtPct(v);
    if (unit === "MULTIPLE") return fmtMult(v);
    if (unit === "WSPM") return fmtWspm(v);
    return String(v);
  };
  for (const c of report.checks) {
    const refsStr = c.refs.slice(0, 4).map((r) => `${escMd(r.sheet)}!${escMd(r.address)}`).join(", ") || "—";
    lines.push(`| ${c.id} | ${escMd(c.category)} | ${escMd(c.title)} | ${fmtVal(c.expectedValue, c.unit)} | ${fmtVal(c.actualValue, c.unit)} | **${c.status}** | ${refsStr} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Advisory Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  lines.push(``);
  return lines.join("\n");
}
