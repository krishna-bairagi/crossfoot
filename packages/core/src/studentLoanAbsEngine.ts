// Crossfoot v17.4.0 — Enterprise Platform Super-Engine #52:
// Institutional Student-Loan & Education Finance ABS Securitization Engine
// (FFELP & Private Student Loan Master Trusts — SLMA / Navient / SoFi / Nelnet / SMB Private Education:
// Total Trust Assets = Loan Pool + Reserve Account + Capitalized Interest Account,
// Total Notes = Senior Class A + Subordinate Class B/C,
// Total Parity Ratio [>= 101.0% Release / < 100.0% Turbo Trigger] & Senior Parity Ratio [>= 105.0%],
// Reserve Account Floor, WAC + Special Allowance Payment [SAP] − Floor Rebate = Net Asset Yield,
// Net Excess Spread = Net Asset Yield − Note Funding Cost − Servicing/Admin Fee,
// Borrower Status Mix 100% Conservation [Repayment + In-School + Grace + Deferment + Forbearance = 100%],
// Forbearance & Non-Paying Ceilings, FFELP Federal DOE Guarantee %, Cumulative Default Ceiling,
// CPR Legal Final Maturity Extension Risk & Multi-Tranche Class A/B/C Note Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type StudentLoanAbsCheckStatus = "PASS" | "WARN" | "FAIL";

export type StudentLoanAbsCheckKind =
  | "SLABS_PARITY_WATERFALL"
  | "SLABS_YIELD_SPREAD"
  | "SLABS_BORROWER_CREDIT"
  | "SLABS_TRANCHE_SCHEDULE"
  | "SLABS_FORMULA_INTEGRITY";

export interface StudentLoanAbsCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface StudentLoanAbsCheck {
  id: string;
  kind: StudentLoanAbsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "COUNT" | "YEAR";
  currency?: string;
  status: StudentLoanAbsCheckStatus;
  detail: string;
  refs: StudentLoanAbsCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface StudentLoanAbsTrancheRow {
  trancheName: string;
  row: number;
  tableIdx: number;
  trancheClass?: string;
  rating?: string;
  principalBalance?: number;
  couponPct?: number;
  walYears?: number;
  legalFinalYear?: number;
  refs: {
    principalBalance?: StudentLoanAbsCellRef;
    couponPct?: StudentLoanAbsCellRef;
    walYears?: StudentLoanAbsCellRef;
    legalFinalYear?: StudentLoanAbsCellRef;
  };
}

export interface StudentLoanAbsMetrics {
  currency: string;
  loanPoolBalance?: number;
  reserveAccountBalance?: number;
  specifiedReserveFloor?: number;
  capitalizedInterestBalance?: number;
  accruedInterestAndCash?: number;
  totalTrustAssets?: number;
  totalNotesOutstanding?: number;
  seniorClassANotes?: number;
  subordinateNotes?: number;
  totalParityRatioPct?: number;
  seniorParityRatioPct?: number;
  wacPct?: number;
  sapSpreadPct?: number;
  floorIncomeRebatePct?: number;
  netAssetYieldPct?: number;
  weightedAvgNoteCouponPct?: number;
  servicingAdminFeePct?: number;
  netExcessSpreadPct?: number;
  repaymentPct?: number;
  inSchoolPct?: number;
  gracePct?: number;
  defermentPct?: number;
  forbearancePct?: number;
  nonPayingSharePct?: number;
  federalGuaranteePct?: number;
  cprPct?: number;
  cdrPct?: number;
  cumulativeDefaultPct?: number;
  trancheCount: number;
  scheduleTotalNotes?: number;
  scheduleClassANotes?: number;
  scheduleWeightedCouponPct?: number;
  slabsScore: number;
  slabsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface StudentLoanAbsReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: StudentLoanAbsMetrics;
  checks: StudentLoanAbsCheck[];
  tranches: StudentLoanAbsTrancheRow[];
  warnings: string[];
}

export interface StudentLoanAbsOptions {
  materiality?: number;
  currency?: string;
  minTotalParityPct?: number;
  minSeniorParityPct?: number;
  minExcessSpreadPct?: number;
  maxForbearancePct?: number;
  maxNonPayingPct?: number;
  maxCumDefaultPct?: number;
  minCprPct?: number;
}

export interface StudentLoanAbsAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  options?: StudentLoanAbsOptions;
}

interface ExtractedMetric {
  value: number;
  ref: StudentLoanAbsCellRef;
  rawLabel: string;
}

interface SheetMetricBag {
  sheetName: string;
  currency: string;
  metrics: Map<string, ExtractedMetric>;
  tranches: StudentLoanAbsTrancheRow[];
  formulaErrors: Array<{ address: string; formula: string; error: string }>;
  staleCount: number;
  hasExplicitAnchor: boolean;
  distinctSignalCount: number;
}

const SLABS_METRIC_PATTERNS: Array<{
  key: string;
  kind: "MONEY" | "PCT";
  patterns: RegExp[];
  exclude?: RegExp;
}> = [
  // PCT patterns FIRST so percent labels never collide with MONEY patterns!
  {
    key: "totalParityRatioPct",
    kind: "PCT",
    patterns: [
      /\b(?:total|overall|trust|asset)\s+parity\s*(?:ratio)?\b/i,
      /\bparity\s+ratio\b/i,
    ],
    exclude: /\b(?:senior|class\s*[abc]|subordinat\w*|junior|trigger|floor|minimum|release|turbo|target|covenant|threshold|test|requirement|dollar|amount)\b/i,
  },
  {
    key: "seniorParityRatioPct",
    kind: "PCT",
    patterns: [
      /\b(?:senior|class\s*a)\s+parity\s*(?:ratio)?\b/i,
    ],
    exclude: /\b(?:trigger|floor|minimum|release|turbo|target|covenant|threshold|test|requirement|dollar|amount)\b/i,
  },
  {
    key: "federalGuaranteePct",
    kind: "PCT",
    patterns: [
      /\b(?:ffelp\s+)?(?:federal|doe|government)\s+guarantee\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|share|coverage|rate)\b)?/i,
      /\bweighted[\s-]*average\s+guarantee\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|rate)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|balance|claim)\b|\$\s*[mkb]/i,
  },
  {
    key: "repaymentPct",
    kind: "PCT",
    patterns: [
      /\b(?:borrowers?\s+in\s+|active\s+)?repayment\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status)\b)/i,
      /\bin[\s-]*repayment\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|balance|principal|period|term)\b|\$\s*[mkb]/i,
  },
  {
    key: "inSchoolPct",
    kind: "PCT",
    patterns: [
      /\bin[\s-]*school\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|balance|principal)\b|\$\s*[mkb]/i,
  },
  {
    key: "gracePct",
    kind: "PCT",
    patterns: [
      /\bgrace(?:\s+period)?\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status)\b)/i,
      /\bin[\s-]*grace\b/i,
    ],
    exclude: /\b(?:dollar|amount|balance|months?|days?)\b|\$\s*[mkb]/i,
  },
  {
    key: "defermentPct",
    kind: "PCT",
    patterns: [
      /\b(?:in[\s-]*)?deferment\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status|rate)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|balance|principal|months?)\b|\$\s*[mkb]/i,
  },
  {
    key: "forbearancePct",
    kind: "PCT",
    patterns: [
      /\b(?:in[\s-]*)?forbearance\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|status|rate)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|balance|principal|trigger|ceiling|max|limit|cap|months?)\b|\$\s*[mkb]/i,
  },
  {
    key: "wacPct",
    kind: "PCT",
    patterns: [
      /\bweighted[\s-]*average\s+(?:borrower\s+)?(?:coupon|interest\s+rate)\b/i,
      /\b(?:borrower|pool|loan)\s+wac\b/i,
      /\bwac\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)/i,
    ],
    exclude: /\b(?:note|bond|tranche|dollar|amount)\b/i,
  },
  {
    key: "sapSpreadPct",
    kind: "PCT",
    patterns: [
      /\bspecial\s+allowance\s+payment\s*(?:\(\s*sap\s*\))?\s*(?:spread|rate|yield|\(\s*%\s*\)|%)?/i,
      /\bsap\s+(?:spread|rate|yield|margin)\b/i,
    ],
    exclude: /\b(?:dollar|amount|collections?)\b|\$\s*[mkb]/i,
  },
  {
    key: "floorIncomeRebatePct",
    kind: "PCT",
    patterns: [
      /\bfloor\s+income\s+rebate\s*(?:rate|drag|\(\s*%\s*\)|%|pct)?/i,
    ],
    exclude: /\b(?:dollar|amount|liability|payable)\b|\$\s*[mkb]/i,
  },
  {
    key: "netAssetYieldPct",
    kind: "PCT",
    patterns: [
      /\b(?:net\s+)?(?:student\s+loan\s+|trust\s+)?asset\s+yield\b/i,
      /\bnet\s+loan\s+(?:pool\s+)?yield\b/i,
    ],
    exclude: /\b(?:dollar|amount)\b|\$\s*[mkb]/i,
  },
  {
    key: "weightedAvgNoteCouponPct",
    kind: "PCT",
    patterns: [
      /\bweighted[\s-]*(?:average|avg\.?)\s+(?:note|bond|tranche)\s+(?:coupon|cost|interest\s+rate)\b/i,
      /\b(?:note|bond)\s+funding\s+cost\b/i,
      /\bwtd\.?\s*avg\.?\s*(?:note|bond)\s+(?:coupon|rate)\b/i,
    ],
    exclude: /\b(?:dollar|amount|expense)\b|\$\s*[mkb]/i,
  },
  {
    key: "servicingAdminFeePct",
    kind: "PCT",
    patterns: [
      /\bservicing\s*(?:(?:&|and|\/)\s*admin(?:istration)?)?\s+fee\s*(?:rate|\(\s*%\s*\)|%|pct)?/i,
      /\bmaster\s+servicer\s+fee\s*(?:rate|\(\s*%\s*\)|%|pct)?/i,
    ],
    exclude: /\b(?:dollar|amount|expense)\b|\$\s*[mkb]/i,
  },
  {
    key: "netExcessSpreadPct",
    kind: "PCT",
    patterns: [
      /\b(?:net\s+)?excess\s+spread\b/i,
    ],
    exclude: /\b(?:3[\s-]*month|3m|rolling|trigger|floor|minimum|dollar|amount)\b|\$\s*[mkb]/i,
  },
  {
    key: "cprPct",
    kind: "PCT",
    patterns: [
      /\bconstant\s+prepayment\s+rate\b/i,
      /\b(?:annualized\s+)?(?:prepayment\s+speed\s*\(\s*)?\bcpr\b/i,
    ],
    exclude: /\b(?:trigger|floor|minimum|dollar|amount)\b/i,
  },
  {
    key: "cdrPct",
    kind: "PCT",
    patterns: [
      /\bconstant\s+default\s+rate\b/i,
      /\b(?:annualized\s+)?\bcdr\b/i,
    ],
    exclude: /\b(?:trigger|ceiling|max|dollar|amount)\b/i,
  },
  {
    key: "cumulativeDefaultPct",
    kind: "PCT",
    patterns: [
      /\bcumulative\s+(?:gross\s+|net\s+)?default\s*(?:rate|\(\s*%\s*\)|%|pct)?/i,
    ],
    exclude: /\b(?:trigger|ceiling|max|limit|dollar|amount)\b|\$\s*[mkb]/i,
  },
  // MONEY patterns
  {
    key: "loanPoolBalance",
    kind: "MONEY",
    patterns: [
      /\b(?:student\s+|education\s+|ffelp\s+|private\s+)?loan\s+pool\s+(?:principal\s+)?balance\b/i,
      /\b(?:eligible\s+)?student\s+loan\s+(?:principal\s+)?balance\b/i,
      /\btotal\s+loan\s+pool\s+(?:balance|principal)\b/i,
      /\bpool\s+principal\s+balance\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|share|parity|wac|yield|rate)\b/i,
  },
  {
    key: "specifiedReserveFloor",
    kind: "MONEY",
    patterns: [
      /\b(?:specified|minimum|required)\s+reserve\s+(?:account\s+)?(?:floor|balance|amount|requirement)\b/i,
      /\breserve\s+account\s+(?:floor|minimum|requirement)\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio)\b/i,
  },
  {
    key: "capitalizedInterestBalance",
    kind: "MONEY",
    patterns: [
      /\bcapitalized\s+interest\s+(?:reserve\s+)?(?:account|fund|reserve)(?:\s+(?:balance|amount))?\b/i,
      /\bcap[\s-]*i\s+(?:reserve\s+)?(?:account|fund|reserve)(?:\s+(?:balance|amount))?\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio)\b/i,
  },
  {
    key: "reserveAccountBalance",
    kind: "MONEY",
    patterns: [
      /\breserve\s+(?:account|fund)\s*(?:balance|amount)?\b/i,
      /\bdebt\s+service\s+reserve\s+(?:account|balance)\b/i,
    ],
    exclude: /%|\b(?:capitalized\s+interest|cap[\s-]*i|specified|minimum|required|floor|percent|pct|ratio|dsrf)\b/i,
  },
  {
    key: "accruedInterestAndCash",
    kind: "MONEY",
    patterns: [
      /\baccrued\s+interest\s*(?:(?:&|and)\s*(?:collection\s+)?cash|receivable)\b/i,
      /\bcollection\s+account\s+(?:cash|balance|amount)\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio)\b/i,
  },
  {
    key: "totalTrustAssets",
    kind: "MONEY",
    patterns: [
      /\btotal\s+(?:trust|adjusted\s+pool)\s+(?:assets|balance)\b/i,
      /\badjusted\s+pool\s+balance\b/i,
      /\btotal\s+parity\s+assets\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|parity\s+ratio)\b/i,
  },
  {
    key: "totalNotesOutstanding",
    kind: "MONEY",
    patterns: [
      /\btotal\s+(?:abs\s+|trust\s+|student\s+loan\s+)?notes?\s+(?:outstanding|balance|principal|par)\b/i,
      /\baggregate\s+notes?\s+(?:outstanding|balance)\b/i,
    ],
    exclude: /%|\b(?:senior|class\s*a|subordinat\w*|percent|pct|ratio|coupon|rate)\b/i,
  },
  {
    key: "seniorClassANotes",
    kind: "MONEY",
    patterns: [
      /\b(?:senior\s+)?class\s*a\s+notes?(?:\s+(?:outstanding|balance|principal|par))?\b/i,
      /\bsenior\s+(?:notes?|tranches?)\s+(?:outstanding|balance|principal|par)\b/i,
    ],
    exclude: /%|\b(?:parity|subordinat\w*|enhancement|percent|pct|ratio|coupon|rate)\b/i,
  },
  {
    key: "subordinateNotes",
    kind: "MONEY",
    patterns: [
      /\bsubordinat(?:e|ed)\s+(?:class\s*[bc](?:\s*[/+&]\s*[cd])?\s+)?notes?(?:\s+(?:outstanding|balance|principal|par))?\b/i,
      /\bclass\s*b(?:\s*[/+&]\s*c)?\s+notes?(?:\s+(?:outstanding|balance|principal|par))?\b/i,
    ],
    exclude: /%|\b(?:parity|percent|pct|ratio|coupon|rate)\b/i,
  },
];

const SLABS_EXPLICIT_ANCHOR_RE =
  /\b(?:ffelp|student\s+loan\s+(?:abs|trust|master\s+trust|securitization|pool)|private\s+student\s+loan|education\s+(?:loan|finance)\s+(?:abs|trust)|special\s+allowance\s+payment|floor\s+income\s+rebate|capitalized\s+interest\s+account|in[\s-]*school\s*(?:\(\s*%\s*\)|%|share|status)|sallie\s+mae|navient|nelnet|slma|slm\s+student|smb\s+private\s+education)\b/i;

const SLABS_DISQUALIFIER_RE =
  /\b(?:seller'?s?\s+interest|monthly\s+payment\s+rate|\bmpr\b|principal\s+receivables|systemwide\s+sales|average\s+unit\s+volume|\bsncf\b|merkle\s+root|stablecoin\s+liabilities|additional\s+bonds\s+test|\bmads\b|\bdsrf\b|annual\s+recurring\s+revenue|\barr\b|auto\s+loan\s+abs|equipment\s+abs|rmbs|cmbs|residential\s+mortgage|heloc|home\s+equity|personal\s+loan\s+abs)\b/i;

function colToLetter(col1: number): string {
  let n = col1;
  let out = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCAD\b|\bC\$/.test(text)) return "CAD";
  if (/\bAUD\b|\bA\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return fallback;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function detectExplicitRowScale(label: string): number | undefined {
  const lower = label.toLowerCase();
  const ccyPrefix = "(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy|cny|inr|sgd|hkd)";
  // RT164-06: Support `(in $M)`, `(in USD MM)`, `($ in millions)`, `($M)`, `in millions`!
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?${ccyPrefix}\\s*(?:in\\s+)?(?:bn|b|billions?)|(?:in\\s+)?(?:bn|billions?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?billions?\\b`, "i").test(lower)) {
    return 1_000_000_000;
  }
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?${ccyPrefix}\\s*(?:in\\s+)?(?:mm|m|millions?)|(?:in\\s+)?(?:mm|millions?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?millions?\\b`, "i").test(lower)) {
    return 1_000_000;
  }
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?${ccyPrefix}\\s*(?:in\\s+)?(?:k|'?000'?s?|thousands?)|(?:in\\s+)?(?:'?000'?s?|thousands?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?(?:thousands?|'?000'?s?)\\b`, "i").test(lower)) {
    return 1_000;
  }
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): number {
  const nameScale = Number(detectScaleBanner(sheet.name));
  if (nameScale > 1) return nameScale;
  for (let r = 1; r <= Math.min(sheet.rowCount, 4); r++) {
    for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
      const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
      if (!cell) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && v.trim()) {
        const sc = Number(detectScaleBanner(v));
        if (sc > 1) return sc;
      }
    }
  }
  return 1;
}

function normalizePctValue(
  rawVal: number,
  label: string,
  numFmt?: string,
  fromPdfPctToken?: boolean,
  forceDecimalSheet?: boolean,
): number {
  if (fromPdfPctToken) return rawVal;
  if (isPercentFormat(numFmt)) return rawVal * 100;
  if (/\(\s*(?:%|pct|percent)\s*\)|%\s*$/i.test(label)) return rawVal;
  // Parity ratios stored as decimals (e.g. 1.035 -> 103.5%)
  if (/\bparity\b/i.test(label)) {
    if (rawVal > 0 && rawVal <= 3.0) return rawVal * 100;
    return rawVal;
  }
  // RT164-01: When the sheet uses unformatted decimal-ratio convention (e.g. Repayment=0.65, Forbearance=0.20, WAC=0.062),
  // scale ALL unformatted non-(%) rates consistently by 100!
  if (forceDecimalSheet && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0) {
    return rawVal * 100;
  }
  if (/\b(?:sap|rebate|servicing|excess\s+spread|cdr|cpr|default|forbearance|deferment|grace|in[\s-]*school)\b/i.test(label)) {
    return rawVal;
  }
  // Unformatted WAC / Borrower Coupon / Note Coupon / Net Asset Yield in (0, 0.35] without `(%)` is unambiguously decimal (e.g. 0.062 -> 6.2%)
  if (/\b(?:wac|coupon|yield)\b/i.test(label)) {
    if (rawVal > 0 && rawVal <= 0.35) return rawVal * 100;
    return rawVal;
  }
  if (rawVal > 0 && rawVal <= 1.0) return rawVal * 100;
  return rawVal;
}

function parseNumericCell(
  cell: XlsxCellModel | undefined,
): { value: number; isPctText: boolean; hasCurrency: boolean; inlineScaled: boolean } | null {
  if (!cell) return null;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return { value: raw, isPctText: false, hasCurrency: false, inlineScaled: Boolean(cell.inlineSuffixScaled) };
  }
  if (typeof raw === "string") {
    const s = raw.trim().replace(/\u2212/g, "-");
    if (!s || /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!)$/i.test(s)) return null;
    const parenMatch = s.match(/^\(([^()]+)\)$/);
    const isParenNeg = Boolean(parenMatch);
    const inner = (parenMatch ? parenMatch[1]! : s).trim();
    if (/[()]/.test(inner)) return null;
    const isPct = inner.endsWith("%");
    const hasCurrency = /[$€£¥₹]|\b(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|INR)\b/i.test(inner);
    let cleaned = inner.replace(/[%$€£¥₹\s,]|USD|EUR|GBP|CAD|AUD|CHF|JPY|INR/gi, "");
    // RT164-06: Support inline K/M/MM/B suffixes, Unicode minus & scientific notation, marking inlineScaled so we never double-multiply by $M banner!
    let suffixMult = 1;
    let hasSuffix = false;
    if (!isPct) {
      const sufM = cleaned.match(/^([+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)(bn|b|mm|m|k)$/i);
      if (sufM) {
        cleaned = sufM[1]!;
        const suf = sufM[2]!.toLowerCase();
        suffixMult = suf === "b" || suf === "bn" ? 1_000_000_000 : suf === "m" || suf === "mm" ? 1_000_000 : 1_000;
        hasSuffix = true;
      }
    }
    if (!/^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(cleaned)) return null;
    let n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    if (isParenNeg && n > 0) n = -n;
    const finalVal = n * suffixMult;
    // Literal full-dollar string like "$250,000,000" (currency + magnitude >= 100,000 without suffix) is already in full dollars!
    const isFullDollarLiteral = hasCurrency && !hasSuffix && !isPct && Math.abs(n) >= 100_000;
    return {
      value: finalVal,
      isPctText: isPct,
      hasCurrency,
      inlineScaled: hasSuffix || isFullDollarLiteral,
    };
  }
  return null;
}

function matchMetricKey(label: string): { key: string; kind: "MONEY" | "PCT" } | null {
  for (const spec of SLABS_METRIC_PATTERNS) {
    if (spec.exclude && spec.exclude.test(label)) continue;
    if (spec.patterns.some((p) => p.test(label))) {
      return { key: spec.key, kind: spec.kind };
    }
  }
  return null;
}

interface TrancheHeaderCols {
  nameCol: number;
  classCol: number;
  ratingCol: number;
  balanceCol: number;
  couponCol: number;
  walCol: number;
  legalFinalCol: number;
}

function detectTrancheHeaderCols(headers: string[]): TrancheHeaderCols | null {
  let nameCol = -1;
  let classCol = -1;
  let ratingCol = -1;
  let balanceCol = -1;
  let couponCol = -1;
  let walCol = -1;
  let legalFinalCol = -1;

  for (let i = 0; i < headers.length; i++) {
    const h = headers[i]!.trim().toLowerCase();
    if (!h) continue;
    if (nameCol < 0 && /\b(?:tranche|note\s+class|series|bond\s+class|issuance)\b/.test(h)) {
      nameCol = i;
    } else if (classCol < 0 && /\b(?:class|seniority|tier)\b/.test(h)) {
      classCol = i;
    } else if (ratingCol < 0 && /\b(?:rating|sp|s&p|moody|fitch)\b/.test(h)) {
      ratingCol = i;
    } else if (
      balanceCol < 0 &&
      /\b(?:principal|balance|outstanding|par|notional|amount|size)\b/.test(h) &&
      !/%|\b(?:parity|rate|pct|percent|coupon|wal|life)\b/.test(h)
    ) {
      balanceCol = i;
    } else if (
      couponCol < 0 &&
      /\b(?:coupon|interest\s+rate|note\s+rate|rate)\b/.test(h) &&
      !/\b(?:parity|excess\s+spread|prepayment|default|forbearance|deferment|servicing|sap|rebate)\b/.test(h)
    ) {
      couponCol = i;
    } else if (walCol < 0 && /\b(?:wal|weighted[\s-]*average\s+life|avg\.?\s*life)\b/.test(h)) {
      walCol = i;
    } else if (legalFinalCol < 0 && /\b(?:legal\s+final|maturity|final\s+maturity|due\s+year|year)\b/.test(h)) {
      legalFinalCol = i;
    }
  }

  if (nameCol >= 0 && balanceCol >= 0 && (couponCol >= 0 || classCol >= 0 || walCol >= 0 || legalFinalCol >= 0)) {
    return { nameCol, classCol, ratingCol, balanceCol, couponCol, walCol, legalFinalCol };
  }
  return null;
}

function isSubtotalRowLabel(label: string): boolean {
  return /^(?:subtotal|sub-total|total\s+(?:senior|subordinat\w*|class\s*[a-d]))\b/i.test(label.trim());
}

function isTotalOrSummaryRowLabel(label: string): boolean {
  return /^(?:total|subtotal|sub-total|weighted\s+avg|wtd\.?\s*avg|aggregate|sum)\b/i.test(label.trim());
}

function extractSheetMetrics(sheet: XlsxSheetModel, fallbackCurrency: string): SheetMetricBag {
  const sheetScale = detectSheetScale(sheet);
  let headerText = sheet.name + " ";
  for (let r = 1; r <= Math.min(sheet.rowCount, 5); r++) {
    for (let c = 1; c <= Math.min(sheet.colCount, 8); c++) {
      const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
      const v = cell?.evaluatedValue ?? cell?.cachedValue;
      if (typeof v === "string") headerText += v + " ";
    }
  }
  const currency = detectCurrency(headerText, fallbackCurrency);
  const metrics = new Map<string, ExtractedMetric>();
  const tranches: StudentLoanAbsTrancheRow[] = [];
  const formulaErrors: Array<{ address: string; formula: string; error: string }> = [];
  let staleCount = 0;

  let fullText = sheet.name + " ";
  for (const [addr, cell] of sheet.cells.entries()) {
    const v = cell.evaluatedValue ?? cell.cachedValue;
    if (typeof v === "string") fullText += v + " ";
    if (cell.formula) {
      if (
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof cell.evaluatedValue === "string" && /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!)$/.test(cell.evaluatedValue))
      ) {
        formulaErrors.push({
          address: addr,
          formula: cell.formula,
          error: typeof cell.evaluatedValue === "string" ? cell.evaluatedValue : "EVAL_ERROR",
        });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleCount++;
      }
    }
  }

  // 1. Multi-Tranche Student-Loan ABS Note Schedule
  const trancheRowsUsed = new Set<number>();
  let tableIdx = 0;
  for (let r = 1; r <= sheet.rowCount; r++) {
    const rowStrings: string[] = [];
    for (let c = 1; c <= Math.min(sheet.colCount, 14); c++) {
      const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
      const v = cell?.evaluatedValue ?? cell?.cachedValue;
      rowStrings.push(typeof v === "string" ? v.trim() : "");
    }
    const cols = detectTrancheHeaderCols(rowStrings);
    if (!cols) continue;

    const balHdr = rowStrings[cols.balanceCol] ?? "";
    const colScale = detectExplicitRowScale(balHdr) ?? sheetScale;
    const couponHdr = cols.couponCol >= 0 ? rowStrings[cols.couponCol] ?? "" : "";

    const foundInTable: StudentLoanAbsTrancheRow[] = [];
    for (let rr = r + 1; rr <= sheet.rowCount; rr++) {
      const nameCell = sheet.cells.get(`${colToLetter(cols.nameCol + 1)}${rr}`);
      const nameVal = nameCell?.evaluatedValue ?? nameCell?.cachedValue;
      if (typeof nameVal !== "string" || !nameVal.trim()) break;
      const tName = nameVal.trim();
      // RT164-05: Skip intermediate subtotal rows ("Total Class A", "Subtotal Senior") without truncating subordinate tranches!
      if (isSubtotalRowLabel(tName)) {
        trancheRowsUsed.add(rr);
        continue;
      }
      if (isTotalOrSummaryRowLabel(tName)) {
        trancheRowsUsed.add(rr);
        break;
      }

      const balAddr = `${colToLetter(cols.balanceCol + 1)}${rr}`;
      const balCell = sheet.cells.get(balAddr);
      const balParsed = parseNumericCell(balCell);
      if (!balParsed || balParsed.isPctText) break;

      trancheRowsUsed.add(rr);
      const principalBalance = balParsed.inlineScaled ? balParsed.value : balParsed.value * colScale;

      let trancheClass: string | undefined;
      if (cols.classCol >= 0) {
        const clsCell = sheet.cells.get(`${colToLetter(cols.classCol + 1)}${rr}`);
        const cv = clsCell?.evaluatedValue ?? clsCell?.cachedValue;
        if (typeof cv === "string" && cv.trim()) trancheClass = cv.trim();
      }
      if (!trancheClass) {
        const mCls = tName.match(/\b(Class\s*[A-D](?:-\d+[A-Z]?|\d+)?)\b/i);
        if (mCls) trancheClass = mCls[1]!;
      }

      let rating: string | undefined;
      if (cols.ratingCol >= 0) {
        const ratCell = sheet.cells.get(`${colToLetter(cols.ratingCol + 1)}${rr}`);
        const rv = ratCell?.evaluatedValue ?? ratCell?.cachedValue;
        if (typeof rv === "string" && rv.trim()) rating = rv.trim();
      }

      const refs: StudentLoanAbsTrancheRow["refs"] = {
        principalBalance: { sheet: sheet.name, address: balAddr, label: `${tName} Balance`, sourceKind: "xlsx" },
      };

      let couponPct: number | undefined;
      if (cols.couponCol >= 0) {
        const cAddr = `${colToLetter(cols.couponCol + 1)}${rr}`;
        const cCell = sheet.cells.get(cAddr);
        const cParsed = parseNumericCell(cCell);
        if (cParsed) {
          couponPct = cParsed.isPctText
            ? cParsed.value
            : normalizePctValue(cParsed.value, couponHdr || "Coupon (%)", cCell?.isPercentFmt ? "0.00%" : cCell?.numFmt, false);
          refs.couponPct = { sheet: sheet.name, address: cAddr, label: `${tName} Coupon`, sourceKind: "xlsx" };
        }
      }

      let walYears: number | undefined;
      if (cols.walCol >= 0) {
        const wAddr = `${colToLetter(cols.walCol + 1)}${rr}`;
        const wCell = sheet.cells.get(wAddr);
        const wParsed = parseNumericCell(wCell);
        if (wParsed && wParsed.value >= 0 && wParsed.value <= 40) {
          walYears = wParsed.value;
          refs.walYears = { sheet: sheet.name, address: wAddr, label: `${tName} WAL`, sourceKind: "xlsx" };
        }
      }

      let legalFinalYear: number | undefined;
      if (cols.legalFinalCol >= 0) {
        const yAddr = `${colToLetter(cols.legalFinalCol + 1)}${rr}`;
        const yCell = sheet.cells.get(yAddr);
        const yParsed = parseNumericCell(yCell);
        if (yParsed && yParsed.value >= 2000 && yParsed.value <= 2100) {
          legalFinalYear = Math.trunc(yParsed.value);
          refs.legalFinalYear = { sheet: sheet.name, address: yAddr, label: `${tName} Legal Final`, sourceKind: "xlsx" };
        }
      }

      foundInTable.push({
        trancheName: tName,
        row: rr,
        tableIdx,
        trancheClass,
        rating,
        principalBalance,
        couponPct,
        walYears,
        legalFinalYear,
        refs,
      });
    }
    if (foundInTable.length > 0) {
      tranches.push(...foundInTable);
      tableIdx++;
    }
  }

  // 2. Key-Value Metric Extraction (two-pass for RT164-01 consistent sheet-level decimal-ratio detection!)
  interface RawPctCandidate {
    key: string;
    rawVal: number;
    label: string;
    numFmt?: string;
    isPctText: boolean;
    ref: StudentLoanAbsCellRef;
  }
  const rawPctCandidates: RawPctCandidate[] = [];

  for (let r = 1; r <= sheet.rowCount; r++) {
    if (trancheRowsUsed.has(r)) continue;
    for (let c = 1; c <= Math.min(sheet.colCount, 8); c++) {
      const labelCell = sheet.cells.get(`${colToLetter(c)}${r}`);
      const lv = labelCell?.evaluatedValue ?? labelCell?.cachedValue;
      if (typeof lv !== "string" || !lv.trim()) continue;
      const label = lv.trim();
      const matched = matchMetricKey(label);
      if (!matched) continue;

      let bestVal: { value: number; isPctText: boolean; hasCurrency: boolean; inlineScaled: boolean; col: number; cell: XlsxCellModel } | null = null;
      for (let vc = c + 1; vc <= Math.min(sheet.colCount, c + 6); vc++) {
        const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
        const rawCellVal = vCell?.evaluatedValue ?? vCell?.cachedValue;
        // RT164-08: Stop rightward scan if we hit another metric label (e.g., ["Total Trust Assets", "N/A", "Total Notes Outstanding", 960M])!
        if (typeof rawCellVal === "string" && rawCellVal.trim() && matchMetricKey(rawCellVal.trim())) {
          break;
        }
        const parsed = parseNumericCell(vCell);
        if (parsed && vCell) {
          if (matched.kind === "MONEY" && (parsed.isPctText || vCell.isPercentFmt || vCell.isBpsFmt)) continue;
          if (matched.kind === "PCT" && parsed.hasCurrency && !parsed.isPctText) continue;
          bestVal = { ...parsed, col: vc, cell: vCell };
          break;
        }
      }
      if (!bestVal) continue;

      if (matched.kind === "MONEY") {
        const rowScale = detectExplicitRowScale(label) ?? sheetScale;
        const finalValue = bestVal.inlineScaled ? bestVal.value : bestVal.value * rowScale;
        if (!metrics.has(matched.key)) {
          metrics.set(matched.key, {
            value: finalValue,
            ref: { sheet: sheet.name, address: `${colToLetter(bestVal.col)}${r}`, label, sourceKind: "xlsx" },
            rawLabel: label,
          });
        }
      } else {
        if (!rawPctCandidates.some((x) => x.key === matched.key)) {
          rawPctCandidates.push({
            key: matched.key,
            rawVal: bestVal.cell.isBpsFmt ? bestVal.value / 100 : bestVal.value,
            label,
            numFmt: bestVal.cell.isPercentFmt ? "0.00%" : bestVal.cell.numFmt,
            isPctText: bestVal.isPctText || Boolean(bestVal.cell.isBpsFmt),
            ref: { sheet: sheet.name, address: `${colToLetter(bestVal.col)}${r}`, label, sourceKind: "xlsx" },
          });
        }
      }
    }
  }

  // RT164-01: Detect sheet-level unformatted decimal-ratio convention so Forbearance=0.20, CumDefault=0.18, WAC=0.062 scale consistently with Repayment=0.65!
  const isUnformattedPlain = (c: RawPctCandidate) =>
    !c.isPctText && !isPercentFormat(c.numFmt) && !/\(\s*(?:%|pct|percent)\s*\)|%\s*$/i.test(c.label);
  const statusKeys = new Set(["repaymentPct", "inSchoolPct", "gracePct", "defermentPct", "forbearancePct"]);
  const unfmtStatus = rawPctCandidates.filter((c) => statusKeys.has(c.key) && isUnformattedPlain(c));
  const unfmtStatusSum = unfmtStatus.reduce((acc, c) => acc + c.rawVal, 0);
  const sheetUsesDecimalRatios =
    (unfmtStatus.length >= 2 && unfmtStatusSum > 0.5 && unfmtStatusSum <= 1.05) ||
    rawPctCandidates.some(
      (c) =>
        isUnformattedPlain(c) &&
        ((c.key === "repaymentPct" && c.rawVal > 0 && c.rawVal <= 1.0) ||
          (c.key === "federalGuaranteePct" && c.rawVal > 0 && c.rawVal <= 1.0) ||
          ((c.key === "totalParityRatioPct" || c.key === "seniorParityRatioPct") && c.rawVal > 0.5 && c.rawVal <= 3.0) ||
          ((c.key === "wacPct" || c.key === "netAssetYieldPct" || c.key === "weightedAvgNoteCouponPct") && c.rawVal > 0 && c.rawVal <= 0.35)),
    );

  for (const c of rawPctCandidates) {
    const finalValue = c.isPctText
      ? c.rawVal
      : normalizePctValue(c.rawVal, c.label, c.numFmt, false, sheetUsesDecimalRatios);
    if (!metrics.has(c.key)) {
      metrics.set(c.key, { value: finalValue, ref: c.ref, rawLabel: c.label });
    }
  }

  return {
    sheetName: sheet.name,
    currency,
    metrics,
    tranches,
    formulaErrors,
    staleCount,
    hasExplicitAnchor: SLABS_EXPLICIT_ANCHOR_RE.test(fullText),
    distinctSignalCount: metrics.size,
  };
}

function isStudentLoanRelevant(bags: SheetMetricBag[], fullText: string): boolean {
  const anyAnchor = bags.some((b) => b.hasExplicitAnchor) || SLABS_EXPLICIT_ANCHOR_RE.test(fullText);
  const allKeys = new Set<string>();
  for (const b of bags) for (const k of b.metrics.keys()) allKeys.add(k);

  // RT164-13: Require genuinely student-loan-specific identity (exclude forbearancePct/defermentPct alone so RMBS/Mortgage pools never false-positive!)
  const studentIdentity =
    allKeys.has("totalParityRatioPct") ||
    allKeys.has("seniorParityRatioPct") ||
    allKeys.has("federalGuaranteePct") ||
    allKeys.has("sapSpreadPct") ||
    allKeys.has("inSchoolPct") ||
    allKeys.has("gracePct") ||
    allKeys.has("capitalizedInterestBalance");

  const coreCount = [
    "loanPoolBalance",
    "totalTrustAssets",
    "totalNotesOutstanding",
    "totalParityRatioPct",
    "seniorParityRatioPct",
    "forbearancePct",
    "defermentPct",
    "repaymentPct",
    "federalGuaranteePct",
    "sapSpreadPct",
    "netExcessSpreadPct",
    "cprPct",
    "cdrPct",
  ].filter((k) => allKeys.has(k)).length;

  if (SLABS_DISQUALIFIER_RE.test(fullText) && (!studentIdentity || !anyAnchor)) return false;
  if (anyAnchor && coreCount >= 3) return true;
  if (studentIdentity && coreCount >= 4) return true;
  return false;
}

export function formatStudentLoanAbsMoney(v: number, currency = "USD"): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "USD" ? "$" : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

function buildReportFromBags(
  sourceName: string,
  sourceKind: "xlsx" | "pdf",
  bags: SheetMetricBag[],
  fullText: string,
  options?: StudentLoanAbsOptions,
): StudentLoanAbsReport {
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  if (!isStudentLoanRelevant(bags, fullText)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency: options?.currency || "USD",
        trancheCount: 0,
        slabsScore: 0,
        slabsGrade: "N/A",
      },
      checks: [],
      tranches: [],
      warnings: [
        "No Student-Loan or Education Finance ABS model detected (requires FFELP / Private Student Loan Trust, Parity Ratio, Forbearance/Deferment Mix, SAP, or Capitalized Interest signals).",
      ],
    };
  }

  const sortedBags = [...bags].sort((a, b) => {
    const sa = (a.hasExplicitAnchor ? 100 : 0) + a.distinctSignalCount + (a.tranches.length > 0 ? 5 : 0);
    const sb = (b.hasExplicitAnchor ? 100 : 0) + b.distinctSignalCount + (b.tranches.length > 0 ? 5 : 0);
    return sb - sa;
  });

  const merged = new Map<string, ExtractedMetric>();
  const allTranches: StudentLoanAbsTrancheRow[] = [];
  const allFormulaErrors: Array<{ sheet: string; address: string; formula: string; error: string }> = [];
  let totalStale = 0;
  const primarySheet = sortedBags[0]?.sheetName ?? (sourceKind === "pdf" ? "PDF" : "Sheet1");
  const detectedCurrency = options?.currency || sortedBags[0]?.currency || "USD";

  let nextTableIdx = 0;
  // RT164-05: Select tranches from the single highest-signal sheet that contains a tranche schedule so duplicate backup sheets never double-count notes!
  let selectedTrancheSheet: string | undefined;
  for (const bag of sortedBags) {
    if (!bag.hasExplicitAnchor && bag.distinctSignalCount < 2 && bag.tranches.length === 0) continue;
    for (const [k, v] of bag.metrics.entries()) {
      if (!merged.has(k)) merged.set(k, v);
    }
    if (bag.tranches.length > 0 && selectedTrancheSheet === undefined) {
      selectedTrancheSheet = bag.sheetName;
      const localMap = new Map<number, number>();
      for (const t of bag.tranches) {
        if (!localMap.has(t.tableIdx)) localMap.set(t.tableIdx, nextTableIdx++);
        allTranches.push({ ...t, tableIdx: localMap.get(t.tableIdx)! });
      }
    }
    for (const fe of bag.formulaErrors) {
      allFormulaErrors.push({ sheet: bag.sheetName, ...fe });
    }
    totalStale += bag.staleCount;
  }

  const get = (k: string): ExtractedMetric | undefined => merged.get(k);
  const val = (k: string): number | undefined => merged.get(k)?.value;

  const minTotalParityPct = options?.minTotalParityPct ?? 101.0;
  const minSeniorParityPct = options?.minSeniorParityPct ?? 105.0;
  const minExcessSpreadPct = options?.minExcessSpreadPct ?? 0.5;
  const maxForbearancePct = options?.maxForbearancePct ?? 15.0;
  const maxNonPayingPct = options?.maxNonPayingPct ?? 35.0;
  const maxCumDefaultPct = options?.maxCumDefaultPct ?? 12.0;
  const minCprPct = options?.minCprPct ?? 3.0;

  const moneyTol = (expected: number): number =>
    options?.materiality !== undefined ? Math.max(0, options.materiality) : Math.max(10_000, Math.abs(expected) * 0.0025);
  const pctTol = 0.08;

  const checks: StudentLoanAbsCheck[] = [];
  let seq = 1;
  const pushCheck = (
    kind: StudentLoanAbsCheckKind,
    category: string,
    title: string,
    status: StudentLoanAbsCheckStatus,
    unit: StudentLoanAbsCheck["unit"],
    detail: string,
    refs: StudentLoanAbsCellRef[],
    expectedValue?: number,
    actualValue?: number,
  ) => {
    const id = `SLABS-${String(seq++).padStart(2, "0")}`;
    const variance =
      expectedValue !== undefined && actualValue !== undefined && Number.isFinite(expectedValue) && Number.isFinite(actualValue)
        ? actualValue - expectedValue
        : undefined;
    checks.push({
      id,
      kind,
      sheetName: refs[0]?.sheet ?? primarySheet,
      category,
      title,
      expectedValue,
      actualValue,
      variance,
      unit,
      currency: unit === "MONEY" ? detectedCurrency : undefined,
      status,
      detail,
      refs,
      severity: status === "FAIL" ? "RED" : status === "WARN" ? "AMBER" : "GREEN",
    });
  };

  const fm = (n: number) => formatStudentLoanAbsMoney(n, detectedCurrency);
  const fp = (n: number) => `${n.toFixed(2)}%`;

  // ── 0. Formula Integrity ────────────────────────────────────────────────────────
  if (allFormulaErrors.length > 0) {
    const sample = allFormulaErrors
      .slice(0, 5)
      .map((e) => `${e.sheet}!${e.address} (${e.error})`)
      .join(", ");
    pushCheck(
      "SLABS_FORMULA_INTEGRITY",
      "Formula Integrity",
      "Live Student-Loan Trust Formula Error Check",
      "FAIL",
      "COUNT",
      `Detected ${allFormulaErrors.length} live formula evaluation error(s) on Student-Loan ABS sheets: ${sample}.`,
      allFormulaErrors.slice(0, 5).map((e) => ({
        sheet: e.sheet,
        address: e.address,
        label: `Formula Error (${e.error})`,
        sourceKind: "xlsx",
      })),
      0,
      allFormulaErrors.length,
    );
  }
  if (totalStale > 0) {
    warnings.push(`Detected ${totalStale} stale cached formula cell(s) on Student-Loan ABS sheets.`);
  }

  // ── 1. Trust Assets, Parity Ratios & Reserve Floor (SLABS_PARITY_WATERFALL) ─────
  const mPool = get("loanPoolBalance");
  const mRes = get("reserveAccountBalance");
  const mResFloor = get("specifiedReserveFloor");
  const mCapI = get("capitalizedInterestBalance");
  const mAccrued = get("accruedInterestAndCash");
  const mAssets = get("totalTrustAssets");
  const mNotes = get("totalNotesOutstanding");
  const mSenior = get("seniorClassANotes");
  const mSub = get("subordinateNotes");
  const mTotParity = get("totalParityRatioPct");
  const mSenParity = get("seniorParityRatioPct");

  // 1a. Total Trust Assets = Loan Pool + Reserve + Capitalized Interest (+ Accrued Interest/Cash)
  if (mAssets && mPool && (mRes || mCapI || mAccrued)) {
    const expected = mPool.value + (mRes?.value ?? 0) + (mCapI?.value ?? 0) + (mAccrued?.value ?? 0);
    const diff = Math.abs(mAssets.value - expected);
    const tol = moneyTol(expected);
    const ok = mPool.value > 0 && (mRes?.value ?? 0) >= 0 && (mCapI?.value ?? 0) >= 0 && (mAccrued?.value ?? 0) >= 0 && diff <= tol;
    const refs = [mAssets.ref, mPool.ref];
    if (mRes) refs.push(mRes.ref);
    if (mCapI) refs.push(mCapI.ref);
    if (mAccrued) refs.push(mAccrued.ref);
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Total Trust Assets = Loan Pool + Reserve + Capitalized Interest (+ Cash)",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Total Trust Assets (${fm(mAssets.value)}) ties to Loan Pool (${fm(mPool.value)}) + Reserve/Cap-I/Cash (${fm(expected - mPool.value)}).`
        : `Total Trust Assets (${fm(mAssets.value)}) differs from component sum (${fm(expected)}) by ${fm(mAssets.value - expected)}.`,
      refs,
      expected,
      mAssets.value,
    );
  }

  // 1b. Capital Structure Balance: Total Notes = Senior Class A + Subordinate Notes
  if (mNotes && mSenior && mSub) {
    const expected = mSenior.value + mSub.value;
    const diff = Math.abs(mNotes.value - expected);
    const tol = moneyTol(expected);
    const ok = mSenior.value > 0 && mSub.value >= 0 && diff <= tol;
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Capital Structure Balance (Total Notes = Senior Class A + Subordinate Notes)",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Total Notes (${fm(mNotes.value)}) ties to Senior Class A (${fm(mSenior.value)}) + Subordinate Notes (${fm(mSub.value)}).`
        : `Total Notes (${fm(mNotes.value)}) differs from Senior Class A + Subordinate Notes (${fm(expected)}) by ${fm(mNotes.value - expected)}.`,
      [mNotes.ref, mSenior.ref, mSub.ref],
      expected,
      mNotes.value,
    );
  }

  // 1c. Total Parity Ratio Arithmetic & Release / Turbo Floor
  const effAssets = mAssets?.value ?? (mPool ? mPool.value + (mRes?.value ?? 0) + (mCapI?.value ?? 0) + (mAccrued?.value ?? 0) : undefined);
  // RT164-09: Fail explicitly when Total Notes Outstanding or Senior Class A Notes <= 0!
  if (mNotes && mNotes.value <= 0) {
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Total Notes Outstanding Validity (> 0)",
      "FAIL",
      "MONEY",
      `INVALID: Total Notes Outstanding (${fm(mNotes.value)}) must be positive.`,
      [mNotes.ref],
      1,
      mNotes.value,
    );
  }
  if (mSenior && mSenior.value <= 0) {
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Senior Class A Notes Validity (> 0)",
      "FAIL",
      "MONEY",
      `INVALID: Senior Class A Notes (${fm(mSenior.value)}) must be positive.`,
      [mSenior.ref],
      1,
      mSenior.value,
    );
  }
  const computedTotParity = effAssets !== undefined && mNotes && mNotes.value > 0 ? (effAssets / mNotes.value) * 100 : undefined;
  const effTotParity = mTotParity?.value ?? computedTotParity;

  if (mTotParity && computedTotParity !== undefined && mNotes) {
    const diff = Math.abs(mTotParity.value - computedTotParity);
    const ok = diff <= pctTol && effAssets! > 0;
    const refs = [mTotParity.ref];
    if (mAssets) refs.push(mAssets.ref);
    else if (mPool) refs.push(mPool.ref);
    refs.push(mNotes.ref);
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Total Parity Ratio % = Total Trust Assets / Total Notes Outstanding",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Total Parity Ratio (${fp(mTotParity.value)}) ties to ${fm(effAssets!)} / ${fm(mNotes.value)} = ${fp(computedTotParity)}.`
        : `Total Parity Ratio (${fp(mTotParity.value)}) differs from computed ${fp(computedTotParity)} (variance ${(mTotParity.value - computedTotParity).toFixed(2)} pts).`,
      refs,
      computedTotParity,
      mTotParity.value,
    );
  }

  if (effTotParity !== undefined) {
    const refs = mTotParity ? [mTotParity.ref] : [mAssets?.ref ?? mPool!.ref, mNotes!.ref];
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Total Parity Ratio (${fp(effTotParity)}) exceeds indenture release floor (${fp(minTotalParityPct)}).`;
    if (effTotParity < 100.0 || effTotParity < minTotalParityPct) {
      status = "FAIL";
      detail =
        effTotParity < 100.0
          ? `UNDER-COLLATERALIZED TURBO TRIGGER: Total Parity Ratio (${fp(effTotParity)}) < 100.0% — trust assets are below total notes; all excess cash diverted to principal turbo!`
          : `BREACH: Total Parity Ratio (${fp(effTotParity)}) is below indenture release floor (${fp(minTotalParityPct)}) — residual equity releases blocked.`;
    } else if (effTotParity < minTotalParityPct + 1.5) {
      status = "WARN";
      detail = `WATCH: Total Parity Ratio (${fp(effTotParity)}) is within 150 bps of the ${fp(minTotalParityPct)} release floor.`;
    }
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      `Total Parity Ratio Release Floor (>= ${minTotalParityPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minTotalParityPct,
      effTotParity,
    );
  }

  // 1d. Senior Parity Ratio Arithmetic, Monotonicity & Floor
  const computedSenParity = effAssets !== undefined && mSenior && mSenior.value > 0 ? (effAssets / mSenior.value) * 100 : undefined;
  const effSenParity = mSenParity?.value ?? computedSenParity;

  if (mSenParity && computedSenParity !== undefined && mSenior) {
    const diff = Math.abs(mSenParity.value - computedSenParity);
    const ok = diff <= pctTol && effAssets! > 0;
    const refs = [mSenParity.ref];
    if (mAssets) refs.push(mAssets.ref);
    else if (mPool) refs.push(mPool.ref);
    refs.push(mSenior.ref);
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Senior Parity Ratio % = Total Trust Assets / Senior Class A Notes",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Senior Parity Ratio (${fp(mSenParity.value)}) ties to ${fm(effAssets!)} / ${fm(mSenior.value)} = ${fp(computedSenParity)}.`
        : `Senior Parity Ratio (${fp(mSenParity.value)}) differs from computed ${fp(computedSenParity)}.`,
      refs,
      computedSenParity,
      mSenParity.value,
    );
  }

  if (effSenParity !== undefined && effTotParity !== undefined) {
    const monoOk = effSenParity + pctTol >= effTotParity;
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Parity Hierarchy Monotonicity (Senior Parity >= Total Parity)",
      monoOk ? "PASS" : "FAIL",
      "PCT",
      monoOk
        ? `Senior Parity (${fp(effSenParity)}) >= Total Parity (${fp(effTotParity)}) is structurally consistent.`
        : `ANOMALY: Senior Parity (${fp(effSenParity)}) < Total Parity (${fp(effTotParity)}) — impossible unless Subordinate Notes are negative.`,
      [...(mSenParity ? [mSenParity.ref] : []), ...(mTotParity ? [mTotParity.ref] : [])],
      effTotParity,
      effSenParity,
    );
  }

  if (effSenParity !== undefined) {
    const refs = mSenParity ? [mSenParity.ref] : [mAssets?.ref ?? mPool!.ref, mSenior!.ref];
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Senior Parity Ratio (${fp(effSenParity)}) exceeds AAA Class A floor (${fp(minSeniorParityPct)}).`;
    if (effSenParity < minSeniorParityPct) {
      status = "FAIL";
      detail = `BREACH: Senior Parity Ratio (${fp(effSenParity)}) breaches Class A floor (${fp(minSeniorParityPct)}) — triggers subordinate interest deferral & senior turbo!`;
    } else if (effSenParity < minSeniorParityPct + 2.0) {
      status = "WARN";
      detail = `WATCH: Senior Parity Ratio (${fp(effSenParity)}) is within 200 bps of the ${fp(minSeniorParityPct)} floor.`;
    }
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      `Senior Parity Ratio Floor (>= ${minSeniorParityPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minSeniorParityPct,
      effSenParity,
    );
  }

  // 1e. Reserve Account vs Specified Reserve Floor
  if (mRes && mResFloor) {
    const ok = mRes.value >= mResFloor.value - moneyTol(mResFloor.value) && mResFloor.value > 0 && mRes.value >= 0;
    pushCheck(
      "SLABS_PARITY_WATERFALL",
      "Trust Assets & Parity Ratios",
      "Reserve Account Funded >= Specified Reserve Floor",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Reserve Account (${fm(mRes.value)}) meets or exceeds Specified Reserve Floor (${fm(mResFloor.value)}).`
        : `DEFICIT: Reserve Account (${fm(mRes.value)}) is below Specified Reserve Floor (${fm(mResFloor.value)}) by ${fm(mResFloor.value - mRes.value)}.`,
      [mRes.ref, mResFloor.ref],
      mResFloor.value,
      mRes.value,
    );
  }

  // ── 2. Yield, SAP & Net Excess Spread (SLABS_YIELD_SPREAD) ─────────────────────
  const mWac = get("wacPct");
  const mSap = get("sapSpreadPct");
  const mRebate = get("floorIncomeRebatePct");
  const mNetYield = get("netAssetYieldPct");
  const mNoteCpn = get("weightedAvgNoteCouponPct");
  const mServFee = get("servicingAdminFeePct");
  const mSpread = get("netExcessSpreadPct");

  // 2a. Net Asset Yield = WAC + SAP Spread − Floor Income Rebate (RT164-07: normalize negative drag sign convention via Math.abs!)
  const effRebateDrag = mRebate ? Math.abs(mRebate.value) : 0;
  if (mRebate && mRebate.value < 0) {
    warnings.push(`Normalized negative Floor Income Rebate (${fp(mRebate.value)}) as ${fp(effRebateDrag)} yield drag.`);
  }
  const effServFeeDrag = mServFee ? Math.abs(mServFee.value) : undefined;
  if (mServFee && mServFee.value < 0) {
    warnings.push(`Normalized negative Servicing & Admin Fee (${fp(mServFee.value)}) as ${fp(effServFeeDrag!)} fee drag.`);
  }
  const computedNetYield =
    mWac && (mSap || mRebate) ? mWac.value + (mSap?.value ?? 0) - effRebateDrag : undefined;
  if (mNetYield && computedNetYield !== undefined && mWac) {
    const diff = Math.abs(mNetYield.value - computedNetYield);
    const ok = diff <= pctTol;
    const refs = [mNetYield.ref, mWac.ref];
    if (mSap) refs.push(mSap.ref);
    if (mRebate) refs.push(mRebate.ref);
    pushCheck(
      "SLABS_YIELD_SPREAD",
      "Yield, SAP & Excess Spread",
      "Net Asset Yield % = WAC % + SAP Spread % − Floor Income Rebate %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Net Asset Yield (${fp(mNetYield.value)}) ties to WAC (${fp(mWac.value)}) + SAP (${fp(mSap?.value ?? 0)}) − Rebate (${fp(effRebateDrag)}) = ${fp(computedNetYield)}.`
        : `Net Asset Yield (${fp(mNetYield.value)}) differs from WAC + SAP − Rebate (${fp(computedNetYield)}) by ${(mNetYield.value - computedNetYield).toFixed(2)} pts.`,
      refs,
      computedNetYield,
      mNetYield.value,
    );
  }

  // 2b. Net Excess Spread = Net Asset Yield (or WAC) − Note Funding Cost − Servicing/Admin Fee
  const effAssetYield = mNetYield?.value ?? computedNetYield ?? mWac?.value;
  const computedSpread =
    effAssetYield !== undefined && mNoteCpn && effServFeeDrag !== undefined
      ? effAssetYield - mNoteCpn.value - effServFeeDrag
      : undefined;
  if (mSpread && computedSpread !== undefined && mNoteCpn && mServFee) {
    const diff = Math.abs(mSpread.value - computedSpread);
    const ok = diff <= pctTol;
    const refs = [mSpread.ref];
    if (mNetYield) refs.push(mNetYield.ref);
    else if (mWac) refs.push(mWac.ref);
    refs.push(mNoteCpn.ref, mServFee.ref);
    pushCheck(
      "SLABS_YIELD_SPREAD",
      "Yield, SAP & Excess Spread",
      "Net Excess Spread % = Net Asset Yield % − Note Funding Cost % − Servicing Fee %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Net Excess Spread (${fp(mSpread.value)}) ties to Asset Yield (${fp(effAssetYield!)}) − Note Coupon (${fp(mNoteCpn.value)}) − Servicing (${fp(effServFeeDrag!)}) = ${fp(computedSpread)}.`
        : `Net Excess Spread (${fp(mSpread.value)}) differs from computed ${fp(computedSpread)} by ${(mSpread.value - computedSpread).toFixed(2)} pts.`,
      refs,
      computedSpread,
      mSpread.value,
    );
  }

  const effSpread = mSpread?.value ?? computedSpread;
  if (effSpread !== undefined) {
    const refs = mSpread ? [mSpread.ref] : [mNetYield?.ref ?? mWac!.ref];
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Net Excess Spread (${fp(effSpread)}) exceeds minimum positive-carry cushion (${fp(minExcessSpreadPct)}).`;
    if (effSpread <= 0) {
      status = "FAIL";
      detail = `NEGATIVE CARRY: Net Excess Spread (${fp(effSpread)}) <= 0.00% — trust is drawing on Reserve / Capitalized Interest to cover bond coupon!`;
    } else if (effSpread < minExcessSpreadPct) {
      status = "WARN";
      detail = `WATCH: Net Excess Spread (${fp(effSpread)}) is below ${fp(minExcessSpreadPct)} target cushion.`;
    }
    pushCheck(
      "SLABS_YIELD_SPREAD",
      "Yield, SAP & Excess Spread",
      `Net Excess Spread Floor (> 0.0% / Target >= ${minExcessSpreadPct.toFixed(2)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minExcessSpreadPct,
      effSpread,
    );
  }

  // ── 3. Borrower Status Mix, FFELP Guarantee & Credit Performance (SLABS_BORROWER_CREDIT) ──
  const mRepay = get("repaymentPct");
  const mInSch = get("inSchoolPct");
  const mGrace = get("gracePct");
  const mDefer = get("defermentPct");
  const mForb = get("forbearancePct");
  const mGuar = get("federalGuaranteePct");
  const mCpr = get("cprPct");
  const mCdr = get("cdrPct");
  const mCumDef = get("cumulativeDefaultPct");

  // 3a. Borrower Status Mix 100% Conservation
  const statusEntries = [mRepay, mInSch, mGrace, mDefer, mForb].filter((x): x is ExtractedMetric => x !== undefined);
  if (mRepay && statusEntries.length >= 3) {
    const sumMix = statusEntries.reduce((acc, x) => acc + x.value, 0);
    const anyBadBucket = statusEntries.some((x) => x.value < 0 || x.value > 100);
    const ok = !anyBadBucket && Math.abs(sumMix - 100) <= 0.25;
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      "Borrower Status Mix Conservation (Repayment + In-School + Grace + Deferment + Forbearance = 100%)",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Borrower status buckets sum to ${fp(sumMix)} (Repayment ${fp(mRepay.value)}, Deferment ${fp(mDefer?.value ?? 0)}, Forbearance ${fp(mForb?.value ?? 0)}).`
        : `Borrower status buckets sum to ${fp(sumMix)} (expected 100.00% ± 0.25%, all buckets in [0%, 100%]).`,
      statusEntries.map((x) => x.ref),
      100.0,
      sumMix,
    );
  }

  // 3b. Forbearance Ceiling & Total Non-Paying Share Ceiling
  if (mForb) {
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Forbearance (${fp(mForb.value)}) is within ceiling (${fp(maxForbearancePct)}).`;
    if (mForb.value > maxForbearancePct || mForb.value < 0 || mForb.value > 100) {
      status = "FAIL";
      detail = `BREACH: Forbearance (${fp(mForb.value)}) exceeds ceiling (${fp(maxForbearancePct)}) — elevated borrower cash-flow stress & interest capitalization.`;
    } else if (mForb.value > maxForbearancePct * 0.85) {
      status = "WARN";
      detail = `WATCH: Forbearance (${fp(mForb.value)}) is within 15% of the ${fp(maxForbearancePct)} ceiling.`;
    }
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      `Borrower Forbearance Ceiling (<= ${maxForbearancePct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mForb.ref],
      maxForbearancePct,
      mForb.value,
    );
  }

  const nonPayingList = [mInSch, mGrace, mDefer, mForb].filter((x): x is ExtractedMetric => x !== undefined);
  const nonPayingSharePct =
    nonPayingList.length >= 2
      ? nonPayingList.reduce((acc, x) => acc + x.value, 0)
      : mRepay
        ? Math.max(0, 100 - mRepay.value)
        : undefined;
  if (nonPayingSharePct !== undefined && nonPayingList.length >= 2) {
    // RT164-09: Reject negative or >100% buckets (e.g. Deferment=-10%, In-School=40% must FAIL, not silently cancel to 30%!)
    const anyBadNonPay = nonPayingList.some((x) => x.value < 0 || x.value > 100);
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Total Non-Paying Borrower Share (${fp(nonPayingSharePct)}) is within ceiling (${fp(maxNonPayingPct)}).`;
    if (anyBadNonPay) {
      status = "FAIL";
      detail = `INVALID: One or more non-paying borrower status buckets are outside [0%, 100%].`;
    } else if (nonPayingSharePct > maxNonPayingPct) {
      status = "FAIL";
      detail = `BREACH: Total Non-Paying Borrower Share (${fp(nonPayingSharePct)}) exceeds ${fp(maxNonPayingPct)} ceiling — increases liquidity & extension risk!`;
    } else if (nonPayingSharePct > maxNonPayingPct * 0.85) {
      status = "WARN";
      detail = `WATCH: Total Non-Paying Borrower Share (${fp(nonPayingSharePct)}) is approaching ${fp(maxNonPayingPct)} ceiling.`;
    }
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      `Non-Paying Borrower Share Ceiling (<= ${maxNonPayingPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      nonPayingList.map((x) => x.ref),
      maxNonPayingPct,
      nonPayingSharePct,
    );
  }

  // RT164-09: Explicit Constant Default Rate (CDR %) bounds check [0%, 100%]
  if (mCdr && (mCdr.value < 0 || mCdr.value > 100)) {
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      "Constant Default Rate (CDR %) Bounds Check [0%, 100%]",
      "FAIL",
      "PCT",
      `INVALID: Constant Default Rate (${fp(mCdr.value)} CDR) is outside valid bounds [0%, 100%].`,
      [mCdr.ref],
      0,
      mCdr.value,
    );
  }

  // 3c. FFELP Federal Guarantee Bounds, Cumulative Default Ceiling & CPR Legal Final Maturity Extension Risk
  if (mGuar) {
    const ok = mGuar.value >= 0 && mGuar.value <= 100;
    const isFfelp = /\bffelp\b/i.test(fullText);
    let status: StudentLoanAbsCheckStatus = !ok ? "FAIL" : "PASS";
    let detail = `Federal DOE Guarantee (${fp(mGuar.value)}) is within valid bounds.`;
    if (!ok) {
      detail = `INVALID: Federal Guarantee (${fp(mGuar.value)}) is outside [0%, 100%].`;
    } else if (isFfelp && mGuar.value < 95.0) {
      status = "WARN";
      detail = `WATCH: FFELP trust reports Federal Guarantee of ${fp(mGuar.value)} (< 95% typical 97%-98% DOE FFELP guarantee).`;
    }
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      "FFELP / Federal DOE Guarantee Coverage Check",
      status,
      "PCT",
      detail,
      [mGuar.ref],
      isFfelp ? 97.0 : undefined,
      mGuar.value,
    );
  }

  if (mCumDef) {
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Cumulative Default Rate (${fp(mCumDef.value)}) is within ceiling (${fp(maxCumDefaultPct)}).`;
    if (mCumDef.value > maxCumDefaultPct || mCumDef.value < 0 || mCumDef.value > 100) {
      status = "FAIL";
      detail = `BREACH: Cumulative Default Rate (${fp(mCumDef.value)}) exceeds ceiling (${fp(maxCumDefaultPct)}).`;
    } else if (mCumDef.value > maxCumDefaultPct * 0.85) {
      status = "WARN";
      detail = `WATCH: Cumulative Default Rate (${fp(mCumDef.value)}) is within 15% of the ${fp(maxCumDefaultPct)} ceiling.`;
    }
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      `Cumulative Default Rate Ceiling (<= ${maxCumDefaultPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mCumDef.ref],
      maxCumDefaultPct,
      mCumDef.value,
    );
  }

  if (mCpr) {
    let status: StudentLoanAbsCheckStatus = "PASS";
    let detail = `Constant Prepayment Rate (${fp(mCpr.value)} CPR) supports timely retirement ahead of Legal Final Maturity.`;
    if (mCpr.value < 0 || mCpr.value > 100) {
      status = "FAIL";
      detail = `INVALID: Constant Prepayment Rate (${fp(mCpr.value)} CPR) is outside [0%, 100%].`;
    } else if (mCpr.value < minCprPct) {
      status = "WARN";
      detail = `EXTENSION RISK WATCH: Slow prepayment speed (${fp(mCpr.value)} CPR < ${fp(minCprPct)}) elevates Legal Final Maturity tail risk (rating agency downgrade watch).`;
    }
    pushCheck(
      "SLABS_BORROWER_CREDIT",
      "Borrower Status & Credit Quality",
      `Prepayment Speed / Legal Final Extension Risk (CPR >= ${minCprPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mCpr.ref],
      minCprPct,
      mCpr.value,
    );
  }

  // ── 4. Multi-Tranche Student-Loan ABS Note Schedule (SLABS_TRANCHE_SCHEDULE) ───
  let scheduleTotalNotes: number | undefined;
  let scheduleClassANotes: number | undefined;
  let scheduleWeightedCouponPct: number | undefined;

  if (allTranches.length > 0) {
    let sumBal = 0;
    let sumClassA = 0;
    let hasClassA = false;
    let wCpnNum = 0;
    let wCpnDen = 0;
    const balRefs: StudentLoanAbsCellRef[] = [];
    const classARefs: StudentLoanAbsCellRef[] = [];
    const cpnRefs: StudentLoanAbsCellRef[] = [];
    const invalidTranches: string[] = [];
    const invalidRefs: StudentLoanAbsCellRef[] = [];

    for (const t of allTranches) {
      if (t.principalBalance !== undefined) {
        if (t.principalBalance <= 0) {
          invalidTranches.push(`${t.trancheName} (balance ${t.principalBalance})`);
          if (t.refs.principalBalance) invalidRefs.push(t.refs.principalBalance);
        } else {
          sumBal += t.principalBalance;
          if (t.refs.principalBalance) balRefs.push(t.refs.principalBalance);
          const clsStr = `${t.trancheClass ?? ""} ${t.trancheName}`;
          if (/\bclass\s*a(?:\b|-|\d)|^a(?:-?\d+[a-z]?|\d*)$/i.test((t.trancheClass ?? "").trim()) || /\bclass\s*a(?:\b|-|\d)/i.test(clsStr)) {
            sumClassA += t.principalBalance;
            hasClassA = true;
            if (t.refs.principalBalance) classARefs.push(t.refs.principalBalance);
          }
          if (t.couponPct !== undefined) {
            if (t.couponPct < 0 || t.couponPct > 25) {
              invalidTranches.push(`${t.trancheName} (coupon ${t.couponPct}%)`);
              // RT164-09: Cite the offending coupon cell ref, NOT unrelated valid balance cells!
              if (t.refs.couponPct) invalidRefs.push(t.refs.couponPct);
            } else {
              wCpnNum += t.principalBalance * t.couponPct;
              wCpnDen += t.principalBalance;
            }
            if (t.refs.couponPct) cpnRefs.push(t.refs.couponPct);
          }
        }
      }
    }

    scheduleTotalNotes = sumBal;
    if (hasClassA) scheduleClassANotes = sumClassA;
    if (wCpnDen > 0) scheduleWeightedCouponPct = wCpnNum / wCpnDen;

    if (invalidTranches.length > 0) {
      pushCheck(
        "SLABS_TRANCHE_SCHEDULE",
        "Student-Loan ABS Note Schedule",
        "Tranche Schedule Parameter Validity",
        "FAIL",
        "COUNT",
        `Invalid tranche parameters detected: ${invalidTranches.slice(0, 4).join(", ")}.`,
        invalidRefs.slice(0, 4),
        0,
        invalidTranches.length,
      );
    }

    if (mNotes) {
      const diff = Math.abs(sumBal - mNotes.value);
      const ok = diff <= moneyTol(mNotes.value);
      pushCheck(
        "SLABS_TRANCHE_SCHEDULE",
        "Student-Loan ABS Note Schedule",
        "Note Schedule Sum Reconciles to Total Notes Outstanding",
        ok ? "PASS" : "FAIL",
        "MONEY",
        ok
          ? `Sum of ${allTranches.length} student-loan ABS tranches (${fm(sumBal)}) ties to Total Notes Outstanding (${fm(mNotes.value)}).`
          : `Sum of ${allTranches.length} tranches (${fm(sumBal)}) differs from Total Notes Outstanding (${fm(mNotes.value)}) by ${fm(sumBal - mNotes.value)}.`,
        [mNotes.ref, ...balRefs.slice(0, 6)],
        mNotes.value,
        sumBal,
      );
    }

    if (mSenior && hasClassA) {
      const diff = Math.abs(sumClassA - mSenior.value);
      const ok = diff <= moneyTol(mSenior.value);
      pushCheck(
        "SLABS_TRANCHE_SCHEDULE",
        "Student-Loan ABS Note Schedule",
        "Schedule Class A Tranches Reconcile to Senior Class A Notes",
        ok ? "PASS" : "FAIL",
        "MONEY",
        ok
          ? `Class A tranches sum (${fm(sumClassA)}) ties to Senior Class A Notes (${fm(mSenior.value)}).`
          : `Class A tranches sum (${fm(sumClassA)}) differs from Senior Class A Notes (${fm(mSenior.value)}) by ${fm(sumClassA - mSenior.value)}.`,
        [mSenior.ref, ...classARefs.slice(0, 6)],
        mSenior.value,
        sumClassA,
      );
    }

    if (mNoteCpn && scheduleWeightedCouponPct !== undefined) {
      const diff = Math.abs(scheduleWeightedCouponPct - mNoteCpn.value);
      const ok = diff <= pctTol;
      pushCheck(
        "SLABS_TRANCHE_SCHEDULE",
        "Student-Loan ABS Note Schedule",
        "Schedule Balance-Weighted Coupon Reconciles to Reported Note Coupon %",
        ok ? "PASS" : "FAIL",
        "PCT",
        ok
          ? `Schedule balance-weighted coupon (${fp(scheduleWeightedCouponPct)}) ties to Reported Weighted Avg Note Coupon (${fp(mNoteCpn.value)}).`
          : `Schedule balance-weighted coupon (${fp(scheduleWeightedCouponPct)}) differs from Reported Note Coupon (${fp(mNoteCpn.value)}) by ${(scheduleWeightedCouponPct - mNoteCpn.value).toFixed(2)} pts.`,
        [mNoteCpn.ref, ...cpnRefs.slice(0, 6)],
        mNoteCpn.value,
        scheduleWeightedCouponPct,
      );
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: StudentLoanAbsReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";
  const rawScore = checks.length === 0 ? 0 : Math.max(0, Math.min(100, 100 - failCount * 18 - warningCount * 6));
  const slabsGrade: StudentLoanAbsMetrics["slabsGrade"] =
    checks.length === 0
      ? "N/A"
      : rawScore >= 95
        ? "A+"
        : rawScore >= 88
          ? "A"
          : rawScore >= 78
            ? "B"
            : rawScore >= 65
              ? "C"
              : rawScore >= 50
                ? "D"
                : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: detectedCurrency,
      loanPoolBalance: val("loanPoolBalance"),
      reserveAccountBalance: val("reserveAccountBalance"),
      specifiedReserveFloor: val("specifiedReserveFloor"),
      capitalizedInterestBalance: val("capitalizedInterestBalance"),
      accruedInterestAndCash: val("accruedInterestAndCash"),
      totalTrustAssets: effAssets,
      totalNotesOutstanding: val("totalNotesOutstanding"),
      seniorClassANotes: val("seniorClassANotes"),
      subordinateNotes: val("subordinateNotes"),
      totalParityRatioPct: effTotParity,
      seniorParityRatioPct: effSenParity,
      wacPct: val("wacPct"),
      sapSpreadPct: val("sapSpreadPct"),
      floorIncomeRebatePct: val("floorIncomeRebatePct"),
      netAssetYieldPct: effAssetYield,
      weightedAvgNoteCouponPct: val("weightedAvgNoteCouponPct"),
      servicingAdminFeePct: val("servicingAdminFeePct"),
      netExcessSpreadPct: effSpread,
      repaymentPct: val("repaymentPct"),
      inSchoolPct: val("inSchoolPct"),
      gracePct: val("gracePct"),
      defermentPct: val("defermentPct"),
      forbearancePct: val("forbearancePct"),
      nonPayingSharePct,
      federalGuaranteePct: val("federalGuaranteePct"),
      cprPct: val("cprPct"),
      cdrPct: val("cdrPct"),
      cumulativeDefaultPct: val("cumulativeDefaultPct"),
      trancheCount: allTranches.length,
      scheduleTotalNotes,
      scheduleClassANotes,
      scheduleWeightedCouponPct,
      slabsScore: rawScore,
      slabsGrade,
    },
    checks,
    tranches: allTranches,
    warnings,
  };
}

export function runStudentLoanAbsAudit(
  workbook: XlsxWorkbookModel,
  options?: StudentLoanAbsOptions,
  sourceKind: "xlsx" | "pdf" = "xlsx",
): StudentLoanAbsReport {
  const bags: SheetMetricBag[] = [];
  let fullText = workbook.fileName + " ";
  for (const sheet of workbook.sheets) {
    const bag = extractSheetMetrics(sheet, options?.currency || "USD");
    bags.push(bag);
    fullText += sheet.name + " ";
    for (const cell of sheet.cells.values()) {
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string") fullText += v + " ";
    }
  }
  return buildReportFromBags(workbook.fileName, sourceKind, bags, fullText, options);
}

export function runStudentLoanAbsAuditFromPdf(
  pdfModel: PdfExtractionResult,
  options?: StudentLoanAbsOptions,
): StudentLoanAbsReport {
  const bags: SheetMetricBag[] = [];
  let fullText = pdfModel.fileName + " ";

  for (let ti = 0; ti < pdfModel.tables.length; ti++) {
    const tbl = pdfModel.tables[ti]!;
    const pageLabel = `Page ${tbl.page}`;
    const bannerText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    fullText += bannerText + " ";
    const bannerScale = Number(tbl.bannerScale ?? 1n);
    const currency = detectCurrency(bannerText, options?.currency || "USD");
    const metrics = new Map<string, ExtractedMetric>();
    const tranches: StudentLoanAbsTrancheRow[] = [];

    const pdfCellVal = (cell: typeof tbl.rows[number]["cells"][number] | undefined): number | undefined => {
      if (!cell || !cell.parsed || cell.parsed.valueMicro === undefined) return undefined;
      return Number(cell.parsed.valueMicro) / 1_000_000;
    };

    const cols = detectTrancheHeaderCols(tbl.headers);
    if (cols) {
      const balHdr = tbl.headers[cols.balanceCol] ?? "";
      const colScale = detectExplicitRowScale(balHdr) ?? bannerScale;
      const findCellForCol = (row: typeof tbl.rows[number], colIdx: number) => {
        if (colIdx < 0) return undefined;
        const hdrLower = (tbl.headers[colIdx] ?? "").trim().toLowerCase();
        return (
          row.cells.find((c) => c.colIndex === colIdx) ??
          (hdrLower ? row.cells.find((c) => (c.colHeader ?? "").trim().toLowerCase() === hdrLower) : undefined)
        );
      };
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const tName = (row.label || findCellForCol(row, cols.nameCol)?.rawText || "").trim();
        if (!tName || isTotalOrSummaryRowLabel(tName)) continue;
        fullText += tName + " ";
        const balTok = findCellForCol(row, cols.balanceCol);
        const rawBal = pdfCellVal(balTok);
        if (rawBal === undefined || !balTok) continue;
        let principalBalance = rawBal;
        if (balTok.scaleSource === "banner" && bannerScale > 1 && colScale !== bannerScale) {
          principalBalance = (rawBal / bannerScale) * colScale;
        } else if ((balTok.scaleSource === "none" || balTok.scaleSource === "row_override") && colScale > 1 && balTok.parsed.scaleMultiplier === 1n) {
          principalBalance = rawBal * colScale;
        }

        // RT164-04: Read explicit cols.classCol & cols.ratingCol cells first before falling back to row.label (stripping Series YYYY-X tokens!)
        let trancheClass: string | undefined;
        const clsCell = findCellForCol(row, cols.classCol);
        if (clsCell?.rawText?.trim()) trancheClass = clsCell.rawText.trim();
        if (!trancheClass) {
          const mCls = tName.match(/\b(Class\s*[A-D](?:-\d+[A-Z]?|\d+)?)\b/i);
          if (mCls) trancheClass = mCls[1]!;
        }
        let rating: string | undefined;
        const ratCell = findCellForCol(row, cols.ratingCol);
        if (ratCell?.rawText?.trim()) rating = ratCell.rawText.trim();
        if (!rating) {
          const nameForRating = tName
            .replace(/\bClass\s*[A-D](?:-\d+[A-Z]?|\d+)?\b/gi, " ")
            .replace(/\b(?:Series\s+)?20\d{2}-[A-Z0-9]+\b/gi, " ");
          const mRat = nameForRating.match(/\b(AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3])\b/);
          if (mRat) rating = mRat[1]!;
        }

        const refs: StudentLoanAbsTrancheRow["refs"] = {
          principalBalance: { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Balance`, sourceKind: "pdf" },
        };

        let couponPct: number | undefined;
        if (cols.couponCol >= 0) {
          const ct = findCellForCol(row, cols.couponCol);
          const cv = pdfCellVal(ct);
          if (ct && cv !== undefined) {
            const unscaled = ct.scaleSource === "banner" && bannerScale > 1 && !ct.rawText.includes("%") ? cv / bannerScale : cv;
            couponPct = normalizePctValue(unscaled, tbl.headers[cols.couponCol] ?? "Coupon (%)", undefined, ct.rawText.includes("%") || Boolean(ct.parsed?.isPercent));
            refs.couponPct = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Coupon`, sourceKind: "pdf" };
          }
        }

        let walYears: number | undefined;
        if (cols.walCol >= 0) {
          const wt = findCellForCol(row, cols.walCol);
          const wv = pdfCellVal(wt);
          if (wt && wv !== undefined) {
            const uw = wt.scaleSource === "banner" && bannerScale > 1 ? wv / bannerScale : wv;
            if (uw >= 0 && uw <= 40) {
              walYears = uw;
              refs.walYears = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} WAL`, sourceKind: "pdf" };
            }
          }
        }

        let legalFinalYear: number | undefined;
        if (cols.legalFinalCol >= 0) {
          const yt = findCellForCol(row, cols.legalFinalCol);
          if (yt) {
            // RT164-04: Parse 4-digit year from `yt.rawText` ("Jul 2045") first; NEVER fall back to Series issuance year in `tName` when `yt` exists!
            const mTxtYr = yt.rawText.match(/\b(20[2-9]\d|2100)\b/);
            if (mTxtYr) {
              legalFinalYear = Number(mTxtYr[1]);
              refs.legalFinalYear = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Legal Final`, sourceKind: "pdf" };
            } else {
              const yv = pdfCellVal(yt);
              if (yv !== undefined) {
                const yr = yt.scaleSource === "banner" && bannerScale > 1 ? yv / bannerScale : yv;
                if (yr >= 2000 && yr <= 2100) {
                  legalFinalYear = Math.trunc(yr);
                  refs.legalFinalYear = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Legal Final`, sourceKind: "pdf" };
                }
              }
            }
          } else {
            const nameNoSeries = tName.replace(/\b(?:Series\s+)?20\d{2}-[A-Z0-9]+\b/gi, " ");
            const mYr = nameNoSeries.match(/\b(20[2-9]\d)\b/);
            if (mYr) legalFinalYear = Number(mYr[1]);
          }
        }

        tranches.push({
          trancheName: tName,
          row: ri + 1,
          tableIdx: ti,
          trancheClass,
          rating,
          principalBalance,
          couponPct,
          walYears,
          legalFinalYear,
          refs,
        });
      }
    } else {
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const label = (row.label ?? "").trim();
        if (!label) continue;
        fullText += label + " ";
        const matched = matchMetricKey(label);
        if (!matched) continue;
        // RT164-03: Symmetric guard — skip currency-tagged non-percent cells when matched.kind === "PCT", and skip %/bps cells when matched.kind === "MONEY"!
        const numTok = row.cells.find((c) => {
          if (!c.parsed || c.parsed.valueMicro === undefined) return false;
          const isPdfPct = c.rawText.includes("%") || Boolean(c.parsed.isPercent);
          const isPdfBps = Boolean(c.parsed.isBps) || /\bbps\b/i.test(c.rawText);
          const isPdfCcy = Boolean(c.parsed.currency) || /[$€£¥₹]/.test(c.rawText);
          if (matched.kind === "MONEY" && (isPdfPct || isPdfBps)) return false;
          if (matched.kind === "PCT" && isPdfCcy && !isPdfPct) return false;
          return true;
        });
        const rawV = pdfCellVal(numTok);
        if (!numTok || rawV === undefined) continue;

        let value = rawV;
        if (matched.kind === "PCT") {
          const isPdfPct = numTok.rawText.includes("%") || Boolean(numTok.parsed?.isPercent);
          const isPdfBps = Boolean(numTok.parsed?.isBps) || /\bbps\b/i.test(numTok.rawText);
          if (numTok.scaleSource === "banner" && bannerScale > 1 && !isPdfPct && !isPdfBps) {
            value = value / bannerScale;
          }
          value = isPdfBps ? value / 100 : normalizePctValue(value, label, undefined, isPdfPct);
        } else {
          const colHdrScale = detectExplicitRowScale(numTok.colHeader ?? tbl.headers[numTok.colIndex] ?? "");
          const explicitScale = detectExplicitRowScale(label) ?? colHdrScale;
          if (explicitScale !== undefined && numTok.scaleSource === "banner" && bannerScale > 1 && explicitScale !== bannerScale) {
            value = (value / bannerScale) * explicitScale;
          } else if (explicitScale !== undefined && explicitScale > 1 && numTok.scaleSource === "none" && numTok.parsed.scaleMultiplier === 1n) {
            value = value * explicitScale;
          }
        }

        if (!metrics.has(matched.key)) {
          metrics.set(matched.key, {
            value,
            ref: {
              sheet: pageLabel,
              address: `T${ti + 1}R${ri + 1}`,
              label,
              sourceKind: "pdf",
            },
            rawLabel: label,
          });
        }
      }
    }

    bags.push({
      sheetName: pageLabel,
      currency,
      metrics,
      tranches,
      formulaErrors: [],
      staleCount: 0,
      hasExplicitAnchor: SLABS_EXPLICIT_ANCHOR_RE.test(bannerText + " " + tbl.rows.map((r) => r.label).join(" ")),
      distinctSignalCount: metrics.size,
    });
  }

  return buildReportFromBags(pdfModel.fileName, "pdf", bags, fullText, options);
}

export function runStudentLoanAbsAuditFromInput(
  input: StudentLoanAbsAuditInput,
): StudentLoanAbsReport {
  if (input.xlsxModel) return runStudentLoanAbsAudit(input.xlsxModel, input.options, "xlsx");
  if (input.pdfModel) return runStudentLoanAbsAuditFromPdf(input.pdfModel, input.options);
  return {
    version: CROSSFOOT_VERSION,
    sourceName: "none",
    sourceKind: "xlsx",
    evaluatedAtIso: new Date().toISOString(),
    overallStatus: "INCOMPLETE",
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    metrics: {
      currency: input.options?.currency || "USD",
      trancheCount: 0,
      slabsScore: 0,
      slabsGrade: "N/A",
    },
    checks: [],
    tranches: [],
    warnings: ["No workbook or PDF input supplied to Student-Loan ABS Audit."],
  };
}

export function renderStudentLoanAbsMarkdown(
  report: StudentLoanAbsReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: unknown): string =>
    String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\|/g, "\\|")
      .replace(/[\x00-\x1f\x7f-\x9f]/g, "")
      .trim();
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatStudentLoanAbsMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Student-Loan & Education Finance ABS Audit (v${report.version})`,
    "",
    `- **Student Loan Trust / Sponsor:** ${esc(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${esc(engagement?.engagementPeriod || "Current")} | **Currency:** ${esc(ccy)}`,
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}${engagement.reviewer ? ` | **Reviewer:** ${esc(engagement.reviewer)}` : ""}`] : []),
    `- **Integrity Score:** **${m.slabsScore}/100 (${m.slabsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Student-Loan Trust Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Loan Pool Balance | ${fm(m.loanPoolBalance)} | Total Trust Assets | ${fm(m.totalTrustAssets)} |`,
    `| Total Notes Outstanding | ${fm(m.totalNotesOutstanding)} | Senior Class A Notes | ${fm(m.seniorClassANotes)} |`,
    `| Total Parity Ratio | ${fp(m.totalParityRatioPct)} | Senior Parity Ratio | ${fp(m.seniorParityRatioPct)} |`,
    `| Reserve / Cap-I Account | ${fm(m.reserveAccountBalance)} / ${fm(m.capitalizedInterestBalance)} | Net Excess Spread | ${fp(m.netExcessSpreadPct)} |`,
    `| Repayment / Forbearance | ${fp(m.repaymentPct)} / ${fp(m.forbearancePct)} | Non-Paying Share | ${fp(m.nonPayingSharePct)} |`,
    `| Federal Guarantee / CPR | ${fp(m.federalGuaranteePct)} / ${fp(m.cprPct)} | Cumulative Default Rate | ${fp(m.cumulativeDefaultPct)} |`,
    "",
    "## Deterministic Proof Ledger",
    "| ID | Category | Proof | Status | Detail |",
    "|---|---|---|---|---|",
  ];

  for (const c of report.checks) {
    lines.push(`| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | **${esc(c.status)}** | ${esc(c.detail)} |`);
  }

  if (report.tranches.length > 0) {
    lines.push("", "## Multi-Tranche Student-Loan ABS Note Schedule", "| Tranche | Class | Rating | Principal Balance | Coupon | WAL (Yrs) | Legal Final |", "|---|---|---|---:|---:|---:|---:|");
    for (const t of report.tranches) {
      lines.push(
        `| ${esc(t.trancheName)} | ${esc(t.trancheClass ?? "—")} | ${esc(t.rating ?? "—")} | ${fm(t.principalBalance)} | ${fp(t.couponPct)} | ${t.walYears !== undefined ? t.walYears.toFixed(2) : "—"} | ${t.legalFinalYear ?? "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  return lines.join("\n") + "\n";
}
