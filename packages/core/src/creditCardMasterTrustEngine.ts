// Crossfoot v17.3.0 — Enterprise Platform Super-Engine #51:
// Institutional Credit-Card & Merchant-Acquiring Master Trust ABS Securitization Engine
// (Revolving Receivables Master Trusts — CHAIT / CCCIT / COMET / AMXCA / DCENT / Merchant-Acquiring ISO Trusts:
// Principal & Finance Charge Receivables Pool, Master Trust Ownership Equation [Investor Interest + Seller's Interest = Principal Receivables],
// Dodd-Frank / Reg RR Seller's Interest Risk-Retention Floor [>= 5.0%], Minimum Pool Balance Covenant,
// Annualized Portfolio Yield %, Base Rate = Weighted Avg Note Coupon % + Servicing Fee %,
// Gross Charge-Offs − Recoveries = Net Charge-Off Rate [NCO %], Current Monthly & 3-Month Rolling Excess Spread %,
// Early Amortization / Pay Out Event Trigger [3M Excess Spread <= 0.0%], Monthly Payment Rate [MPR >= 15.0%],
// 30+ & 60+ Day Delinquency Monotonicity & Ceilings, Merchant Dilution Rate %,
// Class A/B/C Subordination & Cash Collateral Hard Credit Enhancement [CE %] & Multi-Series Master Trust Note Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type CcAbsCheckStatus = "PASS" | "WARN" | "FAIL";

export type CcAbsCheckKind =
  | "CCABS_POOL_RETENTION"
  | "CCABS_YIELD_SPREAD"
  | "CCABS_COLLATERAL_ENHANCEMENT"
  | "CCABS_TRANCHE_SCHEDULE"
  | "CCABS_FORMULA_INTEGRITY";

export interface CcAbsCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface CcAbsCheck {
  id: string;
  kind: CcAbsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "COUNT" | "YEAR";
  currency?: string;
  status: CcAbsCheckStatus;
  detail: string;
  refs: CcAbsCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface CcAbsTrancheRow {
  trancheName: string;
  row: number;
  tableIdx: number;
  trancheClass?: string;
  rating?: string;
  investedBalance?: number;
  couponPct?: number;
  subordinationPct?: number;
  expectedMaturityYear?: number;
  refs: {
    investedBalance?: CcAbsCellRef;
    couponPct?: CcAbsCellRef;
    subordinationPct?: CcAbsCellRef;
    expectedMaturityYear?: CcAbsCellRef;
  };
}

export interface CreditCardMasterTrustMetrics {
  currency: string;
  totalTrustReceivables?: number;
  principalReceivables?: number;
  financeChargeReceivables?: number;
  requiredPrincipalReceivables?: number;
  totalInvestedNotes?: number;
  classAInvestedAmount?: number;
  subordinateNotesAmount?: number;
  sellersInterestAmount?: number;
  sellersInterestPct?: number;
  annualizedFinanceChargeCollections?: number;
  portfolioYieldPct?: number;
  weightedAvgNoteCouponPct?: number;
  servicingFeePct?: number;
  baseRatePct?: number;
  grossChargeOffPct?: number;
  recoveryRatePct?: number;
  netChargeOffPct?: number;
  currentExcessSpreadPct?: number;
  threeMonthExcessSpreadPct?: number;
  monthlyPaymentRatePct?: number;
  delinquency30PlusPct?: number;
  delinquency60PlusPct?: number;
  dilutionRatePct?: number;
  cashCollateralReserveAmount?: number;
  cashCollateralReservePct?: number;
  classASubordinationPct?: number;
  classATotalCePct?: number;
  trancheCount: number;
  scheduleTotalInvested?: number;
  scheduleClassAInvested?: number;
  scheduleWeightedCouponPct?: number;
  ccabsScore: number;
  ccabsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CreditCardMasterTrustReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CreditCardMasterTrustMetrics;
  checks: CcAbsCheck[];
  tranches: CcAbsTrancheRow[];
  warnings: string[];
}

export interface CreditCardMasterTrustOptions {
  materiality?: number;
  currency?: string;
  minSellersInterestPct?: number;
  minExcessSpreadPct?: number;
  minMprPct?: number;
  maxDq60Pct?: number;
  maxDilutionPct?: number;
  minSeniorCePct?: number;
}

export interface CreditCardMasterTrustAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  options?: CreditCardMasterTrustOptions;
}

interface ExtractedMetric {
  value: number;
  ref: CcAbsCellRef;
  rawLabel: string;
}

interface SheetMetricBag {
  sheetName: string;
  currency: string;
  metrics: Map<string, ExtractedMetric>;
  tranches: CcAbsTrancheRow[];
  formulaErrors: Array<{ address: string; formula: string; error: string }>;
  staleCount: number;
  hasExplicitAnchor: boolean;
  distinctSignalCount: number;
}

const CCABS_METRIC_PATTERNS: Array<{
  key: string;
  kind: "MONEY" | "PCT";
  patterns: RegExp[];
  exclude?: RegExp;
}> = [
  {
    key: "principalReceivables",
    kind: "MONEY",
    patterns: [
      /\b(?:total\s+)?principal\s+receivables(?:\s+(?:pool|balance))?\b/i,
      /\btrust\s+principal\s+(?:receivables|balance)\b/i,
      /\beligible\s+principal\s+receivables\b/i,
      /\bcard\s+principal\s+receivables\b/i,
    ],
    exclude: /%|\b(?:minimum|required|floor|percent|pct|ratio|share)\b/i,
  },
  {
    key: "requiredPrincipalReceivables",
    kind: "MONEY",
    patterns: [
      /\b(?:minimum|required)\s+(?:trust\s+)?principal\s+(?:receivables|balance)\b/i,
      /\bminimum\s+pool\s+balance\b/i,
      /\brequired\s+pool\s+balance\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|share)\b/i,
  },
  {
    key: "financeChargeReceivables",
    kind: "MONEY",
    patterns: [
      /\bfinance\s+charge\s+receivables\b/i,
      /\baccrued\s+finance\s+charges?\s+receivables?\b/i,
    ],
    exclude: /%|\b(?:collections?|yield|rate|percent|pct|ratio|share)\b/i,
  },
  {
    key: "totalTrustReceivables",
    kind: "MONEY",
    patterns: [
      /\btotal\s+(?:master\s+)?trust\s+receivables\b/i,
      /\btotal\s+(?:credit\s+card|card|merchant)\s+receivables\b/i,
      /\baggregate\s+trust\s+receivables\b/i,
    ],
    exclude: /%|\b(?:minimum|required|percent|pct|ratio|share)\b/i,
  },
  {
    key: "totalInvestedNotes",
    kind: "MONEY",
    patterns: [
      /\btotal\s+(?:investor\s+interest|invested\s+(?:amount|notes?)|master\s+trust\s+notes?)\b/i,
      /\binvestor\s+interest\s+(?:balance|amount|par)\b/i,
      /\btotal\s+abs\s+notes?\s+(?:outstanding|invested)\b/i,
      /\btotal\s+(?:series|tranche)\s+invested\s+(?:amount|balance)\b/i,
    ],
    exclude: /%|\b(?:class\s*a|subordinat\w*|seller|transferor|percent|pct|ratio|share)\b/i,
  },
  {
    key: "classAInvestedAmount",
    kind: "MONEY",
    patterns: [
      /\b(?:senior\s+)?class\s*a\s+(?:invested\s+(?:amount|balance)|notes?\s+(?:balance|outstanding|par)?)\b/i,
      /\bsenior\s+(?:investor\s+interest|tranche\s+balance|abs\s+notes?)\b/i,
    ],
    exclude: /%|\b(?:subordinat\w*|enhancement|ce|coupon|rate|percent|pct|ratio|share)\b/i,
  },
  {
    key: "subordinateNotesAmount",
    kind: "MONEY",
    patterns: [
      /\bsubordinat(?:e|ed)\s+(?:notes?|tranches?|class(?:es)?\s*(?:b\s*[+/&]\s*c|b\s*[-–]\s*c)?|invested\s+amount)\b/i,
      /\bclass\s*b\s*(?:\+|&|and|\/|-)\s*c\s+(?:notes?|invested|balance|par)?\b/i,
      /\bjunior\s+(?:notes?|tranches?|invested\s+amount)\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|share|coupon|rate)\b/i,
  },
  {
    key: "sellersInterestPct",
    kind: "PCT",
    patterns: [
      /\b(?:seller'?s?|transferor'?s?)\s+interest\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|share)\b)/i,
      /\brisk[\s-]*retention\s+(?:seller'?s?\s+interest\s*)?(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|share)\b)/i,
    ],
    exclude: /\b(?:minimum|floor|required|trigger|threshold|covenant)\b/i,
  },
  {
    key: "sellersInterestAmount",
    kind: "MONEY",
    patterns: [
      /\b(?:seller'?s?|transferor'?s?)\s+interest(?:\s+(?:amount|balance|par))?\b/i,
      /\bretained\s+(?:seller'?s?|transferor'?s?)\s+interest\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|share|minimum|floor|required)\b/i,
  },
  {
    key: "annualizedFinanceChargeCollections",
    kind: "MONEY",
    patterns: [
      /\bannualized\s+finance\s+charge(?:\s*(?:&|and)\s*interchange)?\s+collections?\b/i,
      /\bannual\s+finance\s+charge(?:\s*(?:&|and)\s*fee)?\s+collections?\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|yield|rate)\b/i,
  },
  {
    key: "portfolioYieldPct",
    kind: "PCT",
    patterns: [
      /\b(?:annualized\s+)?(?:trust\s+)?portfolio\s+yield\b/i,
      /\b(?:gross\s+)?finance\s+charge\s+yield\b/i,
      /\breceivables?\s+portfolio\s+yield\b/i,
    ],
    exclude: /\b(?:dollar|amount|collections?)\b/i,
  },
  {
    key: "weightedAvgNoteCouponPct",
    kind: "PCT",
    patterns: [
      /\bweighted[\s-]*average\s+(?:note|bond|tranche|certificate)\s+(?:coupon|interest\s+rate)\b/i,
      /\bwtd\.?\s*avg\.?\s*(?:note|bond|tranche)\s+(?:coupon|rate)\b/i,
      /\b(?:note|certificate)\s+(?:funding\s+cost|interest\s+rate)\b/i,
    ],
    exclude: /\b(?:dollar|amount|expense)\b/i,
  },
  {
    key: "servicingFeePct",
    kind: "PCT",
    patterns: [
      /\b(?:annualized\s+)?servicing\s+fee(?:\s+rate)?\b/i,
      /\bmaster\s+servicer\s+fee(?:\s+rate)?\b/i,
    ],
    exclude: /\b(?:dollar|amount|\$\s*[mkb]|usd|eur|gbp)\b/i,
  },
  {
    key: "baseRatePct",
    kind: "PCT",
    patterns: [
      /\b(?:master\s+trust\s+|series\s+)?base\s+rate\b/i,
    ],
    exclude: /\b(?:dollar|amount|trigger|floor)\b/i,
  },
  {
    key: "grossChargeOffPct",
    kind: "PCT",
    patterns: [
      /\bgross\s+charge[\s-]*off\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)?/i,
      /\bannualized\s+gross\s+(?:default|charge[\s-]*off)\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|usd|eur|gbp)\b|\$\s*[mkb]|\(\s*[$€£¥₹]/i,
  },
  {
    key: "recoveryRatePct",
    kind: "PCT",
    patterns: [
      /\b(?:charge[\s-]*off\s+)?recover(?:y|ies)\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)/i,
      /\bannualized\s+recover(?:y|ies)\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)?/i,
    ],
    exclude: /\b(?:dollar|amount|usd|eur|gbp)\b|\$\s*[mkb]|\(\s*[$€£¥₹]/i,
  },
  {
    key: "netChargeOffPct",
    kind: "PCT",
    patterns: [
      /\b(?:annualized\s+)?net\s+charge[\s-]*off\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)?/i,
      /\b(?:annualized\s+)?\bnco\b\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)/i,
      /\bnet\s+loss\s+rate\b/i,
    ],
    exclude: /\b(?:cumulative|dollar|amount|usd|eur|gbp|trigger|ceiling)\b|\$\s*[mkb]|\(\s*[$€£¥₹]/i,
  },
  {
    key: "threeMonthExcessSpreadPct",
    kind: "PCT",
    patterns: [
      /\b(?:3[\s-]*month|three[\s-]*month|3m)\s+(?:rolling\s+)?(?:average\s+|avg\.?\s+)?excess\s+spread\b/i,
      /\brolling\s+(?:3[\s-]*month|3m)\s+excess\s+spread\b/i,
      /\bquarterly\s+excess\s+spread\b/i,
    ],
    exclude: /\b(?:trigger|threshold|floor|minimum|covenant|dollar|amount)\b/i,
  },
  {
    key: "currentExcessSpreadPct",
    kind: "PCT",
    patterns: [
      /\b(?:current|monthly|1[\s-]*month|1m|net)?\s*excess\s+spread\b/i,
    ],
    exclude: /\b(?:3[\s-]*month|three[\s-]*month|3m|rolling|quarterly|trigger|threshold|floor|minimum|covenant|dollar|amount)\b/i,
  },
  {
    key: "monthlyPaymentRatePct",
    kind: "PCT",
    patterns: [
      /\bmonthly\s+payment\s+rate\b/i,
      /\b(?:3[\s-]*month\s+)?\bmpr\b(?:\s*(?:\(\s*%\s*\)|%|pct|percent|rate))?\b/i,
      /\bprincipal\s+payment\s+rate\b/i,
    ],
    exclude: /\b(?:trigger|threshold|floor|minimum|covenant|dollar|amount)\b/i,
  },
  {
    key: "delinquency30PlusPct",
    kind: "PCT",
    patterns: [
      /\b30\+\s*(?:day(?:s)?\s+)?delinquenc(?:y|ies)\b/i,
      /\bdelinquenc(?:y|ies)\s*(?:rate\s*)?30\+\b/i,
    ],
    exclude: /\b(?:60\+|90\+|trigger|ceiling|max|limit|dollar|amount)\b/i,
  },
  {
    key: "delinquency60PlusPct",
    kind: "PCT",
    patterns: [
      /\b60\+\s*(?:day(?:s)?\s+)?delinquenc(?:y|ies)\b/i,
      /\bdelinquenc(?:y|ies)\s*(?:rate\s*)?60\+\b/i,
    ],
    exclude: /\b(?:30\+|90\+|trigger|ceiling|max|limit|dollar|amount)\b/i,
  },
  {
    key: "dilutionRatePct",
    kind: "PCT",
    patterns: [
      /\b(?:monthly\s+|merchant\s+)?dilution\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)/i,
      /\bchargeback\s*(?:&|and|\/)\s*return\s+dilution\b/i,
    ],
    exclude: /\b(?:trigger|ceiling|max|limit|dollar|amount|share|eps)\b/i,
  },
  {
    key: "cashCollateralReservePct",
    kind: "PCT",
    patterns: [
      /\b(?:cash\s+collateral|spread|reserve)\s+(?:account|reserve|fund)?\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio)\b)/i,
    ],
    exclude: /\b(?:dollar|amount|required|target)\b/i,
  },
  {
    key: "cashCollateralReserveAmount",
    kind: "MONEY",
    patterns: [
      /\bcash\s+collateral\s+(?:account|reserve|fund)(?:\s+(?:balance|amount))?\b/i,
      /\bspread\s+account(?:\s+(?:balance|amount|reserve))?\b/i,
      /\breserve\s+(?:account|fund)(?:\s+(?:balance|amount))?\b/i,
    ],
    exclude: /%|\b(?:percent|pct|ratio|required|target)\b/i,
  },
  {
    key: "classASubordinationPct",
    kind: "PCT",
    patterns: [
      /\b(?:class\s*a|senior)\s+subordination\b/i,
      /\bsubordination\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)/i,
    ],
    exclude: /\b(?:dollar|amount|notes?|balance)\b/i,
  },
  {
    key: "classATotalCePct",
    kind: "PCT",
    patterns: [
      /\b(?:class\s*a|senior)\s+(?:total\s+|hard\s+)?credit\s+enhancement\b/i,
      /\b(?:total\s+|hard\s+)?credit\s+enhancement\s*(?:\(\s*%\s*\)|%|\(\s*ce\s*\)|\b(?:pct|percent)\b)?/i,
      /\b(?:class\s*a|senior)\s+(?:hard\s+)?ce\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)/i,
    ],
    exclude: /\b(?:minimum|floor|required|trigger|dollar|amount)\b/i,
  },
];

const CCABS_EXPLICIT_ANCHOR_RE =
  /\b(?:master\s+trust|credit\s+card\s+(?:abs|securitization|receivables|master\s+trust)|merchant[\s-]*acquiring\s+(?:abs|master\s+trust|receivables)|seller'?s?\s+interest|transferor'?s?\s+interest|monthly\s+payment\s+rate|\bmpr\b|principal\s+receivables|finance\s+charge\s+(?:receivables|collections?|yield)|early\s+amortization|pay\s*out\s+event|chait|cccit|comet|amxca|dcent)\b/i;

const CCABS_DISQUALIFIER_RE =
  /\b(?:systemwide\s+sales|average\s+unit\s+volume|securitized\s+net\s+cash\s+flow|\bsncf\b|weighted[\s-]*average\s+fico|cumulative\s+net\s+loss|\bcnl\b|overcollateralization\s+ratio|merkle\s+root|stablecoin\s+liabilities|additional\s+bonds\s+test|maximum\s+annual\s+debt\s+service|\bmads\b|debt\s+service\s+reserve\s+fund|\bdsrf\b|nav\s+per\s+share|annual\s+recurring\s+revenue|\barr\b)\b/i;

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
  if (/\bSGD\b|\bS\$/.test(text)) return "SGD";
  if (/\bHKD\b|\bHK\$/.test(text)) return "HKD";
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
  // RT163-04: Never treat bare footnote markers `(B)` / `(M)` / `(K)` as scale; require currency, `in `, or explicit `mm`/`bn`/`000s`/`millions`/`billions`/`thousands`!
  if (
    new RegExp(`\\(\\s*(?:${ccyPrefix}\\s*(?:in\\s+)?(?:bn|b|billions?)|(?:in\\s+)?(?:bn|billions?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?billions?\\b`, "i").test(lower)
  ) {
    return 1_000_000_000;
  }
  if (
    new RegExp(`\\(\\s*(?:${ccyPrefix}\\s*(?:in\\s+)?(?:mm|m|millions?)|(?:in\\s+)?(?:mm|millions?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?millions?\\b`, "i").test(lower)
  ) {
    return 1_000_000;
  }
  if (
    new RegExp(`\\(\\s*(?:${ccyPrefix}\\s*(?:in\\s+)?(?:k|'?000'?s?|thousands?)|(?:in\\s+)?(?:'?000'?s?|thousands?))\\s*\\)|\\bin\\s+(?:${ccyPrefix}\\s*)?(?:thousands?|'?000'?s?)\\b`, "i").test(lower)
  ) {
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
): number {
  if (fromPdfPctToken) return rawVal;
  if (isPercentFormat(numFmt)) return rawVal * 100;
  // If label explicitly specifies percentage points `(%)` / `(pct)`, keep plain numbers in percentage points (so `-0.5` stays `-0.5%`, `2.0` stays `2.0%`)!
  if (/\(\s*(?:%|pct|percent)\s*\)|%\s*$/i.test(label)) return rawVal;
  // RT163-07: For small-magnitude credit-card rates (delinquency, dilution, excess spread, charge-offs, recovery, servicing fee, coupon) without `%` format,
  // avoid turning plain percentage-point entries like `0.85` (0.85% 60+ DQ) or `-0.5` (-0.5% spread) into 85% / -50%!
  if (/\b(?:delinquenc(?:y|ies)|dilution|excess\s+spread|charge[\s-]*off|\bnco\b|recover(?:y|ies)|servicing\s+fee|coupon)\b/i.test(label)) {
    return rawVal;
  }
  // Otherwise, if value is a decimal ratio in (0, 1] for large-scale ratios (Yield, MPR, Subordination, CE, Seller's Interest, Base Rate), scale to percentage points
  if (rawVal > 0 && rawVal <= 1.0) return rawVal * 100;
  return rawVal;
}

function parseNumericCell(cell: XlsxCellModel | undefined): { value: number; isPctText: boolean; hasCurrency: boolean } | null {
  if (!cell) return null;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return { value: raw, isPctText: false, hasCurrency: false };
  }
  if (typeof raw === "string") {
    const s = raw.trim();
    if (!s || /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!)$/i.test(s)) return null;
    // RT163-07: Require single outer parentheses (reject `(1)(2)`), and detect trailing `%` BEFORE stripping parens so `(-0.5%)` & `(0.5%)` stay percentage-tagged!
    const parenMatch = s.match(/^\(([^()]+)\)$/);
    const isParenNeg = Boolean(parenMatch);
    const inner = (parenMatch ? parenMatch[1]! : s).trim();
    if (/[()]/.test(inner)) return null;
    const isPct = inner.endsWith("%");
    const hasCurrency = /[$€£¥₹]|\b(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|INR|SGD|HKD)\b/i.test(inner);
    const cleaned = inner.replace(/[%$€£¥₹\s,]|USD|EUR|GBP|CAD|AUD|CHF|JPY|INR|SGD|HKD/gi, "");
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(cleaned)) return null;
    let n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    if (isParenNeg && n > 0) n = -n;
    return { value: n, isPctText: isPct, hasCurrency };
  }
  return null;
}

function matchMetricKey(label: string): { key: string; kind: "MONEY" | "PCT" } | null {
  for (const spec of CCABS_METRIC_PATTERNS) {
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
  subCol: number;
  matYearCol: number;
}

function detectTrancheHeaderCols(headers: string[]): TrancheHeaderCols | null {
  let nameCol = -1;
  let classCol = -1;
  let ratingCol = -1;
  let balanceCol = -1;
  let couponCol = -1;
  let subCol = -1;
  let matYearCol = -1;

  for (let i = 0; i < headers.length; i++) {
    const h = headers[i]!.trim().toLowerCase();
    if (!h) continue;
    if (nameCol < 0 && /\b(?:series|tranche|note\s+series|issuance|trust\s+series)\b/.test(h)) {
      nameCol = i;
    } else if (classCol < 0 && /\b(?:class|seniority|tier)\b/.test(h)) {
      classCol = i;
    } else if (ratingCol < 0 && /\b(?:rating|sp|s&p|moody|fitch)\b/.test(h)) {
      ratingCol = i;
    } else if (
      balanceCol < 0 &&
      /\b(?:invested|principal|par|balance|outstanding|notional|amount|size)\b/.test(h) &&
      !/%|\b(?:subordinat\w*|enhancement|rate|pct|percent)\b/.test(h)
    ) {
      balanceCol = i;
    } else if (
      couponCol < 0 &&
      /\b(?:coupon|interest\s+rate|rate|yield|spread)\b/.test(h) &&
      !/\b(?:subordinat\w*|enhancement|payment\s+rate|excess\s+spread|portfolio\s+yield|charge[\s-]*off|delinquenc\w*|dilution|servicing)\b/.test(h)
    ) {
      couponCol = i;
    } else if (subCol < 0 && /\b(?:subordinat\w*|credit\s+enhancement|\bce\b)/.test(h)) {
      subCol = i;
    } else if (matYearCol < 0 && /\b(?:expected\s+(?:principal|maturity|payment)|legal\s+final|maturity|due\s+year|year)\b/.test(h)) {
      matYearCol = i;
    }
  }

  if (nameCol >= 0 && balanceCol >= 0 && (couponCol >= 0 || classCol >= 0 || subCol >= 0 || matYearCol >= 0)) {
    return { nameCol, classCol, ratingCol, balanceCol, couponCol, subCol, matYearCol };
  }
  return null;
}

function isTotalOrSummaryRowLabel(label: string): boolean {
  return /^(?:total|subtotal|weighted\s+avg|wtd\.?\s*avg|aggregate|sum|portfolio\s+total)\b/i.test(label.trim());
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
  const tranches: CcAbsTrancheRow[] = [];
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

  // 1. Scan for multi-series Master Trust note schedules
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

    // Determine balance column scale from its header or sheet banner
    const balHdr = rowStrings[cols.balanceCol] ?? "";
    const colScale = detectExplicitRowScale(balHdr) ?? sheetScale;
    const couponHdr = cols.couponCol >= 0 ? rowStrings[cols.couponCol] ?? "" : "";
    const subHdr = cols.subCol >= 0 ? rowStrings[cols.subCol] ?? "" : "";

    const foundInTable: CcAbsTrancheRow[] = [];
    for (let rr = r + 1; rr <= sheet.rowCount; rr++) {
      const nameCell = sheet.cells.get(`${colToLetter(cols.nameCol + 1)}${rr}`);
      const nameVal = nameCell?.evaluatedValue ?? nameCell?.cachedValue;
      if (typeof nameVal !== "string" || !nameVal.trim()) break;
      const tName = nameVal.trim();
      if (isTotalOrSummaryRowLabel(tName)) {
        trancheRowsUsed.add(rr);
        break;
      }

      const balAddr = `${colToLetter(cols.balanceCol + 1)}${rr}`;
      const balCell = sheet.cells.get(balAddr);
      const balParsed = parseNumericCell(balCell);
      if (!balParsed) break;

      trancheRowsUsed.add(rr);
      // RT163-04: Never run detectExplicitRowScale on tranche names (so "(B)" or "(USD)" in a tranche name never overrides column ($M) scale!)
      const investedBalance = balParsed.value * colScale;

      let trancheClass: string | undefined;
      if (cols.classCol >= 0) {
        const clsCell = sheet.cells.get(`${colToLetter(cols.classCol + 1)}${rr}`);
        const cv = clsCell?.evaluatedValue ?? clsCell?.cachedValue;
        if (typeof cv === "string" && cv.trim()) trancheClass = cv.trim();
      }
      if (!trancheClass) {
        const mCls = tName.match(/\b(Class\s*[A-D]\d?(?:\([0-9\-]+\))?)\b/i);
        if (mCls) trancheClass = mCls[1]!;
      }

      let rating: string | undefined;
      if (cols.ratingCol >= 0) {
        const ratCell = sheet.cells.get(`${colToLetter(cols.ratingCol + 1)}${rr}`);
        const rv = ratCell?.evaluatedValue ?? ratCell?.cachedValue;
        if (typeof rv === "string" && rv.trim()) rating = rv.trim();
      }

      const refs: CcAbsTrancheRow["refs"] = {
        investedBalance: { sheet: sheet.name, address: balAddr, label: `${tName} Invested`, sourceKind: "xlsx" },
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

      let subordinationPct: number | undefined;
      if (cols.subCol >= 0) {
        const sAddr = `${colToLetter(cols.subCol + 1)}${rr}`;
        const sCell = sheet.cells.get(sAddr);
        const sParsed = parseNumericCell(sCell);
        if (sParsed) {
          subordinationPct = sParsed.isPctText
            ? sParsed.value
            : normalizePctValue(sParsed.value, subHdr || "Subordination (%)", sCell?.isPercentFmt ? "0.00%" : sCell?.numFmt, false);
          refs.subordinationPct = { sheet: sheet.name, address: sAddr, label: `${tName} Subordination`, sourceKind: "xlsx" };
        }
      }

      let expectedMaturityYear: number | undefined;
      if (cols.matYearCol >= 0) {
        const yAddr = `${colToLetter(cols.matYearCol + 1)}${rr}`;
        const yCell = sheet.cells.get(yAddr);
        const yParsed = parseNumericCell(yCell);
        if (yParsed && yParsed.value >= 2000 && yParsed.value <= 2100) {
          expectedMaturityYear = Math.trunc(yParsed.value);
          refs.expectedMaturityYear = { sheet: sheet.name, address: yAddr, label: `${tName} Maturity Year`, sourceKind: "xlsx" };
        }
      }

      foundInTable.push({
        trancheName: tName,
        row: rr,
        tableIdx,
        trancheClass,
        rating,
        investedBalance,
        couponPct,
        subordinationPct,
        expectedMaturityYear,
        refs,
      });
    }
    if (foundInTable.length > 0) {
      tranches.push(...foundInTable);
      tableIdx++;
    }
  }

  // 2. Scan key-value / financial statement rows for CCABS metrics
  for (let r = 1; r <= sheet.rowCount; r++) {
    if (trancheRowsUsed.has(r)) continue;
    for (let c = 1; c <= Math.min(sheet.colCount, 8); c++) {
      const labelCell = sheet.cells.get(`${colToLetter(c)}${r}`);
      const lv = labelCell?.evaluatedValue ?? labelCell?.cachedValue;
      if (typeof lv !== "string" || !lv.trim()) continue;
      const label = lv.trim();
      const matched = matchMetricKey(label);
      if (!matched) continue;

      // Pick the first compatible numeric value to the right of the label (RT163-07: skip % cells for MONEY and currency cells for PCT!)
      let bestVal: { value: number; isPctText: boolean; hasCurrency: boolean; col: number; cell: XlsxCellModel } | null = null;
      for (let vc = c + 1; vc <= Math.min(sheet.colCount, c + 6); vc++) {
        const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
        const parsed = parseNumericCell(vCell);
        if (parsed && vCell) {
          if (matched.kind === "MONEY" && (parsed.isPctText || vCell.isPercentFmt)) continue;
          if (matched.kind === "PCT" && parsed.hasCurrency && !parsed.isPctText) continue;
          bestVal = { ...parsed, col: vc, cell: vCell };
          break;
        }
      }
      if (!bestVal) continue;

      let finalValue = bestVal.value;
      if (matched.kind === "MONEY") {
        const rowScale = detectExplicitRowScale(label) ?? sheetScale;
        finalValue = bestVal.value * rowScale;
      } else {
        finalValue = bestVal.isPctText
          ? bestVal.value
          : normalizePctValue(bestVal.value, label, bestVal.cell.isPercentFmt ? "0.00%" : bestVal.cell.numFmt, false);
      }

      if (!metrics.has(matched.key)) {
        metrics.set(matched.key, {
          value: finalValue,
          ref: {
            sheet: sheet.name,
            address: `${colToLetter(bestVal.col)}${r}`,
            label,
            sourceKind: "xlsx",
          },
          rawLabel: label,
        });
      }
    }
  }

  const hasExplicitAnchor = CCABS_EXPLICIT_ANCHOR_RE.test(fullText);
  const distinctSignalCount = metrics.size;

  return {
    sheetName: sheet.name,
    currency,
    metrics,
    tranches,
    formulaErrors,
    staleCount,
    hasExplicitAnchor,
    distinctSignalCount,
  };
}

function isMasterTrustRelevant(bags: SheetMetricBag[], fullText: string): boolean {
  const anyAnchor = bags.some((b) => b.hasExplicitAnchor) || CCABS_EXPLICIT_ANCHOR_RE.test(fullText);
  const allKeys = new Set<string>();
  for (const b of bags) for (const k of b.metrics.keys()) allKeys.add(k);

  const coreRevolvingKeys = [
    "principalReceivables",
    "sellersInterestAmount",
    "sellersInterestPct",
    "monthlyPaymentRatePct",
    "portfolioYieldPct",
    "baseRatePct",
    "threeMonthExcessSpreadPct",
    "currentExcessSpreadPct",
    "netChargeOffPct",
    "grossChargeOffPct",
    "dilutionRatePct",
  ];
  const coreHitCount = coreRevolvingKeys.filter((k) => allKeys.has(k)).length;
  // RT163-06: Only genuinely CCABS-specific revolving signals grant revolving identity (exclude cross-domain baseRatePct / dilutionRatePct!),
  // and require an explicit Master Trust / Credit Card anchor whenever a disqualifier from another domain matches!
  const hasRevolvingIdentity =
    allKeys.has("sellersInterestAmount") ||
    allKeys.has("sellersInterestPct") ||
    allKeys.has("monthlyPaymentRatePct") ||
    allKeys.has("principalReceivables") ||
    allKeys.has("threeMonthExcessSpreadPct");

  // Strict rejection of non-CCABS domains (Auto ABS static pool, Franchise WBS, Muni Rev Bond, Digital-Asset PoR, SaaS)
  if (CCABS_DISQUALIFIER_RE.test(fullText) && (!hasRevolvingIdentity || !anyAnchor)) {
    return false;
  }
  if (anyAnchor && coreHitCount >= 3) return true;
  if (hasRevolvingIdentity && coreHitCount >= 4) return true;
  return false;
}

function buildReportFromBags(
  sourceName: string,
  sourceKind: "xlsx" | "pdf",
  bags: SheetMetricBag[],
  fullText: string,
  options?: CreditCardMasterTrustOptions,
): CreditCardMasterTrustReport {
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  if (!isMasterTrustRelevant(bags, fullText)) {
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
        ccabsScore: 0,
        ccabsGrade: "N/A",
      },
      checks: [],
      tranches: [],
      warnings: [
        "No Credit-Card or Merchant-Acquiring Master Trust ABS model detected (requires revolving Principal Receivables / Seller's Interest / Monthly Payment Rate [MPR] / Portfolio Yield / Base Rate / Excess Spread signals).",
      ],
    };
  }

  // Merge metrics across relevant bags (preferring explicit-anchor / highest-signal sheet first)
  const sortedBags = [...bags].sort((a, b) => {
    const sa = (a.hasExplicitAnchor ? 100 : 0) + a.distinctSignalCount + (a.tranches.length > 0 ? 5 : 0);
    const sb = (b.hasExplicitAnchor ? 100 : 0) + b.distinctSignalCount + (b.tranches.length > 0 ? 5 : 0);
    return sb - sa;
  });

  const merged = new Map<string, ExtractedMetric>();
  const allTranches: CcAbsTrancheRow[] = [];
  const allFormulaErrors: Array<{ sheet: string; address: string; formula: string; error: string }> = [];
  let totalStale = 0;
  let primarySheet = sortedBags[0]?.sheetName ?? (sourceKind === "pdf" ? "PDF" : "Sheet1");
  let detectedCurrency = options?.currency || sortedBags[0]?.currency || "USD";

  let nextTableIdx = 0;
  for (const bag of sortedBags) {
    if (!bag.hasExplicitAnchor && bag.distinctSignalCount < 2 && bag.tranches.length === 0) continue;
    for (const [k, v] of bag.metrics.entries()) {
      if (!merged.has(k)) merged.set(k, v);
    }
    if (bag.tranches.length > 0) {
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

  const minSellersPct = options?.minSellersInterestPct ?? 5.0; // Dodd-Frank / Reg RR 5.0% floor
  const minExcessSpreadPct = options?.minExcessSpreadPct ?? 2.0; // Cash-trap / reserve buffer (0.0% non-overridable Pay Out Event!)
  const minMprPct = options?.minMprPct ?? 15.0; // Revolving liquidity payment-rate floor
  const maxDq60Pct = options?.maxDq60Pct ?? 3.5; // 60+ day delinquency ceiling
  const maxDilutionPct = options?.maxDilutionPct ?? 5.0; // Merchant return/chargeback dilution ceiling
  const minSeniorCePct = options?.minSeniorCePct ?? 18.0; // AAA Class A hard CE floor

  // Per-check relative tolerance (never let a $25B pool grant a huge fudge factor to a small reserve account!)
  const moneyTol = (expected: number): number =>
    options?.materiality !== undefined ? Math.max(0, options.materiality) : Math.max(10_000, Math.abs(expected) * 0.0025);
  const pctTol = 0.08; // 8 bps rounding tolerance on reported percentages

  const checks: CcAbsCheck[] = [];
  let seq = 1;
  const pushCheck = (
    kind: CcAbsCheckKind,
    category: string,
    title: string,
    status: CcAbsCheckStatus,
    unit: CcAbsCheck["unit"],
    detail: string,
    refs: CcAbsCellRef[],
    expectedValue?: number,
    actualValue?: number,
  ) => {
    const id = `CCABS-${String(seq++).padStart(2, "0")}`;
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

  const fmtM = (n: number): string => {
    const abs = Math.abs(n);
    const sign = n < 0 ? "-" : "";
    const sym = detectedCurrency === "EUR" ? "€" : detectedCurrency === "GBP" ? "£" : detectedCurrency === "USD" ? "$" : `${detectedCurrency} `;
    if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
    if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
    if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
    return `${sign}${sym}${abs.toFixed(0)}`;
  };
  const fmtP = (n: number): string => `${n.toFixed(2)}%`;

  // ── 0. Formula Integrity ────────────────────────────────────────────────────────
  if (allFormulaErrors.length > 0) {
    const sample = allFormulaErrors
      .slice(0, 5)
      .map((e) => `${e.sheet}!${e.address} (${e.error})`)
      .join(", ");
    pushCheck(
      "CCABS_FORMULA_INTEGRITY",
      "Formula Integrity",
      "Live Master Trust Formula Error Check",
      "FAIL",
      "COUNT",
      `Detected ${allFormulaErrors.length} live formula evaluation error(s) on Master Trust sheets: ${sample}.`,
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
    warnings.push(`Detected ${totalStale} stale cached formula cell(s) on Credit-Card Master Trust sheets.`);
  }

  // ── 1. Pool & Dodd-Frank Reg RR Risk Retention (CCABS_POOL_RETENTION) ───────────
  const mTotalRec = get("totalTrustReceivables");
  const mPrinRec = get("principalReceivables");
  const mFcRec = get("financeChargeReceivables");
  const mReqPrin = get("requiredPrincipalReceivables");
  const mInvNotes = get("totalInvestedNotes");
  const mClassA = get("classAInvestedAmount");
  const mSubNotes = get("subordinateNotesAmount");
  const mSellerAmt = get("sellersInterestAmount");
  const mSellerPct = get("sellersInterestPct");

  // 1a. Total Trust Receivables = Principal Receivables + Finance Charge Receivables
  if (mTotalRec && mPrinRec && mFcRec) {
    const expected = mPrinRec.value + mFcRec.value;
    const diff = Math.abs(mTotalRec.value - expected);
    const tol = moneyTol(expected);
    const ok = mPrinRec.value > 0 && mFcRec.value >= 0 && diff <= tol;
    pushCheck(
      "CCABS_POOL_RETENTION",
      "Pool & Risk Retention",
      "Total Trust Receivables = Principal + Finance Charge Receivables",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Total Trust Receivables (${fmtM(mTotalRec.value)}) ties to Principal (${fmtM(mPrinRec.value)}) + Finance Charge Receivables (${fmtM(mFcRec.value)}).`
        : `Total Trust Receivables (${fmtM(mTotalRec.value)}) differs from Principal + Finance Charge (${fmtM(expected)}) by ${fmtM(mTotalRec.value - expected)}.`,
      [mTotalRec.ref, mPrinRec.ref, mFcRec.ref],
      expected,
      mTotalRec.value,
    );
  }

  // 1b. Master Trust Ownership Equation: Principal Receivables = Total Invested Notes + Seller's Interest
  if (mPrinRec && mInvNotes && mSellerAmt) {
    const expected = mInvNotes.value + mSellerAmt.value;
    const diff = Math.abs(mPrinRec.value - expected);
    const tol = moneyTol(expected);
    const ok = mPrinRec.value > 0 && mInvNotes.value > 0 && mSellerAmt.value >= 0 && diff <= tol;
    pushCheck(
      "CCABS_POOL_RETENTION",
      "Pool & Risk Retention",
      "Master Trust Ownership Equation (Principal Receivables = Investor + Seller's Interest)",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Principal Receivables (${fmtM(mPrinRec.value)}) ties to Investor Interest (${fmtM(mInvNotes.value)}) + Seller's Interest (${fmtM(mSellerAmt.value)}).`
        : `Principal Receivables (${fmtM(mPrinRec.value)}) does not equal Investor Interest (${fmtM(mInvNotes.value)}) + Seller's Interest (${fmtM(mSellerAmt.value)}) = ${fmtM(expected)} (variance ${fmtM(mPrinRec.value - expected)}).`,
      [mPrinRec.ref, mInvNotes.ref, mSellerAmt.ref],
      expected,
      mPrinRec.value,
    );
  }

  // 1c. Seller's Interest % Arithmetic & Dodd-Frank / Reg RR (17 CFR §246.5(b)) >= 5.0% Risk-Retention Floor
  const computedSellerPoolPct =
    mSellerAmt && mPrinRec && mPrinRec.value > 0 ? (mSellerAmt.value / mPrinRec.value) * 100 : undefined;
  // RT163-09: Under Dodd-Frank Reg RR (17 CFR §246.5(b)), the statutory 5.0% Seller's Interest floor is measured against
  // aggregate unpaid principal balance of outstanding investor ABS interests (`Total Invested Notes`), NOT total Principal Receivables!
  const computedRegRrPct =
    mSellerAmt && mInvNotes && mInvNotes.value > 0 ? (mSellerAmt.value / mInvNotes.value) * 100 : undefined;
  const effectiveSellerPct = mSellerPct?.value ?? computedSellerPoolPct ?? computedRegRrPct;

  if (mSellerPct && (computedSellerPoolPct !== undefined || computedRegRrPct !== undefined) && mSellerAmt) {
    const tiesPool = computedSellerPoolPct !== undefined && Math.abs(mSellerPct.value - computedSellerPoolPct) <= pctTol;
    const tiesRegRr = computedRegRrPct !== undefined && Math.abs(mSellerPct.value - computedRegRrPct) <= pctTol;
    const ok = mSellerAmt.value >= 0 && (tiesPool || tiesRegRr);
    const expectedPct = tiesRegRr && !tiesPool ? computedRegRrPct! : (computedSellerPoolPct ?? computedRegRrPct!);
    const denomLabel = tiesRegRr && !tiesPool ? `Total Invested Notes (${fmtM(mInvNotes!.value)})` : `Principal Receivables (${fmtM(mPrinRec!.value)})`;
    const refs: CcAbsCellRef[] = [mSellerPct.ref, mSellerAmt.ref];
    if (tiesRegRr && !tiesPool && mInvNotes) refs.push(mInvNotes.ref);
    else if (mPrinRec) refs.push(mPrinRec.ref);
    pushCheck(
      "CCABS_POOL_RETENTION",
      "Pool & Risk Retention",
      "Seller's Interest % Arithmetic Proof",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Reported Seller's Interest (${fmtP(mSellerPct.value)}) ties to ${fmtM(mSellerAmt.value)} / ${denomLabel} = ${fmtP(expectedPct)}.`
        : `Reported Seller's Interest (${fmtP(mSellerPct.value)}) does not tie to ${fmtM(mSellerAmt.value)} / ${denomLabel} = ${fmtP(expectedPct)} (or Seller's Interest < 0).`,
      refs,
      expectedPct,
      mSellerPct.value,
    );
  }

  const regRrTestPct = computedRegRrPct ?? effectiveSellerPct;
  if (regRrTestPct !== undefined) {
    const usedInvestorDenom = computedRegRrPct !== undefined;
    const refs: CcAbsCellRef[] = [];
    if (usedInvestorDenom) {
      if (mSellerAmt) refs.push(mSellerAmt.ref);
      if (mInvNotes) refs.push(mInvNotes.ref);
    } else if (mSellerPct) {
      refs.push(mSellerPct.ref);
    } else {
      if (mSellerAmt) refs.push(mSellerAmt.ref);
      if (mPrinRec) refs.push(mPrinRec.ref);
    }
    const basisNote = usedInvestorDenom ? "of Investor Interest (17 CFR §246.5)" : "of Principal Receivables";
    let status: CcAbsCheckStatus = "PASS";
    let detail = `Seller's Interest (${fmtP(regRrTestPct)} ${basisNote}) exceeds Dodd-Frank / Reg RR risk-retention floor (${fmtP(minSellersPct)}).`;
    if (regRrTestPct < minSellersPct || regRrTestPct < 0) {
      status = "FAIL";
      detail = `BREACH: Seller's Interest (${fmtP(regRrTestPct)} ${basisNote}) breaches Dodd-Frank / Reg RR risk-retention floor (${fmtP(minSellersPct)}) — triggers Principal Funding / Early Amortization cure.`;
    } else if (regRrTestPct < minSellersPct + 1.5) {
      status = "WARN";
      detail = `WATCH: Seller's Interest (${fmtP(regRrTestPct)} ${basisNote}) is within 150 bps of the ${fmtP(minSellersPct)} Reg RR floor.`;
    }
    pushCheck(
      "CCABS_POOL_RETENTION",
      "Pool & Risk Retention",
      `Reg RR Risk-Retention Floor (Seller's Interest >= ${minSellersPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minSellersPct,
      regRrTestPct,
    );
  }

  // 1d. Minimum Pool Balance / Required Principal Receivables Covenant
  if (mPrinRec && mReqPrin) {
    const ok = mPrinRec.value >= mReqPrin.value && mReqPrin.value > 0;
    const cushion = mPrinRec.value - mReqPrin.value;
    const status: CcAbsCheckStatus = !ok ? "FAIL" : cushion < mReqPrin.value * 0.03 ? "WARN" : "PASS";
    pushCheck(
      "CCABS_POOL_RETENTION",
      "Pool & Risk Retention",
      "Minimum Pool Balance Covenant (Principal >= Required Principal Receivables)",
      status,
      "MONEY",
      status === "FAIL"
        ? `BREACH: Principal Receivables (${fmtM(mPrinRec.value)}) fell below Required Minimum Pool Balance (${fmtM(mReqPrin.value)}) by ${fmtM(-cushion)}.`
        : status === "WARN"
          ? `WATCH: Principal Receivables (${fmtM(mPrinRec.value)}) has thin ${fmtM(cushion)} cushion (<3%) above Required Minimum Pool Balance (${fmtM(mReqPrin.value)}).`
          : `Principal Receivables (${fmtM(mPrinRec.value)}) exceeds Required Minimum Pool Balance (${fmtM(mReqPrin.value)}) by ${fmtM(cushion)}.`,
      [mPrinRec.ref, mReqPrin.ref],
      mReqPrin.value,
      mPrinRec.value,
    );
  }

  // ── 2. Yield, Base Rate & 3-Month Excess Spread (CCABS_YIELD_SPREAD) ───────────
  const mFcColl = get("annualizedFinanceChargeCollections");
  const mYield = get("portfolioYieldPct");
  const mCoupon = get("weightedAvgNoteCouponPct");
  const mServFee = get("servicingFeePct");
  const mBaseRate = get("baseRatePct");
  const mGrossCo = get("grossChargeOffPct");
  const mRecov = get("recoveryRatePct");
  const mNco = get("netChargeOffPct");
  const mCurSpread = get("currentExcessSpreadPct");
  const m3mSpread = get("threeMonthExcessSpreadPct");

  // 2a. Annualized Portfolio Yield = Annualized Finance Charge Collections / Principal Receivables
  if (mYield && mFcColl && mPrinRec && mPrinRec.value > 0) {
    const expected = (mFcColl.value / mPrinRec.value) * 100;
    const ok = Math.abs(mYield.value - expected) <= pctTol && mYield.value > 0 && mYield.value <= 45;
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Portfolio Yield % = Annualized Finance Charge Collections / Principal Receivables",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Portfolio Yield (${fmtP(mYield.value)}) ties to Annualized Collections (${fmtM(mFcColl.value)}) / Principal Receivables (${fmtM(mPrinRec.value)}) = ${fmtP(expected)}.`
        : `Portfolio Yield (${fmtP(mYield.value)}) differs from computed ${fmtP(expected)} (variance ${(mYield.value - expected).toFixed(2)} pts).`,
      [mYield.ref, mFcColl.ref, mPrinRec.ref],
      expected,
      mYield.value,
    );
  } else if (mYield && (mYield.value <= 0 || mYield.value > 45)) {
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Portfolio Yield % Institutional Bounds (0% < Yield <= 45%)",
      "FAIL",
      "PCT",
      `Portfolio Yield (${fmtP(mYield.value)}) is outside institutional credit-card / merchant-acquiring range (0%, 45%].`,
      [mYield.ref],
      20.0,
      mYield.value,
    );
  }

  // 2b. Base Rate % = Weighted Avg Note Coupon % + Servicing Fee %
  const computedBaseRate =
    mCoupon && mServFee ? mCoupon.value + mServFee.value : undefined;
  if (mBaseRate && computedBaseRate !== undefined && mCoupon && mServFee) {
    const diff = Math.abs(mBaseRate.value - computedBaseRate);
    const ok = mCoupon.value >= 0 && mServFee.value >= 0 && diff <= pctTol;
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Base Rate % = Weighted Avg Note Coupon % + Servicing Fee %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Base Rate (${fmtP(mBaseRate.value)}) ties to Note Coupon (${fmtP(mCoupon.value)}) + Servicing Fee (${fmtP(mServFee.value)}) = ${fmtP(computedBaseRate)}.`
        : `Base Rate (${fmtP(mBaseRate.value)}) differs from Note Coupon (${fmtP(mCoupon.value)}) + Servicing Fee (${fmtP(mServFee.value)}) = ${fmtP(computedBaseRate)} by ${(mBaseRate.value - computedBaseRate).toFixed(2)} pts.`,
      [mBaseRate.ref, mCoupon.ref, mServFee.ref],
      computedBaseRate,
      mBaseRate.value,
    );
  }

  // 2c. Net Charge-Off Rate (NCO %) = Gross Charge-Off Rate % − Recovery Rate %
  const computedNco =
    mGrossCo && mRecov ? mGrossCo.value - mRecov.value : undefined;
  if (mNco && computedNco !== undefined && mGrossCo && mRecov) {
    const diff = Math.abs(mNco.value - computedNco);
    const ok = mGrossCo.value >= 0 && mRecov.value >= 0 && mRecov.value <= mGrossCo.value && diff <= pctTol;
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Net Charge-Off Rate (NCO %) = Gross Charge-Offs % − Recoveries %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Net Charge-Off Rate (${fmtP(mNco.value)}) ties to Gross Charge-Offs (${fmtP(mGrossCo.value)}) − Recoveries (${fmtP(mRecov.value)}) = ${fmtP(computedNco)}.`
        : `Net Charge-Off Rate (${fmtP(mNco.value)}) does not tie to Gross (${fmtP(mGrossCo.value)}) − Recoveries (${fmtP(mRecov.value)}) = ${fmtP(computedNco)} (or Recoveries > Gross).`,
      [mNco.ref, mGrossCo.ref, mRecov.ref],
      computedNco,
      mNco.value,
    );
  } else if (mNco && (mNco.value < 0 || mNco.value > 35)) {
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Net Charge-Off Rate (NCO %) Sanity Check",
      "FAIL",
      "PCT",
      `Net Charge-Off Rate (${fmtP(mNco.value)}) is out of valid bounds [0%, 35%].`,
      [mNco.ref],
      3.5,
      mNco.value,
    );
  }

  // 2d. Current Monthly Excess Spread % = Portfolio Yield % − Base Rate % − Net Charge-Off Rate %
  const effBaseRate = mBaseRate?.value ?? computedBaseRate;
  const effNco = mNco?.value ?? computedNco;
  const computedSpread =
    mYield && effBaseRate !== undefined && effNco !== undefined
      ? mYield.value - effBaseRate - effNco
      : undefined;

  if (mCurSpread && computedSpread !== undefined && mYield) {
    const refs: CcAbsCellRef[] = [mCurSpread.ref, mYield.ref];
    if (mBaseRate) refs.push(mBaseRate.ref);
    else {
      if (mCoupon) refs.push(mCoupon.ref);
      if (mServFee) refs.push(mServFee.ref);
    }
    if (mNco) refs.push(mNco.ref);
    else {
      if (mGrossCo) refs.push(mGrossCo.ref);
      if (mRecov) refs.push(mRecov.ref);
    }
    const diff = Math.abs(mCurSpread.value - computedSpread);
    const ok = diff <= pctTol;
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      "Current Excess Spread % = Portfolio Yield % − Base Rate % − Net Charge-Off %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Current Excess Spread (${fmtP(mCurSpread.value)}) ties to Yield (${fmtP(mYield.value)}) − Base Rate (${fmtP(effBaseRate!)}) − NCO (${fmtP(effNco!)}) = ${fmtP(computedSpread)}.`
        : `Current Excess Spread (${fmtP(mCurSpread.value)}) differs from Yield − Base Rate − NCO (${fmtP(computedSpread)}) by ${(mCurSpread.value - computedSpread).toFixed(2)} pts.`,
      refs,
      computedSpread,
      mCurSpread.value,
    );
  }

  // 2e. 3-Month Rolling Excess Spread Early Amortization / Pay Out Event Trigger (non-overridable 0.0% floor!)
  const triggerSpread = m3mSpread?.value ?? mCurSpread?.value ?? computedSpread;
  if (triggerSpread !== undefined) {
    const is3m = m3mSpread !== undefined;
    const refs: CcAbsCellRef[] = is3m
      ? [m3mSpread!.ref]
      : mCurSpread
        ? [mCurSpread.ref]
        : mYield
          ? [mYield.ref]
          : [];
    let status: CcAbsCheckStatus = "PASS";
    let detail = `${is3m ? "3-Month Rolling" : "Current"} Excess Spread (${fmtP(triggerSpread)}) exceeds Cash-Collateral / Reserve cushion (${fmtP(minExcessSpreadPct)}) and Early Amortization trigger (0.00%).`;
    if (triggerSpread <= 0) {
      status = "FAIL";
      detail = `EARLY AMORTIZATION / PAY OUT EVENT: ${is3m ? "3-Month Rolling" : "Current"} Excess Spread (${fmtP(triggerSpread)}) <= 0.00% — Master Trust enters rapid principal amortization!`;
    } else if (triggerSpread < minExcessSpreadPct) {
      status = "WARN";
      detail = `CASH-COLLATERAL TRAP WATCH: ${is3m ? "3-Month Rolling" : "Current"} Excess Spread (${fmtP(triggerSpread)}) is below ${fmtP(minExcessSpreadPct)} spread-account funding threshold.`;
    }
    pushCheck(
      "CCABS_YIELD_SPREAD",
      "Yield & Excess Spread",
      `Early Amortization Trigger (${is3m ? "3M" : "Current"} Excess Spread > 0.0% / Cushion >= ${minExcessSpreadPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minExcessSpreadPct,
      triggerSpread,
    );
  }

  // ── 3. Liquidity, Delinquency, Dilution & Hard Credit Enhancement (CCABS_COLLATERAL_ENHANCEMENT) ──
  const mMpr = get("monthlyPaymentRatePct");
  const mDq30 = get("delinquency30PlusPct");
  const mDq60 = get("delinquency60PlusPct");
  const mDilution = get("dilutionRatePct");
  const mCashResAmt = get("cashCollateralReserveAmount");
  const mCashResPct = get("cashCollateralReservePct");
  const mSubPct = get("classASubordinationPct");
  const mTotalCePct = get("classATotalCePct");

  // 3a. Monthly Payment Rate (MPR >= minMprPct, default 15.0%)
  if (mMpr) {
    let status: CcAbsCheckStatus = "PASS";
    let detail = `Monthly Payment Rate (${fmtP(mMpr.value)}) exceeds revolving trust liquidity floor (${fmtP(minMprPct)}).`;
    if (mMpr.value < minMprPct || mMpr.value <= 0 || mMpr.value > 100) {
      status = "FAIL";
      detail = `BREACH: Monthly Payment Rate (${fmtP(mMpr.value)}) breaches revolving trust floor (${fmtP(minMprPct)}) — slows principal liquidation during amortization.`;
    } else if (mMpr.value < minMprPct + 3.0) {
      status = "WARN";
      detail = `WATCH: Monthly Payment Rate (${fmtP(mMpr.value)}) is within 300 bps of the ${fmtP(minMprPct)} liquidity floor.`;
    }
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      `Monthly Payment Rate (MPR >= ${minMprPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mMpr.ref],
      minMprPct,
      mMpr.value,
    );
  }

  // 3b. Delinquency Monotonicity (30+ >= 60+) & 60+ Delinquency Ceiling
  if (mDq30 && mDq60) {
    const monoOk = mDq30.value >= mDq60.value && mDq30.value >= 0 && mDq60.value >= 0 && mDq30.value <= 100;
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      "Delinquency Roll Monotonicity (30+ Day >= 60+ Day Delinquency)",
      monoOk ? "PASS" : "FAIL",
      "PCT",
      monoOk
        ? `30+ Day Delinquency (${fmtP(mDq30.value)}) >= 60+ Day Delinquency (${fmtP(mDq60.value)}) is monotonic.`
        : `ANOMALY: 30+ Day Delinquency (${fmtP(mDq30.value)}) < 60+ Day Delinquency (${fmtP(mDq60.value)}) (or negative) — roll-rate reporting error.`,
      [mDq30.ref, mDq60.ref],
      mDq60.value,
      mDq30.value,
    );
  }

  if (mDq60) {
    let status: CcAbsCheckStatus = "PASS";
    let detail = `60+ Day Delinquency (${fmtP(mDq60.value)}) is within ceiling (${fmtP(maxDq60Pct)}).`;
    if (mDq60.value > maxDq60Pct || mDq60.value < 0 || mDq60.value > 100) {
      status = "FAIL";
      detail = `BREACH: 60+ Day Delinquency (${fmtP(mDq60.value)}) exceeds ceiling (${fmtP(maxDq60Pct)}).`;
    } else if (mDq60.value > maxDq60Pct * 0.85) {
      status = "WARN";
      detail = `WATCH: 60+ Day Delinquency (${fmtP(mDq60.value)}) is within 15% of the ${fmtP(maxDq60Pct)} ceiling.`;
    }
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      `60+ Day Delinquency Ceiling (<= ${maxDq60Pct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mDq60.ref],
      maxDq60Pct,
      mDq60.value,
    );
  }

  // 3c. Merchant Return / Chargeback Dilution Rate Ceiling
  if (mDilution) {
    let status: CcAbsCheckStatus = "PASS";
    let detail = `Dilution Rate (${fmtP(mDilution.value)}) is within ceiling (${fmtP(maxDilutionPct)}).`;
    if (mDilution.value > maxDilutionPct || mDilution.value < 0 || mDilution.value > 100) {
      status = "FAIL";
      detail = `BREACH: Dilution Rate (${fmtP(mDilution.value)}) exceeds ceiling (${fmtP(maxDilutionPct)}) — erodes Seller's Interest & Principal Receivables.`;
    } else if (mDilution.value > maxDilutionPct * 0.85) {
      status = "WARN";
      detail = `WATCH: Dilution Rate (${fmtP(mDilution.value)}) is approaching ${fmtP(maxDilutionPct)} ceiling.`;
    }
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      `Merchant / Card Dilution Rate Ceiling (<= ${maxDilutionPct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      [mDilution.ref],
      maxDilutionPct,
      mDilution.value,
    );
  }

  // 3d. Capital Structure Balance: Class A + Subordinate Notes = Total Invested Notes
  if (mInvNotes && mClassA && mSubNotes) {
    const expected = mClassA.value + mSubNotes.value;
    const diff = Math.abs(mInvNotes.value - expected);
    const tol = moneyTol(expected);
    const ok = mClassA.value > 0 && mSubNotes.value >= 0 && diff <= tol;
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      "Capital Structure Balance (Total Invested Notes = Class A + Subordinate Notes)",
      ok ? "PASS" : "FAIL",
      "MONEY",
      ok
        ? `Total Invested Notes (${fmtM(mInvNotes.value)}) ties to Class A (${fmtM(mClassA.value)}) + Subordinate Notes (${fmtM(mSubNotes.value)}).`
        : `Total Invested Notes (${fmtM(mInvNotes.value)}) differs from Class A + Subordinate Notes (${fmtM(expected)}) by ${fmtM(mInvNotes.value - expected)}.`,
      [mInvNotes.ref, mClassA.ref, mSubNotes.ref],
      expected,
      mInvNotes.value,
    );
  }

  // 3e. Class A Subordination % = Subordinate Notes / Total Invested Notes
  const computedSubPct =
    mSubNotes && mInvNotes && mInvNotes.value > 0 ? (mSubNotes.value / mInvNotes.value) * 100 : undefined;
  if (mSubPct && computedSubPct !== undefined && mSubNotes && mInvNotes) {
    const diff = Math.abs(mSubPct.value - computedSubPct);
    // RT163-10: Reject negative subordinate notes or out-of-range subordination %!
    const ok = mSubNotes.value >= 0 && mSubPct.value >= 0 && mSubPct.value <= 100 && diff <= pctTol;
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      "Class A Subordination % = Subordinate Notes / Total Invested Notes",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Class A Subordination (${fmtP(mSubPct.value)}) ties to ${fmtM(mSubNotes.value)} / ${fmtM(mInvNotes.value)} = ${fmtP(computedSubPct)}.`
        : `Class A Subordination (${fmtP(mSubPct.value)}) invalid or differs from computed ${fmtP(computedSubPct)} (Subordinate Notes: ${fmtM(mSubNotes.value)}).`,
      [mSubPct.ref, mSubNotes.ref, mInvNotes.ref],
      computedSubPct,
      mSubPct.value,
    );
  }

  // 3f. Cash Collateral / Reserve % & Class A Total Hard Credit Enhancement (CE %) Proof + Floor
  const computedCashResPct =
    mCashResAmt && mInvNotes && mInvNotes.value > 0 ? (mCashResAmt.value / mInvNotes.value) * 100 : undefined;
  const hasExplicitCashRes = mCashResPct !== undefined || computedCashResPct !== undefined;
  const effCashResPct = mCashResPct?.value ?? computedCashResPct ?? 0;
  const effSubPct = mSubPct?.value ?? computedSubPct;

  if (mCashResPct && computedCashResPct !== undefined && mCashResAmt && mInvNotes) {
    const diff = Math.abs(mCashResPct.value - computedCashResPct);
    const ok = mCashResAmt.value >= 0 && diff <= pctTol;
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      "Cash Collateral / Reserve % = Reserve Amount / Total Invested Notes",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Cash Collateral Reserve (${fmtP(mCashResPct.value)}) ties to ${fmtM(mCashResAmt.value)} / ${fmtM(mInvNotes.value)} = ${fmtP(computedCashResPct)}.`
        : `Cash Collateral Reserve (${fmtP(mCashResPct.value)}) differs from computed ${fmtP(computedCashResPct)}.`,
      [mCashResPct.ref, mCashResAmt.ref, mInvNotes.ref],
      computedCashResPct,
      mCashResPct.value,
    );
  }

  const computedTotalCePct = effSubPct !== undefined ? effSubPct + effCashResPct : undefined;
  // RT163-08: Only run strict `Hard CE = Sub + Cash Collateral` arithmetic check when an explicit reserve line was extracted OR reported Hard CE <= Subordination (never false-FAIL when reserve was simply omitted and CE > Sub)!
  if (mTotalCePct && computedTotalCePct !== undefined && (hasExplicitCashRes || mTotalCePct.value <= effSubPct! + pctTol)) {
    const refs: CcAbsCellRef[] = [mTotalCePct.ref];
    if (mSubPct) refs.push(mSubPct.ref);
    else if (mSubNotes) refs.push(mSubNotes.ref);
    if (mCashResPct) refs.push(mCashResPct.ref);
    else if (mCashResAmt) refs.push(mCashResAmt.ref);
    const diff = Math.abs(mTotalCePct.value - computedTotalCePct);
    const ok = effSubPct! >= 0 && effCashResPct >= 0 && diff <= pctTol;
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      "Class A Hard Credit Enhancement (CE %) = Subordination % + Cash Collateral Reserve %",
      ok ? "PASS" : "FAIL",
      "PCT",
      ok
        ? `Class A Hard CE (${fmtP(mTotalCePct.value)}) ties to Subordination (${fmtP(effSubPct!)}) + Cash Collateral (${fmtP(effCashResPct)}) = ${fmtP(computedTotalCePct)}.`
        : `Class A Hard CE (${fmtP(mTotalCePct.value)}) differs from Subordination + Cash Collateral (${fmtP(computedTotalCePct)}) by ${(mTotalCePct.value - computedTotalCePct).toFixed(2)} pts.`,
      refs,
      computedTotalCePct,
      mTotalCePct.value,
    );
  }

  const effTotalCePct = mTotalCePct?.value ?? computedTotalCePct;
  if (effTotalCePct !== undefined) {
    const refs: CcAbsCellRef[] = [];
    if (mTotalCePct) refs.push(mTotalCePct.ref);
    else if (mSubPct) refs.push(mSubPct.ref);
    else if (mSubNotes) refs.push(mSubNotes.ref);
    let status: CcAbsCheckStatus = "PASS";
    let detail = `Class A Hard Credit Enhancement (${fmtP(effTotalCePct)}) exceeds AAA target floor (${fmtP(minSeniorCePct)}).`;
    if (effTotalCePct < minSeniorCePct || effTotalCePct < 0 || effTotalCePct > 100) {
      status = "FAIL";
      detail = `BREACH: Class A Hard Credit Enhancement (${fmtP(effTotalCePct)}) is below AAA floor (${fmtP(minSeniorCePct)}).`;
    } else if (effTotalCePct < minSeniorCePct + 2.0) {
      status = "WARN";
      detail = `WATCH: Class A Hard Credit Enhancement (${fmtP(effTotalCePct)}) is within 200 bps of the ${fmtP(minSeniorCePct)} floor.`;
    }
    pushCheck(
      "CCABS_COLLATERAL_ENHANCEMENT",
      "Liquidity & Credit Enhancement",
      `Class A Hard Credit Enhancement Floor (>= ${minSeniorCePct.toFixed(1)}%)`,
      status,
      "PCT",
      detail,
      refs,
      minSeniorCePct,
      effTotalCePct,
    );
  }

  // ── 4. Multi-Series Master Trust Note Schedule (CCABS_TRANCHE_SCHEDULE) ────────
  let scheduleTotalInvested: number | undefined;
  let scheduleClassAInvested: number | undefined;
  let scheduleWeightedCouponPct: number | undefined;

  if (allTranches.length > 0) {
    let sumBal = 0;
    let sumClassA = 0;
    let hasClassA = false;
    let weightedCouponNum = 0;
    let weightedCouponDen = 0;
    const balRefs: CcAbsCellRef[] = [];
    const classARefs: CcAbsCellRef[] = [];
    const couponRefs: CcAbsCellRef[] = [];
    const invalidTranches: string[] = [];

    for (const t of allTranches) {
      if (t.investedBalance !== undefined) {
        if (t.investedBalance <= 0) {
          invalidTranches.push(`${t.trancheName} (balance ${t.investedBalance})`);
          if (t.refs.investedBalance) balRefs.push(t.refs.investedBalance);
        } else {
          sumBal += t.investedBalance;
          if (t.refs.investedBalance) balRefs.push(t.refs.investedBalance);
          const clsStr = `${t.trancheClass ?? ""} ${t.trancheName}`;
          if (/\bclass\s*a(?:\b|\d|\()|^a\d?$/i.test((t.trancheClass ?? "").trim()) || /\bclass\s*a(?:\b|\d|\()/i.test(clsStr)) {
            sumClassA += t.investedBalance;
            hasClassA = true;
            if (t.refs.investedBalance) classARefs.push(t.refs.investedBalance);
          }
          if (t.couponPct !== undefined) {
            if (t.couponPct < 0 || t.couponPct > 30) {
              invalidTranches.push(`${t.trancheName} (coupon ${t.couponPct}%)`);
            } else {
              // RT163-10: Only positive balances with valid coupons enter weighted-average coupon calculation!
              weightedCouponNum += t.investedBalance * t.couponPct;
              weightedCouponDen += t.investedBalance;
            }
            if (t.refs.couponPct) couponRefs.push(t.refs.couponPct);
          }
        }
      }
      if (t.subordinationPct !== undefined && (t.subordinationPct < 0 || t.subordinationPct > 100)) {
        invalidTranches.push(`${t.trancheName} (subordination ${t.subordinationPct}%)`);
      }
    }

    scheduleTotalInvested = sumBal;
    if (hasClassA) scheduleClassAInvested = sumClassA;
    if (weightedCouponDen > 0) scheduleWeightedCouponPct = weightedCouponNum / weightedCouponDen;

    if (invalidTranches.length > 0) {
      pushCheck(
        "CCABS_TRANCHE_SCHEDULE",
        "Master Trust Note Schedule",
        "Tranche Schedule Parameter Validity",
        "FAIL",
        "COUNT",
        `Invalid tranche parameters detected: ${invalidTranches.slice(0, 4).join(", ")}.`,
        balRefs.slice(0, 4),
        0,
        invalidTranches.length,
      );
    }

    if (mInvNotes) {
      const diff = Math.abs(sumBal - mInvNotes.value);
      const tol = moneyTol(mInvNotes.value);
      const ok = diff <= tol;
      pushCheck(
        "CCABS_TRANCHE_SCHEDULE",
        "Master Trust Note Schedule",
        "Note Schedule Sum Reconciles to Total Invested Notes",
        ok ? "PASS" : "FAIL",
        "MONEY",
        ok
          ? `Sum of ${allTranches.length} Master Trust note tranches (${fmtM(sumBal)}) ties to Total Invested Notes (${fmtM(mInvNotes.value)}).`
          : `Sum of ${allTranches.length} Master Trust note tranches (${fmtM(sumBal)}) differs from Total Invested Notes (${fmtM(mInvNotes.value)}) by ${fmtM(sumBal - mInvNotes.value)}.`,
        [mInvNotes.ref, ...balRefs.slice(0, 6)],
        mInvNotes.value,
        sumBal,
      );
    }

    if (mClassA && hasClassA) {
      const diff = Math.abs(sumClassA - mClassA.value);
      const tol = moneyTol(mClassA.value);
      const ok = diff <= tol;
      pushCheck(
        "CCABS_TRANCHE_SCHEDULE",
        "Master Trust Note Schedule",
        "Schedule Class A Tranches Reconcile to Class A Invested Amount",
        ok ? "PASS" : "FAIL",
        "MONEY",
        ok
          ? `Class A tranches sum (${fmtM(sumClassA)}) ties to Class A Invested Amount (${fmtM(mClassA.value)}).`
          : `Class A tranches sum (${fmtM(sumClassA)}) differs from Class A Invested Amount (${fmtM(mClassA.value)}) by ${fmtM(sumClassA - mClassA.value)}.`,
        [mClassA.ref, ...classARefs.slice(0, 6)],
        mClassA.value,
        sumClassA,
      );
    }

    if (mCoupon && scheduleWeightedCouponPct !== undefined) {
      const diff = Math.abs(scheduleWeightedCouponPct - mCoupon.value);
      const ok = diff <= pctTol;
      pushCheck(
        "CCABS_TRANCHE_SCHEDULE",
        "Master Trust Note Schedule",
        "Schedule Balance-Weighted Coupon Reconciles to Reported Note Coupon %",
        ok ? "PASS" : "FAIL",
        "PCT",
        ok
          ? `Schedule balance-weighted coupon (${fmtP(scheduleWeightedCouponPct)}) ties to Reported Weighted Avg Note Coupon (${fmtP(mCoupon.value)}).`
          : `Schedule balance-weighted coupon (${fmtP(scheduleWeightedCouponPct)}) differs from Reported Note Coupon (${fmtP(mCoupon.value)}) by ${(scheduleWeightedCouponPct - mCoupon.value).toFixed(2)} pts.`,
        [mCoupon.ref, ...couponRefs.slice(0, 6)],
        mCoupon.value,
        scheduleWeightedCouponPct,
      );
    }
  }

  // Score & Verdict
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CreditCardMasterTrustReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";
  const rawScore = checks.length === 0 ? 0 : Math.max(0, Math.min(100, 100 - failCount * 18 - warningCount * 6));
  const ccabsGrade: CreditCardMasterTrustMetrics["ccabsGrade"] =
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
      totalTrustReceivables: val("totalTrustReceivables"),
      principalReceivables: val("principalReceivables"),
      financeChargeReceivables: val("financeChargeReceivables"),
      requiredPrincipalReceivables: val("requiredPrincipalReceivables"),
      totalInvestedNotes: val("totalInvestedNotes"),
      classAInvestedAmount: val("classAInvestedAmount"),
      subordinateNotesAmount: val("subordinateNotesAmount"),
      sellersInterestAmount: val("sellersInterestAmount"),
      sellersInterestPct: effectiveSellerPct,
      annualizedFinanceChargeCollections: val("annualizedFinanceChargeCollections"),
      portfolioYieldPct: val("portfolioYieldPct"),
      weightedAvgNoteCouponPct: val("weightedAvgNoteCouponPct"),
      servicingFeePct: val("servicingFeePct"),
      baseRatePct: effBaseRate,
      grossChargeOffPct: val("grossChargeOffPct"),
      recoveryRatePct: val("recoveryRatePct"),
      netChargeOffPct: effNco,
      currentExcessSpreadPct: val("currentExcessSpreadPct") ?? computedSpread,
      threeMonthExcessSpreadPct: val("threeMonthExcessSpreadPct"),
      monthlyPaymentRatePct: val("monthlyPaymentRatePct"),
      delinquency30PlusPct: val("delinquency30PlusPct"),
      delinquency60PlusPct: val("delinquency60PlusPct"),
      dilutionRatePct: val("dilutionRatePct"),
      cashCollateralReserveAmount: val("cashCollateralReserveAmount"),
      cashCollateralReservePct: mCashResPct?.value ?? computedCashResPct,
      classASubordinationPct: effSubPct,
      classATotalCePct: effTotalCePct,
      trancheCount: allTranches.length,
      scheduleTotalInvested,
      scheduleClassAInvested,
      scheduleWeightedCouponPct,
      ccabsScore: rawScore,
      ccabsGrade,
    },
    checks,
    tranches: allTranches,
    warnings,
  };
}

export function runCreditCardMasterTrustAudit(
  workbook: XlsxWorkbookModel,
  options?: CreditCardMasterTrustOptions,
  sourceKind: "xlsx" | "pdf" = "xlsx",
): CreditCardMasterTrustReport {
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

export function runCreditCardMasterTrustAuditFromPdf(
  pdfModel: PdfExtractionResult,
  options?: CreditCardMasterTrustOptions,
): CreditCardMasterTrustReport {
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
    const tranches: CcAbsTrancheRow[] = [];

    const pdfCellVal = (cell: typeof tbl.rows[number]["cells"][number] | undefined): number | undefined => {
      if (!cell || !cell.parsed || cell.parsed.valueMicro === undefined) return undefined;
      return Number(cell.parsed.valueMicro) / 1_000_000;
    };

    // Check if table is a Master Trust tranche schedule
    const cols = detectTrancheHeaderCols(tbl.headers);
    if (cols) {
      const balHdr = tbl.headers[cols.balanceCol] ?? "";
      const colScale = detectExplicitRowScale(balHdr) ?? bannerScale;
      const findCellForCol = (row: typeof tbl.rows[number], colIdx: number) => {
        if (colIdx < 0) return undefined;
        // RT163-01: Match real PdfNumericCell by `cell.colIndex` (exact header index or 0-based numeric index) or `cell.colHeader`, NEVER positional fallback into wrong columns!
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
        // RT163-05: Apply column header scale (`colScale`) when bannerScale === 1 (`scaleSource === "none"`) or `row_override` stripped scale on a tranche balance!
        let investedBalance = rawBal;
        if (balTok.scaleSource === "banner" && bannerScale > 1 && colScale !== bannerScale) {
          investedBalance = (rawBal / bannerScale) * colScale;
        } else if ((balTok.scaleSource === "none" || balTok.scaleSource === "row_override") && colScale > 1 && balTok.parsed.scaleMultiplier === 1n) {
          investedBalance = rawBal * colScale;
        }

        // RT163-01: Extract Class & Rating from `row.label` text (strip Class token first so `Class A` doesn't shadow `AAA` rating!)
        let trancheClass: string | undefined;
        const mCls = tName.match(/\b(Class\s*[A-D]\d?(?:\([0-9\-]+\))?)\b/i);
        if (mCls) trancheClass = mCls[1]!;
        const nameForRating = mCls ? tName.replace(mCls[0], " ") : tName;
        let rating: string | undefined;
        const mRat = nameForRating.match(/\b(AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3])\b/);
        if (mRat) rating = mRat[1]!;

        const refs: CcAbsTrancheRow["refs"] = {
          investedBalance: { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Invested`, sourceKind: "pdf" },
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

        let subordinationPct: number | undefined;
        if (cols.subCol >= 0) {
          const st = findCellForCol(row, cols.subCol);
          const sv = pdfCellVal(st);
          if (st && sv !== undefined) {
            const unscaled = st.scaleSource === "banner" && bannerScale > 1 && !st.rawText.includes("%") ? sv / bannerScale : sv;
            subordinationPct = normalizePctValue(unscaled, tbl.headers[cols.subCol] ?? "Subordination (%)", undefined, st.rawText.includes("%") || Boolean(st.parsed?.isPercent));
            refs.subordinationPct = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Subordination`, sourceKind: "pdf" };
          }
        }

        let expectedMaturityYear: number | undefined;
        if (cols.matYearCol >= 0) {
          const yt = findCellForCol(row, cols.matYearCol);
          const yv = pdfCellVal(yt);
          if (yt && yv !== undefined) {
            const yr = yt.scaleSource === "banner" && bannerScale > 1 ? yv / bannerScale : yv;
            if (yr >= 2000 && yr <= 2100) {
              expectedMaturityYear = Math.trunc(yr);
              refs.expectedMaturityYear = { sheet: pageLabel, address: `T${ti + 1}R${ri + 1}`, label: `${tName} Maturity Year`, sourceKind: "pdf" };
            }
          } else {
            const mYr = tName.match(/\b(20[2-9]\d)\b/);
            if (mYr) expectedMaturityYear = Number(mYr[1]);
          }
        }

        tranches.push({
          trancheName: tName,
          row: ri + 1,
          tableIdx: ti,
          trancheClass,
          rating,
          investedBalance,
          couponPct,
          subordinationPct,
          expectedMaturityYear,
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
        const numTok = row.cells.find((c) => {
          if (!c.parsed || c.parsed.valueMicro === undefined) return false;
          const isPdfPct = c.rawText.includes("%") || Boolean(c.parsed.isPercent);
          if (matched.kind === "MONEY" && isPdfPct) return false;
          return true;
        });
        const rawV = pdfCellVal(numTok);
        if (!numTok || rawV === undefined) continue;

        let value = rawV;
        if (matched.kind === "PCT") {
          const isPdfPct = numTok.rawText.includes("%") || Boolean(numTok.parsed?.isPercent);
          if (numTok.scaleSource === "banner" && bannerScale > 1 && !isPdfPct) {
            value = value / bannerScale;
          }
          value = normalizePctValue(value, label, undefined, isPdfPct);
        } else {
          // RT163-05: Honor explicit row label OR column header scale even when bannerScale === 1!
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
      hasExplicitAnchor: CCABS_EXPLICIT_ANCHOR_RE.test(bannerText + " " + tbl.rows.map((r) => r.label).join(" ")),
      distinctSignalCount: metrics.size,
    });
  }

  return buildReportFromBags(pdfModel.fileName, "pdf", bags, fullText, options);
}

export function runCreditCardMasterTrustAuditFromInput(
  input: CreditCardMasterTrustAuditInput,
): CreditCardMasterTrustReport {
  if (input.xlsxModel) {
    return runCreditCardMasterTrustAudit(input.xlsxModel, input.options, "xlsx");
  }
  if (input.pdfModel) {
    return runCreditCardMasterTrustAuditFromPdf(input.pdfModel, input.options);
  }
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
      ccabsScore: 0,
      ccabsGrade: "N/A",
    },
    checks: [],
    tranches: [],
    warnings: ["No workbook or PDF input supplied to Credit-Card Master Trust ABS Audit."],
  };
}

export function formatCreditCardMasterTrustMoney(v: number, currency = "USD"): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "USD" ? "$" : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

export function renderCreditCardMasterTrustMarkdown(
  report: CreditCardMasterTrustReport,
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
  const sym = ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : ccy === "USD" ? "$" : `${ccy} `;
  const fm = (v?: number) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const abs = Math.abs(v);
    const sign = v < 0 ? "-" : "";
    if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
    if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
    if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
    return `${sign}${sym}${abs.toFixed(0)}`;
  };
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Credit-Card & Merchant-Acquiring Master Trust ABS Audit (v${report.version})`,
    "",
    `- **Master Trust / Sponsor:** ${esc(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${esc(engagement?.engagementPeriod || "Current")} | **Currency:** ${esc(ccy)}`,
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}${engagement.reviewer ? ` | **Reviewer:** ${esc(engagement.reviewer)}` : ""}`] : []),
    `- **Integrity Score:** **${m.ccabsScore}/100 (${m.ccabsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Master Trust Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Principal Receivables | ${fm(m.principalReceivables)} | Total Invested Notes | ${fm(m.totalInvestedNotes)} |`,
    `| Seller's Interest | ${fm(m.sellersInterestAmount)} (${fp(m.sellersInterestPct)}) | Monthly Payment Rate (MPR) | ${fp(m.monthlyPaymentRatePct)} |`,
    `| Portfolio Yield | ${fp(m.portfolioYieldPct)} | Base Rate (Coupon + Servicing) | ${fp(m.baseRatePct)} |`,
    `| Net Charge-Off Rate (NCO) | ${fp(m.netChargeOffPct)} | 3M / Current Excess Spread | ${fp(m.threeMonthExcessSpreadPct)} / ${fp(m.currentExcessSpreadPct)} |`,
    `| 30+ / 60+ Delinquency | ${fp(m.delinquency30PlusPct)} / ${fp(m.delinquency60PlusPct)} | Dilution Rate | ${fp(m.dilutionRatePct)} |`,
    `| Class A Subordination | ${fp(m.classASubordinationPct)} | Class A Total Hard CE | ${fp(m.classATotalCePct)} |`,
    "",
    "## Deterministic Proof Ledger",
    "| ID | Category | Proof | Status | Detail |",
    "|---|---|---|---|---|",
  ];

  for (const c of report.checks) {
    lines.push(`| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | **${esc(c.status)}** | ${esc(c.detail)} |`);
  }

  if (report.tranches.length > 0) {
    lines.push("", "## Multi-Series Master Trust Note Schedule", "| Series / Tranche | Class | Rating | Invested Balance | Coupon | Subordination | Maturity Year |", "|---|---|---|---:|---:|---:|---:|");
    for (const t of report.tranches) {
      lines.push(
        `| ${esc(t.trancheName)} | ${esc(t.trancheClass ?? "—")} | ${esc(t.rating ?? "—")} | ${fm(t.investedBalance)} | ${fp(t.couponPct)} | ${fp(t.subordinationPct)} | ${t.expectedMaturityYear ?? "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  return lines.join("\n") + "\n";
}
