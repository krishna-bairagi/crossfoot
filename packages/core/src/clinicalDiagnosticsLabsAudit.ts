/**
 * Crossfoot v12.1.0 (99-Pillar IC Deal-Room · 1,340 Canonical Functions!)
 * Commercial Engine #99: Institutional Clinical Diagnostics, Reference Labs, Molecular Oncology & Blood/Plasma Collection Audit Engine
 *
 * Covers global institutional reference labs, molecular/genomic oncology diagnostics & plasma collection centers:
 *  - Reference Clinical Labs: Quest Diagnostics, Labcorp (Laboratory Corp of America), Sonic Healthcare, Synlab, Bio-Reference Health, Dr. Lal PathLabs, Metropolis Healthcare
 *  - Molecular & Oncology Diagnostics: Exact Sciences (Cologuard), Guardant Health, Natera (Signatera/Panorama), Myriad Genetics, NeoGenomics, Fulgent Genetics, Veracyte, Castle Biosciences, Adaptive Biotechnologies, Tempus AI
 *  - Plasma & Blood Collection: Grifols Plasma, CSL Plasma, Takeda BioLife, Octapharma Plasma, Haemonetics
 *
 * 14 Institutional Reconciliation Proofs + 5 Subsector-Tiered AMBER Watches + Formula/Mixed-Currency & Domain Guards:
 *  1. DIAG_REV_MIX_PROOF: Routine/Core Clinical + Esoteric/Molecular/Genomic + Other/Biopharma = Total Net Revenue; Core/Esoteric Mix %
 *  2. DIAG_GTN_ASC606_PROOF: Gross Billed Charges − Contractual Allowances & Implicit Price Concessions (ASC 606) = Net Patient Service Revenue; Net Realization %
 *  3. DIAG_REQUISITION_PROOF: Requisition Volume × Rev/Requisition = Testing Revenue; Tests ÷ Requisitions = Tests/Req; Tests × Rev/Test = Testing Revenue
 *  4. DIAG_PAYOR_MIX_PROOF: Commercial/Managed Care % + Medicare/Medicaid % + Client/Hospital/Self-Pay % = 100.0%
 *  5. DIAG_PSC_ROLLFORWARD_PROOF: Beginning PSCs / Collection Centers + Opened/Acquired − Closed/Divested = Ending PSCs / Centers; Net Center Growth %
 *  6. DIAG_PSC_CARRYFORWARD_PROOF: Series-grouped (FY/Q/H) Consecutive Period Ending PSCs → Next Period Beginning PSCs
 *  7. DIAG_GROSS_MARGIN_PROOF: Net Revenue − Cost of Services / Lab Ops = Gross Profit; Gross Margin % & Lab Labor Cost Ratio %
 *  8. DIAG_RD_INTENSITY_PROOF: R&D / Assay Development Expense ÷ Net Revenue = R&D Intensity %
 *  9. DIAG_EBITDA_BRIDGE_PROOF: EBIT + D&A + EBITDA Adjustments = Adj. EBITDA; Adj. EBITDA Margin %
 * 10. DIAG_DSO_AR_PROOF: Patient/Client Accounts Receivable ÷ (Annualized Net Revenue ÷ 365) = DSO Days
 * 11. DIAG_CAPEX_SPLIT_PROOF: Lab Equipment/Automation CapEx + Facility/IT CapEx = Total CapEx; CapEx Intensity %
 * 12. DIAG_FCF_CONV_PROOF: Operating Cash Flow − Total CapEx = Free Cash Flow; FCF Conversion % = FCF ÷ Adj. EBITDA
 * 13. DIAG_NET_DEBT_PROOF: Total Debt − Unrestricted Cash = Net Debt; Net Debt / Annualized Adj. EBITDA
 * 14. DIAG_INTEREST_COVERAGE_PROOF: Adj. EBITDA ÷ Interest Expense = Interest Coverage Ratio
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type DiagSubsector =
  | "REFERENCE_CLINICAL_LABS"
  | "MOLECULAR_ONCOLOGY_DIAG"
  | "PLASMA_BLOOD_COLLECTION"
  | "GENERAL_CLINICAL_DIAGNOSTICS";

export type DiagAuditCheckKind =
  | "DIAG_REV_MIX_PROOF"
  | "DIAG_GTN_ASC606_PROOF"
  | "DIAG_REQUISITION_PROOF"
  | "DIAG_PAYOR_MIX_PROOF"
  | "DIAG_PSC_ROLLFORWARD_PROOF"
  | "DIAG_PSC_CARRYFORWARD_PROOF"
  | "DIAG_GROSS_MARGIN_PROOF"
  | "DIAG_RD_INTENSITY_PROOF"
  | "DIAG_EBITDA_BRIDGE_PROOF"
  | "DIAG_DSO_AR_PROOF"
  | "DIAG_CAPEX_SPLIT_PROOF"
  | "DIAG_FCF_CONV_PROOF"
  | "DIAG_NET_DEBT_PROOF"
  | "DIAG_INTEREST_COVERAGE_PROOF"
  | "DIAG_WATCH_DSO"
  | "DIAG_WATCH_GROSS_MARGIN"
  | "DIAG_WATCH_EBITDA_MARGIN"
  | "DIAG_WATCH_REALIZATION"
  | "DIAG_WATCH_LEVERAGE"
  | "DIAG_DOMAIN_PROOF"
  | "DIAG_EVAL_ERROR";

export interface DiagAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface DiagAuditCheck {
  id: string;
  kind: DiagAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "RATE" | "COUNT" | "DAYS";
  refs: DiagAuditRef[];
}

export interface DiagPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: DiagSubsector;
  moneyScale: number;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  routineCoreRev?: number;
  esotericMolecularRev?: number;
  otherLabRev?: number;
  netPatientRev?: number;
  totalRevenue?: number;
  esotericMixPct?: number;
  grossBilledCharges?: number;
  contractualAllowances?: number;
  netRealizationPct?: number;
  requisitionVolume?: number;
  revPerRequisition?: number;
  testVolume?: number;
  revPerTest?: number;
  testsPerRequisition?: number;
  commercialPayorPct?: number;
  govPayorPct?: number;
  clientPatientPayorPct?: number;
  begPscCenters?: number;
  pscAdded?: number;
  pscClosed?: number;
  endPscCenters?: number;
  netPscGrowthPct?: number;
  costOfServices?: number;
  labLaborExpense?: number;
  labLaborRatioPct?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  rdExpense?: number;
  rdIntensityPct?: number;
  operatingIncome?: number;
  depreciationAmort?: number;
  ebitdaAdj?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  accountsReceivable?: number;
  dsoDays?: number;
  labEquipCapex?: number;
  facilityItCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  interestExpense?: number;
  interestCoverage?: number;
  totalDebt?: number;
  unrestrictedCash?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface DiagAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: DiagSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestEsotericMixPct?: number;
  latestRequisitionVolume?: number;
  latestRevPerRequisition?: number;
  latestTestVolume?: number;
  latestRevPerTest?: number;
  latestEndPscCenters?: number;
  latestGrossMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestDsoDays?: number;
  latestFcfConversionPct?: number;
  latestInterestCoverage?: number;
  latestNetDebtToEbitda?: number;
}

export interface DiagAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: DiagAuditMetrics;
  schedule: DiagPeriodSchedule[];
  checks: DiagAuditCheck[];
  warnings: string[];
}

export interface DiagAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface DiagAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "ROUTINE_REV"
  | "ESOTERIC_REV"
  | "OTHER_REV"
  | "NET_PATIENT_REV"
  | "TOTAL_REV"
  | "ESOTERIC_MIX_PCT"
  | "GROSS_CHARGES"
  | "CONTRACTUAL_ALLOW"
  | "NET_REALIZATION_PCT"
  | "REQ_VOL"
  | "REV_PER_REQ"
  | "TEST_VOL"
  | "REV_PER_TEST"
  | "TESTS_PER_REQ"
  | "PAYOR_COMM_PCT"
  | "PAYOR_GOV_PCT"
  | "PAYOR_CLIENT_PCT"
  | "BEG_PSC"
  | "PSC_ADDED"
  | "PSC_CLOSED"
  | "END_PSC"
  | "NET_PSC_GROWTH_PCT"
  | "COST_OF_SERVICES"
  | "LAB_LABOR_EXP"
  | "LAB_LABOR_RATIO_PCT"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXP"
  | "RD_INTENSITY_PCT"
  | "OP_INCOME"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "ACCOUNTS_REC"
  | "DSO_DAYS"
  | "EQUIP_CAPEX"
  | "FACILITY_CAPEX"
  | "TOTAL_CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "INT_EXP"
  | "INT_COV"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: DiagAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: DiagAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: DiagSubsector;
  rowPctUsesPoints: Map<number, boolean>;
  rowDecimalPctMap: Map<number, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: DiagAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>([
  "REQ_VOL",
  "TEST_VOL",
  "BEG_PSC",
  "PSC_ADDED",
  "PSC_CLOSED",
  "END_PSC",
  "DSO_DAYS",
]);

const UNIT_RATE_KEYS = new Set<FieldKey>(["REV_PER_REQ", "REV_PER_TEST"]);

const PCT_KEYS = new Set<FieldKey>([
  "ESOTERIC_MIX_PCT",
  "NET_REALIZATION_PCT",
  "PAYOR_COMM_PCT",
  "PAYOR_GOV_PCT",
  "PAYOR_CLIENT_PCT",
  "NET_PSC_GROWTH_PCT",
  "LAB_LABOR_RATIO_PCT",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
]);

const RATIO_KEYS = new Set<FieldKey>(["TESTS_PER_REQ", "INT_COV", "NET_DEBT_EBITDA"]);
const NON_MONEY_KEYS = new Set<FieldKey>([...COUNT_KEYS, ...UNIT_RATE_KEYS, ...PCT_KEYS, ...RATIO_KEYS]);

export function formatDiagSubsectorLabel(sub: DiagSubsector): string {
  switch (sub) {
    case "REFERENCE_CLINICAL_LABS":
      return "Reference Clinical Labs";
    case "MOLECULAR_ONCOLOGY_DIAG":
      return "Molecular & Oncology Diagnostics";
    case "PLASMA_BLOOD_COLLECTION":
      return "Plasma & Blood Collection";
    default:
      return "Clinical Diagnostics & Pathology";
  }
}

export function formatDiagCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "CHF") return "CHF ";
  if (c === "AUD") return "A$";
  if (c === "NZD") return "NZ$";
  if (c === "MXN") return "MX$";
  if (c === "BRL") return "R$";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  if (c === "INR") return "₹";
  return `${c} `;
}

export function formatDiagMoney(val: number, ccy = "USD"): string {
  const sym = formatDiagCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtNum(v: number, digits = 2): string {
  return Number.isFinite(v)
    ? v.toLocaleString("en-US", { minimumFractionDigits: digits, maximumFractionDigits: digits })
    : "—";
}

function stripPeerBenchmarkText(s: string): string {
  // RT111-07 & RT111-09: Stop at '(' so unparenthesized "ex. COVID-19 ($ in millions)" or "partnered with Labcorp ($ in millions)" strips peer/partner noise without deleting the scale tag!
  return s
    .replace(/\b(?:vs\.?|versus|peers?:|benchmark(?:ed|s)?\s+(?:against|to)|compared\s+(?:with|to)|ex(?:cluding)?\.?|partner(?:ed|ship|ing)?\s+(?:with|w\/))\s+[^()\n;]*/gi, " ")
    .replace(/\(\s*(?:vs\.?|versus|peers?|benchmark|partner(?:ed|ship|ing)?)[^)]*\)/gi, " ");
}

function detectCurrencyFromText(text: string): string | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const cl of parenClauses) {
    if (/\bus\$|\busd\b/i.test(cl)) return "USD";
    if (/\bc\$|\bcad\b/i.test(cl)) return "CAD";
    if (/\ba\$|\baud\b/i.test(cl)) return "AUD";
    if (/\bnz\$|\bnzd\b/i.test(cl)) return "NZD";
    if (/\bmx\$|\bmxn\b/i.test(cl)) return "MXN";
    if (/\br\$|\bbrl\b/i.test(cl)) return "BRL";
    if (/\bs\$|\bsgd\b/i.test(cl)) return "SGD";
    if (/\bhk\$|\bhkd\b/i.test(cl)) return "HKD";
    if (/\beur\b|€/i.test(cl)) return "EUR";
    if (/\bgbp\b|£/i.test(cl)) return "GBP";
    if (/\bchf\b/i.test(cl)) return "CHF";
    if (/\binr\b|₹/i.test(cl)) return "INR";
    if (/\bjpy\b|¥/i.test(cl)) return "JPY";
    if (/\$/.test(cl)) return "USD";
  }
  if (/\bus\$|\busd\b/i.test(s)) return "USD";
  if (/\bc\$|\bcad\b/i.test(s)) return "CAD";
  if (/\ba\$|\baud\b/i.test(s)) return "AUD";
  if (/\bnz\$|\bnzd\b/i.test(s)) return "NZD";
  if (/\bmx\$|\bmxn\b/i.test(s)) return "MXN";
  if (/\br\$|\bbrl\b/i.test(s)) return "BRL";
  if (/\bs\$|\bsgd\b/i.test(s)) return "SGD";
  if (/\bhk\$|\bhkd\b/i.test(s)) return "HKD";
  if (/\beur\b|€/i.test(s)) return "EUR";
  if (/\bgbp\b|£/i.test(s)) return "GBP";
  if (/\bchf\b/i.test(s)) return "CHF";
  if (/\binr\b|₹/i.test(s)) return "INR";
  if (/\bjpy\b|¥/i.test(s)) return "JPY";
  if (/(?:^|[\s(])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d|\/|\)))/i.test(s)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(fmt?: string): string | undefined {
  if (!fmt) return undefined;
  const f = fmt.replace(/"[^"]*"/g, "");
  // RT111-11: Check HK$, NZ$, MX$, R$, S$, A$, C$ BEFORE bare $ -> USD!
  if (/\[\$€|\u20AC/.test(f)) return "EUR";
  if (/\[\$£|\u00A3/.test(f)) return "GBP";
  if (/\[\$¥|\u00A5/.test(f)) return "JPY";
  if (/\[\$₹|\u20B9/.test(f)) return "INR";
  if (/\[\$HK\$|\[\$HKD/i.test(f)) return "HKD";
  if (/\[\$NZ\$|\[\$NZD/i.test(f)) return "NZD";
  if (/\[\$MX\$|\[\$MXN/i.test(f)) return "MXN";
  if (/\[\$R\$|\[\$BRL/i.test(f)) return "BRL";
  if (/\[\$S\$|\[\$SGD/i.test(f)) return "SGD";
  if (/\[\$A\$|\[\$AUD/i.test(f)) return "AUD";
  if (/\[\$C\$|\[\$CAD/i.test(f)) return "CAD";
  if (/\[\$CHF/i.test(f)) return "CHF";
  if (/\[\$\$|\$/.test(f)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.trim();
      if (/\b(?:per\s+(?:req|requisition|test|specimen|assay|sample|donor|liter)|except\s+per)\b/i.test(cl)) continue;
      if (/\b(?:billions?|bn)\b|(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*b\b/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn)\b|(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*m\b/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|'000s?|000s)\b|(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*k\b/i.test(cl)) return 1e3;
    }
  }
  if (/\bin\s+(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:billions?|bn)\b/i.test(s)) return 1e9;
  if (/\bin\s+(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:millions?|mm|mn)\b/i.test(s)) return 1e6;
  if (/\bin\s+(?:us\$|c\$|a\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:thousands?|'000s?|000s)\b/i.test(s)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.trim();
      if (/\b(?:billions?|bn)\b/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn|m\s*(?:reqs?|requisitions?|tests?|specimens?|assays?))\b/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|'000s?|000s|k\s*(?:reqs?|requisitions?|tests?|specimens?|assays?))\b/i.test(cl)) return 1e3;
    }
  }
  if (/\b(?:in\s+)?(?:millions?|mm|mn)\s*(?:of\s+)?(?:requisitions?|tests?|specimens?|assays?|donations?)\b/i.test(s)) return 1e6;
  if (/\b(?:in\s+)?(?:thousands?|000s?)\s*(?:of\s+)?(?:requisitions?|tests?|specimens?|assays?|donations?)\b/i.test(s)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(
  label: string,
  key: FieldKey,
  currentSectionScale: number,
  currentCountScale: number,
): number | undefined {
  if (PCT_KEYS.has(key) || RATIO_KEYS.has(key) || key === "DSO_DAYS") return 1;
  if (UNIT_RATE_KEYS.has(key)) return 1;
  if (COUNT_KEYS.has(key)) {
    const rowCnt = detectCountScaleFromText(label);
    if (rowCnt !== undefined) return rowCnt;
    return currentCountScale !== 1 ? currentCountScale : undefined;
  }
  const rowMoney = detectMoneyScaleFromText(label);
  if (rowMoney !== undefined) return rowMoney;
  return currentSectionScale !== 1 ? currentSectionScale : undefined;
}

function isErrorToken(raw: string): boolean {
  const t = raw.trim().toUpperCase();
  return /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)$/.test(t);
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): { value: number; fromPctString: boolean; hasInlineMult: boolean; ccy?: string } | null {
  let s = raw.trim();
  if (!s || /^[-–—]+$/.test(s) || /^n\/?a$/i.test(s) || isErrorToken(s)) return null;
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  let ccy: string | undefined;
  if (/^US\$/i.test(s)) { ccy = "USD"; s = s.slice(3).trim(); }
  else if (/^C\$/i.test(s)) { ccy = "CAD"; s = s.slice(2).trim(); }
  else if (/^A\$/i.test(s)) { ccy = "AUD"; s = s.slice(2).trim(); }
  else if (/^NZ\$/i.test(s)) { ccy = "NZD"; s = s.slice(3).trim(); }
  else if (/^MX\$/i.test(s)) { ccy = "MXN"; s = s.slice(3).trim(); }
  else if (/^R\$/i.test(s)) { ccy = "BRL"; s = s.slice(2).trim(); }
  else if (/^S\$/i.test(s)) { ccy = "SGD"; s = s.slice(2).trim(); }
  else if (/^HK\$/i.test(s)) { ccy = "HKD"; s = s.slice(3).trim(); }
  else if (s.startsWith("$")) { ccy = "USD"; s = s.slice(1).trim(); }
  else if (s.startsWith("€")) { ccy = "EUR"; s = s.slice(1).trim(); }
  else if (s.startsWith("£")) { ccy = "GBP"; s = s.slice(1).trim(); }
  else if (s.startsWith("¥")) { ccy = "JPY"; s = s.slice(1).trim(); }
  else if (s.startsWith("₹")) { ccy = "INR"; s = s.slice(1).trim(); }
  else if (/^(?:USD|EUR|GBP|CAD|CHF|JPY|AUD|NZD|MXN|BRL|SGD|HKD|INR)\s+/i.test(s)) {
    ccy = s.slice(0, 3).toUpperCase();
    s = s.slice(3).trim();
  }
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) { s = s.slice(1).trim(); }

  let fromPctString = false;
  let hasInlineMult = false;
  let mult = 1;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  } else if (/[x×]$/i.test(s)) {
    s = s.slice(0, -1).trim();
  } else if (/\bdays?$/i.test(s)) {
    s = s.replace(/\bdays?$/i, "").trim();
  } else if (/(?:bn|b)$/i.test(s) && /\d/.test(s)) {
    mult = 1e9;
    hasInlineMult = true;
    s = s.replace(/(?:bn|b)$/i, "").trim();
  } else if (/(?:mm|mn|m)$/i.test(s) && /\d/.test(s)) {
    mult = 1e6;
    hasInlineMult = true;
    s = s.replace(/(?:mm|mn|m)$/i, "").trim();
  } else if (/k$/i.test(s) && /\d/.test(s)) {
    mult = 1e3;
    hasInlineMult = true;
    s = s.replace(/k$/i, "").trim();
  }

  s = s.replace(/\s+/g, "");
  if (!s) return null;
  // RT111-01: Unambiguously recognize 1.234,56 EU thousand+decimal format regardless of isEuLocale!
  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale) {
    if (/^\d+,\d+$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  } else {
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
    else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  }
  if (!/^\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = (neg ? -num : num) * mult;
  return { value: val, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(raw: string): {
  label: string;
  ann: number;
  seq: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  isYtdOrPartial: boolean;
} | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;
  const qm =
    s.match(/^(?:Q([1-4])\s*['’]?(?:FY\s*)?(20\d{2}|\d{2})|(?:FY\s*)?(20\d{2})\s*Q([1-4]))(?:\s*[AEPE])?$/i) ??
    s.match(/^([1-4])Q\s*['’]?(20\d{2}|\d{2})(?:\s*[AEPE])?$/i);
  if (qm) {
    const q = Number(qm[1] ?? qm[4]);
    let yr = Number(qm[2] ?? qm[3]);
    if (yr < 100) yr += 2000;
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: false };
  }
  const hm = s.match(/^(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(20\d{2}|\d{2})$/i) ?? s.match(/^(?:FY\s*)?(20\d{2})\s*H([12])$/i);
  if (hm) {
    const h = Number(hm[1] ?? hm[2]);
    let yr = Number(hm[3] ?? hm[1]);
    if (hm.length === 3 && Number(hm[1]) > 100) yr = Number(hm[1]);
    if (yr < 100) yr += 2000;
    const half = h === 1 || h === 2 ? h : Number(hm[2]);
    return { label: `H${half} ${yr}`, ann: 2, seq: yr * 100 + half * 25, seriesKey: "H", seqStep: yr * 2 + (half - 1), isYtdOrPartial: false };
  }
  const mm = s.match(/^(\d{1,2})M\s*['’]?(20\d{2}|\d{2})$/i);
  if (mm) {
    const m = Number(mm[1]);
    let yr = Number(mm[2]);
    if (yr < 100) yr += 2000;
    if (m >= 1 && m <= 12) {
      return { label: `${m}M ${yr}`, ann: 12 / m, seq: yr * 100 + m * 3, seriesKey: m === 12 ? "FY" : "YTD", seqStep: yr, isYtdOrPartial: m < 12 };
    }
  }
  const ytdm = s.match(/^YTD\s*['’]?(20\d{2}|\d{2})$/i);
  if (ytdm) {
    let yr = Number(ytdm[1]);
    if (yr < 100) yr += 2000;
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 45, seriesKey: "YTD", seqStep: yr, isYtdOrPartial: true };
  }
  const ltmm = s.match(/^(?:LTM|TTM)(?:\s*['’]?(20\d{2}|\d{2}))?$/i);
  if (ltmm) {
    let yr = ltmm[1] ? Number(ltmm[1]) : 2026;
    if (yr < 100) yr += 2000;
    return { label: ltmm[1] ? `LTM ${yr}` : "LTM", ann: 1, seq: yr * 100 + 60, seriesKey: "LTM", seqStep: yr, isYtdOrPartial: false };
  }
  const fym =
    s.match(/^(?:FY|CY)\s*['’]?(20\d{2}|\d{2})(?:\s*[AEPE])?$/i) ??
    s.match(/^(?:Year\s+Ended\s+(?:Dec(?:ember)?\.?\s+31,?\s+)?)?(20\d{2})(?:\s*[AEPE])?$/i);
  if (fym) {
    let yr = Number(fym[1]);
    if (yr < 100) yr += 2000;
    return { label: `FY ${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isDiagSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyDiagRow(label: string): RowClass | null {
  const low = label.toLowerCase().trim();
  if (!low) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|c\$|a\$|cad|chf|eur|gbp|usd|inr|jpy|\$|€|£|¥|₹)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|c\$|a\$|cad|chf|eur|gbp|usd|inr|jpy|\$|€|£|¥|₹)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|cad|chf|inr|jpy|amount|value)\b/i.test(
      low,
    );

  // 1. Requisitions, Diagnostic Tests/Assays & Unit Economics (RT111-08: real-world 10-K/20-F labels)
  if (/\b(?:revenues?|net\s+revenues?|asp|average\s+reimbursement)\s+per\s+(?:requisition|req)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_REQ", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:revenues?|net\s+revenues?|asp|average\s+reimbursement)\s+per\s+(?:test|assay|specimen|screen|panel|donation|liter)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_TEST", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:tests?|specimens?|assays?)\s+per\s+(?:requisition|req)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "TESTS_PER_REQ", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:(?:clinical|diagnostic|total|patient)\s+)?(?:requisitions?(?:\s+volume)?|req\s+volume|accession\s+volume|accessions?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:per\s+req|revenue|change|growth|yoy)\b/i.test(low)) {
    return { key: "REQ_VOL", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:(?:diagnostic|clinical|molecular|oncology|genomic|cologuard|signatera|total)\s+)?(?:test(?:ing)?\s+volumes?|tests?\s+(?:performed|completed|reported)|assays?\s+(?:performed|completed)|specimens?\s+processed|plasma\s+(?:donations?|collections?))\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:per\s+(?:test|req)|revenue|change|growth|yoy)\b/i.test(low)) {
    return { key: "TEST_VOL", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }

  // 2. ASC 606 Gross-to-Net Contractual Allowances & Net Realization %
  if (/\b(?:net\s+realization(?:\s+rate|\s*%)?|collection\s+realization(?:\s*%)?)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "NET_REALIZATION_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:gross\s+(?:billed\s+)?(?:patient\s+)?charges?|gross\s+diagnostic\s+billings?)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "GROSS_CHARGES", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:contractual\s+allowances?|implicit\s+price\s+concessions?|payor\s+contractual\s+adjustments?|third-?party\s+payor\s+allowances?)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "CONTRACTUAL_ALLOW", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }

  // 3. Payor Mix % (RT111-06: additive Medicare + Medicaid leaf rows vs combined prio-5 + prefix "Payor Mix - ...")
  if ((/\b(?:commercial|managed\s+care|health\s+plan)\s+(?:payor\s+)?(?:%|\b(?:mix|share)\b)/i.test(low) || /\bpayor\s+mix\s*[-–:]\s*(?:commercial|managed\s+care|health\s+plan)\b/i.test(low)) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "PAYOR_COMM_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if ((/\b(?:medicare(?:\s*(?:&|and|\/)\s*medicaid)?|medicaid|government\s+payors?)\s+(?:%|\b(?:mix|share)\b)/i.test(low) || /\bpayor\s+mix\s*[-–:]\s*(?:medicare(?:\s*(?:&|and|\/)\s*medicaid)?|medicaid|government(?:\s+payors?)?)\b/i.test(low)) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    const isCombinedGov = (/\bmedicare\b/i.test(low) && /\bmedicaid\b/i.test(low)) || /\bgovernment\b/i.test(low);
    return { key: "PAYOR_GOV_PCT", priority: isCombinedGov ? 5 : 4, additive: !isCombinedGov, isStrongSignal: true, isDiagSpecific: true };
  }
  if ((/\b(?:client|hospital|physician|patient(?:\s+self-?pay)?|self-?pay|other\s+payors?)\s+(?:payor\s+)?(?:%|\b(?:mix|share)\b)/i.test(low) || /\bpayor\s+mix\s*[-–:]\s*(?:client|hospital|physician|patient|self-?pay|other)\b/i.test(low)) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "PAYOR_CLIENT_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }

  // 4. Patient Service Centers (PSCs) / Plasma Collection Centers Rollforward
  if (/\b(?:net\s+(?:psc|center|collection\s+center)\s+growth)\b/i.test(low) && !/\b(?:change|bps)\b/i.test(low)) {
    return { key: "NET_PSC_GROWTH_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (
    (/\b(?:patient\s+service\s+centers?(?:\s+locations?)?|\bpscs?\b|plasma\s+(?:collection\s+)?centers?|blood\s+collection\s+centers?|draw\s+sites?|clinical\s+lab\s+centers?)\b/i.test(low)) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|capex|cost|expense|growth|change|yoy|net\s+(?:psc|center)\s+additions?)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_PSC", priority: 5, isStrongSignal: true, isDiagSpecific: true };
    if (/\b(?:opened|openings?|added|additions?|acquired|new\s+(?:pscs?|centers?))\b/i.test(low)) return { key: "PSC_ADDED", priority: /\bgross\b/i.test(low) ? 5 : 4, isStrongSignal: true, isDiagSpecific: true };
    if (/\b(?:closed|closures?|divested|exits?|retired)\b/i.test(low)) return { key: "PSC_CLOSED", priority: 5, isStrongSignal: true, isDiagSpecific: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_PSC", priority: 5, isStrongSignal: true, isDiagSpecific: true };
    return { key: "END_PSC", priority: 4, isStrongSignal: true, isDiagSpecific: true };
  }

  // 5. Revenue Mix, Esoteric Mix %, Cost of Services, Lab Labor Ratio, R&D Intensity
  if (/\b(?:esoteric|molecular|genomic|oncology|specialty\s+testing)\s+(?:revenue\s+)?(?:%|\b(?:mix|share)\b)/i.test(low) && !/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)) {
    return { key: "ESOTERIC_MIX_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:lab(?:oratory)?\s+labor|phlebotomy|technician\s+labor)\s+(?:cost\s+ratio|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "LAB_LABOR_RATIO_PCT", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:lab(?:oratory)?\s+labor|phlebotomy\s+labor|clinical\s+labor)\s+(?:expense|costs?)\b/i.test(low) && !/%|\b(?:ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "LAB_LABOR_EXP", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (/\b(?:cost\s+of\s+(?:services|diagnostic\s+services|revenues?|sales|testing|lab\s+operations)|lab(?:oratory)?\s+operating\s+costs?|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    const isParentCost = /\b(?:total\s+|cost\s+of\s+(?:services|revenues?|sales)|\bcogs\b)\b/i.test(low);
    return { key: "COST_OF_SERVICES", priority: isParentCost ? 5 : 4, additive: !isParentCost };
  }
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development|assay\s+development)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RD_INTENSITY_PCT", priority: 5 };
  }
  // RT111-04: Exclude R&D Tax Credits/Rebates/Grants/Capitalized from RD_EXP!
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development|assay\s+development)(?:\s+(?:expense|costs?))?\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy|tax\s+credits?|credits?|rebates?|grants?|amortization|capitalized|receivable|payable|accrued)\b/i.test(low)) {
    return { key: "RD_EXP", priority: /\b(?:expense|costs?)\b/i.test(low) ? 5 : 4 };
  }

  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|per\s+(?:req|requisition|test|assay|specimen|donor|liter)|cost\s+of|gross\s+(?:billed|patient)\s+charges?)\b/i;
  // RT111-03 & RT111-05: Dedicated NET_PATIENT_REV for "Net Patient Service Revenue" & "Diagnostic Information Services Revenue" so it never collides with consolidated TOTAL_REV or double-counts Routine+Esoteric!
  if (/\b(?:net\s+patient\s+service\s+revenues?|diagnostic\s+information\s+services\s+revenues?)\b/i.test(low) && !revExcl.test(low)) {
    return { key: "NET_PATIENT_REV", priority: 5, isStrongSignal: true, isDiagSpecific: true };
  }
  if (
    (/\b(?:total\s+(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?revenues?|net\s+revenues?)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+revenues?)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:routine|esoteric|molecular|genomic|oncology|screening|biopharma|pathology|diagnostic\s+testing\s+segment|diagnostics\s+laboratories|clinical\s+diagnostics)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesRoutine = /\b(?:routine\s+(?:clinical\s+|lab\s+|diagnostic\s+)?(?:testing\s+)?revenues?|core\s+(?:clinical\s+|diagnostic\s+)?testing\s+revenues?|diagnostics?\s+laboratories\s+revenues?|clinical\s+diagnostics?\s+revenues?|plasma\s+collection\s+revenues?|screening\s+revenues?)\b/i.test(low);
  const matchesEsoteric = /\b(?:esoteric\s+(?:testing\s+)?revenues?|molecular\s+(?:diagnostics?\s+|oncology\s+)?revenues?|genomic\s+(?:testing\s+)?revenues?|precision\s+oncology\s+revenues?|anatomic\s+pathology\s+revenues?|specialty\s+testing\s+revenues?)\b/i.test(low);
  const matchesOther = /\b(?:other\s+(?:diagnostic|clinical|lab|healthcare)?\s*revenues?|biopharma\s+(?:(?:laboratory\s+)?services|(?:&|and)\s*data)\s+revenues?|clinical\s+trials?\s+testing\s+revenues?|risk\s+assessment\s+revenues?)\b/i.test(low);
  const hitCnt = (matchesRoutine ? 1 : 0) + (matchesEsoteric ? 1 : 0) + (matchesOther ? 1 : 0);
  if (hitCnt === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isDiagRev = /\b(?:routine|esoteric|molecular|genomic|oncology|pathology|diagnostic|diagnostics|plasma|screening|biopharma)\b/i.test(low);
    const isParentOther = isTotalSub || /^\s*other\s+(?:diagnostic|clinical|lab|healthcare)?\s*revenues?\s*(?:\([^)]*\))?$/i.test(low);
    if (matchesRoutine) return { key: "ROUTINE_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: isDiagRev, isDiagSpecific: isDiagRev };
    if (matchesEsoteric) return { key: "ESOTERIC_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: isDiagRev, isDiagSpecific: isDiagRev };
    if (matchesOther) return { key: "OTHER_REV", priority: isParentOther ? 5 : 4, additive: !isParentOther, isStrongSignal: /\bbiopharma\b/i.test(low) };
  }

  // 6. Gross Profit, Operating Income, D&A, Adj. EBITDA, DSO / AR, CapEx, FCF, Leverage
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "GROSS_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 5 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|stock-?based\s+comp(?:ensation)?\s*(?:&|and)\s*other|restructuring\s*(?:&|and)\s*integration)\b/i.test(low) && !/%/.test(low)) {
    const isTotalAdj = /\b(?:total\s+|ebitda\s+adj(?:ustments?)?)\b/i.test(low);
    return { key: "EBITDA_ADJ", priority: isTotalAdj ? 5 : 4, additive: !isTotalAdj };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|coverage|conversion|adjustments?|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:operating\s+(?:income|profit|earnings?)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|expenses?|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|amortization(?:\s+of\s+intangibles?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy|accumulated)\b/i.test(low)) {
    const isCombinedDa = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombinedDa ? 5 : 4, additive: !isCombinedDa };
  }
  if (/\b(?:days\s+sales\s+outstanding|\bdso\b(?:\s*\(?days\)?)?)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "DSO_DAYS", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:(?:patient\s+(?:&|and)\s+client\s+|net\s+)?accounts\s+receivable)\b/i.test(low) && !/%|\b(?:change\s+in|days|turnover|allowance)\b/i.test(low)) {
    return { key: "ACCOUNTS_REC", priority: 5 };
  }
  if (/\b(?:capex|capital\s+expenditure)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:lab(?:oratory)?\s+equipment|automation|sequencer|diagnostic\s+equipment)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "EQUIP_CAPEX", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:facility|psc|center|it|infrastructure|maintenance)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "FACILITY_CAPEX", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:equipment|automation|facility|psc|center|it|maintenance|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy|unlevered)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:interest\s+coverage(?:\s+ratio)?|ebitda\s*\/\s*(?:cash\s+)?interest)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "INT_COV", priority: 5 };
  }
  if (/\b(?:(?:cash\s+)?interest\s+expense|net\s+interest\s+expense)\b/i.test(low) && !/%|\/|\b(?:coverage|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "INT_EXP", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 5 };
  }
  if (/\b(?:unrestricted\s+cash|cash\s+(?:and|&)\s+cash\s+equivalents?|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low) && !/\brestricted\b/i.test(low.replace(/\bunrestricted\b/gi, ""))) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_DIAG_ISSUER_OR_TERM_RE =
  /\b(?:quest\s+diagnostics|labcorp\b|laboratory\s+corp(?:oration)?\s+of\s+america|sonic\s+healthcare|synlab\b|bio-?reference\s+health|eurofins\s+(?:scientific|clinical)|dr\.?\s+lal\s+pathlabs|metropolis\s+healthcare|kingmed\s+diagnostics|exact\s+sciences|cologuard\b|guardant\s+health|natera\b|signatera\b|myriad\s+genetics|neogenomics\b|fulgent\s+genetics|veracyte\b|castle\s+biosciences|adaptive\s+biotech(?:nologies)?|tempus\s+ai|grifols\b|csl\s+(?:plasma|behring)|biolife\s+plasma|octapharma\s+plasma|haemonetics\b|clinical\s+diagnostics|reference\s+lab(?:orator(?:y|ies))?|patient\s+service\s+centers?|esoteric\s+testing|molecular\s+oncology|anatomic\s+pathology|plasma\s+collection|requisition\s+volume|revenue\s+per\s+requisition)\b/i;

const EXPLICIT_DIAG_ISSUER_ONLY_RE =
  /\b(?:quest\s+diagnostics|labcorp\b|laboratory\s+corp(?:oration)?\s+of\s+america|sonic\s+healthcare|synlab\b|bio-?reference\s+health|eurofins\s+(?:scientific|clinical)|dr\.?\s+lal\s+pathlabs|metropolis\s+healthcare|kingmed\s+diagnostics|exact\s+sciences|guardant\s+health|natera\b|myriad\s+genetics|neogenomics\b|fulgent\s+genetics|veracyte\b|castle\s+biosciences|adaptive\s+biotech(?:nologies)?|tempus\s+ai|grifols\b|csl\s+(?:plasma|behring)|biolife\s+plasma|octapharma\s+plasma|haemonetics\b)\b/i;

function detectDiagSubsector(bannerText: string, corpus: string): DiagSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[DiagSubsector, number]> = [
    ["PLASMA_BLOOD_COLLECTION", scoreFor(/\b(?:grifols\b|csl\s+(?:plasma|behring)|biolife|octapharma|haemonetics|plasma\s+(?:collection|donations?)|blood\s+collection)\b/i)],
    ["MOLECULAR_ONCOLOGY_DIAG", scoreFor(/\b(?:exact\s+sciences|cologuard|guardant\s+health|natera|signatera|myriad\s+genetics|neogenomics|fulgent|veracyte|castle\s+biosciences|adaptive\s+biotech(?:nologies)?|immuneseq|tempus\s+ai|molecular\s+oncology|precision\s+oncology|genomic|liquid\s+biopsy)\b/i)],
    ["REFERENCE_CLINICAL_LABS", scoreFor(/\b(?:quest\s+diagnostics|labcorp|laboratory\s+corp|sonic\s+healthcare|synlab|bio-?reference|eurofins\b|lal\s+pathlabs|metropolis\s+healthcare|kingmed\s+diagnostics|patient\s+service\s+centers?|requisitions?|reference\s+lab|phlebotomy|clinical\s+diagnostics)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_CLINICAL_DIAGNOSTICS";
}

function isNonDiagSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const stripPartnerClause = (s: string) =>
    stripPeerBenchmarkText(s)
      .replace(/\([^)]*(?:partner(?:ed|ship|ing)?|referral|with\s+(?:quest|labcorp|natera|exact\s+sciences|guardant))[^)]*\)/gi, " ")
      .replace(/\bpartner(?:ed|ship|ing)?\s+(?:with|w\/)\s+[^;,\n(]*/gi, " ")
      .toLowerCase();
  const cleanBanner = stripPartnerClause(bannerText);
  const cleanTitle = stripPartnerClause(titleText || bannerText);
  const cleanCorpus = stripPartnerClause(corpus);
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.replace(/^(?:company|issuer|entity|target)\s*:\s*/i, "").split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_DIAG_HARD_PATTERNS = [
    // Hospitals/Health Systems, Managed Care/Health Insurers, Pharma/Biotech, MedTech Surgical/Instrument OEMs, Veterinary Labs (RT111-07)
    /\b(?:\bhca\b|hca\s+healthcare|tenet\s+healthcare|universal\s+health|community\s+health\s+systems|unitedhealth\b|elevance\b|cvs\s+health|cigna\b|humana\b|centene\b|molina\b|pfizer\b|merck\b|eli\s+lilly|abbvie\b|johnson\s*(?:&|and)\s*johnson|medtronic\b|intuitive\s+surgical|boston\s+scientific|stryker\b|hologic\b|bio-?rad\b|roche\s+diagnostics|abbott\s+diagnostics|becton\s+dickinson|qiagen\b|siemens\s+healthineers|idexx\b|zoetis\b|veterinary|animal\s+health|medical\s+loss\s+ratio|\bmlr\b|inpatient\s+admissions?|licensed\s+beds?)\b/i,
    // Industrial TIC Labs (Pillar 85), Life Sciences CROs/Tools (Pillar 66)
    /\b(?:sgs\s+s\.?a\.?|bureau\s+veritas|intertek\b|dekra\b|tuv\s+sud|iqvia\b|icon\s+plc|charles\s+river|medpace\b|thermo\s+fisher|danaher\b|agilent\b|waters\s+corp|illumina\b|accredited\s+labs?|environmental\s+testing)\b/i,
    // Railcars, Hotels/Cruises, Cyber, Space, Banks, REITs
    /\b(?:gatx\b|triton\s+international|dp\s+world|marriott\b|royal\s+caribbean|crowdstrike\b|datadog\b|iridium\b|jpmorgan\b|cet1\b|naic\s+rbc|revpar\b|teu\s+throughput)\b/i,
  ];
  const PRIMARY_NON_DIAG_RE =
    /\b(?:\bhca\b|tenet|universal\s+health|unitedhealth|elevance|cvs\s+health|cigna|humana|pfizer|merck|eli\s+lilly|abbvie|medtronic|intuitive\s+surgical|boston\s+scientific|stryker|hologic|bio-?rad|roche\s+diagnostics|abbott\s+diagnostics|becton\s+dickinson|qiagen|siemens\s+healthineers|idexx|zoetis|sgs\s+s\.?a\.?|bureau\s+veritas|intertek|iqvia|icon\s+plc|charles\s+river|medpace|thermo\s+fisher|danaher|agilent|illumina|gatx|triton|dp\s+world|marriott|royal\s+caribbean|crowdstrike|datadog|jpmorgan)\b/i;

  const hasPrimaryDiagIssuer = EXPLICIT_DIAG_ISSUER_ONLY_RE.test(entityPrefix);
  const hasDiagIssuer = EXPLICIT_DIAG_ISSUER_ONLY_RE.test(cleanBanner);
  const hasDiagTerm = EXPLICIT_DIAG_ISSUER_OR_TERM_RE.test(cleanBanner);

  if (PRIMARY_NON_DIAG_RE.test(entityPrefix) && !hasPrimaryDiagIssuer) return true;
  if (NON_DIAG_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasPrimaryDiagIssuer) return true;
  if (hasDiagIssuer || hasDiagTerm) return false;
  return NON_DIAG_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
  rowIsDecimalScale = false,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (!rowHasUnambiguousScale && expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (rowIsDecimalScale && Math.abs(entry.value) > 0 && Math.abs(entry.value) <= 1.2) return entry.value * 100;
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) > 0 && Math.abs(entry.value) < 1.0) return entry.value * 100;
  return entry.value;
}

function buildRowPctMaps(periods: ParsedSheetTable["periods"]): {
  pointsMap: Map<number, boolean>;
  decimalMap: Map<number, boolean>;
} {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const pointsMap = new Map<number, boolean>();
  const decimalMap = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    const rawNums = list.filter((e) => !e.isPercentFmt && !e.fromPctString);
    pointsMap.set(rIdx, rawNums.some((e) => Math.abs(e.value) > 1.2));
    const hasSubOne = rawNums.some((e) => Math.abs(e.value) > 0 && Math.abs(e.value) < 1.0);
    const allInDecRange = rawNums.length > 0 && rawNums.every((e) => Math.abs(e.value) <= 1.2);
    decimalMap.set(rIdx, hasSubOne && allInDecRange);
  }
  return { pointsMap, decimalMap };
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<
      number,
      Map<number, { raw: string; num?: number; isPercentFmt: boolean; ccy?: string; addr: string; err: boolean }>
    >();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      if (row > maxRow) maxRow = row;
      if (col > maxCol) maxCol = col;
      const rawVal = cell.evaluatedValue ?? cell.cachedValue;
      const raw = rawVal === null || rawVal === undefined ? "" : String(rawVal);
      if (raw) {
        allTexts.push(raw);
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(raw.trim()) || /^\d+,\d{2}$/.test(raw.trim())) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(raw.trim()) || /^\d+\.\d{2}$/.test(raw.trim())) usHits++;
      }
      const isPercentFmt = Boolean(cell.isPercentFmt) || Boolean(cell.numFmt && /%/.test(cell.numFmt.replace(/"[^"]*"/g, "")));
      const fmtCcy = detectCurrencyFromNumFmt(cell.numFmt);
      const err =
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof rawVal === "number" && !Number.isFinite(rawVal)) ||
        (typeof rawVal === "string" && isErrorToken(rawVal));
      const num = typeof rawVal === "number" && Number.isFinite(rawVal) ? rawVal : undefined;
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, { raw, num, isPercentFmt, ccy: fmtCcy, addr, err });
    }
    if (maxRow === 0 || maxCol === 0) continue;

    const isEuLocale = euHits > usHits && (euHits >= 2 || usHits === 0);
    const bannerLines: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(maxRow, 8); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const rowStr = [...rowMap.values()].map((c) => c.raw).filter(Boolean).join(" ");
      if (rowStr) bannerLines.push(rowStr);
    }
    const bannerText = bannerLines.join("\n");
    const corpus = allTexts.join("\n");
    const titleRowStr = [...(grid.get(1)?.values() ?? [])].map((c) => c.raw).filter(Boolean).join(" ");
    if (isNonDiagSheet(bannerText, corpus, titleRowStr)) continue;

    let periodRow = -1;
    let periodBuckets: Array<{
      col: number;
      period: string;
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      isYtdOrPartial: boolean;
      fields: Map<FieldKey, RawCellEntry>;
      formulaErrors: Array<{ label: string; raw: string; ref: DiagAuditRef }>;
    }> = [];

    for (let r = 1; r <= Math.min(maxRow, 12); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodBuckets = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) {
          found.push({
            col: c,
            period: p.label,
            ann: p.ann,
            seq: p.seq,
            seriesKey: p.seriesKey,
            seqStep: p.seqStep,
            isYtdOrPartial: p.isYtdOrPartial,
            fields: new Map(),
            formulaErrors: [],
          });
        }
      }
      if (found.length > periodBuckets.length) {
        const deduped: typeof periodBuckets = [];
        const seen = new Set<string>();
        for (const item of found) {
          if (seen.has(item.period)) continue;
          seen.add(item.period);
          deduped.push(item);
        }
        periodBuckets = deduped;
        periodRow = r;
      }
    }
    if (periodBuckets.length === 0) continue;

    const preHeaderLines: string[] = [sheet.name];
    for (let r = 1; r < periodRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const rowStr = [...rowMap.values()].map((c) => c.raw).filter(Boolean).join(" ");
      if (rowStr) preHeaderLines.push(rowStr);
    }
    const preHeaderBanner = preHeaderLines.join("\n");
    const hasMoneyBannerCtx =
      Boolean(detectCurrencyFromText(preHeaderBanner)) ||
      /\b(?:revenues?|sales|charges?|income|ebitda|capex|debt|financial|results)\b/i.test(preHeaderBanner);
    const isCountOnlyBanner = /\b(?:requisitions?|tests?|specimens?|assays?|pscs?|centers?|donations?)\b/i.test(preHeaderBanner) && !hasMoneyBannerCtx;
    const sheetScale = isCountOnlyBanner ? 1 : (detectMoneyScaleFromText(preHeaderBanner) ?? 1);
    const sheetCountInit = isCountOnlyBanner ? (detectCountScaleFromText(preHeaderBanner) ?? 1) : 1;
    const sheetCurrency = (
      overrideCurrency ||
      detectCurrencyFromText(preHeaderBanner) ||
      detectCurrencyFromText(bannerText) ||
      [...grid.values()].flatMap((m) => [...m.values()]).find((c) => c.ccy)?.ccy ||
      detectCurrencyFromText(corpus) ||
      "USD"
    ).toUpperCase();

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let diagSpecificSignals = 0;

    for (let r = periodRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = periodBuckets[0]!.col > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && c2?.raw && !parseNumericToken(c2.raw, isEuLocale)) label = `${c1.raw} ${c2.raw}`.trim();
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isCntHeader =
          /\b(?:requisitions?|tests?|testing|specimens?|assays?|pscs?|centers?|donations?|volumes?|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(label) &&
          !detectCurrencyFromText(label);
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (
            label.length <= 48 &&
            !/^\s*note\b/i.test(label) &&
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|capex|debt|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifyDiagRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isDiagSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isDiagSpecific) diagSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: DiagAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_DIAG_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_DIAG_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (!hasExplicitIssuer && !hasExplicitTitle && diagSpecificSignals < 2) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    // RT111-18: When no banner currency is specified, prefer TOTAL_REV currency (or majority monetary currency) over corpus fallback!
    const bannerOnlyCcy = overrideCurrency || detectCurrencyFromText(preHeaderBanner) || detectCurrencyFromText(bannerText);
    let resolvedCcy = bannerOnlyCcy;
    if (!resolvedCcy) {
      for (const pb of periods) {
        const revCcy = pb.fields.get("TOTAL_REV")?.ccy ?? pb.fields.get("NET_PATIENT_REV")?.ccy;
        if (revCcy) { resolvedCcy = revCcy; break; }
      }
    }
    const finalCurrency = (resolvedCcy || sheetCurrency || "USD").toUpperCase();
    const { pointsMap, decimalMap } = buildRowPctMaps(periods);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: finalCurrency,
      moneyScale: sheetScale,
      subsector: detectDiagSubsector(bannerText, corpus),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const titleText = bannerParts.join("\n");
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${titleText}`.trim();
  const fullText = allParts.join("\n");
  const cleanBanner = stripPeerBenchmarkText(bannerText);
  const cleanFull = stripPeerBenchmarkText(fullText);
  if (!fullText || isNonDiagSheet(bannerText, fullText, titleText)) return [];
  const hasBannerDiag = EXPLICIT_DIAG_ISSUER_OR_TERM_RE.test(cleanBanner);
  if (!hasBannerDiag && !EXPLICIT_DIAG_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|sales|charges?|income|ebitda|capex|debt|financial)\b/i.test(tb);
    const isCntOnly = /\b(?:requisitions?|tests?|specimens?|assays?|pscs?|centers?)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) { moneyScale = sc; break; }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, ParsedSheetTable["periods"][number]>();
  let strongSignals = 0;
  let diagSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|sales|charges?|income|ebitda|capex|debt|financial)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:requisitions?|tests?|specimens?|assays?|pscs?|centers?)\b/i.test(tblBanner) && !hasTblMoneyCtx;
    const tblScale = isCountOnlyTbl ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblCountInit = isCountOnlyTbl ? (detectCountScaleFromText(tblBanner) ?? 1) : 1;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentCountScale = tblCountInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const hasAnyNumericCell = row.cells.some(
        (c) => c.rawText && (parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") !== null || isErrorToken(c.rawText)),
      );
      if (!hasAnyNumericCell) {
        const isCntHeader =
          /\b(?:requisitions?|tests?|testing|specimens?|assays?|pscs?|centers?|donations?|volumes?|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(row.label) &&
          !detectCurrencyFromText(row.label);
        if (isCntHeader) currentCountScale = detectCountScaleFromText(row.label) ?? 1;
        else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) { currentSectionScale = secScale; currentCountScale = 1; }
          else if (row.label.length <= 48 && !/^\s*note\b/i.test(row.label) && /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|financial\s+summary)\b/i.test(row.label)) {
            currentSectionScale = tblScale;
            currentCountScale = tblCountInit;
          }
        }
        continue;
      }

      const cls = classifyDiagRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isDiagSpecific) diagSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols.map((dc) => ({ dc, cellIdx: dc.idx - headerOffset })).filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const ref: DiagAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, {
            period: dc.period,
            ann: dc.ann,
            seq: dc.seq,
            seriesKey: dc.seriesKey,
            seqStep: dc.seqStep,
            isYtdOrPartial: dc.isYtdOrPartial,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        let val = parsed.value;
        if (cls.negateIfPositive && val > 0) val = -val;
        const ccy = parsed.ccy || detectCurrencyFromText(row.label) || tblCcy;
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: parsed.hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cell.rawText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  const maxMatchedPdf = Math.max(0, ...periods.map((p) => p.fields.size));
  if (periods.length === 0 || (strongSignals < 2 && !(hasBannerDiag && maxMatchedPdf >= 2)) || (!hasBannerDiag && diagSpecificSignals < 2)) return [];

  const { pointsMap, decimalMap } = buildRowPctMaps(periods);
  return [
    {
      sheetName: pdfDoc.fileName || "PDF Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectDiagSubsector(bannerText, fullText),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
      periods,
    },
  ];
}

export function runClinicalDiagnosticsLabsAudit(
  input: DiagAuditInput,
  options: DiagAuditOptions = {},
): DiagAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "clinical_diagnostics_labs.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const safeMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const tables = input.xlsxModel
    ? parseXlsxSheets(input.xlsxModel, options.currency)
    : input.pdfDoc
      ? parsePdfFallback(input.pdfDoc, options.currency)
      : [];

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (options.currency || "USD").toUpperCase(),
        subsector: "GENERAL_CLINICAL_DIAGNOSTICS",
        subsectorLabel: formatDiagSubsectorLabel("GENERAL_CLINICAL_DIAGNOSTICS"),
      },
      schedule: [],
      checks: [],
      warnings: ["No Clinical Diagnostics, Reference Lab, Molecular Oncology or Plasma Collection schedule detected."],
    };
  }

  const checks: DiagAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: DiagPeriodSchedule[] = [];
  let checkSeq = 1;

  const moneyTol = (scale: number, mag: number) =>
    safeMat === 0 ? Math.max(1e-6, Math.abs(mag) * 1e-9) : Math.max(safeMat ?? 0, scale * 0.6, Math.abs(mag) * 0.002, 1.0);
  const pctTol = () => (safeMat === 0 ? 1e-4 : 0.25);
  const ratioTol = () => (safeMat === 0 ? 1e-4 : 0.04);
  const cntTol = (mag: number) => (safeMat === 0 ? 1e-6 : Math.max(1.0, Math.abs(mag) * 0.002));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sub = tbl.subsector;
    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const carryList: Array<{ period: string; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; begPsc?: number; endPsc?: number; begRef?: DiagAuditRef; endRef?: DiagAuditRef }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const pushCheck = (c: Omit<DiagAuditCheck, "id" | "currency">) => {
        checks.push({ id: `DIAG-${checkSeq++}`, currency: ccy, ...c });
      };
      const refsOf = (...keys: FieldKey[]): DiagAuditRef[] => {
        const out: DiagAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (!e) continue;
          if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
          else out.push(e.ref);
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? (UNIT_RATE_KEYS.has(k) ? 1 : tbl.moneyScale));
        return e.value * sc;
      };
      const getC = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? 1);
        return e.value * sc;
      };
      const getRaw = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getP = (k: FieldKey, exp?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const usesPts = tbl.rowPctUsesPoints.get(e.rowIndex) ?? false;
        const isDecScale = tbl.rowDecimalPctMap.get(e.rowIndex) ?? false;
        return normalizePct(e, usesPts, exp, e.isPercentFmt || e.fromPctString, isDecScale);
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "DIAG_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula / Currency Error in ${fe.label}`,
          detail: `Cell ${fe.ref.address} (${fe.label}) returned error ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const periodMoneyCcys = new Map<string, DiagAuditRef>();
      for (const [fk, entry] of f.entries()) {
        if (!NON_MONEY_KEYS.has(fk) || UNIT_RATE_KEYS.has(fk)) {
          const ec = entry.ccy?.toUpperCase();
          if (ec && !periodMoneyCcys.has(ec)) periodMoneyCcys.set(ec, entry.ref);
        }
      }
      if (periodMoneyCcys.size > 1) {
        const ccyList = [...periodMoneyCcys.keys()].sort();
        pushCheck({
          kind: "DIAG_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Mixed Currencies Detected (${ccyList.join(" / ")})`,
          detail: `Period ${pb.period} mixes conflicting explicit currencies (${ccyList.join(", ")}) across monetary/rate lines (MIXED_CCY(${ccyList.join("+")})).`,
          refs: [...periodMoneyCcys.values()],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent DSO & Net Leverage proofs.`);
      }

      const routineCoreRev = getM("ROUTINE_REV");
      const esotericMolecularRev = getM("ESOTERIC_REV");
      const otherLabRev = getM("OTHER_REV");
      const netPatientRev = getM("NET_PATIENT_REV");
      const totalRevenue = getM("TOTAL_REV") ?? netPatientRev;

      const grossBilledCharges = getM("GROSS_CHARGES");
      const contractualAllowances = getM("CONTRACTUAL_ALLOW");

      const requisitionVolume = getC("REQ_VOL");
      const revPerRequisition = getM("REV_PER_REQ");
      const testVolume = getC("TEST_VOL");
      const revPerTest = getM("REV_PER_TEST");
      const testsPerRequisition = getRaw("TESTS_PER_REQ");

      const begPscCenters = getC("BEG_PSC");
      const pscAdded = getC("PSC_ADDED");
      const pscClosed = getC("PSC_CLOSED");
      const endPscCenters = getC("END_PSC");

      const costOfServices = getM("COST_OF_SERVICES");
      const labLaborExpense = getM("LAB_LABOR_EXP");
      const grossProfit = getM("GROSS_PROFIT");
      const rdExpense = getM("RD_EXP");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdj = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const accountsReceivable = getM("ACCOUNTS_REC");
      const dsoDays = getC("DSO_DAYS");

      const labEquipCapex = getM("EQUIP_CAPEX");
      const facilityItCapex = getM("FACILITY_CAPEX");
      const totalCapex = getM("TOTAL_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");

      const interestExpense = getM("INT_EXP");
      const interestCoverage = getRaw("INT_COV");
      const totalDebt = getM("TOTAL_DEBT");
      const unrestrictedCash = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, DiagAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Net Revenue", totalRevenue, "MONEY"],
        ["ROUTINE_REV", "Routine / Core Testing Revenue", routineCoreRev, "MONEY"],
        ["ESOTERIC_REV", "Esoteric / Molecular Revenue", esotericMolecularRev, "MONEY"],
        ["GROSS_CHARGES", "Gross Billed Charges", grossBilledCharges, "MONEY"],
        ["REQ_VOL", "Requisition Volume", requisitionVolume, "COUNT"],
        ["REV_PER_REQ", "Revenue per Requisition", revPerRequisition, "RATE"],
        ["TEST_VOL", "Test / Assay Volume", testVolume, "COUNT"],
        ["REV_PER_TEST", "Revenue per Test", revPerTest, "RATE"],
        ["TESTS_PER_REQ", "Tests per Requisition", testsPerRequisition, "RATIO"],
        ["BEG_PSC", "Beginning PSCs / Centers", begPscCenters, "COUNT"],
        ["PSC_ADDED", "Centers Opened / Acquired", pscAdded, "COUNT"],
        ["END_PSC", "Ending PSCs / Centers", endPscCenters, "COUNT"],
        ["ACCOUNTS_REC", "Accounts Receivable", accountsReceivable, "MONEY"],
        ["DSO_DAYS", "Days Sales Outstanding (DSO)", dsoDays, "COUNT"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Unrestricted Cash", unrestrictedCash, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "DIAG_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }

      // Disambiguate percentages
      const expEsoMix = esotericMolecularRev !== undefined && totalRevenue && totalRevenue > 0 ? (esotericMolecularRev / totalRevenue) * 100 : undefined;
      const esotericMixPct = getP("ESOTERIC_MIX_PCT", expEsoMix);
      const expNetReal = (netPatientRev ?? totalRevenue) !== undefined && grossBilledCharges && grossBilledCharges > 0 ? ((netPatientRev ?? totalRevenue)! / grossBilledCharges) * 100 : undefined;
      const netRealizationPct = getP("NET_REALIZATION_PCT", expNetReal);
      const commercialPayorPct = getP("PAYOR_COMM_PCT");
      const govPayorPct = getP("PAYOR_GOV_PCT");
      const clientPatientPayorPct = getP("PAYOR_CLIENT_PCT");
      const expNetPscGrowth =
        pb.ann === 1 && begPscCenters && begPscCenters > 0 && endPscCenters !== undefined
          ? ((endPscCenters - begPscCenters) / begPscCenters) * 100
          : undefined;
      const netPscGrowthPct = getP("NET_PSC_GROWTH_PCT", expNetPscGrowth);
      const expLaborRatio = labLaborExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(labLaborExpense) / totalRevenue) * 100 : undefined;
      const labLaborRatioPct = getP("LAB_LABOR_RATIO_PCT", expLaborRatio);
      const expGm = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const expRdInt = rdExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdExpense) / totalRevenue) * 100 : undefined;
      const rdIntensityPct = getP("RD_INTENSITY_PCT", expRdInt);
      const expEbMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbMargin);
      const expCapexInt = totalCapex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(totalCapex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfConv = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConv);

      for (const [k, nm, v] of [
        ["ESOTERIC_MIX_PCT", "Esoteric / Molecular Revenue Mix %", esotericMixPct],
        ["NET_REALIZATION_PCT", "Net Realization %", netRealizationPct],
        ["PAYOR_COMM_PCT", "Commercial Payor Mix %", commercialPayorPct],
        ["PAYOR_GOV_PCT", "Medicare / Medicaid Payor Mix %", govPayorPct],
        ["PAYOR_CLIENT_PCT", "Client / Patient Payor Mix %", clientPatientPayorPct],
        ["LAB_LABOR_RATIO_PCT", "Lab Labor Cost Ratio %", labLaborRatioPct],
      ] as Array<[FieldKey, string, number | undefined]>) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "DIAG_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }

      // 1. DIAG_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["ROUTINE_REV", "ESOTERIC_REV", "OTHER_REV"];
      if (totalRevenue !== undefined && revKeys.filter((k) => f.has(k)).length >= 2) {
        const expRev = (routineCoreRev ?? 0) + (esotericMolecularRev ?? 0) + (otherLabRev ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Diagnostic Testing Revenue Mix Cross-Foot`,
          detail: ok
            ? `Routine/Core (${formatDiagMoney(routineCoreRev ?? 0, ccy)}) + Esoteric/Molecular (${formatDiagMoney(esotericMolecularRev ?? 0, ccy)}) + Other (${formatDiagMoney(otherLabRev ?? 0, ccy)}) = Total Net Revenue (${formatDiagMoney(totalRevenue, ccy)}).`
            : `Segment sum (${formatDiagMoney(expRev, ccy)}) differs from Total Net Revenue (${formatDiagMoney(totalRevenue, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ROUTINE_REV", "ESOTERIC_REV", "OTHER_REV", "TOTAL_REV"),
        });
      }
      if (esotericMixPct !== undefined && expEsoMix !== undefined) {
        const diff = esotericMixPct - expEsoMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Esoteric / Molecular Revenue Mix % Proof`,
          detail: ok
            ? `Esoteric Mix ${fmtNum(esotericMixPct, 2)}% matches Esoteric ÷ Total Revenue (${fmtNum(expEsoMix, 2)}%).`
            : `Reported Esoteric Mix ${fmtNum(esotericMixPct, 2)}% differs from implied ${fmtNum(expEsoMix, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEsoMix,
          actualValue: esotericMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ESOTERIC_REV", "TOTAL_REV", "ESOTERIC_MIX_PCT"),
        });
      }

      // 2. DIAG_GTN_ASC606_PROOF (RT111-03: use dedicated NET_PATIENT_REV when present, falling back to TOTAL_REV!)
      const gtnNetTarget = netPatientRev ?? totalRevenue;
      const gtnNetKey: FieldKey = netPatientRev !== undefined ? "NET_PATIENT_REV" : "TOTAL_REV";
      if (grossBilledCharges !== undefined && contractualAllowances !== undefined && gtnNetTarget !== undefined) {
        const expNet = grossBilledCharges - Math.abs(contractualAllowances);
        const diff = gtnNetTarget - expNet;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(gtnNetTarget), Math.abs(expNet)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_GTN_ASC606_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: ASC 606 Gross-to-Net Patient Revenue Proof`,
          detail: ok
            ? `Gross Billed Charges (${formatDiagMoney(grossBilledCharges, ccy)}) − Contractual Allowances (${formatDiagMoney(Math.abs(contractualAllowances), ccy)}) = Net Patient Revenue (${formatDiagMoney(gtnNetTarget, ccy)}).`
            : `Implied Net Patient Revenue (${formatDiagMoney(expNet, ccy)}) differs from reported (${formatDiagMoney(gtnNetTarget, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expNet,
          actualValue: gtnNetTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GROSS_CHARGES", "CONTRACTUAL_ALLOW", gtnNetKey),
        });
      }
      if (netRealizationPct !== undefined && expNetReal !== undefined) {
        const diff = netRealizationPct - expNetReal;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_GTN_ASC606_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Realization Rate % Proof`,
          detail: ok
            ? `Net Realization ${fmtNum(netRealizationPct, 2)}% matches Net Revenue ÷ Gross Billed Charges (${fmtNum(expNetReal, 2)}%).`
            : `Reported Net Realization ${fmtNum(netRealizationPct, 2)}% differs from implied ${fmtNum(expNetReal, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNetReal,
          actualValue: netRealizationPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf(gtnNetKey, "GROSS_CHARGES", "NET_REALIZATION_PCT"),
        });
      }

      // 3. DIAG_REQUISITION_PROOF (RT111-02: test against testing subtotal excluding otherLabRev/Biopharma when otherLabRev > 0!)
      const testingSubtotal =
        netPatientRev !== undefined
          ? netPatientRev
          : routineCoreRev !== undefined || esotericMolecularRev !== undefined
            ? (routineCoreRev ?? 0) + (esotericMolecularRev ?? 0)
            : totalRevenue !== undefined && otherLabRev !== undefined && otherLabRev > 0
              ? totalRevenue - otherLabRev
              : undefined;
      const testingSubKeys: FieldKey[] =
        netPatientRev !== undefined
          ? ["NET_PATIENT_REV"]
          : routineCoreRev !== undefined || esotericMolecularRev !== undefined
            ? (["ROUTINE_REV", "ESOTERIC_REV"] as FieldKey[]).filter((k) => f.has(k))
            : ["TOTAL_REV", "OTHER_REV"];
      const pickTestingRev = (expRev: number): { target: number; keys: FieldKey[]; lbl: string } | null => {
        if (testingSubtotal !== undefined && otherLabRev !== undefined && otherLabRev > 0) {
          const tolSub = safeMat === 0 ? moneyTol(tbl.moneyScale, Math.max(Math.abs(testingSubtotal), Math.abs(expRev))) : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(testingSubtotal), Math.abs(expRev))), Math.abs(testingSubtotal) * 0.005);
          if (Math.abs(testingSubtotal - expRev) <= tolSub || totalRevenue === undefined) {
            return { target: testingSubtotal, keys: testingSubKeys, lbl: "Testing Revenue" };
          }
          const tolTot = safeMat === 0 ? moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev))) : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev))), Math.abs(totalRevenue) * 0.005);
          if (Math.abs(totalRevenue - expRev) <= tolTot) {
            return { target: totalRevenue, keys: ["TOTAL_REV"], lbl: "Net Revenue" };
          }
          return { target: testingSubtotal, keys: testingSubKeys, lbl: "Testing Revenue" };
        }
        const t = totalRevenue ?? testingSubtotal;
        if (t === undefined) return null;
        return { target: t, keys: totalRevenue !== undefined ? ["TOTAL_REV"] : testingSubKeys, lbl: "Net Revenue" };
      };
      if (requisitionVolume !== undefined && revPerRequisition !== undefined) {
        const expReqRev = requisitionVolume * revPerRequisition;
        const picked = pickTestingRev(expReqRev);
        if (picked) {
          const diff = picked.target - expReqRev;
          const tol =
            safeMat === 0
              ? moneyTol(tbl.moneyScale, Math.max(Math.abs(picked.target), Math.abs(expReqRev)))
              : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(picked.target), Math.abs(expReqRev))), Math.abs(picked.target) * 0.005);
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "DIAG_REQUISITION_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Requisition Volume × Revenue/Requisition = ${picked.lbl}`,
            detail: ok
              ? `Requisitions (${fmtNum(requisitionVolume, 0)}) × Rev/Req (${formatDiagMoney(revPerRequisition, ccy)}) = ${formatDiagMoney(expReqRev, ccy)}, tying ${picked.lbl} (${formatDiagMoney(picked.target, ccy)}).`
              : `Implied Revenue (${formatDiagMoney(expReqRev, ccy)}) differs from reported ${picked.lbl} (${formatDiagMoney(picked.target, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
            expectedValue: expReqRev,
            actualValue: picked.target,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("REQ_VOL", "REV_PER_REQ", ...picked.keys),
          });
        }
      }
      if (testVolume !== undefined && revPerTest !== undefined) {
        const expTestRev = testVolume * revPerTest;
        const picked = pickTestingRev(expTestRev);
        if (picked) {
          const diff = picked.target - expTestRev;
          const tol =
            safeMat === 0
              ? moneyTol(tbl.moneyScale, Math.max(Math.abs(picked.target), Math.abs(expTestRev)))
              : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(picked.target), Math.abs(expTestRev))), Math.abs(picked.target) * 0.005);
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "DIAG_REQUISITION_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Test Volume × Revenue/Test = ${picked.lbl}`,
            detail: ok
              ? `Tests (${fmtNum(testVolume, 0)}) × Rev/Test (${formatDiagMoney(revPerTest, ccy)}) = ${formatDiagMoney(expTestRev, ccy)}, tying ${picked.lbl} (${formatDiagMoney(picked.target, ccy)}).`
              : `Implied Test Revenue (${formatDiagMoney(expTestRev, ccy)}) differs from reported ${picked.lbl} (${formatDiagMoney(picked.target, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
            expectedValue: expTestRev,
            actualValue: picked.target,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("TEST_VOL", "REV_PER_TEST", ...picked.keys),
          });
        }
      }
      const expTpr = testVolume !== undefined && requisitionVolume && requisitionVolume > 0 ? testVolume / requisitionVolume : undefined;
      if (testsPerRequisition !== undefined && expTpr !== undefined) {
        const diff = testsPerRequisition - expTpr;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "DIAG_REQUISITION_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Tests per Requisition = Total Tests ÷ Requisitions`,
          detail: ok
            ? `Tests/Req (${fmtNum(testsPerRequisition, 2)}×) matches Tests ÷ Requisitions (${fmtNum(expTpr, 2)}×).`
            : `Reported Tests/Req (${fmtNum(testsPerRequisition, 2)}×) differs from implied ${fmtNum(expTpr, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expTpr,
          actualValue: testsPerRequisition,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("TEST_VOL", "REQ_VOL", "TESTS_PER_REQ"),
        });
      }

      // 4. DIAG_PAYOR_MIX_PROOF
      if (commercialPayorPct !== undefined && govPayorPct !== undefined && clientPatientPayorPct !== undefined) {
        const sumPayor = commercialPayorPct + govPayorPct + clientPatientPayorPct;
        const diff = sumPayor - 100.0;
        const ok = Math.abs(diff) <= Math.max(pctTol(), 0.5);
        pushCheck({
          kind: "DIAG_PAYOR_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Payor Mix 100% Cross-Foot (Commercial + Gov + Client/Patient)`,
          detail: ok
            ? `Commercial (${fmtNum(commercialPayorPct, 1)}%) + Medicare/Medicaid (${fmtNum(govPayorPct, 1)}%) + Client/Patient (${fmtNum(clientPatientPayorPct, 1)}%) = ${fmtNum(sumPayor, 1)}%.`
            : `Payor Mix sums to ${fmtNum(sumPayor, 2)}% (expected 100.0%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: 100.0,
          actualValue: sumPayor,
          variance: diff,
          unit: "PCT",
          refs: refsOf("PAYOR_COMM_PCT", "PAYOR_GOV_PCT", "PAYOR_CLIENT_PCT"),
        });
      }

      // 5. DIAG_PSC_ROLLFORWARD_PROOF
      if (begPscCenters !== undefined && endPscCenters !== undefined && (pscAdded !== undefined || pscClosed !== undefined)) {
        const expEnd = begPscCenters + (pscAdded ?? 0) - Math.abs(pscClosed ?? 0);
        const diff = endPscCenters - expEnd;
        const ok = Math.abs(diff) <= cntTol(Math.max(Math.abs(endPscCenters), Math.abs(expEnd)));
        pushCheck({
          kind: "DIAG_PSC_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Patient Service / Collection Centers Rollforward`,
          detail: ok
            ? `Beg Centers (${fmtNum(begPscCenters, 0)}) + Opened (${fmtNum(pscAdded ?? 0, 0)}) − Closed (${fmtNum(Math.abs(pscClosed ?? 0), 0)}) = End Centers (${fmtNum(endPscCenters, 0)}).`
            : `Implied End Centers (${fmtNum(expEnd, 0)}) differs from reported (${fmtNum(endPscCenters, 0)}, variance ${fmtNum(diff, 0)}).`,
          expectedValue: expEnd,
          actualValue: endPscCenters,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_PSC", "PSC_ADDED", "PSC_CLOSED", "END_PSC"),
        });
      }
      if (netPscGrowthPct !== undefined && expNetPscGrowth !== undefined) {
        const diff = netPscGrowthPct - expNetPscGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_PSC_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Center Growth % Proof`,
          detail: ok
            ? `Net Center Growth ${fmtNum(netPscGrowthPct, 2)}% matches (End − Beg) ÷ Beg (${fmtNum(expNetPscGrowth, 2)}%).`
            : `Reported Net Center Growth ${fmtNum(netPscGrowthPct, 2)}% differs from implied ${fmtNum(expNetPscGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNetPscGrowth,
          actualValue: netPscGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_PSC", "END_PSC", "NET_PSC_GROWTH_PCT"),
        });
      }

      // 7. DIAG_GROSS_MARGIN_PROOF & 8. DIAG_RD_INTENSITY_PROOF
      if (totalRevenue !== undefined && costOfServices !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(costOfServices);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit = Net Revenue − Cost of Services`,
          detail: ok
            ? `Net Revenue (${formatDiagMoney(totalRevenue, ccy)}) − Cost of Services (${formatDiagMoney(Math.abs(costOfServices), ccy)}) = Gross Profit (${formatDiagMoney(grossProfit, ccy)}).`
            : `Implied Gross Profit (${formatDiagMoney(expGp, ccy)}) differs from reported (${formatDiagMoney(grossProfit, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COST_OF_SERVICES", "GROSS_PROFIT"),
        });
      }
      if (grossMarginPct !== undefined && expGm !== undefined) {
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Net Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }
      if (labLaborRatioPct !== undefined && expLaborRatio !== undefined) {
        const diff = labLaborRatioPct - expLaborRatio;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Lab Labor Cost Ratio % Proof`,
          detail: ok
            ? `Lab Labor Ratio ${fmtNum(labLaborRatioPct, 2)}% matches Lab Labor ÷ Net Revenue (${fmtNum(expLaborRatio, 2)}%).`
            : `Reported Lab Labor Ratio ${fmtNum(labLaborRatioPct, 2)}% differs from implied ${fmtNum(expLaborRatio, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expLaborRatio,
          actualValue: labLaborRatioPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("LAB_LABOR_EXP", "TOTAL_REV", "LAB_LABOR_RATIO_PCT"),
        });
      }
      if (rdIntensityPct !== undefined && expRdInt !== undefined) {
        const diff = rdIntensityPct - expRdInt;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_RD_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D / Assay Development Intensity % Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdIntensityPct, 2)}% matches R&D Expense ÷ Net Revenue (${fmtNum(expRdInt, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdIntensityPct, 2)}% differs from implied ${fmtNum(expRdInt, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRdInt,
          actualValue: rdIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("RD_EXP", "TOTAL_REV", "RD_INTENSITY_PCT"),
        });
      }

      // 9. DIAG_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && depreciationAmort !== undefined && adjEbitda !== undefined) {
        const expEb = operatingIncome + Math.abs(depreciationAmort) + (ebitdaAdj ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA = EBIT + D&A + Adjustments Proof`,
          detail: ok
            ? `EBIT (${formatDiagMoney(operatingIncome, ccy)}) + D&A (${formatDiagMoney(Math.abs(depreciationAmort), ccy)})${ebitdaAdj !== undefined ? ` + Adj (${formatDiagMoney(ebitdaAdj, ccy)})` : ""} = Adj. EBITDA (${formatDiagMoney(adjEbitda, ccy)}).`
            : `Implied Adj. EBITDA (${formatDiagMoney(expEb, ccy)}) differs from reported (${formatDiagMoney(adjEbitda, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitdaMarginPct !== undefined && expEbMargin !== undefined) {
        const diff = adjEbitdaMarginPct - expEbMargin;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Net Revenue (${fmtNum(expEbMargin, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEbMargin, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEbMargin,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 10. DIAG_DSO_AR_PROOF
      const annRev = totalRevenue !== undefined && pb.ann > 0 ? totalRevenue * pb.ann : undefined;
      const expDso = accountsReceivable !== undefined && annRev && annRev > 0 ? (accountsReceivable / annRev) * 365 : undefined;
      if (dsoDays !== undefined && expDso !== undefined) {
        const diff = dsoDays - expDso;
        const dsoTol = safeMat === 0 ? 1e-4 : Math.max(1.0, Math.abs(expDso) * 0.015);
        const ok = Math.abs(diff) <= dsoTol;
        pushCheck({
          kind: "DIAG_DSO_AR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Days Sales Outstanding (DSO) = AR ÷ (Ann. Rev / 365)`,
          detail: ok
            ? `DSO (${fmtNum(dsoDays, 1)} days) matches AR (${formatDiagMoney(accountsReceivable!, ccy)}) ÷ Daily Revenue (${fmtNum(expDso, 1)} days).`
            : `Reported DSO (${fmtNum(dsoDays, 1)} days) differs from implied ${fmtNum(expDso, 1)} days (variance ${fmtNum(diff, 1)} days).`,
          expectedValue: expDso,
          actualValue: dsoDays,
          variance: diff,
          unit: "DAYS",
          refs: refsOf("ACCOUNTS_REC", "TOTAL_REV", "DSO_DAYS"),
        });
      }

      // 11. DIAG_CAPEX_SPLIT_PROOF & 12. DIAG_FCF_CONV_PROOF
      if (labEquipCapex !== undefined && facilityItCapex !== undefined && totalCapex !== undefined) {
        const expCap = Math.abs(labEquipCapex) + Math.abs(facilityItCapex);
        const actCap = Math.abs(totalCapex);
        const diff = actCap - expCap;
        const tol = moneyTol(tbl.moneyScale, Math.max(actCap, expCap));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Lab Equipment + Facility/IT CapEx = Total CapEx`,
          detail: ok
            ? `Equipment (${formatDiagMoney(Math.abs(labEquipCapex), ccy)}) + Facility/IT (${formatDiagMoney(Math.abs(facilityItCapex), ccy)}) = Total CapEx (${formatDiagMoney(actCap, ccy)}).`
            : `CapEx split (${formatDiagMoney(expCap, ccy)}) differs from Total CapEx (${formatDiagMoney(actCap, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expCap,
          actualValue: actCap,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("EQUIP_CAPEX", "FACILITY_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (capexIntensityPct !== undefined && expCapexInt !== undefined) {
        const diff = capexIntensityPct - expCapexInt;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: CapEx Intensity % Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% matches Total CapEx ÷ Net Revenue (${fmtNum(expCapexInt, 2)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% differs from implied ${fmtNum(expCapexInt, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCapexInt,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow = CFO − CapEx Proof`,
          detail: ok
            ? `CFO (${formatDiagMoney(operatingCashFlow, ccy)}) − CapEx (${formatDiagMoney(Math.abs(totalCapex), ccy)}) = FCF (${formatDiagMoney(freeCashFlow, ccy)}).`
            : `Implied FCF (${formatDiagMoney(expFcf, ccy)}) differs from reported (${formatDiagMoney(freeCashFlow, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (fcfConversionPct !== undefined && expFcfConv !== undefined) {
        const diff = fcfConversionPct - expFcfConv;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "DIAG_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Conversion % (FCF ÷ Adj. EBITDA) Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 2)}% matches FCF ÷ Adj. EBITDA (${fmtNum(expFcfConv, 2)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 2)}% differs from implied ${fmtNum(expFcfConv, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFcfConv,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }

      // 13. DIAG_NET_DEBT_PROOF & 14. DIAG_INTEREST_COVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && unrestrictedCash !== undefined ? totalDebt - unrestrictedCash : undefined);
      if (totalDebt !== undefined && unrestrictedCash !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - unrestrictedCash;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIAG_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt = Total Debt − Unrestricted Cash`,
          detail: ok
            ? `Total Debt (${formatDiagMoney(totalDebt, ccy)}) − Cash (${formatDiagMoney(unrestrictedCash, ccy)}) = Net Debt (${formatDiagMoney(netDebt, ccy)}).`
            : `Implied Net Debt (${formatDiagMoney(expNd, ccy)}) differs from reported (${formatDiagMoney(netDebt, ccy)}, variance ${formatDiagMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const annEbitda = adjEbitda !== undefined && pb.ann > 0 ? adjEbitda * pb.ann : undefined;
      const expLev = effNetDebt !== undefined && annEbitda && annEbitda > 0 ? effNetDebt / annEbitda : undefined;
      if (netDebtToEbitda !== undefined && expLev !== undefined) {
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "DIAG_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Annualized Adj. EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× matches Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: netDebt !== undefined ? refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA") : refsOf("TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }
      const expIntCov = adjEbitda !== undefined && interestExpense && Math.abs(interestExpense) > 0 ? adjEbitda / Math.abs(interestExpense) : undefined;
      if (interestCoverage !== undefined && expIntCov !== undefined) {
        const diff = interestCoverage - expIntCov;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "DIAG_INTEREST_COVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Interest Coverage (Adj. EBITDA ÷ Interest Expense) Proof`,
          detail: ok
            ? `Interest Coverage ${fmtNum(interestCoverage, 2)}× matches Adj. EBITDA ÷ Interest Expense (${fmtNum(expIntCov, 2)}×).`
            : `Reported Interest Coverage ${fmtNum(interestCoverage, 2)}× differs from implied ${fmtNum(expIntCov, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expIntCov,
          actualValue: interestCoverage,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("ADJ_EBITDA", "INT_EXP", "INT_COV"),
        });
      }

      // 5 Subsector-Tiered AMBER Watches
      const dsoCeiling = sub === "MOLECULAR_ONCOLOGY_DIAG" ? 75.0 : 60.0;
      const effDsoVal = dsoDays ?? expDso;
      if (effDsoVal !== undefined && effDsoVal > dsoCeiling) {
        pushCheck({
          kind: "DIAG_WATCH_DSO",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Patient/Payor DSO (> ${dsoCeiling.toFixed(0)} days)`,
          detail: `DSO (${fmtNum(effDsoVal, 1)} days) exceeds the ${dsoCeiling.toFixed(0)}-day ${formatDiagSubsectorLabel(sub)} collections ceiling.`,
          expectedValue: dsoCeiling,
          actualValue: effDsoVal,
          variance: effDsoVal - dsoCeiling,
          unit: "DAYS",
          refs: refsOf("DSO_DAYS", "ACCOUNTS_REC", "TOTAL_REV"),
        });
      }
      const gmFloor = sub === "MOLECULAR_ONCOLOGY_DIAG" ? 55.0 : sub === "PLASMA_BLOOD_COLLECTION" ? 35.0 : 32.0;
      const effGmVal = grossMarginPct ?? expGm;
      if (effGmVal !== undefined && effGmVal < gmFloor) {
        pushCheck({
          kind: "DIAG_WATCH_GROSS_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Gross Margin (< ${gmFloor.toFixed(0)}%)`,
          detail: `Gross Margin (${fmtNum(effGmVal, 2)}%) trails the ${gmFloor.toFixed(0)}% ${formatDiagSubsectorLabel(sub)} floor.`,
          expectedValue: gmFloor,
          actualValue: effGmVal,
          variance: effGmVal - gmFloor,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT", "GROSS_PROFIT", "TOTAL_REV"),
        });
      }
      const ebFloor = sub === "MOLECULAR_ONCOLOGY_DIAG" ? 0.0 : 18.0;
      const effEbM = adjEbitdaMarginPct ?? expEbMargin;
      if (effEbM !== undefined && effEbM < ebFloor) {
        pushCheck({
          kind: "DIAG_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Adj. EBITDA Margin (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin (${fmtNum(effEbM, 2)}%) trails the ${ebFloor.toFixed(0)}% ${formatDiagSubsectorLabel(sub)} floor.`,
          expectedValue: ebFloor,
          actualValue: effEbM,
          variance: effEbM - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }
      const effRealVal = netRealizationPct ?? expNetReal;
      if (effRealVal !== undefined && effRealVal >= 0 && effRealVal < 30.0) {
        pushCheck({
          kind: "DIAG_WATCH_REALIZATION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Net Realization Rate (< 30.0%)`,
          detail: `Net Realization (${fmtNum(effRealVal, 2)}%) is below 30.0%, signaling heavy payor contractual write-offs or PAMA fee pressure.`,
          expectedValue: 30.0,
          actualValue: effRealVal,
          variance: effRealVal - 30.0,
          unit: "PCT",
          refs: refsOf("NET_REALIZATION_PCT", "TOTAL_REV", "GROSS_CHARGES"),
        });
      }
      const levCeiling = sub === "REFERENCE_CLINICAL_LABS" ? 3.5 : 4.0;
      const effLevVal = netDebtToEbitda ?? expLev;
      if (effLevVal !== undefined && effLevVal > levCeiling) {
        pushCheck({
          kind: "DIAG_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCeiling.toFixed(1)}×)`,
          detail: `Net Debt / Adj. EBITDA (${fmtNum(effLevVal, 2)}×) exceeds the ${levCeiling.toFixed(1)}× ${formatDiagSubsectorLabel(sub)} leverage guardrail.`,
          expectedValue: levCeiling,
          actualValue: effLevVal,
          variance: effLevVal - levCeiling,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      carryList.push({
        period: pb.period,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        begPsc: begPscCenters,
        endPsc: endPscCenters,
        begRef: f.get("BEG_PSC")?.ref,
        endRef: f.get("END_PSC")?.ref,
      });

      schedule.push({
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: sub,
        moneyScale: tbl.moneyScale,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        routineCoreRev,
        esotericMolecularRev,
        otherLabRev,
        netPatientRev,
        totalRevenue,
        esotericMixPct: esotericMixPct ?? expEsoMix,
        grossBilledCharges,
        contractualAllowances,
        netRealizationPct: effRealVal,
        requisitionVolume,
        revPerRequisition,
        testVolume,
        revPerTest,
        testsPerRequisition: testsPerRequisition ?? expTpr,
        commercialPayorPct,
        govPayorPct,
        clientPatientPayorPct,
        begPscCenters,
        pscAdded,
        pscClosed,
        endPscCenters,
        netPscGrowthPct: netPscGrowthPct ?? expNetPscGrowth,
        costOfServices,
        labLaborExpense,
        labLaborRatioPct: labLaborRatioPct ?? expLaborRatio,
        grossProfit,
        grossMarginPct: effGmVal,
        rdExpense,
        rdIntensityPct: rdIntensityPct ?? expRdInt,
        operatingIncome,
        depreciationAmort,
        ebitdaAdj,
        adjEbitda,
        adjEbitdaMarginPct: effEbM,
        accountsReceivable,
        dsoDays: effDsoVal,
        labEquipCapex,
        facilityItCapex,
        totalCapex,
        capexIntensityPct: capexIntensityPct ?? expCapexInt,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfConv,
        interestExpense,
        interestCoverage: interestCoverage ?? expIntCov,
        totalDebt,
        unrestrictedCash,
        netDebt: effNetDebt,
        netDebtToEbitda: effLevVal,
      });
    }

    // 6. DIAG_PSC_CARRYFORWARD_PROOF
    for (const sk of ["FY", "Q", "H"] as const) {
      const series = carryList.filter((x) => x.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < series.length; i++) {
        const prev = series[i - 1]!;
        const curr = series[i]!;
        if (curr.seqStep !== prev.seqStep + 1) continue;
        if (prev.endPsc !== undefined && curr.begPsc !== undefined) {
          const diff = curr.begPsc - prev.endPsc;
          const ok = Math.abs(diff) <= cntTol(Math.max(prev.endPsc, curr.begPsc));
          checks.push({
            id: `DIAG-${checkSeq++}`,
            kind: "DIAG_PSC_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.period,
            currency: ccy,
            title: `${curr.period}: PSC / Collection Centers Carryforward (${prev.period} End → ${curr.period} Beg)`,
            detail: ok
              ? `${curr.period} Beginning Centers (${fmtNum(curr.begPsc, 0)}) matches ${prev.period} Ending (${fmtNum(prev.endPsc, 0)}).`
              : `${curr.period} Beginning Centers (${fmtNum(curr.begPsc, 0)}) differs from ${prev.period} Ending (${fmtNum(prev.endPsc, 0)}, variance ${fmtNum(diff, 0)}).`,
            expectedValue: prev.endPsc,
            actualValue: curr.begPsc,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endRef, curr.begRef].filter((r): r is DiagAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DiagAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (checks.length === 0) {
    warnings.push("Clinical diagnostics or reference lab schedule detected, but insufficient paired lines were present to run quantitative reconciliation proofs.");
  }

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  let primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "moneyScale", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial"].includes(k)) n++;
        }
      }
      return n;
    };
    const primaryPop = countPopulated(primarySheet);
    const fullest = [...tables].sort((a, b) => countPopulated(b.sheetName) - countPopulated(a.sheetName))[0]!;
    const fullestPop = countPopulated(fullest.sheetName);
    if (fullest.sheetName !== primarySheet && fullestPop > primaryPop) {
      if (primaryPop * 2 < fullestPop) {
        warnings.push(
          `Multi-sheet workbook: Latest-period sheet '${primarySheet}' (${primaryPop} metrics) is sparse vs '${fullest.sheetName}' (${fullestPop} metrics); anchoring primary subsector & KPIs on '${fullest.sheetName}'.`,
        );
        primarySheet = fullest.sheetName;
      } else {
        warnings.push(
          `Multi-sheet workbook: KPI summary anchored on latest-period sheet '${primarySheet}' (${primaryPop} metrics), sparser than '${fullest.sheetName}' (${fullestPop} metrics).`,
        );
      }
    }
  }
  const primaryLatest = [...globalSorted].reverse().find((s) => s.sheetName === primarySheet) ?? latestEntry;
  const primarySub = primaryLatest?.subsector ?? tables[0]!.subsector;
  const primaryCcy = primaryLatest?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof DiagPeriodSchedule>(k: K): DiagPeriodSchedule[K] | undefined => {
    if (!primarySheet) return undefined;
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (s.sheetName !== primarySheet) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      subsector: primarySub,
      subsectorLabel: formatDiagSubsectorLabel(primarySub),
      primaryLatestPeriod: primaryLatest?.period,
      latestTotalRevenue: latestVal("totalRevenue"),
      latestEsotericMixPct: latestVal("esotericMixPct"),
      latestRequisitionVolume: latestVal("requisitionVolume"),
      latestRevPerRequisition: latestVal("revPerRequisition"),
      latestTestVolume: latestVal("testVolume"),
      latestRevPerTest: latestVal("revPerTest"),
      latestEndPscCenters: latestVal("endPscCenters"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestDsoDays: latestVal("dsoDays"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestInterestCoverage: latestVal("interestCoverage"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?")
    .replace(/\|/g, "\\|");
}

export function renderClinicalDiagnosticsLabsAuditMarkdown(
  report: DiagAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Clinical Diagnostics, Reference Labs & Molecular Oncology Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName).replace(/`/g, "'")}\``,
    `- **Subsector:** ${mdCell(m.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Entity:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(``);
  lines.push(`## Key Clinical Diagnostics & Reference Lab Metrics (${ccy})`);
  lines.push(
    `- **Total Net Revenue:** ${m.latestTotalRevenue !== undefined ? formatDiagMoney(m.latestTotalRevenue, ccy) : "—"} · **Esoteric Mix:** ${m.latestEsotericMixPct !== undefined ? `${m.latestEsotericMixPct.toFixed(1)}%` : "—"} · **Gross / Adj. EBITDA Margin:** ${m.latestGrossMarginPct !== undefined ? `${m.latestGrossMarginPct.toFixed(1)}%` : "—"} / ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Requisitions / Rev per Req:** ${m.latestRequisitionVolume !== undefined ? Math.round(m.latestRequisitionVolume).toLocaleString("en-US") : "—"} / ${m.latestRevPerRequisition !== undefined ? formatDiagMoney(m.latestRevPerRequisition, ccy) : "—"} · **PSCs / DSO:** ${m.latestEndPscCenters !== undefined ? Math.round(m.latestEndPscCenters).toLocaleString("en-US") : "—"} / ${m.latestDsoDays !== undefined ? `${m.latestDsoDays.toFixed(1)}d` : "—"}`,
  );
  lines.push(
    `- **FCF Conversion / Interest Coverage / Net Leverage:** ${m.latestFcfConversionPct !== undefined ? `${m.latestFcfConversionPct.toFixed(1)}%` : "—"} / ${m.latestInterestCoverage !== undefined ? `${m.latestInterestCoverage.toFixed(2)}×` : "—"} / ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"}`,
  );
  lines.push(``);
  lines.push(`## Verification Checks`);
  lines.push(`| ID | Period | Status | Proof | Detail |`);
  lines.push(`| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``);
    lines.push(`## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n");
}
