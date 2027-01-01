/**
 * Surgical OOXML `.xlsx` Exporter & Clean Real Binary `.xlsx` Builder!
 *
 * Hardened against RT-04, RT-05, RT-06, RT-17:
 *  - RT-04: Preserves workbook XML namespace prefix (`<x:workbook>` / `<x:sheets>`) when patching!
 *  - RT-05: Strips illegal XML 1.0 control chars in `escXml()`, guards missing `xl/workbook.xml`,
 *           handles self-closing `<sheets/>`, ensures `xmlns:r` exists, deduplicates `_Crossfoot_Audit`
 *           sheet name (<=31 chars), drops stale `xl/calcChain.xml` to prevent Excel repair dialogs,
 *           and provides `exportAuditedXlsxFromModel()` for CSV/TSV uploads (ZERO crash on CSV!).
 *  - RT-06: Uses `unzipOoxmlBounded()` against zip-bomb DoS!
 *  - RT-17: Validates `Number.isFinite()` before emitting `<v>`!
 */

import { zipSync } from "fflate";
import {
  CROSSFOOT_VERSION,
  formatMicroMoney,
  formatPharmaMoney,
  formatSemiMoney,
  formatAutoMoney,
  formatDefenseMoney,
  formatLogisticsMoney,
  formatPaymentsMoney,
  formatMediaMoney,
  formatHealthcareMoney,
  formatAgriCpgMoney,
  formatIndEquipMoney,
  formatWealthMoney,
  formatChemMoney,
  formatChemUnitMoney,
  formatMarketplaceMoney,
  formatMarketplaceUnitMoney,
  formatEntMoney,
  formatEntUnitMoney,
  formatProMoney,
  formatProUnitMoney,
  formatWasteMoney,
  formatWasteUnitMoney,
  formatEduMoney,
  formatEduUnitMoney,
  formatCloudMoney,
  formatCloudUnitMoney,
  formatLendMoney,
  formatDcMoney,
  formatDcUnitPrice,
  formatBdcMoney,
  formatBdcPerShare,
  formatCleanEnergyMoney,
  formatCleanEnergyPrice,
  formatCleanEnergyMw,
  formatCleanEnergyMwh,
  formatLifeSciMoney,
  formatLifeSciPerUnit,
  formatLifeSciKl,
  formatLessorMoney,
  formatPkgMoney,
  formatPkgPerTon,
  formatPkgTons,
  formatHbMoney,
  formatHbAsp,
  formatHbCount,
  formatLuxMoney,
  formatLuxPerSqFt,
  formatLuxSqFt,
  formatQsrMoney,
  formatGrocMoney,
  formatAutoDlrMoney,
  formatInfoSvcMoney,
  formatExchMoney,
  formatExchCount,
  formatMedtechMoney,
  formatMedtechCount,
  formatEpcMoney,
  formatEpcTons,
  formatBrokerMoney,
  formatInfraMoney,
  formatMiningMoney,
  formatMiningCurrencySymbol,
  formatDistributionMoney,
  formatDistributionSubsectorLabel,
  formatLifeAnnuityMoney,
  formatLifeAnnuityCurrencySymbol,
  formatLifeAnnuitySubsectorLabel,
  formatTimberMoney,
  formatTimberCurrencySymbol,
  formatTimberSubsectorLabel,
  formatTimberAcres,
  formatOfsMoney,
  formatOfsCurrencySymbol,
  formatOfsSubsectorLabel,
  formatStorageMoney,
  formatStorageCurrencySymbol,
  formatStorageSubsectorLabel,
  formatHomeImpMoney,
  formatHomeImpCurrencySymbol,
  formatHomeImpSubsectorLabel,
  formatAeroMroMoney,
  formatAeroMroCurrencySymbol,
  formatAeroMroSubsectorLabel,
  formatIndGasMoney,
  formatIndGasSubsectorLabel,
  formatTicMoney,
  formatTicSubsectorLabel,
  formatBldgSysMoney,
  formatBldgSysSubsectorLabel,
  formatWaterMoney,
  formatWaterSubsectorLabel,
  formatSpaceMoney,
  formatSpaceSubsectorLabel,
  formatCyberMoney,
  formatCyberSubsectorLabel,
  formatHospMoney,
  formatHospSubsectorLabel,
  formatRailMoney,
  formatRailSubsectorLabel,
  formatDiagMoney,
  formatDiagSubsectorLabel,
  formatNucMoney,
  formatNucCurrencySymbol,
  formatNucSubsectorLabel,
  formatCrossPillarMoney,
  formatQoeMoney,
  formatLiquidityMoney,
  formatFactCheckMoney,
  formatLboMoney,
  formatCompsMoney,
  formatCompsPrice,
  formatWaterfallMoney,
  formatWaterfallPrice,
  formatSotpMoney,
  formatSotpPrice,
  formatCreditMoney,
  formatNwcMoney,
  formatIpoMoney,
  formatIpoPerShare,
  formatCapAllocMoney,
  formatRxMoney,
  formatPfMoney,
  formatDivRecapMoney,
  formatSpinoffMoney,
  formatSpinoffShares,
  type BinderAuditReport,
  type CovenantComplianceReport,
  type CrossfootReport,
  type DealRoomDiligenceReport,
  type CapTableAuditReport,
  type DebtScheduleAuditReport,
  type MergerAuditReport,
  type LeaseAuditReport,
  type RevRecAuditReport,
  type TaxProvisionAuditReport,
  type SbcAuditReport,
  type FixedAssetsAuditReport,
  type InventoryAuditReport,
  type CeclAuditReport,
  type PensionAuditReport,
  type GoodwillAuditReport,
  type HedgeAuditReport,
  type SegmentAuditReport,
  type ProvisionAuditReport,
  type ConsolidationAuditReport,
  type CashFlowAuditReport,
  type EquityAuditReport,
  type FairValueAuditReport,
  type DebtAmortAuditReport,
  type DiscOpsAuditReport,
  type ConvertibleDebtAuditReport,
  type CapIntAuditReport,
  type SoftwareCapAuditReport,
  type SecuritizationAuditReport,
  type GovGrantAuditReport,
  type SecuritiesAuditReport,
  type SlbAuditReport,
  type InsuranceAuditReport,
  type FundNavAuditReport,
  type ExtractiveAuditReport,
  type ReitAuditReport,
  type BankAuditReport,
  type AirlineAuditReport,
  type TelecomAuditReport,
  type RetailAuditReport,
  type UtilityAuditReport,
  type PharmaAuditReport,
  type SemiAuditReport,
  type AutoAuditReport,
  type DefenseAuditReport,
  type LogisticsAuditReport,
  type PaymentsAuditReport,
  type MediaAuditReport,
  type HealthcareAuditReport,
  type AgriCpgAuditReport,
  type IndEquipAuditReport,
  type WealthAuditReport,
  type ChemAuditReport,
  type MarketplaceAuditReport,
  type EntAuditReport,
  type ProAuditReport,
  type WasteAuditReport,
  type EduAuditReport,
  type CloudAuditReport,
  type LendAuditReport,
  type DcAuditReport,
  type BdcAuditReport,
  type CleanEnergyAuditReport,
  type LifeSciAuditReport,
  type LessorAuditReport,
  type PkgAuditReport,
  type HbAuditReport,
  type LuxAuditReport,
  type QsrAuditReport,
  type GrocAuditReport,
  type AutoDlrAuditReport,
  type InfoSvcAuditReport,
  type ExchAuditReport,
  type MedtechAuditReport,
  type EpcAuditReport,
  type BrokerAuditReport,
  type InfraAuditReport,
  type MiningAuditReport,
  type DistributionAuditReport,
  type LifeAnnuityAuditReport,
  type TimberForestryAuditReport,
  type OfsDrillingAuditReport,
  type StorageReitAuditReport,
  type HomeImpAuditReport,
  type AeroMroAuditReport,
  type IndGasAuditReport,
  type TicAuditReport,
  type BldgSysAuditReport,
  type WaterAuditReport,
  type SpaceAuditReport,
  type CyberAuditReport,
  type HospAuditReport,
  type RailAuditReport,
  type DiagAuditReport,
  type NucAuditReport,
  type CrossPillarConsistencyReport,
  type QoeForensicsReport,
  type LiquidityRunwayReport,
  type NarrativeFactCheckReport,
  type LboReturnsReport,
  type CompsFootballFieldReport,
  type WaterfallExitReport,
  type SotpValuationReport,
  type CreditRatingCapacityReport,
  type NwcPegTrueUpReport,
  type IpoEcmAuditReport,
  type CapitalAllocationReport,
  type RestructuringRecoveryReport,
  type ProjectFinanceReport,
  type DividendRecapReport,
  type SpinoffCarveoutReport,
  type DirectLendingReport,
  type ConvertibleArbReport,
  type AblAuditReport,
  type ReWaterfallAuditReport,
  type CloAuditReport,
  type PeLpAuditReport,
  formatSovereignMuniMoney,
  formatQuantMoney,
  formatTreasuryMoney,
  formatReinsMoney,
  formatCmbsMoney,
  formatBaselMoney,
  formatPrimeMoney,
  formatFxdMoney,
  formatAlmMoney,
  formatLdiMoney,
  type CommodityAuditReport,
  type SovereignMuniAuditReport,
  type QuantAttribAuditReport,
  type TreasuryIrsAuditReport,
  type ReinsuranceAuditReport,
  type CmbsRmbsAuditReport,
  type BaselCapitalAuditReport,
  type PrimeBrokerageAuditReport,
  type FxDerivativesAuditReport,
  type InsuranceAlmAuditReport,
  type PensionLdiAuditReport,
  type VentureDebtAuditReport,
  type EndowmentSpendingAuditReport,
  type TradeFinanceAuditReport,
  type AircraftEetcAuditReport,
  type PppInfraAuditReport,
  type SubLineAuditReport,
  type CarbonEtsAuditReport,
  type CreDebtAuditReport,
  type ShipDebtAuditReport,
  type SaasCohortAuditReport,
  type EngagementMetadata,
  type ForensicAuditReport,
  type FxTranslationAuditReport,
  type KpiBenchmarkReport,
  type ModelDiffReport,
  type PdfDiffReport,
  type PeriodVarianceBridgeReport,
  type ThreeStatementAuditReport,
  type ValuationAuditReport,
  type XlsxWorkbookModel,
} from "@crossfoot/core";
import { formatCellAddress } from "./formula.ts";
import { unzipOoxmlBounded } from "./reader.ts";

const TEXT_ENCODER = new TextEncoder();
const TEXT_DECODER = new TextDecoder("utf-8");

/** Escape XML special chars AND strip XML 1.0 illegal, C1 control chars, and unpaired UTF-16 surrogates (RT-05 / RT25-26 / RT117-15!). */
function escXml(s: string): string {
  return s
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\uFFFE\uFFFF]/g, "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

export interface SimpleCellInput {
  value?: string | number | boolean | null;
  formula?: string;
  cachedValue?: number;
  styleIdx?: number;
}

export interface SimpleSheetInput {
  name: string;
  rows: Array<Array<SimpleCellInput | string | number | boolean | null>>;
}

// RT4-01 & v1.5.0 & v1.6.0 & v1.7.0 & v1.8.0: Include Excel 2010+ future functions in ECMA-376 `_xlfn.` table!
const XLFN_FUTURE_FNS = new Set([
  "IFS",
  "XLOOKUP",
  "MAXIFS",
  "MINIFS",
  "SWITCH",
  "CONCAT",
  "TEXTJOIN",
  "STDEV.S",
  "STDEV.P",
  "VAR.S",
  "VAR.P",
  "PERCENTILE.INC",
  "PERCENTILE.EXC",
  "QUARTILE.INC",
  "RANK.EQ",
  "COVARIANCE.S",
  "COVARIANCE.P",
  "PDURATION",
  "RRI",
  "DAYS",
  "PERCENTRANK.INC",
  "IFNA",
  "FORECAST.LINEAR",
  "QUARTILE.EXC",
  "PERCENTRANK.EXC",
  "CEILING.MATH",
  "FLOOR.MATH",
  "XOR",
  "NORM.S.DIST",
  "NORM.DIST",
  "NORM.S.INV",
  "NORM.INV",
  "LOGNORM.DIST",
  "LOGNORM.INV",
  "BINOM.DIST",
  "POISSON.DIST",
  "EXPON.DIST",
  "WEIBULL.DIST",
  "GAMMALN.PRECISE",
  "GAMMA.DIST",
  "CHISQ.DIST",
  "CHISQ.DIST.RT",
  "CONFIDENCE.NORM",
  "Z.TEST",
  "ISOWEEKNUM",
  "T.DIST",
  "T.DIST.2T",
  "T.DIST.RT",
  "T.INV",
  "T.INV.2T",
  "F.DIST",
  "F.DIST.RT",
  "BETA.DIST",
  "HYPGEOM.DIST",
  "NEGBINOM.DIST",
  "CONFIDENCE.T",
  "GAMMA",
  "PHI",
  "GAUSS",
  "COMBINA",
  "PERMUTATIONA",
  "BITAND",
  "BITOR",
  "BITXOR",
  "CHISQ.INV",
  "CHISQ.INV.RT",
  "F.INV",
  "F.INV.RT",
  "BETA.INV",
  "GAMMA.INV",
  "BINOM.INV",
  "CHISQ.TEST",
  "MODE.SNGL",
  "RANK.AVG",
  "SKEW.P",
  "ERF.PRECISE",
  "ERFC.PRECISE",
  "BITLSHIFT",
  "BITRSHIFT",
  "BASE",
  "DECIMAL",
  "ARABIC",
  // Note: Per [MS-XLSX] 2.2.2 & verified against LIVE LibreOffice Calc CI #52500960122,
  // `CEILING.PRECISE` & `FLOOR.PRECISE` take `_xlfn.`, whereas `ISO.CEILING` MUST remain unprefixed!
  "CEILING.PRECISE",
  "FLOOR.PRECISE",
  "UNICHAR",
  "UNICODE",
  "NUMBERVALUE",
  "ISFORMULA",
  "SHEET",
  "SHEETS",
  "CSC",
  "SEC",
  "COT",
  "ACOT",
  "CSCH",
  "SECH",
  "COTH",
  "ACOTH",
  "T.TEST",
  "F.TEST",
  // Verified against LIVE LibreOffice Calc CI #52508227156:
  // `FORMULATEXT` takes `_xlfn.`, whereas `IMTAN`/`IMSINH`/`IMCOSH`/`IMCSC`/`IMSEC`/`IMCOT`/`IMCSCH`/`IMSECH`
  // MUST remain unprefixed (Calc rejects `_xlfn.imtan` with `#NAME?`)!
  // Verified against LIVE LibreOffice Calc CI #52517766319 & #52518137995:
  // `AGGREGATE` & `FORMULATEXT` take `_xlfn.`; `BINOM.DIST.RANGE` also takes `_xlfn.` per official [MS-XLSX] 2.2.2
  // (LibreOffice Calc 24.2 has a known XLSX-import gap mapping `_xlfn.BINOM.DIST.RANGE` to ODF `B(...)`).
  "FORMULATEXT",
  "AGGREGATE",
  "BINOM.DIST.RANGE",
  "MUNIT",
  "XMATCH",
  "MODE.MULT",
  "ENCODEURL",
  "LET",
  "SEQUENCE",
  "VSTACK",
  "HSTACK",
  "TAKE",
  "DROP",
  "TOCOL",
  "TOROW",
  "CHOOSEROWS",
  "CHOOSECOLS",
  "WRAPROWS",
  "WRAPCOLS",
  "EXPAND",
  "SORTBY",
  "TEXTBEFORE",
  "TEXTAFTER",
  "TEXTSPLIT",
  "VALUETOTEXT",
  "ARRAYTOTEXT",
  "PERCENTOF",
  "LAMBDA",
  "ISOMITTED",
  "MAP",
  "REDUCE",
  "SCAN",
  "BYROW",
  "BYCOL",
  "MAKEARRAY",
  "TRIMRANGE",
  "REGEXTEST",
  "REGEXEXTRACT",
  "REGEXREPLACE",
  "SINGLE",
  "RANDARRAY",
  "FORECAST.ETS",
  "FORECAST.ETS.CONFINT",
  "FORECAST.ETS.SEASONALITY",
  "FORECAST.ETS.STAT",
  // RT26-17 & Live Calc CI #52572690467: PERMUTA is Calc-internal (Excel uses _xlfn.PERMUTATIONA);
  // ECMA.CEILING MUST remain unprefixed (just like ISO.CEILING — Calc returns #NAME? on _xlfn.ECMA.CEILING!).
  "DBCS",
  "GROUPBY",
  "PIVOTBY",
  // Verified against LIVE LibreOffice Calc CI #52577387141: Calc's XLSX importer requires `_xlfn.BAHTTEXT` per [MS-XLSX]!
  "BAHTTEXT",
]);
const XLWS_FUTURE_FNS = new Set(["FILTER", "SORT", "UNIQUE"]);

/**
 * RT2-03 & RT24-16: Token-aware ECMA-376 `_xlfn.` / `_xlfn._xlws.` / `_xlpm.` prefixer!
 * Skips double-quoted `"..."` string literals and single-quoted `'...'` sheet names so
 * formulas like `="IFS(foo)"` or `='SWITCH(1)'!A1` are NEVER corrupted, AND prefixes
 * bound `LET(...)` parameter names with `[MS-XLSX] _xlpm.` (`_xlfn.LET(_xlpm.x,1,_xlpm.x)`)!
 */
export function prefixOoxmlFutureFunctions(formulaBody: string): string {
  const rewriteScoped = (src: string, boundParams: ReadonlySet<string>): string => {
    let out = "";
    let i = 0;
    while (i < src.length) {
      const ch = src[i]!;
      if (ch === '"') {
        out += ch;
        i++;
        while (i < src.length) {
          out += src[i]!;
          if (src[i] === '"') {
            if (src[i + 1] === '"') {
              out += '"';
              i += 2;
              continue;
            }
            i++;
            break;
          }
          i++;
        }
        continue;
      }
      if (ch === "'") {
        out += ch;
        i++;
        while (i < src.length) {
          out += src[i]!;
          if (src[i] === "'") {
            if (src[i + 1] === "'") {
              out += "'";
              i += 2;
              continue;
            }
            i++;
            break;
          }
          i++;
        }
        continue;
      }

      const prev = i > 0 ? src[i - 1]! : "";
      if (!/[A-Za-z0-9_.]/.test(prev) && /[A-Za-z_]/.test(ch)) {
        const fnMatch = /^([A-Za-z_][A-Za-z0-9_.]*)(\s*\()/.exec(src.slice(i));
        if (fnMatch) {
          const ident = fnMatch[1]!;
          const paren = fnMatch[2]!;
          const up = ident.toUpperCase();
          // RT25-24: Strip optional `_XLFN.` prefix so already-prefixed `_xlfn.LET`/`_xlfn.LAMBDA` still get `_xlpm.` on parameters!
          const bareUp = up.replace(/^_XLFN\./, "");
          // RT24-16 & v3.5.0: Rewrite LET(...) and LAMBDA(...) argument lists with `_xlpm.` on bound parameter names!
          if (bareUp === "LET" || bareUp === "LAMBDA") {
            const openPos = i + fnMatch[0].length - 1;
            const argsAndEnd = splitTopLevelArgs(src, openPos);
            const validLet = bareUp === "LET" && argsAndEnd && argsAndEnd.args.length >= 3 && argsAndEnd.args.length % 2 === 1;
            const validLam = bareUp === "LAMBDA" && argsAndEnd && argsAndEnd.args.length >= 1;
            if (argsAndEnd && (validLet || validLam)) {
              const scopeParams = new Set(boundParams);
              const rewrittenArgs: string[] = [];
              for (let aIdx = 0; aIdx < argsAndEnd.args.length; aIdx++) {
                const rawArg = argsAndEnd.args[aIdx]!;
                const isParamSlot =
                  bareUp === "LET"
                    ? aIdx < argsAndEnd.args.length - 1 && aIdx % 2 === 0
                    : aIdx < argsAndEnd.args.length - 1;
                if (isParamSlot) {
                  const trimmed = rawArg.trim();
                  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(trimmed)) {
                    const bare = trimmed.replace(/^_xlpm\./i, "");
                    scopeParams.add(bare.toLowerCase());
                    rewrittenArgs.push(rawArg.replace(trimmed, `_xlpm.${bare}`));
                  } else {
                    rewrittenArgs.push(rewriteScoped(rawArg, scopeParams));
                  }
                } else {
                  rewrittenArgs.push(rewriteScoped(rawArg, scopeParams));
                }
              }
              out += `_xlfn.${bareUp}(${rewrittenArgs.join(",")})`;
              i = argsAndEnd.closePos + 1;
              continue;
            }
          }
          // RT25-10: Prefix invoked LET/LAMBDA-bound callable identifiers (e.g. `sq(5)` -> `_xlpm.sq(5)`)!
          const bareIdent = ident.replace(/^_xlpm\./i, "");
          if (boundParams.has(bareIdent.toLowerCase())) {
            out += `_xlpm.${bareIdent}${paren}`;
            i += fnMatch[0].length;
            continue;
          }
          if (XLFN_FUTURE_FNS.has(up)) {
            out += `_xlfn.${up}${paren}`;
            i += fnMatch[0].length;
            continue;
          }
          if (XLWS_FUTURE_FNS.has(up)) {
            out += `_xlfn._xlws.${up}${paren}`;
            i += fnMatch[0].length;
            continue;
          }
          out += fnMatch[0];
          i += fnMatch[0].length;
          continue;
        }
        // Check bare identifier against active LET/LAMBDA `_xlpm.` bindings (RT25-24: skip sheet prefixes including 3D `Sheet1:Sheet2!A1` & `Sheet1 !A1`)
        if (boundParams.size > 0) {
          const idMatch = /^([A-Za-z_][A-Za-z0-9_.]*)/.exec(src.slice(i));
          if (idMatch) {
            const word = idMatch[1]!;
            const tail = src.slice(i + word.length);
            const isSheetRef = tail.startsWith("!") || tail.startsWith(":") || /^\s+!/.test(tail);
            if (!isSheetRef && boundParams.has(word.toLowerCase())) {
              out += `_xlpm.${word}`;
              i += word.length;
              continue;
            }
            out += word;
            i += word.length;
            continue;
          }
        }
      }

      out += ch;
      i++;
    }
    return out;
  };

  return rewriteScoped(formulaBody, new Set());
}

function splitTopLevelArgs(src: string, openParenIdx: number): { args: string[]; closePos: number } | null {
  const args: string[] = [];
  let depth = 1;
  let argStart = openParenIdx + 1;
  let i = openParenIdx + 1;
  while (i < src.length) {
    const ch = src[i]!;
    if (ch === '"' || ch === "'") {
      const q = ch;
      i++;
      while (i < src.length) {
        if (src[i] === q) {
          if (src[i + 1] === q) {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      continue;
    }
    if (ch === "(") depth++;
    else if (ch === ")") {
      depth--;
      if (depth === 0) {
        args.push(src.slice(argStart, i));
        return { args, closePos: i };
      }
    } else if (ch === "," && depth === 1) {
      args.push(src.slice(argStart, i));
      argStart = i + 1;
    }
    i++;
  }
  return null;
}

function buildWorksheetXmlFromRows(rows: SimpleSheetInput["rows"]): string {
  const rowXmls: string[] = [];
  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const r = rIdx + 1;
    const row = rows[rIdx]!;
    const cellXmls: string[] = [];
    for (let cIdx = 0; cIdx < row.length; cIdx++) {
      const raw = row[cIdx];
      if (raw === null || raw === undefined) continue;
      const addr = formatCellAddress(cIdx + 1, r);

      let obj: SimpleCellInput;
      if (typeof raw === "string" || typeof raw === "number" || typeof raw === "boolean") {
        obj = { value: raw };
      } else {
        obj = raw;
      }

      const sAttr = obj.styleIdx ? ` s="${obj.styleIdx}"` : "";

      if (obj.formula) {
        const strippedF = obj.formula.startsWith("=") ? obj.formula.slice(1) : obj.formula;
        const cleanF = prefixOoxmlFutureFunctions(strippedF);
        const vNum =
          obj.cachedValue !== undefined && Number.isFinite(obj.cachedValue)
            ? obj.cachedValue
            : typeof obj.value === "number" && Number.isFinite(obj.value)
              ? obj.value
              : undefined;
        // RT146-18: Emit cached string formula results with t="str" (skipping #ERROR! placeholders) so non-recalculating viewers see PASS/FAIL!
        const vStr = vNum === undefined && typeof obj.value === "string" && !/^#/.test(obj.value) ? obj.value : undefined;
        const tAttr = vStr !== undefined ? ' t="str"' : "";
        const vTag = vNum !== undefined ? `<v>${vNum}</v>` : vStr !== undefined ? `<v>${escXml(vStr)}</v>` : "";
        cellXmls.push(`<c r="${addr}"${tAttr}${sAttr}><f>${escXml(cleanF)}</f>${vTag}</c>`);
      } else if (typeof obj.value === "number") {
        // RT-17: Never emit `<v>NaN</v>` or `<v>Infinity</v>`!
        if (!Number.isFinite(obj.value)) continue;
        cellXmls.push(`<c r="${addr}"${sAttr}><v>${obj.value}</v></c>`);
      } else if (typeof obj.value === "boolean") {
        cellXmls.push(`<c r="${addr}" t="b"${sAttr}><v>${obj.value ? 1 : 0}</v></c>`);
      } else if (typeof obj.value === "string") {
        cellXmls.push(`<c r="${addr}" t="inlineStr"${sAttr}><is><t>${escXml(obj.value)}</t></is></c>`);
      }
    }
    if (cellXmls.length > 0) {
      rowXmls.push(`<row r="${r}">${cellXmls.join("")}</row>`);
    }
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    ${rowXmls.join("\n    ")}
  </sheetData>
</worksheet>`;
}

export function buildCleanXlsxBytes(sheets: SimpleSheetInput[]): Uint8Array {
  const files: Record<string, Uint8Array> = {};

  const contentTypeOverrides = sheets
    .map(
      (_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    )
    .join("\n  ");

  files["[Content_Types].xml"] = TEXT_ENCODER.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${contentTypeOverrides}
</Types>`);

  files["_rels/.rels"] = TEXT_ENCODER.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`);

  const sheetTags = sheets
    .map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join("\n    ");

  files["xl/workbook.xml"] = TEXT_ENCODER.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetTags}
  </sheets>
</workbook>`);

  const sheetRels = sheets
    .map(
      (_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
    )
    .join("\n  ");

  files["xl/_rels/workbook.xml.rels"] = TEXT_ENCODER.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetRels}
  <Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`);

  files["xl/styles.xml"] = TEXT_ENCODER.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="8">
    <numFmt numFmtId="164" formatCode="$#,##0;($#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
    <numFmt numFmtId="166" formatCode="0.00%"/>
    <numFmt numFmtId="167" formatCode="#,##0.00;(#,##0.00);&quot;-&quot;"/>
    <numFmt numFmtId="168" formatCode="$#,##0.0000;($#,##0.0000);&quot;-&quot;"/>
    <numFmt numFmtId="169" formatCode="$#,##0.00;($#,##0.00);&quot;-&quot;"/>
    <numFmt numFmtId="170" formatCode="#,##0;(#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="171" formatCode="#,##0.0000;(#,##0.0000);&quot;0.0000&quot;"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="168" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="169" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="171" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>`);

  sheets.forEach((s, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = TEXT_ENCODER.encode(buildWorksheetXmlFromRows(s.rows));
  });

  return zipSync(files, { level: 6 });
}

function buildAuditSheetRows(report: CrossfootReport): SimpleSheetInput["rows"] {
  const totalDataRows = report.tieOuts.length + report.footingChecks.length + report.xlsxFindings.length;
  const lastRow = Math.max(8, 7 + totalDataRows);
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Tie-Out Workpaper",
      `v${report.toolVersion}`,
      "Client / Entity:",
      report.engagement?.clientName || "—",
      "Period:",
      report.engagement?.engagementPeriod || "—",
      "Prepared By:",
      report.engagement?.preparedBy || "—",
    ],
    ["PDF Source:", report.pdfFileName, "PDF SHA-256:", report.pdfSha256Hex.slice(0, 24), "Rounding Mode:", report.roundingMode],
    ["Excel Model:", report.xlsxFileName, "Excel SHA-256:", report.xlsxSha256Hex.slice(0, 24), "Materiality:", formatMicroMoney(report.materialityMicro)],
    [
      "Red Breaks",
      { formula: `=COUNTIF(B8:B${lastRow},"RED")`, cachedValue: report.summary.redBreaks },
      "Amber Reviews",
      { formula: `=COUNTIF(B8:B${lastRow},"AMBER")`, cachedValue: report.summary.amberReviews },
      "Verified / Rounding OK",
      { formula: `=COUNTIF(B8:B${lastRow},"GREEN")`, cachedValue: report.summary.greenVerified },
    ],
    [],
    ["ID", "Severity", "Classification", "Line Item", "PDF Page", "PDF Raw", "Excel Ref", "Excel Formula", "Mathematical Proof", "Reviewer Sign-Off"],
    // Row 7 spacer / filter anchor
    ["---", "---", "---", "---", "---", "---", "---", "---", "---", "---"],
  ];

  const signOffById = new Map(report.signOffs.map((s) => [s.findingId, s]));

  for (const t of report.tieOuts) {
    const so = signOffById.get(t.id);
    auditRows.push([
      t.id,
      t.severity,
      t.classification,
      t.label,
      t.pdfPage,
      t.pdfRaw,
      t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "",
      t.excelFormula ?? "",
      t.proofSummary,
      so ? `${so.decision} (${so.initials}): ${so.note}` : "Pending",
    ]);
  }

  for (const f of report.footingChecks) {
    const so = signOffById.get(f.id);
    auditRows.push([
      f.id,
      f.severity,
      f.kind,
      f.title,
      f.page,
      formatMicroMoney(f.reportedTotalMicro),
      "PDF Footing",
      "",
      f.proofSummary,
      so ? `${so.decision} (${so.initials}): ${so.note}` : "Pending",
    ]);
  }

  for (const x of report.xlsxFindings) {
    const so = signOffById.get(x.id);
    auditRows.push([
      x.id,
      x.severity,
      x.kind,
      `${x.sheet}!${x.address} (${x.rowLabel})`,
      0,
      "",
      `${x.sheet}!${x.address}`,
      x.formula ?? "Hardcoded",
      `${x.title} — ${x.detail}`,
      so ? `${so.decision} (${so.initials}): ${so.note}` : "Pending",
    ]);
  }

  const lastDataRow = Math.max(8, auditRows.length);
  auditRows.push([]);
  auditRows.push([
    "LIVE CHECK",
    { formula: `=COUNTIF(B8:B${lastDataRow},"RED")`, cachedValue: report.summary.redBreaks },
    "Automated mathematical tie-out — not a GAAP audit opinion or attestation.",
  ]);
  return auditRows;
}

function allocateUniqueAuditSheetName(existingNames: Iterable<string>): string {
  // RT3-09: Case-insensitive deduplication (Excel sheet names are case-insensitive, max 31 chars!)
  const lowerSet = new Set<string>();
  for (const n of existingNames) lowerSet.add(n.toLowerCase());
  let name = "_Crossfoot_Audit";
  let suffix = 2;
  while (lowerSet.has(name.toLowerCase())) {
    name = `_Crossfoot_Audit_${suffix++}`.slice(0, 31);
  }
  return name;
}

/** Fallback `.xlsx` exporter when source model was uploaded as CSV/TSV (RT-05: ZERO crash!). */
export function exportAuditedXlsxFromModel(
  model: XlsxWorkbookModel,
  report: CrossfootReport,
): Uint8Array {
  const sheets: SimpleSheetInput[] = model.sheets.map((sh) => {
    const rows: SimpleSheetInput["rows"] = [];
    for (let r = 1; r <= sh.rowCount; r++) {
      const row: Array<SimpleCellInput | string | number | null> = [];
      for (let c = 1; c <= sh.colCount; c++) {
        const cell = sh.cells.get(formatCellAddress(c, r));
        if (!cell) {
          row.push(null);
        } else if (cell.formula) {
          row.push({
            formula: cell.formula,
            cachedValue: typeof cell.cachedValue === "number" ? cell.cachedValue : undefined,
            styleIdx: cell.isPercentFmt ? 2 : 1,
          });
        } else if (typeof cell.cachedValue === "number") {
          row.push({ value: cell.cachedValue, styleIdx: cell.isPercentFmt ? 2 : 1 });
        } else if (cell.cachedValue !== null && cell.cachedValue !== undefined) {
          row.push(String(cell.cachedValue));
        } else {
          row.push(null);
        }
      }
      rows.push(row);
    }
    return { name: sh.name.slice(0, 31), rows };
  });
  const auditName = allocateUniqueAuditSheetName(sheets.map((s) => s.name));
  sheets.push({ name: auditName, rows: buildAuditSheetRows(report) });
  return buildCleanXlsxBytes(sheets);
}

/**
 * Surgical OOXML Exporter (RT-04, RT-05, RT-06 hardened!).
 */
export function exportSurgicalAuditedXlsx(
  originalXlsxBytes: Uint8Array,
  report: CrossfootReport,
): Uint8Array {
  const files = unzipOoxmlBounded(originalXlsxBytes);
  if (!files["xl/workbook.xml"] || !files["xl/_rels/workbook.xml.rels"] || !files["[Content_Types].xml"]) {
    throw new Error("Invalid .xlsx archive: missing required OOXML root parts.");
  }

  const auditRows = buildAuditSheetRows(report);

  let nextSheetNum = 1;
  while (files[`xl/worksheets/sheet${nextSheetNum}.xml`]) nextSheetNum++;
  const newSheetPath = `xl/worksheets/sheet${nextSheetNum}.xml`;

  let workbookXml = TEXT_DECODER.decode(files["xl/workbook.xml"]!);
  let relsXml = TEXT_DECODER.decode(files["xl/_rels/workbook.xml.rels"]!);
  let ctXml = TEXT_DECODER.decode(files["[Content_Types].xml"]!);

  // RT-04: Detect existing namespace prefix on `<x:workbook>` / `<x:sheets>`!
  const nsPrefixMatch = /<([A-Za-z0-9_]+:)?workbook\b/.exec(workbookXml);
  const pfx = nsPrefixMatch?.[1] ?? "";

  // RT-05: Ensure `xmlns:r` is declared on `<workbook>` so `r:id` is always valid XML!
  if (!/xmlns:r\s*=/.test(workbookXml)) {
    workbookXml = workbookXml.replace(
      new RegExp(`(<${pfx}workbook\\b[^>]*)(>)`),
      `$1 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"$2`,
    );
  }

  // RT2-19: Extract existing sheet names strictly from `<sheet ...>` tags (both single & double quotes!)
  const existingNames = new Set<string>();
  const sheetTagRe = new RegExp(`<${pfx}sheet\\b[^>]*>`, "g");
  for (const sm of workbookXml.matchAll(sheetTagRe)) {
    const nm = /\bname=(?:"([^"]+)"|'([^']+)')/.exec(sm[0]);
    if (nm) existingNames.add(nm[1] ?? nm[2] ?? "");
  }

  let maxSheetId = 0;
  for (const m of workbookXml.matchAll(/sheetId=(?:"(\d+)"|'(\d+)')/g)) {
    maxSheetId = Math.max(maxSheetId, Number.parseInt(m[1] ?? m[2] ?? "0", 10));
  }
  let maxRid = 0;
  for (const m of relsXml.matchAll(/Id=(?:"rId(\d+)"|'rId(\d+)')/g)) {
    maxRid = Math.max(maxRid, Number.parseInt(m[1] ?? m[2] ?? "0", 10));
  }

  const newSheetId = maxSheetId + 1;
  const newRid = `rId${maxRid + 1}`;

  // RT-05 & RT3-09: Case-insensitive unique sheet name <= 31 chars
  const auditSheetName = allocateUniqueAuditSheetName(existingNames);

  files[newSheetPath] = TEXT_ENCODER.encode(buildWorksheetXmlFromRows(auditRows));

  const newSheetTag = `<${pfx}sheet name="${escXml(auditSheetName)}" sheetId="${newSheetId}" r:id="${newRid}"/>`;
  const closeSheetsRe = new RegExp(`</${pfx}sheets>`);
  const selfCloseSheetsRe = new RegExp(`<${pfx}sheets\\s*/>`);
  if (closeSheetsRe.test(workbookXml)) {
    workbookXml = workbookXml.replace(closeSheetsRe, `  ${newSheetTag}\n  </${pfx}sheets>`);
  } else if (selfCloseSheetsRe.test(workbookXml)) {
    workbookXml = workbookXml.replace(selfCloseSheetsRe, `<${pfx}sheets>\n  ${newSheetTag}\n  </${pfx}sheets>`);
  } else {
    throw new Error("Unable to locate <sheets> element in xl/workbook.xml.");
  }

  // RT-05 & RT2-19: Drop stale `xl/calcChain.xml` (both self-closing & non-self-closing, single or double quotes!)
  if (files["xl/calcChain.xml"]) {
    delete files["xl/calcChain.xml"];
    relsXml = relsXml.replace(
      /<(?:[A-Za-z0-9_]+:)?Relationship\b[^>]*Target=(?:"[^"]*calcChain\.xml"|'[^']*calcChain\.xml')[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?Relationship>)\s*/gi,
      "",
    );
    ctXml = ctXml.replace(
      /<(?:[A-Za-z0-9_]+:)?Override\b[^>]*PartName=(?:"\/xl\/calcChain\.xml"|'\/xl\/calcChain\.xml')[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?Override>)\s*/gi,
      "",
    );
  }

  files["xl/workbook.xml"] = TEXT_ENCODER.encode(workbookXml);
  files["xl/_rels/workbook.xml.rels"] = TEXT_ENCODER.encode(
    relsXml.replace(
      /<\/(?:[A-Za-z0-9_]+:)?Relationships>/,
      (closeTag) =>
        `  <Relationship Id="${newRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextSheetNum}.xml"/>\n${closeTag}`,
    ),
  );
  files["[Content_Types].xml"] = TEXT_ENCODER.encode(
    ctXml.replace(
      /<\/(?:[A-Za-z0-9_]+:)?Types>/,
      (closeTag) =>
        `  <Override PartName="/${newSheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>\n${closeTag}`,
    ),
  );

  return zipSync(files, { level: 6 });
}


function buildBinderAuditRows(binder: BinderAuditReport): SimpleSheetInput["rows"] {
  // RT4-06: Include Cross-PDF conflicts, Master Excel AST findings, per-doc tie-outs, per-doc footing checks, sign-offs & live =COUNTIF!
  const dataRows: SimpleSheetInput["rows"] = [];

  for (const c of binder.crossPdfConflicts) {
    dataRows.push([
      "CROSS-PDF",
      c.id,
      c.severity,
      c.matchBasis,
      c.label,
      `${c.docAFileName} p.${c.docAPage} (${c.docARaw}) vs ${c.docBFileName} p.${c.docBPage} (${c.docBRaw})`,
      c.excelRef ?? "",
      c.proofSummary,
      "",
    ]);
  }

  const masterXlsxFindings = binder.documents[0]?.xlsxFindings ?? [];
  const masterSignOffs = new Map((binder.documents[0]?.signOffs ?? []).map((s) => [s.findingId, s]));
  for (const x of masterXlsxFindings) {
    const so = masterSignOffs.get(x.id);
    dataRows.push([
      "MASTER EXCEL",
      x.id,
      x.severity,
      x.kind,
      x.rowLabel || x.title,
      x.formula ?? "(hardcoded)",
      `${x.sheet}!${x.address}`,
      x.detail,
      so ? `${so.decision} (${so.initials})${so.note ? `: ${so.note}` : ""}` : "",
    ]);
  }

  for (const doc of binder.documents) {
    const soById = new Map(doc.signOffs.map((s) => [s.findingId, s]));
    for (const t of doc.tieOuts) {
      const so = soById.get(t.id);
      dataRows.push([
        doc.pdfFileName,
        t.id,
        t.severity,
        t.classification,
        t.label,
        `p.${t.pdfPage}: ${t.pdfRaw}`,
        t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "",
        t.proofSummary,
        so ? `${so.decision} (${so.initials})${so.note ? `: ${so.note}` : ""}` : "",
      ]);
    }
    for (const f of doc.footingChecks) {
      const so = soById.get(f.id);
      dataRows.push([
        doc.pdfFileName,
        f.id,
        f.severity,
        f.kind,
        f.title,
        `p.${f.page}: ${formatMicroMoney(f.reportedTotalMicro)}`,
        "",
        f.proofSummary,
        so ? `${so.decision} (${so.initials})${so.note ? `: ${so.note}` : ""}` : "",
      ]);
    }
  }

  const lastRow = 4 + dataRows.length;
  const redCount = dataRows.filter((r) => r[2] === "RED").length;
  const amberCount = dataRows.filter((r) => r[2] === "AMBER").length;
  const greenCount = dataRows.filter((r) => r[2] === "GREEN").length;

  const rows: SimpleSheetInput["rows"] = [
    ["Crossfoot Multi-Document PBC Binder", `v${binder.toolVersion}`, "Master Model:", binder.xlsxFileName, "PDFs Audited:", binder.summary.pdfCount, "Cross-PDF Conflicts:", binder.summary.crossPdfConflicts],
    [
      "Total Red Breaks",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"RED")`, cachedValue: redCount } : 0,
      "Total Amber Reviews",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"AMBER")`, cachedValue: amberCount } : 0,
      "Total Verified",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"GREEN")`, cachedValue: greenCount } : 0,
    ],
    [],
    ["Scope / Doc", "ID", "Severity", "Type", "Line Item", "PDF Source / Comparison", "Excel Ref", "Mathematical Proof", "Reviewer Sign-Off"],
    ...dataRows,
  ];
  return rows;
}

/** RT4-21: Export a clean Binder `.xlsx` from a CSV/TSV master workbook model (ZERO crash on CSV!). */
export function exportBinderAuditedXlsxFromModel(
  wb: XlsxWorkbookModel,
  binder: BinderAuditReport,
): Uint8Array {
  const sheets: SimpleSheetInput[] = wb.sheets.map((sh) => {
    const rows: SimpleSheetInput["rows"] = [];
    for (let r = 1; r <= sh.rowCount; r++) {
      const row: SimpleSheetInput["rows"][number] = [];
      for (let c = 1; c <= sh.colCount; c++) {
        const cell = sh.cells.get(formatCellAddress(c, r));
        if (!cell) {
          row.push(null);
        } else if (cell.formula) {
          row.push({
            formula: cell.formula,
            cachedValue: typeof cell.cachedValue === "number" ? cell.cachedValue : undefined,
          });
        } else if (typeof cell.cachedValue === "number" || typeof cell.cachedValue === "string") {
          row.push(cell.cachedValue);
        } else {
          row.push(null);
        }
      }
      rows.push(row);
    }
    return { name: sh.name, rows };
  });
  sheets.push({ name: "_Crossfoot_Binder", rows: buildBinderAuditRows(binder) });
  return buildCleanXlsxBytes(sheets);
}

/** Export a unified Multi-Document PBC Binder workbook (preserves original Excel sheets surgically!). */
export function exportBinderAuditedXlsx(
  originalXlsxBytes: Uint8Array,
  binder: BinderAuditReport,
): Uint8Array {
  const files = unzipOoxmlBounded(originalXlsxBytes);
  if (!files["xl/workbook.xml"] || !files["xl/_rels/workbook.xml.rels"] || !files["[Content_Types].xml"]) {
    throw new Error("Invalid .xlsx archive: missing required OOXML root parts.");
  }

  let nextSheetNum = 1;
  while (files[`xl/worksheets/sheet${nextSheetNum}.xml`]) nextSheetNum++;
  const newSheetPath = `xl/worksheets/sheet${nextSheetNum}.xml`;

  let workbookXml = TEXT_DECODER.decode(files["xl/workbook.xml"]!);
  let relsXml = TEXT_DECODER.decode(files["xl/_rels/workbook.xml.rels"]!);
  let ctXml = TEXT_DECODER.decode(files["[Content_Types].xml"]!);
  const pfx = /<([A-Za-z0-9_]+:)?workbook\b/.exec(workbookXml)?.[1] ?? "";

  if (!/xmlns:r\s*=/.test(workbookXml)) {
    workbookXml = workbookXml.replace(
      new RegExp(`(<${pfx}workbook\\b[^>]*)(>)`),
      `$1 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"$2`,
    );
  }

  const existingNames = new Set<string>();
  for (const sm of workbookXml.matchAll(new RegExp(`<${pfx}sheet\\b[^>]*>`, "g"))) {
    const nm = /\bname=(?:"([^"]+)"|'([^']+)')/.exec(sm[0]);
    if (nm) existingNames.add((nm[1] ?? nm[2] ?? "").toLowerCase());
  }
  let sheetName = "_Crossfoot_Binder";
  let suffix = 2;
  while (existingNames.has(sheetName.toLowerCase())) {
    sheetName = `_Crossfoot_Binder_${suffix++}`.slice(0, 31);
  }

  let maxSheetId = 0;
  for (const m of workbookXml.matchAll(/sheetId=(?:"(\d+)"|'(\d+)')/g)) {
    maxSheetId = Math.max(maxSheetId, Number.parseInt(m[1] ?? m[2] ?? "0", 10));
  }
  let maxRid = 0;
  for (const m of relsXml.matchAll(/Id=(?:"rId(\d+)"|'rId(\d+)')/g)) {
    maxRid = Math.max(maxRid, Number.parseInt(m[1] ?? m[2] ?? "0", 10));
  }
  const newSheetId = maxSheetId + 1;
  const newRid = `rId${maxRid + 1}`;

  files[newSheetPath] = TEXT_ENCODER.encode(buildWorksheetXmlFromRows(buildBinderAuditRows(binder)));
  const newSheetTag = `<${pfx}sheet name="${escXml(sheetName)}" sheetId="${newSheetId}" r:id="${newRid}"/>`;
  const closeSheetsRe = new RegExp(`</${pfx}sheets>`);
  const selfCloseSheetsRe = new RegExp(`<${pfx}sheets\\s*/>`);
  if (closeSheetsRe.test(workbookXml)) {
    workbookXml = workbookXml.replace(closeSheetsRe, `  ${newSheetTag}\n  </${pfx}sheets>`);
  } else if (selfCloseSheetsRe.test(workbookXml)) {
    workbookXml = workbookXml.replace(selfCloseSheetsRe, `<${pfx}sheets>\n  ${newSheetTag}\n  </${pfx}sheets>`);
  } else {
    throw new Error("Unable to locate <sheets> element in xl/workbook.xml.");
  }

  if (files["xl/calcChain.xml"]) {
    delete files["xl/calcChain.xml"];
    relsXml = relsXml.replace(
      /<(?:[A-Za-z0-9_]+:)?Relationship\b[^>]*Target=(?:"[^"]*calcChain\.xml"|'[^']*calcChain\.xml')[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?Relationship>)\s*/gi,
      "",
    );
    ctXml = ctXml.replace(
      /<(?:[A-Za-z0-9_]+:)?Override\b[^>]*PartName=(?:"\/xl\/calcChain\.xml"|'\/xl\/calcChain\.xml')[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?Override>)\s*/gi,
      "",
    );
  }

  files["xl/workbook.xml"] = TEXT_ENCODER.encode(workbookXml);
  files["xl/_rels/workbook.xml.rels"] = TEXT_ENCODER.encode(
    relsXml.replace(
      /<\/(?:[A-Za-z0-9_]+:)?Relationships>/,
      (closeTag) =>
        `  <Relationship Id="${newRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextSheetNum}.xml"/>\n${closeTag}`,
    ),
  );
  files["[Content_Types].xml"] = TEXT_ENCODER.encode(
    ctXml.replace(
      /<\/(?:[A-Za-z0-9_]+:)?Types>/,
      (closeTag) =>
        `  <Override PartName="/${newSheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>\n${closeTag}`,
    ),
  );
  return zipSync(files, { level: 6 });
}

/** v1.5.0: Export a standalone Excel Model Diff & Version Compare `.xlsx` workbook with live `=COUNTIF` KPIs! (RT5-05: cached values strictly match emitted rows!) */
export function exportModelDiffXlsx(diff: ModelDiffReport): Uint8Array {
  const dataRows: SimpleSheetInput["rows"] = diff.items.map((it) => [
    it.id,
    it.severity,
    it.kind,
    it.sheet,
    it.address,
    it.rowLabel,
    it.priorDisplay,
    it.currentDisplay,
    it.deltaMicro !== undefined ? Number(it.deltaMicro) / 1_000_000 : "",
    it.deltaBps !== undefined ? `${(it.deltaBps / 100).toFixed(2)}%` : "",
    it.summary,
  ]);
  const lastRow = 4 + dataRows.length;
  // RT5-05: Compute cached =COUNTIF values strictly from emitted rows so truncated exports NEVER fail STALE_CACHED_VALUE!
  const emittedRed = diff.items.filter((i) => i.severity === "RED").length;
  const emittedHardcoded = diff.items.filter((i) => i.kind === "FORMULA_HARDCODED").length;
  const emittedErrors = diff.items.filter((i) => i.kind === "ERROR_INTRODUCED").length;

  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Excel Model Diff",
      `v${diff.toolVersion}`,
      "Prior (v1):",
      diff.priorFileName,
      "Current (v2):",
      diff.currentFileName,
      diff.truncated ? `TRUNCATED: showing top ${diff.items.length} of ${diff.summary.totalChanges} changes` : "",
    ],
    [
      "High-Risk (RED)",
      lastRow >= 5 ? { formula: `=COUNTIF(B5:B${lastRow},"RED")`, cachedValue: emittedRed } : 0,
      "Formulas Hardcoded",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"FORMULA_HARDCODED")`, cachedValue: emittedHardcoded } : 0,
      "Errors Introduced",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"ERROR_INTRODUCED")`, cachedValue: emittedErrors } : 0,
    ],
    [],
    ["ID", "Severity", "Kind", "Sheet", "Cell", "Line Item", "v1 (Prior)", "v2 (Current)", "Delta", "Delta %", "Summary"],
    ...dataRows,
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_Model_Diff", rows }]);
}

/** v1.6.0: Export a standalone PDF-to-PDF Financial Redline Diff `.xlsx` workbook with live `=COUNTIF` KPIs, FOOTING_REGRESSION KPI, SHA-256 & scanned-PDF warnings (RT6-03 & RT6-15)! */
export function exportPdfDiffXlsx(diff: PdfDiffReport): Uint8Array {
  const dataRows: SimpleSheetInput["rows"] = diff.items.map((it) => [
    it.id,
    it.severity,
    it.kind,
    it.label,
    it.period ?? "",
    it.priorRaw ? `p.${it.priorPage ?? "?"}: ${it.priorRaw}` : "",
    it.currentRaw ? `p.${it.currentPage ?? "?"}: ${it.currentRaw}` : "",
    it.deltaMicro !== undefined ? formatMicroMoney(it.deltaMicro, { currencySymbol: "" }) : "",
    it.deltaBps !== undefined ? `${(it.deltaBps / 100).toFixed(2)}%` : "",
    it.summary,
  ]);
  const lastRow = 4 + dataRows.length;
  const emittedRed = diff.items.filter((i) => i.severity === "RED").length;
  const emittedSigns = diff.items.filter((i) => i.kind === "SIGN_FLIPPED").length;
  const emittedScales = diff.items.filter((i) => i.kind === "SCALE_CHANGED").length;
  const emittedFootings = diff.items.filter((i) => i.kind === "FOOTING_REGRESSION").length;

  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot PDF-to-PDF Financial Redline Diff",
      `v${diff.toolVersion}`,
      "Prior (v1):",
      `${diff.priorFileName} (${diff.priorSha256Hex.slice(0, 12)})`,
      "Current (v2):",
      `${diff.currentFileName} (${diff.currentSha256Hex.slice(0, 12)})`,
      `Policy: ${formatMicroMoney(diff.materialityMicro)} / ${diff.materialityBps} bps`,
      diff.warnings.length > 0
        ? `WARNING: ${diff.warnings.join(" | ")}`
        : diff.truncated
          ? `TRUNCATED: top ${diff.items.length} of ${diff.summary.totalChanges}`
          : "",
    ],
    [
      "High-Risk (RED)",
      lastRow >= 5 ? { formula: `=COUNTIF(B5:B${lastRow},"RED")`, cachedValue: emittedRed } : 0,
      "Sign Flips",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"SIGN_FLIPPED")`, cachedValue: emittedSigns } : 0,
      "Scale Shifts",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"SCALE_CHANGED")`, cachedValue: emittedScales } : 0,
      "Footing Regressions",
      lastRow >= 5 ? { formula: `=COUNTIF(C5:C${lastRow},"FOOTING_REGRESSION")`, cachedValue: emittedFootings } : 0,
    ],
    [],
    ["ID", "Severity", "Kind", "Line Item", "Period", "v1 (Prior)", "v2 (Current)", "Delta", "Delta %", "Summary"],
    ...dataRows,
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_PDF_Diff", rows }]);
}

/** v2.3.0: Export a Credit Agreement Debt Covenant Compliance Certificate `.xlsx` with live `=COUNTIF` breach/pass KPIs! (RT13-19 hardened!) */
export function exportCovenantCertificateXlsx(
  covReport: CovenantComplianceReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const fmtVal = (val: number | undefined, unit: "x" | "%" | "$"): string => {
    if (val === undefined || !Number.isFinite(val)) return "N/A";
    if (unit === "x") return `${val.toFixed(2)}x`;
    if (unit === "%") return `${val.toFixed(2)}%`;
    const sign = val < 0 ? "-" : "";
    return `${sign}$${Math.abs(val).toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
  };

  const dataRows: SimpleSheetInput["rows"] = covReport.checks.map((c) => [
    clip(c.id),
    clip(c.name),
    clip(c.period),
    `${c.operator} ${fmtVal(c.threshold, c.unit)}`,
    fmtVal(c.actualValue, c.unit),
    c.intervalMin !== undefined && c.intervalMax !== undefined
      ? `[${fmtVal(c.intervalMin, c.unit)}, ${fmtVal(c.intervalMax, c.unit)}]`
      : "—",
    c.headroom !== undefined
      ? c.headroom >= 0
        ? `+${fmtVal(c.headroom, c.unit)}`
        : fmtVal(c.headroom, c.unit)
      : "—",
    c.status,
    clip(c.detail),
  ]);
  const lastRow = 4 + dataRows.length;

  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Debt Covenant Compliance Certificate",
      clip(engagement?.clientName ?? covReport.documentName),
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ? `Prepared by: ${engagement.preparedBy}` : ""),
      `Overall: ${covReport.overallStatus}`,
      covReport.evaluatedAtIso,
    ],
    [
      "Breaches",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"BREACH")`, cachedValue: covReport.breachCount } : 0,
      "Rounding-Ambiguous",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"AMBIGUOUS_ROUNDING")`, cachedValue: covReport.ambiguousCount } : 0,
      "Compliant (PASS)",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"PASS")`, cachedValue: covReport.passCount } : 0,
      "Insufficient Data",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"INSUFFICIENT_DATA")`, cachedValue: covReport.insufficientCount } : 0,
    ],
    [],
    ["ID", "Covenant", "Period", "Limit", "Actual", "Exact Rounding Interval", "Headroom", "Verdict", "Mathematical Proof"],
    ...dataRows,
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_Covenants", rows }]);
}

/** v2.4.0: Export a Forensic & Benford's Law Audit `.xlsx` workbook with live `=SUM` / `=COUNTIF` checks! */
export function exportForensicReportXlsx(
  report: ForensicAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const benfordRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Forensic & Benford's Law Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(engagement?.engagementPeriod ?? ""),
      `Conformity: ${report.benford.conformity}`,
      `MAD: ${report.benford.mad.toFixed(4)}`,
      `Chi-Square: ${report.benford.chiSquare.toFixed(2)}`,
    ],
    [
      "Sample Size",
      { formula: "=SUM(B5:B13)", cachedValue: report.sampleSize },
      "Round $1K Plug %",
      `${report.roundNumberPct.toFixed(1)}% (${report.roundNumberCount}/${report.eligibleRoundCount})`,
      "Duplicate Groups / Outliers",
      `${report.duplicateGroupCount} / ${report.outlierCount}`,
    ],
    [],
    ["Leading Digit", "Observed Count", "Observed %", "Benford Expected %", "Deviation (pp)", "Z-Score"],
    ...report.benford.buckets.map((b) => [
      b.digit,
      b.observedCount,
      Number(b.observedPct.toFixed(2)),
      Number(b.expectedPct.toFixed(2)),
      Number(b.deviationPct.toFixed(2)),
      Number(b.zScore.toFixed(2)),
    ]),
    // RT14-12: Emit forensic/scanned/sample-size warnings into `_Crossfoot_Benford` sheet!
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const findingRows: SimpleSheetInput["rows"] = report.findings.map((f) => [
    clip(f.id),
    f.severity,
    f.kind,
    clip(f.title),
    clip(f.detail),
    clip(f.sampleRefs.join("; ")),
  ]);
  const lastFRow = 4 + findingRows.length;
  const redCount = report.findings.filter((f) => f.severity === "RED").length;
  const amberCount = report.findings.filter((f) => f.severity === "AMBER").length;

  const anomaliesSheet: SimpleSheetInput["rows"] = [
    ["Crossfoot Forensic Anomaly Findings", clip(report.sourceName), report.evaluatedAtIso],
    [
      "RED Anomalies",
      lastFRow >= 5 ? { formula: `=COUNTIF(B5:B${lastFRow},"RED")`, cachedValue: redCount } : 0,
      "AMBER Anomalies",
      lastFRow >= 5 ? { formula: `=COUNTIF(B5:B${lastFRow},"AMBER")`, cachedValue: amberCount } : 0,
    ],
    [],
    ["ID", "Severity", "Kind", "Title", "Detail", "Sample Refs"],
    ...findingRows,
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Benford", rows: benfordRows },
    { name: "_Crossfoot_Forensics", rows: anomaliesSheet },
  ]);
}

/** v2.5.0: Export Multi-Period Financial Variance Bridge `.xlsx` with live `=COUNTIF` favorable/unfavorable checks! */
export function exportVarianceBridgeXlsx(
  report: PeriodVarianceBridgeReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const microToNum = (m: bigint) => Number(m) / 1_000_000;
  const dataRows: SimpleSheetInput["rows"] = report.items.map((it) => [
    clip(it.id),
    clip(it.label),
    it.isPercent ? "Percent" : it.isCostOrLiability ? "Cost / Liability" : "Revenue / Profit / Asset",
    // RT15-16: Preserve full 6-decimal micro precision & currency/percent clarity!
    it.isPercent ? `${microToNum(it.priorMicro).toFixed(2)}%` : Number(microToNum(it.priorMicro).toFixed(6)),
    it.isPercent ? `${microToNum(it.currentMicro).toFixed(2)}%` : Number(microToNum(it.currentMicro).toFixed(6)),
    it.isPercent
      ? `${it.deltaMicro >= 0n ? "+" : ""}${microToNum(it.deltaMicro).toFixed(2)} pp`
      : Number(microToNum(it.deltaMicro).toFixed(6)),
    it.isPercent
      ? it.deltaBps !== undefined
        ? `${it.deltaBps >= 0 ? "+" : ""}${Math.round(it.deltaBps)} bps`
        : "—"
      : it.deltaPct !== undefined
        ? `${it.deltaPct >= 0 ? "+" : ""}${(it.deltaPct * 100).toFixed(2)}%`
        : it.signFlipped
          ? "SIGN FLIP"
          : "N/M",
    it.direction,
  ]);
  const lastRow = 4 + dataRows.length;

  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Multi-Period Financial Variance Bridge",
      clip(engagement?.clientName ?? report.sourceName),
      `${clip(report.priorPeriod)} -> ${clip(report.currentPeriod)}`,
      report.evaluatedAtIso,
    ],
    [
      "Favorable Drivers",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"FAVORABLE")`, cachedValue: report.totalFavorableCount } : 0,
      "Unfavorable Drivers",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"UNFAVORABLE")`, cachedValue: report.totalUnfavorableCount } : 0,
      "Matched Line Items",
      report.items.length,
    ],
    [],
    [
      "ID",
      "Line Item",
      "Class",
      clip(report.priorPeriod),
      clip(report.currentPeriod),
      "Variance (Δ)",
      "Δ % / bps",
      "Polarity",
    ],
    ...dataRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_Variance", rows }]);
}

/** v2.6.0: Export 3-Statement Integrated Financial Model Audit `.xlsx` with live `=COUNTIF` PASS/FAIL/WARNING checks! */
export function exportModelAuditXlsx(
  report: ThreeStatementAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const microToNum = (m: bigint) => Number((Number(m) / 1_000_000).toFixed(6));
  const dataRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.period),
    clip(c.kind),
    clip(c.title),
    microToNum(c.expectedMicro),
    microToNum(c.actualMicro),
    microToNum(c.varianceMicro),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastRow = 4 + dataRows.length;

  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot 3-Statement Integrated Model Audit",
      clip(engagement?.clientName ?? report.fileName),
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Failed Breaks",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"FAIL")`, cachedValue: report.failCount } : 0,
      "Warnings",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"WARNING")`, cachedValue: report.warningCount } : 0,
    ],
    [],
    ["ID", "Period", "Check Kind", "Title", "Expected", "Actual", "Variance", "Status", "Cells", "Detail"],
    ...dataRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_ModelAudit", rows }]);
}

/** v2.7.0: Export CFO Working Capital & KPI Benchmark `.xlsx` with live `=COUNTIF` health counts! */
export function exportKpiBenchmarkXlsx(
  report: KpiBenchmarkReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const dataRows: SimpleSheetInput["rows"] = report.metrics.map((m) => [
    clip(m.id),
    clip(m.category),
    clip(m.name),
    clip(m.period),
    Number.isFinite(m.value) ? Number(m.value.toFixed(4)) : 0,
    clip(m.formattedValue),
    clip(m.formulaText),
    m.status,
    clip(m.benchmarkNote),
  ]);
  const lastRow = 4 + dataRows.length;
  const rows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Working Capital & CFO KPI Benchmarks",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.periodEvaluated),
      report.evaluatedAtIso,
    ],
    [
      "Alerts",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"ALERT")`, cachedValue: report.alertCount } : 0,
      "Watch",
      lastRow >= 5 ? { formula: `=COUNTIF(H5:H${lastRow},"WATCH")`, cachedValue: report.watchCount } : 0,
      "Healthy / Strong",
      lastRow >= 5
        ? {
            formula: `=COUNTIF(H5:H${lastRow},"HEALTHY")+COUNTIF(H5:H${lastRow},"STRONG")`,
            cachedValue: report.healthyCount,
          }
        : 0,
      "Total KPIs",
      report.metrics.length,
    ],
    [],
    ["ID", "Category", "KPI", "Period", "Numeric Value", "Formatted", "Formula", "Health", "Benchmark Note"],
    ...dataRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];
  return buildCleanXlsxBytes([{ name: "_Crossfoot_KPIs", rows }]);
}

/** v2.8.0: Export Institutional DCF, Enterprise Value Bridge & Valuation Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportValuationAuditXlsx(
  report: ValuationAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot DCF, EV Bridge & Valuation Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.periodEvaluated),
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const bridgeRows: SimpleSheetInput["rows"] = [
    ["Enterprise Value Bridge", clip(report.periodEvaluated), report.currency],
    [],
    ["Sign", "Component", "Numeric Amount", "Formatted"],
    ...report.evBridge.map((b) => [
      b.sign,
      clip(b.label),
      Number.isFinite(b.value) ? Number(b.value.toFixed(4)) : 0,
      clip(b.formattedValue),
    ]),
    [],
    ["Trading & Deal Multiples"],
    ["ID", "Multiple", "Computed", "Reported", "Status", "Formula", "Note"],
    ...report.multiples.map((m) => [
      clip(m.id),
      clip(m.name),
      clip(m.formattedComputed),
      clip(m.formattedReported ?? "—"),
      m.status,
      clip(m.formulaText),
      clip(m.note),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Valuation", rows: auditRows },
    { name: "_Crossfoot_EV_Multiples", rows: bridgeRows },
  ]);
}

/** v2.9.0: Export Multi-Currency FX Translation & Constant-Currency Attribution Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportFxTranslationAuditXlsx(
  report: FxTranslationAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot FX Translation & Constant-Currency Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `${clip(report.priorPeriod)} -> ${clip(report.currentPeriod)}`,
      `${report.localCurrency}/${report.reportingCurrency}`,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const attrRows: SimpleSheetInput["rows"] = [
    [
      "Constant-Currency & FX Impact Attribution",
      `${report.localCurrency} -> ${report.reportingCurrency}`,
      `${clip(report.priorPeriod)} -> ${clip(report.currentPeriod)}`,
    ],
    [],
    [
      "ID",
      "Line Item",
      "Basis",
      `Prior (${report.localCurrency})`,
      `Current (${report.localCurrency})`,
      "Prior FX",
      "Current FX",
      `Prior (${report.reportingCurrency})`,
      `Current (${report.reportingCurrency})`,
      "Organic Δ (CC)",
      "FX Impact Δ",
      "Reported %",
      "CC %",
      "FX (bps)",
      "Direction",
    ],
    ...report.attributions.map((a) => [
      clip(a.id),
      clip(a.label),
      a.rateBasis,
      Number(a.priorLocal.toPrecision(12)),
      Number(a.currentLocal.toPrecision(12)),
      Number(a.priorFxRate.toPrecision(12)),
      Number(a.currentFxRate.toPrecision(12)),
      Number(a.priorReported.toPrecision(12)),
      Number(a.currentReported.toPrecision(12)),
      Number(a.organicDelta.toPrecision(12)),
      Number(a.fxImpactDelta.toPrecision(12)),
      a.reportedGrowthPct !== undefined ? Number(a.reportedGrowthPct.toFixed(2)) : "",
      a.ccGrowthPct !== undefined ? Number(a.ccGrowthPct.toFixed(2)) : "",
      a.fxImpactBps !== undefined ? Number(a.fxImpactBps.toFixed(1)) : "",
      a.direction,
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_FX_Audit", rows: auditRows },
    { name: "_Crossfoot_FX_Bridge", rows: attrRows },
  ]);
}

/** v3.0.0: Export Unified Institutional IC Deal-Room Diligence Binder `.xlsx` with live `=COUNTIF` scorecard! */
export function exportDealRoomAuditXlsx(
  report: DealRoomDiligenceReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const pillarRows: SimpleSheetInput["rows"] = report.pillars.map((p) => [
    clip(p.name),
    p.status,
    p.score !== null ? p.score : "N/A",
    p.weight,
    p.passCount,
    p.warningCount,
    p.failCount,
    clip(p.headline),
  ]);
  const lastPillarRow = 4 + pillarRows.length;

  const execRows: SimpleSheetInput["rows"] = [
    [
      `Crossfoot v${CROSSFOOT_VERSION} Institutional IC Deal-Room Diligence Scorecard`,
      clip(engagement?.clientName ?? report.sourceName),
      `Score: ${report.compositeScore}/100 (Grade ${report.grade})`,
      report.overallVerdict,
      report.evaluatedAtIso,
    ],
    [
      "Passed Pillars",
      { formula: `=COUNTIF(B5:B${lastPillarRow},"PASS")`, cachedValue: report.pillars.filter((p) => p.status === "PASS").length },
      "Warning Pillars",
      { formula: `=COUNTIF(B5:B${lastPillarRow},"WARNING")`, cachedValue: report.pillars.filter((p) => p.status === "WARNING").length },
      "Failed Pillars",
      { formula: `=COUNTIF(B5:B${lastPillarRow},"FAIL")`, cachedValue: report.pillars.filter((p) => p.status === "FAIL").length },
      "Critical Flags",
      { formula: `=_Crossfoot_RedFlags!B2`, cachedValue: report.criticalCount },
    ],
    [],
    ["Diligence Pillar", "Status", "Score", "Weight %", "Pass", "Warn", "Fail", "Executive Summary"],
    ...pillarRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const flagRows: SimpleSheetInput["rows"] = report.redFlags.map((rf) => [
    clip(rf.id),
    rf.priority,
    clip(rf.pillarName),
    clip(rf.title),
    clip(rf.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(rf.detail),
  ]);
  const lastFlagRow = 4 + flagRows.length;

  const redFlagSheetRows: SimpleSheetInput["rows"] = [
    ["Executive Red-Flag Register", clip(engagement?.clientName ?? report.sourceName), report.overallVerdict],
    [
      "Critical",
      lastFlagRow >= 5 ? { formula: `=COUNTIF(B5:B${lastFlagRow},"CRITICAL")`, cachedValue: report.criticalCount } : 0,
      "High",
      lastFlagRow >= 5 ? { formula: `=COUNTIF(B5:B${lastFlagRow},"HIGH")`, cachedValue: report.highCount } : 0,
      "Medium",
      lastFlagRow >= 5 ? { formula: `=COUNTIF(B5:B${lastFlagRow},"MEDIUM")`, cachedValue: report.mediumCount } : 0,
    ],
    [],
    ["ID", "Priority", "Pillar", "Issue", "Cells", "Detail"],
    ...flagRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const sheets: SimpleSheetInput[] = [
    { name: "_Crossfoot_IC_Scorecard", rows: execRows },
    { name: "_Crossfoot_RedFlags", rows: redFlagSheetRows },
  ];
  // RT113-01: Include _Crossfoot_XPillar summary tab in IC Deal-Room Binder whenever >=2 pillars cross-check!
  if (report.crossPillarConsistency && report.crossPillarConsistency.overallStatus !== "INCOMPLETE") {
    const xp = report.crossPillarConsistency;
    const xpRows: SimpleSheetInput["rows"] = [
      ["Cross-Pillar Financial Consistency & Contradiction Summary", clip(engagement?.clientName ?? report.sourceName), xp.overallStatus],
      ["Active Pillars", xp.activePillarsHarvested, "Pass", xp.passCount, "Fail", xp.failCount, "Scale Drift", xp.scaleDriftCount, "Currency Conflicts", xp.currencyConflictCount],
      [],
      ["ID", "Period", "Metric", "Pillar A", "Pillar B", "Status", "Detail"],
      ...xp.checks.map((c) => [
        clip(c.id),
        clip(c.period),
        clip(c.metricName),
        clip(c.pillarA),
        clip(c.pillarB),
        c.status,
        clip(c.detail),
      ]),
    ];
    sheets.push({ name: "_Crossfoot_XPillar", rows: xpRows });
  }
  return buildCleanXlsxBytes(sheets);
}

/** v3.1.0: Export SaaS ARR Waterfall, NDR/GRR Retention & Unit Economics Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportSaasCohortAuditXlsx(
  report: SaasCohortAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot SaaS ARR Waterfall & Cohort Retention Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.periodEvaluated),
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const wfRows: SimpleSheetInput["rows"] = [
    ["SaaS ARR Waterfall & Unit Economics", clip(report.periodEvaluated), report.currency],
    [],
    ["Sign", "ARR Component", "Numeric Amount", "Formatted", "Cell"],
    ...report.waterfall.map((w) => [
      w.sign,
      clip(w.label),
      Number.isFinite(w.value) ? Number(w.value.toFixed(4)) : null,
      clip(w.formattedValue),
      w.ref ? clip(`${w.ref.sheet}!${w.ref.address}`) : "—",
    ]),
    [],
    ["SaaS Retention & Unit Economics KPIs"],
    ["ID", "Metric", "Numeric", "Computed", "Reported", "Health", "Formula", "Benchmark Note"],
    ...report.metrics.map((m) => [
      clip(m.id),
      clip(m.name),
      Number.isFinite(m.value) ? Number(m.value.toFixed(4)) : null,
      clip(m.formattedValue),
      clip(m.formattedReported ?? "—"),
      m.status,
      clip(m.formulaText),
      clip(m.benchmarkNote),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SaaS_Audit", rows: auditRows },
    { name: "_Crossfoot_ARR_Waterfall", rows: wfRows },
  ]);
}

/** v3.2.0: Export Cap Table, Option Pool, SAFE & ASC 260 Diluted EPS Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportCapTableAuditXlsx(
  report: CapTableAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot Cap Table, SAFE & ASC 260 Diluted EPS Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const wfRows: SimpleSheetInput["rows"] = [
    ["Fully Diluted Cap Table Waterfall", clip(engagement?.clientName ?? report.sourceName), report.currency],
    [],
    ["Security / Class", "Shares", "Computed %", "Reported %", "Cell"],
    ...report.holders.map((h) => [
      clip(h.label),
      Number.isFinite(h.shares) ? Number(h.shares.toFixed(4)) : null,
      h.computedOwnershipPct !== undefined ? Number(h.computedOwnershipPct.toFixed(4)) : null,
      h.reportedOwnershipPct !== undefined ? Number(h.reportedOwnershipPct.toFixed(4)) : null,
      h.ref ? clip(`${h.ref.sheet}!${h.ref.address}`) : "—",
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CapTable_Audit", rows: auditRows },
    { name: "_Crossfoot_CapTable_Waterfall", rows: wfRows },
  ]);
}

/** v3.3.0: Export LBO / Debt Schedule, PIK Interest & Cash Sweep Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportDebtScheduleAuditXlsx(
  report: DebtScheduleAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.tranche ?? "Consolidated"),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot LBO / Debt Schedule, PIK & Cash Sweep Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.periodEvaluated ?? "Multi-Period"),
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(H5:H${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(H5:H${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(H5:H${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Tranche", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const trancheRows: SimpleSheetInput["rows"] = [
    ["Debt Tranche Roll-Forward Schedule", clip(engagement?.clientName ?? report.sourceName), report.currency],
    [],
    [
      "Sheet",
      "Tranche",
      "Period",
      "Beginning",
      "Draws",
      "PIK Interest",
      "Mandatory Amort",
      "Optional Sweep",
      "Ending",
      "Commitment",
      "Cash Rate",
      "PIK Rate",
      "Cash Interest",
      "Unused Fee",
    ],
    ...report.tranches.map((t) => [
      clip(t.sheet),
      clip(t.trancheName),
      clip(t.period),
      t.beginningBalance ?? null,
      t.draws ?? null,
      t.pikInterest ?? null,
      t.mandatoryAmort ?? null,
      t.optionalSweep ?? null,
      t.endingBalance ?? null,
      t.commitmentLimit ?? null,
      t.cashInterestRate !== undefined ? { value: t.cashInterestRate, styleIdx: 2 } : null,
      t.pikRate !== undefined ? { value: t.pikRate, styleIdx: 2 } : null,
      t.cashInterestExpense ?? null,
      t.unusedFee ?? null,
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Debt_Audit", rows: auditRows },
    { name: "_Crossfoot_Debt_Tranches", rows: trancheRows },
  ]);
}

/** v3.4.0: Export M&A Purchase Price Allocation (ASC 805 PPA) & EPS Accretion/Dilution Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportMergerAuditXlsx(
  report: MergerAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot M&A PPA (ASC 805) & EPS Accretion/Dilution Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.sheetEvaluated ?? "Merger Model"),
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(F5:F${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const m = report.metrics;
  const summaryRows: SimpleSheetInput["rows"] = [
    ["M&A Deal Summary & ASC 805 PPA", clip(engagement?.clientName ?? report.sourceName), report.currency],
    [],
    ["Metric", "Value"],
    ["Purchase Equity Value", m.purchaseEquityValue ?? null],
    ["Total Sources", m.totalSources ?? null],
    ["Total Uses", m.totalUses ?? null],
    ["Cash Consideration", m.cashConsideration ?? null],
    ["Stock Consideration", m.stockConsideration ?? null],
    ["New DTL Created (ASC 805-740)", m.newDtlCreated ?? null],
    ["New Goodwill Created (ASC 805)", m.newGoodwillCreated ?? null],
    ["Stock Exchange Ratio", m.exchangeRatio ?? null],
    ["New Acquirer Shares Issued", m.newSharesIssued ?? null],
    ["Pro Forma Diluted Shares", m.proFormaShares ?? null],
    ["Standalone Acquirer EPS", m.standaloneEps ?? null],
    ["Pro Forma Combined EPS", m.proFormaEps ?? null],
    ["EPS Accretion / (Dilution) ($)", m.accretionDollars ?? null],
    ["EPS Accretion / (Dilution) (%)", m.accretionPct !== undefined ? { value: m.accretionPct, styleIdx: 2 } : null],
    ["Deal Verdict", m.verdictLabel ?? "—"],
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Merger_Audit", rows: auditRows },
    { name: "_Crossfoot_PPA_Summary", rows: summaryRows },
  ]);
}

/** v3.5.0: Export ASC 842 / IFRS 16 Lease Liability & ROU Asset Amortization Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportLeaseAuditXlsx(
  report: LeaseAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "Day 1"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 842 / IFRS 16 Lease Liability & ROU Asset Audit",
      clip(engagement?.clientName ?? report.sourceName),
      clip(report.metrics.standardLabel),
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const m = report.metrics;
  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 1 } : null);
  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 842 / IFRS 16 Lease Amortization Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      m.standardLabel,
      report.currency,
    ],
    [
      "IBR",
      m.discountRateIbr !== undefined ? { value: m.discountRateIbr, styleIdx: 2 } : null,
      "Term",
      m.termPeriods ?? m.periodCount,
      "Frequency",
      m.frequency,
      "Timing",
      m.paymentTiming,
    ],
    [
      "Initial Liability",
      numCell(m.initialLeaseLiability),
      "Initial ROU Asset",
      numCell(m.initialRouAsset),
      "IDC",
      numCell(m.initialDirectCosts),
      "Prepaid Rent",
      numCell(m.prepaidRent),
      "Lease Incentives",
      numCell(m.leaseIncentives),
    ],
    [],
    [
      "Period",
      "Beg Lease Liability",
      "Cash Payment",
      "Interest Accretion",
      "End Lease Liability",
      "Beg ROU Asset",
      "ROU Amortization",
      "End ROU Asset",
      "SL Lease Expense",
      "Total Lease Expense",
      "Current Liability",
      "Non-Current Liability",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.beginningLiability),
      numCell(s.cashPayment),
      numCell(s.interestAccretion),
      numCell(s.endingLiability),
      numCell(s.beginningRou),
      numCell(s.rouAmortization),
      numCell(s.endingRou),
      numCell(s.straightLineExpense),
      numCell(s.totalLeaseExpense),
      numCell(s.currentLiability),
      numCell(s.nonCurrentLiability),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Lease_Audit", rows: auditRows },
    { name: "_Crossfoot_Lease_Schedule", rows: scheduleRows },
  ]);
}

/** v3.6.0: Export ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit `.xlsx` with live `=COUNTIF` checks! */
export function exportRevRecAuditXlsx(
  report: RevRecAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  // RT26-18: Avoid hardcoded `$` currency style on EUR/GBP reports & include all 6 adjustment/contract-asset waterfall columns!
  const numCell = (v?: number) =>
    v !== undefined ? (report.currency === "USD" ? { value: v, styleIdx: 1 } : v) : null;
  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 606 / IFRS 15 Deferred Revenue, Billings, RPO & Contract Asset Waterfall",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Beg Deferred Rev",
      "Billings",
      "Recognized Revenue",
      "DefRev Adj",
      "End Deferred Rev",
      "Current DefRev",
      "Non-Current DefRev",
      "Beg RPO",
      "New Bookings",
      "RPO Adj / Cancellations",
      "End RPO",
      "cRPO",
      "Non-Current RPO",
      "Unbilled Backlog",
      "Beg Contract Asset",
      "Unbilled Rev Recognized",
      "Transferred to AR",
      "End Contract Asset",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.beginningDeferredRev),
      numCell(s.billings),
      numCell(s.recognizedRevenue),
      numCell(s.deferredRevAdjustment),
      numCell(s.endingDeferredRev),
      numCell(s.currentDeferredRev),
      numCell(s.nonCurrentDeferredRev),
      numCell(s.beginningRpo),
      numCell(s.newBookings),
      numCell(s.rpoAdjustment),
      numCell(s.endingRpo),
      numCell(s.currentRpo),
      numCell(s.nonCurrentRpo),
      numCell(s.unbilledBacklog),
      numCell(s.beginningContractAsset),
      numCell(s.unbilledRevRecognized),
      numCell(s.transferredToAr),
      numCell(s.endingContractAsset),
    ]),
    ...(report.sspAllocations.length > 0
      ? [
          [],
          ["ASC 606-10-32-31 Relative SSP Allocation"],
          ["Performance Obligation", "Standalone Selling Price (SSP)", "SSP Weight", "Allocated Price", "Expected Allocated"],
          ...report.sspAllocations.map((row) => [
            clip(row.obligation),
            numCell(row.ssp),
            { value: row.sspWeightPct, styleIdx: 2 },
            numCell(row.allocatedPrice),
            numCell(row.expectedAllocatedPrice),
          ]),
        ]
      : []),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_RevRec_Audit", rows: auditRows },
    { name: "_Crossfoot_RevRec_Schedule", rows: scheduleRows },
  ]);
}

/** v3.7.0: Export ASC 740 / IAS 12 Income Tax Provision, ETR Reconciliation, DTA/DTL & NOL Audit `.xlsx` with live `=COUNTIF`! */
export function exportTaxProvisionAuditXlsx(
  report: TaxProvisionAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 740 / IAS 12 Income Tax Provision, ETR & DTA/NOL Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) =>
    v !== undefined ? (report.currency === "USD" ? { value: v, styleIdx: 1 } : v) : null;
  // RT31-18: Use 2-decimal `0.00%` (styleIdx: 4) so ASC 326 loss rates like 0.25% display cleanly!
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 740 / IAS 12 Income Tax Provision, ETR, DTA/DTL & NOL Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Pre-Tax Income (EBT)",
      "Current Tax",
      "Deferred Tax",
      "Total Tax Provision",
      "Statutory Rate",
      "Effective Tax Rate",
      "Gross DTA",
      "Valuation Allowance",
      "Net DTA",
      "Gross DTL",
      "Beg Net DTA/(DTL)",
      "OCI/Acq/FX Adj",
      "End Net DTA/(DTL)",
      "Beg NOL",
      "NOL Generated",
      "NOL Utilized",
      "NOL Expired/§382",
      "NOL Adj",
      "End NOL",
      "Taxable Income Pre-NOL",
      "Beg UTB",
      "UTB Curr Additions",
      "UTB Prior Increases",
      "UTB Prior Decreases",
      "UTB Settlements",
      "UTB Lapses",
      "End UTB",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.preTaxIncome),
      numCell(s.currentTaxTotal),
      numCell(s.deferredTaxTotal),
      numCell(s.totalTaxProvision),
      pctCell(s.statutoryRatePct),
      pctCell(s.effectiveTaxRatePct),
      numCell(s.grossDta),
      numCell(s.valuationAllowance),
      numCell(s.netDta),
      numCell(s.grossDtl),
      numCell(s.begNetDtaDtl),
      numCell(s.deferredTaxOciAdj),
      numCell(s.endNetDtaDtl),
      numCell(s.begNol),
      numCell(s.nolGenerated),
      numCell(s.nolUtilized),
      numCell(s.nolExpired),
      numCell(s.nolAdjustment),
      numCell(s.endNol),
      numCell(s.taxableIncomeBeforeNol),
      numCell(s.begUtb),
      numCell(s.utbCurrentAdditions),
      numCell(s.utbPriorIncreases),
      numCell(s.utbPriorDecreases),
      numCell(s.utbSettlements),
      numCell(s.utbLapses),
      numCell(s.endUtb),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Tax_Audit", rows: auditRows },
    { name: "_Crossfoot_Tax_Schedule", rows: scheduleRows },
  ]);
}

/** v3.8.0: Export ASC 718 / IFRS 2 Stock-Based Compensation & Black-Scholes Audit `.xlsx` with live `=COUNTIF`! */
export function exportSbcAuditXlsx(
  report: SbcAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 718 / IFRS 2 Stock-Based Compensation & Black-Scholes Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) =>
    v !== undefined ? (report.currency === "USD" ? { value: v, styleIdx: 1 } : v) : null;
  // RT31-18: Use 2-decimal `0.00%` (styleIdx: 4) so ASC 326 loss rates like 0.25% display cleanly!
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  const plainNum = (v?: number) => (v !== undefined ? v : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 718 / IFRS 2 Stock-Based Compensation, Black-Scholes & Rollforward Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Beg Outstanding",
      "Granted",
      "Exercised/Vested",
      "Forfeited",
      "Expired/Cancelled",
      "End Outstanding",
      "Exercisable End",
      "Stock Price",
      "Exercise Price / WAEP",
      "Expected Term (Yrs)",
      "Volatility",
      "Risk-Free Rate",
      "Dividend Yield",
      "FV / Option",
      "Total Grant FV",
      "Vesting Years",
      "Forfeiture Rate",
      "COGS SBC",
      "R&D SBC",
      "S&M SBC",
      "G&A SBC",
      "Other Dept SBC",
      "Total SBC Expense",
      "Beg Unrecognized",
      "New Grants Unrec",
      "Forfeited Unrec",
      "End Unrecognized",
      "Remaining Years",
      "Aggregate Intrinsic Value",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      plainNum(s.begOutstanding),
      plainNum(s.granted),
      plainNum(s.exercisedOrVested),
      plainNum(s.forfeited),
      plainNum(s.expiredOrCancelled),
      plainNum(s.endOutstanding),
      plainNum(s.exercisableOrVestedEnd),
      // RT28-12: Preserve decimal precision on per-share prices (avoid integer `$#,##0` styleIdx 1 rounding `$9.63` -> `$10`!)
      plainNum(s.stockPrice),
      plainNum(s.exercisePriceWaep),
      plainNum(s.expectedTermYears),
      pctCell(s.expectedVolatility),
      pctCell(s.riskFreeRate),
      pctCell(s.dividendYield),
      plainNum(s.grantDateFairValuePerShare),
      numCell(s.totalGrantDateFairValue),
      plainNum(s.vestingPeriodYears),
      pctCell(s.forfeitureRate),
      numCell(s.sbcCogs),
      numCell(s.sbcRd),
      numCell(s.sbcSm),
      numCell(s.sbcGa),
      numCell(s.sbcOtherDept),
      numCell(s.totalSbcExpense),
      numCell(s.begUnrecognizedComp),
      numCell(s.newGrantsUnrecComp),
      numCell(s.forfeitedUnrecComp),
      numCell(s.endUnrecognizedComp),
      plainNum(s.weightedAvgRemainingYears),
      numCell(s.aggregateIntrinsicValue),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SBC_Audit", rows: auditRows },
    { name: "_Crossfoot_SBC_Schedule", rows: scheduleRows },
  ]);
}

/** v3.9.0: Export ASC 360 / IAS 16 Fixed Assets (PP&E) & ASC 350 Intangibles Audit `.xlsx` with live `=COUNTIF`! */
export function exportFixedAssetsAuditXlsx(
  report: FixedAssetsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 360 / IAS 16 Fixed Assets (PP&E) & ASC 350 Intangibles Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  // RT29-13: Preserve fractional decimals when non-integer USD amounts exist, AND export ALL 35 extracted rollforward columns!
  const numCell = (v?: number) =>
    v !== undefined
      ? report.currency === "USD" && Math.abs(v - Math.round(v)) < 1e-6
        ? { value: v, styleIdx: 1 }
        : v
      : null;
  const plainNum = (v?: number) => (v !== undefined ? v : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 360 / IAS 16 PP&E & ASC 350 Intangibles Rollforward Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Beg Gross PP&E",
      "CapEx / Additions",
      "Acquisitions PP&E",
      "CIP Transfers",
      "Disposals Gross",
      "FX/Reclass Gross",
      "End Gross PP&E",
      "Beg Accum Depr",
      "Depreciation Expense",
      "Disposals Accum Depr",
      "PP&E Impairment",
      "FX/Reclass Accum",
      "End Accum Depr",
      "Beg Net PP&E",
      "End Net PP&E",
      "Disposal Proceeds",
      "Disposal NBV",
      "Gain/(Loss) on Disposal",
      "Useful Life (Yrs)",
      "Salvage Value",
      "Depreciable Base",
      "Beg Gross Intangibles",
      "Additions Intangibles",
      "Disposals Gross Intangibles",
      "FX/Reclass Gross Intangibles",
      "End Gross Intangibles",
      "Beg Accum Amort",
      "Amortization Expense",
      "Disposals Accum Amort",
      "Intangibles Impairment",
      "FX/Reclass Accum Amort",
      "End Accum Amort",
      "Beg Net Intangibles",
      "End Net Intangibles",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.begGrossPpe),
      numCell(s.capexAdditions),
      numCell(s.acquisitionsPpe),
      numCell(s.cipTransfers),
      numCell(s.disposalsGrossPpe),
      numCell(s.fxReclassGrossPpe),
      numCell(s.endGrossPpe),
      numCell(s.begAccumDepr),
      numCell(s.deprExpense),
      numCell(s.disposalsAccumDepr),
      numCell(s.impairmentPpe),
      numCell(s.fxReclassAccumDepr),
      numCell(s.endAccumDepr),
      numCell(s.begNetPpe),
      numCell(s.endNetPpe),
      numCell(s.disposalProceeds),
      numCell(s.disposalNbv),
      numCell(s.disposalGainLoss),
      plainNum(s.usefulLifeYears),
      numCell(s.salvageValue),
      numCell(s.depreciableBase),
      numCell(s.begGrossIntangibles),
      numCell(s.additionsIntangibles),
      numCell(s.disposalsGrossIntangibles),
      numCell(s.fxReclassGrossIntangibles),
      numCell(s.endGrossIntangibles),
      numCell(s.begAccumAmort),
      numCell(s.amortExpense),
      numCell(s.disposalsAccumAmort),
      numCell(s.impairmentIntangibles),
      numCell(s.fxReclassAccumAmort),
      numCell(s.endAccumAmort),
      numCell(s.begNetIntangibles),
      numCell(s.endNetIntangibles),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_PPE_Audit", rows: auditRows },
    { name: "_Crossfoot_PPE_Schedule", rows: scheduleRows },
  ]);
}

/** v4.0.0: Export ASC 330 / IAS 2 Inventory Valuation (FIFO/LIFO/NRV) & COGS Rollforward Audit `.xlsx` with live `=COUNTIF`! */
export function exportInventoryAuditXlsx(
  report: InventoryAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 330 / IAS 2 Inventory Valuation & COGS Rollforward Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) =>
    v !== undefined
      ? report.currency === "USD" && Math.abs(v - Math.round(v)) < 1e-6
        ? { value: v, styleIdx: 1 }
        : v
      : null;
  const plainNum = (v?: number) => (v !== undefined ? v : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 330 / IAS 2 Inventory Rollforward, LIFO Reserve, LCNRV & Unit Costing Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Beg Inventory",
      "Purchases / Production",
      "Direct Labor",
      "Mfg Overhead",
      "Acquisitions Inv",
      "COGS",
      "Write-Down / Shrinkage",
      "FX/Reclass Inv",
      "End Inventory",
      "Raw Materials",
      "Work-in-Process",
      "Finished Goods",
      "Merchandise / Supplies",
      "Gross Inventory",
      "Obsolescence Reserve",
      "FIFO Inventory",
      "Beg LIFO Reserve",
      "LIFO Reserve Change",
      "End LIFO Reserve",
      "LIFO Inventory",
      "Inventory Cost",
      "Est Selling Price",
      "Costs to Complete/Sell",
      "NRV",
      "LCNRV Write-Down",
      "Beg Units",
      "Units Purchased",
      "Units Sold",
      "Units Scrapped",
      "End Units",
      "Cost Goods Available",
      "Units Available",
      "Unit Cost",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.begInventory),
      numCell(s.purchases),
      numCell(s.directLabor),
      numCell(s.mfgOverhead),
      numCell(s.acquisitionsInv),
      numCell(s.cogs),
      numCell(s.writeDownObsolescence),
      numCell(s.fxReclassInv),
      numCell(s.endInventory),
      numCell(s.rawMaterials),
      numCell(s.workInProcess),
      numCell(s.finishedGoods),
      numCell(s.merchandiseSupplies),
      numCell(s.grossInventory),
      numCell(s.obsolescenceReserve),
      numCell(s.fifoInventory),
      numCell(s.begLifoReserve),
      numCell(s.lifoReserveChange),
      numCell(s.lifoReserve),
      numCell(s.lifoInventory),
      numCell(s.inventoryCost),
      numCell(s.estSellingPrice),
      numCell(s.costsToCompleteSell),
      numCell(s.nrv),
      numCell(s.lcnrvWriteDown),
      plainNum(s.begUnits),
      plainNum(s.unitsPurchased),
      plainNum(s.unitsSold),
      plainNum(s.unitsScrapped),
      plainNum(s.endUnits),
      numCell(s.costGoodsAvailable),
      plainNum(s.unitsAvailable),
      plainNum(s.unitCost),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Inv_Audit", rows: auditRows },
    { name: "_Crossfoot_Inv_Schedule", rows: scheduleRows },
  ]);
}

/** v4.1.0: Export ASC 326 / IFRS 9 CECL Allowance for Credit Losses & AR Aging Audit `.xlsx` with live `=COUNTIF`! */
export function exportCeclAuditXlsx(
  report: CeclAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 326 / IFRS 9 CECL Allowance for Credit Losses & AR Aging Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) =>
    v !== undefined
      ? report.currency === "USD" && Math.abs(v - Math.round(v)) < 1e-6
        ? { value: v, styleIdx: 1 }
        : v
      : null;
  // RT31-18: Use 2-decimal `0.00%` (styleIdx: 4) so ASC 326 loss rates like 0.25% display cleanly!
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 326 / IFRS 9 CECL AR Aging, Loss-Rate Matrix & Allowance Rollforward Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Current AR",
      "1-30 Days AR",
      "31-60 Days AR",
      "61-90 Days AR",
      "91-120 Days AR",
      "90+/120+ Days AR",
      "Current Loss Rate",
      "1-30d Loss Rate",
      "31-60d Loss Rate",
      "61-90d Loss Rate",
      "91-120d Loss Rate",
      "90+/120+d Loss Rate",
      "Beg Gross AR",
      "Gross AR",
      "Beg Net AR",
      "Net AR",
      "Beg Allowance",
      "Credit Loss Provision",
      "Write-Offs",
      "Recoveries",
      "FX/Acq Adj",
      "Required Allowance",
      "End Allowance",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.agingCurrent),
      numCell(s.aging1To30),
      numCell(s.aging31To60),
      numCell(s.aging61To90),
      numCell(s.aging91To120),
      numCell(s.agingOver90),
      pctCell(s.rateCurrent),
      pctCell(s.rate1To30),
      pctCell(s.rate31To60),
      pctCell(s.rate61To90),
      pctCell(s.rate91To120),
      pctCell(s.rateOver90),
      numCell(s.begGrossAr),
      numCell(s.grossAr),
      numCell(s.begNetAr),
      numCell(s.netAr),
      numCell(s.begAllowance),
      numCell(s.creditLossProvision),
      numCell(s.writeOffs),
      numCell(s.recoveries),
      numCell(s.fxAcqAllowance),
      numCell(s.requiredAllowance),
      numCell(s.endAllowance),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CECL_Audit", rows: auditRows },
    { name: "_Crossfoot_CECL_Schedule", rows: scheduleRows },
  ]);
}

/** v4.2.0: Export ASC 715 / IAS 19 Defined Benefit Pension & OPEB Audit `.xlsx` with live `=COUNTIF`! */
export function exportPensionAuditXlsx(
  report: PensionAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 715 / IAS 19 Defined Benefit Pension & OPEB Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  // RT32-11: Include all 34 PensionPeriodSnapshot columns & consistent numeric formatting across currencies/decimals!
  // RT33-18: Consistent 2-decimal comma formatting (`styleIdx: 5`) across all monetary values & currencies!
  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 715 / IAS 19 Pension PBO, Plan Assets, Funded Status, NPBC & 10% Corridor Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period",
      "Beg PBO",
      "Service Cost",
      "Interest Cost",
      "Plan Amendments",
      "Actuarial Loss/(Gain)",
      "Participant Contrib (PBO)",
      "Acq/Sett (PBO)",
      "FX Translation (PBO)",
      "Benefits Paid (PBO)",
      "End PBO",
      "Beg Plan Assets",
      "Actual Return",
      "Employer Contrib",
      "Participant Contrib (Assets)",
      "Acq/Sett (Assets)",
      "FX Translation (Assets)",
      "Benefits Paid (Assets)",
      "End Plan Assets",
      "Funded Status",
      "Funded Ratio",
      "Net Pension Liability",
      "Expected Return ($)",
      "Amort Prior Service",
      "Amort Actuarial",
      "Settlement/Curtailment Cost",
      "Net Periodic Benefit Cost",
      "Discount Rate",
      "EROA Rate",
      "Comp Growth Rate",
      "Unrecognized Loss/(Gain)",
      "10% Corridor",
      "Corridor Excess",
      "ARSL (Yrs)",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.begPbo),
      numCell(s.serviceCost),
      numCell(s.interestCost),
      numCell(s.planAmendments),
      numCell(s.actuarialLossGain),
      numCell(s.participantContribPbo),
      numCell(s.acqSettPbo),
      numCell(s.fxPbo),
      numCell(s.benefitsPaidPbo),
      numCell(s.endPbo),
      numCell(s.begPlanAssets),
      numCell(s.actualReturnAssets),
      numCell(s.employerContrib),
      numCell(s.participantContribAssets),
      numCell(s.acqSettAssets),
      numCell(s.fxAssets),
      numCell(s.benefitsPaidAssets),
      numCell(s.endPlanAssets),
      numCell(s.fundedStatus),
      pctCell(s.fundedRatio),
      numCell(s.netPensionLiability),
      numCell(s.expectedReturnAssets),
      numCell(s.amortPriorServiceCost),
      numCell(s.amortActuarialLoss),
      numCell(s.settlementCurtailmentCost),
      numCell(s.netPeriodicBenefitCost),
      pctCell(s.discountRate),
      pctCell(s.eroaRate),
      pctCell(s.compGrowthRate),
      numCell(s.unrecognizedActuarialLoss),
      numCell(s.corridorThreshold),
      numCell(s.corridorExcess),
      s.avgRemainingServiceLife ?? null,
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Pension_Audit", rows: auditRows },
    { name: "_Crossfoot_Pension_Schedule", rows: scheduleRows },
  ]);
}

/** v4.3.0: Export ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit `.xlsx` with live `=COUNTIF`! */
export function exportGoodwillAuditXlsx(
  report: GoodwillAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period / RU", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  // RT33-18: Consistent 2-decimal comma formatting (`styleIdx: 5`) across all monetary values & currencies!
  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 350-20 / IAS 36 Goodwill Rollforward, Reporting Unit Impairment & DCF Headroom Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period / RU",
      "Beg Goodwill",
      "Acquisitions",
      "Disposals",
      "Impairment Loss",
      "Measurement Period Adj",
      "FX Translation",
      "End Goodwill",
      "Gross Goodwill",
      "Accum Impairment",
      "Allocated Goodwill",
      "Carrying Amount",
      "Fair Value",
      "Value in Use (VIU)",
      "FVLCD",
      "Recoverable Amount",
      "Headroom ($)",
      "Headroom %",
      "PV Cash Flows",
      "PV Terminal Value",
      "WACC",
      "Terminal Growth",
      "Indef Intang Carrying",
      "Indef Intang FV",
      "Indef Intang Impairment",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.begGoodwill),
      numCell(s.acquisitions),
      numCell(s.disposals),
      numCell(s.impairmentLoss),
      numCell(s.measurementAdj),
      numCell(s.fxTranslation),
      numCell(s.endGoodwill),
      numCell(s.grossGoodwill),
      numCell(s.accumImpairment),
      numCell(s.allocatedGoodwill),
      numCell(s.carryingAmount),
      numCell(s.fairValue),
      numCell(s.valueInUse),
      numCell(s.fvlcd),
      numCell(s.recoverableAmount),
      numCell(s.headroomAmount),
      pctCell(s.headroomPct),
      numCell(s.pvCashFlows),
      numCell(s.pvTerminalValue),
      pctCell(s.waccRate),
      pctCell(s.terminalGrowthRate),
      numCell(s.indefIntangCarrying),
      numCell(s.indefIntangFairValue),
      numCell(s.indefIntangImpairment),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Goodwill_Audit", rows: auditRows },
    { name: "_Crossfoot_Goodwill_Sched", rows: scheduleRows },
  ]);
}

/** v4.4.0: Export ASC 815 / IFRS 9 Derivatives & Hedge Accounting Audit `.xlsx` with live `=COUNTIF`! */
export function exportHedgeAuditXlsx(
  report: HedgeAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 815 / IFRS 9 Derivatives & Hedge Accounting Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period / Hedge", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 815 / IFRS 9 Derivatives, Hedge Effectiveness, AOCI & Fair Value Basis Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Period / Hedge",
      "Deriv Notional",
      "Hedged Exposure",
      "Hedge Ratio %",
      "ΔFV Derivative",
      "ΔFV Hedged Item",
      "Effectiveness %",
      "Effective OCI",
      "Ineffective P&L",
      "Beg AOCI",
      "Reclass to Earnings",
      "AOCI Tax Effect",
      "End AOCI (Pre-Tax)",
      "End AOCI (Net)",
      "FV Hedge Deriv P&L",
      "FV Hedge Item Adj",
      "FV Hedge Net P&L",
      "Hedged Item Par",
      "Cum Basis Adj",
      "Hedged Item Carrying",
      "Gross Deriv Assets",
      "Gross Deriv Liab",
      "Master Netting",
      "Cash Collateral",
      "Net Deriv Assets",
      "Net Deriv FV",
      "Pre-CVA MTM",
      "CVA",
      "DVA",
      "Post-CVA FV",
    ],
    ...report.schedule.map((s) => [
      clip(s.period),
      numCell(s.derivNotional),
      numCell(s.hedgedExposure),
      pctCell(s.hedgeRatioPct),
      numCell(s.derivFvChange),
      numCell(s.hedgedItemFvChange),
      pctCell(s.effectivenessRatioPct),
      numCell(s.effectivePortionOci),
      numCell(s.ineffectivePortionPl),
      numCell(s.begAoci),
      numCell(s.reclassToEarnings),
      numCell(s.aociTaxEffect),
      numCell(s.endAociPreTax),
      numCell(s.endAoci),
      numCell(s.fvHedgeDerivPl),
      numCell(s.fvHedgeItemAdj),
      numCell(s.fvHedgeNetPl),
      numCell(s.hedgedItemPar),
      numCell(s.cumBasisAdj),
      numCell(s.hedgedItemCarrying),
      numCell(s.grossDerivAssets),
      numCell(s.grossDerivLiabilities),
      numCell(s.masterNettingOffset),
      numCell(s.cashCollateralHeld),
      numCell(s.netDerivAssets),
      numCell(s.netDerivFv),
      numCell(s.preCvaMtm),
      numCell(s.cvaAdj),
      numCell(s.dvaAdj),
      numCell(s.postCvaFv),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Hedge_Audit", rows: auditRows },
    { name: "_Crossfoot_Hedge_Schedule", rows: scheduleRows },
  ]);
}

/** v4.5.0: Export ASC 280 / IFRS 8 Segment Reporting & Geographic Disaggregation Audit `.xlsx` with live `=COUNTIF`! */
export function exportSegmentAuditXlsx(
  report: SegmentAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 280 / IFRS 8 Segment Reporting & Geographic Disaggregation Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Segment / Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 280 / IFRS 8 Operating Segments, Eliminations & Geographic Disaggregation Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Segment / Region",
      "Role",
      "Period",
      "Currency",
      "External Revenue",
      "Intersegment Revenue",
      "Total Revenue",
      "Significant Expenses",
      "Other Segment Items",
      "Segment Profit",
      "Pretax Income",
      "Segment Assets",
      "CapEx",
      "D&A",
      "Long-Lived Assets",
    ],
    ...report.segments.map((s) => [
      clip(s.sheet),
      clip(s.name),
      s.role,
      clip(s.period ?? "—"),
      s.currency,
      numCell(s.externalRevenue),
      numCell(s.intersegmentRevenue),
      numCell(s.totalRevenue),
      numCell(s.significantExpenses),
      numCell(s.otherSegmentItems),
      numCell(s.segmentProfit),
      numCell(s.pretaxIncome),
      numCell(s.segmentAssets),
      numCell(s.capex),
      numCell(s.depreciationAmort),
      numCell(s.longLivedAssets),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Segment_Audit", rows: auditRows },
    { name: "_Crossfoot_Segment_Sched", rows: scheduleRows },
  ]);
}

/** v4.6.0: Export ASC 410/420/450/460 & IAS 37 ARO, Restructuring, Warranty & Contingencies Audit `.xlsx` with live `=COUNTIF`! */
export function exportProvisionAuditXlsx(
  report: ProvisionAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 410/420/450/460 & IAS 37 ARO, Restructuring, Warranty & Contingencies Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 410/420/450/460 & IAS 37 ARO, Restructuring, Warranty & Legal Contingencies Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg ARO",
      "ARO Incurred",
      "ARO Accretion",
      "ARO Settled",
      "ARO Revisions",
      "ARO FX",
      "End ARO",
      "ARO Current",
      "ARO Non-Current",
      "ARO Discount Rate",
      "Beg Restruct",
      "Restruct Charges",
      "Restruct Payments",
      "Restruct Non-Cash",
      "Restruct Reversals",
      "Restruct FX",
      "End Restruct",
      "Beg Warranty",
      "Warranty Issued",
      "Warranty Revisions",
      "Warranty Claims",
      "Warranty FX",
      "End Warranty",
      "Product Revenue",
      "Warranty Rate",
      "Beg Legal",
      "Legal Provision",
      "Legal Settlements",
      "Legal Releases",
      "Legal FX",
      "End Legal",
      "Loss Range Low",
      "Loss Range High",
      "Unaccrued Exposure",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.begAro),
      numCell(s.aroIncurred),
      numCell(s.aroAccretion),
      numCell(s.aroSettled),
      numCell(s.aroRevisions),
      numCell(s.aroFx),
      numCell(s.endAro),
      numCell(s.aroCurrent),
      numCell(s.aroNonCurrent),
      pctCell(s.aroDiscountRatePct),
      numCell(s.begRestruct),
      numCell(s.restructCharges),
      numCell(s.restructPayments),
      numCell(s.restructNonCash),
      numCell(s.restructReversals),
      numCell(s.restructFx),
      numCell(s.endRestruct),
      numCell(s.begWarranty),
      numCell(s.warrantyIssued),
      numCell(s.warrantyRevisions),
      numCell(s.warrantyClaimsPaid),
      numCell(s.warrantyFx),
      numCell(s.endWarranty),
      numCell(s.productRevenue),
      pctCell(s.warrantyAccrualRatePct),
      numCell(s.begLegal),
      numCell(s.legalProvision),
      numCell(s.legalSettlements),
      numCell(s.legalReleases),
      numCell(s.legalFx),
      numCell(s.endLegal),
      numCell(s.lossRangeLow),
      numCell(s.lossRangeHigh),
      numCell(s.unaccruedExposure),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Provisions_Audit", rows: auditRows },
    { name: "_Crossfoot_Provisions_Sched", rows: scheduleRows },
  ]);
}

/** v4.7.0: Export ASC 810 / ASC 323 & IFRS 10 Intercompany Consolidation, NCI & Equity-Method Audit `.xlsx` with live `=COUNTIF`! */
export function exportConsolidationAuditXlsx(
  report: ConsolidationAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 810 / ASC 323 & IFRS 10 Consolidation, NCI & Equity-Method Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  // RT37-17: Format USD with `$#,##0` ONLY when the specific row's currency is USD (never format EUR/GBP rows with `$`)!
  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const rollupRows: SimpleSheetInput["rows"] = [
    [
      "ASC 810 / IFRS 10 Consolidating Worksheet Horizontal Roll-Up Proof",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Currency",
      "Line Item",
      "Parent",
      "Subsidiaries Total",
      "Eliminations",
      "Expected Consolidated",
      "Reported Consolidated",
      "Variance",
      "Status",
    ],
    ...report.rollupLines.map((rl) => [
      clip(rl.sheet),
      rl.currency,
      clip(rl.lineItem),
      numCell(rl.parentValue, rl.currency),
      numCell(rl.subsidiariesTotal, rl.currency),
      numCell(rl.eliminationsValue, rl.currency),
      numCell(rl.expectedConsolidated, rl.currency),
      numCell(rl.reportedConsolidated, rl.currency),
      numCell(rl.variance, rl.currency),
      rl.status,
    ]),
  ];

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 810 NCI Rollforward, Intercompany Unrealized Profit & ASC 323 Equity-Method Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "IC Receivables",
      "IC Payables",
      "IC Revenue",
      "IC Expense",
      "IC Ending Inventory",
      "IC Gross Margin %",
      "Unrealized IC Profit",
      "Consolidated Net Income",
      "Parent Net Income",
      "Subsidiary Net Income",
      "NCI Ownership %",
      "Beg NCI",
      "NCI Net Income",
      "NCI OCI",
      "NCI Dividends",
      "NCI Acquisitions",
      "NCI Disposals",
      "NCI FX/Other",
      "End NCI",
      "Beg Equity-Method",
      "EM Contributions",
      "Affiliate Net Income",
      "EM Ownership %",
      "EM Share of Earnings",
      "EM Share of OCI",
      "EM Dividends Received",
      "EM Basis Amort",
      "EM Impairment/Disposals",
      "EM FX/Other",
      "End Equity-Method",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.icReceivables, s.currency),
      numCell(s.icPayables, s.currency),
      numCell(s.icRevenue, s.currency),
      numCell(s.icExpense, s.currency),
      numCell(s.icEndingInventory, s.currency),
      pctCell(s.icGrossMarginPct),
      numCell(s.unrealizedIcProfit, s.currency),
      numCell(s.consolidatedNetIncome, s.currency),
      numCell(s.parentNetIncome, s.currency),
      numCell(s.subsidiaryNetIncome, s.currency),
      pctCell(s.nciOwnershipPct),
      numCell(s.begNci, s.currency),
      numCell(s.nciNetIncome, s.currency),
      numCell(s.nciOci, s.currency),
      numCell(s.nciDividends, s.currency),
      numCell(s.nciAcquisitions, s.currency),
      numCell(s.nciDisposals, s.currency),
      numCell(s.nciFxOther, s.currency),
      numCell(s.endNci, s.currency),
      numCell(s.begEquityMethod, s.currency),
      numCell(s.emContributions, s.currency),
      numCell(s.affiliateNetIncome, s.currency),
      pctCell(s.emOwnershipPct),
      numCell(s.emShareOfEarnings, s.currency),
      numCell(s.emShareOfOci, s.currency),
      numCell(s.emDividendsReceived, s.currency),
      numCell(s.emBasisAmortization, s.currency),
      numCell(s.emImpairmentDisposals, s.currency),
      numCell(s.emFxOther, s.currency),
      numCell(s.endEquityMethod, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Consol_Audit", rows: auditRows },
    { name: "_Crossfoot_Consol_Rollup", rows: rollupRows },
    { name: "_Crossfoot_Consol_Sched", rows: scheduleRows },
  ]);
}

/** v4.8.0: Export ASC 230 / IAS 7 Statement of Cash Flows, Working Capital Bridge & FCF Audit `.xlsx` with live `=COUNTIF`! */
export function exportCashFlowAuditXlsx(
  report: CashFlowAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 230 / IAS 7 Cash Flow Statement, Working Capital Bridge & FCF Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 230 / IAS 7 Statement of Cash Flows, Working Capital & Free Cash Flow Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Net Income",
      "Non-Cash Adjustments",
      "Working Capital Total",
      "CF ΔAR",
      "CF ΔInventory",
      "CF ΔAP",
      "CF ΔDeferred Rev",
      "Direct Operating Total",
      "Operating Cash Flow (CFO)",
      "CapEx",
      "Investing Components",
      "Investing Cash Flow (CFI)",
      "Financing Components",
      "Financing Cash Flow (CFF)",
      "FX Effect on Cash",
      "Net Change in Cash",
      "Beginning Cash",
      "Ending Cash",
      "Ending Unrestricted Cash",
      "Ending Restricted Cash",
      "Reported FCF",
      "Computed FCF",
      "Cash Conversion (OCF/NI)",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.netIncome, s.currency),
      numCell(s.nonCashAdjustmentsTotal, s.currency),
      numCell(s.workingCapitalChangesTotal, s.currency),
      numCell(s.cfDeltaAr, s.currency),
      numCell(s.cfDeltaInventory, s.currency),
      numCell(s.cfDeltaAp, s.currency),
      numCell(s.cfDeltaDeferredRev, s.currency),
      numCell(s.directOperatingTotal, s.currency),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.investingComponentsTotal, s.currency),
      numCell(s.investingCashFlow, s.currency),
      numCell(s.financingComponentsTotal, s.currency),
      numCell(s.financingCashFlow, s.currency),
      numCell(s.fxEffectOnCash, s.currency),
      numCell(s.netChangeInCash, s.currency),
      numCell(s.begCash, s.currency),
      numCell(s.endCash, s.currency),
      numCell(s.endUnrestrictedCash, s.currency),
      numCell(s.endRestrictedCash, s.currency),
      numCell(s.reportedFcf, s.currency),
      numCell(s.computedFcf, s.currency),
      pctCell(s.cashConversionRatio),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CashFlow_Audit", rows: auditRows },
    { name: "_Crossfoot_CashFlow_Sched", rows: scheduleRows },
  ]);
}

/** v4.9.0: Export ASC 505 / IAS 1 Statement of Stockholders' Equity, Retained Earnings, Treasury Stock & Share Count Audit `.xlsx` with live `=COUNTIF`! */
export function exportEquityAuditXlsx(
  report: EquityAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT46-13: Strip C0/C1 control chars before 32k clip in Deal-Room IC binder!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;

  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 505 / IAS 1 Statement of Stockholders' Equity & Share Count Audit",
      clip(engagement?.clientName ?? report.sourceName),
      report.metrics.standardLabel,
      report.currency,
      report.overallStatus,
      report.evaluatedAtIso,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;

  const matrixSheetRows: SimpleSheetInput["rows"] = [
    [
      "ASC 505 / IAS 1 Equity Matrix Horizontal Cross-Foot Proof",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    ["Sheet", "Currency", "Activity Line", "Expected Total", "Reported Total", "Variance", "Status"],
    ...report.matrixRows.map((mr) => [
      clip(mr.sheet),
      mr.currency,
      clip(mr.activityLabel),
      numCell(mr.expectedTotal, mr.currency),
      numCell(mr.reportedTotal, mr.currency),
      numCell(mr.variance, mr.currency),
      mr.status,
    ]),
  ];

  const scheduleRows: SimpleSheetInput["rows"] = [
    [
      "ASC 505 / IAS 1 Retained Earnings, AOCI, Treasury Stock & Share Count Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Retained Earnings",
      "Net Income",
      "Dividends Declared",
      "RE Other Adj",
      "End Retained Earnings",
      "Beg AOCI",
      "Net OCI",
      "End AOCI",
      "Beg Treasury ($)",
      "Share Repurchases ($)",
      "Treasury Reissuances ($)",
      "End Treasury ($)",
      "Common Stock ($)",
      "APIC ($)",
      "End Total Equity",
      "Par Value / Share",
      "Shares Issued",
      "Treasury Shares",
      "Beg Shares Outstanding",
      "Shares Issued (Period)",
      "Shares Repurchased",
      "End Shares Outstanding",
      "Avg Repurchase Price",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.begRetainedEarnings, s.currency),
      numCell(s.netIncome, s.currency),
      numCell(s.dividendsDeclared, s.currency),
      numCell(s.reOtherAdj, s.currency),
      numCell(s.endRetainedEarnings, s.currency),
      numCell(s.begAoci, s.currency),
      numCell(s.netOci, s.currency),
      numCell(s.endAoci, s.currency),
      numCell(s.begTreasuryStock, s.currency),
      numCell(s.shareRepurchasesDollars, s.currency),
      numCell(s.treasuryReissuancesDollars, s.currency),
      numCell(s.endTreasuryStock, s.currency),
      numCell(s.commonStockDollars, s.currency),
      numCell(s.apicDollars, s.currency),
      numCell(s.endTotalEquity, s.currency),
      s.parValuePerShare !== undefined ? { value: s.parValuePerShare, styleIdx: 6 } : null,
      s.sharesIssued !== undefined ? { value: s.sharesIssued, styleIdx: 5 } : null,
      s.treasuryShares !== undefined ? { value: s.treasuryShares, styleIdx: 5 } : null,
      s.begSharesOutstanding !== undefined ? { value: s.begSharesOutstanding, styleIdx: 5 } : null,
      s.sharesIssuedInPeriod !== undefined ? { value: s.sharesIssuedInPeriod, styleIdx: 5 } : null,
      s.sharesRepurchasedInPeriod !== undefined ? { value: s.sharesRepurchasedInPeriod, styleIdx: 5 } : null,
      s.endSharesOutstanding !== undefined ? { value: s.endSharesOutstanding, styleIdx: 5 } : null,
      s.avgRepurchasePrice !== undefined ? { value: s.avgRepurchasePrice, styleIdx: 5 } : null,
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Equity_Audit", rows: auditRows },
    { name: "_Crossfoot_Equity_Matrix", rows: matrixSheetRows },
    { name: "_Crossfoot_Equity_Sched", rows: scheduleRows },
  ]);
}

/**
 * v5.0.0: Export ASC 820 / IFRS 13 Fair Value Measurement Hierarchy & Level 3 Rollforward Audit Workbook
 * (3-tab workpaper: `_Crossfoot_FairValue_Audit`, `_Crossfoot_FV_Hierarchy`, `_Crossfoot_FV_Level3`, live `=COUNTIF` summary!).
 */
export function exportFairValueAuditXlsx(
  report: FairValueAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 820 / IFRS 13 Fair Value Hierarchy & Level 3 Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;

  const hierarchyRows: SimpleSheetInput["rows"] = [
    [
      "ASC 820 / IFRS 13 Fair Value Measurement Hierarchy (Level 1 / Level 2 / Level 3 / NAV)",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Currency",
      "Section",
      "Line Item",
      "Level 1",
      "Level 2",
      "Level 3",
      "NAV Expedient",
      "Netting",
      "Expected Total",
      "Reported Total",
      "Variance",
      "Status",
    ],
    ...report.hierarchyRows.map((hr) => [
      clip(hr.sheet),
      hr.currency,
      hr.section,
      clip(hr.label),
      numCell(hr.level1, hr.currency),
      numCell(hr.level2, hr.currency),
      numCell(hr.level3, hr.currency),
      numCell(hr.navExpedient, hr.currency),
      numCell(hr.netting, hr.currency),
      numCell(hr.expectedTotal, hr.currency),
      numCell(hr.reportedTotal, hr.currency),
      numCell(hr.variance, hr.currency),
      hr.status,
    ]),
  ];

  const level3Rows: SimpleSheetInput["rows"] = [
    [
      "ASC 820-10-50-2(c) Level 3 Recurring Fair Value Rollforward & Unobservable Inputs",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Level 3",
      "Gains/(Losses) P&L",
      "Realized P&L",
      "Unrealized P&L",
      "Gains/(Losses) OCI",
      "Purchases",
      "Issuances",
      "Sales",
      "Settlements",
      "Transfers In",
      "Transfers Out",
      "FX / Other",
      "End Level 3",
      "Unrealized Still Held",
    ],
    ...report.level3Schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.begLevel3, s.currency),
      numCell(s.gainsLossesPnl, s.currency),
      numCell(s.realizedGainsPnl, s.currency),
      numCell(s.unrealizedGainsPnl, s.currency),
      numCell(s.gainsLossesOci, s.currency),
      numCell(s.purchases, s.currency),
      numCell(s.issuances, s.currency),
      numCell(s.sales, s.currency),
      numCell(s.settlements, s.currency),
      numCell(s.transfersIn, s.currency),
      numCell(s.transfersOut, s.currency),
      numCell(s.fxOther, s.currency),
      numCell(s.endLevel3, s.currency),
      numCell(s.unrealizedStillHeld, s.currency),
    ]),
    ...(report.inputBounds.length > 0
      ? [
          [],
          ["Quantitative Unobservable Inputs (ASC 820-10-50-2(bbb))", "Min", "Max", "Weighted Average", "Status"],
          ...report.inputBounds.map((ib) => {
            // RT40-04: Never apply `0.00%` (`styleIdx: 4`) to raw whole-point percentages like 9.5 (would display 950.00%!) — normalize PERCENT_WHOLE by /100!
            const toInputCell = (v?: number) => {
              if (v === undefined) return null;
              if (ib.unitKind === "PERCENT_DECIMAL") return { value: v, styleIdx: 4 };
              if (ib.unitKind === "PERCENT_WHOLE") return { value: v / 100, styleIdx: 4 };
              if (ib.unitKind === "CURRENCY" && report.currency === "USD") return { value: v, styleIdx: 7 };
              return { value: v, styleIdx: 5 };
            };
            return [
              clip(ib.inputLabel),
              toInputCell(ib.minVal),
              toInputCell(ib.maxVal),
              toInputCell(ib.weightedAvg),
              ib.status,
            ];
          }),
        ]
      : []),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_FairValue_Audit", rows: auditRows },
    { name: "_Crossfoot_FV_Hierarchy", rows: hierarchyRows },
    { name: "_Crossfoot_FV_Level3", rows: level3Rows },
  ]);
}

/**
 * v5.1.0: Export ASC 835-30 / IFRS 9 Effective Interest Rate (EIR) & Debt Issuance Cost Audit Workbook
 * (2-tab workpaper: `_Crossfoot_EIR_Audit`, `_Crossfoot_EIR_Schedule`, live `=COUNTIF` summary!).
 */
export function exportDebtAmortAuditXlsx(
  report: DebtAmortAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 835-30 / IFRS 9 EIR & Debt Issuance Cost Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 835-30 / IFRS 9 Effective Interest Rate (EIR) Amortization & Carrying Value Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Principal Face",
      "Beg Carrying Value",
      "Cash Coupon",
      "Effective Interest",
      "Discount Amort",
      "DIC Amort",
      "Premium Amort",
      "Total Amort",
      "Principal Repaid",
      "Unamortized Discount",
      "Unamortized DIC",
      "Unamortized Premium",
      "End Net Carrying Value",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.principalFace, s.currency),
      numCell(s.begCarryingValue, s.currency),
      numCell(s.cashCoupon, s.currency),
      numCell(s.effectiveInterest, s.currency),
      numCell(s.discountAmort, s.currency),
      numCell(s.dicAmort, s.currency),
      numCell(s.premiumAmort, s.currency),
      numCell(s.totalAmort, s.currency),
      numCell(s.principalRepayment, s.currency),
      numCell(s.endUnamortDiscount, s.currency),
      numCell(s.endUnamortDic, s.currency),
      numCell(s.endUnamortPremium, s.currency),
      numCell(s.endCarryingValue, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_EIR_Audit", rows: auditRows },
    { name: "_Crossfoot_EIR_Schedule", rows: schedRows },
  ]);
}

/**
 * v5.2.0: Export ASC 205-20 / ASC 360-10-45 / IFRS 5 Discontinued Operations & HFS Audit Workbook
 * (2-tab workpaper: `_Crossfoot_DiscOps_Audit`, `_Crossfoot_DiscOps_Sched`, live `=COUNTIF` summary!).
 */
export function exportDiscontinuedOpsAuditXlsx(
  report: DiscOpsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 205-20 / IFRS 5 Discontinued Operations & Held-for-Sale Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;

  const epsCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined ? { value: v, styleIdx: rowCcy === "USD" ? 7 : 5 } : null;

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 205-20 / IFRS 5 Discontinued Operations, Held-for-Sale (HFS) & Disposal Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Continuing Income",
      "Disc Ops Pre-Tax",
      "Disposal Gain/(Loss) Pre-Tax",
      "Disc Ops Tax",
      "Disc Ops Net",
      "Consolidated Net Income",
      "Basic EPS Cont",
      "Basic EPS Disc",
      "Basic EPS Total",
      "Diluted EPS Cont",
      "Diluted EPS Disc",
      "Diluted EPS Total",
      "HFS Assets",
      "HFS Liabilities",
      "HFS Net Assets",
      "Pre-Write-Down CV",
      "HFS Impairment",
      "HFS Recovery",
      "HFS Fair Value",
      "Costs to Sell",
      "FVLCTS",
      "Reported HFS CV",
      "Sale Proceeds",
      "Selling Costs",
      "Net Assets Disposed",
      "CTA Reclassified",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.continuingIncome, s.currency),
      numCell(s.discOpsPreTax, s.currency),
      numCell(s.disposalGainPreTax, s.currency),
      numCell(s.discOpsTax, s.currency),
      numCell(s.discOpsNet, s.currency),
      numCell(s.consolidatedNetIncome, s.currency),
      epsCell(s.basicEpsCont, s.currency),
      epsCell(s.basicEpsDisc, s.currency),
      epsCell(s.basicEpsTotal, s.currency),
      epsCell(s.dilutedEpsCont, s.currency),
      epsCell(s.dilutedEpsDisc, s.currency),
      epsCell(s.dilutedEpsTotal, s.currency),
      numCell(s.hfsAssetsTotal, s.currency),
      numCell(s.hfsLiabilitiesTotal, s.currency),
      numCell(s.hfsNetAssets, s.currency),
      numCell(s.hfsPreWriteDownCv, s.currency),
      numCell(s.hfsImpairment, s.currency),
      numCell(s.hfsRecovery, s.currency),
      numCell(s.hfsFairValue, s.currency),
      numCell(s.hfsCostsToSell, s.currency),
      numCell(s.hfsFvlcts, s.currency),
      numCell(s.hfsReportedCv, s.currency),
      numCell(s.saleProceeds, s.currency),
      numCell(s.disposalSellingCosts, s.currency),
      numCell(s.disposedNetAssetsCv, s.currency),
      numCell(s.ctaReclassified, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_DiscOps_Audit", rows: auditRows },
    { name: "_Crossfoot_DiscOps_Sched", rows: schedRows },
  ]);
}

/**
 * v5.3.0: Export ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt & If-Converted Diluted EPS Audit Workbook
 * (2-tab workpaper: `_Crossfoot_ConvDebt_Audit`, `_Crossfoot_ConvDebt_Sched`, live `=COUNTIF` summary!).
 */
export function exportConvertibleDebtAuditXlsx(
  report: ConvertibleDebtAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt & If-Converted EPS Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pxCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined ? { value: v, styleIdx: rowCcy === "USD" ? 7 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  const shCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt, If-Converted EPS & Capped Call Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period / Tranche",
      "Currency",
      "Principal Face",
      "Conversion Price",
      "Conversion Ratio",
      "Conversion Shares",
      "Stock Price",
      "Ref Stock Price",
      "Conversion Value (Parity)",
      "Conversion Premium %",
      "Pre-Tax Conv Interest",
      "Tax Rate",
      "After-Tax Int Add-Back",
      "NI Available to Common",
      "Adj Diluted NI",
      "Basic Shares",
      "Other Dilutive Shares",
      "Adj Diluted Shares",
      "Basic EPS",
      "Diluted EPS",
      "Incremental EPS",
      "Liability Component",
      "Equity Component",
      "Unamortized Discount",
      "Unamortized DIC",
      "Net Carrying Value",
      "Capped Call Cap",
      "Capped Call Offset Shares",
      "Bond Hedge Cost",
      "Warrant Proceeds",
      "Net Call Spread Cost",
      "Induced Total FV",
      "Induced Orig FV",
      "Induced Conv Expense",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.principalFace, s.currency),
      pxCell(s.conversionPrice, s.currency),
      s.conversionRatio !== undefined ? s.conversionRatio : null,
      shCell(s.conversionShares),
      pxCell(s.currentStockPrice, s.currency),
      pxCell(s.referenceStockPrice, s.currency),
      numCell(s.conversionValue, s.currency),
      pctCell(s.conversionPremiumPct),
      numCell(s.preTaxConvInterest, s.currency),
      pctCell(s.taxRate),
      numCell(s.afterTaxIntAddBack, s.currency),
      numCell(s.netIncomeCommon, s.currency),
      numCell(s.adjDilutedNetIncome, s.currency),
      shCell(s.basicShares),
      shCell(s.otherDilutiveShares),
      shCell(s.adjDilutedShares),
      pxCell(s.basicEps, s.currency),
      pxCell(s.dilutedEps, s.currency),
      pxCell(s.incrementalEps, s.currency),
      numCell(s.liabilityComponent, s.currency),
      numCell(s.equityComponent, s.currency),
      numCell(s.unamortizedDiscount, s.currency),
      numCell(s.unamortizedDic, s.currency),
      numCell(s.netCarryingValue, s.currency),
      pxCell(s.cappedCallCapPrice, s.currency),
      shCell(s.cappedCallOffsetShares),
      numCell(s.bondHedgeCost, s.currency),
      numCell(s.warrantProceeds, s.currency),
      numCell(s.netCallSpreadCost, s.currency),
      numCell(s.inducedTotalFv, s.currency),
      numCell(s.inducedOrigFv, s.currency),
      numCell(s.inducedConvExpense, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_ConvDebt_Audit", rows: auditRows },
    { name: "_Crossfoot_ConvDebt_Sched", rows: schedRows },
  ]);
}

/**
 * v5.4.0: Export ASC 835-20 / IAS 23 Capitalized Interest & CIP Borrowing Costs Audit Workbook
 * (2-tab workpaper: `_Crossfoot_CapInt_Audit`, `_Crossfoot_CapInt_Sched`, live `=COUNTIF` summary!).
 */
export function exportCapitalizedInterestAuditXlsx(
  report: CapIntAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 835-20 / IAS 23 Capitalized Interest & CIP Borrowing Costs Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 835-20 / IAS 23 Capitalized Interest, WAAE & CIP Rollforward Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Total WAAE",
      "Specific WAAE",
      "General WAAE",
      "Specific Principal",
      "Specific Rate",
      "Temp Invest Income",
      "General Principal",
      "General Interest",
      "General Cap Rate",
      "Specific Avoidable",
      "General Avoidable",
      "Total Avoidable",
      "Actual Interest",
      "Capitalized Interest",
      "Net Interest Expense",
      "Beg CIP",
      "CIP Additions",
      "Transfers to PP&E",
      "CIP Impairment",
      "End CIP",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.waaeTotal, s.currency),
      numCell(s.waaeSpecific, s.currency),
      numCell(s.waaeGeneral, s.currency),
      numCell(s.specificPrincipal, s.currency),
      pctCell(s.specificRate),
      numCell(s.tempInvestIncome, s.currency),
      numCell(s.generalPrincipal, s.currency),
      numCell(s.generalInterest, s.currency),
      pctCell(s.generalCapRate),
      numCell(s.avoidableSpecific, s.currency),
      numCell(s.avoidableGeneral, s.currency),
      numCell(s.avoidableTotal, s.currency),
      numCell(s.actualInterestTotal, s.currency),
      numCell(s.capitalizedInterest, s.currency),
      numCell(s.netInterestExpense, s.currency),
      numCell(s.begCip, s.currency),
      numCell(s.cipAdditions, s.currency),
      numCell(s.cipTransfersInService, s.currency),
      numCell(s.cipImpairment, s.currency),
      numCell(s.endCip, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CapInt_Audit", rows: auditRows },
    { name: "_Crossfoot_CapInt_Sched", rows: schedRows },
  ]);
}

/** v5.5.0: Export ASC 350-40 / IAS 38 Internal-Use Software Capitalization & ASC 340-40 Deferred Commissions Audit `.xlsx` with live `=COUNTIF`! */
export function exportSoftwareCapAuditXlsx(
  report: SoftwareCapAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT45-13: Sanitize control chars BEFORE clipping to 32,000 chars!
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 350-40 / IAS 38 Internal-Use Software & ASC 340-40 Deferred Commissions Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  const yrsCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 350-40 / IAS 38 Internal-Use Software & ASC 340-40 Deferred Commissions Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Gross R&D Spend",
      "Capitalized Software Additions",
      "Net P&L R&D Expense",
      "Reported Cap Rate",
      "Implied R&D Cap Rate",
      "Beg Gross Cap Software",
      "Software Retirements (Gross)",
      "Retired Accum Amort",
      "Disposed Software NBV",
      "End Gross Cap Software",
      "Beg Accum Amort",
      "Software Amort Expense",
      "Software Impairment",
      "End Accum Amort",
      "Beg Net Cap Software",
      "End Net Cap Software",
      "Software Life (Yrs)",
      "Implied SW Life (Yrs)",
      "Gross Commissions",
      "Capitalized Commissions",
      "Commission Amort Expense",
      "Commission Impairment",
      "Net Commission Expense",
      "Beg Deferred Commissions",
      "End Deferred Commissions",
      "Commission Life (Yrs)",
      "Implied Comm Life (Yrs)",
    ],
    ...report.schedule.map((s) => {
      const impCapRate =
        s.swCapAdditions !== undefined && s.swCapAdditions >= 0 && s.grossRdSpend !== undefined && Math.abs(s.grossRdSpend) > 0
          ? s.swCapAdditions / Math.abs(s.grossRdSpend)
          : undefined;
      const avgGross =
        s.begSwGross !== undefined && s.endSwGross !== undefined
          ? (s.begSwGross + s.endSwGross) / 2
          : (s.endSwGross ?? s.begSwGross);
      const impSwLife =
        avgGross !== undefined && avgGross > 0 && s.swAmortExpense !== undefined && Math.abs(s.swAmortExpense) > 0
          ? avgGross / Math.abs(s.swAmortExpense)
          : undefined;
      const avgComm =
        s.begDefComm !== undefined && s.endDefComm !== undefined
          ? (s.begDefComm + s.endDefComm) / 2
          : (s.endDefComm ?? s.begDefComm);
      const impCommLife =
        avgComm !== undefined && avgComm > 0 && s.commAmortExpense !== undefined && Math.abs(s.commAmortExpense) > 0
          ? avgComm / Math.abs(s.commAmortExpense)
          : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.grossRdSpend, s.currency),
        numCell(s.swCapAdditions, s.currency),
        numCell(s.netRdExpense, s.currency),
        pctCell(s.reportedCapRate),
        pctCell(impCapRate),
        numCell(s.begSwGross, s.currency),
        numCell(s.swRetirements, s.currency),
        numCell(s.swRetirementsAccum, s.currency),
        numCell(s.swDisposalNbv, s.currency),
        numCell(s.endSwGross, s.currency),
        numCell(s.begSwAccum, s.currency),
        numCell(s.swAmortExpense, s.currency),
        numCell(s.swImpairment, s.currency),
        numCell(s.endSwAccum, s.currency),
        numCell(s.begSwNbv, s.currency),
        numCell(s.endSwNbv, s.currency),
        yrsCell(s.swUsefulLifeYears),
        yrsCell(impSwLife),
        numCell(s.grossCommIncurred, s.currency),
        numCell(s.commCapitalized, s.currency),
        numCell(s.commAmortExpense, s.currency),
        numCell(s.commImpairment, s.currency),
        numCell(s.netCommExpense, s.currency),
        numCell(s.begDefComm, s.currency),
        numCell(s.endDefComm, s.currency),
        yrsCell(s.commAmortLifeYears),
        yrsCell(impCommLife),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SwCap_Audit", rows: auditRows },
    { name: "_Crossfoot_SwCap_Sched", rows: schedRows },
  ]);
}

/** v5.6.0: Export ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Audit `.xlsx` with live `=COUNTIF`! */
export function exportSecuritizationAuditXlsx(
  report: SecuritizationAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Receivables Sold",
      "Cash Proceeds",
      "Deferred Purchase Price (DPP)",
      "Recourse Liability",
      "Servicing Liability",
      "Servicing Asset",
      "Factoring Fee",
      "Loss on Sale",
      "Beg Factored AR",
      "Collections Remitted",
      "Factored Charge-Offs",
      "Factored Dilutions",
      "Factored FX/Other",
      "End Factored AR",
      "On-BS Ending AR",
      "Factoring Intensity %",
      "Facility Commitment",
      "Gross Pool",
      "Ineligible Receivables",
      "Borrowing Base Reserves",
      "Eligible Receivables",
      "Advance Rate",
      "Drawn Balance",
      "Borrowing Availability",
      "Beg Supplier Finance",
      "Invoices Confirmed",
      "Invoices Paid",
      "Supplier Finance FX/Other",
      "End Supplier Finance",
      "Total Accounts Payable",
      "Supplier Finance % AP",
    ],
    ...report.schedule.map((s) => {
      const factInt =
        s.endFactoredAr !== undefined && s.endFactoredAr >= 0 && s.onBsEndingAr !== undefined && s.onBsEndingAr >= 0 && s.endFactoredAr + s.onBsEndingAr > 0
          ? s.endFactoredAr / (s.endFactoredAr + s.onBsEndingAr)
          : undefined;
      const sfPct =
        s.endSuppFin !== undefined && s.endSuppFin >= 0 && s.totalAccountsPayable !== undefined && s.totalAccountsPayable > 0
          ? s.endSuppFin / s.totalAccountsPayable
          : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.receivablesSold, s.currency),
        numCell(s.cashProceeds, s.currency),
        numCell(s.deferredPurchasePrice, s.currency),
        numCell(s.recourseLiability, s.currency),
        numCell(s.servicingLiability, s.currency),
        numCell(s.servicingAsset, s.currency),
        numCell(s.factoringFee, s.currency),
        numCell(s.lossOnSale, s.currency),
        numCell(s.begFactoredAr, s.currency),
        numCell(s.collectionsRemitted, s.currency),
        numCell(s.factoredChargeOffs, s.currency),
        numCell(s.factoredDilutions, s.currency),
        numCell(s.factoredFxOther, s.currency),
        numCell(s.endFactoredAr, s.currency),
        numCell(s.onBsEndingAr, s.currency),
        pctCell(factInt),
        numCell(s.facilityCommitment, s.currency),
        numCell(s.grossReceivablesPool, s.currency),
        numCell(s.ineligibleReceivables, s.currency),
        numCell(s.borrowingBaseReserves, s.currency),
        numCell(s.eligibleReceivables, s.currency),
        pctCell(s.advanceRate),
        numCell(s.drawnFacilityBalance, s.currency),
        numCell(s.borrowingAvailability, s.currency),
        numCell(s.begSuppFin, s.currency),
        numCell(s.suppFinConfirmed, s.currency),
        numCell(s.suppFinPaid, s.currency),
        numCell(s.suppFinFxOther, s.currency),
        numCell(s.endSuppFin, s.currency),
        numCell(s.totalAccountsPayable, s.currency),
        pctCell(sfPct),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Securitize_Audit", rows: auditRows },
    { name: "_Crossfoot_Securitize_Sched", rows: schedRows },
  ]);
}

/** v5.7.0: Export ASC 832 / IAS 20 Government Grants & IRA Transferable Tax Credits Audit `.xlsx` with live `=COUNTIF`! */
export function exportGovGrantsAuditXlsx(
  report: GovGrantAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 832 / IAS 20 Government Grants & IRA Transferable Tax Credits Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 832 / IAS 20 Government Grants, CHIPS Act / IRA §45X & §48E Tax Credits Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Deferred Grant",
      "Grants Deferred / Added",
      "Grant Income Recognized",
      "Grant Clawback / Repaid",
      "Deferred Grant FX/Other",
      "End Deferred Grant",
      "Beg Grant Receivable",
      "Grants Awarded / Earned",
      "Cash Grants Collected",
      "Receivable Write-Offs",
      "Receivable FX/Other",
      "End Grant Receivable",
      "Gross Grant-Funded Asset",
      "Capital Grant Offset",
      "Net Grant-Funded Asset",
      "Tax Credits Sold (Face)",
      "Credit Sale Cash Proceeds",
      "Credit Transfer Fees",
      "Credit Transfer Discount/Loss",
      "IRC §6418 Realization %",
      "Operating Income",
      "Grant % Operating Income",
      "Clawback Exposure",
    ],
    ...report.schedule.map((s) => {
      const realPct =
        s.taxCreditsSoldFace !== undefined && s.taxCreditsSoldFace > 0 && s.taxCreditCashProceeds !== undefined && s.taxCreditCashProceeds >= 0
          ? s.taxCreditCashProceeds / s.taxCreditsSoldFace
          : undefined;
      const grantOpPct =
        s.grantIncomeRecognized !== undefined && Math.abs(s.grantIncomeRecognized) > 0 && s.operatingIncome !== undefined && s.operatingIncome > 0
          ? Math.abs(s.grantIncomeRecognized) / s.operatingIncome
          : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.begDeferredGrant, s.currency),
        numCell(s.grantsDeferredAdded, s.currency),
        numCell(s.grantIncomeRecognized, s.currency),
        numCell(s.grantClawbackRepaid, s.currency),
        numCell(s.deferredGrantFxOther, s.currency),
        numCell(s.endDeferredGrant, s.currency),
        numCell(s.begGrantReceivable, s.currency),
        numCell(s.grantsAwardedEarned, s.currency),
        numCell(s.cashGrantCollected, s.currency),
        numCell(s.grantReceivableWriteOff, s.currency),
        numCell(s.grantReceivableFxOther, s.currency),
        numCell(s.endGrantReceivable, s.currency),
        numCell(s.grossAssetCost, s.currency),
        numCell(s.capitalGrantOffset, s.currency),
        numCell(s.netAssetCost, s.currency),
        numCell(s.taxCreditsSoldFace, s.currency),
        numCell(s.taxCreditCashProceeds, s.currency),
        numCell(s.taxCreditBrokerFees, s.currency),
        numCell(s.taxCreditTransferLoss, s.currency),
        pctCell(realPct),
        numCell(s.operatingIncome, s.currency),
        pctCell(grantOpPct),
        numCell(s.clawbackExposure, s.currency),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_GovGrants_Audit", rows: auditRows },
    { name: "_Crossfoot_GovGrants_Sched", rows: schedRows },
  ]);
}

/** v5.8.0: Export ASC 320 / ASC 321 / IFRS 9 Marketable Securities (HTM/AFS/Trading) Audit `.xlsx` with live `=COUNTIF`! */
export function exportSecuritiesAuditXlsx(
  report: SecuritiesAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 320 / ASC 321 / IFRS 9 Marketable Securities (HTM / AFS / Trading) Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 320 / ASC 321 / IFRS 9 Marketable Securities (AFS / HTM / Trading), AOCI & Credit Allowance Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "AFS Amortized Cost",
      "AFS Gross Unrealized Gains",
      "AFS Gross Unrealized Losses",
      "AFS Net Unrealized G/(L)",
      "AFS Credit Loss Allowance",
      "AFS Fair Value",
      "AFS Loss Overhang %",
      "HTM Amortized Cost",
      "HTM Credit Loss Allowance",
      "HTM Net Carrying Amount",
      "HTM Gross Unrec Gains",
      "HTM Gross Unrec Losses",
      "HTM Fair Value",
      "HTM Underwater MTM %",
      "Cash Equivalents / ST",
      "Trading / Equity FV",
      "Total Marketable Securities",
      "Beg AOCI",
      "AOCI Holding G/(L)",
      "AOCI Realized Reclass",
      "AOCI Tax/FX/Other",
      "End AOCI",
      "Beg Securities ACL",
      "ACL Provision",
      "ACL Write-Offs",
      "ACL FX / Other",
      "End Securities ACL",
      "Realized G/(L) on Sale",
    ],
    ...report.schedule.map((s) => {
      const afsOverhang =
        s.afsAmortizedCost !== undefined && s.afsAmortizedCost > 0 && s.afsGrossUnrealizedLosses !== undefined
          ? Math.abs(s.afsGrossUnrealizedLosses) / s.afsAmortizedCost
          : undefined;
      const htmUnderwater =
        s.htmAmortizedCost !== undefined && s.htmAmortizedCost > 0 && s.htmFairValue !== undefined
          ? Math.max(0, (s.htmAmortizedCost - s.htmFairValue) / s.htmAmortizedCost)
          : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.afsAmortizedCost, s.currency),
        numCell(s.afsGrossUnrealizedGains, s.currency),
        numCell(s.afsGrossUnrealizedLosses, s.currency),
        numCell(s.afsNetUnrealizedGainLoss, s.currency),
        numCell(s.afsCreditLossAllowance, s.currency),
        numCell(s.afsFairValue, s.currency),
        pctCell(afsOverhang),
        numCell(s.htmAmortizedCost, s.currency),
        numCell(s.htmCreditLossAllowance, s.currency),
        numCell(s.htmNetCarryingAmount, s.currency),
        numCell(s.htmGrossUnrecGains, s.currency),
        numCell(s.htmGrossUnrecLosses, s.currency),
        numCell(s.htmFairValue, s.currency),
        pctCell(htmUnderwater),
        numCell(s.cashEquivalentsShortTerm, s.currency),
        numCell(s.tradingEquityFairValue, s.currency),
        numCell(s.totalMarketableSecurities, s.currency),
        numCell(s.begAociUnrealized, s.currency),
        numCell(s.aociHoldingGainLoss, s.currency),
        numCell(s.aociRealizedReclass, s.currency),
        numCell(s.aociTaxFxOther, s.currency),
        numCell(s.endAociUnrealized, s.currency),
        numCell(s.begSecAcl, s.currency),
        numCell(s.secAclProvision, s.currency),
        numCell(s.secAclWriteOffs, s.currency),
        numCell(s.secAclFxOther, s.currency),
        numCell(s.endSecAcl, s.currency),
        numCell(s.realizedGainLossOnSale, s.currency),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Sec320_Audit", rows: auditRows },
    { name: "_Crossfoot_Sec320_Sched", rows: schedRows },
  ]);
}

/** v5.9.0: Export ASC 842-40 / IFRS 16 Sale-Leaseback & ASC 845 Non-Monetary Exchange Audit `.xlsx` with live `=COUNTIF`! */
export function exportSaleLeasebackAuditXlsx(
  report: SlbAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 842-40 / IFRS 16 Sale-Leaseback & ASC 845 Non-Monetary Exchange Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 842-40 / IFRS 16 Sale-Leaseback, Failed SLB Financing Obligations & ASC 845 Non-Monetary Exchange Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Sale Price",
      "Asset Fair Value",
      "Off-Market Spread %",
      "Carrying Amount Sold",
      "Direct Selling Costs",
      "PV Leaseback Payments",
      "Additional Financing Liab",
      "Prepaid Lease Payment",
      "Initial ROU Asset",
      "Recognized Gain/(Loss)",
      "Beg Failed SLB Oblig",
      "New Failed SLB Proceeds",
      "Failed SLB Interest",
      "Failed SLB Payments",
      "Failed SLB FX/Other",
      "End Failed SLB Oblig",
      "NME FV Received",
      "NME Boot Received",
      "NME Boot Paid",
      "NME Carrying Surrendered",
      "NME Gain/(Loss)",
      "Operating Income",
      "SLB Gain % OpInc",
    ],
    ...report.schedule.map((s) => {
      const spreadPct =
        s.salePrice !== undefined && s.assetFairValue !== undefined && s.assetFairValue > 0
          ? Math.abs(s.salePrice - s.assetFairValue) / s.assetFairValue
          : undefined;
      const gainOpPct =
        s.recognizedGainLoss !== undefined && s.recognizedGainLoss > 0 && s.operatingIncome !== undefined && s.operatingIncome > 0
          ? s.recognizedGainLoss / s.operatingIncome
          : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.salePrice, s.currency),
        numCell(s.assetFairValue, s.currency),
        pctCell(spreadPct),
        numCell(s.assetCarryingAmount, s.currency),
        numCell(s.directSellingCosts, s.currency),
        numCell(s.pvLeasebackPayments, s.currency),
        numCell(s.offMarketFinancingLiab, s.currency),
        numCell(s.offMarketPrepaidRent, s.currency),
        numCell(s.initialRouAsset, s.currency),
        numCell(s.recognizedGainLoss, s.currency),
        numCell(s.begFailedSlbOblig, s.currency),
        numCell(s.newFailedSlbProceeds, s.currency),
        numCell(s.failedSlbInterest, s.currency),
        numCell(s.failedSlbPayments, s.currency),
        numCell(s.failedSlbFxOther, s.currency),
        numCell(s.endFailedSlbOblig, s.currency),
        numCell(s.nmeFvReceived, s.currency),
        numCell(s.nmeBootReceived, s.currency),
        numCell(s.nmeBootPaid, s.currency),
        numCell(s.nmeCarryingSurrendered, s.currency),
        numCell(s.nmeGainLoss, s.currency),
        numCell(s.operatingIncome, s.currency),
        pctCell(gainOpPct),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SLB_Audit", rows: auditRows },
    { name: "_Crossfoot_SLB_Sched", rows: schedRows },
  ]);
}

/** v6.0.0: Export ASC 944 / IFRS 17 Insurance Loss-Reserve, Combined Ratio, DAC & CSM Audit `.xlsx` with live `=COUNTIF`! */
export function exportInsuranceAuditXlsx(
  report: InsuranceAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 944 / IFRS 17 Insurance Reserves, Underwriting Combined Ratio, DAC & CSM Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 944 / IFRS 17 Insurance Loss-Reserve & IBNR Rollforward, Underwriting Combined Ratio, DAC & CSM Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Gross Written Premiums",
      "Ceded Written Premiums",
      "Net Written Premiums",
      "Change in Net UPR",
      "Net Earned Premiums",
      "Net Incurred Losses",
      "Current-Year Losses",
      "Prior-Year Development",
      "Underwriting Expenses",
      "Underwriting Income",
      "Loss Ratio",
      "Expense Ratio",
      "Combined Ratio",
      "Beg Gross Reserves",
      "Beg Reins Recoverables",
      "Beg Net Reserves",
      "Net Paid Losses",
      "Reserves FX/Other",
      "End Gross Reserves",
      "End Reins Recoverables",
      "End Net Reserves",
      "Case Reserves",
      "IBNR Reserves",
      "Beg CSM",
      "New Business CSM",
      "CSM Interest",
      "CSM Estimate Changes",
      "CSM Release P&L",
      "CSM FX/Other",
      "End CSM",
      "Beg DAC",
      "DAC Deferred",
      "DAC Amortization",
      "DAC Write-Offs",
      "DAC FX/Other",
      "End DAC",
    ],
    ...report.schedule.map((s) => {
      const lossRatio =
        s.reportedLossRatio !== undefined
          ? s.reportedLossRatio
          : s.netIncurredLosses !== undefined && s.netEarnedPremiums !== undefined && s.netEarnedPremiums > 0
            ? s.netIncurredLosses / s.netEarnedPremiums
            : undefined;
      const expRatio =
        s.reportedExpenseRatio !== undefined
          ? s.reportedExpenseRatio
          : s.underwritingExpenses !== undefined && s.netEarnedPremiums !== undefined && s.netEarnedPremiums > 0
            ? Math.abs(s.underwritingExpenses) / s.netEarnedPremiums
            : undefined;
      const combRatio =
        s.reportedCombinedRatio !== undefined
          ? s.reportedCombinedRatio
          : lossRatio !== undefined && expRatio !== undefined
            ? lossRatio + expRatio
            : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.grossWrittenPremiums, s.currency),
        numCell(s.cededWrittenPremiums, s.currency),
        numCell(s.netWrittenPremiums, s.currency),
        numCell(s.changeInNetUpr, s.currency),
        numCell(s.netEarnedPremiums, s.currency),
        numCell(s.netIncurredLosses, s.currency),
        numCell(s.currentYearLosses, s.currency),
        numCell(s.priorYearDevelopment, s.currency),
        numCell(s.underwritingExpenses, s.currency),
        numCell(s.underwritingIncome, s.currency),
        pctCell(lossRatio),
        pctCell(expRatio),
        pctCell(combRatio),
        numCell(s.begGrossReserves, s.currency),
        numCell(s.begReinsRecoverables, s.currency),
        numCell(s.begNetReserves, s.currency),
        numCell(s.netPaidLosses, s.currency),
        numCell(s.reservesFxOther, s.currency),
        numCell(s.endGrossReserves, s.currency),
        numCell(s.endReinsRecoverables, s.currency),
        numCell(s.endNetReserves, s.currency),
        numCell(s.caseReserves, s.currency),
        numCell(s.ibnrReserves, s.currency),
        numCell(s.begCsm, s.currency),
        numCell(s.newBusinessCsm, s.currency),
        numCell(s.csmInterestAccretion, s.currency),
        numCell(s.csmEstimateChanges, s.currency),
        numCell(s.csmReleasePnl, s.currency),
        numCell(s.csmFxOther, s.currency),
        numCell(s.endCsm, s.currency),
        numCell(s.begDac, s.currency),
        numCell(s.dacDeferred, s.currency),
        numCell(s.dacAmortization, s.currency),
        numCell(s.dacWriteOffs, s.currency),
        numCell(s.dacFxOther, s.currency),
        numCell(s.endDac, s.currency),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Ins_Audit", rows: auditRows },
    { name: "_Crossfoot_Ins_Sched", rows: schedRows },
  ]);
}

/** v6.1.0: Export ASC 946 / IFRS 10 PE/VC Fund NAV Waterfall, Commitments & ILPA Multiples Audit `.xlsx` with live `=COUNTIF`! */
export function exportFundNavAuditXlsx(
  report: FundNavAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 946 / IFRS 10 PE & VC Fund NAV Waterfall, Carried Interest & ILPA Multiples Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
      clip(engagement?.reviewer ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 946 / IFRS 10 Partner Capital Account (PCAP), Commitments, Waterfall & ILPA Multiples Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg NAV",
      "Capital Calls",
      "Distributions",
      "Net Investment Income",
      "Realized Gain/(Loss)",
      "Unrealized Gain/(Loss)",
      "Management Fees",
      "Carried Interest",
      "FX/Other",
      "End NAV",
      "LP End NAV",
      "GP End NAV",
      "Total Commitments",
      "Cumulative Paid-In",
      "Cumulative Distributions",
      "Recallable Distributions",
      "Beg Unfunded",
      "End Unfunded",
      "DPI (x)",
      "RVPI (x)",
      "TVPI (x)",
      "Net IRR",
      "Gross IRR",
      "Waterfall ROC",
      "Waterfall Pref Return",
      "Waterfall GP Catch-Up",
      "Waterfall Carry",
      "Waterfall LP Residual",
      "Waterfall Total Dist",
      "Mgmt Fee Rate",
      "Fee Basis Capital",
    ],
    ...report.schedule.map((s) => {
      const dpi =
        s.reportedDpi !== undefined
          ? s.reportedDpi
          : s.cumulativeDistributions !== undefined && s.cumulativePaidIn !== undefined && s.cumulativePaidIn > 0
            ? Math.abs(s.cumulativeDistributions) / s.cumulativePaidIn
            : undefined;
      const rvpi =
        s.reportedRvpi !== undefined
          ? s.reportedRvpi
          : s.endNav !== undefined && s.cumulativePaidIn !== undefined && s.cumulativePaidIn > 0
            ? s.endNav / s.cumulativePaidIn
            : undefined;
      const tvpi = s.reportedTvpi !== undefined ? s.reportedTvpi : dpi !== undefined && rvpi !== undefined ? dpi + rvpi : undefined;
      return [
        clip(s.sheet),
        clip(s.period),
        s.currency,
        numCell(s.begNav, s.currency),
        numCell(s.capitalCalls, s.currency),
        numCell(s.distributions, s.currency),
        numCell(s.netInvestmentIncome, s.currency),
        numCell(s.netRealizedGainLoss, s.currency),
        numCell(s.netUnrealizedGainLoss, s.currency),
        numCell(s.managementFees, s.currency),
        numCell(s.carriedInterest, s.currency),
        numCell(s.navFxOther, s.currency),
        numCell(s.endNav, s.currency),
        numCell(s.lpEndNav, s.currency),
        numCell(s.gpEndNav, s.currency),
        numCell(s.totalCommitments, s.currency),
        numCell(s.cumulativePaidIn, s.currency),
        numCell(s.cumulativeDistributions, s.currency),
        numCell(s.recallableDistributions, s.currency),
        numCell(s.begUnfundedCommitment, s.currency),
        numCell(s.endUnfundedCommitment, s.currency),
        decCell(dpi),
        decCell(rvpi),
        decCell(tvpi),
        pctCell(s.reportedNetIrr),
        pctCell(s.reportedGrossIrr),
        numCell(s.waterfallRoc, s.currency),
        numCell(s.waterfallPrefReturn, s.currency),
        numCell(s.waterfallGpCatchup, s.currency),
        numCell(s.waterfallCarrySplit, s.currency),
        numCell(s.waterfallLpResidual, s.currency),
        numCell(s.waterfallTotalDist, s.currency),
        pctCell(s.managementFeeRate),
        numCell(s.feeBasisCapital, s.currency),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Fund_Audit", rows: auditRows },
    { name: "_Crossfoot_Fund_Sched", rows: schedRows },
  ]);
}

/** v6.2.0: Export ASC 932 / SEC Reg S-X 4-10 / IFRS 6 Oil, Gas & Mining Reserves, DD&A & SMOG Audit `.xlsx` with live `=COUNTIF`! */
export function exportExtractiveAuditXlsx(
  report: ExtractiveAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => {
    const clean = s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ");
    return clean.length > 32000 ? `${clean.slice(0, 31997)}...` : clean;
  };
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    clip(c.id),
    clip(c.kind),
    clip(c.period ?? "—"),
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    clip(c.detail),
  ]);
  const lastCheckRow = 4 + checkRows.length;
  const auditRows: SimpleSheetInput["rows"] = [
    [
      "Crossfoot ASC 932 / SEC Reg S-X 4-10 Oil, Gas & Mining Reserves, DD&A & SMOG Audit",
      clip(engagement?.clientName ?? report.sourceName),
      `Engine v${CROSSFOOT_VERSION}`,
      report.metrics.standardLabel,
      report.overallStatus,
      report.currency,
      report.volumeUnit,
      clip(engagement?.engagementPeriod ?? ""),
      clip(engagement?.preparedBy ?? ""),
    ],
    [
      "Passed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"PASS")`, cachedValue: report.passCount } : 0,
      "Warnings",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"WARNING")`, cachedValue: report.warningCount } : 0,
      "Failed Checks",
      lastCheckRow >= 5 ? { formula: `=COUNTIF(G5:G${lastCheckRow},"FAIL")`, cachedValue: report.failCount } : 0,
    ],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const rateCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v) < 0.1 || Math.abs(v * 100 - Math.round(v * 100)) > 1e-4
          ? { value: v, styleIdx: 6 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "ASC 932 / SEC Reg S-X 4-10 Proved Reserves Rollforward, Unit-of-Production DD&A, SMOG / PV-10 & Ceiling Test Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
      report.volumeUnit,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Volume Unit",
      "Beg Proved",
      "Revisions",
      "Extensions & Discoveries",
      "Improved Recovery",
      "Purchases",
      "Sales",
      "Production",
      "End Proved",
      "Proved Developed",
      "Proved Undeveloped",
      "Depletable Pool",
      "DD&A Rate (/unit)",
      "DD&A Expense",
      "Future Cash Inflows",
      "Future Prod Costs",
      "Future Dev Costs",
      "Pre-Tax Net CF",
      "Future Income Taxes",
      "After-Tax Net CF",
      "10% Annual Discount",
      "Beg SMOG",
      "SMOG (After-Tax)",
      "PV-10 (Pre-Tax)",
      "Unevaluated Props",
      "Ceiling Tax Effect",
      "Ceiling Limit",
      "Net Capitalized Props",
      "Ceiling Cushion",
      "Ceiling Impairment",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      s.volumeUnit,
      decCell(s.begProvedReserves),
      decCell(s.revisions),
      decCell(s.extensionsDiscoveries),
      decCell(s.improvedRecovery),
      decCell(s.purchasesInPlace),
      decCell(s.salesInPlace),
      decCell(s.production),
      decCell(s.endProvedReserves),
      decCell(s.provedDeveloped),
      decCell(s.provedUndeveloped),
      numCell(s.depletableCostPool, s.currency),
      rateCell(s.ddaRatePerUnit, s.currency),
      numCell(s.ddaExpense, s.currency),
      numCell(s.futureCashInflows, s.currency),
      numCell(s.futureProductionCosts, s.currency),
      numCell(s.futureDevelopmentCosts, s.currency),
      numCell(s.futurePreTaxNetCashFlows, s.currency),
      numCell(s.futureIncomeTaxes, s.currency),
      numCell(s.futureAfterTaxNetCashFlows, s.currency),
      numCell(s.discount10Pct, s.currency),
      numCell(s.begSmog, s.currency),
      numCell(s.smogAfterTax, s.currency),
      numCell(s.pv10PreTax, s.currency),
      numCell(s.unevaluatedProperties, s.currency),
      numCell(s.ceilingTaxEffect, s.currency),
      numCell(s.ceilingLimit, s.currency),
      numCell(s.netCapitalizedProperties, s.currency),
      numCell(s.ceilingCushion, s.currency),
      numCell(s.ceilingImpairment, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Ext_Audit", rows: auditRows },
    { name: "_Crossfoot_Ext_Sched", rows: schedRows },
  ]);
}

/**
 * v6.3.0: Export NAREIT / EPRA Commercial Real Estate / REIT FFO, AFFO, Same-Store NOI, Cap Rate & CRE Debt Audit Workbook!
 * Generates a 2-tab live-formula Excel workbook (`_Crossfoot_REIT_Audit` + `_Crossfoot_REIT_Sched`).
 */
export function exportReitFfoAuditXlsx(
  report: ReitAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const firstCheckRow = 11;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ["Crossfoot NAREIT / EPRA Commercial Real Estate & REIT FFO / AFFO / NOI / NAV Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Client / REIT", clip(engagement?.clientName ?? report.sourceName)],
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const psCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined ? { value: v, styleIdx: rowCcy === "USD" ? 7 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "NAREIT / EPRA REIT FFO, AFFO, Same-Store NOI, Implied Cap Rate GAV / NAV & CRE Credit Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Net Income (Common)",
      "RE D&A",
      "RE Impairment",
      "Gain on Sale RE",
      "Loss on Sale RE",
      "JV FFO Adj",
      "NAREIT FFO",
      "Core FFO Adj",
      "Core FFO",
      "FFO / Share",
      "Straight-Line Rent",
      "Stock Comp",
      "Above/Below Lease Amort",
      "Deferred Fin Amort",
      "Maint CapEx",
      "Tenant Improvements",
      "Leasing Comm",
      "AFFO",
      "AFFO / Share",
      "Dividends Paid",
      "Dividends / Share",
      "AFFO Payout %",
      "Rental Revenue",
      "Property OpEx",
      "NOI",
      "NOI Margin %",
      "Same-Store Revenue",
      "Same-Store OpEx",
      "Same-Store NOI",
      "SS-NOI Growth %",
      "Implied Cap Rate",
      "Implied GAV",
      "Cash & Other Assets",
      "Total Debt",
      "Pref & Other Liab",
      "NAV",
      "Diluted Shares",
      "NAV / Share",
      "Interest Expense",
      "Principal Amort",
      "Total Debt Service",
      "Debt Yield %",
      "LTV %",
      "DSCR (x)",
      "Occupancy %",
      "WALT (yrs)",
      "Lease Rollover %",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.netIncomeCommon, s.currency),
      numCell(s.realEstateDa, s.currency),
      numCell(s.realEstateImpairment, s.currency),
      numCell(s.gainOnSaleRe, s.currency),
      numCell(s.lossOnSaleRe, s.currency),
      numCell(s.jvFfoAdj, s.currency),
      numCell(s.nareitFfo, s.currency),
      numCell(s.coreFfoAdj, s.currency),
      numCell(s.coreFfo, s.currency),
      psCell(s.ffoPerShare, s.currency),
      numCell(s.straightLineRent, s.currency),
      numCell(s.nonCashStockComp, s.currency),
      numCell(s.aboveBelowLeaseAmort, s.currency),
      numCell(s.deferredFinAmort, s.currency),
      numCell(s.maintCapex, s.currency),
      numCell(s.tenantImprovements, s.currency),
      numCell(s.leasingCommissions, s.currency),
      numCell(s.affo, s.currency),
      psCell(s.affoPerShare, s.currency),
      numCell(s.dividendsPaid, s.currency),
      psCell(s.dividendsPerShare, s.currency),
      pctCell(s.affoPayoutRatio),
      numCell(s.rentalRevenue, s.currency),
      numCell(s.propertyOpex, s.currency),
      numCell(s.noi, s.currency),
      pctCell(s.noiMargin),
      numCell(s.sameStoreRevenue, s.currency),
      numCell(s.sameStoreOpex, s.currency),
      numCell(s.sameStoreNoi, s.currency),
      pctCell(s.sameStoreNoiGrowth),
      pctCell(s.impliedCapRate),
      numCell(s.impliedGav, s.currency),
      numCell(s.cashAndOtherAssets, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.preferredAndOtherLiab, s.currency),
      numCell(s.nav, s.currency),
      decCell(s.dilutedShares),
      psCell(s.navPerShare, s.currency),
      numCell(s.interestExpense, s.currency),
      numCell(s.principalAmort, s.currency),
      numCell(s.totalDebtService, s.currency),
      pctCell(s.debtYield),
      pctCell(s.ltv),
      decCell(s.dscr),
      pctCell(s.occupancy),
      decCell(s.waltYears),
      pctCell(s.nearTermRollover),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_REIT_Audit", rows: auditRows },
    { name: "_Crossfoot_REIT_Sched", rows: schedRows },
  ]);
}

/**
 * v6.4.0: Export Basel III / FFIEC Call Report Bank Capital Adequacy, NIM, Efficiency & Liquidity Audit Workbook!
 * Generates a 2-tab live-formula Excel workbook (`_Crossfoot_Bank_Audit` + `_Crossfoot_Bank_Sched`).
 */
export function exportBankCapitalAuditXlsx(
  report: BankAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const firstCheckRow = 11;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Basel III / FFIEC Call Report Capital Adequacy, NIM & Liquidity Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Bank / Institution", clip(engagement?.clientName ?? report.sourceName)],
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Basel III / FFIEC Call Report Capital Adequacy, NIM, Efficiency, Liquidity (LCR/NSFR/LDR) & Asset Quality Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "CET1 Capital",
      "AT1 Capital",
      "Tier 1 Capital",
      "Tier 2 Capital",
      "Total Reg Capital",
      "RWA",
      "Leverage Exposure",
      "SLR Exposure",
      "CET1 Ratio",
      "Tier 1 Ratio",
      "Total RBC Ratio",
      "Tier 1 Leverage",
      "SLR",
      "Common Equity",
      "Goodwill",
      "Other Intangibles",
      "Goodwill & Intang",
      "TCE",
      "Total Assets",
      "Tangible Assets",
      "TCE / TA",
      "Interest Income",
      "Interest Expense",
      "Net Interest Income",
      "NII (FTE)",
      "Avg Earning Assets",
      "NIM",
      "Non-Interest Income",
      "Total Revenue",
      "Non-Interest Expense",
      "PPNR",
      "Efficiency Ratio",
      "Total Loans",
      "Total Deposits",
      "LDR",
      "HQLA",
      "Net Cash Outflows (30d)",
      "LCR",
      "ASF",
      "RSF",
      "NSFR",
      "NPLs",
      "ACL",
      "NPL Ratio",
      "NPL Coverage",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      numCell(s.cet1Capital, s.currency),
      numCell(s.at1Capital, s.currency),
      numCell(s.tier1Capital, s.currency),
      numCell(s.tier2Capital, s.currency),
      numCell(s.totalRegCapital, s.currency),
      numCell(s.rwa, s.currency),
      numCell(s.leverageExposure, s.currency),
      numCell(s.slrExposure, s.currency),
      pctCell(s.cet1Ratio),
      pctCell(s.tier1Ratio),
      pctCell(s.totalRbcRatio),
      pctCell(s.tier1LeverageRatio),
      pctCell(s.slrRatio),
      numCell(s.commonEquity, s.currency),
      numCell(s.goodwill, s.currency),
      numCell(s.otherIntangibles, s.currency),
      numCell(s.goodwillIntangibles, s.currency),
      numCell(s.tangibleCommonEquity, s.currency),
      numCell(s.totalAssets, s.currency),
      numCell(s.tangibleAssets, s.currency),
      pctCell(s.tceRatio),
      numCell(s.interestIncome, s.currency),
      numCell(s.interestExpense, s.currency),
      numCell(s.netInterestIncome, s.currency),
      numCell(s.netInterestIncomeFte, s.currency),
      numCell(s.avgEarningAssets, s.currency),
      pctCell(s.nim),
      numCell(s.nonInterestIncome, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.nonInterestExpense, s.currency),
      numCell(s.ppnr, s.currency),
      pctCell(s.efficiencyRatio),
      numCell(s.totalLoans, s.currency),
      numCell(s.totalDeposits, s.currency),
      pctCell(s.ldr),
      numCell(s.hqla, s.currency),
      numCell(s.netCashOutflows30d, s.currency),
      pctCell(s.lcr),
      numCell(s.availableStableFunding, s.currency),
      numCell(s.requiredStableFunding, s.currency),
      pctCell(s.nsfr),
      numCell(s.nonPerformingLoans, s.currency),
      numCell(s.allowanceCreditLosses, s.currency),
      pctCell(s.nplRatio),
      pctCell(s.nplCoverageRatio),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Bank_Audit", rows: auditRows },
    { name: "_Crossfoot_Bank_Sched", rows: schedRows },
  ]);
}

/**
 * v6.5.0: Export DOT Form 41 / IATA Aviation, Shipping & Fleet Economics Audit Workbook!
 * Generates a 2-tab live-formula Excel workbook (`_Crossfoot_Air_Audit` + `_Crossfoot_Air_Sched`).
 */
export function exportAirlineFleetAuditXlsx(
  report: AirlineAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const firstCheckRow = 11;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Aviation, Shipping & Fleet Economics Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Carrier / Operator", clip(engagement?.clientName ?? report.sourceName)],
    ["Standard", `${report.metrics.standardLabel} (${report.metrics.capacityUnit})`],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const dec4Cell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 6 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);
  // RT55-02: Currency-aware unit-metric column suffix (JPY -> ¥, KRW -> ₩, GBP -> p, EUR -> c, USD -> ¢)
  const unitCcy = report.currency.toUpperCase();
  const unitHdr = unitCcy === "JPY" ? "¥" : unitCcy === "KRW" ? "₩" : unitCcy === "GBP" ? "p" : unitCcy === "EUR" ? "c" : "¢";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "DOT Form 41 / IATA Aviation & Fleet Economics Schedule (RASM, CASM, Fuel, EBITDAR & Utilization)",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Capacity Unit",
      "Fuel Unit",
      "ASM / ASK",
      "RPM / RPK",
      "Load Factor",
      "Passenger Rev",
      "Cargo Rev",
      "Other Rev",
      "Total Rev",
      `Yield (${unitHdr})`,
      `PRASM / PRASK (${unitHdr})`,
      `RASM / RASK (${unitHdr})`,
      "Total OpEx",
      "Aircraft Fuel",
      "Fuel Volume",
      "Avg Fuel Price",
      `CASM / CASK (${unitHdr})`,
      `CASM-ex Fuel (${unitHdr})`,
      `Unit Spread (${unitHdr})`,
      "Operating Income",
      "D&A",
      "EBITDA",
      "Aircraft Rent",
      "EBITDAR",
      "EBITDAR Margin",
      "Total Debt",
      "Aircraft Lease Liab",
      "Adjusted Debt",
      "Adj Debt / EBITDAR",
      "Avg Aircraft",
      "Block Hours",
      "Daily Util (hrs/day)",
      "Days in Period",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      s.capacityUnit,
      s.fuelUnit,
      decCell(s.asm),
      decCell(s.rpm),
      pctCell(s.loadFactor),
      numCell(s.passengerRevenue, s.currency),
      numCell(s.cargoRevenue, s.currency),
      numCell(s.otherRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      decCell(s.passengerYieldCents),
      decCell(s.prasmCents),
      decCell(s.rasmCents),
      numCell(s.totalOpEx, s.currency),
      numCell(s.fuelExpense, s.currency),
      decCell(s.fuelGallons),
      dec4Cell(s.avgFuelPrice),
      decCell(s.casmCents),
      decCell(s.casmExFuelCents),
      decCell(s.unitSpreadCents),
      numCell(s.operatingIncome, s.currency),
      numCell(s.da, s.currency),
      numCell(s.ebitda, s.currency),
      numCell(s.aircraftRent, s.currency),
      numCell(s.ebitdar, s.currency),
      pctCell(s.ebitdarMargin),
      numCell(s.totalDebt, s.currency),
      numCell(s.aircraftLeaseLiab, s.currency),
      numCell(s.adjustedDebt, s.currency),
      decCell(s.adjustedDebtToEbitdar),
      decCell(s.avgAircraft),
      decCell(s.blockHours),
      decCell(s.dailyUtilizationHrs),
      decCell(s.daysInPeriod),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Air_Audit", rows: auditRows },
    { name: "_Crossfoot_Air_Sched", rows: schedRows },
  ]);
}

/**
 * v6.6.0: Export FCC / IFRS Telecom, Media & Cable Subscriber Economics Audit Workbook!
 * Generates a 2-tab live-formula Excel workbook (`_Crossfoot_Tel_Audit` + `_Crossfoot_Tel_Sched`).
 */
export function exportTelecomSubAuditXlsx(
  report: TelecomAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const firstCheckRow = 11;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Telecom, Media & Cable Subscriber Economics Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Carrier / Operator", clip(engagement?.clientName ?? report.sourceName)],
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) =>
    v !== undefined
      ? rowCcy === "USD"
        ? Math.abs(v - Math.round(v)) < 1e-6
          ? { value: v, styleIdx: 1 }
          : { value: v, styleIdx: 7 }
        : { value: v, styleIdx: 5 }
      : null;
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "FCC / IFRS Telecom, Media & Cable Subscriber Economics Schedule (Waterfall, ARPU, Churn, SAC/LTV, OIBDA & Towers)",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Subs",
      "Gross Adds",
      "Disconnects",
      "Net Adds",
      "End Subs",
      "Avg Subs",
      "Avg Accounts",
      "Monthly Churn",
      "Service Rev",
      "Total Rev",
      "ARPU",
      "ARPA",
      "Gross Margin",
      "SAC Expense",
      "SAC / CPGA",
      "Subscriber LTV",
      "LTV / SAC",
      "OIBDA",
      "OIBDA Margin",
      "CapEx",
      "CapEx Intensity",
      "OFCF (OIBDA-CapEx)",
      "Total Towers",
      "Billed Tenants",
      "Tenancy Ratio",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      intCell(s.monthsInPeriod),
      intCell(s.begSubscribers),
      intCell(s.grossAdditions),
      intCell(s.disconnections),
      intCell(s.netAdditions),
      intCell(s.endSubscribers),
      intCell(s.avgSubscribers),
      intCell(s.avgAccounts),
      pctCell(s.monthlyChurnRate),
      numCell(s.serviceRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.arpu, s.currency),
      numCell(s.arpa, s.currency),
      pctCell(s.grossMargin),
      numCell(s.sacExpense, s.currency),
      numCell(s.sac, s.currency),
      numCell(s.subscriberLtv, s.currency),
      decCell(s.ltvToSac),
      numCell(s.oibda, s.currency),
      pctCell(s.oibdaMargin),
      numCell(s.capex, s.currency),
      pctCell(s.capexIntensity),
      numCell(s.ofcf, s.currency),
      intCell(s.totalTowers),
      intCell(s.billedTenants),
      decCell(s.tenancyRatio),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Tel_Audit", rows: auditRows },
    { name: "_Crossfoot_Tel_Sched", rows: schedRows },
  ]);
}

/**
 * v6.7.0: Export SEC / NRF Retail, E-Commerce & USALI Hospitality Unit Economics Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 33-column institutional schedule.
 */
export function exportRetailHospitalityAuditXlsx(
  report: RetailAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Retail, E-Commerce & Hospitality Unit Economics Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Operator", clip(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", clip(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", clip(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", clip(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6; // +3 COUNTIF rows + 1 blank + 1 header + 1-based offset
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) => {
    if (v === undefined) return null;
    const c = rowCcy.toUpperCase();
    if (c === "USD") {
      return Math.abs(v - Math.round(v)) < 1e-6 ? { value: v, styleIdx: 1 } : { value: v, styleIdx: 7 };
    }
    if ((c === "JPY" || c === "KRW") && Math.abs(v - Math.round(v)) < 1e-6) {
      return { value: v, styleIdx: 8 };
    }
    return { value: v, styleIdx: 5 };
  };
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "SEC / NRF Retail, E-Commerce & USALI Hospitality Unit Economics Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Stores",
      "Openings",
      "Closings",
      "Net Adds",
      "End Stores",
      "Avg Stores",
      "Selling Area",
      "Sales/Area",
      "Comp Sales %",
      "GMV",
      "Take Rate",
      "Total Orders",
      "AOV",
      "Avail Nights",
      "Occ Nights",
      "Occupancy %",
      "Room Rev",
      "ADR",
      "RevPAR",
      "Net Sales",
      "COGS",
      "Gross Profit",
      "Gross Margin",
      "Store OpEx",
      "4-Wall EBITDA",
      "4-Wall Margin",
      "Avg Inventory",
      "Inv Turns",
      "GMROI",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      intCell(s.monthsInPeriod),
      intCell(s.begStores),
      intCell(s.storeOpenings),
      intCell(s.storeClosings),
      intCell(s.netStoreAdds),
      intCell(s.endStores),
      intCell(s.avgStores),
      intCell(s.sellingArea),
      numCell(s.salesPerArea, s.currency),
      pctCell(s.compSalesGrowth),
      numCell(s.gmv, s.currency),
      pctCell(s.takeRate),
      intCell(s.totalOrders),
      numCell(s.aov, s.currency),
      intCell(s.availRoomNights),
      intCell(s.occRoomNights),
      pctCell(s.occupancyRate),
      numCell(s.roomRevenue, s.currency),
      numCell(s.adr, s.currency),
      numCell(s.revpar, s.currency),
      numCell(s.netSales, s.currency),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMargin),
      numCell(s.storeOpex, s.currency),
      numCell(s.fourWallEbitda, s.currency),
      pctCell(s.fourWallEbitdaMargin),
      numCell(s.avgInventory, s.currency),
      decCell(s.invTurnover),
      decCell(s.gmroi),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Ret_Audit", rows: auditRows },
    { name: "_Crossfoot_Ret_Sched", rows: schedRows },
  ]);
}

/**
 * v6.8.0: Export FERC / ASC 980 Regulated Utilities & Power Generation Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 36-column institutional schedule.
 */
export function exportUtilityRateBaseAuditXlsx(
  report: UtilityAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.kind,
    c.period ?? "—",
    clip(c.title),
    clip(c.formattedExpected ?? "—"),
    clip(c.formattedActual ?? "—"),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot FERC / ASC 980 Regulated Utilities & Power Generation Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Utility / IPP", clip(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", clip(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", clip(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", clip(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "Kind", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) => {
    if (v === undefined) return null;
    const c = rowCcy.toUpperCase();
    if (c === "USD") return Math.abs(v - Math.round(v)) < 1e-6 ? { value: v, styleIdx: 1 } : { value: v, styleIdx: 7 };
    if ((c === "JPY" || c === "KRW") && Math.abs(v - Math.round(v)) < 1e-6) return { value: v, styleIdx: 8 };
    return { value: v, styleIdx: 5 };
  };
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "FERC / ASC 980 Regulated Utilities & Power Generation Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Hours",
      "Beg Rate Base",
      "Reg CapEx",
      "Reg Dep",
      "ADIT Chg",
      "End Rate Base",
      "Avg Rate Base",
      "Equity Ratio",
      "Debt Ratio",
      "Allowed ROE",
      "Cost of Debt",
      "Allowed ROR",
      "Allowed Return",
      "O&M Exp",
      "Tax Exp",
      "Rev Req",
      "Reg Net Inc",
      "Earned ROE",
      "Nameplate MW",
      "Net Gen MWh",
      "Cap Factor",
      "Gen Rev",
      "Price/MWh",
      "Fuel MMBTU",
      "Heat Rate",
      "Fuel Exp",
      "Fuel/MWh",
      "FFO",
      "Total Debt",
      "FFO/Debt",
      "Int Cov",
      "Payout",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      intCell(s.monthsInPeriod),
      intCell(s.hoursInPeriod),
      numCell(s.begRateBase, s.currency),
      numCell(s.regCapex, s.currency),
      numCell(s.regDepreciation, s.currency),
      numCell(s.aditChange, s.currency),
      numCell(s.endRateBase, s.currency),
      numCell(s.avgRateBase, s.currency),
      pctCell(s.equityRatio),
      pctCell(s.debtRatio),
      pctCell(s.allowedRoe),
      pctCell(s.costOfDebt),
      pctCell(s.allowedRor),
      numCell(s.allowedReturn, s.currency),
      numCell(s.omExpense, s.currency),
      numCell(s.taxExpense, s.currency),
      numCell(s.revRequirement, s.currency),
      numCell(s.regNetIncome, s.currency),
      pctCell(s.earnedRoe),
      intCell(s.nameplateMw),
      intCell(s.netGenMwh),
      pctCell(s.capacityFactor),
      numCell(s.genRevenue, s.currency),
      numCell(s.realizedPricePerMwh, s.currency),
      intCell(s.fuelMmbtu),
      decCell(s.heatRateBtuKwh),
      numCell(s.fuelExpense, s.currency),
      numCell(s.fuelCostPerMwh, s.currency),
      numCell(s.ffo, s.currency),
      numCell(s.totalDebt, s.currency),
      pctCell(s.ffoToDebt),
      decCell(s.interestCoverage),
      pctCell(s.payoutRatio),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Util_Audit", rows: auditRows },
    { name: "_Crossfoot_Util_Sched", rows: schedRows },
  ]);
}

/**
 * v6.9.0: Export Pharma, Biotech & MedTech R&D Pipeline, rNPV, GTN & Patent Cliff Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 37-column institutional schedule.
 */
export function exportPharmaPipelineAuditXlsx(
  report: PharmaAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const fmtVal = (v: number | string, u: PharmaAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
    if (u === "CURRENCY") return formatPharmaMoney(v, ccy);
    return String(v);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    c.period ?? "—",
    clip(c.label),
    clip(fmtVal(c.expected, c.unit, c.currency)),
    clip(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Pharma, Biotech & MedTech R&D Pipeline, GTN & rNPV Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Program", clip(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", clip(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", clip(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", clip(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) => {
    if (v === undefined) return null;
    const c = rowCcy.toUpperCase();
    if (c === "USD") return Math.abs(v - Math.round(v)) < 1e-6 ? { value: v, styleIdx: 1 } : { value: v, styleIdx: 7 };
    if ((c === "JPY" || c === "KRW") && Math.abs(v - Math.round(v)) < 1e-6) return { value: v, styleIdx: 8 };
    return { value: v, styleIdx: 5 };
  };
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Pharma, Biotech & MedTech Pipeline, GTN & rNPV Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Ann Factor",
      "Gross Product Sales",
      "GTN Rebates",
      "GTN Chargebacks",
      "GTN Other",
      "Total GTN Deductions",
      "Net Product Sales",
      "GTN Discount %",
      "Collaboration Rev",
      "Royalty Rev",
      "Total Revenue",
      "Partner Net Sales",
      "Royalty Rate %",
      "COGS",
      "Gross Margin %",
      "R&D Expense",
      "R&D Intensity %",
      "Phase I PoS",
      "Phase II PoS",
      "Phase III PoS",
      "Approval PoS",
      "Cumulative PoS (LOA)",
      "Unadj Peak Sales",
      "Risk-Adj Peak Sales",
      "Unrisked NPV",
      "Risk-Adj R&D Cost",
      "Pipeline rNPV",
      "LOE Revenue",
      "Patent Cliff %",
      "Cash & Equiv",
      "Marketable Sec",
      "Total Liquidity",
      "Op Cash Burn",
      "Runway (Yrs)",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      decCell(s.annualizationFactor),
      numCell(s.grossProductSales, s.currency),
      numCell(s.gtnRebates, s.currency),
      numCell(s.gtnChargebacks, s.currency),
      numCell(s.gtnDiscountsOther, s.currency),
      numCell(s.totalGtnDeductions, s.currency),
      numCell(s.netProductSales, s.currency),
      pctCell(s.gtnDiscountRatePct),
      numCell(s.collaborationRevenue, s.currency),
      numCell(s.royaltyRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.partnerNetSales, s.currency),
      pctCell(s.royaltyRatePct),
      numCell(s.cogs, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdIntensityPct),
      pctCell(s.phase1PosPct),
      pctCell(s.phase2PosPct),
      pctCell(s.phase3PosPct),
      pctCell(s.approvalPosPct),
      pctCell(s.cumulativePosPct),
      numCell(s.unadjustedPeakSales, s.currency),
      numCell(s.riskAdjustedPeakSales, s.currency),
      numCell(s.unriskedNpv, s.currency),
      numCell(s.riskAdjustedRdCost, s.currency),
      numCell(s.pipelineRnpv, s.currency),
      numCell(s.loeRevenue, s.currency),
      pctCell(s.patentCliffExposurePct),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.marketableSecurities, s.currency),
      numCell(s.totalCashLiquidity, s.currency),
      numCell(s.operatingCashBurn, s.currency),
      decCell(s.cashRunwayYears),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Pharma_Audit", rows: auditRows },
    { name: "_Crossfoot_Pharma_Sched", rows: schedRows },
  ]);
}

/**
 * v7.0.0: Export Semiconductor, Foundry & AI Data Center Infrastructure Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 37-column institutional schedule.
 */
export function exportSemiconductorAiInfraAuditXlsx(
  report: SemiAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const fmtVal = (v: number | string, u: SemiAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
    if (u === "KW_RACK") return `${v.toFixed(1)} kW/Rack`;
    if (u === "MW") return `${v.toFixed(2)} MW`;
    if (u === "PRICE_MW") return `${formatSemiMoney(v, ccy)}/MW-yr`;
    if (u === "PRICE_KW_MO") return `${formatSemiMoney(v, ccy)}/kW-mo`;
    if (u === "CURRENCY") return formatSemiMoney(v, ccy);
    return String(v);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    c.period ?? "—",
    clip(c.label),
    clip(fmtVal(c.expected, c.unit, c.currency)),
    clip(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    clip(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    clip(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Semiconductor, Foundry & AI Data Center Infrastructure Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Facility", clip(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", clip(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", clip(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", clip(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [clip(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) => {
    if (v === undefined) return null;
    const c = rowCcy.toUpperCase();
    if (c === "USD") return Math.abs(v - Math.round(v)) < 1e-6 ? { value: v, styleIdx: 1 } : { value: v, styleIdx: 7 };
    if ((c === "JPY" || c === "KRW" || c === "TWD") && Math.abs(v - Math.round(v)) < 1e-6) return { value: v, styleIdx: 8 };
    return { value: v, styleIdx: 5 };
  };
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Semiconductor, Foundry & AI Data Center Infrastructure Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Wafer Shipments",
      "Wafer Capacity",
      "Fab Util %",
      "Wafer ASP",
      "Wafer Revenue",
      "Gross Dies",
      "Good Dies",
      "Wafer Yield %",
      "Net Bookings",
      "Billings",
      "Book-to-Bill",
      "Order Backlog",
      "Backlog Cov (Yrs)",
      "Total Revenue",
      "COGS",
      "Gross Margin %",
      "Gross CapEx",
      "CHIPS Grants",
      "Net CapEx",
      "CapEx Intensity %",
      "Inventory",
      "DIO (Days)",
      "Facility Power MW",
      "Critical IT MW",
      "Leased Power MW",
      "PUE",
      "Deployed Racks",
      "Rack Density kW",
      "DC Revenue",
      "Rev / MW-yr",
      "Rev / kW-mo",
      "GPUs",
      "Power / GPU kW",
      "GPU IT Load MW",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      intCell(s.waferShipments),
      intCell(s.waferCapacity),
      pctCell(s.fabUtilizationPct),
      numCell(s.waferAsp, s.currency),
      numCell(s.waferRevenue, s.currency),
      intCell(s.grossDies),
      intCell(s.goodDies),
      pctCell(s.waferYieldPct),
      numCell(s.netBookings, s.currency),
      numCell(s.billings, s.currency),
      decCell(s.bookToBill),
      numCell(s.orderBacklog, s.currency),
      decCell(s.backlogCoverageYears),
      numCell(s.totalRevenue, s.currency),
      numCell(s.cogs, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.grossCapex, s.currency),
      numCell(s.chipsGrants, s.currency),
      numCell(s.netCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.inventory, s.currency),
      decCell(s.dioDays),
      decCell(s.totalFacilityPowerMw),
      decCell(s.criticalItLoadMw),
      decCell(s.leasedPowerMw),
      decCell(s.pue),
      intCell(s.deployedRacks),
      decCell(s.rackDensityKw),
      numCell(s.dcRevenue, s.currency),
      numCell(s.revPerMwYr, s.currency),
      numCell(s.revPerKwMo, s.currency),
      intCell(s.gpuCount),
      decCell(s.powerPerGpuKw),
      decCell(s.gpuItLoadMw),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Semi_Audit", rows: auditRows },
    { name: "_Crossfoot_Semi_Sched", rows: schedRows },
  ]);
}

/**
 * v7.1.0: Export Automotive, EV & Mobility OEM Economics Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 28-column institutional schedule.
 */
export function exportAutoEvOemAuditXlsx(
  report: AutoAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r]/.test(c) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: AutoAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "GWH") return `${v.toFixed(2)} GWh`;
    if (u === "PRICE_VEH") return `${formatAutoMoney(v, ccy)}/veh`;
    if (u === "PRICE_KWH") return `${formatAutoMoney(v, ccy)}/kWh`;
    if (u === "CURRENCY") return formatAutoMoney(v, ccy);
    return String(v);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Automotive, EV & Mobility OEM Economics Audit Report", `v${CROSSFOOT_VERSION}`],
    ["OEM / Manufacturer", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v?: number, rowCcy = report.currency) => {
    if (v === undefined) return null;
    const c = rowCcy.toUpperCase();
    if (c === "USD") return Math.abs(v - Math.round(v)) < 1e-6 ? { value: v, styleIdx: 1 } : { value: v, styleIdx: 7 };
    if ((c === "JPY" || c === "KRW") && Math.abs(v - Math.round(v)) < 1e-6) return { value: v, styleIdx: 8 };
    return { value: v, styleIdx: 5 };
  };
  const decCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 5 } : null);
  const intCell = (v?: number) =>
    v !== undefined ? { value: v, styleIdx: Math.abs(v - Math.round(v)) < 1e-6 ? 8 : 5 } : null;
  const pctCell = (v?: number) => (v !== undefined ? { value: v, styleIdx: 4 } : null);

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Automotive, EV & Mobility OEM Schedule",
      clip(engagement?.clientName ?? report.sourceName),
      report.currency,
    ],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Veh Inv",
      "Produced",
      "Delivered",
      "End Veh Inv",
      "Plant Cap",
      "Plant Util %",
      "Vehicle ASP",
      "Auto Sales",
      "ZEV Credits",
      "Auto Leasing",
      "Total Auto Rev",
      "Auto COGS",
      "Auto GM %",
      "Auto GM ex-ZEV %",
      "Pack kWh",
      "Cost / kWh",
      "Pack Cost / Veh",
      "Deployed GWh",
      "Days Supply",
      "Warranty Prov",
      "Warranty / Veh",
      "BEV Deliv",
      "BEV Mix %",
      "Financed Veh",
      "Finance Pen %",
    ],
    ...report.schedule.map((s) => [
      clip(s.sheet),
      clip(s.period),
      s.currency,
      intCell(s.begVehicleInv),
      intCell(s.vehiclesProduced),
      intCell(s.vehiclesDelivered),
      intCell(s.endVehicleInv),
      intCell(s.plantCapacity),
      pctCell(s.plantUtilizationPct),
      numCell(s.vehicleAsp, s.currency),
      numCell(s.autoSalesRev, s.currency),
      numCell(s.zevCreditsRev, s.currency),
      numCell(s.autoLeasingRev, s.currency),
      numCell(s.totalAutoRev, s.currency),
      numCell(s.autoCogs, s.currency),
      pctCell(s.autoGrossMarginPct),
      pctCell(s.autoGrossMarginExCreditsPct),
      decCell(s.batteryPackKwh),
      numCell(s.batteryCostPerKwh, s.currency),
      numCell(s.batteryPackCostPerVeh, s.currency),
      decCell(s.batteryDeployedGwh),
      decCell(s.daysSupply),
      numCell(s.warrantyProvision, s.currency),
      numCell(s.warrantyPerVehicle, s.currency),
      intCell(s.bevDeliveries),
      pctCell(s.bevMixPct),
      intCell(s.financedVehicles),
      pctCell(s.financePenetrationPct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Auto_Audit", rows: auditRows },
    { name: "_Crossfoot_Auto_Sched", rows: schedRows },
  ]);
}

/**
 * v7.2.0 (HISTORIC 50-PILLAR MILESTONE!): Export Defense, Aerospace & Government Contracting Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 30-column institutional schedule + formula-injection neutralization.
 */
export function exportDefenseAeroAuditXlsx(
  report: DefenseAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r]/.test(c) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: DefenseAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO_X") return `${v.toFixed(2)}x`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "CURRENCY") return formatDefenseMoney(v, ccy);
    return String(v);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Defense, Aerospace & Government Contracting Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Prime Contractor / OEM", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(2)) } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Defense, Aerospace & Gov Contracting Schedule (FAR / CAS / ASC 606-10-25-27)", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Backlog",
      "New Orders",
      "Backlog Adj",
      "Funded Backlog",
      "Unfunded Backlog",
      "Total Backlog",
      "Revenue",
      "Book-to-Bill (x)",
      "Backlog Cov (Yrs)",
      "Funded Share %",
      "FFP Mix %",
      "Cost-Plus Mix %",
      "T&M Mix %",
      "Contract Value",
      "Cum Costs",
      "Total EAC Cost",
      "% Complete",
      "Cum Rev Rec",
      "EAC Margin %",
      "Fwd Loss Res",
      "Op Income",
      "Op Margin %",
      "OCF",
      "CapEx",
      "FCF",
      "Net Income",
      "FCF Conv %",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      s.currency,
      numCell(s.begBacklog, s.currency),
      numCell(s.newOrders, s.currency),
      numCell(s.backlogAdj, s.currency),
      numCell(s.fundedBacklog, s.currency),
      numCell(s.unfundedBacklog, s.currency),
      numCell(s.totalBacklog, s.currency),
      numCell(s.revenue, s.currency),
      decCell(s.bookToBill),
      decCell(s.backlogCoverageYrs),
      pctCell(s.fundedSharePct),
      pctCell(s.ffpMixPct),
      pctCell(s.costPlusMixPct),
      pctCell(s.tmMixPct),
      numCell(s.contractValue, s.currency),
      numCell(s.cumCostsIncurred, s.currency),
      numCell(s.totalEacCost, s.currency),
      pctCell(s.pctComplete),
      numCell(s.cumRevRecognized, s.currency),
      pctCell(s.eacMarginPct),
      numCell(s.fwdLossReserve, s.currency),
      numCell(s.opIncome, s.currency),
      pctCell(s.opMarginPct),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      numCell(s.netIncome, s.currency),
      pctCell(s.fcfConversionPct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Defense_Audit", rows: auditRows },
    { name: "_Crossfoot_Defense_Sched", rows: schedRows },
  ]);
}

/**
 * v7.3.0: Export Maritime Shipping, Freight Logistics & Class I Rail Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 33-column institutional schedule + formula-injection neutralization.
 */
export function exportShippingLogisticsAuditXlsx(
  report: LogisticsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r]/.test(c) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: LogisticsAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "DAYS") return `${v.toLocaleString("en-US", { maximumFractionDigits: 1 })}d`;
    if (u === "RATE_DAY") return `${formatLogisticsMoney(v, ccy)}/day`;
    if (u === "RATE_UNIT") return formatLogisticsMoney(v, ccy);
    if (u === "CURRENCY") return formatLogisticsMoney(v, ccy);
    return String(v);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Maritime Shipping, Freight Logistics & Rail Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Carrier / Operator", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const rate4Cell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 6 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Maritime Shipping, Rail & Freight Logistics Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Ownership Days",
      "Drydock Days",
      "Available Days",
      "Operating Days",
      "Fleet Util %",
      "Voyage Rev",
      "Voyage Exp",
      "TCE / Day",
      "Vessel OPEX",
      "OPEX / Day",
      "TEU Volume",
      "Rate / TEU",
      "Container Rev",
      "Bunker Exp",
      "Bunker %",
      "Rail RTM",
      "Yield / RTM",
      "LTL Shipments",
      "Rev / Shipment",
      "LTL CWT",
      "Rev / CWT",
      "Parcel Vol",
      "Rev / Pkg",
      "Freight Rev",
      "Operating Exp",
      "Operating Ratio %",
      "Op Margin %",
      "EBITDA",
      "EBITDA Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      s.currency,
      intCell(s.ownershipDays),
      intCell(s.drydockDays),
      intCell(s.availableDays),
      intCell(s.operatingDays),
      pctCell(s.fleetUtilizationPct),
      numCell(s.voyageRev, s.currency),
      numCell(s.voyageExp, s.currency),
      numCell(s.tceRatePerDay, s.currency),
      numCell(s.vesselOpex, s.currency),
      numCell(s.vesselOpexPerDay, s.currency),
      intCell(s.teuVolume),
      numCell(s.freightRatePerTeu, s.currency),
      numCell(s.containerRev, s.currency),
      numCell(s.bunkerExp, s.currency),
      pctCell(s.bunkerSharePct),
      intCell(s.railRtm),
      rate4Cell(s.railYieldPerRtm),
      intCell(s.ltlShipments),
      numCell(s.ltlRevPerShipment, s.currency),
      intCell(s.ltlCwt),
      numCell(s.ltlRevPerCwt, s.currency),
      intCell(s.parcelVolume),
      numCell(s.parcelRevPerPkg, s.currency),
      numCell(s.freightRev, s.currency),
      numCell(s.operatingExp, s.currency),
      pctCell(s.operatingRatioPct),
      pctCell(s.opMarginPct),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      numCell(s.moneyTol, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Logistics_Audit", rows: auditRows },
    { name: "_Crossfoot_Logistics_Sched", rows: schedRows },
  ]);
}

/**
 * v7.4.0: Export Payments, FinTech, Card Networks & Merchant Acquiring Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 31-column institutional schedule + formula-injection neutralization.
 */
export function exportPaymentsFintechAuditXlsx(
  report: PaymentsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    // RT64-09: Neutralize leading whitespace/newlines/control chars before dangerous formula prefixes!
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: PaymentsAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "BPS") return `${(v * 10000).toFixed(1)} bps`;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatPaymentsMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Payments, FinTech & Merchant Acquiring Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / PSP / Acquirer", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", report.currency],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Payments, FinTech & Merchant Acquiring Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "TPV / GPV",
      "Transactions",
      "Avg Ticket",
      "Cross-Border Vol",
      "Cross-Border %",
      "Gross Proc Rev",
      "Interchange & Scheme",
      "Interchange Fees",
      "Scheme Fees",
      "Net Proc Rev",
      "Total Net Rev",
      "Gross Take Rate %",
      "Net Take Rate %",
      "Direct Proc Cost",
      "Gross Profit",
      "Gross Margin %",
      "Fraud / CB Loss",
      "Loss Rate %",
      "Beg Merchants",
      "Added Merchants",
      "Churned Merchants",
      "End Merchants",
      "Merchant Churn %",
      "TPV / Merchant",
      "Customer Funds",
      "Float Income",
      "Float Yield %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      s.currency,
      numCell(s.tpv, s.currency),
      intCell(s.transactions),
      numCell(s.avgTicket, s.currency),
      numCell(s.crossBorderVol, s.currency),
      pctCell(s.crossBorderSharePct),
      numCell(s.grossProcRev, s.currency),
      numCell(s.interchangeSchemeFees, s.currency),
      numCell(s.interchangeFees, s.currency),
      numCell(s.schemeFees, s.currency),
      numCell(s.netProcRev, s.currency),
      numCell(s.totalNetRev, s.currency),
      pctCell(s.grossTakeRatePct),
      pctCell(s.netTakeRatePct),
      numCell(s.procDirectCost, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.fraudChargebackLoss, s.currency),
      pctCell(s.lossRatePct),
      intCell(s.begMerchants),
      intCell(s.addedMerchants),
      intCell(s.churnedMerchants),
      intCell(s.endMerchants),
      pctCell(s.merchantChurnPct),
      numCell(s.tpvPerMerchant, s.currency),
      numCell(s.customerFunds, s.currency),
      numCell(s.floatIncome, s.currency),
      pctCell(s.floatYieldPct),
      numCell(s.moneyTol, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Payments_Audit", rows: auditRows },
    { name: "_Crossfoot_Payments_Sched", rows: schedRows },
  ]);
}

/**
 * v7.5.0: Export Media, Streaming, Gaming & Digital Advertising Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 34-column institutional schedule + formula-injection neutralization.
 */
export function exportMediaAdtechAuditXlsx(
  report: MediaAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: MediaAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatMediaMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Media, Streaming, Gaming & Digital Advertising Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Platform / Studio", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const rate4Cell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 6 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Media, Streaming, Gaming & Digital Advertising Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Subs",
      "Gross Adds",
      "Churned Subs",
      "Net Adds",
      "End Subs",
      "Sub Churn %",
      "Monthly ARM",
      "Sub Revenue",
      "Ad Impressions",
      "eCPM",
      "Ad Clicks",
      "CTR %",
      "CPC",
      "Ad Revenue",
      "Gross Media Spend",
      "AdTech Net Rev",
      "AdTech Take %",
      "DAU",
      "MAU",
      "DAU/MAU %",
      "Cash Content Spend",
      "Content Amort",
      "Content Amort %",
      "Cash/Amort (x)",
      "Gaming GAAP Rev",
      "Deferred Rev Delta",
      "Gross Bookings",
      "Total Revenue",
      "Gross Profit",
      "Gross Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.begSubs),
      intCell(s.grossAddSubs),
      intCell(s.churnedSubs),
      intCell(s.netAddSubs),
      intCell(s.endSubs),
      pctCell(s.subChurnPct),
      numCell(s.monthlyArm, s.currency),
      numCell(s.subRevenue, s.currency),
      intCell(s.adImpressions),
      numCell(s.ecpm, s.currency),
      intCell(s.adClicks),
      pctCell(s.ctrPct),
      rate4Cell(s.cpc),
      numCell(s.adRevenue, s.currency),
      numCell(s.grossMediaSpend, s.currency),
      numCell(s.adtechNetRev, s.currency),
      pctCell(s.adtechTakeRatePct),
      intCell(s.dau),
      intCell(s.mau),
      pctCell(s.dauMauPct),
      numCell(s.cashContentSpend, s.currency),
      numCell(s.contentAmort, s.currency),
      pctCell(s.contentAmortPct),
      numCell(s.contentCashToAmort, "USD"),
      numCell(s.gamingGaapRev, s.currency),
      numCell(s.deferredRevDelta, s.currency),
      numCell(s.grossBookings, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      rate4Cell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Media_Audit", rows: auditRows },
    { name: "_Crossfoot_Media_Sched", rows: schedRows },
  ]);
}

/**
 * v7.6.0: Export Healthcare Systems, Hospitals, Managed Care & Payer Economics Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 33-column institutional schedule + formula-injection neutralization.
 */
export function exportHealthcareHospitalAuditXlsx(
  report: HealthcareAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: HealthcareAuditReport["checks"][number]["unit"], ccy: string, accountKey?: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return accountKey === "HC_ALOS_PROOF" ? `${v.toFixed(2)}d` : `${v.toFixed(1)}d`;
    return formatHealthcareMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency, c.accountKey)),
    safeText(fmtVal(c.actual, c.unit, c.currency, c.accountKey)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Healthcare Systems, Hospitals & Managed Care Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Health System / Payer", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const rate4Cell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 6 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Healthcare Systems, Hospitals & Managed Care Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Beg Members",
      "Enrolled",
      "Disenrolled",
      "End Members",
      "PMPM Premium",
      "PMPM Med Cost",
      "PMPM Margin",
      "Premium Rev",
      "Medical Claims",
      "MLR %",
      "Operating Cost",
      "Op Cost Ratio %",
      "Combined Ratio %",
      "IBNR Payable",
      "DCP (Days)",
      "Staffed Beds",
      "Patient Days",
      "Occupancy %",
      "Admissions",
      "ALOS (Days)",
      "Adj Admissions",
      "Net Patient Rev",
      "Rev / Adj Adm",
      "Net Patient AR",
      "Days in AR",
      "Salaries & Ben",
      "Labor % Rev",
      "Uncomp Care",
      "Uncomp Care %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.begMembers),
      intCell(s.enrolledMembers),
      intCell(s.disenrolledMembers),
      intCell(s.endMembers),
      numCell(s.pmpmPremium, s.currency),
      numCell(s.pmpmMedicalCost, s.currency),
      numCell(s.pmpmMargin, s.currency),
      numCell(s.premiumRevenue, s.currency),
      numCell(s.medicalClaims, s.currency),
      pctCell(s.mlrPct),
      numCell(s.operatingCost, s.currency),
      pctCell(s.operatingCostRatioPct),
      pctCell(s.combinedRatioPct),
      numCell(s.ibnrPayable, s.currency),
      rate4Cell(s.dcpDays),
      intCell(s.staffedBeds),
      intCell(s.patientDays),
      pctCell(s.occupancyPct),
      intCell(s.admissions),
      rate4Cell(s.alosDays),
      intCell(s.adjAdmissions),
      numCell(s.netPatientRev, s.currency),
      numCell(s.revPerAdjAdm, s.currency),
      numCell(s.netPatientAr, s.currency),
      rate4Cell(s.daysInAr),
      numCell(s.salariesBenefits, s.currency),
      pctCell(s.laborPct),
      numCell(s.uncompCare, s.currency),
      pctCell(s.uncompCarePct),
      rate4Cell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Healthcare_Audit", rows: auditRows },
    { name: "_Crossfoot_Healthcare_Sched", rows: schedRows },
  ]);
}

/**
 * v7.7.0: Export Agriculture, Timberland, Food Processing & CPG Economics Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 33-column institutional schedule + formula-injection neutralization.
 */
export function exportAgriCpgAuditXlsx(
  report: AgriCpgAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: AgriCpgAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "YIELD_UNIT") return v.toFixed(2);
    return formatAgriCpgMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Agriculture, Timberland, Food Processing & CPG Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Brand", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  // RT67-15: Use currency-neutral styleIdx 5 (`#,##0.00`) for Crop Yield, Inv Turnover, Money Tol & non-USD rates (never hardcoded `$` styleIdx 6!)
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Agriculture, Timberland, Food Processing & CPG Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Volume/Mix %",
      "Price/Mix %",
      "Organic Growth %",
      "FX Impact %",
      "M&A Impact %",
      "Reported Growth %",
      "Gross Sales",
      "Trade Promotions",
      "Trade Promo %",
      "Net Sales",
      "Brand A&P Spend",
      "Brand A&P %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "Crush Volume",
      "Crush Margin/Unit",
      "Total Crush Margin",
      "Harvested Area",
      "Crop Yield",
      "Crop Production",
      "Timber Volume",
      "Stumpage Price",
      "Timber Revenue",
      "Inventory",
      "Inv Turnover (x)",
      "Shrinkage Cost",
      "Shrinkage %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      pctCell(s.volumeMixGrowthPct),
      pctCell(s.priceMixGrowthPct),
      pctCell(s.organicGrowthPct),
      pctCell(s.fxImpactPct),
      pctCell(s.mnaImpactPct),
      pctCell(s.reportedGrowthPct),
      numCell(s.grossSales, s.currency),
      numCell(s.tradePromotions, s.currency),
      pctCell(s.tradePromoPct),
      numCell(s.netSales, s.currency),
      numCell(s.apSpend, s.currency),
      pctCell(s.apPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      intCell(s.crushVolume),
      neutralDecCell(s.crushMarginPerUnit),
      numCell(s.totalCrushMargin, s.currency),
      intCell(s.harvestedArea),
      neutralDecCell(s.cropYield),
      intCell(s.cropProduction),
      intCell(s.timberVolume),
      neutralDecCell(s.stumpagePrice),
      numCell(s.timberRevenue, s.currency),
      numCell(s.inventory, s.currency),
      neutralDecCell(s.inventoryTurnover),
      numCell(s.shrinkageCost, s.currency),
      pctCell(s.shrinkagePct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_AgriCPG_Audit", rows: auditRows },
    { name: "_Crossfoot_AgriCPG_Sched", rows: schedRows },
  ]);
}

/**
 * v7.8.0: Export Industrial Machinery, Equipment Rental, MRO & Construction Engineering Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 36-column institutional schedule + formula-injection neutralization.
 */
export function exportIndustrialEquipAuditXlsx(
  report: IndEquipAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: IndEquipAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    return formatIndEquipMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Industrial Machinery, Equipment Rental, MRO & Construction Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / OEM / Fleet", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  // Currency-neutral styleIdx 5 (`#,##0.00`) for all decimals, multiples, months & moneyTol (never hardcoded `$` styleIdx 6!)
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Industrial Machinery, Equipment Rental, MRO & Construction Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Fleet OEC",
      "Gross Rental CapEx",
      "OEC Disposals",
      "End Fleet OEC",
      "Disposal Proceeds",
      "Net Rental CapEx",
      "Rental Revenue",
      "Days on Rent",
      "Avail Fleet Days",
      "Time Util %",
      "Dollar Util %",
      "Fleet Age (mos)",
      "Total Industrial Rev",
      "Aftermarket MRO Rev",
      "Aftermarket Mix %",
      "New Orders",
      "Book-to-Bill (x)",
      "Beg Backlog",
      "End Backlog",
      "Backlog Months",
      "Contract Value",
      "Cum Costs Incurred",
      "Est Total Cost (EAC)",
      "POC % Complete",
      "Cum Earned Rev",
      "Progress Billings",
      "CIE Underbillings",
      "BIE Overbillings",
      "Net Billings Pos",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.begOec, s.currency),
      numCell(s.grossRentalCapex, s.currency),
      numCell(s.oecDisposals, s.currency),
      numCell(s.endOec, s.currency),
      numCell(s.disposalProceeds, s.currency),
      numCell(s.netRentalCapex, s.currency),
      numCell(s.rentalRevenue, s.currency),
      intCell(s.daysOnRent),
      intCell(s.availFleetDays),
      pctCell(s.timeUtilPct),
      pctCell(s.dollarUtilPct),
      neutralDecCell(s.fleetAgeMonths),
      numCell(s.totalRevenue, s.currency),
      numCell(s.aftermarketRev, s.currency),
      pctCell(s.aftermarketMixPct),
      numCell(s.newOrders, s.currency),
      neutralDecCell(s.bookToBill),
      numCell(s.begBacklog, s.currency),
      numCell(s.endBacklog, s.currency),
      neutralDecCell(s.backlogMonths),
      numCell(s.contractValue, s.currency),
      numCell(s.cumCostsIncurred, s.currency),
      numCell(s.estTotalCost, s.currency),
      pctCell(s.pocPct),
      numCell(s.cumEarnedRev, s.currency),
      numCell(s.progressBillings, s.currency),
      numCell(s.cieUnderbillings, s.currency),
      numCell(s.bieOverbillings, s.currency),
      numCell(s.netBillingsPos, s.currency),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Industrial_Audit", rows: auditRows },
    { name: "_Crossfoot_Industrial_Sched", rows: schedRows },
  ]);
}

/**
 * v7.9.0: Export Institutional Asset & Wealth Management, Private Banking & Brokerage Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 33-column institutional schedule + formula-injection neutralization.
 */
export function exportWealthBrokerageAuditXlsx(
  report: WealthAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: WealthAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "BPS") return `${v.toFixed(1)} bps`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return `${Math.round(v)} days`;
    return formatWealthMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Asset & Wealth Management, Private Banking & Brokerage Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Firm / Wealth Platform", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  // Currency-neutral styleIdx 5 (`#,##0.00`) for all decimals, bps, rev/trade & moneyTol (never hardcoded `$` styleIdx 6!)
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Asset & Wealth Management, Private Banking & Brokerage Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg AUM",
      "Net New Assets (NNA)",
      "Market Appreciation",
      "FX Impact AUM",
      "End AUM",
      "Fee-Based AUM",
      "Fee-Based Mix %",
      "NNA Organic Growth %",
      "Advisory Fees",
      "Effective Fee (bps)",
      "Client Cash Sweep",
      "Sweep NII",
      "Sweep Yield %",
      "Margin Loans",
      "Margin NII",
      "Margin Yield %",
      "DARTs",
      "Trading Days",
      "Rev / Trade",
      "Trading & Comm Rev",
      "Total NII",
      "Other Rev",
      "Total Revenue",
      "Comp Expense",
      "Comp Ratio %",
      "Total OpEx",
      "Pre-Tax Income",
      "Pre-Tax Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.begAum, s.currency),
      numCell(s.netNewAssets, s.currency),
      numCell(s.marketAppreciation, s.currency),
      numCell(s.fxImpactAum, s.currency),
      numCell(s.endAum, s.currency),
      numCell(s.feeBasedAum, s.currency),
      pctCell(s.feeBasedMixPct),
      pctCell(s.nnaGrowthPct),
      numCell(s.advisoryFees, s.currency),
      neutralDecCell(s.effectiveFeeBps),
      numCell(s.clientCashSweep, s.currency),
      numCell(s.sweepNii, s.currency),
      pctCell(s.sweepYieldPct),
      numCell(s.marginLoans, s.currency),
      numCell(s.marginNii, s.currency),
      pctCell(s.marginYieldPct),
      intCell(s.darts),
      intCell(s.tradingDays),
      neutralDecCell(s.revPerTrade),
      numCell(s.tradingRev, s.currency),
      numCell(s.totalNii, s.currency),
      numCell(s.otherRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.compExpense, s.currency),
      pctCell(s.compRatioPct),
      numCell(s.totalOpex, s.currency),
      numCell(s.preTaxIncome, s.currency),
      pctCell(s.preTaxMarginPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Wealth_Audit", rows: auditRows },
    { name: "_Crossfoot_Wealth_Sched", rows: schedRows },
  ]);
}

/**
 * v8.0.0 LANDMARK: Export Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 31-column institutional schedule + formula-injection neutralization.
 */
export function exportChemRefiningAuditXlsx(
  report: ChemAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: ChemAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "VOLUME") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return `${Math.round(v)} days`;
    if (u === "UNIT_MONEY") return formatChemUnitMoney(v, ccy);
    return formatChemMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Chemicals, Petrochemicals, Oil Refining & Basic Materials Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Refinery / Complex", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  // Currency-neutral styleIdx 5 (`#,##0.00`), 8 (`#,##0`), 4 (`0.00%`) — never hardcoded `$` styleIdx 6!
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Chemicals, Petrochemicals, Oil Refining & Basic Materials Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Days",
      "Crude Price",
      "Gasoline Price",
      "Distillate Price",
      "3-2-1 Crack Spread",
      "Throughput (bpd)",
      "Operating Days",
      "Total Throughput (bbl)",
      "Nameplate Capacity",
      "Plant Utilization %",
      "Realized Ref Margin/bbl",
      "Crack Capture Rate %",
      "Total Ref Gross Margin",
      "Sales Volume",
      "Realized Price/Unit",
      "Unit Feedstock Cost",
      "Unit Cash Margin",
      "EBITDA/Unit",
      "Total Revenue",
      "Feedstock & Energy Cost",
      "Feedstock %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "Turnaround CapEx",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.daysInPeriod),
      neutralDecCell(s.crudePrice),
      neutralDecCell(s.gasolinePrice),
      neutralDecCell(s.distillatePrice),
      neutralDecCell(s.crackSpread321),
      intCell(s.throughputBpd),
      intCell(s.operatingDays),
      intCell(s.totalThroughputBbl),
      intCell(s.nameplateCap),
      pctCell(s.plantUtilPct),
      neutralDecCell(s.realizedRefMarginBbl),
      pctCell(s.captureRatePct),
      numCell(s.totalRefGrossMargin, s.currency),
      intCell(s.salesVolume),
      neutralDecCell(s.realizedPricePerUnit),
      neutralDecCell(s.unitFeedstockCost),
      neutralDecCell(s.unitCashMargin),
      neutralDecCell(s.ebitdaPerUnit),
      numCell(s.totalRevenue, s.currency),
      numCell(s.feedstockEnergyCost, s.currency),
      pctCell(s.feedstockPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      numCell(s.turnaroundCapex, s.currency),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_ChemRef_Audit", rows: auditRows },
    { name: "_Crossfoot_ChemRef_Sched", rows: schedRows },
  ]);
}

/**
 * v8.1.0: Export Institutional E-Commerce Marketplaces, Ride-Sharing, Food Delivery & Two-Sided Gig Platforms Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 28-column institutional schedule + formula-injection neutralization.
 */
export function exportMarketplaceGigAuditXlsx(
  report: MarketplaceAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: MarketplaceAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "UNIT_MONEY") return formatMarketplaceUnitMoney(v, ccy);
    return formatMarketplaceMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Marketplace, Ride-Sharing & Gig Platform Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Platform", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Marketplace, Ride-Sharing & Gig Platform Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Orders / Trips",
      "AOV",
      "GMV / Gross Bookings",
      "Gross Revenue",
      "Gross Take Rate %",
      "Driver/Consumer Incentives",
      "Net Revenue",
      "Net Take Rate %",
      "Beginning MAPCs",
      "New MAPCs",
      "Churned MAPCs",
      "Ending MAPCs",
      "Order Frequency",
      "Variable Fulfillment Costs",
      "Contribution Profit",
      "Contrib / Order",
      "Contrib Margin % GMV",
      "Contrib Margin % Net Rev",
      "Sales & Marketing",
      "S&M % GMV",
      "Adj EBITDA",
      "EBITDA % GMV",
      "EBITDA % Net Rev",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      intCell(s.orders),
      neutralDecCell(s.aov),
      numCell(s.gmv, s.currency),
      numCell(s.grossRevenue, s.currency),
      pctCell(s.grossTakeRatePct),
      numCell(s.incentives, s.currency),
      numCell(s.netRevenue, s.currency),
      pctCell(s.netTakeRatePct),
      intCell(s.begConsumers),
      intCell(s.newConsumers),
      intCell(s.churnedConsumers),
      intCell(s.endConsumers),
      neutralDecCell(s.orderFrequency),
      numCell(s.variableFulfillCosts, s.currency),
      numCell(s.contributionProfit, s.currency),
      neutralDecCell(s.contribPerOrder),
      pctCell(s.contribMarginGmvPct),
      pctCell(s.contribMarginRevPct),
      numCell(s.salesMarketing, s.currency),
      pctCell(s.smGmvPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.ebitdaGmvPct),
      pctCell(s.ebitdaRevPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Mkt_Audit", rows: auditRows },
    { name: "_Crossfoot_Mkt_Sched", rows: schedRows },
  ]);
}

/**
 * HISTORIC v8.2.0: Export Institutional Live Entertainment, Sports Franchises, Theme Parks, Cruises & Casinos Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 32-column institutional schedule + formula-injection neutralization.
 */
export function exportSportsEntertainmentAuditXlsx(
  report: EntAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: EntAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "UNIT_MONEY") return formatEntUnitMoney(v, ccy);
    return formatEntMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Live Entertainment, Sports, Theme Parks, Cruises & Casinos Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Company / Property / Franchise", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Live Entertainment, Sports, Theme Parks, Cruises & Casinos Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Attendance / PCDs",
      "Capacity",
      "Util / Occupancy %",
      "Avg Ticket Price",
      "Ticket / Gate Rev",
      "In-Park Per-Cap",
      "In-Park / Onboard Rev",
      "Total Per-Cap Spend",
      "ALBDs",
      "Cruise Net Rev",
      "Cruise Net Yield",
      "NCC ex-Fuel Total",
      "NCC ex-Fuel / ALBD",
      "Table Drop",
      "Table Hold %",
      "Table Win",
      "Slot Handle",
      "Slot Hold %",
      "Slot Win",
      "Other Gaming Win",
      "GGR",
      "Media Rights Rev",
      "Sponsorship Rev",
      "Total Revenue",
      "Player Payroll",
      "Payroll % Rev",
      "Adj EBITDA / EBITDAR",
      "EBITDA / EBITDAR %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.attendance),
      intCell(s.capacity),
      pctCell(s.utilizationPct),
      neutralDecCell(s.avgTicketPrice),
      numCell(s.ticketRevenue, s.currency),
      neutralDecCell(s.inParkPerCap),
      numCell(s.inParkRevenue, s.currency),
      neutralDecCell(s.totalPerCapSpend),
      intCell(s.albd),
      numCell(s.cruiseNetRevenue, s.currency),
      neutralDecCell(s.cruiseNetYield),
      numCell(s.nccExFuelTotal, s.currency),
      neutralDecCell(s.nccExFuelPerAlbd),
      numCell(s.tableDrop, s.currency),
      pctCell(s.tableHoldPct),
      numCell(s.tableWin, s.currency),
      numCell(s.slotHandle, s.currency),
      pctCell(s.slotHoldPct),
      numCell(s.slotWin, s.currency),
      numCell(s.otherGamingWin, s.currency),
      numCell(s.ggr, s.currency),
      numCell(s.mediaRightsRev, s.currency),
      numCell(s.sponsorshipRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.playerPayroll, s.currency),
      pctCell(s.payrollPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Ent_Audit", rows: auditRows },
    { name: "_Crossfoot_Ent_Sched", rows: schedRows },
  ]);
}

/**
 * v8.3.0: Export Institutional Professional Services, IT Consulting, Management Advisory & Staffing Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 31-column institutional schedule + formula-injection neutralization.
 */
export function exportStaffingConsultingAuditXlsx(
  report: ProAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: ProAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "UNIT_MONEY") return formatProUnitMoney(v, ccy);
    return formatProMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Professional Services, IT Consulting & Staffing Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Firm / Practice / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Professional Services, IT Consulting & Staffing Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Headcount",
      "Gross Hires",
      "Attrition Count",
      "End Headcount",
      "Billable Headcount",
      "Attrition Rate %",
      "Avail Hrs / FTE",
      "Utilization %",
      "Billable Hours",
      "Standard Bill Rate",
      "Realized Bill Rate",
      "Realization %",
      "Hourly Pay Rate",
      "Hourly Spread",
      "Bill-to-Pay GM %",
      "New Bookings",
      "Book-to-Bill (x)",
      "Ending Backlog",
      "Backlog Coverage (mos)",
      "Total Revenue",
      "Rev / FTE",
      "Cost of Services",
      "Gross Profit",
      "Gross Margin %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      intCell(s.begHeadcount),
      intCell(s.hires),
      intCell(s.attritionCount),
      intCell(s.endHeadcount),
      intCell(s.billableHeadcount),
      pctCell(s.attritionRatePct),
      neutralDecCell(s.availHoursPerFte),
      pctCell(s.utilizationPct),
      intCell(s.billableHours),
      neutralDecCell(s.standardBillRate),
      neutralDecCell(s.realizedBillRate),
      pctCell(s.realizationRatePct),
      neutralDecCell(s.payRate),
      neutralDecCell(s.hourlySpread),
      pctCell(s.billPayMarginPct),
      numCell(s.newBookings, s.currency),
      neutralDecCell(s.bookToBill),
      numCell(s.backlog, s.currency),
      neutralDecCell(s.backlogMonths),
      numCell(s.totalRevenue, s.currency),
      numCell(s.revPerFte, s.currency),
      numCell(s.costOfServices, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Pro_Audit", rows: auditRows },
    { name: "_Crossfoot_Pro_Sched", rows: schedRows },
  ]);
}

/**
 * v8.4.0: Export Institutional Waste Management, Environmental Services & Circular Recycling Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 44-column institutional schedule + formula-injection neutralization.
 */
export function exportWasteEnvAuditXlsx(
  report: WasteAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: WasteAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    if (u === "VOLUME") return Math.round(v).toLocaleString("en-US");
    if (u === "UNIT_MONEY") return formatWasteUnitMoney(v, ccy);
    return formatWasteMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Waste Management, Environmental Services & Circular Recycling Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Operator / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Waste Management, Environmental Services & Circular Recycling Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Core Price %",
      "Internal Volume %",
      "Organic Growth %",
      "Acquisitions %",
      "Commodity / Fuel %",
      "FX Growth %",
      "Reported Growth %",
      "Landfill Tons",
      "Tipping Fee / Ton",
      "Landfill Revenue",
      "Collection Routes",
      "Rev / Route",
      "Collection Revenue",
      "Transfer Revenue",
      "Recycled Tons",
      "Recycling Price / Ton",
      "Recycling Revenue",
      "Env Services Revenue",
      "Other Waste Revenue",
      "Total Revenue",
      "Internalized Tons",
      "Collected Tons",
      "Internalization %",
      "Remaining Airspace",
      "Airspace Life (yrs)",
      "Beg Closure Liab",
      "Closure Accretion",
      "Closure Additions",
      "Closure Cash Spend",
      "End Closure Liab",
      "Operating Costs",
      "Gross Profit",
      "Gross Margin %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Conversion %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      pctCell(s.corePricePct),
      pctCell(s.internalVolumePct),
      pctCell(s.organicGrowthPct),
      pctCell(s.acquisitionsPct),
      pctCell(s.commodityFuelPct),
      pctCell(s.fxGrowthPct),
      pctCell(s.reportedGrowthPct),
      intCell(s.landfillTons),
      neutralDecCell(s.tippingFeePerTon),
      numCell(s.landfillRevenue, s.currency),
      intCell(s.collectionRoutes),
      numCell(s.revPerRoute, s.currency),
      numCell(s.collectionRevenue, s.currency),
      numCell(s.transferRevenue, s.currency),
      intCell(s.recycledTons),
      neutralDecCell(s.recyclingCommodityPrice),
      numCell(s.recyclingRevenue, s.currency),
      numCell(s.envServicesRevenue, s.currency),
      numCell(s.otherWasteRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      intCell(s.internalizedTons),
      intCell(s.totalCollectedTons),
      pctCell(s.internalizationRatePct),
      intCell(s.remainingAirspace),
      neutralDecCell(s.remainingAirspaceYears),
      numCell(s.begClosureLiab, s.currency),
      numCell(s.closureAccretion, s.currency),
      numCell(s.closureAdditions, s.currency),
      numCell(s.closureCashSpend, s.currency),
      numCell(s.endClosureLiab, s.currency),
      numCell(s.operatingCosts, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      pctCell(s.fcfConversionPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Waste_Audit", rows: auditRows },
    { name: "_Crossfoot_Waste_Sched", rows: schedRows },
  ]);
}

/**
 * v8.5.0: Export Institutional EdTech, Higher Education, For-Profit Schools & Online Learning Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 34-column institutional schedule + formula-injection neutralization.
 */
export function exportEdtechEduAuditXlsx(
  report: EduAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: EduAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "UNIT_MONEY") return formatEduUnitMoney(v, ccy);
    return formatEduMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot EdTech, Higher Education & Online Learning Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Institution / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot EdTech, Higher Education & Online Learning Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "DAU",
      "MAU",
      "DAU/MAU %",
      "Paid Subscribers",
      "Paid Conversion %",
      "ARPU",
      "Subscription / Tuition Rev",
      "Beg Enrollments",
      "New Starts",
      "Graduates",
      "Drops",
      "End Enrollments",
      "Retention %",
      "Rev / Student",
      "Enterprise Rev",
      "Degrees Rev",
      "Other Edu Rev",
      "Total Revenue",
      "Title IV Revenue",
      "Title IV % (90/10)",
      "Instructor Payouts",
      "Content Rev Share %",
      "Cost of Revenue",
      "Gross Profit",
      "Gross Margin %",
      "Sales & Marketing",
      "S&M Intensity %",
      "Adj EBITDA",
      "EBITDA Margin %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      intCell(s.dau),
      intCell(s.mau),
      pctCell(s.dauMauPct),
      intCell(s.paidSubscribers),
      pctCell(s.paidConversionPct),
      neutralDecCell(s.arpu),
      numCell(s.subscriptionRevenue, s.currency),
      intCell(s.begEnrollments),
      intCell(s.newStarts),
      intCell(s.graduates),
      intCell(s.drops),
      intCell(s.endEnrollments),
      pctCell(s.retentionRatePct),
      neutralDecCell(s.revPerStudent),
      numCell(s.enterpriseRevenue, s.currency),
      numCell(s.degreesRevenue, s.currency),
      numCell(s.otherEduRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.titleIvRevenue, s.currency),
      pctCell(s.titleIvPct),
      numCell(s.instructorPayouts, s.currency),
      pctCell(s.revSharePct),
      numCell(s.costOfRevenue, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.salesMarketing, s.currency),
      pctCell(s.smIntensityPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Edu_Audit", rows: auditRows },
    { name: "_Crossfoot_Edu_Sched", rows: schedRows },
  ]);
}

/**
 * v8.6.0: Export Institutional Cybersecurity, Cloud Infrastructure (IaaS/PaaS) & Consumption-Metered AI Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 34-column institutional schedule + formula-injection neutralization.
 */
export function exportCloudCyberAiAuditXlsx(
  report: CloudAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: CloudAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "UNIT_MONEY") return formatCloudUnitMoney(v, ccy);
    return formatCloudMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Cybersecurity, Cloud Infrastructure & Consumption AI Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Platform / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Cybersecurity, Cloud Infrastructure & Consumption AI Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Compute Credits",
      "Price / Credit",
      "Consumption Rev",
      "Platform Sub Rev",
      "Prof Services Rev",
      "Other Cloud Rev",
      "Total Revenue",
      "Rev Growth %",
      "Beg RPO",
      "RPO Bookings",
      "End RPO",
      "cRPO",
      "cRPO % of RPO",
      "cRPO Coverage (x)",
      "Total Customers",
      "Multi-Module Cust",
      "Multi-Module %",
      "Hosting/GPU COGS",
      "Hosting COGS %",
      "Cost of Revenue",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income",
      "Operating Margin %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "Rule of 40 %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      intCell(s.computeCredits),
      s.pricePerCredit !== undefined && Number.isFinite(s.pricePerCredit) ? { value: s.pricePerCredit, styleIdx: 9 } : "—",
      numCell(s.consumptionRevenue, s.currency),
      numCell(s.platformSubRevenue, s.currency),
      numCell(s.profServicesRevenue, s.currency),
      numCell(s.otherCloudRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.revenueGrowthPct),
      numCell(s.begRpo, s.currency),
      numCell(s.rpoBookings, s.currency),
      numCell(s.endRpo, s.currency),
      numCell(s.crpo, s.currency),
      pctCell(s.crpoMixPct),
      neutralDecCell(s.crpoCoverage),
      intCell(s.totalCustomers),
      intCell(s.multiModuleCustomers),
      pctCell(s.multiModulePct),
      numCell(s.hostingGpuCogs, s.currency),
      pctCell(s.hostingCogsPct),
      numCell(s.costOfRevenue, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.ruleOf40Pct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Cloud_Audit", rows: auditRows },
    { name: "_Crossfoot_Cloud_Sched", rows: schedRows },
  ]);
}

/**
 * HISTORIC v8.7.0 (1,000 CANONICAL FUNCTIONS!): Export Institutional Consumer Lending, BNPL & Credit Card Issuer Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 30-column institutional schedule + formula-injection neutralization.
 */
export function exportConsumerLendingAuditXlsx(
  report: LendAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: LendAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatLendMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Consumer Lending, BNPL & Credit Card Issuer Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Consumer Lending, BNPL & Credit Card Issuer Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Loan Originations",
      "MDR / Fee %",
      "Origination Rev",
      "Beg Loans",
      "Repayments",
      "End Loans",
      "Avg Loans",
      "Interest & Fee Inc",
      "Portfolio Yield %",
      "Interest Expense",
      "Funding Base",
      "Cost of Funds %",
      "Gross Charge-Offs",
      "Recoveries",
      "Net Charge-Offs",
      "NCO Rate %",
      "30+ DPD Loans",
      "30+ DPD %",
      "CECL Allowance",
      "CECL Coverage %",
      "Reserve / NCO (x)",
      "Risk-Adj Margin %",
      "Total Net Revenue",
      "Non-Interest OpEx",
      "Efficiency Ratio %",
      "Money Tol",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.originations, s.originationsCcy ?? s.currency),
      pctCell(s.mdrFeePct),
      numCell(s.originationRev, s.originationRevCcy ?? s.currency),
      numCell(s.begLoans, s.begLoansCcy ?? s.currency),
      numCell(s.repayments, s.repaymentsCcy ?? s.currency),
      numCell(s.endLoans, s.endLoansCcy ?? s.currency),
      numCell(s.avgLoans, s.avgLoansCcy ?? s.currency),
      numCell(s.interestFeeIncome, s.interestFeeIncomeCcy ?? s.currency),
      pctCell(s.portfolioYieldPct),
      numCell(s.interestExpense, s.interestExpenseCcy ?? s.currency),
      numCell(s.fundingBase, s.fundingBaseCcy ?? s.currency),
      pctCell(s.costOfFundsPct),
      numCell(s.grossChargeOffs, s.grossChargeOffsCcy ?? s.currency),
      numCell(s.recoveries, s.recoveriesCcy ?? s.currency),
      numCell(s.netChargeOffs, s.netChargeOffsCcy ?? s.currency),
      pctCell(s.ncoRatePct),
      numCell(s.delinq30Loans, s.delinq30LoansCcy ?? s.currency),
      pctCell(s.delinq30Pct),
      numCell(s.ceclAllowance, s.ceclAllowanceCcy ?? s.currency),
      pctCell(s.ceclCoveragePct),
      neutralDecCell(s.reserveToNco),
      pctCell(s.riskAdjMarginPct),
      numCell(s.totalNetRev, s.totalNetRevCcy ?? s.currency),
      numCell(s.nonIntOpex, s.nonIntOpexCcy ?? s.currency),
      pctCell(s.efficiencyRatioPct),
      neutralDecCell(s.moneyTol),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Lend_Audit", rows: auditRows },
    { name: "_Crossfoot_Lend_Sched", rows: schedRows },
  ]);
}

/**
 * v8.8.0 (1,010 CANONICAL FUNCTIONS!): Export Institutional Data Center, Colocation & Digital Infrastructure Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 32-column institutional schedule + formula-injection neutralization.
 */
export function exportDataCenterInfraAuditXlsx(
  report: DcAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: DcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "POWER_MW") return `${v.toFixed(1)} MW`;
    if (u === "POWER_MWH") return `${v.toFixed(1)} MWh`;
    if (u === "UNIT_PRICE") return formatDcUnitPrice(v, ccy);
    if (u === "RATIO") return v.toFixed(2);
    return formatDcMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Data Center, Colocation & Digital Infrastructure Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Data Center, Colocation & Digital Infrastructure Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Op MW",
      "Delivered MW",
      "Decomm MW",
      "End Op MW",
      "Billed IT MW",
      "Utilization %",
      "MRR / kW-mo",
      "Colocation Rev",
      "Interconnect Rev",
      "Power/Managed Rev",
      "Total DC Rev",
      "Interconnect Mix %",
      "Facility Power",
      "IT Load Power",
      "PUE",
      "Power Expense",
      "Power Cost %",
      "Site OpEx",
      "DC NOI",
      "NOI Margin %",
      "Stab Dev NOI",
      "Dev CapEx",
      "Dev YoC %",
      "AFFO",
      "AFFO / Share",
      "Net Debt",
      "Adj EBITDA",
      "Net Lev (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      neutralDecCell(s.begOpMw),
      neutralDecCell(s.newDeliveredMw),
      neutralDecCell(s.decommMw),
      neutralDecCell(s.endOpMw),
      neutralDecCell(s.billedItLoadMw),
      pctCell(s.utilizationPct),
      numCell(s.mrrPerKw, s.mrrPerKwCcy ?? s.currency),
      numCell(s.coloRev, s.coloRevCcy ?? s.currency),
      numCell(s.interconnectRev, s.interconnectRevCcy ?? s.currency),
      numCell(s.powerManagedRev, s.powerManagedRevCcy ?? s.currency),
      numCell(s.totalDcRev, s.totalDcRevCcy ?? s.currency),
      pctCell(s.interconnectMixPct),
      neutralDecCell(s.totalFacilityPower),
      neutralDecCell(s.itLoadPower),
      neutralDecCell(s.pue),
      numCell(s.powerExpense, s.powerExpenseCcy ?? s.currency),
      pctCell(s.powerCostPct),
      numCell(s.siteOpex, s.siteOpexCcy ?? s.currency),
      numCell(s.dcNoi, s.dcNoiCcy ?? s.currency),
      pctCell(s.noiMarginPct),
      numCell(s.stabilizedDevNoi, s.stabilizedDevNoiCcy ?? s.currency),
      numCell(s.devCapex, s.devCapexCcy ?? s.currency),
      pctCell(s.devYocPct),
      numCell(s.affo, s.affoCcy ?? s.currency),
      numCell(s.affoPerShare, s.affoPerShareCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      neutralDecCell(s.netLeverage),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_DC_Audit", rows: auditRows },
    { name: "_Crossfoot_DC_Sched", rows: schedRows },
  ]);
}

/**
 * v8.9.0 (1,020 CANONICAL FUNCTIONS!): Export Institutional Private Credit, 1940 Act BDC & Direct Lending Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 32-column institutional schedule + formula-injection neutralization.
 */
export function exportPrivateCreditBdcAuditXlsx(
  report: BdcAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: BdcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "PER_SHARE") return formatBdcPerShare(v, ccy);
    return formatBdcMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Private Credit, 1940 Act BDC & Direct Lending Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Private Credit, 1940 Act BDC & Direct Lending Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Port FV",
      "Gross Fundings",
      "Exits/Repay",
      "Net Gain/Loss",
      "End Port FV",
      "End Port Cost",
      "FV / Cost %",
      "Cash Interest",
      "PIK Interest",
      "Div & Fee Inc",
      "Total Inv Inc",
      "PIK Share %",
      "Interest Exp",
      "Mgmt/Inc Fees",
      "Other OpEx",
      "NII",
      "NII / Share",
      "Div / Share",
      "Div Cov %",
      "Total NAV",
      "NAV / Share",
      "Non-Accr Cost",
      "Non-Accr Cost %",
      "Non-Accr FV",
      "Non-Accr FV %",
      "Total Debt",
      "Debt / Equity",
      "1940 Act Cov %",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.begPortfolioFv, s.begPortfolioFvCcy ?? s.currency),
      numCell(s.grossFundings, s.grossFundingsCcy ?? s.currency),
      numCell(s.exitsRepayments, s.exitsRepaymentsCcy ?? s.currency),
      numCell(s.netGainLoss, s.netGainLossCcy ?? s.currency),
      numCell(s.endPortfolioFv, s.endPortfolioFvCcy ?? s.currency),
      numCell(s.endPortfolioCost, s.endPortfolioCostCcy ?? s.currency),
      pctCell(s.fvToCostPct),
      numCell(s.cashInterestInc, s.cashInterestIncCcy ?? s.currency),
      numCell(s.pikInterestInc, s.pikInterestIncCcy ?? s.currency),
      numCell(s.divFeeInc, s.divFeeIncCcy ?? s.currency),
      numCell(s.totalInvInc, s.totalInvIncCcy ?? s.currency),
      pctCell(s.pikSharePct),
      numCell(s.interestFinancingExp, s.interestFinancingExpCcy ?? s.currency),
      numCell(s.mgmtIncentiveFees, s.mgmtIncentiveFeesCcy ?? s.currency),
      numCell(s.otherOpex, s.otherOpexCcy ?? s.currency),
      numCell(s.nii, s.niiCcy ?? s.currency),
      numCell(s.niiPerShare, s.niiPerShareCcy ?? s.currency),
      numCell(s.divPerShare, s.divPerShareCcy ?? s.currency),
      pctCell(s.divCoveragePct),
      numCell(s.totalNav, s.totalNavCcy ?? s.currency),
      numCell(s.navPerShare, s.navPerShareCcy ?? s.currency),
      numCell(s.nonAccrualCost, s.nonAccrualCostCcy ?? s.currency),
      pctCell(s.nonAccrualCostPct),
      numCell(s.nonAccrualFv, s.nonAccrualFvCcy ?? s.currency),
      pctCell(s.nonAccrualFvPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      neutralDecCell(s.debtToEquity),
      pctCell(s.assetCoveragePct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_BDC_Audit", rows: auditRows },
    { name: "_Crossfoot_BDC_Sched", rows: schedRows },
  ]);
}

/**
 * v9.0.0 (LANDMARK 1,030 CANONICAL FUNCTIONS!): Export Institutional Clean Energy, Renewables, BESS Storage & IRA Tax Credits Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 34-column institutional schedule + formula-injection neutralization.
 */
export function exportCleanEnergyAuditXlsx(
  report: CleanEnergyAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: CleanEnergyAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "MW") return formatCleanEnergyMw(v);
    if (u === "MWH") return formatCleanEnergyMwh(v);
    if (u === "HOURS") return `${v.toFixed(2)}h`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    if (u === "PER_MWH") return formatCleanEnergyPrice(v, ccy);
    return formatCleanEnergyMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Clean Energy, Renewables, BESS Storage & IRA Tax Credits Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Clean Energy, Renewables, BESS & IRA Tax Credits Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Hours",
      "Beg Cap (MW)",
      "COD Add (MW)",
      "Retire (MW)",
      "End Cap (MW)",
      "Cap Factor %",
      "Gen (MWh)",
      "BESS (MW)",
      "BESS (MWh)",
      "BESS Dur (h)",
      "PPA $/MWh",
      "PPA Energy Rev",
      "BESS/Cap Rev",
      "REC/Carbon Rev",
      "Total Rev",
      "PTC $/MWh",
      "PTC Credits",
      "ITC Credits",
      "O&M Exp",
      "SG&A/OpEx",
      "Adj EBITDA",
      "EBITDA Mgn %",
      "Debt Service",
      "Maint CapEx",
      "Tax Eq Dist",
      "CFADS",
      "CAFD",
      "Dist Paid",
      "CAFD Payout %",
      "Project DSCR",
      "Net Debt",
      "Net Debt/EBITDA",
      "Rem PPA (yrs)",
      "PTC-Elig (MWh)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.periodHours),
      neutralDecCell(s.begCapacityMw),
      neutralDecCell(s.codAdditionsMw),
      neutralDecCell(s.retirementsMw),
      neutralDecCell(s.endCapacityMw),
      pctCell(s.capacityFactorPct),
      neutralDecCell(s.generationMwh),
      neutralDecCell(s.bessPowerMw),
      neutralDecCell(s.bessEnergyMwh),
      neutralDecCell(s.bessDurationHours),
      numCell(s.avgPpaPricePerMwh, s.avgPpaPriceCcy ?? s.currency),
      numCell(s.ppaEnergyRev, s.ppaEnergyRevCcy ?? s.currency),
      numCell(s.storageCapacityRev, s.storageCapacityRevCcy ?? s.currency),
      numCell(s.recCarbonRev, s.recCarbonRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      numCell(s.ptcRatePerMwh, s.ptcRateCcy ?? s.currency),
      numCell(s.ptcCredits, s.ptcCreditsCcy ?? s.currency),
      numCell(s.itcCredits, s.itcCreditsCcy ?? s.currency),
      numCell(s.omExpense, s.omExpenseCcy ?? s.currency),
      numCell(s.sgaOtherOpex, s.sgaOtherOpexCcy ?? s.currency),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.debtService, s.debtServiceCcy ?? s.currency),
      numCell(s.maintCapex, s.maintCapexCcy ?? s.currency),
      numCell(s.taxEquityDist, s.taxEquityDistCcy ?? s.currency),
      numCell(s.cfads, s.cfadsCcy ?? s.currency),
      numCell(s.cafd, s.cafdCcy ?? s.currency),
      numCell(s.distributionsPaid, s.distributionsPaidCcy ?? s.currency),
      pctCell(s.cafdPayoutPct),
      neutralDecCell(s.projectDscr),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      neutralDecCell(s.netDebtToEbitda),
      neutralDecCell(s.remainingPpaYears),
      neutralDecCell(s.ptcEligibleMwh),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CE_Audit", rows: auditRows },
    { name: "_Crossfoot_CE_Sched", rows: schedRows },
  ]);
}

/**
 * v9.1.0 (1,040 CANONICAL FUNCTIONS!): Export Institutional Life Sciences Tools, CROs, CDMOs & Molecular Diagnostics Audit Workbook!
 * Two-tab binary .xlsx with live `=COUNTIF` audit summary + 35-column institutional schedule + formula-injection neutralization.
 */
export function exportLifeSciencesCroAuditXlsx(
  report: LifeSciAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) => s.replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]/g, " ").slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const fmtVal = (v: number | string, u: LifeSciAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "KL") return formatLifeSciKl(v);
    if (u === "PER_UNIT") return formatLifeSciPerUnit(v, ccy);
    return formatLifeSciMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Life Sciences Tools, CRO, CDMO & Diagnostics Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Life Sciences Tools, CRO, CDMO & Diagnostics Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Backlog",
      "Net Awards",
      "Backlog Burn",
      "Backlog FX/Adj",
      "End Backlog",
      "Book-to-Bill",
      "Backlog Conv %",
      "Cancel Rate %",
      "Inst Base",
      "Pull-Thru/Inst",
      "Instruments Rev",
      "Consumables Rev",
      "Services Rev",
      "Total Rev",
      "Recurring Mix %",
      "Bio Util (kL)",
      "Bio Cap (kL)",
      "Bio Util %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "R&D Exp",
      "R&D Int %",
      "SG&A Exp",
      "D&A Exp",
      "Adj EBITDA",
      "EBITDA Mgn %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Conv %",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.begBacklog, s.begBacklogCcy ?? s.currency),
      numCell(s.netNewAwards, s.netNewAwardsCcy ?? s.currency),
      numCell(s.backlogRevRecog, s.backlogRevRecogCcy ?? s.currency),
      numCell(s.backlogFxAdj, s.backlogFxAdjCcy ?? s.currency),
      numCell(s.endBacklog, s.endBacklogCcy ?? s.currency),
      neutralDecCell(s.bookToBill),
      pctCell(s.backlogConvPct),
      pctCell(s.cancellationRatePct),
      intCell(s.installedBaseUnits),
      numCell(s.pullThroughPerInst, s.pullThroughCcy ?? s.currency),
      numCell(s.instrumentsRev, s.instrumentsRevCcy ?? s.currency),
      numCell(s.consumablesRev, s.consumablesRevCcy ?? s.currency),
      numCell(s.servicesRev, s.servicesRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.recurringMixPct),
      neutralDecCell(s.bioreactorUtilKl),
      neutralDecCell(s.bioreactorCapKl),
      pctCell(s.bioreactorUtilPct),
      numCell(s.cogs, s.cogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.rdExpenseCcy ?? s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      numCell(s.daExpense, s.daExpenseCcy ?? s.currency),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfConversionPct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_LS_Audit", rows: auditRows },
    { name: "_Crossfoot_LS_Sched", rows: schedRows },
  ]);
}

export function exportEquipmentLessorAuditXlsx(
  report: LessorAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\uFFFE\uFFFF]/g, "").slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    return formatLessorMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Aviation, Railcar & Container Equipment Lessor Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Aviation, Railcar & Container Equipment Lessor Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Fleet NBV",
      "Fleet Additions",
      "Fleet Dep",
      "Disposals NBV",
      "End Fleet NBV",
      "Beg Units",
      "Delivered",
      "Sold",
      "End Units",
      "Leased Units",
      "Fleet Util %",
      "Rem Term (Yrs)",
      "Basic Lease Rents",
      "Maint Reserve Rev",
      "Sales Proceeds",
      "Gain on Sale",
      "Gain Margin %",
      "Other Rev",
      "Total Rev",
      "Lease Yield %",
      "Interest Exp",
      "Cost of Debt %",
      "Net Spread %",
      "SG&A / Leasing",
      "Pre-Tax Income",
      "Adj EBITDA",
      "Total Debt",
      "Unsecured Debt",
      "Unencumbered Assets",
      "Total Equity",
      "Debt / Equity",
      "Unenc Cov (x)",
      "Int Cov (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      numCell(s.begFleetNbv, s.begFleetNbvCcy ?? s.currency),
      numCell(s.fleetAdditions, s.fleetAdditionsCcy ?? s.currency),
      numCell(s.fleetDepreciation, s.fleetDepreciationCcy ?? s.currency),
      numCell(s.fleetDisposalsNbv, s.fleetDisposalsNbvCcy ?? s.currency),
      numCell(s.endFleetNbv, s.endFleetNbvCcy ?? s.currency),
      intCell(s.begFleetUnits),
      intCell(s.unitsDelivered),
      intCell(s.unitsSold),
      intCell(s.endFleetUnits),
      intCell(s.leasedUnits),
      pctCell(s.fleetUtilPct),
      neutralDecCell(s.avgRemLeaseTermYrs),
      numCell(s.basicLeaseRents, s.basicLeaseRentsCcy ?? s.currency),
      numCell(s.maintReserveRev, s.maintReserveRevCcy ?? s.currency),
      numCell(s.salesProceeds, s.salesProceedsCcy ?? s.currency),
      numCell(s.gainOnSale, s.gainOnSaleCcy ?? s.currency),
      pctCell(s.gainOnSaleMarginPct),
      numCell(s.otherLeaseRev, s.otherLeaseRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.leaseYieldPct),
      numCell(s.interestExpense, s.interestExpenseCcy ?? s.currency),
      pctCell(s.costOfDebtPct),
      pctCell(s.netSpreadPct),
      numCell(s.sgaLeasingExp, s.sgaLeasingExpCcy ?? s.currency),
      numCell(s.pretaxIncome, s.pretaxIncomeCcy ?? s.currency),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.unsecuredDebt, s.unsecuredDebtCcy ?? s.currency),
      numCell(s.unencumberedAssets, s.unencumberedAssetsCcy ?? s.currency),
      numCell(s.totalEquity, s.totalEquityCcy ?? s.currency),
      neutralDecCell(s.debtToEquity),
      neutralDecCell(s.unencumberedCov),
      neutralDecCell(s.interestCoverage),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Lessor_Audit", rows: auditRows },
    { name: "_Crossfoot_Lessor_Sched", rows: schedRows },
  ]);
}

export function exportPackagingContainersAuditXlsx(
  report: PkgAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\uFFFE\uFFFF]/g, "").slice(0, 32000);
    // RT83-14 + RT84-01: Strip full control range (\x0b-\x1f) BEFORE checking leading formula triggers!
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "TONS") return formatPkgTons(v);
    if (u === "PER_TON") return formatPkgPerTon(v, ccy);
    return formatPkgMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Packaging, Paperboard, Corrugated & Beverage Containers Audit Report", `v${CROSSFOOT_VERSION}`],
    ["Issuer / Client", safeText(engagement?.clientName ?? report.sourceName)],
    ...(engagement?.engagementPeriod ? [["Engagement Period", safeText(engagement.engagementPeriod)]] : []),
    ...(engagement?.preparedBy ? [["Prepared By", safeText(engagement.preparedBy)]] : []),
    ...(engagement?.reviewer ? [["Reviewer", safeText(engagement.reviewer)]] : []),
    ["Standard", report.metrics.standardLabel],
    ["Overall Status", report.overallStatus],
    ["Currency", safeText(report.currency)],
  ];
  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["Warning Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["Fail Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
    [],
    ["ID", "AccountKey", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const neutralDecCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Packaging, Paperboard, Corrugated & Beverage Containers Schedule", `v${CROSSFOOT_VERSION}`],
    ["Source", safeText(report.sourceName)],
    [],
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Shipments (Tons)",
      "Mill Prod (Tons)",
      "Mill Cap (Tons)",
      "Mill Oper %",
      "Internal Box (Tons)",
      "Integration %",
      "Price/Ton",
      "RawMat/Ton",
      "Spread/Ton",
      "EBITDA/Ton",
      "Price/Mix %",
      "Volume %",
      "Organic %",
      "Corrugated Rev",
      "Bev Can Rev",
      "Plastics Rev",
      "Other Rev",
      "Total Rev",
      "RawMat Cost",
      "RawMat %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Exp",
      "D&A Exp",
      "Adj EBITDA",
      "EBITDA Mgn %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Conv %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Lev (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      intCell(s.monthsInPeriod),
      intCell(s.shipmentsTons),
      intCell(s.millProdTons),
      intCell(s.millCapTons),
      pctCell(s.millOperRatePct),
      intCell(s.internalBoxTons),
      pctCell(s.integrationRatePct),
      numCell(s.realizedPricePerTon, s.realizedPriceCcy ?? s.currency),
      numCell(s.rawMatCostPerTon, s.rawMatCostPerTonCcy ?? s.currency),
      numCell(s.unitSpreadPerTon, s.unitSpreadCcy ?? s.currency),
      numCell(s.unitEbitdaPerTon, s.unitEbitdaCcy ?? s.currency),
      pctCell(s.priceMixGrowthPct),
      pctCell(s.volumeGrowthPct),
      pctCell(s.organicGrowthPct),
      numCell(s.corrugatedRev, s.corrugatedRevCcy ?? s.currency),
      numCell(s.beverageCanRev, s.beverageCanRevCcy ?? s.currency),
      numCell(s.plasticsRev, s.plasticsRevCcy ?? s.currency),
      numCell(s.otherPkgRev, s.otherPkgRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      numCell(s.rawMatCost, s.rawMatCostCcy ?? s.currency),
      pctCell(s.rawMatCostPct),
      numCell(s.cogs, s.cogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      numCell(s.daExpense, s.daExpenseCcy ?? s.currency),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      neutralDecCell(s.netLeverage),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Pkg_Audit", rows: auditRows },
    { name: "_Crossfoot_Pkg_Sched", rows: schedRows },
  ]);
}

export function exportHomebuilderAuditXlsx(
  report: HbAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\uFFFE\uFFFF]/g, "").slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "HOMES") return formatHbCount(v, "homes");
    if (u === "LOTS") return formatHbCount(v, "lots");
    if (u === "COMMUNITIES") return formatHbCount(v, "communities");
    if (u === "ASP") return formatHbAsp(v, ccy);
    if (u === "PACE") return `${v.toFixed(2)}/mo`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    return formatHbMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Homebuilders, Residential Developers & Building Products Audit Workpaper", "", "", "", "", "", "", "", ""],
    ["Engine", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Standard", safeText(report.metrics.standardLabel)],
    ["Overall Status", report.overallStatus],
  ];
  if (engagement?.clientName) metaRows.push(["Client / Target", safeText(engagement.clientName)]);
  if (engagement?.preparedBy) metaRows.push(["Prepared By", safeText(engagement.preparedBy)]);
  if (engagement?.reviewer) metaRows.push(["Reviewer", safeText(engagement.reviewer)]);
  if (engagement?.engagementPeriod) metaRows.push(["Engagement Period", safeText(engagement.engagementPeriod)]);

  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);
  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Live Formula"],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["AMBER Warnings", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["RED Fails", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Rule Key", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
  ];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Backlog Units",
      "Gross Orders",
      "Cancellations",
      "Cancel Rate %",
      "Net New Orders",
      "Closings",
      "End Backlog Units",
      "Beg Backlog Val",
      "Net Order Val",
      "End Backlog Val",
      "Backlog ASP",
      "Closing ASP",
      "Active Comm.",
      "Absorption Pace",
      "Home Sales Rev",
      "Land Sales Rev",
      "Fin Svcs Rev",
      "Other Rev",
      "Total Revenue",
      "Home Sales COGS",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "SG&A %",
      "Fin Svcs Pre-Tax",
      "Pre-Tax Income",
      "Pre-Tax Margin %",
      "Owned Lots",
      "Optioned Lots",
      "Total Controlled Lots",
      "Optioned Share %",
      "Land Supply (Yrs)",
      "HB Debt",
      "Cash",
      "Net Debt",
      "Equity",
      "Debt-to-Cap %",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begBacklogUnits),
      intCell(s.grossOrders),
      intCell(s.cancellations),
      pctCell(s.cancelRatePct),
      intCell(s.netNewOrders),
      intCell(s.closings),
      intCell(s.endBacklogUnits),
      numCell(s.begBacklogValue, s.begBacklogValueCcy ?? s.homeSalesRevCcy ?? s.currency),
      numCell(s.netOrderValue, s.netOrderValueCcy ?? s.homeSalesRevCcy ?? s.currency),
      numCell(s.endBacklogValue, s.endBacklogValueCcy ?? s.homeSalesRevCcy ?? s.currency),
      numCell(s.backlogAsp, s.backlogAspCcy ?? s.endBacklogValueCcy ?? s.currency),
      numCell(s.closingAsp, s.closingAspCcy ?? s.homeSalesRevCcy ?? s.currency),
      intCell(s.activeCommunities),
      decCell(s.absorptionPace),
      numCell(s.homeSalesRev, s.homeSalesRevCcy ?? s.currency),
      numCell(s.landSalesRev, s.landSalesRevCcy ?? s.currency),
      numCell(s.finServicesRev, s.finServicesRevCcy ?? s.currency),
      numCell(s.otherRev, s.otherRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      numCell(s.homeSalesCogs, s.homeSalesCogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      pctCell(s.sgaPct),
      numCell(s.finServicesPretax, s.finServicesPretaxCcy ?? s.currency),
      numCell(s.pretaxIncome, s.pretaxIncomeCcy ?? s.currency),
      pctCell(s.pretaxMarginPct),
      intCell(s.ownedLots),
      intCell(s.optionedLots),
      intCell(s.totalControlledLots),
      pctCell(s.optionedSharePct),
      decCell(s.landSupplyYears),
      numCell(s.hbDebt, s.hbDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      numCell(s.equity, s.equityCcy ?? s.currency),
      pctCell(s.debtToCapPct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_HB_Audit", rows: auditRows },
    { name: "_Crossfoot_HB_Sched", rows: schedRows },
  ]);
}

export function exportLuxuryApparelAuditXlsx(
  report: LuxAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    // RT85-24: Strip control chars AND zero-width/bidi characters before leading-formula neutralization!
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "").slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "STORES") return `${Math.round(v).toLocaleString("en-US")} stores`;
    if (u === "SQFT") return formatLuxSqFt(v);
    if (u === "PER_SQFT") return formatLuxPerSqFt(v, ccy);
    if (u === "DAYS") return `${v.toFixed(1)} days`;
    if (u === "TURNS") return `${v.toFixed(2)}x`;
    return formatLuxMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Luxury Goods, Apparel, Footwear & Global Brand Houses Audit Workpaper", "", "", "", "", "", "", "", ""],
    ["Engine", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Standard", safeText(report.metrics.standardLabel)],
    ["Overall Status", report.overallStatus],
  ];
  if (engagement?.clientName) metaRows.push(["Client / Target", safeText(engagement.clientName)]);
  if (engagement?.preparedBy) metaRows.push(["Prepared By", safeText(engagement.preparedBy)]);
  if (engagement?.reviewer) metaRows.push(["Reviewer", safeText(engagement.reviewer)]);
  if (engagement?.engagementPeriod) metaRows.push(["Engagement Period", safeText(engagement.engagementPeriod)]);

  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);
  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Live Formula"],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["AMBER Warnings", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["RED Fails", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Rule Key", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
  ];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Stores",
      "Openings",
      "Closures",
      "End Stores",
      "Total Sq Ft",
      "Sales / Sq Ft",
      "Sales / Store",
      "Comp Sales %",
      "Retail Rev",
      "E-Com Rev",
      "DTC Rev",
      "Wholesale Rev",
      "Licensing Rev",
      "Total Revenue",
      "DTC Share %",
      "E-Com Share %",
      "Americas Rev",
      "EMEA Rev",
      "APAC Rev",
      "Japan/RoW Rev",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Marketing Exp",
      "Marketing %",
      "SG&A Expense",
      "SG&A %",
      "EBIT",
      "EBIT Margin %",
      "Inventory",
      "Inv Turnover",
      "DIO (Days)",
      "OCF",
      "CapEx",
      "FCF",
      "Net Debt",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begStores),
      intCell(s.storeOpenings),
      intCell(s.storeClosures),
      intCell(s.endStores),
      intCell(s.totalSqFt),
      numCell(s.salesPerSqFt, s.salesPerSqFtCcy ?? s.currency),
      numCell(s.salesPerStore, s.salesPerStoreCcy ?? s.currency),
      pctCell(s.compSalesGrowthPct),
      numCell(s.retailRev, s.retailRevCcy ?? s.currency),
      numCell(s.ecomRev, s.ecomRevCcy ?? s.currency),
      numCell(s.dtcRev, s.dtcRevCcy ?? s.currency),
      numCell(s.wholesaleRev, s.wholesaleRevCcy ?? s.currency),
      numCell(s.licensingRev, s.licensingRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.dtcSharePct),
      pctCell(s.ecomSharePct),
      numCell(s.americasRev, s.totalRevenueCcy ?? s.currency),
      numCell(s.emeaRev, s.totalRevenueCcy ?? s.currency),
      numCell(s.apacRev, s.totalRevenueCcy ?? s.currency),
      numCell(s.japanRowRev, s.totalRevenueCcy ?? s.currency),
      numCell(s.cogs, s.cogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.marketingExp, s.marketingExpCcy ?? s.currency),
      pctCell(s.marketingPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      pctCell(s.sgaPct),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.inventory, s.inventoryCcy ?? s.currency),
      decCell(s.invTurnover),
      decCell(s.dioDays),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Lux_Audit", rows: auditRows },
    { name: "_Crossfoot_Lux_Sched", rows: schedRows },
  ]);
}

export function exportRestaurantQsrAuditXlsx(
  report: QsrAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "").slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNITS") return `${Math.round(v).toLocaleString("en-US")} units`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatQsrMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Restaurants, QSR, Franchise Systems & Foodservice Chains Audit Workpaper", "", "", "", "", "", "", "", ""],
    ["Engine", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Standard", safeText(report.metrics.standardLabel)],
    ["Overall Status", report.overallStatus],
  ];
  if (engagement?.clientName) metaRows.push(["Client / Target", safeText(engagement.clientName)]);
  if (engagement?.preparedBy) metaRows.push(["Prepared By", safeText(engagement.preparedBy)]);
  if (engagement?.reviewer) metaRows.push(["Reviewer", safeText(engagement.reviewer)]);
  if (engagement?.engagementPeriod) metaRows.push(["Engagement Period", safeText(engagement.engagementPeriod)]);

  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);
  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Live Formula"],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["AMBER Warnings", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["RED Fails", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Rule Key", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
  ];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Units",
      "Openings",
      "Closures",
      "Net Other Units",
      "End Units",
      "Company Units",
      "Franchised Units",
      "Franchised Mix %",
      "Company Sales",
      "Franchisee Sales",
      "Systemwide Sales",
      "AUV",
      "Comp Sales %",
      "Comp Traffic %",
      "Comp Ticket %",
      "Franchise Royalties",
      "Ad Fund / Other Rev",
      "Total Revenue",
      "Royalty Rate %",
      "Food & Paper Cost",
      "Food & Paper %",
      "Labor Cost",
      "Labor %",
      "Occupancy & Other",
      "Occupancy %",
      "Pre-Opening Cost",
      "Restaurant Profit",
      "Restaurant Margin %",
      "Prime Cost %",
      "G&A Expense",
      "G&A % Systemwide",
      "G&A % Revenue",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Conversion %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begUnits),
      intCell(s.unitOpenings),
      intCell(s.unitClosures),
      intCell(s.unitNetOther),
      intCell(s.endUnits),
      intCell(s.companyUnits),
      intCell(s.franchisedUnits),
      pctCell(s.franchisedMixPct),
      numCell(s.companySales, s.companySalesCcy ?? s.currency),
      numCell(s.franchiseeSales, s.franchiseeSalesCcy ?? s.currency),
      numCell(s.systemwideSales, s.systemwideSalesCcy ?? s.currency),
      numCell(s.auv, s.auvCcy ?? s.currency),
      pctCell(s.compSalesPct),
      pctCell(s.compTrafficPct),
      pctCell(s.compTicketPct),
      numCell(s.franchiseRoyaltyRev, s.franchiseRoyaltyRevCcy ?? s.currency),
      numCell(s.adFundOtherRev, s.adFundOtherRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.royaltyRatePct),
      numCell(s.foodPaperCost, s.foodPaperCostCcy ?? s.currency),
      pctCell(s.foodPaperPct),
      numCell(s.laborCost, s.laborCostCcy ?? s.currency),
      pctCell(s.laborPct),
      numCell(s.occupancyOtherCost, s.occupancyOtherCostCcy ?? s.currency),
      pctCell(s.occupancyOtherPct),
      numCell(s.preOpeningCost, s.companySalesCcy ?? s.currency),
      numCell(s.restaurantProfit, s.restaurantProfitCcy ?? s.currency),
      pctCell(s.restaurantMarginPct),
      pctCell(s.primeCostPct),
      numCell(s.gaExpense, s.gaExpenseCcy ?? s.currency),
      pctCell(s.gaPctSystemwide),
      pctCell(s.gaPctRevenue),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Qsr_Audit", rows: auditRows },
    { name: "_Crossfoot_Qsr_Sched", rows: schedRows },
  ]);
}

export function exportGroceryPharmacyAuditXlsx(
  report: GrocAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string) => {
    const cleaned = s.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "").slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const fmtVal = (v: number | string, u: string, ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "STORES") return `${Math.round(v).toLocaleString("en-US")} stores`;
    if (u === "DAYS") return `${v.toFixed(1)} days`;
    if (u === "TURNS" || u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatGrocMoney(v, ccy);
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    c.id,
    c.accountKey,
    safeText(c.period ?? "—"),
    safeText(c.label),
    safeText(fmtVal(c.expected, c.unit, c.currency)),
    safeText(fmtVal(c.actual, c.unit, c.currency)),
    c.status,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail Audit Workpaper", "", "", "", "", "", "", "", ""],
    ["Engine", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Standard", safeText(report.metrics.standardLabel)],
    ["Overall Status", report.overallStatus],
  ];
  if (engagement?.clientName) metaRows.push(["Client / Target", safeText(engagement.clientName)]);
  if (engagement?.preparedBy) metaRows.push(["Prepared By", safeText(engagement.preparedBy)]);
  if (engagement?.reviewer) metaRows.push(["Reviewer", safeText(engagement.reviewer)]);
  if (engagement?.engagementPeriod) metaRows.push(["Engagement Period", safeText(engagement.engagementPeriod)]);

  const firstCheckRow = metaRows.length + 6;
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + checkRows.length - 1);
  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Live Formula"],
    ["Pass Checks", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount }],
    ["AMBER Warnings", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount }],
    ["RED Fails", { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount }],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Rule Key", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...checkRows,
  ];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Stores",
      "Openings",
      "Closures",
      "Net Other Stores",
      "End Stores",
      "Grocery/Merch Sales",
      "Pharmacy Sales",
      "Fuel Sales",
      "Membership Fees",
      "Other Retail Rev",
      "Total Revenue",
      "Sales / Store",
      "Comp Sales %",
      "Comp Traffic %",
      "Comp Basket %",
      "Paid Members",
      "Membership ARPU",
      "Renewal Rate %",
      "Fuel Gallons",
      "Fuel Margin $/Gal",
      "Fuel Gross Profit",
      "Pharmacy Scripts",
      "Rev / Script",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "SG&A %",
      "EBIT",
      "EBIT Margin %",
      "Adj. EBITDA",
      "Inventory",
      "Inv Turnover",
      "DIO (Days)",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begStores),
      intCell(s.storeOpenings),
      intCell(s.storeClosures),
      intCell(s.storeNetOther),
      intCell(s.endStores),
      numCell(s.groceryMerchSales, s.groceryMerchSalesCcy ?? s.currency),
      numCell(s.pharmacySales, s.pharmacySalesCcy ?? s.currency),
      numCell(s.fuelSales, s.fuelSalesCcy ?? s.currency),
      numCell(s.membershipFeeRev, s.membershipFeeRevCcy ?? s.currency),
      numCell(s.otherRetailRev, s.otherRetailRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      numCell(s.salesPerStore, s.salesPerStoreCcy ?? s.currency),
      pctCell(s.compSalesPct),
      pctCell(s.compTrafficPct),
      pctCell(s.compBasketPct),
      intCell(s.paidMembers),
      numCell(s.membershipArpu, s.membershipArpuCcy ?? s.currency),
      pctCell(s.renewalRatePct),
      intCell(s.fuelGallons),
      decCell(s.fuelMarginPerGal),
      numCell(s.fuelGrossProfit, s.fuelGrossProfitCcy ?? s.currency),
      intCell(s.pharmacyScripts),
      numCell(s.revPerScript, s.revPerScriptCcy ?? s.currency),
      numCell(s.cogs, s.cogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      pctCell(s.sgaPct),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      numCell(s.inventory, s.inventoryCcy ?? s.currency),
      decCell(s.invTurnover),
      decCell(s.dioDays),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfMarginPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Groc_Audit", rows: auditRows },
    { name: "_Crossfoot_Groc_Sched", rows: schedRows },
  ]);
}

/**
 * v9.8.0: Export Institutional Automotive Dealerships, Mobility Retailers & Aftermarket Auto Parts Audit Workbook
 * (`_Crossfoot_AutoDlr_Audit` with live `=COUNTIF` formulas + 46-col `_Crossfoot_AutoDlr_Sched`).
 */
export function exportAutoDealershipAuditXlsx(report: AutoDlrAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: AutoDlrAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (unit === "STORES") return `${Math.round(v).toLocaleString("en-US")} stores`;
    if (unit === "UNITS") return `${Math.round(v).toLocaleString("en-US")} units`;
    if (unit === "DAYS") return `${v.toFixed(1)} days`;
    if (unit === "TURNS") return `${v.toFixed(2)}x`;
    if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
    return safeText(formatAutoDlrMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Automotive Dealerships & Aftermarket Auto Parts Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.metrics.latestPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Reporting Currency", safeText(report.currency)],
    ["Overall Status", safeText(report.overallStatus)],
  ];
  const headerRowNum = metaRows.length + 6;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = Math.max(firstDataRow, firstDataRow + report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["PASS Checks (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"PASS")`, value: report.passCount }],
    ["WARNING Watches (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"WARNING")`, value: report.warningCount }],
    ["FAIL Checks (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"FAIL")`, value: report.failCount }],
    ["Total Audited Checks (Live =COUNTA)", { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length }],
    [],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Stores",
      "Openings/Acq",
      "Closures/Divest",
      "End Stores",
      "New Units",
      "Used Units",
      "Total Retail Units",
      "New ASP",
      "Used ASP",
      "New Vehicle Rev",
      "Used Vehicle Rev",
      "Fixed Ops Rev",
      "F&I Rev",
      "Wholesale/Other Rev",
      "DIY Sales",
      "DIFM Sales",
      "Total Revenue",
      "Comp Sales %",
      "New Vehicle GP",
      "Used Vehicle GP",
      "Fixed Ops GP",
      "Fixed Ops GM %",
      "F&I GP",
      "New GPU",
      "Used GPU",
      "F&I PRU",
      "Total GPU",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "SG&A % GP",
      "Fixed Absorption %",
      "Floorplan Int",
      "EBIT",
      "EBIT Margin %",
      "Adj. EBITDA",
      "Inventory",
      "Inv Turnover",
      "FCF",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begStores),
      intCell(s.storeOpenings),
      intCell(s.storeClosures),
      intCell(s.endStores),
      intCell(s.newUnits),
      intCell(s.usedUnits),
      intCell(s.totalRetailUnits),
      numCell(s.newAsp, s.newAspCcy ?? s.currency),
      numCell(s.usedAsp, s.usedAspCcy ?? s.currency),
      numCell(s.newVehicleRev, s.newVehicleRevCcy ?? s.currency),
      numCell(s.usedVehicleRev, s.usedVehicleRevCcy ?? s.currency),
      numCell(s.fixedOpsRev, s.fixedOpsRevCcy ?? s.currency),
      numCell(s.fiRev, s.fiRevCcy ?? s.currency),
      numCell(s.wholesaleOtherRev, s.wholesaleOtherRevCcy ?? s.currency),
      numCell(s.diySales, s.diySalesCcy ?? s.currency),
      numCell(s.difmSales, s.difmSalesCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.compSalesPct),
      numCell(s.newVehicleGp, s.newVehicleGpCcy ?? s.currency),
      numCell(s.usedVehicleGp, s.usedVehicleGpCcy ?? s.currency),
      numCell(s.fixedOpsGp, s.fixedOpsGpCcy ?? s.currency),
      pctCell(s.fixedOpsGmPct),
      numCell(s.fiGp, s.fiGpCcy ?? s.currency),
      numCell(s.newGpu, s.newGpuCcy ?? s.currency),
      numCell(s.usedGpu, s.usedGpuCcy ?? s.currency),
      numCell(s.fiPru, s.fiPruCcy ?? s.currency),
      numCell(s.totalGpu, s.totalGpuCcy ?? s.currency),
      numCell(s.cogs, s.cogsCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      pctCell(s.sgaToGpPct),
      pctCell(s.fixedAbsorptionPct),
      numCell(s.floorplanInt, s.floorplanIntCcy ?? s.currency),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      numCell(s.inventory, s.inventoryCcy ?? s.currency),
      decCell(s.invTurnover),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_AutoDlr_Audit", rows: auditRows },
    { name: "_Crossfoot_AutoDlr_Sched", rows: schedRows },
  ]);
}

/**
 * v9.9.0: Export Institutional B2B Information Services, Credit Rating Agencies & Index Providers Audit Workbook
 * (`_Crossfoot_InfoSvc_Audit` with live `=COUNTIF` formulas + 46-col `_Crossfoot_InfoSvc_Sched`).
 */
export function exportInfoServicesRatingsAuditXlsx(report: InfoSvcAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: InfoSvcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (unit === "CLIENTS") return `${Math.round(v).toLocaleString("en-US")} clients`;
    if (unit === "BPS") return `${v.toFixed(2)} bps`;
    if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
    return safeText(formatInfoSvcMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional B2B Information Services, Credit Ratings & Index Providers Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.metrics.latestPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Reporting Currency", safeText(report.currency)],
    ["Overall Status", safeText(report.overallStatus)],
  ];
  const headerRowNum = metaRows.length + 6;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = Math.max(firstDataRow, firstDataRow + report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["PASS Checks (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"PASS")`, value: report.passCount }],
    ["WARNING Watches (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"WARNING")`, value: report.warningCount }],
    ["FAIL Checks (Live =COUNTIF)", { formula: `=COUNTIF(G${firstDataRow}:G${lastDataRow},"FAIL")`, value: report.failCount }],
    ["Total Audited Checks (Live =COUNTA)", { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length }],
    [],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...summaryRows,
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg ASV",
      "New ASV",
      "Churn ASV",
      "FX/M&A ASV",
      "End ASV",
      "Beg Clients",
      "Client Adds",
      "Client Churn",
      "End Clients",
      "Recurring Rev",
      "Transactional Rev",
      "Asset-Based Rev",
      "Other Rev",
      "Total Revenue",
      "Recurring Mix %",
      "Retention Rate %",
      "Rated Issuance Vol",
      "Issuance Yield (bps)",
      "Index-Linked AUM",
      "Index Fee (bps)",
      "ARPC",
      "Cost of Services",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "Tech/R&D Expense",
      "D&A Expense",
      "SBC Expense",
      "Other OpEx",
      "Operating Income",
      "EBIT Margin %",
      "Adj. EBITDA",
      "EBITDA Margin %",
      "Adj. Net Income",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "FCF Conversion %",
      "Total Debt",
      "Cash & Cash Equivalents",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      numCell(s.begAsv, s.begAsvCcy ?? s.currency),
      numCell(s.newAsv, s.currency),
      numCell(s.churnAsv, s.currency),
      numCell(s.otherAsv, s.currency),
      numCell(s.endAsv, s.endAsvCcy ?? s.currency),
      intCell(s.begClients),
      intCell(s.clientAdds),
      intCell(s.clientChurn),
      intCell(s.endClients),
      numCell(s.recurringRev, s.recurringRevCcy ?? s.currency),
      numCell(s.transactionalRev, s.transactionalRevCcy ?? s.currency),
      numCell(s.assetBasedRev, s.assetBasedRevCcy ?? s.currency),
      numCell(s.otherRev, s.otherRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.recurringMixPct),
      pctCell(s.retentionRatePct),
      numCell(s.issuanceVolume, s.issuanceVolumeCcy ?? s.currency),
      decCell(s.issuanceYieldBps),
      numCell(s.indexLinkedAum, s.indexLinkedAumCcy ?? s.currency),
      decCell(s.indexFeeBps),
      numCell(s.arpc, s.arpcCcy ?? s.currency),
      numCell(s.costOfServices, s.costOfServicesCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      numCell(s.techRdExpense, s.currency),
      numCell(s.daExpense, s.currency),
      numCell(s.sbcExpense, s.currency),
      numCell(s.otherOpex, s.currency),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.adjNetIncome, s.currency),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_InfoSvc_Audit", rows: auditRows },
    { name: "_Crossfoot_InfoSvc_Sched", rows: schedRows },
  ]);
}

/**
 * v10.0.0: Export Institutional Financial Exchanges, Derivatives Clearinghouses & Market Infrastructure Audit Workbook
 * (`_Crossfoot_Exch_Audit` with live `=COUNTIF` formulas + 48-col `_Crossfoot_Exch_Sched` incl. Cash & Clearing Safeguard Pool).
 */
export function exportExchangesMarketInfraAuditXlsx(report: ExchAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: ExchAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (unit === "CONTRACTS") return formatExchCount(v);
    if (unit === "DAYS") return `${Math.round(v)} days`;
    if (unit === "ISSUERS") return `${Math.round(v).toLocaleString("en-US")} issuers`;
    if (unit === "BPS") return `${v.toFixed(2)} bps`;
    if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
    return safeText(formatExchMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Financial Exchanges, Clearinghouses & Market Infrastructure Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "ADV (Contracts)",
      "Trading Days",
      "Total Contracts",
      "Rate per Contract (RPC)",
      "Notional Volume",
      "Capture Yield (bps)",
      "Clearing & Txn Fees",
      "Market Data Rev",
      "Listings Rev",
      "Market Tech Rev",
      "Other Rev",
      "Gross Revenue",
      "Transaction-Based Exp",
      "Net Revenue",
      "Non-Txn Mix %",
      "Beg Listed Cos",
      "New Listings",
      "Delistings",
      "End Listed Cos",
      "Beg Open Interest",
      "End Open Interest",
      "Comp & Benefits",
      "Tech & Comms",
      "D&A Expense",
      "SBC Expense",
      "Other OpEx",
      "Total OpEx",
      "Operating Income",
      "EBIT Margin %",
      "Adj. EBITDA",
      "EBITDA Margin %",
      "Adj. Net Income",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "FCF Conversion %",
      "Total Debt",
      "Cash & Cash Equivalents",
      "Net Debt",
      "Net Leverage (x)",
      "Clearing Margin Deposits",
      "Guaranty Fund",
      "Total Safeguard Pool",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.advContracts),
      intCell(s.tradingDays),
      intCell(s.totalContracts),
      decCell(s.rpc),
      numCell(s.notionalVolume, s.notionalVolumeCcy ?? s.currency),
      decCell(s.captureYieldBps),
      numCell(s.clearingTxnRev, s.clearingTxnRevCcy ?? s.currency),
      numCell(s.marketDataRev, s.marketDataRevCcy ?? s.currency),
      numCell(s.listingsRev, s.listingsRevCcy ?? s.currency),
      numCell(s.marketTechRev, s.marketTechRevCcy ?? s.currency),
      numCell(s.otherRev, s.otherRevCcy ?? s.currency),
      numCell(s.grossRevenue, s.grossRevenueCcy ?? s.currency),
      numCell(s.txnBasedExp, s.txnBasedExpCcy ?? s.currency),
      numCell(s.netRevenue, s.netRevenueCcy ?? s.currency),
      pctCell(s.nonTxnMixPct),
      intCell(s.begListedCos),
      intCell(s.newListings),
      intCell(s.delistings),
      intCell(s.endListedCos),
      intCell(s.begOpenInterest),
      intCell(s.endOpenInterest),
      numCell(s.compExpense, s.compExpenseCcy ?? s.currency),
      numCell(s.techCommExpense, s.techCommExpenseCcy ?? s.currency),
      numCell(s.daExpense, s.daExpenseCcy ?? s.currency),
      numCell(s.sbcExpense, s.sbcExpenseCcy ?? s.currency),
      numCell(s.otherOpex, s.otherOpexCcy ?? s.currency),
      numCell(s.totalOpex, s.totalOpexCcy ?? s.currency),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.adjNetIncome, s.adjNetIncomeCcy ?? s.currency),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
      numCell(s.clearingMarginDeposits, s.clearingMarginDepositsCcy ?? s.currency),
      numCell(s.guarantyFund, s.guarantyFundCcy ?? s.currency),
      numCell(s.totalSafeguardPool, s.totalSafeguardPoolCcy ?? s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Exch_Audit", rows: auditRows },
    { name: "_Crossfoot_Exch_Sched", rows: schedRows },
  ]);
}

/**
 * v10.1.0: Export Institutional MedTech, Robotic Surgery & Medical Devices Audit Workbook
 * (`_Crossfoot_MedTech_Audit` with live `=COUNTIF` formulas + 45-col `_Crossfoot_MedTech_Sched`).
 */
export function exportMedtechDevicesAuditXlsx(report: MedtechAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: MedtechAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return safeText(`${(v * 100).toFixed(2)}%`);
    if (unit === "SYSTEMS") return safeText(`${Math.round(v).toLocaleString("en-US")} systems`);
    if (unit === "PROCEDURES") return safeText(formatMedtechCount(v));
    if (unit === "DAYS") return safeText(`${v.toFixed(1)} days`);
    if (unit === "TURNS" || unit === "MULTIPLE") return safeText(`${v.toFixed(2)}x`);
    return safeText(formatMedtechMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional MedTech, Robotic Surgery & Medical Devices Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Installed Base",
      "Systems Placed",
      "Systems Retired",
      "End Installed Base",
      "System ASP",
      "Procedures",
      "Procs / System",
      "Rev / Procedure",
      "Capital Systems Rev",
      "Consumables Rev",
      "Service Rev",
      "Other Rev",
      "Total Revenue",
      "Recurring Mix %",
      "Cost of Sales",
      "Gross Profit",
      "Gross Margin %",
      "R&D Expense",
      "R&D % Rev",
      "SG&A Expense",
      "SG&A % Rev",
      "D&A Expense",
      "SBC Expense",
      "Other OpEx",
      "Operating Income",
      "EBIT Margin %",
      "Adj. EBITDA",
      "EBITDA Margin %",
      "Adj. Net Income",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "FCF Conversion %",
      "Inventory",
      "Inventory Turns",
      "DIO (days)",
      "Total Debt",
      "Cash & Cash Equivalents",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      intCell(s.begInstalledBase),
      intCell(s.systemsPlaced),
      intCell(s.systemsRetired),
      intCell(s.endInstalledBase),
      numCell(s.systemAsp, s.systemAspCcy ?? s.currency),
      intCell(s.procedures),
      decCell(s.procsPerSystem),
      numCell(s.revPerProcedure, s.revPerProcedureCcy ?? s.currency),
      numCell(s.capitalSystemsRev, s.capitalSystemsRevCcy ?? s.currency),
      numCell(s.consumablesRev, s.consumablesRevCcy ?? s.currency),
      numCell(s.serviceRev, s.serviceRevCcy ?? s.currency),
      numCell(s.otherRev, s.otherRevCcy ?? s.currency),
      numCell(s.totalRevenue, s.totalRevenueCcy ?? s.currency),
      pctCell(s.recurringMixPct),
      numCell(s.costOfSales, s.costOfSalesCcy ?? s.currency),
      numCell(s.grossProfit, s.grossProfitCcy ?? s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.rdExpenseCcy ?? s.currency),
      pctCell(s.rdPctRev),
      numCell(s.sgaExpense, s.sgaExpenseCcy ?? s.currency),
      pctCell(s.sgaPctRev),
      numCell(s.daExpense, s.daExpenseCcy ?? s.currency),
      numCell(s.sbcExpense, s.sbcExpenseCcy ?? s.currency),
      numCell(s.otherOpex, s.otherOpexCcy ?? s.currency),
      numCell(s.ebit, s.ebitCcy ?? s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.adjEbitdaCcy ?? s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.adjNetIncome, s.adjNetIncomeCcy ?? s.currency),
      numCell(s.ocf, s.ocfCcy ?? s.currency),
      numCell(s.capex, s.capexCcy ?? s.currency),
      numCell(s.fcf, s.fcfCcy ?? s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfConversionPct),
      numCell(s.inventory, s.inventoryCcy ?? s.currency),
      decCell(s.inventoryTurns),
      decCell(s.dioDays),
      numCell(s.totalDebt, s.totalDebtCcy ?? s.currency),
      numCell(s.cashEquiv, s.cashEquivCcy ?? s.currency),
      numCell(s.netDebt, s.netDebtCcy ?? s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_MedTech_Audit", rows: auditRows },
    { name: "_Crossfoot_MedTech_Sched", rows: schedRows },
  ]);
}

/**
 * v10.2.0: Export Institutional Engineering, EPC Infrastructure & Materials Aggregates Audit Workbook
 * (`_Crossfoot_EPC_Audit` with live `=COUNTIF` formulas + 46-col `_Crossfoot_EPC_Sched`).
 */
export function exportEpcConstructionAggregatesAuditXlsx(report: EpcAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: EpcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return safeText(`${(v * 100).toFixed(2)}%`);
    if (unit === "TONS") return safeText(formatEpcTons(v));
    if (unit === "YEARS") return safeText(`${v.toFixed(2)} yrs`);
    if (unit === "MONTHS") return safeText(`${v.toFixed(1)} mos`);
    if (unit === "MULTIPLE") return safeText(`${v.toFixed(2)}x`);
    return safeText(formatEpcMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Engineering, EPC Infrastructure & Materials Aggregates Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Beg Backlog",
      "New Awards",
      "Backlog Adj/FX",
      "End Backlog",
      "Book-to-Bill",
      "Backlog Cov (Yrs)",
      "Aggregates Tons",
      "Aggregates ASP",
      "Materials Rev",
      "Asphalt/ReadyMix Rev",
      "Cash Gross Profit",
      "Cash GP / Ton",
      "Fixed-Price Rev",
      "Cost-Plus Rev",
      "Other Rev",
      "Total Revenue",
      "Fixed-Price Mix %",
      "Cost of Sales",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "SG&A % Rev",
      "DD&A Expense",
      "SBC Expense",
      "Other OpEx",
      "Operating Income (EBIT)",
      "EBIT Margin %",
      "Adjusted EBITDA",
      "Adj. EBITDA Margin %",
      "Adj. Net Income",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "FCF Conversion %",
      "Unbilled CIE",
      "Overbilled BIE",
      "Net CIE - BIE",
      "Total Debt",
      "Cash & Equiv",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      numCell(s.begBacklog, s.currency),
      numCell(s.newAwards, s.currency),
      numCell(s.backlogAdjustments, s.currency),
      numCell(s.endBacklog, s.currency),
      decCell(s.bookToBillX),
      decCell(s.backlogCoverageYears),
      intCell(s.aggregatesShipmentsTons),
      numCell(s.aggregatesAspPerTon, s.currency),
      numCell(s.aggregatesMaterialsRev, s.currency),
      numCell(s.asphaltReadyMixRev, s.currency),
      numCell(s.cashGrossProfit, s.currency),
      numCell(s.cashGpPerTon, s.currency),
      numCell(s.fixedPriceRev, s.currency),
      numCell(s.costPlusRev, s.currency),
      numCell(s.otherRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.fixedPriceMixPct),
      numCell(s.costOfSales, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.currency),
      pctCell(s.sgaPctRev),
      numCell(s.daExpense, s.currency),
      numCell(s.sbcExpense, s.currency),
      numCell(s.otherOpex, s.currency),
      numCell(s.ebit, s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.adjNetIncome, s.currency),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfConversionPct),
      numCell(s.unbilledCie, s.currency),
      numCell(s.overbilledBie, s.currency),
      numCell(s.netCieBie, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashEquiv, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_EPC_Audit", rows: auditRows },
    { name: "_Crossfoot_EPC_Sched", rows: schedRows },
  ]);
}

/**
 * v10.3.0: Export Institutional P&C Insurance Brokers, Reinsurance Brokers & MGAs Audit Workbook
 * (`_Crossfoot_Broker_Audit` with live `=COUNTIF` formulas + 47-col `_Crossfoot_Broker_Sched`).
 */
export function exportInsuranceBrokersMgaAuditXlsx(report: BrokerAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: BrokerAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return safeText(`${(v * 100).toFixed(2)}%`);
    if (unit === "PRODUCERS") return safeText(`${Math.round(v).toLocaleString("en-US")} producers`);
    if (unit === "MULTIPLE") return safeText(`${v.toFixed(2)}x`);
    return safeText(formatBrokerMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional P&C Insurance Brokers, Reinsurance Brokers & MGAs Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Placed Premium",
      "Commission Rate %",
      "Core Comm & Fees",
      "Contingent Comm",
      "Contingent Mix %",
      "Fiduciary Inv Income",
      "Consulting/Advisory Rev",
      "Other Rev",
      "Total Revenue",
      "Total Growth %",
      "Organic Growth %",
      "M&A Growth %",
      "FX Growth %",
      "Client Retention %",
      "Beg Producers",
      "Producers Hired",
      "Producers Departed",
      "End Producers",
      "Rev / Producer",
      "Comp & Benefits",
      "Comp Ratio %",
      "Other OpEx",
      "Other OpEx Ratio %",
      "D&A Expense",
      "Earnout Change",
      "SBC Expense",
      "Operating Income (EBIT)",
      "EBIT Margin %",
      "Adjusted EBITDAC",
      "Adj. EBITDAC Margin %",
      "Adj. Net Income",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Margin %",
      "FCF Conversion %",
      "Fiduciary Assets",
      "Fiduciary Liabilities",
      "Fiduciary Yield %",
      "Total Debt",
      "Corporate Cash",
      "Corporate Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      numCell(s.placedPremium, s.currency),
      pctCell(s.commissionRatePct),
      numCell(s.coreCommissionsFees, s.currency),
      numCell(s.contingentCommissions, s.currency),
      pctCell(s.contingentMixPct),
      numCell(s.fiduciaryInvIncome, s.currency),
      numCell(s.consultingAdvisoryRev, s.currency),
      numCell(s.otherRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.totalRevGrowthPct),
      pctCell(s.organicGrowthPct),
      pctCell(s.maGrowthPct),
      pctCell(s.fxGrowthPct),
      pctCell(s.clientRetentionPct),
      intCell(s.begProducers),
      intCell(s.producersHired),
      intCell(s.producersDeparted),
      intCell(s.endProducers),
      numCell(s.revPerProducer, s.currency),
      numCell(s.compBenefits, s.currency),
      pctCell(s.compRatioPct),
      numCell(s.otherOpex, s.currency),
      pctCell(s.otherOpexRatioPct),
      numCell(s.daExpense, s.currency),
      numCell(s.earnoutChange, s.currency),
      numCell(s.sbcExpense, s.currency),
      numCell(s.ebit, s.currency),
      pctCell(s.ebitMarginPct),
      numCell(s.adjEbitdac, s.currency),
      pctCell(s.adjEbitdacMarginPct),
      numCell(s.adjNetIncome, s.currency),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfConversionPct),
      numCell(s.fiduciaryAssets, s.currency),
      numCell(s.fiduciaryLiabilities, s.currency),
      pctCell(s.fiduciaryYieldPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.corporateCash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Broker_Audit", rows: auditRows },
    { name: "_Crossfoot_Broker_Sched", rows: schedRows },
  ]);
}

/**
 * v10.4.0: Export Institutional Regulated Transport Infrastructure, Toll Roads, Airports & Container Ports Audit Workbook
 * (`_Crossfoot_Infra_Audit` with live `=COUNTIF` formulas + 46-col `_Crossfoot_Infra_Sched`).
 */
export function exportTransportInfraConcessionsAuditXlsx(report: InfraAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const rateSym = (ccy: string): string => {
    switch (ccy.toUpperCase()) {
      case "EUR": return "€";
      case "GBP": return "£";
      case "JPY": return "¥";
      case "CHF": return "CHF ";
      case "AUD": return "A$";
      case "NZD": return "NZ$";
      case "CAD": return "C$";
      case "MXN": return "MX$";
      case "BRL": return "R$";
      case "INR": return "₹";
      case "SGD": return "S$";
      case "HKD": return "HK$";
      case "CNY": return "CN¥";
      default: return "$";
    }
  };
  const fmtVal = (v: number | string, unit: InfraAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return safeText(`${(v * 100).toFixed(2)}%`);
    if (unit === "VOLUME") {
      const abs = Math.abs(v);
      if (abs >= 1e6) return safeText(`${(v / 1e6).toFixed(2)}M`);
      if (abs >= 1e3) return safeText(`${(v / 1e3).toFixed(1)}K`);
      return safeText(`${Math.round(v).toLocaleString("en-US")}`);
    }
    if (unit === "MULTIPLE") return safeText(`${v.toFixed(2)}x`);
    if (unit === "YEARS") return safeText(`${v.toFixed(1)} yrs`);
    if (unit === "RATE") return safeText(`${rateSym(ccy)}${v.toFixed(2)}`);
    return safeText(formatInfraMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Transport Infrastructure, Toll Roads, Airports & Ports Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Sub-Sector",
      "Passengers (PAX)",
      "Aero Rev / PAX",
      "Aero Revenue",
      "Commercial / PAX",
      "Commercial Revenue",
      "Non-Aero Share %",
      "Toll Traffic",
      "Avg Toll Rate",
      "Toll Revenue",
      "Port TEUs",
      "Port Rev / TEU",
      "Port Revenue",
      "Other Concession Rev",
      "IFRIC 12 Const Rev",
      "IFRIC 12 Const Cost",
      "IFRIC 12 Const Margin",
      "Total Revenue",
      "OpEx (excl. D&A)",
      "OpEx Ratio %",
      "Concession Fees",
      "Concession Fee %",
      "Concession EBITDA",
      "EBITDA Margin %",
      "Concession D&A",
      "Operating Income (EBIT)",
      "Maintenance CapEx",
      "Expansion CapEx",
      "Total CapEx",
      "OCF",
      "FCF / FCAD",
      "Distributions Paid",
      "Dist Coverage (x)",
      "CFADS",
      "Cash Taxes",
      "Debt Service",
      "Project DSCR (x)",
      "Total Debt",
      "Unrestricted Cash",
      "Net Debt",
      "Net Leverage (x)",
      "Rem. Concession Life (yrs)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      safeText(s.subSector),
      intCell(s.passengersPax),
      decCell(s.aeroRevPerPax),
      numCell(s.aeroRevenue, s.currency),
      decCell(s.commercialRevPerPax),
      numCell(s.commercialRevenue, s.currency),
      pctCell(s.nonAeroSharePct),
      intCell(s.tollTraffic),
      decCell(s.avgTollRate),
      numCell(s.tollRevenue, s.currency),
      intCell(s.portTeus),
      decCell(s.portRevPerTeu),
      numCell(s.portRevenue, s.currency),
      numCell(s.otherConcessionRev, s.currency),
      numCell(s.ifric12ConstructionRev, s.currency),
      numCell(s.ifric12ConstructionCost, s.currency),
      numCell(s.ifric12ConstructionMargin, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.opexExclDa, s.currency),
      pctCell(s.opexRatioPct),
      numCell(s.concessionFees, s.currency),
      pctCell(s.concessionFeeRatePct),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      numCell(s.daAmortization, s.currency),
      numCell(s.ebit, s.currency),
      numCell(s.maintenanceCapex, s.currency),
      numCell(s.expansionCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      numCell(s.ocf, s.currency),
      numCell(s.fcfFcad, s.currency),
      numCell(s.distributionsPaid, s.currency),
      decCell(s.distCoverageX),
      numCell(s.cfads, s.currency),
      numCell(s.cashTaxes, s.currency),
      numCell(s.debtService, s.currency),
      decCell(s.dscrX),
      numCell(s.totalDebt, s.currency),
      numCell(s.unrestrictedCash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netLeverageX),
      decCell(s.concessionLifeYrs),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Infra_Audit", rows: auditRows },
    { name: "_Crossfoot_Infra_Sched", rows: schedRows },
  ]);
}

/**
 * v10.5.0: Export Institutional Metals, Mining, Gold/Copper & Precious-Metal Royalty/Streaming Audit Workbook
 * (`_Crossfoot_Mining_Audit` with live `=COUNTIF` formulas + 46-col `_Crossfoot_Mining_Sched`).
 */
export function exportMiningMetalsRoyaltiesAuditXlsx(report: MiningAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string, unit: MiningAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return safeText(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PERCENT") return safeText(`${(v * 100).toFixed(2)}%`);
    if (unit === "VOLUME") {
      const abs = Math.abs(v);
      if (abs >= 1e6) return safeText(`${(v / 1e6).toFixed(2)}M`);
      if (abs >= 1e3) return safeText(`${(v / 1e3).toFixed(1)}K`);
      return safeText(`${Math.round(v).toLocaleString("en-US")}`);
    }
    if (unit === "MULTIPLE") return safeText(`${v.toFixed(2)}x`);
    if (unit === "YEARS") return safeText(`${v.toFixed(1)} yrs`);
    if (unit === "UNIT_COST") return safeText(`${formatMiningCurrencySymbol(ccy)}${v.toFixed(2)}`);
    return safeText(formatMiningMoney(v, ccy));
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Metals, Mining, Gold/Copper & Royalty/Streaming Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A15:A${14 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G15:G${14 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.label),
      fmtVal(c.expected, c.unit, c.currency),
      fmtVal(c.actual, c.unit, c.currency),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Months",
      "Sub-Sector",
      "Ore Milled (t)",
      "Waste Mined (t)",
      "Strip Ratio (x)",
      "Head Grade (g/t)",
      "Head Grade (%)",
      "Recovery %",
      "Payable Gold (oz)",
      "Realized Gold (/oz)",
      "Payable Copper (lbs)",
      "Realized Copper (/lb)",
      "Gross Metal Rev",
      "TC/RC Deductions",
      "Net Revenue",
      "GEOs Sold",
      "Stream Cost (/oz)",
      "Stream % Spot",
      "Cash Cost (/oz)",
      "Sust. CapEx (/oz)",
      "G&A & Expl (/oz)",
      "WGC AISC (/oz)",
      "AISC Margin (/oz)",
      "Cu Cash Cost (/lb)",
      "Operating Costs",
      "EBITDA",
      "EBITDA Margin %",
      "DD&A Expense",
      "Operating Income (EBIT)",
      "Sustaining CapEx",
      "Growth CapEx",
      "Total CapEx",
      "OCF",
      "FCF",
      "Total Debt",
      "Cash & Equiv",
      "Net Debt",
      "Net Leverage (x)",
      "Beg P&P Reserves (oz)",
      "Reserve Additions (oz)",
      "Reserve Depletion (oz)",
      "End P&P Reserves (oz)",
      "Reserve Life (yrs)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      s.monthsInPeriod > 0 ? intCell(s.monthsInPeriod) : "—",
      safeText(s.subSector),
      intCell(s.oreMilledTonnes),
      intCell(s.wasteMinedTonnes),
      decCell(s.stripRatioX),
      decCell(s.headGradeGpt),
      pctCell(s.headGradePct),
      pctCell(s.recoveryRatePct),
      intCell(s.payableGoldOz),
      decCell(s.realizedGoldPricePerOz),
      intCell(s.payableCopperLbs),
      decCell(s.realizedCopperPricePerLb),
      numCell(s.grossMetalRevenue, s.currency),
      numCell(s.tcRcDeductions, s.currency),
      numCell(s.netRevenue, s.currency),
      intCell(s.geosSold),
      decCell(s.streamDeliveryCostPerOz),
      pctCell(s.streamDeliveryPctSpot),
      decCell(s.cashCostPerOz),
      decCell(s.sustainingCapexPerOz),
      decCell(s.gaExplPerOz),
      decCell(s.aiscPerOz),
      decCell(s.aiscMarginPerOz),
      decCell(s.cashCostPerLbCu),
      numCell(s.operatingCosts, s.currency),
      numCell(s.ebitda, s.currency),
      pctCell(s.ebitdaMarginPct),
      numCell(s.ddaExpense, s.currency),
      numCell(s.ebit, s.currency),
      numCell(s.sustainingCapex, s.currency),
      numCell(s.growthCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      numCell(s.ocf, s.currency),
      numCell(s.fcf, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashEquiv, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netLeverageX),
      intCell(s.begReservesOz),
      intCell(s.reserveAdditionsOz),
      intCell(s.reserveDepletionOz),
      intCell(s.endReservesOz),
      decCell(s.reserveLifeYears),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Mining_Audit", rows: auditRows },
    { name: "_Crossfoot_Mining_Sched", rows: schedRows },
  ]);
}

/**
 * v10.6.0: Export Institutional Industrial, Building Products, HVAC, Electronics & Foodservice Specialty Distribution Audit Workbook
 * (`_Crossfoot_Dist_Audit` with live `=COUNTIF` formulas + 48-col `_Crossfoot_Dist_Sched` — RT96-10 hardened!).
 */
export function exportSpecialtyDistributionAuditXlsx(report: DistributionAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  // RT96-10: Use explicit check.unit & check.currency, and avoid prepending literal "'" onto trusted negative formatted values!
  const fmtCheckVal = (
    v: number | undefined,
    unit: DistributionAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "pct") return `${v.toFixed(2)}%`;
    if (unit === "days") return `${v.toFixed(1)} days`;
    if (unit === "x") return `${v.toFixed(2)}x`;
    if (unit === "count") return Math.round(v).toLocaleString("en-US");
    if (unit === "text") return safeText(v);
    return formatDistributionMoney(v, ccy);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Specialty & Wholesale Distribution Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatDistributionSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.metrics.latestPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.title),
      fmtCheckVal(c.expectedValue, c.unit, c.currency || report.metrics.currency || "USD"),
      fmtCheckVal(c.actualValue, c.unit, c.currency || report.metrics.currency || "USD"),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "Net Sales",
      "Selling Days",
      "Avg Daily Sales",
      "Private Label Sales",
      "Private Label Mix %",
      "Digital/eComm Sales",
      "Digital Mix %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "OpEx / SG&A",
      "OpEx % Sales",
      "EBIT",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Beg Branches",
      "Opened / Acq Branches",
      "Closed Branches",
      "End Branches",
      "Sales / Branch",
      "Accounts Receivable",
      "Inventory",
      "Accounts Payable",
      "Net Working Capital",
      "NWC % Sales",
      "DSO (days)",
      "DIO (days)",
      "DPO (days)",
      "CCC (days)",
      "Inventory Turns (x)",
      "NOPAT",
      "Invested Capital",
      "ROIC / RONA %",
      "OCF",
      "CapEx",
      "FCF",
      "FCF Conversion %",
      "Total Debt",
      "Cash & Equiv",
      "Net Debt",
      "Net Leverage (x)",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      numCell(s.netSales, s.currency),
      intCell(s.sellingDays),
      numCell(s.averageDailySales, s.currency),
      numCell(s.privateLabelSales, s.currency),
      pctCell(s.privateLabelMixPct),
      numCell(s.ecommerceSales, s.currency),
      pctCell(s.ecommerceMixPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.opex, s.currency),
      pctCell(s.opexPctSales),
      numCell(s.ebit, s.currency),
      numCell(s.da, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      intCell(s.begBranches),
      intCell(s.openedBranches),
      intCell(s.closedBranches),
      intCell(s.endBranches),
      numCell(s.salesPerBranch, s.currency),
      numCell(s.accountsReceivable, s.currency),
      numCell(s.inventory, s.currency),
      numCell(s.accountsPayable, s.currency),
      numCell(s.netWorkingCapital, s.currency),
      pctCell(s.nwcPctSales),
      decCell(s.dsoDays),
      decCell(s.dioDays),
      decCell(s.dpoDays),
      decCell(s.cccDays),
      decCell(s.inventoryTurnoverX),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.roicPct),
      numCell(s.ocf, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netLeverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Dist_Audit", rows: auditRows },
    { name: "_Crossfoot_Dist_Sched", rows: schedRows },
  ]);
}

/**
 * v10.7.0 (HISTORIC 1,200 CANONICAL FUNCTIONS · 85-PILLAR DEAL-ROOM!): Export Institutional Life Insurance, Annuities & Reinsurance Audit Workbook
 * (`_Crossfoot_Life_Audit` with live `=COUNTIF` formulas + 55-col `_Crossfoot_Life_Sched` — RT97-01 & RT97-20 hardened!).
 */
export function exportLifeAnnuityReinsuranceAuditXlsx(report: LifeAnnuityAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const fmtCheckVal = (
    v: number | undefined,
    unit: LifeAnnuityAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "pct") return `${v.toFixed(2)}%`;
    if (unit === "bps") return `${Math.round(v)} bps`;
    if (unit === "per_share") return `${formatLifeAnnuityCurrencySymbol(ccy)}${v.toFixed(2)}/sh`;
    if (unit === "count") return Math.round(v).toLocaleString("en-US");
    if (unit === "text") return safeText(v);
    return formatLifeAnnuityMoney(v, ccy);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Life Insurance, Annuities & Reinsurance Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatLifeAnnuitySubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.metrics.latestPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheet),
      safeText(c.period),
      safeText(c.title),
      fmtCheckVal(c.expectedValue, c.unit, c.currency || report.metrics.currency || "USD"),
      fmtCheckVal(c.actualValue, c.unit, c.currency || report.metrics.currency || "USD"),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "Net Premiums",
      "Policy Fees",
      "Net Inv Income",
      "Other Revenue",
      "Total Revenue",
      "Policyholder Benefits",
      "Benefit Ratio %",
      "Operating Expenses",
      "DAC Amortization",
      "Income Tax Expense",
      "Expense Ratio %",
      "SRE",
      "FRE",
      "Underwriting Earnings",
      "Adj. Operating Income",
      "Invested Assets",
      "Net Inv Yield %",
      "Cost of Funds %",
      "Net Inv Spread %",
      "Beg AUM",
      "Deposits / Sales",
      "Surrenders",
      "AUM Benefit Outflows",
      "Market / Inv Return",
      "End AUM",
      "Surrender Rate %",
      "Beg DAC",
      "DAC Deferrals",
      "End DAC",
      "Beg CSM",
      "New Biz CSM",
      "CSM Interest Accretion",
      "CSM Release",
      "CSM Unlocking",
      "End CSM",
      "Adj. Equity ex-AOCI",
      "Adj. Op ROE %",
      "Diluted Shares",
      "BVPS ex-AOCI",
      "TAC",
      "CAL",
      "ACL",
      "NAIC RBC %",
      "Eligible Own Funds",
      "SCR",
      "Solvency II %",
      "HoldCo FCF",
      "FCF Conversion %",
      "Total Debt",
      "Fin Leverage %",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheet),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      numCell(s.netPremiums, s.currency),
      numCell(s.policyFees, s.currency),
      numCell(s.netInvestmentIncome, s.currency),
      numCell(s.otherRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.policyholderBenefits, s.currency),
      pctCell(s.benefitRatioPct),
      numCell(s.operatingExpenses, s.currency),
      numCell(s.dacAmortization, s.currency),
      numCell(s.incomeTaxExpense, s.currency),
      pctCell(s.expenseRatioPct),
      numCell(s.spreadRelatedEarnings, s.currency),
      numCell(s.feeRelatedEarnings, s.currency),
      numCell(s.underwritingEarnings, s.currency),
      numCell(s.adjOperatingIncome, s.currency),
      numCell(s.investedAssets, s.currency),
      pctCell(s.netInvestmentYieldPct),
      pctCell(s.costOfFundsPct),
      pctCell(s.netInvestmentSpreadPct),
      numCell(s.begAum, s.currency),
      numCell(s.depositsSales, s.currency),
      numCell(s.surrendersWithdrawals, s.currency),
      numCell(s.aumBenefitsOutflows, s.currency),
      numCell(s.marketInvReturn, s.currency),
      numCell(s.endAum, s.currency),
      pctCell(s.surrenderRatePct),
      numCell(s.begDac, s.currency),
      numCell(s.dacDeferrals, s.currency),
      numCell(s.endDac, s.currency),
      numCell(s.begCsm, s.currency),
      numCell(s.newBusinessCsm, s.currency),
      numCell(s.csmInterestAccretion, s.currency),
      numCell(s.csmRelease, s.currency),
      numCell(s.csmExperienceUnlocking, s.currency),
      numCell(s.endCsm, s.currency),
      numCell(s.adjEquityExAoci, s.currency),
      pctCell(s.adjOperatingRoePct),
      intCell(s.dilutedShares),
      decCell(s.bvpsExAoci),
      numCell(s.totalAdjustedCapital, s.currency),
      numCell(s.companyActionLevel, s.currency),
      numCell(s.authorizedControlLevel, s.currency),
      pctCell(s.naicRbcRatioPct),
      numCell(s.eligibleOwnFunds, s.currency),
      numCell(s.solvencyCapitalReq, s.currency),
      pctCell(s.solvencyIiRatioPct),
      numCell(s.holdcoFcf, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.currency),
      pctCell(s.financialLeveragePct),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Life_Audit", rows: auditRows },
    { name: "_Crossfoot_Life_Sched", rows: schedRows },
  ]);
}

/**
 * v10.8.0 (1,210 CANONICAL FUNCTIONS · 86-PILLAR DEAL-ROOM!): Export Institutional Timberland, Forestry, Lumber & Wood Products REITs Audit Workbook
 * (`_Crossfoot_Timber_Audit` with live `=COUNTIF` formulas + 58-col `_Crossfoot_Timber_Sched` — RT98-16 & RT98-17 hardened!).
 */
export function exportTimberForestryLumberAuditXlsx(report: TimberForestryAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const fmtCheckVal = (
    v: number | undefined,
    unit: TimberForestryAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "YIELD") return `${v.toFixed(2)}/ac`;
    if (unit === "ACRES") return formatTimberAcres(v);
    if (unit === "TONS" || unit === "MBF" || unit === "SHARES") return Math.round(v).toLocaleString("en-US");
    if (unit === "PER_UNIT") return `${formatTimberCurrencySymbol(ccy)}${v.toFixed(2)}`;
    return formatTimberMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Timberland, Forestry & Wood Products Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatTimberSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Timberlands Rev",
      "Wood Products Rev",
      "Real Estate / ENE Rev",
      "Other Rev",
      "Total Revenue",
      "Sawlog Vol",
      "Chip-n-Saw Vol",
      "Pulpwood Vol",
      "Total Harvest Vol",
      "Sawlog Mix %",
      "Stumpage Realization",
      "Wood Shipments",
      "Wood Production",
      "Mill Capacity",
      "Mill Realization",
      "Mill Util %",
      "Log & Fiber Cost",
      "Log & Fiber Cost %",
      "COGS",
      "Timber Depletion",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income",
      "D&A",
      "RE Non-Cash Basis",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Beg Acres",
      "Acres Acquired",
      "Acres Sold",
      "End Acres",
      "Harvest Yield / Acre",
      "Beg Standing Timber",
      "Bio Growth",
      "Standing Depletion",
      "Standing Land Sales",
      "End Standing Timber",
      "CFO",
      "CapEx",
      "RE Proceeds Adj",
      "FAD",
      "Cash Dividends",
      "FAD Payout %",
      "Diluted Shares",
      "FAD / Share",
      "Timberland Value",
      "NAV / Acre",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Debt / EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.timberlandsRevenue, s.currency),
      numCell(s.woodProductsRevenue, s.currency),
      numCell(s.realEstateEneRevenue, s.currency),
      numCell(s.otherRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      intCell(s.sawlogVolume),
      intCell(s.chipNSawVolume),
      intCell(s.pulpwoodVolume),
      intCell(s.totalHarvestVolume),
      pctCell(s.sawlogMixPct),
      decCell(s.stumpageRealization),
      intCell(s.woodShipments),
      intCell(s.woodProduction),
      intCell(s.millCapacity),
      decCell(s.millRealization),
      pctCell(s.millUtilizationPct),
      numCell(s.logFiberCost, s.currency),
      pctCell(s.logFiberCostPct),
      numCell(s.costOfProductsSold, s.currency),
      numCell(s.timberDepletion, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.realEstateNonCashBasis, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      intCell(s.begAcres),
      intCell(s.acresAcquired),
      intCell(s.acresSold),
      intCell(s.endAcres),
      decCell(s.harvestYieldPerAcre),
      intCell(s.begStandingTimber),
      intCell(s.biologicalGrowth),
      intCell(s.standingHarvestDepletion),
      intCell(s.standingLandSales),
      intCell(s.endStandingTimber),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.realEstateProceedsAdj, s.currency),
      numCell(s.fad, s.currency),
      numCell(s.cashDividends, s.currency),
      pctCell(s.fadPayoutPct),
      intCell(s.dilutedShares),
      decCell(s.fadPerShare),
      numCell(s.timberlandAssetValue, s.currency),
      decCell(s.navPerAcre),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Timber_Audit", rows: auditRows },
    { name: "_Crossfoot_Timber_Sched", rows: schedRows },
  ]);
}

/**
 * v10.9.0 (1,220 CANONICAL FUNCTIONS · 87-PILLAR DEAL-ROOM!): Export Institutional Oilfield Services, Offshore Drilling & Energy Equipment Audit Workbook
 * (`_Crossfoot_OFS_Audit` with live `=COUNTIF` formulas + 58-col `_Crossfoot_OFS_Sched`).
 */
export function exportOilfieldServicesDrillingAuditXlsx(report: OfsDrillingAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const fmtCheckVal = (
    v: number | undefined,
    unit: OfsDrillingAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "DAYS") return `${Math.round(v).toLocaleString("en-US")} d`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    if (unit === "PER_UNIT") return `${formatOfsCurrencySymbol(ccy)}${v.toFixed(2)}`;
    return formatOfsMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Oilfield Services, Offshore Drilling & Energy Equipment Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatOfsSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Drilling / Well Rev",
      "Completion / Prod Rev",
      "Subsea / Equip Rev",
      "Digital / Other Rev",
      "North America Rev",
      "International Rev",
      "International Mix %",
      "Total Revenue",
      "Active Rig Days",
      "Available Rig Days",
      "Avg Dayrate",
      "Contract Drilling Rev",
      "Rig Utilization %",
      "Max Contracted Rev",
      "Rev Efficiency %",
      "Active Frac Fleets",
      "Rev / Frac Fleet",
      "Frac Stages",
      "Price / Stage",
      "Beg Rigs",
      "Rigs Added",
      "Rigs Retired",
      "End Rigs",
      "Cost of Services",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income",
      "Operating Margin %",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Beg Backlog",
      "Inbound Orders",
      "Backlog Rev Rec",
      "Backlog FX / Adj",
      "End Backlog",
      "Book-to-Bill",
      "Backlog Coverage (Yrs)",
      "CFO",
      "CapEx",
      "Free Cash Flow",
      "FCF Conversion %",
      "CapEx Intensity %",
      "NOPAT",
      "Stockholders Equity",
      "Invested Capital",
      "ROCE %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Debt / EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.drillingWellRevenue, s.currency),
      numCell(s.completionProdRevenue, s.currency),
      numCell(s.subseaEquipmentRevenue, s.currency),
      numCell(s.digitalOtherRevenue, s.currency),
      numCell(s.northAmericaRevenue, s.currency),
      numCell(s.internationalRevenue, s.currency),
      pctCell(s.internationalMixPct),
      numCell(s.totalRevenue, s.currency),
      intCell(s.activeRigDays),
      intCell(s.availableRigDays),
      decCell(s.avgDayrate),
      numCell(s.contractDrillingRevenue, s.currency),
      pctCell(s.rigUtilizationPct),
      numCell(s.maxContractedRevenue, s.currency),
      pctCell(s.revenueEfficiencyPct),
      decCell(s.activeFracFleets),
      numCell(s.revPerFracFleet, s.currency),
      intCell(s.fracStages),
      decCell(s.pricePerStage),
      intCell(s.begRigs),
      intCell(s.rigsAdded),
      intCell(s.rigsRetired),
      intCell(s.endRigs),
      numCell(s.costOfServices, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.begBacklog, s.currency),
      numCell(s.inboundOrders, s.currency),
      numCell(s.backlogRevRecognized, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      decCell(s.bookToBill),
      decCell(s.backlogCoverageYears),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      pctCell(s.capexIntensityPct),
      numCell(s.nopat, s.currency),
      numCell(s.stockholdersEquity, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.rocePct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_OFS_Audit", rows: auditRows },
    { name: "_Crossfoot_OFS_Sched", rows: schedRows },
  ]);
}

/**
 * v11.0.0 (MEGA MILESTONE · 1,230 CANONICAL FUNCTIONS · 88-PILLAR DEAL-ROOM!): Export Institutional Self-Storage, Cold-Storage & Specialty Infra REITs Audit Workbook
 * (`_Crossfoot_Storage_Audit` with live `=COUNTIF` formulas + 66-col `_Crossfoot_Storage_Sched` w/ dynamic currency/area headers & complete balance-sheet/NAV/coverage tie-out fields!).
 */
export function exportSelfStorageColdStorageAuditXlsx(report: StorageReitAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const areaUnit = report.metrics.areaUnit ?? "sf";
  const fmtCheckVal = (
    v: number | undefined,
    unit: StorageReitAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "SQFT") return Math.abs(v) >= 1e6 ? `${(v / 1e6).toFixed(2)}M ${areaUnit}` : `${Math.round(v).toLocaleString("en-US")} ${areaUnit}`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    if (unit === "PER_UNIT") return `${formatStorageCurrencySymbol(ccy)}${v.toFixed(2)}`;
    return formatStorageMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const sym = formatStorageCurrencySymbol(ccy).trim();
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Self-Storage, Cold-Storage & Specialty Infrastructure REITs Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatStorageSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Rental Rev",
      "Ancillary / Insurance Rev",
      "Mgmt Fee Rev",
      "Warehouse Svc Rev",
      "Total Revenue",
      "Net Rentable SqFt",
      "Occupied SqFt",
      "Physical Occ %",
      "Economic Occ %",
      "Discount Spread %",
      `RevPOF (${sym}/${areaUnit})`,
      `RevPAF (${sym}/${areaUnit})`,
      `Street Rate (${sym}/${areaUnit})`,
      `In-Place Rent (${sym}/${areaUnit})`,
      "Street Spread %",
      "Total Pallet Pos",
      "Occupied Pallets",
      "Pallet Occ %",
      "Rev / Pallet",
      "Throughput Tons",
      "Handling Rev / Ton",
      "Same-Store Rev",
      "Same-Store OpEx",
      "Same-Store NOI",
      "SS NOI Margin %",
      "SS Expense Ratio %",
      "Property OpEx",
      "Total NOI",
      "Total NOI Margin %",
      "Beg Facilities",
      "Facilities Added",
      "Facilities Disposed",
      "End Facilities",
      "Beg NRSF",
      "NRSF Added",
      "NRSF Disposed",
      "End NRSF",
      "Net Income",
      "Real Estate D&A",
      "Core FFO",
      "Core FFO / Share",
      "Recurring CapEx",
      "AFFO",
      "AFFO / Share",
      "Diluted Shares",
      "AFFO Payout %",
      "Market Cap Rate %",
      "Implied GAV",
      "Implied NAV",
      "Implied NAV / Share",
      "Adj. EBITDAre",
      "Net Debt / EBITDAre",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Preferred Equity",
      "Fixed Charges",
      "Fixed Charge Coverage",
      "Gains on RE Sales",
      "Total Dividends",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.rentalRevenue, s.currency),
      numCell(s.ancillaryServicesRevenue, s.currency),
      numCell(s.mgmtFeeRevenue, s.currency),
      numCell(s.warehouseServicesRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      intCell(s.netRentableSqFt),
      intCell(s.occupiedSqFt),
      pctCell(s.physicalOccupancyPct),
      pctCell(s.economicOccupancyPct),
      pctCell(s.discountSpreadPct),
      decCell(s.realizedRentPerOccSqFt),
      decCell(s.revPaf),
      decCell(s.streetRatePerSqFt),
      decCell(s.inPlaceRentPerSqFt),
      pctCell(s.streetRentSpreadPct),
      intCell(s.totalPalletPositions),
      intCell(s.occupiedPallets),
      pctCell(s.palletOccupancyPct),
      decCell(s.revPerOccupiedPallet),
      intCell(s.throughputTons),
      decCell(s.handlingRevPerTon),
      numCell(s.sameStoreRevenue, s.currency),
      numCell(s.sameStoreOpEx, s.currency),
      numCell(s.sameStoreNoi, s.currency),
      pctCell(s.sameStoreNoiMarginPct),
      pctCell(s.sameStoreExpenseRatioPct),
      numCell(s.propertyOpEx, s.currency),
      numCell(s.totalNoi, s.currency),
      pctCell(s.totalNoiMarginPct),
      intCell(s.begFacilities),
      intCell(s.facilitiesAdded),
      intCell(s.facilitiesDisposed),
      intCell(s.endFacilities),
      intCell(s.begNrsf),
      intCell(s.nrsfAdded),
      intCell(s.nrsfDisposed),
      intCell(s.endNrsf),
      numCell(s.netIncome, s.currency),
      numCell(s.realEstateDa, s.currency),
      numCell(s.coreFfo, s.currency),
      decCell(s.coreFfoPerShare),
      numCell(s.recurringCapex, s.currency),
      numCell(s.affo, s.currency),
      decCell(s.affoPerShare),
      intCell(s.dilutedShares),
      pctCell(s.affoPayoutPct),
      pctCell(s.marketCapRatePct),
      numCell(s.impliedGav, s.currency),
      numCell(s.impliedNav, s.currency),
      decCell(s.impliedNavPerShare),
      numCell(s.adjEbitdare, s.currency),
      decCell(s.netDebtToEbitdare),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      numCell(s.preferredEquity, s.currency),
      numCell(s.fixedCharges, s.currency),
      decCell(s.fixedChargeCoverage),
      numCell(s.gainsOnReSales, s.currency),
      numCell(s.totalDividends, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Storage_Audit", rows: auditRows },
    { name: "_Crossfoot_Storage_Sched", rows: schedRows },
  ]);
}

/**
 * v11.1.0 (1,240 CANONICAL FUNCTIONS · 89-PILLAR DEAL-ROOM!): Export Institutional Home Improvement, Building Materials Retail & Omnichannel Hardlines Audit Workbook
 * (`_Crossfoot_HomeImp_Audit` with live `=COUNTIF` formulas + 58-col `_Crossfoot_HomeImp_Sched` w/ dynamic currency/area headers).
 */
export function exportHomeImprovementHardlinesAuditXlsx(report: HomeImpAuditReport, meta?: EngagementMetadata): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const areaUnit = report.metrics.areaUnit ?? "sf";
  const fmtCheckVal = (
    v: number | undefined,
    unit: HomeImpAuditReport["checks"][number]["unit"],
    ccy: string,
    chkAreaUnit: "sf" | "sqm",
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "DAYS") return `${v.toFixed(1)} d`;
    if (unit === "SQFT") return Math.abs(v) >= 1e6 ? `${(v / 1e6).toFixed(2)}M ${chkAreaUnit}` : `${Math.round(v).toLocaleString("en-US")} ${chkAreaUnit}`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    if (unit === "PER_UNIT") return `${formatHomeImpCurrencySymbol(ccy)}${v.toFixed(2)}`;
    return formatHomeImpMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const sym = formatHomeImpCurrencySymbol(ccy).trim();
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Home Improvement, Building Materials Retail & Omnichannel Hardlines Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatHomeImpSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy, c.areaUnit ?? areaUnit)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy, c.areaUnit ?? areaUnit)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Pro Sales",
      "DIY Sales",
      "Install / Services Sales",
      "Total Net Sales",
      "Pro Mix %",
      "Online Sales",
      "Online Penetration %",
      "Big-Ticket Mix %",
      "Customer Transactions",
      `Avg Ticket (${sym})`,
      "Comp Txn %",
      "Comp Ticket %",
      "Comp Sales %",
      "Beg Stores",
      "Stores Opened",
      "Stores Closed",
      "End Stores",
      `Beg Selling ${areaUnit.toUpperCase()}`,
      `Selling ${areaUnit.toUpperCase()} Added`,
      `Selling ${areaUnit.toUpperCase()} Closed`,
      `End Selling ${areaUnit.toUpperCase()}`,
      `Sales / ${areaUnit.toUpperCase()} (${sym})`,
      "Sales / Store",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "SG&A Expense",
      "SG&A %",
      "D&A",
      "Operating Income",
      "Operating Margin %",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Merchandise Inventory",
      "Inventory Turns",
      "Accounts Receivable",
      "Accounts Payable",
      "Net Working Capital",
      "DSO (Days)",
      "DIO (Days)",
      "DPO (Days)",
      "CCC (Days)",
      "CFO",
      "CapEx",
      "Free Cash Flow",
      "FCF Conversion %",
      "NOPAT",
      "Invested Capital",
      "ROIC %",
      "Total Debt",
      "Cash & Equivalents",
      "Net Debt",
      "Net Debt / EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.proSales, s.currency),
      numCell(s.diySales, s.currency),
      numCell(s.servicesInstallSales, s.currency),
      numCell(s.totalNetSales, s.currency),
      pctCell(s.proMixPct),
      numCell(s.onlineSales, s.currency),
      pctCell(s.onlinePenetrationPct),
      pctCell(s.bigTicketMixPct),
      intCell(s.customerTransactions),
      decCell(s.avgTicket),
      pctCell(s.compTxnPct),
      pctCell(s.compTicketPct),
      pctCell(s.compSalesPct),
      intCell(s.begStores),
      intCell(s.storesOpened),
      intCell(s.storesClosed),
      intCell(s.endStores),
      intCell(s.begSellingSqFt),
      intCell(s.sellingSqFtAdded),
      intCell(s.sellingSqFtClosed),
      intCell(s.endSellingSqFt),
      decCell(s.salesPerSqFt),
      numCell(s.salesPerStore, s.currency),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.sgaExpense, s.currency),
      pctCell(s.sgaPctOfSales),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.merchandiseInventory, s.currency),
      decCell(s.inventoryTurns),
      numCell(s.accountsReceivable, s.currency),
      numCell(s.accountsPayable, s.currency),
      numCell(s.netWorkingCapital, s.currency),
      decCell(s.dsoDays),
      decCell(s.dioDays),
      decCell(s.dpoDays),
      decCell(s.cccDays),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.roicPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_HomeImp_Audit", rows: auditRows },
    { name: "_Crossfoot_HomeImp_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.2.0 (HISTORIC 90-PILLAR DEAL-ROOM & 1,250 CANONICAL FUNCTIONS MILESTONE!):
 * Export Institutional Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO Audit Workpaper
 * (`_Crossfoot_AeroMRO_Audit` with live `=COUNTA`/`=COUNTIF` + 60-col `_Crossfoot_AeroMRO_Sched`).
 */
export function exportAerospaceMroAuditXlsx(
  report: AeroMroAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: AeroMroAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "HOURS") return Math.abs(v) >= 1e6 ? `${(v / 1e6).toFixed(2)}M EFH` : `${Math.round(v).toLocaleString("en-US")} EFH`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    if (unit === "PER_UNIT") return Math.abs(v) >= 1000 ? formatAeroMroMoney(v, ccy) : `${formatAeroMroCurrencySymbol(ccy)}${v.toFixed(2)}`;
    return formatAeroMroMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatAeroMroSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? report.schedule[report.schedule.length - 1]?.period ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Aftermarket Revenue",
      "Commercial OE Revenue",
      "Defense Propulsion Revenue",
      "Total Aerospace Revenue",
      "Aftermarket Mix %",
      "Engine Flying Hours (EFH)",
      "Rev / EFH",
      "PBH / LTSA Revenue",
      "Shop Visits",
      "Rev / Shop Visit",
      "MRO Overhaul Revenue",
      "Orders",
      "Book-to-Bill",
      "Beg Backlog",
      "Backlog FX / Adj",
      "End Backlog",
      "Beg Installed Fleet",
      "Engine Deliveries",
      "Engine Retirements",
      "End Installed Fleet",
      "Beg LTSA Asset",
      "LTSA Additions",
      "LTSA Collections",
      "End LTSA Asset",
      "LTSA % of Rev",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Company-Funded R&D",
      "Customer-Funded R&D",
      "Total R&D",
      "R&D Intensity %",
      "SG&A Expense",
      "Operating Income",
      "Operating Margin %",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Aftermarket Op Profit",
      "Aftermarket Margin %",
      "CFO",
      "CapEx",
      "Free Cash Flow",
      "Adj. Net Income",
      "FCF Conversion %",
      "NOPAT",
      "Invested Capital",
      "ROIC %",
      "Total Debt",
      "Cash & Equivalents",
      "Net Debt",
      "Net Debt / EBITDA",
      "Period Seq",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.aftermarketRevenue, s.currency),
      numCell(s.oeRevenue, s.currency),
      numCell(s.defensePropulsionRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.aftermarketMixPct),
      intCell(s.engineFlyingHours),
      decCell(s.revPerEfh),
      numCell(s.pbhLtsaRevenue, s.currency),
      intCell(s.shopVisits),
      numCell(s.revPerShopVisit, s.currency),
      numCell(s.mroOverhaulRevenue, s.currency),
      numCell(s.orders, s.currency),
      decCell(s.bookToBill),
      numCell(s.begBacklog, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      intCell(s.begInstalledFleet),
      intCell(s.engineDeliveries),
      intCell(s.engineRetirements),
      intCell(s.endInstalledFleet),
      numCell(s.begLtsaAsset, s.currency),
      numCell(s.ltsaAdditions, s.currency),
      numCell(s.ltsaCollections, s.currency),
      numCell(s.endLtsaAsset, s.currency),
      pctCell(s.ltsaPctOfRev),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.companyRd, s.currency),
      numCell(s.customerRd, s.currency),
      numCell(s.totalRd, s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.sgaExpense, s.currency),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.aftermarketOpProfit, s.currency),
      pctCell(s.aftermarketMarginPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      numCell(s.adjNetIncome, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.roicPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
      String(s.seq),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_AeroMRO_Audit", rows: auditRows },
    { name: "_Crossfoot_AeroMRO_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.3.0:
 * Export Institutional Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials Audit Workpaper
 * (`_Crossfoot_IndGas_Audit` with live `=COUNTA`/`=COUNTIF` + 58-col `_Crossfoot_IndGas_Sched`).
 */
export function exportIndustrialGasesAuditXlsx(
  report: IndGasAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: IndGasAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatIndGasMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined;
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatIndGasSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? latestSchedPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "On-Site Revenue",
      "Merchant Revenue",
      "Packaged Revenue",
      "Total Revenue",
      "On-Site Mix %",
      "Volume Growth %",
      "Price/Mix Growth %",
      "Energy Pass-Through %",
      "FX/M&A Growth %",
      "Reported Growth %",
      "Beg Backlog",
      "Project Signings",
      "Project Start-Ups",
      "Backlog FX / Adj",
      "End Backlog",
      "Beg Plants",
      "Plants Started",
      "Plants Retired",
      "End Plants",
      "Energy Pass-Through Rev",
      "Base Rev ex-Pass-Through",
      "Energy & RawMat Cost",
      "Energy & RawMat %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "R&D Expense",
      "R&D Intensity %",
      "SG&A Expense",
      "Operating Income",
      "Operating Margin %",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Growth / Backlog CapEx",
      "Maintenance CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "CFO",
      "Free Cash Flow",
      "FCF Conversion %",
      "NOPAT",
      "Invested Capital",
      "ROC / ROIC %",
      "Cash Dividends",
      "Dividend Coverage",
      "Total Debt",
      "Cash & Equivalents",
      "Net Debt",
      "Net Debt / EBITDA",
      "Period Seq",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.onsiteRevenue, s.currency),
      numCell(s.merchantRevenue, s.currency),
      numCell(s.packagedRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.onsiteMixPct),
      pctCell(s.volumeGrowthPct),
      pctCell(s.priceMixGrowthPct),
      pctCell(s.energyPassThroughPct),
      pctCell(s.fxMaGrowthPct),
      pctCell(s.reportedGrowthPct),
      numCell(s.begBacklog, s.currency),
      numCell(s.projectSignings, s.currency),
      numCell(s.projectStartups, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      intCell(s.begPlants),
      intCell(s.plantsStarted),
      intCell(s.plantsRetired),
      intCell(s.endPlants),
      numCell(s.energyPassThroughRev, s.currency),
      numCell(s.baseRevenueExPassThrough, s.currency),
      numCell(s.energyRawMatCost, s.currency),
      pctCell(s.energyRawMatPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.sgaExpense, s.currency),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.growthCapex, s.currency),
      numCell(s.maintenanceCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.rocPct),
      numCell(s.cashDividends, s.currency),
      decCell(s.dividendCoverage),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
      intCell(s.seq),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_IndGas_Audit", rows: auditRows },
    { name: "_Crossfoot_IndGas_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.4.0:
 * Export Institutional Testing, Inspection, Certification & Environmental Labs (TIC) Audit Workpaper
 * (`_Crossfoot_TIC_Audit` with live `=COUNTA`/`=COUNTIF` + 58-col `_Crossfoot_TIC_Sched`).
 */
export function exportTicInspectionLabsAuditXlsx(
  report: TicAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: TicAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "DAYS") return `${v.toFixed(1)}d`;
    if (unit === "RATE") return formatTicMoney(v, ccy);
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatTicMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined;
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Testing, Inspection, Certification & Environmental Labs (TIC) Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatTicSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? latestSchedPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Testing & Lab Revenue",
      "Inspection Revenue",
      "Certification Revenue",
      "Total Revenue",
      "Testing Mix %",
      "Organic Growth %",
      "M&A / Scope Growth %",
      "FX Impact %",
      "Reported Growth %",
      "Samples Tested",
      "Rev per Sample",
      "Billable Hours",
      "Avg Billing Rate",
      "Lab Utilization %",
      "Beg Labs",
      "Labs Opened",
      "Labs Closed",
      "End Labs",
      "Beg Backlog",
      "Order Intake",
      "Backlog Rev Rec",
      "Backlog FX / Adj",
      "End Backlog",
      "Staff Cost",
      "Staff Cost Ratio %",
      "Cost of Services",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income",
      "Acq. Intangibles Amort",
      "EBITA Adjustments",
      "Adj. EBITA",
      "Adj. EBITA Margin %",
      "Depr & RoU",
      "Total D&A",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "CapEx",
      "CapEx Intensity %",
      "Lease Principal",
      "CFO",
      "Free Cash Flow",
      "FCF Conversion %",
      "DSO (Days)",
      "NOPAT",
      "Invested Capital",
      "ROIC / ROCE %",
      "Total Debt",
      "Cash & Equivalents",
      "Net Debt",
      "Net Debt / EBITDA",
      "Period Seq",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.testingRevenue, s.currency),
      numCell(s.inspectionRevenue, s.currency),
      numCell(s.certificationRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.testingMixPct),
      pctCell(s.organicGrowthPct),
      pctCell(s.maScopeGrowthPct),
      pctCell(s.fxImpactPct),
      pctCell(s.reportedGrowthPct),
      intCell(s.samplesTested),
      decCell(s.revPerSample),
      intCell(s.billableHours),
      decCell(s.avgBillingRate),
      pctCell(s.labUtilizationPct),
      intCell(s.begLabs),
      intCell(s.labsOpened),
      intCell(s.labsClosed),
      intCell(s.endLabs),
      numCell(s.begBacklog, s.currency),
      numCell(s.orderIntake, s.currency),
      numCell(s.backlogRevRecognized, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      numCell(s.staffCost, s.currency),
      pctCell(s.staffCostRatioPct),
      numCell(s.costOfServices, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.acqIntangAmort, s.currency),
      numCell(s.ebitaAdjustments, s.currency),
      numCell(s.adjEbita, s.currency),
      pctCell(s.adjEbitaMarginPct),
      numCell(s.depreciationRou, s.currency),
      numCell(s.totalDa, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.capex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.leasePrincipal, s.currency),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      decCell(s.dsoDays),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.roicPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
      intCell(s.seq),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_TIC_Audit", rows: auditRows },
    { name: "_Crossfoot_TIC_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.5.0:
 * Export Institutional Elevators, Commercial HVAC, Building Automation & Fire/Life Safety Systems Audit Workpaper
 * (`_Crossfoot_BldgSys_Audit` with live `=COUNTA`/`=COUNTIF` + 54-col `_Crossfoot_BldgSys_Sched`).
 */
export function exportBuildingSystemsAuditXlsx(
  report: BldgSysAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: BldgSysAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "RATE") return formatBldgSysMoney(v, ccy);
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatBldgSysMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined;
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Elevators, Commercial HVAC, Building Automation & Fire/Life Safety Audit Workpaper"],
    ["Client / Target", safeText(meta?.clientName ?? "—")],
    ["Sub-Sector", safeText(formatBldgSysSubsectorLabel(report.metrics.subsector))],
    ["Engagement Period", safeText(meta?.engagementPeriod ?? latestSchedPeriod ?? "—")],
    ["Prepared By", safeText(meta?.preparedBy ?? "—")],
    ["Reviewer", safeText(meta?.reviewer ?? "—")],
    ["Source Workbook", safeText(report.sourceName)],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Total Checks", report.checks.length > 0 ? { formula: `=COUNTA(A16:A${15 + report.checks.length})`, cachedValue: report.checks.length, styleIdx: 8 } : 0],
    ["PASS Checks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"PASS")`, cachedValue: report.passCount, styleIdx: 8 } : 0],
    ["WARNING Watches", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"WARNING")`, cachedValue: report.warningCount, styleIdx: 8 } : 0],
    ["FAIL Breaks", report.checks.length > 0 ? { formula: `=COUNTIF(G16:G${15 + report.checks.length},"FAIL")`, cachedValue: report.failCount, styleIdx: 8 } : 0],
    [],
    ["ID", "Sheet", "Period", "Check", "Expected", "Actual", "Status", "Cells", "Detail"],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.title),
      safeText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.status),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
      safeText(c.detail),
    ]),
    ...(report.warnings.length > 0 ? [[], ["Warnings"], ...report.warnings.map((w) => [safeText(w)])] : []),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Sub-Sector",
      "Ann Factor",
      "YTD / Partial",
      "Service Revenue",
      "Modernization Revenue",
      "New Equipment Revenue",
      "Total Revenue",
      "Service Mix %",
      "Organic Growth %",
      "M&A Growth %",
      "FX Impact %",
      "Reported Growth %",
      "Beg Maint Units",
      "Units Added",
      "Units Lost",
      "End Maint Units",
      "Rev per Unit",
      "Portfolio Retention %",
      "New Orders",
      "Book-to-Bill",
      "Beg Backlog",
      "Backlog Rev Rec",
      "Backlog FX / Adj",
      "End Backlog",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "R&D Expense",
      "R&D Intensity %",
      "SG&A Expense",
      "Operating Income",
      "Operating Margin %",
      "Service Op Profit",
      "Service Margin %",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "CFO",
      "CapEx",
      "Free Cash Flow",
      "Adj. Net Income",
      "FCF Conversion %",
      "NOPAT",
      "Invested Capital",
      "ROIC %",
      "Total Debt",
      "Cash & Equivalents",
      "Net Debt",
      "Net Debt / EBITDA",
      "Period Seq",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.serviceRevenue, s.currency),
      numCell(s.modernizationRevenue, s.currency),
      numCell(s.newEquipmentRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.serviceMixPct),
      pctCell(s.organicGrowthPct),
      pctCell(s.maGrowthPct),
      pctCell(s.fxImpactPct),
      pctCell(s.reportedGrowthPct),
      intCell(s.begMaintUnits),
      intCell(s.unitsAdded),
      intCell(s.unitsLost),
      intCell(s.endMaintUnits),
      decCell(s.revPerMaintUnit),
      pctCell(s.portfolioRetentionPct),
      numCell(s.newOrders, s.currency),
      decCell(s.bookToBill),
      numCell(s.begBacklog, s.currency),
      numCell(s.backlogRevRecognized, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.sgaExpense, s.currency),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.serviceOpProfit, s.currency),
      pctCell(s.serviceMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      numCell(s.adjNetIncome, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.nopat, s.currency),
      numCell(s.investedCapital, s.currency),
      pctCell(s.roicPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
      intCell(s.seq),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_BldgSys_Audit", rows: auditRows },
    { name: "_Crossfoot_BldgSys_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.6.0:
 * Export Institutional Water, Wastewater, Desalination & Environmental Utilities/Treatment Audit Workpaper
 * (`_Crossfoot_Water_Audit` with live `=COUNTA`/`=COUNTIF` + 51-col `_Crossfoot_Water_Sched`).
 */
export function exportWaterUtilitiesAuditXlsx(
  report: WaterAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: WaterAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "RATE") {
      if (Math.abs(v) > 0 && Math.abs(v) < 0.01) return `${v < 0 ? "-" : ""}${ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : "$"}${Math.abs(v).toFixed(6)}`;
      if (Math.abs(v) < 1) return `${v < 0 ? "-" : ""}${ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : "$"}${Math.abs(v).toFixed(4)}`;
      return formatWaterMoney(v, ccy);
    }
    if (unit === "VOLUME") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatWaterMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined;
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Water, Wastewater, Desalination & Environmental Utilities Audit Workpaper"],
    ["Source", safeText(report.sourceName)],
    ["Subsector", safeText(formatWaterSubsectorLabel(report.metrics.subsector))],
    ["Currency", safeText(ccy)],
    ["Overall Status", safeText(report.overallStatus)],
    ["Latest Period", safeText(latestSchedPeriod ?? "—")],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  const headerRowNum = metaRows.length + 7;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = Math.max(firstDataRow, firstDataRow + report.checks.length - 1);
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 }],
    ["PASS Checks", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 }],
    ["WARNING Watches", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 }],
    ["FAIL Breaks", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 }],
    ["ID", "Kind", "Sheet", "Period", "Status", "Proof / Check", "Expected", "Actual", "Variance", "Detail", "Cell Refs"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.period),
    safeText(c.status),
    safeText(c.title),
    fmtCheckVal(c.expectedValue, c.unit, c.currency),
    fmtCheckVal(c.actualValue, c.unit, c.currency),
    fmtCheckVal(c.variance, c.unit, c.currency),
    safeText(c.detail),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
  ]);

  const auditRows: SimpleSheetInput["rows"] = [...metaRows, ...kpiRows, ...checkRows];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann Factor",
      "YTD/Partial",
      "Water Supply Rev",
      "Wastewater Rev",
      "Treatment/Metering Rev",
      "Total Revenue",
      "Regulated/Water Mix %",
      "System Input Vol",
      "Billed Vol",
      "NRW Vol",
      "NRW %",
      "Effective Tariff",
      "Beg Rate Base",
      "Rate Base CapEx",
      "Rate Base Acq",
      "Rate Base Depr",
      "Rate Base Other Adj",
      "End Rate Base",
      "Net Income",
      "Common Equity",
      "Earned ROE %",
      "Allowed ROE %",
      "O&M Expense",
      "O&M Efficiency %",
      "Cost of Water/Sales",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income",
      "Operating Margin %",
      "D&A",
      "EBITDA Adj",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Growth CapEx",
      "Maintenance CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "CFO",
      "Free Cash Flow",
      "FCF Conversion %",
      "FFO",
      "FFO / Debt %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Debt / EBITDA",
      "Seq",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.waterSupplyRevenue, s.currency),
      numCell(s.wastewaterRevenue, s.currency),
      numCell(s.treatmentServicesRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.regulatedWaterMixPct),
      intCell(s.systemInputVolume),
      intCell(s.billedVolume),
      intCell(s.nrwVolume),
      pctCell(s.nrwPct),
      decCell(s.effectiveTariff),
      numCell(s.begRateBase, s.currency),
      numCell(s.rateBaseCapex, s.currency),
      numCell(s.rateBaseAcquisitions, s.currency),
      numCell(s.rateBaseDepr, s.currency),
      numCell(s.rateBaseOtherAdj, s.currency),
      numCell(s.endRateBase, s.currency),
      numCell(s.netIncome, s.currency),
      numCell(s.commonEquity, s.currency),
      pctCell(s.earnedRoePct),
      pctCell(s.allowedRoePct),
      numCell(s.omExpense, s.currency),
      pctCell(s.omEfficiencyPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.growthCapex, s.currency),
      numCell(s.maintenanceCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.ffo, s.currency),
      pctCell(s.ffoToDebtPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
      intCell(s.seq),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Water_Audit", rows: auditRows },
    { name: "_Crossfoot_Water_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.7.0:
 * Export Institutional Space, Satellites, Launch Services & Geospatial Infrastructure Audit Workpaper
 * (`_Crossfoot_Space_Audit` with live `=COUNTA`/`=COUNTIF` + 53-col `_Crossfoot_Space_Sched`).
 */
export function exportSpaceSatellitesAuditXlsx(
  report: SpaceAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: SpaceAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatSpaceMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.metrics.primaryLatestPeriod ??
    (report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined);
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Space, Satellites, Launch Services & Geospatial Infrastructure Audit Workpaper"],
    ["Source", safeText(report.sourceName)],
    ["Subsector", safeText(formatSpaceSubsectorLabel(report.metrics.subsector))],
    ["Currency", safeText(ccy)],
    ["Overall Status", safeText(report.overallStatus)],
    ["Latest Period", safeText(latestSchedPeriod ?? "—")],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  const headerRowNum = metaRows.length + 7;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = Math.max(firstDataRow, firstDataRow + report.checks.length - 1);
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 }],
    ["PASS Checks", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 }],
    ["WARNING Watches", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 }],
    ["FAIL Breaks", { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 }],
    ["ID", "Kind", "Sheet", "Period", "Status", "Proof / Check", "Expected", "Actual", "Variance", "Detail", "Cell Refs"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.period),
    safeText(c.status),
    safeText(c.title),
    fmtCheckVal(c.expectedValue, c.unit, c.currency),
    fmtCheckVal(c.actualValue, c.unit, c.currency),
    fmtCheckVal(c.variance, c.unit, c.currency),
    safeText(c.detail),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
  ]);

  const auditRows: SimpleSheetInput["rows"] = [...metaRows, ...kpiRows, ...checkRows];
  if (report.warnings.length > 0) {
    auditRows.push([]);
    auditRows.push(["Warnings"]);
    for (const w of report.warnings) auditRows.push([safeText(w)]);
  }

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann Factor",
      "YTD/Partial",
      "Satellite Services Rev",
      "Launch & Systems Rev",
      "Geospatial Data Rev",
      "Total Revenue",
      "Service Mix %",
      "Active Subscribers",
      "ARPU",
      "Beg Satellites",
      "Satellites Deployed",
      "Satellites Deorbited",
      "End Satellites",
      "Fill Factor %",
      "Total Launches",
      "Successful Launches",
      "Launch Success %",
      "Avg Launch Price",
      "Funded Backlog",
      "Unfunded Backlog",
      "Beg Backlog",
      "New Orders",
      "Backlog Rev Rec",
      "Backlog FX/Adj",
      "End Backlog",
      "Book-to-Bill",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "R&D Expense",
      "R&D Intensity %",
      "Operating Income",
      "Operating Margin %",
      "D&A",
      "EBITDA Adj",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Constellation CapEx",
      "Maintenance CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "CFO",
      "Free Cash Flow",
      "Adj. Net Income",
      "FCF Conversion %",
      "Total Debt",
      "Cash",
      "Net Debt",
      "Net Debt / EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(s.subsector),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.satServiceRevenue, s.currency),
      numCell(s.launchSystemsRevenue, s.currency),
      numCell(s.geospatialDataRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.serviceMixPct),
      intCell(s.activeSubscribers),
      decCell(s.arpu),
      intCell(s.begSatellites),
      intCell(s.satellitesDeployed),
      intCell(s.satellitesDeorbited),
      intCell(s.endSatellites),
      pctCell(s.transponderFillPct),
      intCell(s.totalLaunches),
      intCell(s.successfulLaunches),
      pctCell(s.launchSuccessRatePct),
      numCell(s.avgLaunchPrice, s.currency),
      numCell(s.fundedBacklog, s.currency),
      numCell(s.unfundedBacklog, s.currency),
      numCell(s.begBacklog, s.currency),
      numCell(s.newOrders, s.currency),
      numCell(s.backlogRevRecognized, s.currency),
      numCell(s.backlogFxAdj, s.currency),
      numCell(s.endBacklog, s.currency),
      decCell(s.bookToBill),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.operatingIncome, s.currency),
      pctCell(s.operatingMarginPct),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdjustments, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.constellationCapex, s.currency),
      numCell(s.maintenanceCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      numCell(s.adjNetIncome, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndEquivalents, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Space_Audit", rows: auditRows },
    { name: "_Crossfoot_Space_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.8.0:
 * Export Institutional Cybersecurity, Zero-Trust Identity, Cloud Security & Enterprise Observability Infrastructure Audit Workpaper
 * (`_Crossfoot_Cyber_Audit` with live `=COUNTA`/`=COUNTIF` + 60-col `_Crossfoot_Cyber_Sched`).
 */
export function exportCybersecurityObservabilityAuditXlsx(
  report: CyberAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: CyberAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatCyberMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.metrics.primaryLatestPeriod ??
    (report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined);
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Cybersecurity, Zero-Trust Identity & Enterprise Observability Infrastructure Audit Workpaper"],
    ["Source", safeText(report.sourceName)],
    ["Subsector", safeText(formatCyberSubsectorLabel(report.metrics.subsector))],
    ["Currency", safeText(ccy)],
    ["Overall Status", safeText(report.overallStatus)],
    ["Latest Period", safeText(latestSchedPeriod ?? "—")],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  // RT108-02: kpiRows has 7 rows (rows metaRows.length+1 .. metaRows.length+7), so table header is row metaRows.length + 8 and data starts at metaRows.length + 9!
  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const safeCheckText = (v: string): string => {
    // RT112-15: Verified negative numeric display values from fmtCheckVal (e.g. "-6.00%", "-$250.00M") do NOT get a visible leading apostrophe in inlineStr cells!
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Title", "Expected", "Actual", "Variance", "Detail", "Source Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.title),
      safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann. Factor",
      "YTD/Partial",
      "Subscription Revenue",
      "Product / Appliance Revenue",
      "Support / Services Revenue",
      "Total Revenue",
      "Subscription Mix %",
      "Revenue Growth %",
      "Beginning ARR",
      "New Logo ARR",
      "Expansion ARR",
      "Churn / Contraction ARR",
      "Net New ARR",
      "Ending ARR",
      "ARR Growth %",
      "NRR %",
      "GRR %",
      "Beg Deferred Revenue",
      "End Deferred Revenue",
      "Change in Deferred Revenue",
      "Calculated Billings",
      "Current RPO (cRPO)",
      "Non-Current RPO",
      "Total RPO",
      "cRPO Share %",
      "Enterprise Customers",
      "$100K+ Customers",
      "$1M+ Customers",
      "Avg ARR / Customer",
      "Multi-Module Adoption %",
      "COGS",
      "Gross Profit",
      "Gross Margin %",
      "Subscription Gross Margin %",
      "R&D Expense",
      "R&D % of Rev",
      "S&M Expense",
      "S&M % of Rev",
      "Magic Number (x)",
      "Rule of 40 %",
      "GAAP Operating Income",
      "SBC Expense",
      "SBC % of Rev",
      "Non-GAAP Adjustments",
      "Non-GAAP Operating Income",
      "Non-GAAP Op Margin %",
      "Operating Cash Flow",
      "CapEx",
      "Free Cash Flow",
      "FCF Margin %",
      "FCF ex-SBC Margin %",
      "Adj. EBITDA",
      "Total Debt",
      "Cash & Marketable Securities",
      "Net Debt",
      "Net Debt / Adj. EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(formatCyberSubsectorLabel(s.subsector)),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.subscriptionRevenue, s.currency),
      numCell(s.productApplianceRevenue, s.currency),
      numCell(s.supportServicesRevenue, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.subscriptionMixPct),
      pctCell(s.revenueGrowthPct),
      numCell(s.begArr, s.currency),
      numCell(s.newLogoArr, s.currency),
      numCell(s.expansionArr, s.currency),
      numCell(s.churnContractionArr, s.currency),
      numCell(s.netNewArr, s.currency),
      numCell(s.endArr, s.currency),
      pctCell(s.arrGrowthPct),
      pctCell(s.nrrPct),
      pctCell(s.grrPct),
      numCell(s.begDeferredRev, s.currency),
      numCell(s.endDeferredRev, s.currency),
      numCell(s.changeDeferredRev, s.currency),
      numCell(s.calculatedBillings, s.currency),
      numCell(s.currentRpo, s.currency),
      numCell(s.nonCurrentRpo, s.currency),
      numCell(s.totalRpo, s.currency),
      pctCell(s.crpoSharePct),
      intCell(s.enterpriseCustomers),
      intCell(s.largeCustomers100k),
      intCell(s.megaCustomers1m),
      numCell(s.avgArrPerCustomer, s.currency),
      pctCell(s.multiModuleAdoptionPct),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      pctCell(s.subGrossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdPctRev),
      numCell(s.smExpense, s.currency),
      pctCell(s.smPctRev),
      decCell(s.magicNumber),
      pctCell(s.ruleOf40Pct),
      numCell(s.gaapOpIncome, s.currency),
      numCell(s.sbcExpense, s.currency),
      pctCell(s.sbcPctRev),
      numCell(s.nonGaapAdj, s.currency),
      numCell(s.nonGaapOpIncome, s.currency),
      pctCell(s.nonGaapOpMarginPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.totalCapex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfMarginPct),
      pctCell(s.fcfExSbcMarginPct),
      numCell(s.adjEbitda, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.cashAndMarketable, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Cyber_Audit", rows: auditRows },
    { name: "_Crossfoot_Cyber_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v11.9.0:
 * Export Institutional Luxury Hotels, Cruise Lines, Casino Resorts & Timeshare Audit Workpaper
 * (`_Crossfoot_Hosp_Audit` with live `=COUNTA`/`=COUNTIF` + 62-col `_Crossfoot_Hosp_Sched`).
 */
export function exportHospitalityCruiseResortsAuditXlsx(
  report: HospAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const clean = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(clean) ? `'${clean}` : clean;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtCheckVal = (
    v: number | undefined,
    unit: HospAuditReport["checks"][number]["unit"],
    ccy: string,
  ): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "COUNT") return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatHospMoney(v, ccy);
  };

  const ccy = report.metrics.currency || "USD";
  const latestSchedPeriod =
    report.metrics.primaryLatestPeriod ??
    (report.schedule.length > 0 ? [...report.schedule].sort((a, b) => a.seq - b.seq)[report.schedule.length - 1]?.period : undefined);
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Luxury Hotels, Cruise Lines, Casino Resorts & Timeshare Audit Workpaper"],
    ["Source", safeText(report.sourceName)],
    ["Subsector", safeText(formatHospSubsectorLabel(report.metrics.subsector))],
    ["Currency", safeText(ccy)],
    ["Overall Status", safeText(report.overallStatus)],
    ["Latest Period", safeText(latestSchedPeriod ?? "—")],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const safeCheckText = (v: string): string => {
    // RT112-15: Verified negative numeric display values from fmtCheckVal (e.g. "-6.00%", "-$250.00M") do NOT get a visible leading apostrophe in inlineStr cells!
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Title", "Expected", "Actual", "Variance", "Detail", "Source Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.title),
      safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann. Factor",
      "YTD/Partial",
      "Core Rooms / Ticket / Gaming Rev",
      "F&B / Onboard / Mgmt Rev",
      "Other Resort Rev",
      "Total Revenue",
      "Core Mix %",
      "Occupancy %",
      "ADR",
      "RevPAR",
      "Available Room Nights",
      "ALBD",
      "PCD",
      "Net Cruise Yield / ALBD",
      "Net Cruise Cost ex-Fuel",
      "Table Drop",
      "Table Hold %",
      "Table Win",
      "Slot Handle",
      "Slot Hold %",
      "Slot Win",
      "Gross Gaming Revenue (GGR)",
      "Promotional Allowances",
      "Net Gaming Revenue (NGR)",
      "Timeshare Tours",
      "VPG",
      "Close Rate %",
      "Avg Tx Price",
      "VOI Contract Sales",
      "Beg System Rooms / Berths",
      "Gross Additions",
      "Deletions / Retirements",
      "End System Rooms / Berths",
      "Net Unit Growth (NUG) %",
      "Property / Cruise OpEx",
      "Gross Profit / Property NOI",
      "Gross / Property Margin %",
      "Operating Income (EBIT)",
      "D&A",
      "EBITDA Adjustments",
      "Adj. Property EBITDA",
      "Adj. EBITDA Margin %",
      "Maintenance CapEx",
      "Newbuild / Dev CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "Operating Cash Flow",
      "Free Cash Flow",
      "FCF Conversion %",
      "Customer Deposits",
      "Deposits % of Rev",
      "Undrawn Revolver",
      "Total Liquidity",
      "Interest Expense",
      "Interest Coverage (x)",
      "Total Debt",
      "Unrestricted Cash",
      "Net Debt",
      "Net Debt / Adj. EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(formatHospSubsectorLabel(s.subsector)),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.coreRoomsTicketGamingRev, s.currency),
      numCell(s.fbOnboardMgmtRev, s.currency),
      numCell(s.otherResortRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.coreMixPct),
      pctCell(s.occupancyPct),
      numCell(s.adr, s.currency),
      numCell(s.revpar, s.currency),
      intCell(s.availRoomNights),
      intCell(s.albd),
      intCell(s.pcd),
      numCell(s.netYieldPerAlbd, s.currency),
      numCell(s.netCruiseCostExFuel, s.currency),
      numCell(s.tableDrop, s.currency),
      pctCell(s.tableHoldPct),
      numCell(s.tableWin, s.currency),
      numCell(s.slotHandle, s.currency),
      pctCell(s.slotHoldPct),
      numCell(s.slotWin, s.currency),
      numCell(s.grossGamingRev, s.currency),
      numCell(s.promoAllowances, s.currency),
      numCell(s.netGamingRev, s.currency),
      intCell(s.tours),
      numCell(s.vpg, s.currency),
      pctCell(s.closeRatePct),
      numCell(s.avgTxPrice, s.currency),
      numCell(s.voiContractSales, s.currency),
      intCell(s.begSystemRooms),
      intCell(s.roomsAdded),
      intCell(s.roomsDeleted),
      intCell(s.endSystemRooms),
      pctCell(s.nugPct),
      numCell(s.propertyOpex, s.currency),
      numCell(s.grossProfitNoi, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdj, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.maintCapex, s.currency),
      numCell(s.devNewbuildCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.customerDeposits, s.currency),
      pctCell(s.depositsPctRev),
      numCell(s.undrawnRevolver, s.currency),
      numCell(s.totalLiquidity, s.currency),
      numCell(s.interestExpense, s.currency),
      decCell(s.interestCoverage),
      numCell(s.totalDebt, s.currency),
      numCell(s.unrestrictedCash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Hosp_Audit", rows: auditRows },
    { name: "_Crossfoot_Hosp_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v12.0.0 — Export Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals Audit Workbook (.xlsx).
 * Produces 2 clean tabs with live Excel =COUNTA / =COUNTIF KPIs + 62-column period schedule!
 */
export function exportRailcarIntermodalTerminalsAuditXlsx(
  report: RailAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  // RT110-01 & RT110-15: Match hardened safeText + strictly valid styleIdx (0..9: 4=0.00%, 5=#,##0.00, 8=#,##0)!
  const safeText = (s: string): string => {
    const cleaned = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const ccy = report.metrics.currency || "USD";
  const numCell = (v: number | undefined, c = ccy): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: c.toUpperCase() === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";

  const fmtCheckVal = (val: number | undefined, unit: RailAuditReport["checks"][number]["unit"], c: string): string => {
    if (val === undefined || !Number.isFinite(val)) return "—";
    if (unit === "PCT") return `${val.toFixed(2)}%`;
    if (unit === "RATIO") return `${val.toFixed(2)}×`;
    if (unit === "COUNT") return Math.round(val).toLocaleString("en-US");
    return formatRailMoney(val, c);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals Audit", `v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Evaluated At (UTC)", report.evaluatedAtIso],
    ["Subsector", safeText(report.metrics.subsectorLabel)],
    ["Reporting Currency", safeText(ccy)],
    ["Overall Status", report.overallStatus],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const safeCheckText = (v: string): string => {
    // RT112-15: Verified negative numeric display values from fmtCheckVal (e.g. "-6.00%", "-$250.00M") do NOT get a visible leading apostrophe in inlineStr cells!
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Title", "Expected", "Actual", "Variance", "Detail", "Source Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.title),
      safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann. Factor",
      "YTD/Partial",
      "Core Lease / Terminal Rev",
      "Maint / Mfg / Ancillary Rev",
      "Other Rev",
      "Total Revenue",
      "Core Mix %",
      "Beg Fleet Units",
      "Fleet Additions",
      "Fleet Disposals",
      "End Fleet Units",
      "Net Fleet Growth %",
      "On-Hire Units",
      "Fleet Utilization %",
      "Avg Monthly Lease Rate",
      "Avg Daily Per-Diem Rate",
      "Expiring Lease Rate",
      "Renewal Lease Rate",
      "Renewal Rate Change (LPI) %",
      "TEU Throughput",
      "Rated Terminal Capacity (TEU)",
      "Terminal Utilization %",
      "Revenue / TEU",
      "Intermodal Loads",
      "Revenue / Load",
      "Beg Backlog",
      "New Orders",
      "Mfg Deliveries Rev",
      "End Backlog",
      "Book-to-Bill (x)",
      "Direct Fleet/Terminal OpEx",
      "Maintenance Expense",
      "Maintenance Cost Ratio %",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income (EBIT)",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Fleet / Newbuild CapEx",
      "Maint / Terminal CapEx",
      "Total Gross CapEx",
      "Asset Disposition Proceeds",
      "Net CapEx",
      "Operating Cash Flow",
      "Free Cash Flow",
      "FCF Conversion %",
      "Fleet NBV",
      "Fleet LTV %",
      "Total Equity",
      "Debt / Equity (x)",
      "Interest Expense",
      "Interest Coverage (x)",
      "Total Debt",
      "Unrestricted Cash",
      "Net Debt",
      "Net Debt / Adj. EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(formatRailSubsectorLabel(s.subsector)),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.coreLeaseTerminalRev, s.currency),
      numCell(s.maintMfgAncillaryRev, s.currency),
      numCell(s.otherRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.coreMixPct),
      intCell(s.begFleetUnits),
      intCell(s.fleetAdded),
      intCell(s.fleetDisposed),
      intCell(s.endFleetUnits),
      pctCell(s.netFleetGrowthPct),
      intCell(s.onHireUnits),
      pctCell(s.fleetUtilPct),
      numCell(s.avgMonthlyLeaseRate, s.currency),
      numCell(s.avgPerDiemRate, s.currency),
      numCell(s.expiringLeaseRate, s.currency),
      numCell(s.renewalLeaseRate, s.currency),
      pctCell(s.renewalRateChangePct),
      intCell(s.teuThroughput),
      intCell(s.terminalCapacityTeu),
      pctCell(s.terminalUtilPct),
      numCell(s.revPerTeu, s.currency),
      intCell(s.intermodalLoads),
      numCell(s.revPerLoad, s.currency),
      numCell(s.begBacklog, s.currency),
      numCell(s.newOrders, s.currency),
      numCell(s.mfgDeliveriesRev, s.currency),
      numCell(s.endBacklog, s.currency),
      decCell(s.bookToBill),
      numCell(s.directFleetTerminalOpex, s.currency),
      numCell(s.maintExpense, s.currency),
      pctCell(s.maintCostRatioPct),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdj, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.fleetNewbuildCapex, s.currency),
      numCell(s.maintTerminalCapex, s.currency),
      numCell(s.totalGrossCapex, s.currency),
      numCell(s.dispositionProceeds, s.currency),
      numCell(s.netCapex, s.currency),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.fleetNbv, s.currency),
      pctCell(s.fleetLtvPct),
      numCell(s.totalEquity, s.currency),
      decCell(s.debtToEquity),
      numCell(s.interestExpense, s.currency),
      decCell(s.interestCoverage),
      numCell(s.totalDebt, s.currency),
      numCell(s.unrestrictedCash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Rail_Audit", rows: auditRows },
    { name: "_Crossfoot_Rail_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v12.1.0 — Export Institutional Clinical Diagnostics, Reference Labs & Molecular Oncology Audit Workbook (.xlsx).
 * Produces 2 clean tabs with live Excel =COUNTA / =COUNTIF KPIs + 54-column period schedule!
 */
export function exportClinicalDiagnosticsLabsAuditXlsx(
  report: DiagAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: string): string => {
    const cleaned = String(s ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?");
    return /^[\s\x00-\x20]*[=+\-@]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };
  const ccy = report.metrics.currency || "USD";
  const numCell = (v: number | undefined, c = ccy): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: c.toUpperCase() === "JPY" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";

  const fmtCheckVal = (val: number | undefined, unit: DiagAuditReport["checks"][number]["unit"], c: string): string => {
    if (val === undefined || !Number.isFinite(val)) return "—";
    if (unit === "PCT") return `${val.toFixed(2)}%`;
    if (unit === "RATIO") return `${val.toFixed(2)}×`;
    if (unit === "DAYS") return `${val.toFixed(1)}d`;
    if (unit === "COUNT") return Math.round(val).toLocaleString("en-US");
    return formatDiagMoney(val, c);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Clinical Diagnostics, Reference Labs & Molecular Oncology Audit", `v${CROSSFOOT_VERSION}`],
    ["Source Workbook", safeText(report.sourceName)],
    ["Evaluated At (UTC)", report.evaluatedAtIso],
    ["Subsector", safeText(report.metrics.subsectorLabel)],
    ["Reporting Currency", safeText(ccy)],
    ["Overall Status", report.overallStatus],
  ];
  if (meta?.clientName) metaRows.push(["Client / Entity", safeText(meta.clientName)]);
  if (meta?.engagementPeriod) metaRows.push(["Engagement Period", safeText(meta.engagementPeriod)]);
  if (meta?.preparedBy) metaRows.push(["Prepared By", safeText(meta.preparedBy)]);
  if (meta?.reviewer) metaRows.push(["Reviewer", safeText(meta.reviewer)]);

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const safeCheckText = (v: string): string => {
    // RT112-15: Verified negative numeric display values from fmtCheckVal (e.g. "-6.00%", "-$250.00M") do NOT get a visible leading apostrophe in inlineStr cells!
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Title", "Expected", "Actual", "Variance", "Detail", "Source Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.title),
      safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann. Factor",
      "YTD/Partial",
      "Routine / Core Testing Rev",
      "Esoteric / Molecular Rev",
      "Other Lab Rev",
      "Total Net Revenue",
      "Esoteric Mix %",
      "Gross Billed Charges",
      "Contractual Allowances",
      "Net Realization %",
      "Requisition Volume",
      "Revenue / Requisition",
      "Test / Assay Volume",
      "Revenue / Test",
      "Tests / Requisition",
      "Commercial Payor %",
      "Medicare / Medicaid %",
      "Client / Patient Payor %",
      "Beg PSC / Centers",
      "Centers Opened",
      "Centers Closed",
      "End PSC / Centers",
      "Net Center Growth %",
      "Cost of Services",
      "Lab Labor Expense",
      "Lab Labor Ratio %",
      "Gross Profit",
      "Gross Margin %",
      "R&D / Assay Expense",
      "R&D Intensity %",
      "Operating Income (EBIT)",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Accounts Receivable",
      "DSO (Days)",
      "Lab Equipment CapEx",
      "Facility / IT CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "Operating Cash Flow",
      "Free Cash Flow",
      "FCF Conversion %",
      "Interest Expense",
      "Interest Coverage (x)",
      "Total Debt",
      "Unrestricted Cash",
      "Net Debt",
      "Net Debt / Adj. EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(formatDiagSubsectorLabel(s.subsector)),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.routineCoreRev, s.currency),
      numCell(s.esotericMolecularRev, s.currency),
      numCell(s.otherLabRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.esotericMixPct),
      numCell(s.grossBilledCharges, s.currency),
      numCell(s.contractualAllowances, s.currency),
      pctCell(s.netRealizationPct),
      intCell(s.requisitionVolume),
      numCell(s.revPerRequisition, s.currency),
      intCell(s.testVolume),
      numCell(s.revPerTest, s.currency),
      decCell(s.testsPerRequisition),
      pctCell(s.commercialPayorPct),
      pctCell(s.govPayorPct),
      pctCell(s.clientPatientPayorPct),
      intCell(s.begPscCenters),
      intCell(s.pscAdded),
      intCell(s.pscClosed),
      intCell(s.endPscCenters),
      pctCell(s.netPscGrowthPct),
      numCell(s.costOfServices, s.currency),
      numCell(s.labLaborExpense, s.currency),
      pctCell(s.labLaborRatioPct),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.rdExpense, s.currency),
      pctCell(s.rdIntensityPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdj, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.accountsReceivable, s.currency),
      decCell(s.dsoDays),
      numCell(s.labEquipCapex, s.currency),
      numCell(s.facilityItCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.interestExpense, s.currency),
      decCell(s.interestCoverage),
      numCell(s.totalDebt, s.currency),
      numCell(s.unrestrictedCash, s.currency),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Diag_Audit", rows: auditRows },
    { name: "_Crossfoot_Diag_Sched", rows: schedRows },
  ]);
}

/**
 * Export Institutional Nuclear Generation, Uranium/SWU Fuel Cycle & Grid Battery Storage (BESS)
 * Audit Workpaper (`_Crossfoot_Nuc_Audit` with live `=COUNTA`/`=COUNTIF` + 56-col `_Crossfoot_Nuc_Sched`).
 */
export function exportNuclearPowerStorageAuditXlsx(
  report: NucAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: Number.isInteger(v) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const ccy = report.metrics.currency || "USD";
  const fmtCheckVal = (v: number | undefined, unit: NucAuditReport["checks"][number]["unit"], c: string): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    if (unit === "RATE") return `${formatNucCurrencySymbol(c)}${v.toFixed(2)}`;
    if (unit === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatNucMoney(v, c);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Nuclear, Uranium/SWU & Grid BESS Audit Workpaper"],
    ["Client / Target", safeText(engagement?.clientName ?? report.sourceName)],
    ["Subsector", safeText(report.metrics.subsectorLabel)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? report.metrics.primaryLatestPeriod ?? "—")],
    ["Prepared By", safeText(engagement?.preparedBy ?? "—")],
    ["Reviewer", safeText(engagement?.reviewer ?? "—")],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
  ];

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary (Live Excel Formulas)", "Count"],
    ["Total Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const safeCheckText = (v: string): string => {
    // RT112-15: Verified negative numeric display values from fmtCheckVal (e.g. "-6.00%", "-$250.00M") do NOT get a visible leading apostrophe in inlineStr cells!
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Title", "Expected", "Actual", "Variance", "Detail", "Source Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.title),
      safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Subsector",
      "Ann. Factor",
      "YTD/Partial",
      "Nuclear Gen / PPA Rev",
      "Uranium Fuel Rev",
      "SWU Enrichment Rev",
      "Grid BESS Storage Rev",
      "Other Power Rev",
      "Total Revenue",
      "Core Nuclear/Power Mix %",
      "Installed Capacity (MW)",
      "Capacity Factor %",
      "Net Generation (MWh)",
      "Realized Power Price (/MWh)",
      "Nuclear PTC / ZEC Credits",
      "Uranium Volume (lbs)",
      "Realized Uranium Price (/lb)",
      "SWU Volume",
      "Realized SWU Price (/SWU)",
      "BESS Deployed (GWh)",
      "BESS Price (/kWh)",
      "Beg Backlog",
      "New Orders",
      "End Backlog",
      "Book-to-Bill (x)",
      "Fuel Cost (/MWh)",
      "Non-Fuel O&M (/MWh)",
      "Total Gen Cost (/MWh)",
      "Direct Gen Cost",
      "Cost of Power & Fuel",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income (EBIT)",
      "D&A",
      "EBITDA Adjustments",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Maint / Refuel CapEx",
      "Growth / BESS / SMR CapEx",
      "Total CapEx",
      "CapEx Intensity %",
      "Operating Cash Flow",
      "Free Cash Flow",
      "FCF Conversion %",
      "NDT Fair Value",
      "ARO Liability",
      "NDT / ARO Coverage %",
      "Net Underfunded ARO",
      "Contracted PPA Mix %",
      "Merchant Spot Mix %",
      "Interest Coverage (x)",
      "Net Debt",
      "Net Debt / Adj. EBITDA",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      safeText(formatNucSubsectorLabel(s.subsector)),
      decCell(s.annualizationFactor),
      s.isYtdOrPartial ? "Yes" : "No",
      numCell(s.nuclearGenRev, s.currency),
      numCell(s.uraniumFuelRev, s.currency),
      numCell(s.swuEnrichmentRev, s.currency),
      numCell(s.bessStorageRev, s.currency),
      numCell(s.otherPowerRev, s.currency),
      numCell(s.totalRevenue, s.currency),
      pctCell(s.coreNuclearPowerMixPct),
      intCell(s.installedCapacityMw),
      pctCell(s.capacityFactorPct),
      intCell(s.netGenerationMwh),
      decCell(s.realizedPowerPricePerMwh),
      numCell(s.ptcZecCredits, s.currency),
      intCell(s.uraniumVolumeLbs),
      decCell(s.realizedUraniumPricePerLb),
      intCell(s.swuVolume),
      decCell(s.realizedSwuPrice),
      decCell(s.bessDeployedGwh),
      decCell(s.bessPricePerKwh),
      numCell(s.begBacklog, s.currency),
      numCell(s.newOrders, s.currency),
      numCell(s.endBacklog, s.currency),
      decCell(s.bookToBillRatio),
      decCell(s.fuelCostPerMwh),
      decCell(s.omCostPerMwh),
      decCell(s.totalGenCostPerMwh),
      numCell(s.directGenCost, s.currency),
      numCell(s.costOfPowerFuel, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciationAmort, s.currency),
      numCell(s.ebitdaAdj, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.maintRefuelCapex, s.currency),
      numCell(s.growthBessCapex, s.currency),
      numCell(s.totalCapex, s.currency),
      pctCell(s.capexIntensityPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.freeCashFlow, s.currency),
      pctCell(s.fcfConversionPct),
      numCell(s.ndtFairValue, s.currency),
      numCell(s.aroLiability, s.currency),
      pctCell(s.ndtCoveragePct),
      numCell(s.netUnderfundedAro, s.currency),
      pctCell(s.contractedPpaMixPct),
      pctCell(s.merchantSpotMixPct),
      decCell(s.interestCoverage),
      numCell(s.netDebt, s.currency),
      decCell(s.netDebtToEbitda),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Nuc_Audit", rows: auditRows },
    { name: "_Crossfoot_Nuc_Sched", rows: schedRows },
  ]);
}

/**
 * v12.3.0: Export Institutional Cross-Pillar Consistency & Contradiction Workpaper
 * (`_Crossfoot_XPillar_Audit` with live `=COUNTA`/`=COUNTIF` + 18-col `_Crossfoot_XPillar_Matrix`).
 */
export function exportCrossPillarConsistencyXlsx(
  report: CrossPillarConsistencyReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const safeCheckText = (v: string): string => {
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const fmtVal = (v: number | string | undefined, unit: CrossPillarConsistencyReport["checks"][number]["unit"], ccy: string): string => {
    if (v === undefined) return "—";
    if (typeof v === "string") return v;
    if (!Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    return formatCrossPillarMoney(v, ccy);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Cross-Pillar Consistency & Contradiction Workpaper"],
    ["Client / Target", safeText(engagement?.clientName ?? report.sourceName)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? "—")],
    ["Active Pillars Harvested", { value: report.activePillarsHarvested, styleIdx: 8 }],
    ["Prepared By", safeText(engagement?.preparedBy ?? "—")],
    ["Reviewer", safeText(engagement?.reviewer ?? "—")],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["Overall Status", safeText(report.overallStatus)],
    ["Scale Drift / Currency Alerts", safeText(`${report.scaleDriftCount} Scale Drift · ${report.currencyConflictCount} Currency Conflicts`)],
  ];

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["Cross-Pillar Summary (Live Excel Formulas)", "Count"],
    ["Total Cross-Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Ties", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Contradictions", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Period", "Metric", "Kind", "Status", "Severity", "Pillar A", "Value A", "Pillar B", "Value B", "Variance", "Detail"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.period),
      safeText(c.metricName),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.severity),
      safeText(c.pillarA),
      safeCheckText(fmtVal(c.valueA, c.unit, c.currency)),
      safeText(c.pillarB),
      safeCheckText(fmtVal(c.valueB, c.unit, c.currency)),
      safeCheckText(fmtVal(c.variance, c.unit, c.currency)),
      safeText(c.detail),
    ]),
  ];

  const matrixRows: SimpleSheetInput["rows"] = [
    [
      "Pillar ID",
      "Pillar Name",
      "Period",
      "Currency",
      "Total Revenue",
      "Gross Profit",
      "Gross Margin %",
      "Operating Income (EBIT)",
      "Adj. EBITDA",
      "Adj. EBITDA Margin %",
      "Operating Cash Flow",
      "Total CapEx",
      "Free Cash Flow",
      "Total Debt",
      "Unrestricted Cash",
      "Net Debt",
      "Interest Expense",
      "Net Leverage (x)",
      "Interest Coverage (x)",
    ],
    ...report.snapshots.map((s) => [
      safeText(s.pillarId),
      safeText(s.pillarName),
      safeText(s.normPeriod),
      safeText(s.currency),
      numCell(s.totalRevenue, s.currency),
      numCell(s.grossProfit, s.currency),
      pctCell(s.grossMarginPct),
      numCell(s.operatingIncome, s.currency),
      numCell(s.adjEbitda, s.currency),
      pctCell(s.adjEbitdaMarginPct),
      numCell(s.operatingCashFlow, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.freeCashFlow, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.cash, s.currency),
      numCell(s.netDebt, s.currency),
      numCell(s.interestExpense, s.currency),
      decCell(s.netLeverageX),
      decCell(s.interestCoverageX),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_XPillar_Audit", rows: auditRows },
    { name: "_Crossfoot_XPillar_Matrix", rows: matrixRows },
  ]);
}

/**
 * v12.4.0: Export Institutional Quality of Earnings (QoE), Beneish M-Score, Altman Z/Z'' & Add-Back Creep Workpaper
 * (`_Crossfoot_QoE_Audit` with live `=COUNTA`/`=COUNTIF` + 28-col `_Crossfoot_QoE_Sched`).
 */
export function exportQoeForensicsAuditXlsx(
  report: QoeForensicsReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };
  const safeCheckText = (v: string): string => {
    if (/^-(?:(?:US|C|A|NZ|MX|R|S|HK)\$|CN¥|CHF\s|[A-Z]{3}\s|[$€£¥₹])?[\d,]+(?:\.\d+)?(?:[%×KMB])?$/.test(v)) return v;
    return safeText(v);
  };
  const numCell = (v: number | undefined, ccy: string): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: ccy === "JPY" || ccy === "KRW" ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const decCell = (v: number | undefined): SimpleCellInput | string =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const ccy = report.metrics.currency || "USD";
  const fmtVal = (v: number | undefined, u: QoeForensicsReport["checks"][number]["unit"], c: string): string => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return `${v.toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}×`;
    if (u === "SCORE") return v.toFixed(2);
    return formatQoeMoney(v, c);
  };

  const m = report.metrics;
  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Quality of Earnings (QoE), Beneish M-Score & Altman Z Workpaper"],
    ["Client / Target", safeText(engagement?.clientName ?? report.sourceName)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? m.primaryLatestPeriod ?? "—")],
    ["Prepared By", safeText(engagement?.preparedBy ?? "—")],
    ["Reviewer", safeText(engagement?.reviewer ?? "—")],
    ["Engine Version", `Crossfoot v${CROSSFOOT_VERSION}`],
    ["QoE Score / Grade", safeText(`${m.qoeScore}/100 (Grade ${m.qoeGrade}) · ${report.overallStatus}`)],
    ["Latest M-Score / Z-Score", safeText(`M=${m.latestBeneishMScore !== undefined ? m.latestBeneishMScore.toFixed(2) : "—"} (${m.latestBeneishZone ?? "—"}) · Z=${m.latestAltmanZScore !== undefined ? m.latestAltmanZScore.toFixed(2) : "—"} (${m.latestAltmanZone ?? "—"})`)],
  ];

  const headerRowNum = metaRows.length + 8;
  const firstDataRow = headerRowNum + 1;
  const lastDataRow = firstDataRow + report.checks.length - 1;
  const hasChecks = report.checks.length > 0;
  const kpiRows: SimpleSheetInput["rows"] = [
    [],
    ["QoE Summary (Live Excel Formulas)", "Count"],
    ["Total QoE Checks", hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["PASS Checks", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["WARNING Watches", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    ["FAIL Red Flags", hasChecks ? { formula: `=COUNTIF(E${firstDataRow}:E${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 }],
    [],
  ];

  const auditRows: SimpleSheetInput["rows"] = [
    ...metaRows,
    ...kpiRows,
    ["Check ID", "Sheet", "Period", "Check Kind", "Status", "Severity", "Title", "Threshold", "Actual", "Detail", "Cells"],
    ...report.checks.map((c) => [
      safeText(c.id),
      safeText(c.sheetName),
      safeText(c.period),
      safeText(c.kind),
      safeText(c.status),
      safeText(c.severity),
      safeText(c.title),
      safeCheckText(fmtVal(c.expectedValue, c.unit, c.currency || ccy)),
      safeCheckText(fmtVal(c.actualValue, c.unit, c.currency || ccy)),
      safeText(c.detail),
      safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ")),
    ]),
  ];

  const mMap = new Map(report.beneishHistory.map((b) => [b.period, b]));
  const zMap = new Map(report.altmanHistory.map((a) => [a.period, a]));

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Currency",
      "Revenue",
      "COGS",
      "Gross Profit",
      "SG&A",
      "Operating Income",
      "D&A",
      "EBITDA Add-Backs",
      "Adj. EBITDA",
      "Net Income",
      "Operating Cash Flow",
      "CapEx",
      "Free Cash Flow",
      "Accounts Receivable",
      "Inventory",
      "Current Assets",
      "Net PP&E",
      "Total Assets",
      "Current Liabilities",
      "Total Liabilities",
      "Add-Back Load %",
      "CFO / EBITDA %",
      "Sloan Accruals %",
      "CapEx / D&A (x)",
      "Beneish M-Score",
      "Altman Z / Z''",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      safeText(s.currency),
      numCell(s.revenue, s.currency),
      numCell(s.cogs, s.currency),
      numCell(s.grossProfit, s.currency),
      numCell(s.sga, s.currency),
      numCell(s.operatingIncome, s.currency),
      numCell(s.depreciation, s.currency),
      numCell(s.ebitdaAdj, s.currency),
      numCell(s.adjEbitda, s.currency),
      numCell(s.netIncome, s.currency),
      numCell(s.cfo, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      numCell(s.accountsReceivable, s.currency),
      numCell(s.inventory, s.currency),
      numCell(s.currentAssets, s.currency),
      numCell(s.netPpe, s.currency),
      numCell(s.totalAssets, s.currency),
      numCell(s.currentLiabilities, s.currency),
      numCell(s.totalLiabilities, s.currency),
      pctCell(s.addBackLoadPct),
      pctCell(s.cfoToEbitdaPct),
      pctCell(s.sloanAccrualPct),
      decCell(s.capexToDaRatio),
      decCell(mMap.get(s.period)?.mScore),
      decCell(zMap.get(s.period)?.zScore),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_QoE_Audit", rows: auditRows },
    { name: "_Crossfoot_QoE_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v12.5.0: Export Institutional 13-Week Direct Cash Flow & Liquidity Runway Audit Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` Audit Tab + 25-Column Weekly/Monthly Liquidity Schedule Tab).
 */
export function exportLiquidityRunwayAuditXlsx(
  report: LiquidityRunwayReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const safeCheckText = (s: string): string => {
    const str = s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    if (/^-(?:[$€£¥₹]|C\$|A\$|HK\$|[A-Z]{3}\s)?\d[\d,.]*(?:[KMB]|%|×|x| wks| mos)?$/.test(str)) return str;
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const uLabel = m.cadence === "WEEKLY" ? "wks" : "mos";
  const ccy = m.currency || "USD";
  const fmtMoney = (v: number | undefined, c: string) => (v !== undefined && Number.isFinite(v) ? formatLiquidityMoney(v, c) : "—");
  const fmtCheckVal = (v: number | undefined, u: LiquidityRunwayReport["checks"][number]["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return `${v.toFixed(2)}%`;
    if (u === "WEEKS") return `${v.toFixed(1)} ${uLabel}`;
    if (u === "RATIO") return `${v.toFixed(2)}×`;
    return formatLiquidityMoney(v, c);
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional 13-Week Direct Cash Flow & Liquidity Runway Audit (v${CROSSFOOT_VERSION})`],
    ["Source / Target", safeText(engagement?.clientName || report.sourceName)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? `${m.cadence} (${m.periodCount} ${uLabel}) · Currency ${ccy}`)],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Liquidity Score & Grade", safeText(`${m.liquidityScore}/100 (${m.liquidityGrade}) · Going-Concern Risk: ${m.goingConcernRisk}`)],
    ["Trough Liquidity", m.minTotalLiquidity !== undefined ? safeText(`${fmtMoney(m.minTotalLiquidity, ccy)} (${m.minTotalLiquidityPeriod})`) : "—"],
    ["Cash Runway", m.impliedRunwayPeriods === undefined ? "—" : !Number.isFinite(m.impliedRunwayPeriods) ? "Cash-Generative (∞)" : `${m.impliedRunwayPeriods.toFixed(1)} ${uLabel}`],
    ["Downside Stress (-15% / -25%)", safeText(`${fmtMoney(m.downside15MinLiquidity, ccy)} / ${fmtMoney(m.severe25MinLiquidity, ccy)}`)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Liquidity Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      report.overallStatus,
    ],
    [
      "PASS Checks",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "WATCH Checks",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "FAIL Checks",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Period", "Check Title", "Expected / Floor", "Actual", "Variance", "Status", "Severity", "Source Refs", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.period),
    safeText(c.title),
    safeCheckText(fmtCheckVal(c.expectedValue, c.unit, c.currency || ccy)),
    safeCheckText(fmtCheckVal(c.actualValue, c.unit, c.currency || ccy)),
    safeCheckText(fmtCheckVal(c.variance, c.unit, c.currency || ccy)),
    c.status,
    c.severity,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const auditRows: SimpleSheetInput["rows"] = [...metaRows, ...summaryRows, ...checkRows];

  const numCell = (v: number | undefined, rowCcy: string): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW)$/i.test(rowCcy) ? 8 : 5 } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Sheet",
      "Period",
      "Cadence",
      "Currency",
      "Beginning Cash",
      "Total Receipts",
      "Receipt Sub-Lines",
      "Total Disbursements",
      "Disb Sub-Lines",
      "Net Operating CF",
      "Financing CF",
      "Debt Maturity",
      "Ending Cash",
      "Implied Ending Cash",
      "Revolver Commitment",
      "Borrowing Base",
      "Revolver Drawn",
      "Letters of Credit",
      "Revolver Availability",
      "Total Liquidity",
      "Min Cash Covenant",
      "Min Liquidity Covenant",
      "Past-Due AP",
      "Stress -15% Liquidity",
      "Stress -25% Liquidity",
    ],
    ...report.schedule.map((s) => [
      safeText(s.sheetName),
      safeText(s.period),
      s.cadence,
      safeText(s.currency),
      numCell(s.beginningCash, s.currency),
      numCell(s.totalReceipts, s.currency),
      numCell(s.receiptSubLinesSum, s.currency),
      numCell(s.totalDisbursements, s.currency),
      numCell(s.disbursementSubLinesSum, s.currency),
      numCell(s.netOperatingCashFlow, s.currency),
      numCell(s.financingCashFlow, s.currency),
      numCell(s.debtServiceMaturity, s.currency),
      numCell(s.endingCash, s.currency),
      numCell(s.impliedEndingCash, s.currency),
      numCell(s.revolverCommitment, s.currency),
      numCell(s.borrowingBase, s.currency),
      numCell(s.revolverDrawn, s.currency),
      numCell(s.lettersOfCredit, s.currency),
      numCell(s.revolverAvailability, s.currency),
      numCell(s.totalLiquidity, s.currency),
      numCell(s.minCashCovenant, s.currency),
      numCell(s.minLiquidityCovenant, s.currency),
      numCell(s.pastDueAp, s.currency),
      numCell(s.stressDownside15Liquidity, s.currency),
      numCell(s.stressSevere25Liquidity, s.currency),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_13W_Audit", rows: auditRows },
    { name: "_Crossfoot_13W_Sched", rows: schedRows },
  ]);
}

/**
 * Crossfoot v12.6.0: Export Institutional Board Deck & Earnings Release Narrative Fact-Check Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` Fact-Check Register + Authoritative Model Truth Reference Tab).
 */
export function exportNarrativeFactCheckXlsx(
  report: NarrativeFactCheckReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const safeCheckText = (s: string): string => {
    const str = s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    if (/^[+-](?:[$€£¥₹]|C\$|A\$|HK\$|[A-Z]{3}\s)?\d[\d,.]*(?:[KMB]|%|×|x| pp| bps)?$/.test(str)) return str;
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmt = (v: number | undefined, u: NarrativeFactCheckReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "BPS") return `${v >= 0 ? "+" : ""}${v.toFixed(0)} bps`;
    return `${sgn}${formatFactCheckMoney(v, c)}`;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Narrative-to-Model Fact-Check Workpaper (v${CROSSFOOT_VERSION})`],
    ["Authoritative Model", safeText(engagement?.clientName || report.sourceName)],
    ["Narrative Document", safeText(report.narrativeSourceName)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? m.primaryPeriod ?? "—")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Fact-Check Integrity Score", safeText(`${m.factCheckScore}/100 (Grade ${m.factCheckGrade}) · ${report.overallStatus}`)],
    ["Claim Breakdown", safeText(`${m.verifiedPass} Verified · ${m.contradictionsFail} Contradictions · ${m.unverifiedWatch} Unsubstantiated (${m.totalClaims} Total)`)],
    ["Evaluated At", report.evaluatedAtIso],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Fact-Check Summary Metric", "Live Formula", "Status"],
    [
      "Total Narrative Claims Checked",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      report.overallStatus,
    ],
    [
      "Verified (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Unsubstantiated (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Contradictions (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Claim ID", "Source", "Period", "Metric", "Narrative Quote", "Claimed Value", "Model Truth", "Variance", "Status", "Severity", "Model Refs", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.sourceLocation),
    safeText(c.period),
    safeText(c.metricLabel),
    safeText(c.claimText),
    safeCheckText(fmt(c.claimedValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.modelValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    c.status,
    c.severity,
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined, rowCcy: string): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW)$/i.test(rowCcy) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const truthRows: SimpleSheetInput["rows"] = [
    [
      "Period",
      "Currency",
      "Revenue",
      "Gross Profit",
      "Operating Income",
      "Adj. EBITDA",
      "Net Income",
      "CFO",
      "CapEx",
      "FCF",
      "Cash",
      "Total Debt",
      "Net Debt",
      "Interest Expense",
      "ARR",
      "Gross Margin %",
      "Op Margin %",
      "EBITDA Margin %",
      "Net Margin %",
      "FCF Margin %",
      "Net Leverage (x)",
      "Total Leverage (x)",
      "Interest Coverage (x)",
    ],
    ...report.modelTruth.map((s) => [
      safeText(s.period),
      safeText(s.currency),
      numCell(s.revenue, s.currency),
      numCell(s.grossProfit, s.currency),
      numCell(s.operatingIncome, s.currency),
      numCell(s.adjEbitda, s.currency),
      numCell(s.netIncome, s.currency),
      numCell(s.cfo, s.currency),
      numCell(s.capex, s.currency),
      numCell(s.fcf, s.currency),
      numCell(s.cash, s.currency),
      numCell(s.totalDebt, s.currency),
      numCell(s.netDebt, s.currency),
      numCell(s.interestExpense, s.currency),
      numCell(s.arr, s.currency),
      pctCell(s.grossMarginPct),
      pctCell(s.opMarginPct),
      pctCell(s.ebitdaMarginPct),
      pctCell(s.netMarginPct),
      pctCell(s.fcfMarginPct),
      s.netLeverageX !== undefined && Number.isFinite(s.netLeverageX) ? { value: s.netLeverageX, styleIdx: 5 } : "—",
      s.totalLeverageX !== undefined && Number.isFinite(s.totalLeverageX) ? { value: s.totalLeverageX, styleIdx: 5 } : "—",
      s.interestCoverageX !== undefined && Number.isFinite(s.interestCoverageX) ? { value: s.interestCoverageX, styleIdx: 5 } : "—",
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_FactCheck", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_ModelTruth", rows: truthRows },
  ]);
}

/**
 * Crossfoot v12.7.0 — ALL-TIME HISTORIC 1,400 CANONICAL FUNCTIONS:
 * Export Institutional LBO Returns, Sources & Uses, Leverage & PE Value Creation Attribution Bridge Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` `_Crossfoot_LBO_Audit` + `_Crossfoot_LBO_Bridge` Summary & Attribution Tab).
 */
export function exportLboReturnsAuditXlsx(
  report: LboReturnsReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const safeCheckText = (s: string): string => {
    const str = s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
    if (/^[+-](?:[$€£¥₹]|C\$|A\$|HK\$|[A-Z]{3}\s)?\d[\d,.]*(?:[KMB]|%|×|x| pp| yrs)?$/.test(str)) return str;
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtFin = (v: number | undefined, d: number, suffix: string) =>
    v !== undefined && Number.isFinite(v) ? `${v.toFixed(d)}${suffix}` : "—";
  const fmt = (v: number | undefined, u: LboReturnsReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    return `${sgn}${formatLboMoney(v, c)}`;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional LBO Returns & PE Value Creation Attribution Workpaper (v${CROSSFOOT_VERSION})`],
    ["Deal / Target", safeText(engagement?.clientName || report.sourceName)],
    ["Period / Hold Horizon", safeText(engagement?.engagementPeriod ?? (m.holdYears !== undefined && Number.isFinite(m.holdYears) ? `${m.holdYears.toFixed(1)}-Year Hold` : "—"))],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["LBO Audit Score", safeText(`${m.lboScore}/100 (Grade ${m.lboGrade}) · ${report.overallStatus}`)],
    ["Sponsor Returns Proof", safeText(`MOIC ${fmtFin(m.impliedMoic, 2, "×")} (Reported: ${fmtFin(m.reportedMoic, 2, "×")}) · IRR ${fmtFin(m.impliedIrrPct, 2, "%")} (Reported: ${fmtFin(m.reportedIrrPct, 2, "%")})`)],
    ["Entry / Exit Leverage", safeText(`Entry ${fmtFin(m.entryLeverageX, 2, "×")} EBITDA${m.exitLeverageX !== undefined && Number.isFinite(m.exitLeverageX) ? ` · Exit ${m.exitLeverageX.toFixed(2)}×` : ""}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["LBO Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total LBO Checks Evaluated",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(H${firstDataRow}:H${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.title),
    safeCheckText(fmt(c.expectedValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.actualValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW)$/i.test(ccy) ? 8 : 5 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const multCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const b = report.bridge;
  const impliedSharePct = b && b.totalEquityGain > 0 ? (b.impliedTotalGain / b.totalEquityGain) * 100 : undefined;
  const bridgeRows: SimpleSheetInput["rows"] = [
    ["Metric / Value Creation Pillar", "Amount / Value", "Share of Total Gain (%)", "Currency / Unit"],
    ["Total Sources", numCell(m.totalSources), "—", safeText(ccy)],
    ["Total Uses", numCell(m.totalUses), "—", safeText(ccy)],
    ["Entry EBITDA", numCell(m.entryEbitda), "—", safeText(ccy)],
    ["Entry EV / EBITDA Multiple", multCell(m.entryMultipleX), "—", "x"],
    ["Entry Enterprise Value (EV)", numCell(m.entryEv), "—", safeText(ccy)],
    ["Entry Debt", numCell(m.entryDebt), "—", safeText(ccy)],
    ["Entry Cash", numCell(m.entryCash), "—", safeText(ccy)],
    ["Entry Net Debt", numCell(m.entryNetDebt), "—", safeText(ccy)],
    ["Sponsor Entry Equity Check", numCell(m.sponsorEntryEquity), "—", safeText(ccy)],
    ["Management Rollover Equity", numCell(m.rolloverEquity), "—", safeText(ccy)],
    ["Total Entry Equity", numCell(m.totalEntryEquity), "—", safeText(ccy)],
    ["Transaction & Financing Fees", numCell(m.transactionFees), "—", safeText(ccy)],
    ["Entry Gross Leverage (Debt / Entry EBITDA)", multCell(m.entryLeverageX), "—", "x"],
    ["Entry Net Leverage (Net Debt / Entry EBITDA)", multCell(m.entryNetLeverageX), "—", "x"],
    ["Exit EBITDA", numCell(m.exitEbitda), "—", safeText(ccy)],
    ["Exit EV / EBITDA Multiple", multCell(m.exitMultipleX), "—", "x"],
    ["Exit Enterprise Value (EV)", numCell(m.exitEv), "—", safeText(ccy)],
    ["Exit Debt", numCell(m.exitDebt), "—", safeText(ccy)],
    ["Exit Cash", numCell(m.exitCash), "—", safeText(ccy)],
    ["Exit Net Debt", numCell(m.exitNetDebt), "—", safeText(ccy)],
    ["Exit Leverage (Net Debt / Exit EBITDA)", multCell(m.exitLeverageX), "—", "x"],
    ["Total Exit Equity Value", numCell(m.exitEquity), "—", safeText(ccy)],
    ["Sponsor Exit Proceeds", numCell(m.sponsorExitProceeds), "—", safeText(ccy)],
    ["Interim Sponsor Dividends / Recaps", numCell(m.interimDividends), "—", safeText(ccy)],
    ["Management Incentive Plan (MIP / Promote)", numCell(m.mipPromote), "—", safeText(ccy)],
    ["Cumulative FCF / CFADS", numCell(m.cumulativeFcf), "—", safeText(ccy)],
    ["Hold Period (Years)", multCell(m.holdYears), "—", "Years"],
    ["Implied Sponsor MOIC", multCell(m.impliedMoic), "—", "x"],
    ["Reported Sponsor MOIC", multCell(m.reportedMoic), "—", "x"],
    ["Implied Sponsor IRR", pctCell(m.impliedIrrPct), "—", "%"],
    ["Reported Sponsor IRR", pctCell(m.reportedIrrPct), "—", "%"],
    [],
    ["PE Value Creation Attribution Bridge", "Equity Value Created", "Share of Equity Gain", "Notes"],
    ["1. EBITDA Growth (ΔEBITDA × Entry Multiple)", numCell(b?.ebitdaGrowthValue), pctCell(b?.ebitdaGrowthSharePct), "Operational earnings growth"],
    ["2. Multiple Expansion (Exit EBITDA × ΔMultiple)", numCell(b?.multipleExpansionValue), pctCell(b?.multipleExpansionSharePct), "Valuation multiple re-rating"],
    ["3. Deleveraging & Cash Generation (Entry − Exit Net Debt + Divs − MIP)", numCell(b?.deleveragingAndCashValue), pctCell(b?.deleveragingSharePct), "FCF debt paydown & recaps"],
    ["4. Transaction & Financing Fees Drag", numCell(b?.transactionFeesDragValue), pctCell(b?.transactionFeesSharePct), "Entry deal fees funded by deal capital"],
    ["Implied Total Equity Value Created (Sum of Pillars)", numCell(b?.impliedTotalGain), pctCell(impliedSharePct), "EBITDA + Multiple + Deleveraging + Fees"],
    ["Actual Total Equity Value Created (Exit + Divs − Entry Equity)", numCell(b?.totalEquityGain), "—", "Observed equity gain"],
    ["Unexplained Bridge Plug (Actual − Implied)", numCell(b?.unexplainedPlug), "—", "Must tie to $0 (within materiality)"],
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_LBO_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_LBO_Bridge", rows: bridgeRows },
  ]);
}

/**
 * Crossfoot v12.8.0 (1,410 CANONICAL FUNCTIONS):
 * Export Institutional Public Trading Comps, Precedent M&A Transactions & Football-Field Valuation Matrix Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` `_Crossfoot_Comps_Audit` + `_Crossfoot_Comps_Matrix` Peer & Football-Field Tab).
 */
export function exportCompsFootballFieldAuditXlsx(
  report: CompsFootballFieldReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n＝＋－＠]|\s+[=+\-@＝＋－＠])/.test(str) ? `'${str}` : str;
  };
  const safeCheckText = (s: string): string => {
    const str = s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n＝＋－＠]|\s+[=+\-@＝＋－＠])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtFin = (v: number | undefined, d: number, suffix: string) =>
    v !== undefined && Number.isFinite(v) ? `${v.toFixed(d)}${suffix}` : "—";
  const fmt = (v: number | undefined, u: CompsFootballFieldReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatCompsPrice(v, c)}`;
    return `${sgn}${formatCompsMoney(v, c)}`;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Public Comps, Precedent M&A & Football-Field Workpaper (v${CROSSFOOT_VERSION})`],
    ["Client / Deal", safeText(engagement?.clientName || report.sourceName)],
    ["Period / Scope", safeText(engagement?.engagementPeriod ?? "Trading Comps & Valuation Matrix")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Comps Audit Score", safeText(`${m.compsScore}/100 (Grade ${m.compsGrade}) · ${report.overallStatus}`)],
    ["Coverage", safeText(`${m.peerCount} Trading Peers · ${m.precedentCount} Precedent Deals · ${m.footballFieldCount} Football-Field Bars`)],
    ["Peer Medians", safeText(`EV/EBITDA ${fmtFin(m.medianEvToEbitda, 2, "×")} · EV/Rev ${fmtFin(m.medianEvToRev, 2, "×")} · P/E ${fmtFin(m.medianPe, 1, "×")} · Control Prem ${fmtFin(m.medianControlPremiumPct, 1, "%")}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Comps Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Comps & Valuation Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Entity / Method", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.entityName),
    safeText(c.title),
    safeCheckText(fmt(c.expectedValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.actualValue, c.unit, c.currency || ccy, false)),
    safeCheckText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined, rowCcy = ccy): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW)$/i.test(rowCcy) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const multCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const matrixRows: SimpleSheetInput["rows"] = [
    ["Sheet", "Company / Deal", "Type", "Currency", "Share Price", "Unaffected Price", "Offer Price", "Market Cap", "Total Debt", "Preferred Stock", "Minority Interest", "Cash", "Enterprise Value", "Revenue", "EBITDA", "EBIT", "Net Income", "EPS", "EV / Rev", "EV / EBITDA", "EV / EBIT", "P / E", "Control Prem %"],
    ...report.peers.map((p) => [
      safeText(p.sheetName),
      safeText(p.name),
      p.isPrecedent ? "Precedent M&A" : "Public Peer",
      safeText(p.currency || ccy),
      decCell(p.sharePrice),
      decCell(p.unaffectedPrice),
      decCell(p.offerPrice),
      numCell(p.marketCap, p.currency || ccy),
      numCell(p.totalDebt, p.currency || ccy),
      numCell(p.preferredStock, p.currency || ccy),
      numCell(p.minorityInterest, p.currency || ccy),
      numCell(p.cash, p.currency || ccy),
      numCell(p.enterpriseValue, p.currency || ccy),
      numCell(p.revenue, p.currency || ccy),
      numCell(p.ebitda, p.currency || ccy),
      numCell(p.ebit, p.currency || ccy),
      numCell(p.netIncome, p.currency || ccy),
      decCell(p.eps),
      multCell(p.evToRev),
      multCell(p.evToEbitda),
      multCell(p.evToEbit),
      multCell(p.peRatio),
      pctCell(p.controlPremiumPct),
    ]),
    [],
    ["Football-Field Valuation Matrix", "Sheet", "Currency", "Unit", "Low", "Midpoint", "High"],
    ...report.footballField.map((f) => {
      // RT118-18: Never truncate JPY/KRW PRICE or MULTIPLE Football-Field bars to integers!
      const ffCell = (v: number | undefined) => (f.unit === "MONEY" ? numCell(v, f.currency || ccy) : decCell(v));
      return [
        safeText(f.methodology),
        safeText(f.sheetName),
        safeText(f.currency || ccy),
        safeText(f.unit),
        ffCell(f.low),
        ffCell(f.midpoint),
        ffCell(f.high),
      ];
    }),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Comps_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_Comps_Matrix", rows: matrixRows },
  ]);
}

/**
 * Crossfoot v12.9.0 (1,420 CANONICAL FUNCTIONS):
 * Export Institutional Venture & Growth-Equity Liquidation Preference & Exit Waterfall Audit Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` `_Crossfoot_WF_Audit` + `_Crossfoot_WF_Stack` Tranche Payout & Simulation Tab).
 */
export function exportWaterfallExitAuditXlsx(
  report: WaterfallExitReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    // RT119-22 + RT119-25: Strip BiDi U+061C & U+00AD, slice BEFORE stripping lone surrogates so slicing never bisects a valid pair!
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000)
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
    return /^(?:[=+\-@\t\r\n＝＋－＠]|\s+[=+\-@＝＋－＠])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmt = (v: number | undefined, u: WaterfallExitReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatWaterfallPrice(v, c)}`;
    if (u === "SHARES") return `${sgn}${Math.round(v).toLocaleString("en-US")}`;
    return `${sgn}${formatWaterfallMoney(v, c)}`;
  };
  const overhangStr = m.preferenceOverhangPct !== undefined && Number.isFinite(m.preferenceOverhangPct)
    ? `${m.preferenceOverhangPct.toFixed(1)}%`
    : "—";
  const commonShareStr = m.commonProceedsSharePct !== undefined && Number.isFinite(m.commonProceedsSharePct)
    ? `${m.commonProceedsSharePct.toFixed(1)}%`
    : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Liquidation Preference & Exit Waterfall Workpaper (v${CROSSFOOT_VERSION})`],
    ["Company / Deal", safeText(engagement?.clientName || report.sourceName)],
    ["Exit Scenario", safeText(engagement?.engagementPeriod ?? "Exit Proceeds Waterfall")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Waterfall Audit Score", safeText(`${m.waterfallScore}/100 (Grade ${m.waterfallGrade}) · ${report.overallStatus}`)],
    ["Exit & Preference Stack", safeText(`Exit ${m.totalExitProceeds !== undefined && Number.isFinite(m.totalExitProceeds) ? formatWaterfallMoney(m.totalExitProceeds, ccy) : "—"} · Pref Stack ${m.totalLiquidationPreference !== undefined && Number.isFinite(m.totalLiquidationPreference) ? formatWaterfallMoney(m.totalLiquidationPreference, ccy) : "—"} (${overhangStr})`)],
    ["Tranches & Common Share", safeText(`${m.trancheCount} Classes (${m.preferredTrancheCount} Preferred) · Common Share ${commonShareStr}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Waterfall Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Waterfall Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Tranche", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.trancheName),
    safeText(c.title),
    safeText(fmt(c.expectedValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.actualValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined, rowCcy = ccy): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(rowCcy) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const ppsCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 9 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";
  const intCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 8 } : "—";

  const stackRows: SimpleSheetInput["rows"] = [
    ["Tranche / Class", "Type", "Seniority", "Liq Mult", "Participating", "Cap (x)", "Invested Capital", "Stated Preference", "FD Shares", "Ownership %", "Reported Proceeds", "Exact Simulated Proceeds", "Reported MOIC", "Implied MOIC", "Reported PPS", "Implied Exit PPS"],
    ...report.tranches.map((t) => [
      safeText(t.name),
      t.isCommon ? "Common" : "Preferred",
      t.isCommon ? "Junior" : `Tier ${t.seniorityRank}`,
      decCell(t.liquidationMultipleX),
      t.participating ? "Yes" : "No",
      decCell(t.participationCapX),
      numCell(t.investedCapital, t.currency),
      numCell(t.statedPreference, t.currency),
      intCell(t.shares),
      pctCell(t.ownershipPct),
      numCell(t.reportedProceeds, t.currency),
      numCell(t.simulatedProceeds, t.currency),
      decCell(t.reportedMoic),
      decCell(t.impliedMoic),
      ppsCell(t.reportedPps),
      ppsCell(t.impliedPps),
    ]),
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_WF_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_WF_Stack", rows: stackRows },
  ]);
}

/**
 * Crossfoot v13.0.0 (LANDMARK 1,430 CANONICAL FUNCTIONS):
 * Export Institutional Sum-of-the-Parts (SOTP) Conglomerate Valuation & HoldCo Discount Audit Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` `_Crossfoot_SOTP_Audit` + `_Crossfoot_SOTP_Parts` Segment & Bridge Tab).
 */
export function exportSotpValuationAuditXlsx(
  report: SotpValuationReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000)
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
    return /^(?:[=+\-@\t\r\n＝＋－＠]|\s+[=+\-@＝＋－＠])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmt = (v: number | undefined, u: SotpValuationReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatSotpPrice(v, c)}`;
    if (u === "SHARES") return `${sgn}${Math.round(v).toLocaleString("en-US")}`;
    return `${sgn}${formatSotpMoney(v, c)}`;
  };
  const discStr =
    m.conglomerateDiscountPct !== undefined && Number.isFinite(m.conglomerateDiscountPct)
      ? `${m.conglomerateDiscountPct.toFixed(1)}%`
      : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Sum-of-the-Parts (SOTP) Valuation Workpaper (v${CROSSFOOT_VERSION})`],
    ["Company / Deal", safeText(engagement?.clientName || report.sourceName)],
    ["Valuation Case / Date", safeText(engagement?.engagementPeriod ?? "SOTP Valuation & HoldCo Bridge")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["SOTP Audit Score", safeText(`${m.sotpScore}/100 (Grade ${m.sotpGrade}) · ${report.overallStatus}`)],
    ["SOTP EV & Equity NAV", safeText(`SOTP EV ${m.consolidatedSotpEv !== undefined && Number.isFinite(m.consolidatedSotpEv) ? formatSotpMoney(m.consolidatedSotpEv, ccy) : "—"} · Implied Equity ${m.impliedEquityValue !== undefined && Number.isFinite(m.impliedEquityValue) ? formatSotpMoney(m.impliedEquityValue, ccy) : "—"}`)],
    ["Implied NAV/Sh & Discount", safeText(`NAV/Sh ${m.impliedNavPerShare !== undefined && Number.isFinite(m.impliedNavPerShare) ? formatSotpPrice(m.impliedNavPerShare, ccy) : "—"} · Spot ${m.currentSharePrice !== undefined && Number.isFinite(m.currentSharePrice) ? formatSotpPrice(m.currentSharePrice, ccy) : "—"} · HoldCo Discount ${discStr}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["SOTP Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total SOTP Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Segment / Bridge", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.segmentName),
    safeText(c.title),
    safeText(fmt(c.expectedValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.actualValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined, rowCcy = ccy): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(rowCcy) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const intCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 8 } : "—";
  const ppsCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 9 } : "—";

  // RT120-28: Include currency code in headers, live =SUM(...) segment EV footing row, and EV-to-Equity NAV Bridge summary block!
  const segLastRow = 1 + report.segments.length;
  const partsRows: SimpleSheetInput["rows"] = [
    ["Segment / Component", "Category", "Methodology", `Valuation Metric (${ccy})`, "Applied Multiple (x)", "Stake %", `Reported EV (${ccy})`, `Implied EV (${ccy})`, "% of Gross SOTP EV"],
    ...report.segments.map((s) => [
      safeText(s.name),
      s.kind === "CORPORATE_DRAG" ? "Corporate Drag" : s.kind === "NON_OPERATING" ? "Non-Operating" : "Operating",
      safeText(s.methodology ?? "—"),
      numCell(s.metricValue, s.currency),
      decCell(s.appliedMultipleX),
      pctCell(s.ownershipStakePct),
      numCell(s.reportedEv, s.currency),
      numCell(s.impliedEv, s.currency),
      pctCell(s.evShareOfGrossPct),
    ]),
    ...(report.segments.length > 0
      ? [
          [
            "Total Segment EV (Live SUM)",
            "Total",
            "—",
            "—",
            "—",
            "—",
            { formula: `=SUM(G2:G${segLastRow})`, value: report.segments.reduce((a, s) => a + (s.reportedEv ?? 0), 0), styleIdx: 5 },
            { formula: `=SUM(H2:H${segLastRow})`, value: report.segments.reduce((a, s) => a + (s.impliedEv ?? 0), 0), styleIdx: 5 },
            "—",
          ] as SimpleSheetInput["rows"][number],
        ]
      : []),
    [],
    ["SOTP EV-to-Equity NAV Bridge", "Value", "Unit"],
    ["Consolidated SOTP Enterprise Value", numCell(m.consolidatedSotpEv, ccy), safeText(ccy)],
    ["Less: Net Debt & Senior Claims", numCell(m.netDebtAndClaims, ccy), safeText(ccy)],
    ["Implied SOTP Equity Value (NAV)", numCell(m.impliedEquityValue, ccy), safeText(ccy)],
    ["Fully Diluted Shares", intCell(m.fullyDilutedShares), "Shares"],
    ["Implied SOTP Value Per Share (NAV/Sh)", ppsCell(m.impliedNavPerShare), `${safeText(ccy)}/sh`],
    ["Current Share Price", ppsCell(m.currentSharePrice), `${safeText(ccy)}/sh`],
    ["Implied Upside / (Downside) %", pctCell(m.impliedUpsidePct), "%"],
    ["Conglomerate / HoldCo Discount %", pctCell(m.conglomerateDiscountPct), "%"],
  ];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SOTP_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_SOTP_Parts", rows: partsRows },
  ]);
}

/**
 * Crossfoot v13.1.0 (1,440 CANONICAL FUNCTIONS):
 * Export Institutional Credit Rating, Debt Capacity, Covenant Headroom & Maturity Wall Stress Matrix Workbook
 * (2-Tab Live `=COUNTA`/`=COUNTIF` `_Crossfoot_Credit_Audit` + `_Crossfoot_Credit_Matrix`).
 */
export function exportCreditRatingCapacityAuditXlsx(
  report: CreditRatingCapacityReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const safeText = (s: unknown): string => {
    const str = String(s ?? "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000)
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
    return /^(?:[=+\-@\t\r\n＝＋－＠]|\s+[=+\-@＝＋－＠])/.test(str) ? `'${str}` : str;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmt = (v: number | undefined, u: CreditRatingCapacityReport["checks"][number]["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "RATING") return m.syntheticRating;
    return `${sgn}${formatCreditMoney(v, c)}`;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Credit Rating, Debt Capacity & Covenant Headroom Workpaper (v${CROSSFOOT_VERSION})`],
    ["Borrower / Deal", safeText(engagement?.clientName || report.sourceName)],
    ["Period / Facility", safeText(engagement?.engagementPeriod ?? "Credit Profile & Stress Matrix")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Credit Audit Score", safeText(`${m.creditScore}/100 (Grade ${m.creditGrade}) · ${report.overallStatus} · Synthetic Rating: ${m.syntheticRating}`)],
    ["Leverage & Coverage", safeText(`Net Lev ${m.netLeverageX !== undefined && Number.isFinite(m.netLeverageX) ? `${m.netLeverageX.toFixed(2)}×` : "—"} · Int Cov ${m.interestCoverageX !== undefined && Number.isFinite(m.interestCoverageX) ? `${m.interestCoverageX.toFixed(2)}×` : "—"} · Incremental Capacity ${m.incrementalDebtCapacity !== undefined ? formatCreditMoney(m.incrementalDebtCapacity, ccy) : "—"}`)],
    [`Downside Stress (-${m.ebitdaShockPct ?? 20}% EBITDA / +${m.rateShockBps ?? 200}bps)`, safeText(`Stressed Net Lev ${m.stressedNetLeverageX !== undefined && Number.isFinite(m.stressedNetLeverageX) ? `${m.stressedNetLeverageX.toFixed(2)}×` : "—"} · Stressed Int Cov ${m.stressedInterestCoverageX !== undefined && Number.isFinite(m.stressedInterestCoverageX) ? `${m.stressedInterestCoverageX.toFixed(2)}×` : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Credit Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Credit Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.category),
    safeText(c.title),
    safeText(fmt(c.expectedValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.actualValue, c.unit, c.currency || ccy, false)),
    safeText(fmt(c.variance, c.unit, c.currency || ccy, true)),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy) ? 8 : 5 } : "—";
  const decCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const matrixRows: SimpleSheetInput["rows"] = [
    ["Covenant / Credit Metric", "Actual", "Covenant Limit", "EBITDA Cushion / Headroom", "Status"],
    ...report.covenants.map((cov) => [
      safeText(cov.name),
      cov.kind === "MIN_LIQUIDITY" ? numCell(cov.actual) : decCell(cov.actual),
      cov.kind === "MIN_LIQUIDITY" ? numCell(cov.threshold) : decCell(cov.threshold),
      cov.ebitdaCushionPct !== undefined ? pctCell(cov.ebitdaCushionPct) : numCell(cov.headroomAmount),
      safeText(cov.status),
    ]),
    [],
    ["Debt Maturity Year", safeText(`Principal Due (${ccy})`), "% of Total Debt", "", ""],
  ];
  const matFirstRow = matrixRows.length + 1;
  for (const mb of report.maturities) {
    matrixRows.push([safeText(mb.yearLabel), numCell(mb.amount), pctCell(mb.sharePct), "", ""]);
  }
  if (report.maturities.length > 0) {
    const matLastRow = matrixRows.length;
    const sumStyleIdx = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy) ? 8 : 5;
    // RT121-19 + RT121-32: Dynamic cached sum for % column (prevents STALE_CACHE on all-zero maturities!) + currency-aware styleIdx!
    const pctCachedSum = report.maturities.reduce((a, b) => a + (Number.isFinite(b.sharePct) ? b.sharePct : 0), 0) / 100;
    matrixRows.push([
      "Total Scheduled Maturities (Live SUM)",
      { formula: `=SUM(B${matFirstRow}:B${matLastRow})`, value: report.maturities.reduce((a, b) => a + b.amount, 0), styleIdx: sumStyleIdx },
      { formula: `=SUM(C${matFirstRow}:C${matLastRow})`, value: pctCachedSum, styleIdx: 4 },
      "",
      "",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Credit_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_Credit_Matrix", rows: matrixRows },
  ]);
}

/**
 * v13.2.0: Export Institutional Net Working Capital (NWC) Peg, Cash Conversion Cycle & Closing True-Up Workpaper (.xlsx)!
 * Two-tab binary .xlsx with live `=COUNTA` / `=COUNTIF` audit summary + historical trailing NWC series & Debt-Like Items schedule (`=AVERAGE` / `=SUM`).
 */
export function exportNwcPegTrueUpAuditXlsx(
  report: NwcPegTrueUpReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;

  const fmt = (v: number | undefined, u: NwcPegTrueUpReport["checks"][number]["unit"], c: string, isVar: boolean) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
    if (u === "DAYS") return `${sgn}${v.toFixed(1)}d`;
    return `${sgn}${formatNwcMoney(v, c)}`;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Net Working Capital (NWC) Peg & Closing True-Up Workpaper (v${CROSSFOOT_VERSION})`],
    ["Target / Deal", safeText(engagement?.clientName || report.sourceName)],
    ["Period / Closing Date", safeText(engagement?.engagementPeriod ?? "NWC Peg & Closing True-Up")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["NWC Audit Score", safeText(`${m.nwcScore}/100 (Grade ${m.nwcGrade}) · ${report.overallStatus}`)],
    ["Peg & Closing Adjustment", safeText(`Target Peg ${m.targetNwcPeg !== undefined ? formatNwcMoney(m.targetNwcPeg, ccy) : "—"} · Closing NWC ${m.closingNwc !== undefined ? formatNwcMoney(m.closingNwc, ccy) : "—"} · Adjustment ${m.closingNwcAdjustment !== undefined ? `${m.closingNwcAdjustment >= 0 ? "+" : ""}${formatNwcMoney(m.closingNwcAdjustment, ccy)}` : "—"}`)],
    ["Cash Conversion Cycle", safeText(`DSO ${m.computedDsoDays !== undefined ? `${m.computedDsoDays.toFixed(1)}d` : "—"} · DIO ${m.computedDioDays !== undefined ? `${m.computedDioDays.toFixed(1)}d` : "—"} · DPO ${m.computedDpoDays !== undefined ? `${m.computedDpoDays.toFixed(1)}d` : "—"} · CCC ${m.computedCccDays !== undefined ? `${m.computedCccDays.toFixed(1)}d` : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["NWC Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total NWC Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(I${firstDataRow}:I${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: NwcPegTrueUpReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "DAYS") return { value: v, styleIdx: 5 };
    return { value: v, styleIdx: moneyStyleIdx };
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.category),
    safeText(c.title),
    metricCell(c.expectedValue, c.unit),
    metricCell(c.actualValue, c.unit),
    metricCell(c.variance, c.unit),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    ["Historical Period", safeText(`Net Working Capital (${ccy})`), "Notes"],
  ];
  const pegFirstRow = 2;
  for (const p of report.periods) {
    schedRows.push([safeText(p.periodLabel), numCell(p.nwc), ""]);
  }
  if (report.periods.length > 0) {
    const pegLastRow = schedRows.length;
    const avgVal = report.periods.reduce((a, b) => a + b.nwc, 0) / report.periods.length;
    schedRows.push([
      "Trailing Average NWC Peg (Live AVERAGE)",
      { formula: `=AVERAGE(B${pegFirstRow}:B${pegLastRow})`, value: avgVal, styleIdx: moneyStyleIdx },
      "",
    ]);
  }
  schedRows.push([]);
  schedRows.push(["Debt-Like Item", safeText(`Amount (${ccy})`), "Cell Ref"]);
  const dlFirstRow = schedRows.length + 1;
  for (const d of report.debtLikeItems) {
    schedRows.push([safeText(d.label), numCell(d.amount), safeText(d.ref ? `${d.ref.sheet}!${d.ref.address}` : "—")]);
  }
  if (report.debtLikeItems.length > 0) {
    const dlLastRow = schedRows.length;
    const dlSum = report.debtLikeItems.reduce((a, b) => a + b.amount, 0);
    schedRows.push([
      "Total Debt-Like Items (Live SUM)",
      { formula: `=SUM(B${dlFirstRow}:B${dlLastRow})`, value: dlSum, styleIdx: moneyStyleIdx },
      "",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_NWC_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_NWC_Schedule", rows: schedRows },
  ]);
}

/**
 * v13.3.0: Export Institutional IPO & ECM Valuation, Greenshoe, Dilution & Use-of-Proceeds Workpaper (.xlsx)!
 * Two-tab binary .xlsx with live `=COUNTA` / `=COUNTIF` audit summary + Use of Proceeds schedule (`=SUM`).
 */
export function exportIpoEcmAuditXlsx(
  report: IpoEcmAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional IPO & ECM Valuation, Greenshoe & Item 506 Dilution Workpaper (v${CROSSFOOT_VERSION})`],
    ["Issuer / Offering", safeText(engagement?.clientName || report.sourceName)],
    ["Filing / Pricing Date", safeText(engagement?.engagementPeriod ?? "IPO S-1 / ECM Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["IPO Audit Score", safeText(`${m.ipoScore}/100 (Grade ${m.ipoGrade}) · ${report.overallStatus}`)],
    ["Offering Economics", safeText(`Offer Price ${m.offerPrice !== undefined ? formatIpoPerShare(m.offerPrice, ccy) : "—"} · Base Gross ${m.baseGrossProceeds !== undefined ? formatIpoMoney(m.baseGrossProceeds, ccy) : "—"} · Net Proceeds ${m.netProceedsToIssuer !== undefined ? formatIpoMoney(m.netProceedsToIssuer, ccy) : "—"}`)],
    ["Post-IPO Valuation & Float", safeText(`Market Cap ${m.postIpoMarketCap !== undefined ? formatIpoMoney(m.postIpoMarketCap, ccy) : "—"} · EV ${m.proFormaEv !== undefined ? formatIpoMoney(m.proFormaEv, ccy) : "—"} · Free Float ${m.publicFreeFloatPct !== undefined ? `${m.publicFreeFloatPct.toFixed(1)}%` : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["IPO Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total IPO / ECM Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  // RT123-17: Use moneyStyleIdx for PER_SHARE (zero-decimal JPY/KRW support!) + explicit Unit column!
  const metricCell = (v: number | undefined, u: IpoEcmAuditReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "SHARES") return { value: v, styleIdx: 8 };
    if (u === "MULTIPLE") return { value: v, styleIdx: 5 };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: IpoEcmAuditReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PER_SHARE" ? `${c}/sh` : u === "SHARES" ? "Shares" : u === "PCT" ? "%" : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.category),
    safeText(c.title),
    safeText(unitLabel(c.unit, c.currency || ccy)),
    metricCell(c.expectedValue, c.unit),
    metricCell(c.actualValue, c.unit),
    metricCell(c.variance, c.unit),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const usesRows: SimpleSheetInput["rows"] = [
    ["Use of Net Proceeds Line Item", safeText(`Amount (${ccy})`), "% of Net Proceeds", "Cell Ref"],
  ];
  const uFirst = 2;
  for (const u of report.usesOfProceeds) {
    usesRows.push([safeText(u.label), numCell(u.amount), pctCell(u.sharePct), safeText(u.ref ? `${u.ref.sheet}!${u.ref.address}` : "—")]);
  }
  if (report.usesOfProceeds.length > 0) {
    const uLast = usesRows.length;
    const sumAmt = report.usesOfProceeds.reduce((a, b) => a + b.amount, 0);
    const sumPct = report.usesOfProceeds.reduce((a, b) => a + (Number.isFinite(b.sharePct) ? b.sharePct : 0), 0) / 100;
    usesRows.push([
      "Total Use of Net Proceeds (Live SUM)",
      { formula: `=SUM(B${uFirst}:B${uLast})`, value: sumAmt, styleIdx: moneyStyleIdx },
      { formula: `=SUM(C${uFirst}:C${uLast})`, value: sumPct, styleIdx: 4 },
      "",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_IPO_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_IPO_Uses", rows: usesRows },
  ]);
}

/**
 * v13.4.0: Export Institutional Capital Allocation, Share Buyback EPS Accretion & TSR Workpaper (.xlsx)!
 * Two-tab binary .xlsx with live `=COUNTA` / `=COUNTIF` audit summary + Capital Deployment Mix (`=SUM`).
 */
export function exportCapitalAllocationAuditXlsx(
  report: CapitalAllocationReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const isZeroDecPerShare = /^(?:JPY|KRW|VND|CLP|IDR|ISK)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  const perShareStyleIdx = isZeroDecPerShare ? 8 : 5;

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Capital Allocation, Buyback EPS Accretion & TSR Workpaper (v${CROSSFOOT_VERSION})`],
    ["Company / Board Deck", safeText(engagement?.clientName || report.sourceName)],
    ["Period", safeText(engagement?.engagementPeriod ?? "Capital Allocation Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Capital Allocation Score", safeText(`${m.capScore}/100 (Grade ${m.capGrade}) · ${report.overallStatus}`)],
    ["FCF & Capital Return", safeText(`FCF ${m.freeCashFlow !== undefined ? formatCapAllocMoney(m.freeCashFlow, ccy) : "—"} · Capital Returned ${m.totalCapitalReturned !== undefined ? formatCapAllocMoney(m.totalCapitalReturned, ccy) : "—"} · Payout ${m.capitalReturnFcfRatioPct !== undefined ? `${m.capitalReturnFcfRatioPct.toFixed(1)}%` : "—"}`)],
    ["Yield, Accretion & TSR", safeText(`Shareholder Yield ${m.totalShareholderYieldPct !== undefined ? `${m.totalShareholderYieldPct.toFixed(2)}%` : "—"} · Buyback Accretion ${m.buybackEpsAccretionPct !== undefined ? `${m.buybackEpsAccretionPct >= 0 ? "+" : ""}${m.buybackEpsAccretionPct.toFixed(2)}%` : "—"} · TSR ${m.computedTsrPct !== undefined ? `${m.computedTsrPct >= 0 ? "+" : ""}${m.computedTsrPct.toFixed(2)}%` : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Capital Allocation Summary Metric", "Live Formula", "Status"],
    [
      "Total Capital Allocation Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: CapitalAllocationReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "SHARES") return { value: v, styleIdx: 8 };
    if (u === "MULTIPLE") return { value: v, styleIdx: 5 };
    if (u === "PER_SHARE") return { value: v, styleIdx: perShareStyleIdx };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: CapitalAllocationReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PER_SHARE" ? `${c}/sh` : u === "SHARES" ? "Shares" : u === "PCT" ? "%" : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.category),
    safeText(c.title),
    safeText(unitLabel(c.unit, c.currency || ccy)),
    metricCell(c.expectedValue, c.unit),
    metricCell(c.actualValue, c.unit),
    metricCell(c.variance, c.unit),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const mixRows: SimpleSheetInput["rows"] = [
    ["Capital Deployment Bucket", safeText(`Amount (${ccy})`), "% of Deployed", "Cell Ref"],
  ];
  const mFirst = 2;
  for (const b of report.deploymentBuckets) {
    mixRows.push([safeText(b.label), numCell(b.amount), pctCell(b.sharePct), safeText(b.ref ? `${b.ref.sheet}!${b.ref.address}` : "—")]);
  }
  if (report.deploymentBuckets.length > 0) {
    const mLast = mixRows.length;
    const sumAmt = report.deploymentBuckets.reduce((a, b) => a + b.amount, 0);
    const sumPct = report.deploymentBuckets.reduce((a, b) => a + (Number.isFinite(b.sharePct) ? b.sharePct : 0), 0) / 100;
    mixRows.push([
      "Total Capital Deployed (Live SUM)",
      { formula: `=SUM(B${mFirst}:B${mLast})`, value: sumAmt, styleIdx: moneyStyleIdx },
      { formula: `=SUM(C${mFirst}:C${mLast})`, value: sumPct, styleIdx: 4 },
      "",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CapAlloc_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_CapAlloc_Mix", rows: mixRows },
  ]);
}

/**
 * v13.5.0: Export 2-tab Institutional Chapter 11 Restructuring & Distressed Recovery Waterfall Workpaper
 * with live Excel `=COUNTA`, `=COUNTIF`, and `=SUM` formulas.
 */
export function exportRestructuringRecoveryAuditXlsx(
  report: RestructuringRecoveryReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Chapter 11 Restructuring & Distressed Recovery Waterfall Workpaper (v${CROSSFOOT_VERSION})`],
    ["Debtor / Plan Model", safeText(engagement?.clientName || report.sourceName)],
    ["Plan Effective / Period", safeText(engagement?.engagementPeriod ?? "Chapter 11 Restructuring Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Restructuring Audit Score", safeText(`${m.rxScore}/100 (Grade ${m.rxGrade}) · ${report.overallStatus}`)],
    ["Reorg Valuation & Exit", safeText(`Reorg EV ${m.reorgEv !== undefined ? formatRxMoney(m.reorgEv, ccy) : "—"} · Distributable Value ${m.distributableValue !== undefined ? formatRxMoney(m.distributableValue, ccy) : "—"} · Exit Net Lev ${m.exitNetLeverageX !== undefined ? `${m.exitNetLeverageX.toFixed(2)}×` : "—"}`)],
    ["Waterfall & Fulcrum", safeText(`Total Claims ${m.totalAllowedClaims !== undefined ? formatRxMoney(m.totalAllowedClaims, ccy) : "—"} · Blended Recovery ${m.blendedRecoveryPct !== undefined ? `${m.blendedRecoveryPct.toFixed(1)}%` : "—"} · Fulcrum ${m.fulcrumClassName ? `${m.fulcrumClassName} (${m.fulcrumRecoveryPct?.toFixed(1)}%)` : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 16
  const firstDataRow = headerRowNum + 1; // Row 17
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Restructuring Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Restructuring & APR Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: RestructuringRecoveryReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "MULTIPLE") return { value: v, styleIdx: 5 };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: RestructuringRecoveryReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PCT" ? "%" : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => [
    safeText(c.id),
    safeText(c.kind),
    safeText(c.sheetName),
    safeText(c.category),
    safeText(c.title),
    safeText(unitLabel(c.unit, c.currency || ccy)),
    metricCell(c.expectedValue, c.unit),
    metricCell(c.actualValue, c.unit),
    metricCell(c.variance, c.unit),
    safeText(c.status),
    safeText(c.severity),
    safeText(c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—"),
    safeText(c.detail),
  ]);

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const wfRows: SimpleSheetInput["rows"] = [
    [
      "Rank",
      "Creditor Class",
      safeText(`Allowed Claim (${ccy})`),
      safeText(`Cash Recovery (${ccy})`),
      safeText(`New Debt (${ccy})`),
      safeText(`New Equity (${ccy})`),
      safeText(`APR Recovery (${ccy})`),
      "APR Recovery %",
      safeText(`Stated Recovery (${ccy})`),
      "Stated Recovery %",
      "Stated New Equity %",
      safeText(`Deficiency Claim (${ccy})`),
      "Waterfall Role",
      "Cell Ref",
    ],
  ];
  const wFirst = 2;
  for (const t of report.tranches) {
    const role = t.isFulcrum ? "FULCRUM" : t.aprRecoveryPct >= 99.99 ? "UNIMPAIRED" : t.aprRecoveryPct <= 0.01 ? "OUT-OF-THE-MONEY" : "IMPAIRED";
    wfRows.push([
      { value: t.rank, styleIdx: 8 },
      safeText(t.className),
      numCell(t.allowedClaim),
      numCell(t.cashRecovery),
      numCell(t.newDebtRecovery),
      numCell(t.newEquityRecovery),
      numCell(t.aprRecoveryAmount),
      pctCell(t.aprRecoveryPct),
      numCell(t.statedTotalRecovery),
      pctCell(t.statedRecoveryPct),
      pctCell(t.statedNewEquityPct),
      numCell(t.deficiencyClaim),
      safeText(role),
      safeText(t.ref ? `${t.ref.sheet}!${t.ref.address}` : "—"),
    ]);
  }
  if (report.tranches.length > 0) {
    const wLast = wfRows.length;
    const sumClaims = report.tranches.reduce((a, t) => a + t.allowedClaim, 0);
    const sumCash = report.tranches.reduce((a, t) => a + (t.cashRecovery ?? 0), 0);
    const sumNewDebt = report.tranches.reduce((a, t) => a + (t.newDebtRecovery ?? 0), 0);
    const sumNewEq = report.tranches.reduce((a, t) => a + (t.newEquityRecovery ?? 0), 0);
    const sumApr = report.tranches.reduce((a, t) => a + t.aprRecoveryAmount, 0);
    const sumStated = report.tranches.reduce((a, t) => a + (t.statedTotalRecovery ?? 0), 0);
    const sumNewEqPct = report.tranches.reduce((a, t) => a + (t.statedNewEquityPct ?? 0), 0);
    const sumDef = report.tranches.reduce((a, t) => a + t.deficiencyClaim, 0);
    wfRows.push([
      "",
      "Total Creditor Waterfall (Live SUM)",
      { formula: `=SUM(C${wFirst}:C${wLast})`, value: sumClaims, styleIdx: moneyStyleIdx },
      { formula: `=SUM(D${wFirst}:D${wLast})`, value: sumCash, styleIdx: moneyStyleIdx },
      { formula: `=SUM(E${wFirst}:E${wLast})`, value: sumNewDebt, styleIdx: moneyStyleIdx },
      { formula: `=SUM(F${wFirst}:F${wLast})`, value: sumNewEq, styleIdx: moneyStyleIdx },
      { formula: `=SUM(G${wFirst}:G${wLast})`, value: sumApr, styleIdx: moneyStyleIdx },
      sumClaims > 0 ? { formula: `=G${wLast + 1}/C${wLast + 1}`, value: sumApr / sumClaims, styleIdx: 4 } : "—",
      { formula: `=SUM(I${wFirst}:I${wLast})`, value: sumStated, styleIdx: moneyStyleIdx },
      sumClaims > 0 ? { formula: `=I${wLast + 1}/C${wLast + 1}`, value: sumStated / sumClaims, styleIdx: 4 } : "—",
      { formula: `=SUM(K${wFirst}:K${wLast})`, value: sumNewEqPct / 100, styleIdx: 4 },
      { formula: `=SUM(L${wFirst}:L${wLast})`, value: sumDef, styleIdx: moneyStyleIdx },
      "",
      "",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_RX_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_RX_Waterfall", rows: wfRows },
  ]);
}

/**
 * v13.6.0: Export 2-tab Institutional Project Finance, Debt Sizing (DSCR/LLCR/PLCR) & Tax Equity Flip Workpaper
 * with live Excel `=COUNTA`, `=COUNTIF`, `=SUM`, and `=MIN` formulas.
 */
export function exportProjectFinanceAuditXlsx(
  report: ProjectFinanceReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  const fmtPctOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)}%` : "—");
  const fmtMOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatPfMoney(v, ccy) : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Project Finance, Debt Sizing (DSCR / LLCR / PLCR) & Tax Equity Flip Workpaper (v${CROSSFOOT_VERSION})`],
    ["Project / Asset Model", safeText(engagement?.clientName || report.sourceName)],
    ["Horizon / Period", safeText(engagement?.engagementPeriod ?? "Project Finance Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Project Finance Score", safeText(`${m.pfScore}/100 (Grade ${m.pfGrade}) · ${report.overallStatus}`)],
    ["Coverage Ratios", safeText(`Min DSCR ${m.minDscrX !== undefined ? `${m.minDscrX.toFixed(2)}×` : "—"} · Avg DSCR ${m.avgDscrX !== undefined ? `${m.avgDscrX.toFixed(2)}×` : "—"} · LLCR ${m.llcrX !== undefined ? `${m.llcrX.toFixed(2)}×` : "—"} · PLCR ${m.plcrX !== undefined ? `${m.plcrX.toFixed(2)}×` : "—"}`)],
    ["Sources & Uses / DSRA", safeText(`Cost ${fmtMOpt(m.totalProjectCost)} · Debt ${fmtMOpt(m.seniorProjectDebt)} (${fmtPctOpt(m.gearingPct)}) · TE ${fmtMOpt(m.taxEquityCommitment)} · Sponsor ${fmtMOpt(m.sponsorEquity)} · DSRA ${fmtMOpt(m.dsraBalance)} / Req ${fmtMOpt(m.dsraRequired)}`)],
    ["Tax Equity Flip", safeText(`Pre-Flip TE/Spon ${fmtPctOpt(m.preFlipTaxEquityPct)} / ${fmtPctOpt(m.preFlipSponsorPct)} · Post-Flip TE/Spon ${fmtPctOpt(m.postFlipTaxEquityPct)} / ${fmtPctOpt(m.postFlipSponsorPct)} · Target IRR ${fmtPctOpt(m.taxEquityTargetIrrPct)}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 17
  const firstDataRow = headerRowNum + 1; // Row 18
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Project Finance Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Project Finance Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: ProjectFinanceReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "MULTIPLE") return { value: v, styleIdx: 5 };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: ProjectFinanceReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PCT" ? "%" : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => `${r.sheet}!${r.address}`))];
    return [
      safeText(c.id),
      safeText(c.kind),
      safeText(c.sheetName),
      safeText(c.category),
      safeText(c.title),
      safeText(unitLabel(c.unit, c.currency || ccy)),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      metricCell(c.variance, c.unit),
      safeText(c.status),
      safeText(c.severity),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const multCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: 5 } : "—";

  const periodRows: SimpleSheetInput["rows"] = [
    [
      "Period",
      safeText(`Revenue (${ccy})`),
      safeText(`OpEx (${ccy})`),
      safeText(`Maint CapEx (${ccy})`),
      safeText(`Cash Taxes (${ccy})`),
      safeText(`CFADS (${ccy})`),
      safeText(`Principal (${ccy})`),
      safeText(`Interest (${ccy})`),
      safeText(`Total Debt Service (${ccy})`),
      "DSCR (×)",
      safeText(`Equity Distribution (${ccy})`),
      "Covenant Status",
    ],
  ];
  const pFirst = 2;
  for (const p of report.periods) {
    const st = p.inDefault ? "DEFAULT" : p.lockedUp ? "LOCK-UP" : "PASS";
    periodRows.push([
      safeText(p.periodLabel),
      numCell(p.revenue),
      numCell(p.opex),
      numCell(p.maintCapex),
      numCell(p.cashTaxes),
      numCell(p.cfads),
      numCell(p.principal),
      numCell(p.interest),
      numCell(p.debtService),
      multCell(p.dscrX),
      numCell(p.equityDistribution),
      safeText(st),
    ]);
  }
  if (report.periods.length > 0) {
    const pLast = periodRows.length;
    const sumCol = (colLetter: string, vals: Array<number | undefined>) => {
      const defined = vals.filter((v): v is number => v !== undefined && Number.isFinite(v));
      if (defined.length === 0) return "—" as const;
      return {
        formula: `=SUM(${colLetter}${pFirst}:${colLetter}${pLast})`,
        value: defined.reduce((a, b) => a + b, 0),
        styleIdx: moneyStyleIdx,
      };
    };
    const dscrs = report.periods.map((p) => p.dscrX).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const minD = dscrs.length > 0 ? Math.min(...dscrs) : undefined;
    periodRows.push([
      "Total / Min DSCR (Live Formulas)",
      sumCol("B", report.periods.map((p) => p.revenue)),
      sumCol("C", report.periods.map((p) => p.opex)),
      sumCol("D", report.periods.map((p) => p.maintCapex)),
      sumCol("E", report.periods.map((p) => p.cashTaxes)),
      sumCol("F", report.periods.map((p) => p.cfads)),
      sumCol("G", report.periods.map((p) => p.principal)),
      sumCol("H", report.periods.map((p) => p.interest)),
      sumCol("I", report.periods.map((p) => p.debtService)),
      minD !== undefined ? { formula: `=MIN(J${pFirst}:J${pLast})`, value: minD, styleIdx: 5 } : "—",
      sumCol("K", report.periods.map((p) => p.equityDistribution)),
      "SUMMARY",
    ]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_PF_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_PF_Periods", rows: periodRows },
  ]);
}

/**
 * v13.7.0: Export 2-tab Institutional Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Workpaper
 * with live Excel `=COUNTA`, `=COUNTIF`, `=SUM`, and `=MAX` formulas.
 */
export function exportDividendRecapAuditXlsx(
  report: DividendRecapReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  const fmtMOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatDivRecapMoney(v, ccy) : "—");
  const fmtXOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");
  const fmtPOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)}%` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Dividend Recapitalization, HoldCo PIK Toggle & Solvency Workpaper (v${CROSSFOOT_VERSION})`],
    ["Portfolio Company / Deal Model", safeText(engagement?.clientName || report.sourceName)],
    ["Transaction Period", safeText(engagement?.engagementPeriod ?? "Dividend Recap Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Dividend Recap Score", safeText(`${m.divRecapScore}/100 (Grade ${m.divRecapGrade}) · ${report.overallStatus}`)],
    ["Sponsor Cash-Out & DPI", safeText(`Sponsor Dividend ${fmtMOpt(m.sponsorDividend)} · Orig Equity ${fmtMOpt(m.originalSponsorEquity)} · Realized DPI ${fmtXOpt(m.realizedDpiX)} · Cash-Out ${fmtPOpt(m.cashOutPctOfEquity)}`)],
    ["Pro Forma Leverage & Coverage", safeText(`OpCo Lev ${fmtXOpt(m.pfOpcoLeverageX)} · Gross Lev ${fmtXOpt(m.pfGrossLeverageX)} · Net Lev ${fmtXOpt(m.pfNetLeverageX)} · Cash Int Cov ${fmtXOpt(m.pfCashInterestCovX)} · Total Cov ${fmtXOpt(m.pfTotalInterestCovX)}`)],
    ["Solvency & RP Basket", safeText(`EV ${fmtMOpt(m.enterpriseValue)} · Solvency Surplus ${fmtMOpt(m.solvencySurplus)} (${fmtPOpt(m.equityCushionPct)}) · RP Basket ${fmtMOpt(m.rpBasketCapacity)} · Headroom ${fmtMOpt(m.rpBasketHeadroom)}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 17
  const firstDataRow = headerRowNum + 1; // Row 18
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Dividend Recap Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Dividend Recap Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: DividendRecapReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "MULTIPLE" || u === "YEARS") return { value: v, styleIdx: 5 };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: DividendRecapReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PCT" ? "%" : u === "YEARS" ? "Yrs" : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => `${r.sheet}!${r.address}`))];
    return [
      safeText(c.id),
      safeText(c.kind),
      safeText(c.sheetName),
      safeText(c.category),
      safeText(c.title),
      safeText(unitLabel(c.unit, c.currency || ccy)),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      metricCell(c.variance, c.unit),
      safeText(c.status),
      safeText(c.severity),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: 4 } : "—";

  const pikRows: SimpleSheetInput["rows"] = [
    ["Period", safeText(`Opening HoldCo PIK (${ccy})`), "PIK Coupon Rate (%)", safeText(`Accrued PIK Interest (${ccy})`), safeText(`Ending HoldCo PIK (${ccy})`)],
  ];
  const pFirst = 2;
  for (const p of report.pikSchedule) {
    pikRows.push([
      safeText(p.periodLabel),
      numCell(p.openingBalance),
      pctCell(p.pikRatePct),
      numCell(p.pikInterest),
      numCell(p.endingBalance),
    ]);
  }
  if (report.pikSchedule.length > 0) {
    const pLast = pikRows.length;
    const intrVals = report.pikSchedule.map((p) => p.pikInterest).filter((v): v is number => v !== undefined && Number.isFinite(v));
    let lastEndRow = -1;
    let lastEndVal: number | undefined;
    for (let i = 0; i < report.pikSchedule.length; i++) {
      const eb = report.pikSchedule[i]!.endingBalance;
      if (eb !== undefined && Number.isFinite(eb)) {
        lastEndRow = pFirst + i;
        lastEndVal = eb;
      }
    }
    pikRows.push([
      "Total Accrued PIK / Final Balance (Live Formulas)",
      "—",
      "—",
      intrVals.length > 0 ? { formula: `=SUM(D${pFirst}:D${pLast})`, value: intrVals.reduce((a, b) => a + b, 0), styleIdx: moneyStyleIdx } : "—",
      lastEndRow > 0 && lastEndVal !== undefined ? { formula: `=E${lastEndRow}`, value: lastEndVal, styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    pikRows.push(["No Multi-Period PIK Schedule Detected", "—", "—", "—", numCell(m.endingPikBalance)]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_DivRecap_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_PIK_Schedule", rows: pikRows },
  ]);
}

/**
 * v13.8.0: Export 2-tab Institutional Corporate Spin-Off, Tax-Free §355 Carve-Out & TSA Run-Off Workpaper
 * with live Excel `=COUNTA`, `=COUNTIF`, and `=SUM` formulas.
 */
export function exportSpinoffCarveoutAuditXlsx(
  report: SpinoffCarveoutReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  const fmtMOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatSpinoffMoney(v, ccy) : "—");
  const fmtXOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");
  const fmtPOpt = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)}%` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    [`Crossfoot Institutional Corporate Spin-Off, Tax-Free §355 Carve-Out & TSA Workpaper (v${CROSSFOOT_VERSION})`],
    ["Transaction / Deal Model", safeText(engagement?.clientName || report.sourceName)],
    ["Separation Period", safeText(engagement?.engagementPeriod ?? "Spin-Off Carve-Out Audit")],
    ["Prepared By / Reviewer", safeText(`${engagement?.preparedBy ?? "—"} / ${engagement?.reviewer ?? "—"}`)],
    ["Spin-Off Audit Score", safeText(`${m.spinoffScore}/100 (Grade ${m.spinoffGrade}) · ${report.overallStatus}`)],
    ["Carve-Out Split & Dis-Synergies", safeText(`Parent EBITDA ${fmtMOpt(m.parentEbitda)} · RemainCo ${fmtMOpt(m.remaincoStandaloneEbitda)} · SpinCo ${fmtMOpt(m.spincoStandaloneEbitda)} · Dis-Synergies ${fmtMOpt(m.totalDisSynergies)} (${fmtPOpt(m.disSynergyDragPct)})`)],
    ["IRS §355 & Capitalization", safeText(`SpinCo Debt ${fmtMOpt(m.spincoDebtRaised)} (${fmtXOpt(m.spincoPfLeverageX)}) · Upstream Div ${fmtMOpt(m.upstreamDividendToRemainco)} vs Basis ${fmtMOpt(m.parentTaxBasisInSpinco)} · Distributed ${fmtPOpt(m.distributedOwnershipPct)}`)],
    ["SOTP Valuation & Ratio", safeText(`Post-Spin EV ${fmtMOpt(m.combinedPostSpinEv)} vs Parent EV ${fmtMOpt(m.parentPreSpinEv)} · Uplift ${fmtMOpt(m.sotpUpliftValue)} (${fmtPOpt(m.sotpUpliftPct)}) · Dist Shares ${m.spincoSharesDistributed !== undefined ? formatSpinoffShares(m.spincoSharesDistributed) : "—"}`)],
    ["Evaluated At", safeText(report.evaluatedAtIso)],
  ];

  const headerRowNum = metaRows.length + 8; // Row 17
  const firstDataRow = headerRowNum + 1; // Row 18
  const lastDataRow = firstDataRow + Math.max(0, report.checks.length - 1);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    [],
    ["Spin-Off Audit Summary Metric", "Live Formula", "Status"],
    [
      "Total Spin-Off Carve-Out Checks",
      hasChecks ? { formula: `=COUNTA(A${firstDataRow}:A${lastDataRow})`, value: report.checks.length, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      safeText(report.overallStatus),
    ],
    [
      "Passed Checks (PASS)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"PASS")`, value: report.passCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "GREEN",
    ],
    [
      "Watch Checks (WARNING)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"WARNING")`, value: report.warningCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "AMBER",
    ],
    [
      "Failed Checks (FAIL)",
      hasChecks ? { formula: `=COUNTIF(J${firstDataRow}:J${lastDataRow},"FAIL")`, value: report.failCount, styleIdx: 8 } : { value: 0, styleIdx: 8 },
      "RED",
    ],
    [],
    ["Check ID", "Kind", "Sheet", "Category", "Check Title", "Unit", "Expected", "Actual", "Variance", "Status", "Severity", "Cells", "Detail"],
  ];

  const metricCell = (v: number | undefined, u: SpinoffCarveoutReport["checks"][number]["unit"]): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return { value: v / 100, styleIdx: 4 };
    if (u === "MULTIPLE" || u === "PRICE") return { value: v, styleIdx: 5 };
    if (u === "SHARES") return { value: v, styleIdx: 8 };
    return { value: v, styleIdx: moneyStyleIdx };
  };
  const unitLabel = (u: SpinoffCarveoutReport["checks"][number]["unit"], c: string) =>
    u === "MONEY" ? c : u === "PCT" ? "%" : u === "SHARES" ? "Shares" : u === "PRICE" ? `${c}/Sh` : "×";

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => `${r.sheet}!${r.address}`))];
    return [
      safeText(c.id),
      safeText(c.kind),
      safeText(c.sheetName),
      safeText(c.category),
      safeText(c.title),
      safeText(unitLabel(c.unit, c.currency || ccy)),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      metricCell(c.variance, c.unit),
      safeText(c.status),
      safeText(c.severity),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const tsaRows: SimpleSheetInput["rows"] = [
    ["Period", safeText(`Opening Stranded Costs (${ccy})`), safeText(`Mitigation Savings (${ccy})`), safeText(`Ending Stranded Costs (${ccy})`), safeText(`TSA Fee (${ccy})`)],
  ];
  const tFirst = 2;
  for (const p of report.tsaSchedule) {
    tsaRows.push([
      safeText(p.periodLabel),
      numCell(p.openingStranded),
      numCell(p.mitigationSavings),
      numCell(p.endingStranded),
      numCell(p.tsaFee),
    ]);
  }
  if (report.tsaSchedule.length > 0) {
    const tLast = tsaRows.length;
    const mitVals = report.tsaSchedule.map((p) => p.mitigationSavings).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const feeVals = report.tsaSchedule.map((p) => p.tsaFee).filter((v): v is number => v !== undefined && Number.isFinite(v));
    let lastEndRow = -1;
    let lastEndVal: number | undefined;
    for (let i = 0; i < report.tsaSchedule.length; i++) {
      const eb = report.tsaSchedule[i]!.endingStranded;
      if (eb !== undefined && Number.isFinite(eb)) {
        lastEndRow = tFirst + i;
        lastEndVal = eb;
      }
    }
    tsaRows.push([
      "Total Mitigation / Final Stranded Balance (Live Formulas)",
      "—",
      mitVals.length > 0 ? { formula: `=SUM(C${tFirst}:C${tLast})`, value: mitVals.reduce((a, b) => a + b, 0), styleIdx: moneyStyleIdx } : "—",
      lastEndRow > 0 && lastEndVal !== undefined ? { formula: `=D${lastEndRow}`, value: lastEndVal, styleIdx: moneyStyleIdx } : "—",
      feeVals.length > 0 ? { formula: `=SUM(E${tFirst}:E${tLast})`, value: feeVals.reduce((a, b) => a + b, 0), styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    tsaRows.push(["No Multi-Period TSA Schedule Detected", numCell(m.strandedCosts), "—", "—", "—"]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Spinoff_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_TSA_RunOff", rows: tsaRows },
  ]);
}

/**
 * Export Institutional Direct Lending, Unitranche FOLO AAL Waterfall & DDTL Audit Workpaper (.xlsx)
 * with 2 live-formula tabs (`_Crossfoot_Unitranche_Audit` + `_Crossfoot_DDTL_Schedule`).
 */
export function exportDirectLendingAuditXlsx(
  report: DirectLendingReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency;
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Direct Lending & Unitranche FOLO AAL Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Engagement / Client", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.unitrancheScore}/100 (${m.unitrancheGrade})`)],
    ["Currency", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Total Unitranche Principal",
      m.totalUnitranchePrincipal !== undefined && Number.isFinite(m.totalUnitranchePrincipal) ? { value: m.totalUnitranchePrincipal, styleIdx: moneyStyleIdx } : "—",
      safeText(`FO ${m.firstOutSharePct !== undefined && Number.isFinite(m.firstOutSharePct) ? `${m.firstOutSharePct.toFixed(1)}%` : "—"} / LO ${m.lastOutSharePct !== undefined && Number.isFinite(m.lastOutSharePct) ? `${m.lastOutSharePct.toFixed(1)}%` : "—"}`),
    ],
    [
      "Total Unitranche Leverage",
      m.totalLeverageX !== undefined && Number.isFinite(m.totalLeverageX) ? Number(m.totalLeverageX.toFixed(4)) : "—",
      safeText(`FO ${m.firstOutLeverageX !== undefined && Number.isFinite(m.firstOutLeverageX) ? `${m.firstOutLeverageX.toFixed(2)}x` : "—"} / Net ${m.netLeverageX !== undefined && Number.isFinite(m.netLeverageX) ? `${m.netLeverageX.toFixed(2)}x` : "—"}`),
    ],
    [
      "All-In Unitranche Coupon",
      m.allInUnitrancheCouponPct !== undefined && Number.isFinite(m.allInUnitrancheCouponPct) ? { value: m.allInUnitrancheCouponPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`FO Yield ${m.firstOutYieldPct !== undefined && Number.isFinite(m.firstOutYieldPct) ? `${m.firstOutYieldPct.toFixed(2)}%` : "—"} / LO Yield ${m.lastOutEnhancedYieldPct !== undefined && Number.isFinite(m.lastOutEnhancedYieldPct) ? `${m.lastOutEnhancedYieldPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "Yield-to-Takeout (with OID)",
      m.yieldToTakeoutPct !== undefined && Number.isFinite(m.yieldToTakeoutPct) ? { value: m.yieldToTakeoutPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`OID ${m.oidPct !== undefined && Number.isFinite(m.oidPct) ? `${m.oidPct.toFixed(2)}%` : "—"} over ${m.takeoutYears !== undefined && Number.isFinite(m.takeoutYears) ? m.takeoutYears : 3}y`),
    ],
    [
      "Fixed Charge Coverage Ratio (FCCR)",
      m.fccrX !== undefined && Number.isFinite(m.fccrX) ? Number(m.fccrX.toFixed(4)) : "—",
      safeText(`Leverage Cushion ${m.leverageCushionPct !== undefined && Number.isFinite(m.leverageCushionPct) ? `${m.leverageCushionPct.toFixed(1)}%` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: DirectLendingReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(6));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => `${r.sheet}!${r.address}`)));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const numCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Period",
      safeText(`Opening Drawn (${ccy})`),
      safeText(`New DDTL Draws (${ccy})`),
      safeText(`Scheduled Amort (${ccy})`),
      safeText(`Ending Drawn (${ccy})`),
      safeText(`Undrawn DDTL (${ccy})`),
      safeText(`Cash Interest (${ccy})`),
      safeText(`Ticking Fee (${ccy})`),
      safeText(`Total Debt Service (${ccy})`),
    ],
  ];
  const sFirst = 2;
  for (const p of report.ddtlSchedule) {
    schedRows.push([
      safeText(p.periodLabel),
      numCell(p.openingDrawn),
      numCell(p.newDdtlDraws),
      numCell(p.scheduledAmort),
      numCell(p.endingDrawn),
      numCell(p.undrawnDdtl),
      numCell(p.cashInterest),
      numCell(p.tickingFee),
      numCell(p.totalDebtService),
    ]);
  }
  if (report.ddtlSchedule.length > 0) {
    const sLast = schedRows.length;
    const sumCol = (vals: Array<number | undefined>, colLetter: string): SimpleSheetInput["rows"][number][number] => {
      const clean = vals.filter((v): v is number => v !== undefined && Number.isFinite(v));
      return clean.length > 0
        ? { formula: `=SUM(${colLetter}${sFirst}:${colLetter}${sLast})`, value: clean.reduce((a, b) => a + b, 0), styleIdx: moneyStyleIdx }
        : "—";
    };
    let lastEndRow = -1;
    let lastEndVal: number | undefined;
    let lastEndPeriod = "";
    for (let i = 0; i < report.ddtlSchedule.length; i++) {
      const ed = report.ddtlSchedule[i]!.endingDrawn;
      if (ed !== undefined && Number.isFinite(ed)) {
        lastEndRow = sFirst + i;
        lastEndVal = ed;
        lastEndPeriod = report.ddtlSchedule[i]!.periodLabel;
      }
    }
    const endLabel =
      lastEndRow > 0 && lastEndRow < sLast
        ? `Total Draws / Latest Ending Balance (${safeText(lastEndPeriod)})`
        : "Total Draws / Final Ending Balance (Live Formulas)";
    schedRows.push([
      endLabel,
      "—",
      sumCol(report.ddtlSchedule.map((p) => p.newDdtlDraws), "C"),
      sumCol(report.ddtlSchedule.map((p) => p.scheduledAmort), "D"),
      lastEndRow > 0 && lastEndVal !== undefined ? { formula: `=E${lastEndRow}`, value: lastEndVal, styleIdx: moneyStyleIdx } : "—",
      "—",
      sumCol(report.ddtlSchedule.map((p) => p.cashInterest), "G"),
      sumCol(report.ddtlSchedule.map((p) => p.tickingFee), "H"),
      sumCol(report.ddtlSchedule.map((p) => p.totalDebtService), "I"),
    ]);
  } else {
    schedRows.push(["No Multi-Period DDTL Schedule Detected", numCell(m.totalUnitranchePrincipal), "—", "—", "—", numCell(m.ddtlUndrawn), numCell(m.grossAnnualInterest), numCell(m.ddtlAnnualTickingFee), "—"]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Unitranche_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_DDTL_Schedule", rows: schedRows },
  ]);
}

/**
 * Export Institutional Convertible Bond Arbitrage, Parity, Ratchet & Greeks Audit Workpaper (.xlsx)
 * with 2 live-formula tabs (`_Crossfoot_ConvArb_Audit` + `_Crossfoot_Ratchet_Schedule`).
 */
export function exportConvertibleArbAuditXlsx(
  report: ConvertibleArbReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT130-17: Strip Unicode zero-width / BiDi controls BEFORE safeText formula-prefix check so "\u200B=CMD|..." is neutralized!
  // RT132-17: Strip \r and Unicode line/paragraph separators (\u2028-\u2029) along with zero-width/BiDi controls BEFORE safeText!
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency;
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = isZeroDec ? 8 : 5;
  // RT130-18: Always keep 2-decimal precision for per-bond/per-share PRICE quotes even in zero-decimal currencies!
  const priceStyleIdx = 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Convertible Bond Arbitrage, Parity, Ratchet & Greeks Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Engagement / Client", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.convArbScore}/100 (${m.convArbGrade})`)],
    ["Currency", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Convertible Bond Price",
      m.bondPrice !== undefined && Number.isFinite(m.bondPrice) ? { value: m.bondPrice, styleIdx: priceStyleIdx } : "—",
      safeText(`Parity ${m.parityValue !== undefined && Number.isFinite(m.parityValue) ? m.parityValue.toFixed(2) : "—"} / Floor ${m.bondFloorValue !== undefined && Number.isFinite(m.bondFloorValue) ? m.bondFloorValue.toFixed(2) : "—"}`),
    ],
    [
      "Conversion Premium (%)",
      m.conversionPremiumPct !== undefined && Number.isFinite(m.conversionPremiumPct) ? { value: m.conversionPremiumPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Ratio ${m.conversionRatio !== undefined && Number.isFinite(m.conversionRatio) ? m.conversionRatio.toFixed(4) : "—"} sh/bond`),
    ],
    [
      "Soft-Call Trigger Price",
      m.softCallTriggerPrice !== undefined && Number.isFinite(m.softCallTriggerPrice) ? { value: m.softCallTriggerPrice, styleIdx: priceStyleIdx } : "—",
      safeText(`Trigger ${m.softCallTriggerPct !== undefined && Number.isFinite(m.softCallTriggerPct) ? `${m.softCallTriggerPct.toFixed(1)}%` : "—"}`),
    ],
    [
      "Convertible Delta",
      m.delta !== undefined && Number.isFinite(m.delta) ? Number(m.delta.toFixed(4)) : "—",
      safeText(`IV ${m.impliedVolPct !== undefined && Number.isFinite(m.impliedVolPct) ? `${m.impliedVolPct.toFixed(2)}%` : "—"} / Edge ${m.cheapnessDollars !== undefined && Number.isFinite(m.cheapnessDollars) ? m.cheapnessDollars.toFixed(2) : "—"}`),
    ],
    [
      "Net Annual Arbitrage Carry",
      m.netAnnualCarry !== undefined && Number.isFinite(m.netAnnualCarry) ? { value: m.netAnnualCarry, styleIdx: moneyStyleIdx } : "—",
      safeText(`Carry % ${m.netCarryPct !== undefined && Number.isFinite(m.netCarryPct) ? `${m.netCarryPct.toFixed(2)}%` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: ConvertibleArbReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PRICE") return { value: v, styleIdx: priceStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(6));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" || c.unit === "PRICE" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const numCell = (v: number | undefined, isPrice = false): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? (isPrice ? { value: v, styleIdx: priceStyleIdx } : Number(v.toFixed(6))) : "—";

  const ratchetRows: SimpleSheetInput["rows"] = [
    ["Ratchet Tier", safeText(`Takeout Stock Price (${ccy})`), "Make-Whole Add'l Shares", "Total Conversion Ratio", safeText(`Make-Whole Ratchet Value (${ccy})`)],
  ];
  const rFirst = 2;
  for (const r of report.ratchetSchedule) {
    ratchetRows.push([
      safeText(r.tierLabel),
      numCell(r.stockPrice, true),
      numCell(r.additionalShares, false),
      numCell(r.totalConversionRatio, false),
      numCell(r.ratchetValue, true),
    ]);
  }
  if (report.ratchetSchedule.length > 0) {
    const rLast = ratchetRows.length;
    const addVals = report.ratchetSchedule.map((r) => r.additionalShares).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const ratioVals = report.ratchetSchedule.map((r) => r.totalConversionRatio).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const valVals = report.ratchetSchedule.map((r) => r.ratchetValue).filter((v): v is number => v !== undefined && Number.isFinite(v));
    ratchetRows.push([
      "Peak Make-Whole Ratchet Tier (Live Formulas)",
      "—",
      addVals.length > 0 ? { formula: `=MAX(C${rFirst}:C${rLast})`, value: Math.max(...addVals) } : "—",
      ratioVals.length > 0 ? { formula: `=MAX(D${rFirst}:D${rLast})`, value: Math.max(...ratioVals) } : "—",
      valVals.length > 0 ? { formula: `=MAX(E${rFirst}:E${rLast})`, value: Math.max(...valVals), styleIdx: priceStyleIdx } : "—",
    ]);
  } else {
    ratchetRows.push(["No Multi-Tier Ratchet Schedule Detected", numCell(m.stockPrice, true), numCell(m.makeWholeAddShares, false), numCell(m.ratchetTotalRatio, false), numCell(m.ratchetValue, true)]);
  }

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_ConvArb_Audit", rows: [...metaRows, ...summaryRows, ...checkRows] },
    { name: "_Crossfoot_Ratchet_Schedule", rows: ratchetRows },
  ]);
}

/**
 * Export Institutional Asset-Based Lending (ABL) Borrowing Base Certificate (BBC) Audit Workpaper (.xlsx)
 * with 2 live-formula tabs (`_Crossfoot_ABL_BBC_Audit` + `_Crossfoot_BBC_Schedule`).
 */
export function exportAblBorrowingBaseAuditXlsx(
  report: AblAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT132-17: Strip \r and Unicode line/paragraph separators (\u2028-\u2029) along with zero-width/BiDi controls BEFORE safeText!
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional ABL Borrowing Base Certificate (BBC) Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Borrower / Client", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.ablScore}/100 (${m.ablGrade})`)],
    ["Currency", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Net Borrowing Base",
      m.netBorrowingBase !== undefined && Number.isFinite(m.netBorrowingBase) ? { value: m.netBorrowingBase, styleIdx: moneyStyleIdx } : "—",
      safeText(`Gross BB ${m.grossBorrowingBase !== undefined && Number.isFinite(m.grossBorrowingBase) ? m.grossBorrowingBase.toFixed(2) : "—"} / Reserves ${m.totalReserves !== undefined && Number.isFinite(m.totalReserves) ? m.totalReserves.toFixed(2) : "—"}`),
    ],
    [
      "Effective Line Cap",
      m.effectiveLineCap !== undefined && Number.isFinite(m.effectiveLineCap) ? { value: m.effectiveLineCap, styleIdx: moneyStyleIdx } : "—",
      safeText(`Commitment ${m.totalCommitment !== undefined && Number.isFinite(m.totalCommitment) ? m.totalCommitment.toFixed(2) : "—"}`),
    ],
    [
      "Excess Availability",
      m.excessAvailability !== undefined && Number.isFinite(m.excessAvailability) ? { value: m.excessAvailability, styleIdx: moneyStyleIdx } : "—",
      safeText(`Avail % ${m.excessAvailabilityPct !== undefined && Number.isFinite(m.excessAvailabilityPct) ? `${m.excessAvailabilityPct.toFixed(2)}%` : "—"} / Utilization ${m.totalUtilization !== undefined && Number.isFinite(m.totalUtilization) ? m.totalUtilization.toFixed(2) : "—"}`),
    ],
    [
      "Springing Cash Dominion Cushion",
      m.dominionCushion !== undefined && Number.isFinite(m.dominionCushion) ? { value: m.dominionCushion, styleIdx: moneyStyleIdx } : "—",
      safeText(`Trigger ${m.dominionTriggerThreshold !== undefined && Number.isFinite(m.dominionTriggerThreshold) ? m.dominionTriggerThreshold.toFixed(2) : "—"}`),
    ],
    [
      "Effective Inventory Dual-Cap Advance Rate",
      m.invEffectiveAdvanceRatePct !== undefined && Number.isFinite(m.invEffectiveAdvanceRatePct) ? { value: m.invEffectiveAdvanceRatePct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`AR Rate ${m.arAdvanceRatePct !== undefined && Number.isFinite(m.arAdvanceRatePct) ? `${m.arAdvanceRatePct.toFixed(2)}%` : "—"} / NOLV ${m.invNolvPct !== undefined && Number.isFinite(m.invNolvPct) ? `${m.invNolvPct.toFixed(2)}%` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: AblAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "BBC Period",
      safeText(`Eligible AR (${ccy})`),
      safeText(`Eligible Inventory (${ccy})`),
      safeText(`Net Borrowing Base (${ccy})`),
      safeText(`Line Cap (${ccy})`),
      safeText(`Total Utilization (${ccy})`),
      safeText(`Excess Availability (${ccy})`),
    ],
  ];
  const sFirst = 2;
  for (const p of report.periodSchedule) {
    schedRows.push([
      safeText(p.periodLabel),
      moneyCell(p.eligibleAr),
      moneyCell(p.eligibleInventory),
      moneyCell(p.netBorrowingBase),
      moneyCell(p.effectiveLineCap),
      moneyCell(p.totalUtilization),
      moneyCell(p.excessAvailability),
    ]);
  }
  if (report.periodSchedule.length > 0) {
    const sLast = schedRows.length;
    const nbbVals = report.periodSchedule.map((p) => p.netBorrowingBase).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const capVals = report.periodSchedule.map((p) => p.effectiveLineCap).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const utilVals = report.periodSchedule.map((p) => p.totalUtilization).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const avVals = report.periodSchedule.map((p) => p.excessAvailability).filter((v): v is number => v !== undefined && Number.isFinite(v));
    schedRows.push([
      "Trough / Peak Summary (Live Formulas)",
      "—",
      "—",
      nbbVals.length > 0 ? { formula: `=MIN(D${sFirst}:D${sLast})`, value: Math.min(...nbbVals), styleIdx: moneyStyleIdx } : "—",
      capVals.length > 0 ? { formula: `=MIN(E${sFirst}:E${sLast})`, value: Math.min(...capVals), styleIdx: moneyStyleIdx } : "—",
      utilVals.length > 0 ? { formula: `=MAX(F${sFirst}:F${sLast})`, value: Math.max(...utilVals), styleIdx: moneyStyleIdx } : "—",
      avVals.length > 0 ? { formula: `=MIN(G${sFirst}:G${sLast})`, value: Math.min(...avVals), styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    schedRows.push([
      "Single-Period BBC Snapshot",
      moneyCell(m.eligibleAr),
      moneyCell(m.eligibleInventory),
      moneyCell(m.netBorrowingBase),
      moneyCell(m.effectiveLineCap),
      moneyCell(m.totalUtilization),
      moneyCell(m.excessAvailability),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_ABL_BBC_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_BBC_Schedule", rows: schedRows },
  ]);
}

/**
 * Export Institutional Real Estate Development Waterfall & LP/GP Promote Audit Workpaper (.xlsx)
 * with 2 live-formula tabs (`_Crossfoot_RE_Waterfall_Audit` + `_Crossfoot_Waterfall_Tiers`).
 */
export function exportReWaterfallAuditXlsx(
  report: ReWaterfallAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  // RT132-17: Strip \r and Unicode line/paragraph separators (\u2028-\u2029) along with zero-width/BiDi controls BEFORE safeText!
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Real Estate Development Waterfall & Promote Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Sponsor / JV", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.reScore}/100 (${m.reGrade})`)],
    ["Currency", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Total Development Cost",
      m.totalDevCost !== undefined && Number.isFinite(m.totalDevCost) ? { value: m.totalDevCost, styleIdx: moneyStyleIdx } : "—",
      safeText(`LTC ${m.ltcPct !== undefined && Number.isFinite(m.ltcPct) ? `${m.ltcPct.toFixed(2)}%` : "—"} / YoC ${m.yieldOnCostPct !== undefined && Number.isFinite(m.yieldOnCostPct) ? `${m.yieldOnCostPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "Net Distributable Proceeds",
      m.netDistributableProceeds !== undefined && Number.isFinite(m.netDistributableProceeds) ? { value: m.netDistributableProceeds, styleIdx: moneyStyleIdx } : "—",
      safeText(`Project EM ${m.projectEm !== undefined && Number.isFinite(m.projectEm) ? `${m.projectEm.toFixed(2)}x` : "—"} / Dev Spread ${m.devSpreadBps !== undefined && Number.isFinite(m.devSpreadBps) ? `${m.devSpreadBps.toFixed(0)} bps` : "—"}`),
    ],
    [
      "Total LP Distributions",
      m.totalLpDist !== undefined && Number.isFinite(m.totalLpDist) ? { value: m.totalLpDist, styleIdx: moneyStyleIdx } : "—",
      safeText(`LP EM ${m.lpEm !== undefined && Number.isFinite(m.lpEm) ? `${m.lpEm.toFixed(2)}x` : "—"} / LP IRR ${m.lpIrrPct !== undefined && Number.isFinite(m.lpIrrPct) ? `${m.lpIrrPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "Total GP Distributions",
      m.totalGpDist !== undefined && Number.isFinite(m.totalGpDist) ? { value: m.totalGpDist, styleIdx: moneyStyleIdx } : "—",
      safeText(`GP EM ${m.gpEm !== undefined && Number.isFinite(m.gpEm) ? `${m.gpEm.toFixed(2)}x` : "—"} / GP IRR ${m.gpIrrPct !== undefined && Number.isFinite(m.gpIrrPct) ? `${m.gpIrrPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "GP Promote ($)",
      m.gpPromoteDollars !== undefined && Number.isFinite(m.gpPromoteDollars) ? { value: m.gpPromoteDollars, styleIdx: moneyStyleIdx } : "—",
      safeText(`Eff GP Profit Share ${m.gpEffectiveProfitSharePct !== undefined && Number.isFinite(m.gpEffectiveProfitSharePct) ? `${m.gpEffectiveProfitSharePct.toFixed(2)}%` : "—"}${m.gpCatchUpPaid !== undefined && Number.isFinite(m.gpCatchUpPaid) ? ` / Catch-Up ${m.gpCatchUpPaid.toFixed(2)}` : ""}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: ReWaterfallAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const tierRows: SimpleSheetInput["rows"] = [
    [
      "Waterfall Tier",
      "Hurdle IRR (%)",
      "LP Split (%)",
      "GP Split (%)",
      safeText(`Tier Total (${ccy})`),
      safeText(`LP Distribution (${ccy})`),
      safeText(`GP Distribution (${ccy})`),
    ],
  ];
  const tFirst = 2;
  for (const t of report.waterfallTiers) {
    tierRows.push([
      safeText(t.tierLabel),
      pctCell(t.hurdleIrrPct),
      pctCell(t.lpSplitPct),
      pctCell(t.gpSplitPct),
      moneyCell(t.tierTotalDist),
      moneyCell(t.lpDist),
      moneyCell(t.gpDist),
    ]);
  }
  if (report.waterfallTiers.length > 0) {
    const tLast = tierRows.length;
    // RT132-17: Filter Number.isFinite so a single NaN/Infinity never corrupts live SUM cached values!
    const sumTot = report.waterfallTiers.reduce((s, t) => s + (t.tierTotalDist !== undefined && Number.isFinite(t.tierTotalDist) ? t.tierTotalDist : 0), 0);
    const sumLp = report.waterfallTiers.reduce((s, t) => s + (t.lpDist !== undefined && Number.isFinite(t.lpDist) ? t.lpDist : 0), 0);
    const sumGp = report.waterfallTiers.reduce((s, t) => s + (t.gpDist !== undefined && Number.isFinite(t.gpDist) ? t.gpDist : 0), 0);
    tierRows.push([
      "Total Waterfall Distributions (Live Formulas)",
      "—",
      "—",
      "—",
      { formula: `=SUM(E${tFirst}:E${tLast})`, value: sumTot, styleIdx: moneyStyleIdx },
      { formula: `=SUM(F${tFirst}:F${tLast})`, value: sumLp, styleIdx: moneyStyleIdx },
      { formula: `=SUM(G${tFirst}:G${tLast})`, value: sumGp, styleIdx: moneyStyleIdx },
    ]);
  } else {
    // RT132-17: Compute implied distribution split % (NOT co-invest %) in the no-tier summary fallback row!
    const impliedLpDistPct =
      m.netDistributableProceeds && m.netDistributableProceeds > 0 && m.totalLpDist !== undefined
        ? (m.totalLpDist / m.netDistributableProceeds) * 100
        : undefined;
    const impliedGpDistPct =
      m.netDistributableProceeds && m.netDistributableProceeds > 0 && m.totalGpDist !== undefined
        ? (m.totalGpDist / m.netDistributableProceeds) * 100
        : undefined;
    tierRows.push([
      "Summary Implied Distribution Split (No Tier Schedule)",
      pctCell(m.prefReturnPct),
      pctCell(impliedLpDistPct),
      pctCell(impliedGpDistPct),
      moneyCell(m.netDistributableProceeds),
      moneyCell(m.totalLpDist),
      moneyCell(m.totalGpDist),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_RE_Waterfall_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Waterfall_Tiers", rows: tierRows },
  ]);
}

/**
 * Crossfoot v14.3.0 (1,560 CANONICAL FUNCTIONS · 21st ENTERPRISE SUPER-ENGINE!):
 * Export Institutional CLO & Securitization OC/IC Coverage Tests, Par Build/Haircut,
 * Tranche Cash-Flow Waterfall & Equity Tranche IRR Audit Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_CLO_Audit` + `_Crossfoot_CLO_Tranches`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM`, `=MIN` formulas and full formula-injection neutralization.
 */
export function exportCloSecuritizationAuditXlsx(
  report: CloAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional CLO & Securitization OC/IC Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["CLO Manager / Deal", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.cloScore}/100 (${m.cloGrade})`)],
    ["Currency / Frequency", safeText(ccy), safeText(`${m.periodsPerYear}x/yr · ${report.evaluatedAtIso}`)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Adjusted Collateral Principal (ACPA)",
      m.acpa !== undefined && Number.isFinite(m.acpa) ? { value: m.acpa, styleIdx: moneyStyleIdx } : "—",
      safeText(`CCC ${m.cccBucketPct !== undefined && Number.isFinite(m.cccBucketPct) ? `${m.cccBucketPct.toFixed(2)}%` : "—"} / WAS ${m.wasBps !== undefined && Number.isFinite(m.wasBps) ? `${m.wasBps.toFixed(0)} bps` : "—"} / WARF ${m.warf !== undefined && Number.isFinite(m.warf) ? m.warf.toFixed(0) : "—"}`),
    ],
    [
      "Total Capital Structure",
      m.totalCapitalStructure !== undefined && Number.isFinite(m.totalCapitalStructure) ? { value: m.totalCapitalStructure, styleIdx: moneyStyleIdx } : "—",
      safeText(`Rated Debt ${m.totalRatedDebt !== undefined && Number.isFinite(m.totalRatedDebt) ? m.totalRatedDebt.toFixed(0) : "—"} / Equity ${m.subordinatedNotesPar !== undefined && Number.isFinite(m.subordinatedNotesPar) ? m.subordinatedNotesPar.toFixed(0) : "—"}`),
    ],
    [
      "Senior / Junior OC Ratio (%)",
      m.seniorOcRatioPct !== undefined && Number.isFinite(m.seniorOcRatioPct) ? { value: m.seniorOcRatioPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Senior Trig ${m.seniorOcTriggerPct !== undefined && Number.isFinite(m.seniorOcTriggerPct) ? `${m.seniorOcTriggerPct.toFixed(2)}%` : "—"} / Junior OC ${m.juniorOcRatioPct !== undefined && Number.isFinite(m.juniorOcRatioPct) ? `${m.juniorOcRatioPct.toFixed(2)}%` : "—"} (Trig ${m.juniorOcTriggerPct !== undefined && Number.isFinite(m.juniorOcTriggerPct) ? `${m.juniorOcTriggerPct.toFixed(2)}%` : "—"})`),
    ],
    [
      "Net Interest Available",
      m.netInterestAvailable !== undefined && Number.isFinite(m.netInterestAvailable) ? { value: m.netInterestAvailable, styleIdx: moneyStyleIdx } : "—",
      safeText(`Rated Tranche Interest ${m.totalRatedTrancheInterest !== undefined && Number.isFinite(m.totalRatedTrancheInterest) ? m.totalRatedTrancheInterest.toFixed(0) : "—"}`),
    ],
    [
      "Residual CLO Equity Distribution",
      m.residualEquityDist !== undefined && Number.isFinite(m.residualEquityDist) ? { value: m.residualEquityDist, styleIdx: moneyStyleIdx } : "—",
      safeText(`Ann. Equity Cash Yield ${m.annualizedEquityCashYieldPct !== undefined && Number.isFinite(m.annualizedEquityCashYieldPct) ? `${m.annualizedEquityCashYieldPct.toFixed(2)}%` : "—"}${m.equityIrrPct !== undefined && Number.isFinite(m.equityIrrPct) ? ` / Equity IRR ${m.equityIrrPct.toFixed(2)}%` : ""}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: CloAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const trancheRows: SimpleSheetInput["rows"] = [
    [
      "Tranche / Class",
      "Tier Type",
      safeText(`Par Balance (${ccy})`),
      "% of Cap Structure",
      "Spread (bps)",
      safeText(`Interest Due (${ccy})`),
      "OC Ratio (%)",
      "OC Trigger (%)",
      "IC Ratio (%)",
      "IC Trigger (%)",
    ],
  ];
  const tFirst = 2;
  for (const t of report.trancheSchedule) {
    trancheRows.push([
      safeText(t.trancheLabel),
      t.isEquity ? "Subordinated / Equity" : "Rated Debt",
      moneyCell(t.parBalance),
      pctCell(t.pctOfCapStruct),
      t.spreadBps !== undefined && Number.isFinite(t.spreadBps) ? Number(t.spreadBps.toFixed(1)) : "—",
      moneyCell(t.interestDue),
      pctCell(t.ocRatioPct),
      pctCell(t.ocTriggerPct),
      pctCell(t.icRatioPct),
      pctCell(t.icTriggerPct),
    ]);
  }
  if (report.trancheSchedule.length > 0) {
    const tLast = trancheRows.length;
    const sumPar = report.trancheSchedule.reduce((s, t) => s + (t.parBalance !== undefined && Number.isFinite(t.parBalance) ? t.parBalance : 0), 0);
    const sumPct = report.trancheSchedule.reduce((s, t) => s + (t.pctOfCapStruct !== undefined && Number.isFinite(t.pctOfCapStruct) ? t.pctOfCapStruct : 0), 0);
    const sumInt = report.trancheSchedule.reduce((s, t) => s + (t.interestDue !== undefined && Number.isFinite(t.interestDue) ? t.interestDue : 0), 0);
    const finiteOcs = report.trancheSchedule.map((t) => t.ocRatioPct).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const minOc = finiteOcs.length > 0 ? Math.min(...finiteOcs) : undefined;
    const finiteIcs = report.trancheSchedule.map((t) => t.icRatioPct).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const minIc = finiteIcs.length > 0 ? Math.min(...finiteIcs) : undefined;
    trancheRows.push([
      "Total / Min Coverage (Live Formulas)",
      "—",
      { formula: `=SUM(C${tFirst}:C${tLast})`, value: sumPar, styleIdx: moneyStyleIdx },
      { formula: `=SUM(D${tFirst}:D${tLast})`, value: sumPct / 100, styleIdx: pctStyleIdx },
      "—",
      { formula: `=SUM(F${tFirst}:F${tLast})`, value: sumInt, styleIdx: moneyStyleIdx },
      minOc !== undefined ? { formula: `=MIN(G${tFirst}:G${tLast})`, value: minOc / 100, styleIdx: pctStyleIdx } : "—",
      "—",
      minIc !== undefined ? { formula: `=MIN(I${tFirst}:I${tLast})`, value: minIc / 100, styleIdx: pctStyleIdx } : "—",
      "—",
    ]);
  } else {
    trancheRows.push([
      "Summary Capital Structure (No Tranche Schedule)",
      "Rated + Equity",
      moneyCell(m.totalCapitalStructure),
      m.totalCapitalStructure !== undefined && Number.isFinite(m.totalCapitalStructure) ? pctCell(100) : "—",
      m.wasBps !== undefined && Number.isFinite(m.wasBps) ? Number(m.wasBps.toFixed(1)) : "—",
      moneyCell(m.totalRatedTrancheInterest),
      pctCell(m.seniorOcRatioPct),
      pctCell(m.seniorOcTriggerPct),
      "—",
      "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CLO_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_CLO_Tranches", rows: trancheRows },
  ]);
}

/**
 * Crossfoot v14.4.0 (1,570 CANONICAL FUNCTIONS · 22nd ENTERPRISE SUPER-ENGINE!):
 * Export Institutional PE/VC Fund-of-Funds & Secondary LP Portfolio Audit Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_LP_Portfolio_Audit` + `_Crossfoot_LP_Funds`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM`, `=AVERAGE` formulas and formula-injection neutralization.
 */
export function exportPeSecondaryLpAuditXlsx(
  report: PeLpAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional PE/VC Fund-of-Funds & Secondary LP Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["LP / Fund-of-Funds", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.lpScore}/100 (${m.lpGrade})`)],
    ["Currency / Timestamp", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Total Commitment / Paid-In",
      m.totalCommitment !== undefined && Number.isFinite(m.totalCommitment) ? { value: m.totalCommitment, styleIdx: moneyStyleIdx } : "—",
      safeText(`Paid-In ${m.paidInCapital !== undefined && Number.isFinite(m.paidInCapital) ? m.paidInCapital.toFixed(0) : "—"} (${m.calledPct !== undefined && Number.isFinite(m.calledPct) ? `${m.calledPct.toFixed(2)}%` : "—"}) / Unfunded ${m.unfundedCommitment !== undefined && Number.isFinite(m.unfundedCommitment) ? m.unfundedCommitment.toFixed(0) : "—"}`),
    ],
    [
      "Portfolio TVPI (x)",
      m.tvpi !== undefined && Number.isFinite(m.tvpi) ? Number(m.tvpi.toFixed(4)) : "—",
      safeText(`DPI ${m.dpi !== undefined && Number.isFinite(m.dpi) ? `${m.dpi.toFixed(2)}x` : "—"} / RVPI ${m.rvpi !== undefined && Number.isFinite(m.rvpi) ? `${m.rvpi.toFixed(2)}x` : "—"} / Net IRR ${m.netIrrPct !== undefined && Number.isFinite(m.netIrrPct) ? `${m.netIrrPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "Over-Commitment / Liquidity Coverage",
      m.liquidityCoverageRatio !== undefined && Number.isFinite(m.liquidityCoverageRatio) ? Number(m.liquidityCoverageRatio.toFixed(4)) : "—",
      safeText(`Over-Commit ${m.overCommitmentRatioPct !== undefined && Number.isFinite(m.overCommitmentRatioPct) ? `${m.overCommitmentRatioPct.toFixed(1)}%` : "—"} / Fee Drag ${m.feeDragBps !== undefined && Number.isFinite(m.feeDragBps) ? `${m.feeDragBps.toFixed(0)} bps` : "—"}`),
    ],
    [
      "Secondary Purchase Price",
      m.purchasePrice !== undefined && Number.isFinite(m.purchasePrice) ? { value: m.purchasePrice, styleIdx: moneyStyleIdx } : "—",
      safeText(`% of NAV ${m.purchasePricePctOfNav !== undefined && Number.isFinite(m.purchasePricePctOfNav) ? `${m.purchasePricePctOfNav.toFixed(2)}%` : "—"} / Discount ${m.secondaryDiscountPct !== undefined && Number.isFinite(m.secondaryDiscountPct) ? `${m.secondaryDiscountPct.toFixed(2)}%` : "—"} / Day-1 Uplift ${m.day1UpliftPct !== undefined && Number.isFinite(m.day1UpliftPct) ? `${m.day1UpliftPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "KS-PME / Direct Alpha",
      m.ksPme !== undefined && Number.isFinite(m.ksPme) ? Number(m.ksPme.toFixed(4)) : "—",
      safeText(`Direct Alpha ${m.directAlphaBps !== undefined && Number.isFinite(m.directAlphaBps) ? `${m.directAlphaBps >= 0 ? "+" : ""}${m.directAlphaBps.toFixed(0)} bps` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: PeLpAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const multCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? Number(v.toFixed(4)) : "—";

  const fundRows: SimpleSheetInput["rows"] = [
    [
      "Underlying Fund",
      "Vintage",
      safeText(`Commitment (${ccy})`),
      safeText(`Paid-In (${ccy})`),
      safeText(`Unfunded (${ccy})`),
      safeText(`Distributions (${ccy})`),
      safeText(`Residual NAV (${ccy})`),
      "DPI (x)",
      "RVPI (x)",
      "TVPI (x)",
      "Net IRR (%)",
      "KS-PME (x)",
    ],
  ];
  const fFirst = 2;
  for (const fr of report.fundSchedule) {
    fundRows.push([
      safeText(fr.fundName),
      fr.vintageYear !== undefined && Number.isFinite(fr.vintageYear) ? fr.vintageYear : "—",
      moneyCell(fr.commitment),
      moneyCell(fr.paidIn),
      moneyCell(fr.unfunded),
      moneyCell(fr.distributions),
      moneyCell(fr.residualNav),
      multCell(fr.dpi),
      multCell(fr.rvpi),
      multCell(fr.tvpi),
      pctCell(fr.netIrrPct),
      multCell(fr.ksPme),
    ]);
  }
  if (report.fundSchedule.length > 0) {
    const fLast = fundRows.length;
    const sumC = report.fundSchedule.reduce((s, r) => s + (r.commitment !== undefined && Number.isFinite(r.commitment) ? r.commitment : 0), 0);
    const sumP = report.fundSchedule.reduce((s, r) => s + (r.paidIn !== undefined && Number.isFinite(r.paidIn) ? r.paidIn : 0), 0);
    const sumU = report.fundSchedule.reduce((s, r) => s + (r.unfunded !== undefined && Number.isFinite(r.unfunded) ? r.unfunded : 0), 0);
    const sumD = report.fundSchedule.reduce((s, r) => s + (r.distributions !== undefined && Number.isFinite(r.distributions) ? r.distributions : 0), 0);
    const sumN = report.fundSchedule.reduce((s, r) => s + (r.residualNav !== undefined && Number.isFinite(r.residualNav) ? r.residualNav : 0), 0);
    const wDpi = sumP > 0 ? sumD / sumP : undefined;
    const wRvpi = sumP > 0 ? sumN / sumP : undefined;
    const wTvpi = sumP > 0 ? (sumD + sumN) / sumP : undefined;
    // RT134-12: Compute Paid-In-Weighted KS-PME (matching the Paid-In-Weighted Portfolio Total row label!) instead of simple unweighted AVERAGE!
    const pmeWeightedNum = report.fundSchedule.reduce(
      (s, r) => s + (r.ksPme !== undefined && Number.isFinite(r.ksPme) && r.ksPme > 0 && r.paidIn !== undefined && Number.isFinite(r.paidIn) && r.paidIn > 0 ? r.paidIn * r.ksPme : 0),
      0,
    );
    const pmeWeightedDen = report.fundSchedule.reduce(
      (s, r) => s + (r.ksPme !== undefined && Number.isFinite(r.ksPme) && r.ksPme > 0 && r.paidIn !== undefined && Number.isFinite(r.paidIn) && r.paidIn > 0 ? r.paidIn : 0),
      0,
    );
    const wPme = pmeWeightedDen > 0 ? pmeWeightedNum / pmeWeightedDen : undefined;
    const sumRowIdx = fLast + 1;
    fundRows.push([
      "Paid-In-Weighted Portfolio Total (Live Formulas)",
      "—",
      { formula: `=SUM(C${fFirst}:C${fLast})`, value: sumC, styleIdx: moneyStyleIdx },
      { formula: `=SUM(D${fFirst}:D${fLast})`, value: sumP, styleIdx: moneyStyleIdx },
      { formula: `=SUM(E${fFirst}:E${fLast})`, value: sumU, styleIdx: moneyStyleIdx },
      { formula: `=SUM(F${fFirst}:F${fLast})`, value: sumD, styleIdx: moneyStyleIdx },
      { formula: `=SUM(G${fFirst}:G${fLast})`, value: sumN, styleIdx: moneyStyleIdx },
      wDpi !== undefined ? { formula: `=IF(D${sumRowIdx}>0,F${sumRowIdx}/D${sumRowIdx},0)`, value: Number(wDpi.toFixed(4)) } : "—",
      wRvpi !== undefined ? { formula: `=IF(D${sumRowIdx}>0,G${sumRowIdx}/D${sumRowIdx},0)`, value: Number(wRvpi.toFixed(4)) } : "—",
      wTvpi !== undefined ? { formula: `=IF(D${sumRowIdx}>0,(F${sumRowIdx}+G${sumRowIdx})/D${sumRowIdx},0)`, value: Number(wTvpi.toFixed(4)) } : "—",
      pctCell(m.netIrrPct),
      wPme !== undefined ? { formula: `=IF(SUMIF(L${fFirst}:L${fLast},">0",D${fFirst}:D${fLast})>0,SUMPRODUCT(D${fFirst}:D${fLast},L${fFirst}:L${fLast})/SUMIF(L${fFirst}:L${fLast},">0",D${fFirst}:D${fLast}),0)`, value: Number(wPme.toFixed(4)) } : "—",
    ]);
  } else {
    fundRows.push([
      "Summary Portfolio (No Underlying Fund Schedule)",
      "—",
      moneyCell(m.totalCommitment),
      moneyCell(m.paidInCapital),
      moneyCell(m.unfundedCommitment),
      moneyCell(m.cumulativeDistributions),
      moneyCell(m.residualNav),
      multCell(m.dpi),
      multCell(m.rvpi),
      multCell(m.tvpi),
      pctCell(m.netIrrPct),
      multCell(m.ksPme),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_LP_Portfolio_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_LP_Funds", rows: fundRows },
  ]);
}

/**
 * LANDMARK Crossfoot v14.5.0 (1,580 CANONICAL FUNCTIONS · 23rd ENTERPRISE SUPER-ENGINE!):
 * Export Institutional Commodity Trading, Energy Hedging Basis, Mark-to-Market VaR &
 * Collateral Margin Liquidity Audit Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_Commodity_Audit` + `_Crossfoot_Hedge_Book`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM`, `=MIN` formulas and full formula-injection neutralization.
 */
export function exportCommodityTradingVarAuditXlsx(
  report: CommodityAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Commodity Trading, Hedging Basis & MtM VaR Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Trading Desk / Producer", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.commodityScore}/100 (${m.commodityGrade})`)],
    ["Currency / Timestamp", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;

  const fmtAmtNote = (v: number | undefined) =>
    v !== undefined && Number.isFinite(v) ? formatSovereignMuniMoney(v, ccy) : "—";
  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Hedge Ratio (%)",
      m.hedgeRatioPct !== undefined && Number.isFinite(m.hedgeRatioPct) ? { value: m.hedgeRatioPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`ASC 815 Eff ${m.effectivenessRatioPct !== undefined && Number.isFinite(m.effectivenessRatioPct) ? `${m.effectivenessRatioPct.toFixed(1)}%` : "—"} / Basis ${m.basisDifferential !== undefined && Number.isFinite(m.basisDifferential) ? m.basisDifferential.toFixed(2) : "—"}`),
    ],
    [
      "Total Hedge & Trading P&L",
      m.totalHedgePnl !== undefined && Number.isFinite(m.totalHedgePnl) ? { value: m.totalHedgePnl, styleIdx: moneyStyleIdx } : "—",
      safeText(`Realized ${fmtAmtNote(m.realizedHedgePnl)} / Unrealized MtM ${fmtAmtNote(m.unrealizedMtmChange)}`),
    ],
    [
      "Net Derivative Fair Value",
      m.netDerivativeFairValue !== undefined && Number.isFinite(m.netDerivativeFairValue) ? { value: m.netDerivativeFairValue, styleIdx: moneyStyleIdx } : "—",
      safeText(`Net Realized Price ${m.netRealizedPrice !== undefined && Number.isFinite(m.netRealizedPrice) ? m.netRealizedPrice.toFixed(2) : "—"}`),
    ],
    [
      "Portfolio VaR",
      m.portfolioVar !== undefined && Number.isFinite(m.portfolioVar) ? { value: m.portfolioVar, styleIdx: moneyStyleIdx } : "—",
      safeText(`Limit ${fmtAmtNote(m.varLimit)} (${m.varUtilizationPct !== undefined && Number.isFinite(m.varUtilizationPct) ? `${m.varUtilizationPct.toFixed(1)}%` : "—"}) / CVaR ${fmtAmtNote(m.expectedShortfallCvar)}`),
    ],
    [
      "Total Margin Posted",
      m.totalMarginPosted !== undefined && Number.isFinite(m.totalMarginPosted) ? { value: m.totalMarginPosted, styleIdx: moneyStyleIdx } : "—",
      safeText(`Available Liquidity ${fmtAmtNote(m.availableMarginLiquidity)} / Coverage ${m.marginCoverageRatio !== undefined && Number.isFinite(m.marginCoverageRatio) ? `${m.marginCoverageRatio.toFixed(2)}x` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: CommodityAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const bookRows: SimpleSheetInput["rows"] = [
    [
      "Instrument / Commodity",
      "Hedge Type",
      "Volume",
      "Fixed / Strike Price",
      "Market / Curve Price",
      safeText(`Notional (${ccy})`),
      safeText(`Unrealized MtM (${ccy})`),
      safeText(`Realized P&L (${ccy})`),
      "ASC 815 Effectiveness (%)",
    ],
  ];
  const bFirst = 2;
  for (const hr of report.hedgeBook) {
    bookRows.push([
      safeText(hr.instrumentName),
      safeText(hr.hedgeType ?? "—"),
      hr.volume !== undefined && Number.isFinite(hr.volume) ? Number(hr.volume.toFixed(2)) : "—",
      hr.fixedPrice !== undefined && Number.isFinite(hr.fixedPrice) ? Number(hr.fixedPrice.toFixed(4)) : "—",
      hr.marketPrice !== undefined && Number.isFinite(hr.marketPrice) ? Number(hr.marketPrice.toFixed(4)) : "—",
      moneyCell(hr.notionalValue),
      moneyCell(hr.unrealizedMtm),
      moneyCell(hr.realizedPnl),
      pctCell(hr.effectivenessPct),
    ]);
  }
  if (report.hedgeBook.length > 0) {
    const bLast = bookRows.length;
    const hasVol = report.hedgeBook.some((r) => r.volume !== undefined && Number.isFinite(r.volume));
    const hasNot = report.hedgeBook.some((r) => r.notionalValue !== undefined && Number.isFinite(r.notionalValue));
    const hasMtm = report.hedgeBook.some((r) => r.unrealizedMtm !== undefined && Number.isFinite(r.unrealizedMtm));
    const hasReal = report.hedgeBook.some((r) => r.realizedPnl !== undefined && Number.isFinite(r.realizedPnl));
    const sumVol = report.hedgeBook.reduce((s, r) => s + (r.volume !== undefined && Number.isFinite(r.volume) ? r.volume : 0), 0);
    const sumNot = report.hedgeBook.reduce((s, r) => s + (r.notionalValue !== undefined && Number.isFinite(r.notionalValue) ? r.notionalValue : 0), 0);
    const sumMtm = report.hedgeBook.reduce((s, r) => s + (r.unrealizedMtm !== undefined && Number.isFinite(r.unrealizedMtm) ? r.unrealizedMtm : 0), 0);
    const sumReal = report.hedgeBook.reduce((s, r) => s + (r.realizedPnl !== undefined && Number.isFinite(r.realizedPnl) ? r.realizedPnl : 0), 0);
    const finiteEffs = report.hedgeBook.map((r) => r.effectivenessPct).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const minEff = finiteEffs.length > 0 ? Math.min(...finiteEffs) : undefined;
    bookRows.push([
      "Total Hedge Book / Min Effectiveness (Live Formulas)",
      "—",
      hasVol && Number.isFinite(sumVol) ? { formula: `=SUM(C${bFirst}:C${bLast})`, value: Number(sumVol.toFixed(2)) } : "—",
      "—",
      "—",
      hasNot && Number.isFinite(sumNot) ? { formula: `=SUM(F${bFirst}:F${bLast})`, value: sumNot, styleIdx: moneyStyleIdx } : "—",
      hasMtm && Number.isFinite(sumMtm) ? { formula: `=SUM(G${bFirst}:G${bLast})`, value: sumMtm, styleIdx: moneyStyleIdx } : "—",
      hasReal && Number.isFinite(sumReal) ? { formula: `=SUM(H${bFirst}:H${bLast})`, value: sumReal, styleIdx: moneyStyleIdx } : "—",
      minEff !== undefined ? { formula: `=MIN(I${bFirst}:I${bLast})`, value: minEff / 100, styleIdx: pctStyleIdx } : "—",
    ]);
  } else {
    bookRows.push([
      "Summary Hedge Position (No Book Schedule)",
      "Summary",
      m.hedgedVolume !== undefined && Number.isFinite(m.hedgedVolume) ? Number(m.hedgedVolume.toFixed(2)) : "—",
      m.collarFloor !== undefined && Number.isFinite(m.collarFloor) ? Number(m.collarFloor.toFixed(4)) : "—",
      m.benchmarkIndexPrice !== undefined && Number.isFinite(m.benchmarkIndexPrice) ? Number(m.benchmarkIndexPrice.toFixed(4)) : "—",
      "—",
      moneyCell(m.netDerivativeFairValue),
      moneyCell(m.realizedHedgePnl),
      pctCell(m.effectivenessRatioPct),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Commodity_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Hedge_Book", rows: bookRows },
  ]);
}

/**
 * Crossfoot v14.6.0 (1,590 CANONICAL FUNCTIONS · 24th ENTERPRISE SUPER-ENGINE!):
 * Export Institutional Sovereign & Municipal Bond Credit, Debt Sustainability Analysis (DSA),
 * MADS / DSCR Coverage & GASB 68 Unfunded Pension Liability Audit Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_Sovereign_Muni_Audit` + `_Crossfoot_Bond_Schedule`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM`, `=MIN` formulas and full formula-injection neutralization.
 */
export function exportSovereignMuniDsaAuditXlsx(
  report: SovereignMuniAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Sovereign & Municipal Credit, DSA & GASB 68 Pension Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Issuer / Municipality", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.muniScore}/100 (${m.muniGrade})`)],
    ["Currency / Timestamp", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;
  const fmtAmtNote = (v: number | undefined) =>
    v !== undefined && Number.isFinite(v) ? formatSovereignMuniMoney(v, ccy) : "—";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Gross Public Debt",
      m.grossPublicDebt !== undefined && Number.isFinite(m.grossPublicDebt) ? { value: m.grossPublicDebt, styleIdx: moneyStyleIdx } : "—",
      safeText(`Debt/GDP ${m.debtToGdpPct !== undefined && Number.isFinite(m.debtToGdpPct) ? `${m.debtToGdpPct.toFixed(1)}%` : "—"} / Net Debt ${fmtAmtNote(m.netPublicDebt)}`),
    ],
    [
      "Fiscal Balance",
      m.fiscalBalance !== undefined && Number.isFinite(m.fiscalBalance) ? { value: m.fiscalBalance, styleIdx: moneyStyleIdx } : "—",
      safeText(`Primary Bal ${fmtAmtNote(m.primaryBalance)} (${m.primaryBalancePctGdp !== undefined && Number.isFinite(m.primaryBalancePctGdp) ? `${m.primaryBalancePctGdp.toFixed(2)}% GDP` : "—"}) / Stabilizing ${m.debtStabilizingPrimaryPct !== undefined && Number.isFinite(m.debtStabilizingPrimaryPct) ? `${m.debtStabilizingPrimaryPct.toFixed(2)}%` : "—"}`),
    ],
    [
      "Interest Burden (% of Revenues)",
      m.interestBurdenPct !== undefined && Number.isFinite(m.interestBurdenPct) ? { value: m.interestBurdenPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Effective Rate ${m.effectiveInterestRatePct !== undefined && Number.isFinite(m.effectiveInterestRatePct) ? `${m.effectiveInterestRatePct.toFixed(2)}%` : "—"} / FX Debt ${m.fxDebtSharePct !== undefined && Number.isFinite(m.fxDebtSharePct) ? `${m.fxDebtSharePct.toFixed(1)}%` : "—"}`),
    ],
    [
      "Revenue Bond DSCR (x)",
      m.dscr !== undefined && Number.isFinite(m.dscr) ? Number(m.dscr.toFixed(4)) : "—",
      safeText(`MADS Cov ${m.madsCoverage !== undefined && Number.isFinite(m.madsCoverage) ? `${m.madsCoverage.toFixed(2)}x` : "—"} / DSRF ${fmtAmtNote(m.dsrfBalance)}`),
    ],
    [
      "GASB 68 Net Pension Liability",
      m.netPensionLiability !== undefined && Number.isFinite(m.netPensionLiability) ? { value: m.netPensionLiability, styleIdx: moneyStyleIdx } : "—",
      safeText(`Funded Ratio ${m.pensionFundedRatioPct !== undefined && Number.isFinite(m.pensionFundedRatioPct) ? `${m.pensionFundedRatioPct.toFixed(1)}%` : "—"} / Fixed Costs ${m.fixedCostBurdenPct !== undefined && Number.isFinite(m.fixedCostBurdenPct) ? `${m.fixedCostBurdenPct.toFixed(1)}%` : "—"}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: SovereignMuniAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))));
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Bond Series / Obligation",
      "Pledge / Lien",
      safeText(`Par Outstanding (${ccy})`),
      "Coupon (%)",
      "Maturity Year",
      safeText(`Annual Debt Service (${ccy})`),
      "Series DSCR (x)",
    ],
  ];
  const bFirst = 2;
  for (const br of report.bondSchedule) {
    schedRows.push([
      safeText(br.seriesName),
      safeText(br.pledgeType ?? "—"),
      moneyCell(br.parOutstanding),
      pctCell(br.couponPct),
      br.maturityYear !== undefined && Number.isFinite(br.maturityYear) ? br.maturityYear : "—",
      moneyCell(br.annualDebtService),
      br.dscr !== undefined && Number.isFinite(br.dscr) ? Number(br.dscr.toFixed(4)) : "—",
    ]);
  }
  if (report.bondSchedule.length > 0) {
    const bLast = schedRows.length;
    const hasPar = report.bondSchedule.some((r) => r.parOutstanding !== undefined && Number.isFinite(r.parOutstanding));
    const hasDs = report.bondSchedule.some((r) => r.annualDebtService !== undefined && Number.isFinite(r.annualDebtService));
    const sumPar = report.bondSchedule.reduce((s, r) => s + (r.parOutstanding !== undefined && Number.isFinite(r.parOutstanding) ? r.parOutstanding : 0), 0);
    const sumDs = report.bondSchedule.reduce((s, r) => s + (r.annualDebtService !== undefined && Number.isFinite(r.annualDebtService) ? r.annualDebtService : 0), 0);
    const finiteDscrs = report.bondSchedule.map((r) => r.dscr).filter((v): v is number => v !== undefined && Number.isFinite(v));
    const minDscr = finiteDscrs.length > 0 ? Math.min(...finiteDscrs) : undefined;
    schedRows.push([
      "Total Bond Schedule / Min DSCR (Live Formulas)",
      "—",
      hasPar && Number.isFinite(sumPar) ? { formula: `=SUM(C${bFirst}:C${bLast})`, value: sumPar, styleIdx: moneyStyleIdx } : "—",
      "—",
      "—",
      hasDs && Number.isFinite(sumDs) ? { formula: `=SUM(F${bFirst}:F${bLast})`, value: sumDs, styleIdx: moneyStyleIdx } : "—",
      minDscr !== undefined ? { formula: `=MIN(G${bFirst}:G${bLast})`, value: Number(minDscr.toFixed(4)) } : "—",
    ]);
  } else {
    schedRows.push([
      "Summary Debt Position (No Series Schedule)",
      "Summary",
      moneyCell(m.grossPublicDebt),
      pctCell(m.effectiveInterestRatePct),
      "—",
      moneyCell(m.annualDebtService),
      m.dscr !== undefined && Number.isFinite(m.dscr) ? Number(m.dscr.toFixed(4)) : "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Sovereign_Muni_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Bond_Schedule", rows: schedRows },
  ]);
}

/**
 * Crossfoot v14.7.0 (HISTORIC 1,600 CANONICAL FUNCTIONS · 25th ENTERPRISE SUPER-ENGINE!):
 * Export Institutional Quantitative Multi-Factor Portfolio Attribution, Brinson-Hood-Beebower (BHB / BF),
 * Sharpe / Sortino / Information Ratio, Tracking Error, Active Share & CAPM / Jensen's Alpha Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_Quant_Attribution` + `_Crossfoot_Brinson_Sectors`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM`, `=SUMPRODUCT` formulas and full formula-injection neutralization.
 */
export function exportQuantAttributionAuditXlsx(
  report: QuantAttribAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Quantitative Portfolio Attribution & Brinson-Hood-Beebower Audit Workpaper", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Strategy / Mandate", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.attribScore}/100 (${m.attribGrade})`)],
    ["Currency / Timestamp", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;
  const fmtPctNote = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtMultNote = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Portfolio / Benchmark / Active Return",
      m.activeReturnPct !== undefined && Number.isFinite(m.activeReturnPct) ? { value: m.activeReturnPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Port ${fmtPctNote(m.portfolioReturnPct)} vs Bmk ${fmtPctNote(m.benchmarkReturnPct)} / AUM ${m.portfolioAum !== undefined && Number.isFinite(m.portfolioAum) ? formatQuantMoney(m.portfolioAum, ccy) : "—"}`),
    ],
    [
      "Brinson BHB Total Attribution",
      (() => {
        const totAttr =
          m.totalAttributionPct !== undefined && Number.isFinite(m.totalAttributionPct)
            ? m.totalAttributionPct
            : m.allocationEffectPct !== undefined && m.selectionEffectPct !== undefined
              ? m.allocationEffectPct + m.selectionEffectPct + (m.interactionEffectPct ?? 0)
              : undefined;
        return totAttr !== undefined && Number.isFinite(totAttr) ? { value: totAttr / 100, styleIdx: pctStyleIdx } : "—";
      })(),
      safeText(`Alloc ${fmtPctNote(m.allocationEffectPct)} / Select ${fmtPctNote(m.selectionEffectPct)} / Inter ${fmtPctNote(m.interactionEffectPct)}`),
    ],
    [
      "Sharpe / Sortino / Information Ratio",
      m.sharpeRatio !== undefined && Number.isFinite(m.sharpeRatio) ? Number(m.sharpeRatio.toFixed(4)) : "—",
      safeText(`Sortino ${fmtMultNote(m.sortinoRatio)} / IR ${fmtMultNote(m.informationRatio)} / TE ${fmtPctNote(m.trackingErrorPct)}`),
    ],
    [
      "Active Share & Drawdown",
      m.activeSharePct !== undefined && Number.isFinite(m.activeSharePct) ? { value: m.activeSharePct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Sector LB ${fmtPctNote(m.sectorActiveShareLowerBoundPct)} / Max DD ${m.maxDrawdownPct !== undefined && Number.isFinite(m.maxDrawdownPct) ? `${Math.abs(m.maxDrawdownPct).toFixed(2)}%` : "—"} / Calmar ${fmtMultNote(m.calmarRatio)}`),
    ],
    [
      "CAPM Beta & Jensen's Alpha",
      m.jensensAlphaPct !== undefined && Number.isFinite(m.jensensAlphaPct) ? { value: m.jensensAlphaPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Beta ${m.portfolioBeta !== undefined && Number.isFinite(m.portfolioBeta) ? m.portfolioBeta.toFixed(2) : "—"} / R² ${fmtPctNote(m.rSquaredPct)} / CAPM Exp ${fmtPctNote(m.capmExpectedReturnPct)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: QuantAttribAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const pctCell = (v: number | undefined): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const sectorRows: SimpleSheetInput["rows"] = [
    [
      "Sector / Sleeve",
      "Port Wt (%)",
      "Bmk Wt (%)",
      "Active Wt (%)",
      "Port Ret (%)",
      "Bmk Ret (%)",
      "Allocation (%)",
      "Selection (%)",
      "Interaction (%)",
      "Total Effect (%)",
    ],
  ];
  const sFirst = 2;
  for (const sr of report.sectorSchedule) {
    sectorRows.push([
      safeText(sr.sectorName),
      pctCell(sr.portfolioWeightPct),
      pctCell(sr.benchmarkWeightPct),
      pctCell(sr.activeWeightPct ?? (sr.portfolioWeightPct !== undefined && sr.benchmarkWeightPct !== undefined ? sr.portfolioWeightPct - sr.benchmarkWeightPct : undefined)),
      pctCell(sr.portfolioReturnPct),
      pctCell(sr.benchmarkReturnPct),
      pctCell(sr.allocationEffectPct),
      pctCell(sr.selectionEffectPct),
      pctCell(sr.interactionEffectPct),
      pctCell(sr.totalEffectPct),
    ]);
  }
  if (report.sectorSchedule.length > 0) {
    const sLast = sectorRows.length;
    const allHaveWp = report.sectorSchedule.every((r) => r.portfolioWeightPct !== undefined && Number.isFinite(r.portfolioWeightPct));
    const allHaveWb = report.sectorSchedule.every((r) => r.benchmarkWeightPct !== undefined && Number.isFinite(r.benchmarkWeightPct));
    const allHaveRp = allHaveWp && report.sectorSchedule.every((r) => r.portfolioReturnPct !== undefined && Number.isFinite(r.portfolioReturnPct));
    const allHaveRb = allHaveWb && report.sectorSchedule.every((r) => r.benchmarkReturnPct !== undefined && Number.isFinite(r.benchmarkReturnPct));
    const hasAlloc = report.sectorSchedule.some((r) => r.allocationEffectPct !== undefined && Number.isFinite(r.allocationEffectPct));
    const hasSelect = report.sectorSchedule.some((r) => r.selectionEffectPct !== undefined && Number.isFinite(r.selectionEffectPct));
    const hasInter = report.sectorSchedule.some((r) => r.interactionEffectPct !== undefined && Number.isFinite(r.interactionEffectPct));
    const hasTotal = report.sectorSchedule.some((r) => r.totalEffectPct !== undefined && Number.isFinite(r.totalEffectPct));

    const sumWp = allHaveWp ? report.sectorSchedule.reduce((s, r) => s + r.portfolioWeightPct!, 0) / 100 : undefined;
    const sumWb = allHaveWb ? report.sectorSchedule.reduce((s, r) => s + r.benchmarkWeightPct!, 0) / 100 : undefined;
    const wRp = allHaveRp ? report.sectorSchedule.reduce((s, r) => s + (r.portfolioWeightPct! / 100) * (r.portfolioReturnPct! / 100), 0) : undefined;
    const wRb = allHaveRb ? report.sectorSchedule.reduce((s, r) => s + (r.benchmarkWeightPct! / 100) * (r.benchmarkReturnPct! / 100), 0) : undefined;
    const sumAlloc = hasAlloc ? report.sectorSchedule.reduce((s, r) => s + (r.allocationEffectPct ?? 0), 0) / 100 : undefined;
    const sumSelect = hasSelect ? report.sectorSchedule.reduce((s, r) => s + (r.selectionEffectPct ?? 0), 0) / 100 : undefined;
    const sumInter = hasInter ? report.sectorSchedule.reduce((s, r) => s + (r.interactionEffectPct ?? 0), 0) / 100 : undefined;
    const sumTotal = hasTotal ? report.sectorSchedule.reduce((s, r) => s + (r.totalEffectPct ?? 0), 0) / 100 : undefined;

    sectorRows.push([
      "Portfolio Total / Weighted Return (Live Formulas)",
      sumWp !== undefined ? { formula: `=SUM(B${sFirst}:B${sLast})`, value: sumWp, styleIdx: pctStyleIdx } : "—",
      sumWb !== undefined ? { formula: `=SUM(C${sFirst}:C${sLast})`, value: sumWb, styleIdx: pctStyleIdx } : "—",
      allHaveWp && allHaveWb ? { formula: `=SUM(D${sFirst}:D${sLast})`, value: (sumWp ?? 0) - (sumWb ?? 0), styleIdx: pctStyleIdx } : "—",
      wRp !== undefined ? { formula: `=SUMPRODUCT(B${sFirst}:B${sLast},E${sFirst}:E${sLast})`, value: wRp, styleIdx: pctStyleIdx } : "—",
      wRb !== undefined ? { formula: `=SUMPRODUCT(C${sFirst}:C${sLast},F${sFirst}:F${sLast})`, value: wRb, styleIdx: pctStyleIdx } : "—",
      sumAlloc !== undefined ? { formula: `=SUM(G${sFirst}:G${sLast})`, value: sumAlloc, styleIdx: pctStyleIdx } : "—",
      sumSelect !== undefined ? { formula: `=SUM(H${sFirst}:H${sLast})`, value: sumSelect, styleIdx: pctStyleIdx } : "—",
      sumInter !== undefined ? { formula: `=SUM(I${sFirst}:I${sLast})`, value: sumInter, styleIdx: pctStyleIdx } : "—",
      sumTotal !== undefined ? { formula: `=SUM(J${sFirst}:J${sLast})`, value: sumTotal, styleIdx: pctStyleIdx } : "—",
    ]);
  } else {
    sectorRows.push([
      "Portfolio Summary (No Sector Schedule)",
      "—",
      "—",
      "—",
      pctCell(m.portfolioReturnPct),
      pctCell(m.benchmarkReturnPct),
      pctCell(m.allocationEffectPct),
      pctCell(m.selectionEffectPct),
      pctCell(m.interactionEffectPct),
      pctCell(m.totalAttributionPct ?? m.activeReturnPct),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Quant_Attribution", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Brinson_Sectors", rows: sectorRows },
  ]);
}

/**
 * Crossfoot v14.8.0 (1,610 CANONICAL FUNCTIONS · 26th ENTERPRISE SUPER-ENGINE!):
 * Export Institutional Corporate Treasury Cash Pooling, Interest Rate Swap (IRS) / SOFR Curve,
 * Fixed-vs-Floating Debt Hedging, Modified Duration, DV01 / PV01 & Convexity Workpaper (.xlsx)
 * Two live-formula tabs (`_Crossfoot_Treasury_IRS_Audit` + `_Crossfoot_Swap_Debt_Book`) with
 * `=COUNTA`, `=COUNTIF`, `=SUM` formulas and full formula-injection neutralization.
 */
export function exportTreasuryIrsAuditXlsx(
  report: TreasuryIrsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const clip = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .slice(0, 32000);
  const safeText = (s: string) => {
    const c = clip(s);
    return /^[=+\-@\t\r\n]/.test(c) || /^[=+\-@]/.test(c.trimStart()) ? `'${c}` : c;
  };
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const isZeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(ccy);
  const moneyStyleIdx = ccy.toUpperCase() === "USD" ? 7 : isZeroDec ? 8 : 5;
  const pctStyleIdx = 4;

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Treasury Cash Pooling, IRS / SOFR Hedging & Duration / DV01 Audit", safeText(`v${report.version}`), safeText(report.sourceName || "—")],
    ["Entity / Treasurer", safeText(engagement?.clientName?.trim() || "—"), safeText(engagement?.engagementPeriod?.trim() || "—")],
    ["Prepared By / Reviewer", safeText(engagement?.preparedBy?.trim() || "—"), safeText(engagement?.reviewer?.trim() || "—")],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.treasuryScore}/100 (${m.treasuryGrade})`)],
    ["Currency / Timestamp", safeText(ccy), safeText(report.evaluatedAtIso)],
    [],
  ];

  const checkHeaderRow = metaRows.length + 12;
  const firstCheckRow = checkHeaderRow + 1;
  const lastCheckRow = Math.max(firstCheckRow, checkHeaderRow + report.checks.length);
  const hasChecks = report.checks.length > 0;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatTreasuryMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Summary Metric", "Value", "Formula / Notes"],
    [
      "Total Checks Executed",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live formula count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Watch (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Total Available Liquidity",
      m.availableLiquidity !== undefined && Number.isFinite(m.availableLiquidity) ? { value: m.availableLiquidity, styleIdx: moneyStyleIdx } : "—",
      safeText(`Trapped Cash ${fp(m.trappedCashPct)} / ST Coverage ${m.liquidityCoverageX !== undefined && Number.isFinite(m.liquidityCoverageX) ? `${m.liquidityCoverageX.toFixed(2)}x` : "—"} / Net Pool ${fm(m.netCashPool)}`),
    ],
    [
      "Gross Debt & Post-Swap Fixed Share",
      m.grossDebt !== undefined && Number.isFinite(m.grossDebt) ? { value: m.grossDebt, styleIdx: moneyStyleIdx } : "—",
      safeText(`Post-Swap Fixed ${fp(m.postSwapFixedPct)} (${fm(m.postSwapFixedDebt)}) / Floating ${fm(m.postSwapFloatingDebt)}`),
    ],
    [
      "Net Pay-Fixed / (Receive-Fixed) IRS Notional & MtM",
      m.netPayFixedSwapNotional !== undefined && Number.isFinite(m.netPayFixedSwapNotional) ? { value: m.netPayFixedSwapNotional, styleIdx: moneyStyleIdx } : "—",
      safeText(`SOFR ${fp(m.sofrRatePct)} / Swap Fixed ${fp(m.swapFixedRatePct)} / Carry ${fm(m.annualSwapCarry)} / Net MtM ${fm(m.netSwapMtm)}`),
    ],
    [
      "Modified Duration (yrs)",
      m.modifiedDurationYrs !== undefined && Number.isFinite(m.modifiedDurationYrs) ? Number(m.modifiedDurationYrs.toFixed(4)) : "—",
      safeText(`MacDur ${m.macaulayDurationYrs !== undefined && Number.isFinite(m.macaulayDurationYrs) ? `${m.macaulayDurationYrs.toFixed(2)} yrs` : "—"} / Convexity ${m.convexity !== undefined && Number.isFinite(m.convexity) ? m.convexity.toFixed(1) : "—"}`),
    ],
    [
      "Portfolio DV01 & +100 bps Shock",
      m.dv01 !== undefined && Number.isFinite(m.dv01) ? { value: m.dv01, styleIdx: moneyStyleIdx } : "—",
      safeText(`+100 bps MV Shock ${fp(m.rateShock100BpsPct)} / +100 bps Annual Interest ${fm(m.interestSensitivity100Bps)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: TreasuryIrsAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const bookRows: SimpleSheetInput["rows"] = [
    [
      "Instrument / Tranche",
      "Type",
      safeText(`Notional / Par (${ccy})`),
      "Coupon / Fixed (%)",
      "Spread (bps)",
      "Maturity (yrs)",
      "Mod Duration (yrs)",
      safeText(`DV01 (${ccy})`),
      safeText(`MtM Fair Value (${ccy})`),
    ],
  ];
  // RT138-08: Group Debt Tranches vs Off-Balance-Sheet IRS/Derivatives separately so Debt Principal + Swap Notional are NEVER double-counted!
  const debtBookRows = report.instrumentBook.filter((r) => r.instrumentType === "FIXED_DEBT" || r.instrumentType === "FLOATING_DEBT");
  const derivBookRows = report.instrumentBook.filter((r) => r.instrumentType !== "FIXED_DEBT" && r.instrumentType !== "FLOATING_DEBT");
  const pushInstRow = (r: TreasuryIrsAuditReport["instrumentBook"][number]) => {
    bookRows.push([
      safeText(r.instrumentName),
      safeText(r.rawTypeLabel ?? r.instrumentType ?? "—"),
      moneyCell(r.notional),
      pctCell(r.couponOrFixedPct),
      r.spreadBps !== undefined && Number.isFinite(r.spreadBps) ? Number(r.spreadBps.toFixed(1)) : "—",
      r.maturityYrs !== undefined && Number.isFinite(r.maturityYrs) ? Number(r.maturityYrs.toFixed(2)) : "—",
      r.modDurationYrs !== undefined && Number.isFinite(r.modDurationYrs) ? Number(r.modDurationYrs.toFixed(3)) : "—",
      moneyCell(r.dv01),
      moneyCell(r.mtmValue),
    ]);
  };
  const finiteSum = (vals: Array<number | undefined>) =>
    vals.reduce<number>((s, v) => s + (v !== undefined && Number.isFinite(v) ? v : 0), 0);

  if (report.instrumentBook.length > 0) {
    if (debtBookRows.length > 0) {
      const dFirst = bookRows.length + 1;
      for (const r of debtBookRows) pushInstRow(r);
      const dLast = bookRows.length;
      const hasNot = debtBookRows.some((r) => r.notional !== undefined && Number.isFinite(r.notional));
      const hasDv = debtBookRows.some((r) => r.dv01 !== undefined && Number.isFinite(r.dv01));
      const hasMtm = debtBookRows.some((r) => r.mtmValue !== undefined && Number.isFinite(r.mtmValue));
      bookRows.push([
        "Total Gross Debt (Par/Principal — Live Formulas)",
        "Debt Subtotal",
        hasNot ? { formula: `=SUM(C${dFirst}:C${dLast})`, value: finiteSum(debtBookRows.map((r) => r.notional)), styleIdx: moneyStyleIdx } : "—",
        "—",
        "—",
        "—",
        m.bookWeightedDurationYrs !== undefined && Number.isFinite(m.bookWeightedDurationYrs) ? Number(m.bookWeightedDurationYrs.toFixed(3)) : "—",
        hasDv ? { formula: `=SUM(H${dFirst}:H${dLast})`, value: finiteSum(debtBookRows.map((r) => r.dv01)), styleIdx: moneyStyleIdx } : "—",
        hasMtm ? { formula: `=SUM(I${dFirst}:I${dLast})`, value: finiteSum(debtBookRows.map((r) => r.mtmValue)), styleIdx: moneyStyleIdx } : "—",
      ]);
    }
    if (derivBookRows.length > 0) {
      const sFirst = bookRows.length + 1;
      for (const r of derivBookRows) pushInstRow(r);
      const sLast = bookRows.length;
      const hasNot = derivBookRows.some((r) => r.notional !== undefined && Number.isFinite(r.notional));
      const hasDv = derivBookRows.some((r) => r.dv01 !== undefined && Number.isFinite(r.dv01));
      const hasMtm = derivBookRows.some((r) => r.mtmValue !== undefined && Number.isFinite(r.mtmValue));
      bookRows.push([
        "Total IRS / Derivative Notional (Memo — Not Added to Debt)",
        "Swap / Hedge Memo",
        hasNot ? { formula: `=SUM(C${sFirst}:C${sLast})`, value: finiteSum(derivBookRows.map((r) => r.notional)), styleIdx: moneyStyleIdx } : "—",
        "—",
        "—",
        "—",
        "—",
        hasDv ? { formula: `=SUM(H${sFirst}:H${sLast})`, value: finiteSum(derivBookRows.map((r) => r.dv01)), styleIdx: moneyStyleIdx } : "—",
        hasMtm ? { formula: `=SUM(I${sFirst}:I${sLast})`, value: finiteSum(derivBookRows.map((r) => r.mtmValue)), styleIdx: moneyStyleIdx } : "—",
      ]);
    }
  } else {
    bookRows.push([
      "Treasury Summary (No Instrument Schedule)",
      "—",
      moneyCell(m.grossDebt),
      pctCell(m.wacdPct),
      m.creditSpreadBps !== undefined && Number.isFinite(m.creditSpreadBps) ? Number(m.creditSpreadBps.toFixed(1)) : "—",
      "—",
      m.modifiedDurationYrs !== undefined && Number.isFinite(m.modifiedDurationYrs) ? Number(m.modifiedDurationYrs.toFixed(3)) : "—",
      moneyCell(m.dv01),
      moneyCell(m.netSwapMtm),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Treasury_IRS_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Swap_Debt_Book", rows: bookRows },
  ]);
}

/**
 * Crossfoot v14.9.0 — Export Institutional Reinsurance Treaty, Catastrophe XoL Layering & Statutory Capital Audit
 * as a 2-tab live-formula `.xlsx` workpaper (`_Crossfoot_Reinsurance_Audit` + `_Crossfoot_Cat_XoL_Tower`).
 */
export function exportReinsuranceCatAuditXlsx(
  report: ReinsuranceAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatReinsMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Reinsurance Treaty, Catastrophe XoL & Statutory Capital Audit", "", `Engine v${report.version}`],
    ["Source Pack", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Cedant / Syndicate", safeText(meta?.clientName ?? "—"), ""],
    ["Treaty Year / Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.reinsScore}/100 (${m.reinsGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13;
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key Actuarial, Catastrophe XoL & Statutory Capital KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Net Written Premium (NWP) & Retention",
      m.netWrittenPremium !== undefined && Number.isFinite(m.netWrittenPremium) ? { value: m.netWrittenPremium, styleIdx: moneyStyleIdx } : "—",
      safeText(`GWP ${fm(m.grossWrittenPremium)} / Ceded ${fm(m.cededWrittenPremium)} / Retention ${fp(m.retentionRatioPct)}`),
    ],
    [
      "Combined Ratio (%)",
      m.combinedRatioPct !== undefined && Number.isFinite(m.combinedRatioPct) ? { value: m.combinedRatioPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Loss Ratio ${fp(m.lossRatioPct)} + Expense Ratio ${fp(m.expenseRatioPct)} / UW Income ${fm(m.underwritingIncome)}`),
    ],
    [
      "Net Catastrophe PML & % of Surplus",
      m.netPml !== undefined && Number.isFinite(m.netPml) ? { value: m.netPml, styleIdx: moneyStyleIdx } : "—",
      safeText(`Gross PML ${fm(m.grossPml)} − Ceded Recovery ${fm(m.cededCatRecovery)} / PML % Surplus ${fp(m.netPmlSurplusPct)}`),
    ],
    [
      "Solvency II SCR / NAIC RBC Coverage",
      m.scrRatioPct !== undefined && Number.isFinite(m.scrRatioPct)
        ? { value: m.scrRatioPct / 100, styleIdx: pctStyleIdx }
        : m.rbcRatioPct !== undefined && Number.isFinite(m.rbcRatioPct)
          ? { value: m.rbcRatioPct / 100, styleIdx: pctStyleIdx }
          : "—",
      safeText(`SCR ${fp(m.scrRatioPct)} / NAIC RBC ${fp(m.rbcRatioPct)} / Prem-to-Surplus ${fx(m.premiumToSurplusX)}`),
    ],
    [
      "Statutory Surplus & Total Loss Reserves",
      m.statutorySurplus !== undefined && Number.isFinite(m.statutorySurplus) ? { value: m.statutorySurplus, styleIdx: moneyStyleIdx } : "—",
      safeText(`Loss Reserves ${fm(m.totalLossReserves)} (IBNR Share ${fp(m.ibnrSharePct)}) / Blended RoL ${fp(m.blendedRolPct ?? m.towerBlendedRolPct)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: ReinsuranceAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const finiteSum = (vals: Array<number | undefined>) =>
    vals.reduce<number>((s, v) => s + (v !== undefined && Number.isFinite(v) ? v : 0), 0);

  const towerRows: SimpleSheetInput["rows"] = [
    [
      "Treaty / Cat Layer",
      "Structure / Type",
      safeText(`Attachment (${ccy})`),
      safeText(`Exhaustion (${ccy})`),
      safeText(`100% Limit (${ccy})`),
      "Placed (%)",
      safeText(`Placed Limit (${ccy})`),
      safeText(`Ceded Premium (${ccy})`),
      "Rate-on-Line (%)",
      safeText(`Ceded PML Recovery (${ccy})`),
    ],
  ];

  // RT139-08: Separate XoL / Stop-Loss layers from Proportional / Facultative treaties & compute Blended RoL on Placed Limit!
  const xolTypes = new Set(["CAT_XOL", "PER_RISK_XOL", "AGG_STOP_LOSS"]);
  const xolRows = report.treatyTower.filter((r) => xolTypes.has(r.treatyType ?? ""));
  const propRows = report.treatyTower.filter((r) => !xolTypes.has(r.treatyType ?? ""));
  const pushTowerRow = (r: ReinsuranceAuditReport["treatyTower"][number]) => {
    const rowIdx = towerRows.length + 1;
    const placeFrac = r.placementPct !== undefined && Number.isFinite(r.placementPct) ? r.placementPct / 100 : 1;
    const placedLimVal = r.limit !== undefined && Number.isFinite(r.limit) ? r.limit * placeFrac : undefined;
    const placedLimCell: SimpleSheetInput["rows"][number][number] =
      placedLimVal !== undefined
        ? r.placementPct !== undefined && Number.isFinite(r.placementPct)
          ? { formula: `=E${rowIdx}*F${rowIdx}`, value: placedLimVal, styleIdx: moneyStyleIdx }
          : { formula: `=E${rowIdx}`, value: placedLimVal, styleIdx: moneyStyleIdx }
        : "—";
    towerRows.push([
      safeText(r.layerName),
      safeText(r.rawTypeLabel ?? r.treatyType ?? "—"),
      moneyCell(r.attachment),
      moneyCell(r.exhaustion),
      moneyCell(r.limit),
      pctCell(r.placementPct),
      placedLimCell,
      moneyCell(r.premium),
      pctCell(r.rolPct),
      moneyCell(r.cededRecovery),
    ]);
  };

  if (report.treatyTower.length > 0) {
    if (xolRows.length > 0) {
      const firstRow = towerRows.length + 1;
      for (const r of xolRows) pushTowerRow(r);
      const lastRow = towerRows.length;
      const sumLim = finiteSum(xolRows.map((r) => r.limit));
      const sumPlacedLim = finiteSum(
        xolRows.map((r) => (r.limit !== undefined && Number.isFinite(r.limit) ? r.limit * ((r.placementPct ?? 100) / 100) : undefined)),
      );
      const sumPrem = finiteSum(xolRows.map((r) => r.premium));
      const sumRec = finiteSum(xolRows.map((r) => r.cededRecovery));
      const hasLim = xolRows.some((r) => r.limit !== undefined && Number.isFinite(r.limit));
      const hasPrem = xolRows.some((r) => r.premium !== undefined && Number.isFinite(r.premium));
      const hasRec = xolRows.some((r) => r.cededRecovery !== undefined && Number.isFinite(r.cededRecovery));
      const subRow = lastRow + 1;
      towerRows.push([
        "Total XoL / Catastrophe Tower (Live Formulas)",
        "XoL Tower Subtotal",
        "—",
        "—",
        hasLim ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumLim, styleIdx: moneyStyleIdx } : "—",
        "—",
        hasLim ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumPlacedLim, styleIdx: moneyStyleIdx } : "—",
        hasPrem ? { formula: `=SUM(H${firstRow}:H${lastRow})`, value: sumPrem, styleIdx: moneyStyleIdx } : "—",
        hasLim && hasPrem && sumPlacedLim > 0
          ? {
              formula: `=IF(G${subRow}>0,H${subRow}/G${subRow},0)`,
              value: sumPrem / sumPlacedLim,
              styleIdx: pctStyleIdx,
            }
          : "—",
        hasRec ? { formula: `=SUM(J${firstRow}:J${lastRow})`, value: sumRec, styleIdx: moneyStyleIdx } : "—",
      ]);
    }
    if (propRows.length > 0) {
      const pFirst = towerRows.length + 1;
      for (const r of propRows) pushTowerRow(r);
      const pLast = towerRows.length;
      const sumPrem = finiteSum(propRows.map((r) => r.premium));
      const sumRec = finiteSum(propRows.map((r) => r.cededRecovery));
      const hasPrem = propRows.some((r) => r.premium !== undefined && Number.isFinite(r.premium));
      const hasRec = propRows.some((r) => r.cededRecovery !== undefined && Number.isFinite(r.cededRecovery));
      towerRows.push([
        "Total Quota-Share / Proportional / Other Treaties (Memo)",
        "Proportional Subtotal",
        "—",
        "—",
        "—",
        "—",
        "—",
        hasPrem ? { formula: `=SUM(H${pFirst}:H${pLast})`, value: sumPrem, styleIdx: moneyStyleIdx } : "—",
        "—",
        hasRec ? { formula: `=SUM(J${pFirst}:J${pLast})`, value: sumRec, styleIdx: moneyStyleIdx } : "—",
      ]);
    }
  } else {
    towerRows.push([
      "Reinsurance Program Summary (No Tower Schedule)",
      "—",
      "—",
      "—",
      moneyCell(m.catTowerLimit),
      "—",
      moneyCell(m.catTowerLimit),
      moneyCell(m.catTowerPremium ?? m.cededWrittenPremium),
      pctCell(m.blendedRolPct),
      moneyCell(m.cededCatRecovery),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Reinsurance_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Cat_XoL_Tower", rows: towerRows },
  ]);
}

/**
 * Crossfoot v15.0.0 — LANDMARK Export Institutional Structured Credit CMBS / RMBS Prepayment,
 * Loss Waterfall & Subordination Audit (`_Crossfoot_CMBS_RMBS_Audit` + `_Crossfoot_Tranche_Waterfall`).
 */
export function exportCmbsRmbsAuditXlsx(
  report: CmbsRmbsAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatCmbsMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional CMBS / RMBS Prepayment (CPR/PSA/SMM), Loss Waterfall & Subordination Audit", "", `Engine v${report.version}`],
    ["Source Remittance / Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Deal / Trust", safeText(meta?.clientName ?? "—"), ""],
    ["Remittance Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.cmbsScore}/100 (${m.cmbsGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13; // exact first data row below header row 20!
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key CMBS / RMBS Prepayment, Credit & Waterfall KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Ending Pool Balance & Factor",
      m.endingPoolBalance !== undefined && Number.isFinite(m.endingPoolBalance) ? { value: m.endingPoolBalance, styleIdx: moneyStyleIdx } : "—",
      safeText(`Original ${fm(m.originalPoolBalance)} / Factor ${m.poolFactor !== undefined && Number.isFinite(m.poolFactor) ? m.poolFactor.toFixed(4) : "—"} / CPR ${fp(m.cprPct)} / SMM ${m.smmPct !== undefined && Number.isFinite(m.smmPct) ? `${m.smmPct.toFixed(4)}%` : "—"}`),
    ],
    [
      "Defaults, Severity & 60+ Delinquency",
      m.cdrPct !== undefined && Number.isFinite(m.cdrPct) ? { value: m.cdrPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`MDR ${m.mdrPct !== undefined && Number.isFinite(m.mdrPct) ? `${m.mdrPct.toFixed(4)}%` : "—"} / Severity ${fp(m.lossSeverityPct)} / Cum Loss ${fp(m.cumulativeLossPct)} / 60+ Delinq ${fp(m.delinquency60PlusPct)}`),
    ],
    [
      "Net WAC & Excess Spread",
      m.excessSpreadPct !== undefined && Number.isFinite(m.excessSpreadPct) ? { value: m.excessSpreadPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Gross WAC ${fp(m.grossWacPct)} / Net WAC ${fp(m.netWacPct)} / WA Coupon ${fp(m.waBondCouponPct)}`),
    ],
    [
      "Senior Credit Enhancement & Breakeven Default",
      m.totalCreditEnhancementPct !== undefined && Number.isFinite(m.totalCreditEnhancementPct)
        ? { value: m.totalCreditEnhancementPct / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`Subord ${fp(m.subordinationPct)} / OC ${fp(m.ocPct)} / Reserve ${fp(m.reserveAcctPct)} / Breakeven Default ${fp(m.breakevenDefaultPct)}`),
    ],
    [
      "CMBS Collateral (DSCR / LTV / Debt Yield)",
      m.debtYieldPct !== undefined && Number.isFinite(m.debtYieldPct) ? { value: m.debtYieldPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`WA DSCR ${fx(m.waDscrX)} / WA LTV ${fp(m.waLtvPct)} / NOI ${fm(m.poolNoi)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: CmbsRmbsAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const finiteSum = (vals: Array<number | undefined>) =>
    vals.reduce<number>((s, v) => s + (v !== undefined && Number.isFinite(v) ? v : 0), 0);

  const wfRows: SimpleSheetInput["rows"] = [
    [
      "Tranche Class",
      "Rating",
      "Class Type",
      safeText(`Original Balance (${ccy})`),
      safeText(`Current Balance (${ccy})`),
      "Pool Factor",
      "Coupon (%)",
      "Subordination / CE (%)",
      "WAL (yrs)",
      safeText(`Realized Loss (${ccy})`),
    ],
  ];

  const piTranches = report.tranches.filter((t) => !t.isIoClass);
  const ioTranches = report.tranches.filter((t) => t.isIoClass);
  const pushTrRow = (t: CmbsRmbsAuditReport["tranches"][number]) => {
    wfRows.push([
      safeText(t.trancheName),
      safeText(t.rating ?? "—"),
      t.isIoClass ? "IO (Notional)" : "P&I",
      moneyCell(t.originalBalance),
      moneyCell(t.currentBalance),
      t.poolFactor !== undefined && Number.isFinite(t.poolFactor) ? Number(t.poolFactor.toFixed(4)) : "—",
      pctCell(t.couponPct),
      pctCell(t.subordinationPct),
      t.walYrs !== undefined && Number.isFinite(t.walYrs) ? Number(t.walYrs.toFixed(2)) : "—",
      moneyCell(t.realizedLoss),
    ]);
  };

  if (report.tranches.length > 0) {
    if (piTranches.length > 0) {
      const firstRow = wfRows.length + 1;
      for (const t of piTranches) pushTrRow(t);
      const lastRow = wfRows.length;
      const sumOrig = finiteSum(piTranches.map((t) => t.originalBalance));
      const sumCurr = finiteSum(piTranches.map((t) => t.currentBalance));
      const sumLoss = finiteSum(piTranches.map((t) => t.realizedLoss));
      const hasOrig = piTranches.some((t) => t.originalBalance !== undefined && Number.isFinite(t.originalBalance));
      const hasCurr = piTranches.some((t) => t.currentBalance !== undefined && Number.isFinite(t.currentBalance));
      const hasCpn = piTranches.some((t) => t.couponPct !== undefined && Number.isFinite(t.couponPct));
      const hasWal = piTranches.some((t) => t.walYrs !== undefined && Number.isFinite(t.walYrs));
      const hasLoss = piTranches.some((t) => t.realizedLoss !== undefined && Number.isFinite(t.realizedLoss));
      const subRow = lastRow + 1;
      // RT140-11: Weight WA Coupon & WA WAL denominator strictly over tranches with non-blank ("<>—") coupon/WAL values!
      const allNonNegCurr = piTranches.every((t) => t.currentBalance === undefined || t.currentBalance >= 0);
      const cpnDenomVal = piTranches.reduce((s, t) => s + (t.couponPct !== undefined && t.currentBalance !== undefined && Number.isFinite(t.currentBalance) ? t.currentBalance : 0), 0);
      const cpnNumVal = piTranches.reduce((s, t) => s + (t.couponPct !== undefined && t.currentBalance !== undefined && Number.isFinite(t.currentBalance) ? t.currentBalance * (t.couponPct / 100) : 0), 0);
      const walDenomVal = piTranches.reduce((s, t) => s + (t.walYrs !== undefined && t.currentBalance !== undefined && Number.isFinite(t.currentBalance) ? t.currentBalance : 0), 0);
      const walNumVal = piTranches.reduce((s, t) => s + (t.walYrs !== undefined && t.currentBalance !== undefined && Number.isFinite(t.currentBalance) ? t.currentBalance * t.walYrs : 0), 0);
      wfRows.push([
        "Total P&I Tranches (Excl. IO Notional — Live Formulas)",
        "—",
        "P&I Subtotal",
        hasOrig ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumOrig, styleIdx: moneyStyleIdx } : "—",
        hasCurr ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumCurr, styleIdx: moneyStyleIdx } : "—",
        hasOrig && hasCurr && sumOrig > 0
          ? { formula: `=IF(D${subRow}>0,E${subRow}/D${subRow},0)`, value: Number((sumCurr / sumOrig).toFixed(4)) }
          : "—",
        hasCurr && hasCpn && allNonNegCurr && cpnDenomVal > 0
          ? {
              formula: `=IF(SUMIF(G${firstRow}:G${lastRow},"<>—",E${firstRow}:E${lastRow})>0,SUMPRODUCT(E${firstRow}:E${lastRow},G${firstRow}:G${lastRow})/SUMIF(G${firstRow}:G${lastRow},"<>—",E${firstRow}:E${lastRow}),0)`,
              value: cpnNumVal / cpnDenomVal,
              styleIdx: pctStyleIdx,
            }
          : "—",
        "—",
        hasCurr && hasWal && allNonNegCurr && walDenomVal > 0
          ? {
              formula: `=IF(SUMIF(I${firstRow}:I${lastRow},"<>—",E${firstRow}:E${lastRow})>0,SUMPRODUCT(E${firstRow}:E${lastRow},I${firstRow}:I${lastRow})/SUMIF(I${firstRow}:I${lastRow},"<>—",E${firstRow}:E${lastRow}),0)`,
              value: Number((walNumVal / walDenomVal).toFixed(2)),
            }
          : "—",
        hasLoss ? { formula: `=SUM(J${firstRow}:J${lastRow})`, value: sumLoss, styleIdx: moneyStyleIdx } : "—",
      ]);
    }
    if (ioTranches.length > 0) {
      for (const t of ioTranches) pushTrRow(t);
      wfRows.push([
        "Interest-Only (IO) Notional Classes (Memo — Excluded from P&I Total)",
        "—",
        "IO Memo",
        "—",
        "—",
        "—",
        "—",
        "—",
        "—",
        "—",
      ]);
    }
  } else {
    wfRows.push([
      "Collateral Pool Summary (No Tranche Schedule)",
      "—",
      "Pool",
      moneyCell(m.originalPoolBalance),
      moneyCell(m.endingPoolBalance),
      m.poolFactor !== undefined && Number.isFinite(m.poolFactor) ? Number(m.poolFactor.toFixed(4)) : "—",
      pctCell(m.waBondCouponPct),
      pctCell(m.totalCreditEnhancementPct),
      "—",
      moneyCell(m.cumulativeRealizedLoss),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CMBS_RMBS_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Tranche_Waterfall", rows: wfRows },
  ]);
}

/**
 * v15.1.0 (1,640 CANONICAL FNS · 29th ENTERPRISE SUPER-ENGINE!):
 * Export 2-tab live-formula Basel III / IV Bank Capital Adequacy, RWA Output Floor & Liquidity Audit
 * (`_Crossfoot_Basel_Capital_Audit` + `_Crossfoot_Basel_RWA_Schedule`).
 */
export function exportBaselCapitalAuditXlsx(
  report: BaselCapitalAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatBaselMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fbps = (v?: number) =>
    v !== undefined && Number.isFinite(v) ? `${v >= 0 ? "+" : ""}${v.toFixed(0)} bps` : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Basel III / IV Bank Capital Adequacy, RWA Output Floor & Liquidity Audit", "", `Engine v${report.version}`],
    ["Source Pillar 3 / Filing Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Institution / Client", safeText(meta?.clientName ?? "—"), ""],
    ["Reporting Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.baselScore}/100 (${m.baselGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  // summaryRows has 12 rows (title + 4 live counts + 5 KPI rows + blank + check header), so first data row = metaRows.length + 13 = 21!
  const firstCheckRow = metaRows.length + 13;
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key Basel III / IV Capital, RWA, Liquidity & CCAR KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "CET1 Capital & Ratio",
      m.cet1RatioPct !== undefined && Number.isFinite(m.cet1RatioPct) ? { value: m.cet1RatioPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`CET1 ${fm(m.cet1Capital)} / Required ${fp(m.requiredCet1Pct)} / MDA Headroom ${fbps(m.cet1HeadroomBps)}`),
    ],
    [
      "Tier 1 & Total Capital Ratios",
      m.totalCapitalRatioPct !== undefined && Number.isFinite(m.totalCapitalRatioPct)
        ? { value: m.totalCapitalRatioPct / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`Tier 1 ${fm(m.tier1Capital)} (${fp(m.tier1RatioPct)}) / Total Capital ${fm(m.totalCapital)}`),
    ],
    [
      "Total RWA & Basel IV Output Floor",
      m.totalRwa !== undefined && Number.isFinite(m.totalRwa) ? { value: m.totalRwa, styleIdx: moneyStyleIdx } : "—",
      safeText(`Std RWA ${fm(m.standardizedRwa)} / Output Floor ${fm(m.outputFloorRwa)} / RWA Density ${fp(m.rwaDensityPct)}`),
    ],
    [
      "Leverage (SLR) & Liquidity (LCR / NSFR)",
      m.lcrPct !== undefined && Number.isFinite(m.lcrPct) ? { value: m.lcrPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`SLR ${fp(m.slrPct)} / LCR ${fp(m.lcrPct)} / NSFR ${fp(m.nsfrPct)}`),
    ],
    [
      "CCAR Severely Adverse Stress & SCB",
      m.stressedCet1Pct !== undefined && Number.isFinite(m.stressedCet1Pct) ? { value: m.stressedCet1Pct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Stressed Min CET1 ${fp(m.stressedCet1Pct)} / Drawdown ${fbps(m.cet1DrawdownBps)} / SCB ${fp(m.scbPct)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: BaselCapitalAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "BPS") return Number(v.toFixed(1));
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const schedRows: SimpleSheetInput["rows"] = [
    [
      "Portfolio Segment",
      "Approach",
      safeText(`Exposure EAD (${ccy})`),
      "Avg Risk Weight (%)",
      safeText(`Modeled RWA (${ccy})`),
      safeText(`Standardized RWA (${ccy})`),
      safeText(`Floor-Adjusted RWA (${ccy})`),
      safeText(`Effective RWA (${ccy})`),
      safeText(`Allocated CET1 (${ccy})`),
    ],
  ];

  if (report.segments.length > 0) {
    const firstRow = 2;
    for (let idx = 0; idx < report.segments.length; idx++) {
      const s = report.segments[idx]!;
      const rNum = firstRow + idx;
      const effSegVal = s.floorAdjustedRwa ?? s.modeledRwa ?? s.standardizedRwa;
      // RT141-02: Per-row Effective RWA formula guarantees exact parity with engine fallback even on mixed IRB + Standardized segments!
      const effCell: SimpleSheetInput["rows"][number][number] =
        effSegVal !== undefined && Number.isFinite(effSegVal)
          ? {
              formula: `=IF(ISNUMBER(G${rNum}),G${rNum},IF(ISNUMBER(E${rNum}),E${rNum},IF(ISNUMBER(F${rNum}),F${rNum},0)))`,
              value: effSegVal,
              styleIdx: moneyStyleIdx,
            }
          : "—";
      schedRows.push([
        safeText(s.segmentName),
        safeText(s.approach ?? "—"),
        moneyCell(s.exposureEad),
        pctCell(s.avgRiskWeightPct),
        moneyCell(s.modeledRwa),
        moneyCell(s.standardizedRwa),
        moneyCell(s.floorAdjustedRwa),
        effCell,
        moneyCell(s.allocatedCet1),
      ]);
    }
    const lastRow = firstRow + report.segments.length - 1;
    const sumRow = lastRow + 1;
    const hasEad = report.segments.some((s) => s.exposureEad !== undefined && Number.isFinite(s.exposureEad));
    const hasMod = report.segments.some((s) => s.modeledRwa !== undefined && Number.isFinite(s.modeledRwa));
    const hasStd = report.segments.some((s) => s.standardizedRwa !== undefined && Number.isFinite(s.standardizedRwa));
    const hasFlr = report.segments.some((s) => s.floorAdjustedRwa !== undefined && Number.isFinite(s.floorAdjustedRwa));
    const hasEff = report.segments.some((s) => {
      const v = s.floorAdjustedRwa ?? s.modeledRwa ?? s.standardizedRwa;
      return v !== undefined && Number.isFinite(v);
    });
    const hasCet1 = report.segments.some((s) => s.allocatedCet1 !== undefined && Number.isFinite(s.allocatedCet1));
    const sumEad = report.segments.reduce((acc, s) => acc + (s.exposureEad !== undefined && Number.isFinite(s.exposureEad) ? s.exposureEad : 0), 0);
    const sumMod = report.segments.reduce((acc, s) => acc + (s.modeledRwa !== undefined && Number.isFinite(s.modeledRwa) ? s.modeledRwa : 0), 0);
    const sumStd = report.segments.reduce((acc, s) => acc + (s.standardizedRwa !== undefined && Number.isFinite(s.standardizedRwa) ? s.standardizedRwa : 0), 0);
    const sumFlr = report.segments.reduce((acc, s) => acc + (s.floorAdjustedRwa !== undefined && Number.isFinite(s.floorAdjustedRwa) ? s.floorAdjustedRwa : 0), 0);
    const sumEff = report.segments.reduce((acc, s) => {
      const v = s.floorAdjustedRwa ?? s.modeledRwa ?? s.standardizedRwa;
      return acc + (v !== undefined && Number.isFinite(v) ? v : 0);
    }, 0);
    const sumCet1 = report.segments.reduce((acc, s) => acc + (s.allocatedCet1 !== undefined && Number.isFinite(s.allocatedCet1) ? s.allocatedCet1 : 0), 0);

    schedRows.push([
      "Total / Weighted Average",
      "—",
      hasEad ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumEad, styleIdx: moneyStyleIdx } : "—",
      hasEad && sumEad > 0 && hasEff
        ? {
            formula: `=IF(C${sumRow}>0,H${sumRow}/C${sumRow},0)`,
            value: sumEff / sumEad,
            styleIdx: pctStyleIdx,
          }
        : "—",
      hasMod ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumMod, styleIdx: moneyStyleIdx } : "—",
      hasStd ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumStd, styleIdx: moneyStyleIdx } : "—",
      hasFlr ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumFlr, styleIdx: moneyStyleIdx } : "—",
      hasEff ? { formula: `=SUM(H${firstRow}:H${lastRow})`, value: sumEff, styleIdx: moneyStyleIdx } : "—",
      hasCet1 ? { formula: `=SUM(I${firstRow}:I${lastRow})`, value: sumCet1, styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    schedRows.push([
      "Consolidated Bank Summary (No Segment Schedule)",
      "—",
      moneyCell(m.totalLeverageExposure ?? m.totalAssets),
      pctCell(m.rwaDensityPct),
      moneyCell(m.irbRwa ?? m.totalRwa),
      moneyCell(m.standardizedRwa),
      moneyCell(m.outputFloorRwa ?? m.totalRwa),
      moneyCell(m.totalRwa),
      moneyCell(m.cet1Capital),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Basel_Capital_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Basel_RWA_Schedule", rows: schedRows },
  ]);
}

/**
 * HISTORIC v15.2.0 (1,650 CANONICAL FNS · 30th ENTERPRISE SUPER-ENGINE!!):
 * Export 2-tab live-formula Institutional Prime Brokerage, Hedge Fund Margin & Rule 15c3-3 Rehypothecation Audit
 * (`_Crossfoot_Prime_Margin_Audit` + `_Crossfoot_Prime_Book_Schedule`).
 */
export function exportPrimeBrokerageMarginAuditXlsx(
  report: PrimeBrokerageAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatPrimeMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fbps = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(0)} bps` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Prime Brokerage, Hedge Fund Margin (Reg T / TIMS) & Rehypothecation Audit", "", `Engine v${report.version}`],
    ["Source Prime Statement / Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Fund / Manager", safeText(meta?.clientName ?? "—"), ""],
    ["Valuation Date / Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.primeScore}/100 (${m.primeGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13; // row 21 exact!
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key Prime Brokerage Exposure, Margin Liquidity & Financing KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Fund Net Asset Value (NAV)",
      m.netAssetValue !== undefined && Number.isFinite(m.netAssetValue) ? { value: m.netAssetValue, styleIdx: moneyStyleIdx } : "—",
      safeText(`Long ${fm(m.longMarketValue)} / Short ${fm(m.shortMarketValue)} / GMV ${fm(m.grossMarketValue)}`),
    ],
    [
      "Gross & Net Exposure (%)",
      m.grossExposurePct !== undefined && Number.isFinite(m.grossExposurePct) ? { value: m.grossExposurePct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`Net ${fp(m.netExposurePct)} / Beta-Adj Net ${fp(m.betaAdjustedNetPct)} / L/S ${m.longShortRatioX !== undefined ? `${m.longShortRatioX.toFixed(2)}x` : "—"}`),
    ],
    [
      "Margin Requirement & Utilization",
      m.marginUtilizationPct !== undefined && Number.isFinite(m.marginUtilizationPct)
        ? { value: m.marginUtilizationPct / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`Margin Req ${fm(m.marginRequirement)} / Excess Margin ${fm(m.excessMargin)} (${fp(m.excessMarginPct)})`),
    ],
    [
      "Net Financing & HTB Stock Loan Drag",
      m.netFinancingDragBps !== undefined && Number.isFinite(m.netFinancingDragBps) ? Number(m.netFinancingDragBps.toFixed(1)) : "—",
      safeText(`Drag ${fbps(m.netFinancingDragBps)} / Debit Int ${fm(m.marginDebitInterest)} / HTB ${fm(m.htbBorrowCost)} / Rebate ${fm(m.shortRebateIncome)}`),
    ],
    [
      "SEC Rule 15c3-3 Rehypothecation & Prime Conc.",
      m.rehypothecationRatioPct !== undefined && Number.isFinite(m.rehypothecationRatioPct)
        ? { value: m.rehypothecationRatioPct / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`Rehypo ${fp(m.rehypothecationRatioPct)} (<=140% cap) / Max Single-Prime ${fp(m.maxSinglePrimeSharePct)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: PrimeBrokerageAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "BPS") return Number(v.toFixed(1));
    return Number(v.toFixed(4));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const bookRows: SimpleSheetInput["rows"] = [
    [
      "Book / Counterparty",
      "Prime Broker",
      safeText(`Long MV (${ccy})`),
      safeText(`Short MV (${ccy})`),
      safeText(`Gross MV (${ccy})`),
      safeText(`Net MV (${ccy})`),
      safeText(`Margin Req (${ccy})`),
      safeText(`Excess Margin (${ccy})`),
      "Avg Borrow Fee (bps)",
    ],
  ];

  if (report.books.length > 0) {
    const firstRow = 2;
    for (let i = 0; i < report.books.length; i++) {
      const b = report.books[i]!;
      const rNum = firstRow + i;
      // RT142-14: Include long-only / short-only books cleanly in per-row live Gross & Net formulas!
      const effGross =
        b.grossMv ??
        (b.longMv !== undefined || b.shortMv !== undefined ? Math.abs(b.longMv ?? 0) + Math.abs(b.shortMv ?? 0) : undefined);
      const effNet =
        b.netMv ??
        (b.longMv !== undefined || b.shortMv !== undefined ? (b.longMv ?? 0) - Math.abs(b.shortMv ?? 0) : undefined);
      bookRows.push([
        safeText(b.bookName),
        safeText(b.primeBroker ?? "—"),
        moneyCell(b.longMv),
        moneyCell(b.shortMv),
        b.grossMv !== undefined
          ? moneyCell(b.grossMv)
          : effGross !== undefined
            ? { formula: `=IF(ISNUMBER(C${rNum}),C${rNum},0)+IF(ISNUMBER(D${rNum}),D${rNum},0)`, value: effGross, styleIdx: moneyStyleIdx }
            : "—",
        b.netMv !== undefined
          ? moneyCell(b.netMv)
          : effNet !== undefined
            ? { formula: `=IF(ISNUMBER(C${rNum}),C${rNum},0)-IF(ISNUMBER(D${rNum}),D${rNum},0)`, value: effNet, styleIdx: moneyStyleIdx }
            : "—",
        moneyCell(b.marginReq),
        moneyCell(b.excessMargin),
        b.avgBorrowFeeBps !== undefined && Number.isFinite(b.avgBorrowFeeBps) ? Number(b.avgBorrowFeeBps.toFixed(1)) : "—",
      ]);
    }
    const lastRow = firstRow + report.books.length - 1;
    const hasL = report.books.some((b) => b.longMv !== undefined && Number.isFinite(b.longMv));
    const hasS = report.books.some((b) => b.shortMv !== undefined && Number.isFinite(b.shortMv));
    const hasG = report.books.some((b) => (b.grossMv ?? (b.longMv !== undefined || b.shortMv !== undefined ? Math.abs(b.longMv ?? 0) + Math.abs(b.shortMv ?? 0) : undefined)) !== undefined);
    const hasN = report.books.some((b) => (b.netMv ?? (b.longMv !== undefined || b.shortMv !== undefined ? (b.longMv ?? 0) - Math.abs(b.shortMv ?? 0) : undefined)) !== undefined);
    const hasM = report.books.some((b) => b.marginReq !== undefined && Number.isFinite(b.marginReq));
    const hasE = report.books.some((b) => b.excessMargin !== undefined && Number.isFinite(b.excessMargin));
    const sumL = report.books.reduce((a, b) => a + (b.longMv ?? 0), 0);
    const sumS = report.books.reduce((a, b) => a + (b.shortMv ?? 0), 0);
    const sumG = report.books.reduce((a, b) => a + (b.grossMv ?? (b.longMv !== undefined || b.shortMv !== undefined ? Math.abs(b.longMv ?? 0) + Math.abs(b.shortMv ?? 0) : 0)), 0);
    const sumN = report.books.reduce((a, b) => a + (b.netMv ?? (b.longMv !== undefined || b.shortMv !== undefined ? (b.longMv ?? 0) - Math.abs(b.shortMv ?? 0) : 0)), 0);
    const sumM = report.books.reduce((a, b) => a + (b.marginReq ?? 0), 0);
    const sumE = report.books.reduce((a, b) => a + (b.excessMargin ?? 0), 0);
    bookRows.push([
      "Total Multi-Prime Portfolio",
      "—",
      hasL ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumL, styleIdx: moneyStyleIdx } : "—",
      hasS ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumS, styleIdx: moneyStyleIdx } : "—",
      hasG ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumG, styleIdx: moneyStyleIdx } : "—",
      hasN ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumN, styleIdx: moneyStyleIdx } : "—",
      hasM ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumM, styleIdx: moneyStyleIdx } : "—",
      hasE ? { formula: `=SUM(H${firstRow}:H${lastRow})`, value: sumE, styleIdx: moneyStyleIdx } : "—",
      "—",
    ]);
  } else {
    bookRows.push([
      "Consolidated Prime Summary (No Book Schedule)",
      "—",
      moneyCell(m.longMarketValue),
      moneyCell(m.shortMarketValue),
      moneyCell(m.grossMarketValue),
      moneyCell(m.netMarketValue),
      moneyCell(m.marginRequirement),
      moneyCell(m.excessMargin),
      "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Prime_Margin_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Prime_Book_Schedule", rows: bookRows },
  ]);
}

/**
 * v15.3.0 (1,660 CANONICAL FNS · 31st ENTERPRISE SUPER-ENGINE):
 * Export 2-tab live-formula Institutional FX Derivatives, Cross-Currency Swap (XCCY),
 * CIP Basis, Garman-Kohlhagen Options Greeks & Volatility Smile Audit
 * (`_Crossfoot_FX_Deriv_Audit` + `_Crossfoot_FX_Trade_Book`).
 */
export function exportFxDerivativesVolAuditXlsx(
  report: FxDerivativesAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatFxdMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fr = (v?: number) => (v !== undefined && Number.isFinite(v) ? v.toFixed(5) : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional FX Derivatives, Cross-Currency Swap (XCCY), Garman-Kohlhagen & Volatility Smile Audit", "", `Engine v${report.version}`],
    ["Source FX Desk / Valuation Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Desk / Client", safeText(meta?.clientName ?? "—"), m.fxPair ? safeText(m.fxPair) : ""],
    ["Valuation Date / Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.fxdScore}/100 (${m.fxdGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13; // row 21 exact!
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key FX Forward, CIP Basis, Garman-Kohlhagen & Smile KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "FX Spot / Forward Rate",
      (m.spotRate ?? m.forwardRate) !== undefined && Number.isFinite(m.spotRate ?? m.forwardRate)
        ? Number((m.spotRate ?? m.forwardRate)!.toFixed(5))
        : "—",
      safeText(`Spot ${fr(m.spotRate)} / Fwd ${fr(m.forwardRate)} / CIP ${fr(m.cipImpliedForward)} / Points ${m.forwardPointsPips !== undefined ? `${m.forwardPointsPips.toFixed(1)} pips` : "—"}`),
    ],
    [
      "Cross-Currency (XCCY) CIP Basis (bps)",
      m.xccyBasisBps !== undefined && Number.isFinite(m.xccyBasisBps) ? Number(m.xccyBasisBps.toFixed(1)) : "—",
      safeText(`r_dom ${fp(m.domesticRatePct)} / r_for ${fp(m.foreignRatePct)} / Tenor ${m.tenorYrs !== undefined ? `${m.tenorYrs.toFixed(2)}y` : "—"}`),
    ],
    [
      "Garman-Kohlhagen Call / Put & Delta",
      (m.callPrice ?? m.putPrice) !== undefined && Number.isFinite(m.callPrice ?? m.putPrice)
        ? Number((m.callPrice ?? m.putPrice)!.toFixed(5))
        : "—",
      safeText(`Call ${fr(m.callPrice)} (Δ ${m.callDelta !== undefined ? m.callDelta.toFixed(4) : "—"}) / Put ${fr(m.putPrice)} (Δ ${m.putDelta !== undefined ? m.putDelta.toFixed(4) : "—"})`),
    ],
    [
      "FX Volatility Smile (ATM / 25Δ RR / 25Δ BF)",
      (m.atmVolPct ?? m.impliedVolPct) !== undefined && Number.isFinite(m.atmVolPct ?? m.impliedVolPct)
        ? { value: (m.atmVolPct ?? m.impliedVolPct)! / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`ATM ${fp(m.atmVolPct ?? m.impliedVolPct)} / 25Δ RR ${fp(m.rr25Pct)} / 25Δ BF ${fp(m.bf25Pct)}`),
    ],
    [
      "Cross-Currency Swap Net MTM & Book Notional",
      m.xccySwapMtm !== undefined && Number.isFinite(m.xccySwapMtm) ? { value: m.xccySwapMtm, styleIdx: moneyStyleIdx } : "—",
      safeText(`Dom Notional ${fm(m.domesticNotional)} / For Notional ${fm(m.foreignNotional)} / Book Notional ${fm(m.bookTotalNotional)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: FxDerivativesAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "BPS" || u === "PIPS") return Number(v.toFixed(1));
    if (u === "GREEK") return Number(v.toFixed(4));
    return Number(v.toFixed(5));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const tradeRows: SimpleSheetInput["rows"] = [
    [
      "Trade ID",
      "FX Pair",
      "Instrument",
      safeText(`Notional (${ccy})`),
      "Strike / Forward",
      "Tenor (Yrs)",
      "Implied Vol (%)",
      "Spot Delta",
      safeText(`MTM / PV (${ccy})`),
    ],
  ];

  if (report.trades.length > 0) {
    const firstRow = 2;
    for (const tr of report.trades) {
      tradeRows.push([
        safeText(tr.tradeId),
        safeText(tr.pair ?? "—"),
        safeText(tr.instrumentType ?? "—"),
        moneyCell(tr.notional),
        tr.strikeOrRate !== undefined && Number.isFinite(tr.strikeOrRate) ? Number(tr.strikeOrRate.toFixed(5)) : "—",
        tr.tenorYrs !== undefined && Number.isFinite(tr.tenorYrs) ? Number(tr.tenorYrs.toFixed(3)) : "—",
        tr.impliedVolPct !== undefined && Number.isFinite(tr.impliedVolPct) ? { value: tr.impliedVolPct / 100, styleIdx: pctStyleIdx } : "—",
        tr.delta !== undefined && Number.isFinite(tr.delta) ? Number(tr.delta.toFixed(4)) : "—",
        moneyCell(tr.mtmPv),
      ]);
    }
    const lastRow = firstRow + report.trades.length - 1;
    const hasNot = report.trades.some((t) => t.notional !== undefined && Number.isFinite(t.notional));
    const hasMtm = report.trades.some((t) => t.mtmPv !== undefined && Number.isFinite(t.mtmPv));
    const sumNot = report.trades.reduce((a, t) => a + (t.notional ?? 0), 0);
    const sumMtm = report.trades.reduce((a, t) => a + (t.mtmPv ?? 0), 0);
    tradeRows.push([
      "Total FX Derivatives Book",
      "—",
      "—",
      hasNot ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumNot, styleIdx: moneyStyleIdx } : "—",
      "—",
      "—",
      "—",
      "—",
      hasMtm ? { formula: `=SUM(I${firstRow}:I${lastRow})`, value: sumMtm, styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    tradeRows.push([
      "Consolidated FX Summary (No Trade Schedule)",
      safeText(m.fxPair ?? "—"),
      "FX Desk Summary",
      moneyCell(m.domesticNotional),
      m.strikeRate !== undefined && Number.isFinite(m.strikeRate) ? Number(m.strikeRate.toFixed(5)) : "—",
      m.tenorYrs !== undefined && Number.isFinite(m.tenorYrs) ? Number(m.tenorYrs.toFixed(3)) : "—",
      (m.atmVolPct ?? m.impliedVolPct) !== undefined && Number.isFinite(m.atmVolPct ?? m.impliedVolPct)
        ? { value: (m.atmVolPct ?? m.impliedVolPct)! / 100, styleIdx: pctStyleIdx }
        : "—",
      m.callDelta !== undefined && Number.isFinite(m.callDelta) ? Number(m.callDelta.toFixed(4)) : "—",
      moneyCell(m.xccySwapMtm),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_FX_Deriv_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_FX_Trade_Book", rows: tradeRows },
  ]);
}

/**
 * v15.4.0 (1,670 CANONICAL FNS · 32nd ENTERPRISE SUPER-ENGINE):
 * Export 2-tab live-formula Institutional Insurance ALM, Key Rate Duration (KRD) Gap,
 * Redington Convexity Immunization & NAIC RBC / Solvency II Stress Audit
 * (`_Crossfoot_Insurance_ALM_Audit` + `_Crossfoot_ALM_KRD_Profile`).
 */
export function exportInsuranceAlmAuditXlsx(
  report: InsuranceAlmAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatAlmMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fy = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)} yrs` : "—");
  const fbps = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} bps` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Insurance ALM, Key Rate Duration (KRD), Convexity Immunization & Solvency Audit", "", `Engine v${report.version}`],
    ["Source Insurer ALM Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Insurer / Entity", safeText(meta?.clientName ?? "—"), ""],
    ["Valuation Date / Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.almScore}/100 (${m.almGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13; // row 21 exact!
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key Insurance ALM Solvency, Duration Gap, Spread & Capital KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Statutory Surplus & A/L Coverage",
      m.statutorySurplus !== undefined && Number.isFinite(m.statutorySurplus)
        ? { value: m.statutorySurplus, styleIdx: moneyStyleIdx }
        : "—",
      safeText(`Assets ${fm(m.investedAssets)} / Liabilities ${fm(m.policyholderLiabilities)} / A/L ${fp(m.assetToLiabilityPct)}`),
    ],
    [
      "Modified Duration Gap (yrs) & Net DV01",
      m.durationGapYrs !== undefined && Number.isFinite(m.durationGapYrs) ? Number(m.durationGapYrs.toFixed(2)) : "—",
      safeText(`Asset Dur ${fy(m.assetDurationYrs)} / Liab Dur ${fy(m.liabilityDurationYrs)} / Net DV01 ${fm(m.netSurplusDv01)}`),
    ],
    [
      "Redington Convexity Gap & ±100 bps Shocks",
      m.convexityGap !== undefined && Number.isFinite(m.convexityGap) ? Number(m.convexityGap.toFixed(2)) : "—",
      safeText(`+100bp ΔSurplus ${fm(m.surplusImpactUp100)} / -100bp ΔSurplus ${fm(m.surplusImpactDown100)}`),
    ],
    [
      "Earned-vs-Credited Net Investment Spread (bps)",
      m.netInvestmentSpreadBps !== undefined && Number.isFinite(m.netInvestmentSpreadBps) ? Number(m.netInvestmentSpreadBps.toFixed(1)) : "—",
      safeText(`Yield ${fp(m.portfolioYieldPct)} / Credited ${fp(m.creditedRatePct)} / Spread ${fbps(m.netInvestmentSpreadBps)}`),
    ],
    [
      m.naicRbcRatioPct !== undefined
        ? "NAIC RBC Ratio (Primary Capital Metric)"
        : m.solvency2RatioPct !== undefined
          ? "Solvency II SCR Ratio (Primary Capital Metric)"
          : m.cftLiquidityPct !== undefined
            ? "CFT 12M Liquidity Coverage Ratio"
            : "NAIC RBC / Solvency II SCR / CFT Liquidity",
      (m.naicRbcRatioPct ?? m.solvency2RatioPct ?? m.cftLiquidityPct) !== undefined &&
      Number.isFinite(m.naicRbcRatioPct ?? m.solvency2RatioPct ?? m.cftLiquidityPct)
        ? { value: (m.naicRbcRatioPct ?? m.solvency2RatioPct ?? m.cftLiquidityPct)! / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`NAIC RBC ${fp(m.naicRbcRatioPct)} / Solvency II SCR ${fp(m.solvency2RatioPct)} / CFT Liq ${fp(m.cftLiquidityPct)}`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: InsuranceAlmAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "BPS") return Number(v.toFixed(1));
    return Number(v.toFixed(3));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const krdRows: SimpleSheetInput["rows"] = [
    [
      "Tenor Bucket",
      "Asset KRD (yrs)",
      "Liability KRD (yrs)",
      "KRD Gap (yrs)",
      safeText(`Asset DV01 (${ccy})`),
      safeText(`Liability DV01 (${ccy})`),
      safeText(`Net DV01 (${ccy})`),
    ],
  ];

  if (report.krdBuckets.length > 0) {
    const firstRow = 2;
    // RT144-06: Accumulate EXACT rounded cell values emitted in B/C/D (skipping "—" rows!) and include E/F DV01 totals!
    let sumA = 0;
    let sumL = 0;
    let sumG = 0;
    let sumADv = 0;
    let sumLDv = 0;
    let sumNDv = 0;
    let hasA = false;
    let hasL = false;
    let hasG = false;
    let hasADv = false;
    let hasLDv = false;
    let hasNDv = false;

    for (let i = 0; i < report.krdBuckets.length; i++) {
      const b = report.krdBuckets[i]!;
      const rNum = firstRow + i;
      const aRound = b.assetKrd !== undefined && Number.isFinite(b.assetKrd) ? Number(b.assetKrd.toFixed(3)) : undefined;
      const lRound = b.liabilityKrd !== undefined && Number.isFinite(b.liabilityKrd) ? Number(b.liabilityKrd.toFixed(3)) : undefined;
      const gExplicit = b.krdGap !== undefined && Number.isFinite(b.krdGap) ? Number(b.krdGap.toFixed(3)) : undefined;
      const gDerived = gExplicit === undefined && aRound !== undefined && lRound !== undefined ? Number((aRound - lRound).toFixed(3)) : undefined;
      const gRound = gExplicit ?? gDerived;

      if (aRound !== undefined) { sumA += aRound; hasA = true; }
      if (lRound !== undefined) { sumL += lRound; hasL = true; }
      if (gRound !== undefined) { sumG += gRound; hasG = true; }
      if (b.assetDv01 !== undefined && Number.isFinite(b.assetDv01)) { sumADv += b.assetDv01; hasADv = true; }
      if (b.liabilityDv01 !== undefined && Number.isFinite(b.liabilityDv01)) { sumLDv += b.liabilityDv01; hasLDv = true; }
      if (b.netDv01 !== undefined && Number.isFinite(b.netDv01)) { sumNDv += b.netDv01; hasNDv = true; }

      krdRows.push([
        safeText(b.tenor),
        aRound !== undefined ? aRound : "—",
        lRound !== undefined ? lRound : "—",
        gExplicit !== undefined
          ? gExplicit
          : gDerived !== undefined
            ? { formula: `=B${rNum}-C${rNum}`, value: gDerived }
            : "—",
        moneyCell(b.assetDv01),
        moneyCell(b.liabilityDv01),
        moneyCell(b.netDv01),
      ]);
    }
    const lastRow = firstRow + report.krdBuckets.length - 1;
    krdRows.push([
      "Total KRD Profile",
      hasA ? { formula: `=SUM(B${firstRow}:B${lastRow})`, value: Number(sumA.toFixed(3)) } : "—",
      hasL ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: Number(sumL.toFixed(3)) } : "—",
      hasG ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: Number(sumG.toFixed(3)) } : "—",
      hasADv ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumADv, styleIdx: moneyStyleIdx } : "—",
      hasLDv ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumLDv, styleIdx: moneyStyleIdx } : "—",
      hasNDv ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumNDv, styleIdx: moneyStyleIdx } : "—",
    ]);
  } else {
    krdRows.push([
      "Consolidated Duration Summary (No KRD Schedule)",
      m.assetDurationYrs !== undefined && Number.isFinite(m.assetDurationYrs) ? Number(m.assetDurationYrs.toFixed(3)) : "—",
      m.liabilityDurationYrs !== undefined && Number.isFinite(m.liabilityDurationYrs) ? Number(m.liabilityDurationYrs.toFixed(3)) : "—",
      m.durationGapYrs !== undefined && Number.isFinite(m.durationGapYrs) ? Number(m.durationGapYrs.toFixed(3)) : "—",
      moneyCell(m.assetDv01),
      moneyCell(m.liabilityDv01),
      moneyCell(m.netSurplusDv01),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Insurance_ALM_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_ALM_KRD_Profile", rows: krdRows },
  ]);
}

/**
 * LANDMARK v15.5.0 (1,680 CANONICAL FNS · 33rd ENTERPRISE SUPER-ENGINE):
 * Export 2-tab live-formula Institutional Pension Plan & Endowment LDI (ASC 715, Corridor & Glidepath) Audit
 * (`_Crossfoot_Pension_LDI_Audit` + `_Crossfoot_LDI_Mandate_Book`).
 */
export function exportPensionLdiAuditXlsx(
  report: PensionLdiAuditReport,
  meta?: EngagementMetadata,
): Uint8Array {
  const safeText = (v: unknown): string => {
    const s = String(v ?? "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .slice(0, 32000);
    return /^(?:[=+\-@\t\r\n]|\s+[=+\-@])/.test(s) ? `'${s}` : s;
  };

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatLdiMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Pension Plan & Endowment LDI (ASC 715, Corridor & Glidepath) Audit", "", `Engine v${report.version}`],
    ["Source Pension / LDI Valuation Model", safeText(report.sourceName), report.sourceKind.toUpperCase()],
    ["Plan Sponsor / Endowment", safeText(meta?.clientName ?? "—"), ""],
    ["Measurement Date / Period", safeText(meta?.engagementPeriod ?? "—"), ""],
    ["Prepared By / Reviewer", safeText(`${meta?.preparedBy ?? "—"} / ${meta?.reviewer ?? "—"}`), ""],
    ["Evaluated At (UTC)", safeText(report.evaluatedAtIso), ""],
    ["Overall Status / Score", safeText(report.overallStatus), safeText(`${m.ldiScore}/100 (${m.ldiGrade})`)],
    [],
  ];

  const hasChecks = report.checks.length > 0;
  const firstCheckRow = metaRows.length + 13; // row 21 exact!
  const lastCheckRow = firstCheckRow + Math.max(0, report.checks.length - 1);

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Key Pension Funded Status, ASC 715 Roll-Forward & LDI Hedge KPIs", "Value", "Context"],
    [
      "Total Audit Proofs",
      hasChecks ? { formula: `=COUNTA(A${firstCheckRow}:A${lastCheckRow})`, value: report.checks.length } : 0,
      "Live proof count",
    ],
    [
      "Checks Passed (GREEN)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"PASS")`, value: report.passCount } : 0,
      "Live PASS count",
    ],
    [
      "Checks Warning (AMBER)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"WARNING")`, value: report.warningCount } : 0,
      "Live WARNING count",
    ],
    [
      "Checks Failed (RED)",
      hasChecks ? { formula: `=COUNTIF(G${firstCheckRow}:G${lastCheckRow},"FAIL")`, value: report.failCount } : 0,
      "Live FAIL count",
    ],
    [
      "Net Funded Status (Plan Assets − PBO)",
      m.fundedStatus !== undefined && Number.isFinite(m.fundedStatus) ? { value: m.fundedStatus, styleIdx: moneyStyleIdx } : "—",
      safeText(`Plan Assets ${fm(m.planAssets)} / PBO ${fm(m.pbo)} / ABO ${fm(m.abo)}`),
    ],
    [
      "PBO Funded Ratio (%)",
      m.fundedRatioPct !== undefined && Number.isFinite(m.fundedRatioPct) ? { value: m.fundedRatioPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`ABO Funded ${fp(m.aboFundedRatioPct)} / Discount ${fp(m.discountRatePct)} / EROA ${fp(m.eroaRatePct)}`),
    ],
    [
      "Net Periodic Benefit Cost (NPBC)",
      m.netPeriodicBenefitCost !== undefined && Number.isFinite(m.netPeriodicBenefitCost)
        ? { value: m.netPeriodicBenefitCost, styleIdx: moneyStyleIdx }
        : "—",
      safeText(`Service ${fm(m.serviceCost)} / Interest ${fm(m.interestCost)} / EROA ${fm(m.expectedReturn)} / Corridor Amort ${fm(m.corridorAmortization)}`),
    ],
    [
      "LDI Interest-Rate Hedge Ratio (%)",
      m.interestRateHedgeRatioPct !== undefined && Number.isFinite(m.interestRateHedgeRatioPct)
        ? { value: m.interestRateHedgeRatioPct / 100, styleIdx: pctStyleIdx }
        : "—",
      safeText(`LDI DV01 ${fm(m.ldiHedgeDv01)} / PBO DV01 ${fm(m.pboDv01)} / Unhedged ${fm(m.unhedgedDv01)}`),
    ],
    [
      "Glidepath Allocation & Mandate Book",
      m.ldiAllocationPct !== undefined && Number.isFinite(m.ldiAllocationPct) ? { value: m.ldiAllocationPct / 100, styleIdx: pctStyleIdx } : "—",
      safeText(`LDI ${fp(m.ldiAllocationPct)} / Growth ${fp(m.returnSeekingAllocationPct)} / Mandates ${m.mandateCount} (${fm(m.mandateTotalMv)})`),
    ],
    [],
    ["Check ID", "Category", "Audit Proof", "Expected", "Actual", "Unit", "Status", "Source Cells", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: PensionLdiAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "BPS") return Number(v.toFixed(1));
    return Number(v.toFixed(3));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    );
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.unit === "MONEY" ? ccy : c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const mandateRows: SimpleSheetInput["rows"] = [
    ["Mandate / Manager", "Sleeve", safeText(`Market Value (${ccy})`), "Weight (%)", "Duration (yrs)", safeText(`DV01 (${ccy})`)],
  ];

  if (report.mandates.length > 0) {
    // RT145-08: Group by tableIdx so multi-table workbooks emit per-table =SUM(...) rows instead of double-counting!
    const grouped = new Map<number, typeof report.mandates>();
    for (const r of report.mandates) {
      const key = r.tableIdx ?? 0;
      const arr = grouped.get(key) ?? [];
      arr.push(r);
      grouped.set(key, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumMv = 0;
      let sumWt = 0;
      let sumDv = 0;
      let hasMv = false;
      let hasWt = false;
      let hasDv = false;
      for (const r of rows) {
        const wtDec = r.weightPct !== undefined && Number.isFinite(r.weightPct) ? Number((r.weightPct / 100).toFixed(6)) : undefined;
        if (r.marketValue !== undefined && Number.isFinite(r.marketValue)) { sumMv += r.marketValue; hasMv = true; }
        if (wtDec !== undefined) { sumWt += wtDec; hasWt = true; }
        if (r.dv01 !== undefined && Number.isFinite(r.dv01)) { sumDv += r.dv01; hasDv = true; }
        mandateRows.push([
          safeText(r.mandateName),
          safeText(r.sleeve ?? "—"),
          moneyCell(r.marketValue),
          wtDec !== undefined ? { value: wtDec, styleIdx: pctStyleIdx } : "—",
          r.durationYrs !== undefined && Number.isFinite(r.durationYrs) ? Number(r.durationYrs.toFixed(3)) : "—",
          moneyCell(r.dv01),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      mandateRows.push([
        multiTbl ? `Total Plan Portfolio (Schedule ${tblNum})` : "Total Plan Portfolio",
        "—",
        hasMv ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumMv, styleIdx: moneyStyleIdx } : "—",
        hasWt ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: Number(sumWt.toFixed(6)), styleIdx: pctStyleIdx } : "—",
        "—",
        hasDv ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumDv, styleIdx: moneyStyleIdx } : "—",
      ]);
      curRow++;
    }
  } else {
    // RT145-13: Never mix consolidated total Plan Assets with LDI-only sleeve percentage in the same row!
    mandateRows.push([
      "Consolidated Pension Trust (LDI Hedging DV01 shown)",
      "Consolidated",
      moneyCell(m.planAssets),
      m.planAssets !== undefined && Number.isFinite(m.planAssets) ? { value: 1, styleIdx: pctStyleIdx } : "—",
      "—",
      moneyCell(m.ldiHedgeDv01),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Pension_LDI_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_LDI_Mandate_Book", rows: mandateRows },
  ]);
}

/**
 * v15.6.0 (1,690 CANONICAL FNS · 34th ENTERPRISE SUPER-ENGINE):
 * 2-Tab Live-Formula Institutional Private Credit & Venture Debt Audit Workbook Exporter:
 *  - Tab 1: `_Crossfoot_Venture_Debt_Audit` (Executive Scorecard + live =COUNTA/=COUNTIF/=IF verdict + full audit ledger)
 *  - Tab 2: `_Crossfoot_VDebt_Tranches` (Per-tranche Commitment / Drawn / Undrawn schedule with per-table live =SUM formulas!)
 */
export function exportVentureDebtAuditXlsx(
  report: VentureDebtAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Private Credit & Venture Debt Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Borrower / Plan", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["Venture Debt Score", `${m.vdebtScore}/100 (${m.vdebtGrade})`, "Overall Verdict", report.overallStatus],
    ["Total Commitment / Drawn / Undrawn", m.totalCommitment !== undefined ? { value: m.totalCommitment, styleIdx: moneyStyleIdx } : "—", m.drawnPrincipal !== undefined ? { value: m.drawnPrincipal, styleIdx: moneyStyleIdx } : "—", m.undrawnAvailability !== undefined ? { value: m.undrawnAvailability, styleIdx: moneyStyleIdx } : "—"],
    ["LTV (%) / Debt-to-ARR / Runway / Warrant Dilution", m.ltvPct !== undefined ? { value: m.ltvPct / 100, styleIdx: pctStyleIdx } : "—", m.debtToArrX !== undefined ? { value: Number(m.debtToArrX.toFixed(2)), styleIdx: xStyleIdx } : "—", m.cashRunwayMonths !== undefined ? Number(m.cashRunwayMonths.toFixed(1)) : "—", m.warrantDilutionPct !== undefined ? { value: m.warrantDilutionPct / 100, styleIdx: pctStyleIdx } : "—"],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Cash Coupon / EOT Fee / Effective Yield", m.cashCouponPct !== undefined ? { value: m.cashCouponPct / 100, styleIdx: pctStyleIdx } : "—", m.effectiveYieldPct !== undefined ? `Effective Yield: ${m.effectiveYieldPct.toFixed(2)}%` : "—"],
    ["Warrant Coverage / Warrant Value", m.warrantCoveragePct !== undefined ? { value: m.warrantCoveragePct / 100, styleIdx: pctStyleIdx } : "—", m.warrantValue !== undefined ? { value: m.warrantValue, styleIdx: moneyStyleIdx } : "—"],
    ["Unrestricted Cash / Monthly Burn", m.unrestrictedCash !== undefined ? { value: m.unrestrictedCash, styleIdx: moneyStyleIdx } : "—", m.monthlyNetBurn !== undefined ? { value: m.monthlyNetBurn, styleIdx: moneyStyleIdx } : "—"],
    ["Min Cash Covenant / Min ARR Covenant", m.minCashCovenant !== undefined ? { value: m.minCashCovenant, styleIdx: moneyStyleIdx } : "—", m.minArrCovenant !== undefined ? { value: m.minArrCovenant, styleIdx: moneyStyleIdx } : "—"],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: VentureDebtAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "X") return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
    if (u === "SHARES") return Math.round(v);
    return Number(v.toFixed(2));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";

  const trancheRows: SimpleSheetInput["rows"] = [
    ["Tranche", "Milestone / Condition", safeText(`Commitment (${ccy})`), safeText(`Drawn (${ccy})`), safeText(`Undrawn (${ccy})`), "Status"],
  ];

  if (report.tranches.length > 0) {
    const grouped = new Map<number, typeof report.tranches>();
    for (const r of report.tranches) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumC = 0;
      let sumD = 0;
      let sumU = 0;
      let hasC = false;
      let hasD = false;
      let hasU = false;
      for (const tr of rows) {
        if (tr.commitment !== undefined && Number.isFinite(tr.commitment)) { sumC += tr.commitment; hasC = true; }
        if (tr.drawn !== undefined && Number.isFinite(tr.drawn)) { sumD += tr.drawn; hasD = true; }
        if (tr.undrawn !== undefined && Number.isFinite(tr.undrawn)) { sumU += tr.undrawn; hasU = true; }
        trancheRows.push([
          safeText(tr.trancheName),
          safeText(tr.milestone ?? "—"),
          moneyCell(tr.commitment),
          moneyCell(tr.drawn),
          moneyCell(tr.undrawn),
          safeText(tr.status ?? "—"),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      trancheRows.push([
        multiTbl ? `Total Facility Tranches (Schedule ${tblNum})` : "Total Facility Tranches",
        "—",
        hasC ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumC, styleIdx: moneyStyleIdx } : "—",
        hasD ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumD, styleIdx: moneyStyleIdx } : "—",
        hasU ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumU, styleIdx: moneyStyleIdx } : "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    trancheRows.push([
      "Consolidated Venture Term Loan (No Tranche Schedule)",
      "Consolidated",
      moneyCell(m.totalCommitment),
      moneyCell(m.drawnPrincipal),
      moneyCell(m.undrawnAvailability),
      "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Venture_Debt_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_VDebt_Tranches", rows: trancheRows },
  ]);
}

/**
 * HISTORIC v15.7.0 (1,700 CANONICAL FUNCTIONS · Enterprise Super-Engine #35):
 * Export a 2-tab live-formula Institutional Sovereign Wealth Fund (SWF) & Endowment Spending Policy Audit Workbook:
 *  - Tab 1: `_Crossfoot_SWF_Endowment_Audit` (Executive Scorecard, Live COUNTA/COUNTIF/IF Verdict, Deterministic Checks)
 *  - Tab 2: `_Crossfoot_SWF_Asset_Book` (Asset Class & Liquidity Tier Allocation Schedule with per-table live =SUM formulas!)
 */
export function exportEndowmentSpendingAuditXlsx(
  report: EndowmentSpendingAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional SWF & Endowment Spending Policy Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Endowment / SWF", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["SWF / Endowment Score", `${m.swfScore}/100 (${m.swfGrade})`, "Overall Verdict", report.overallStatus],
    ["Beginning NAV / Ending NAV / Trailing Avg NAV", m.beginningNav !== undefined ? { value: m.beginningNav, styleIdx: moneyStyleIdx } : "—", m.endingNav !== undefined ? { value: m.endingNav, styleIdx: moneyStyleIdx } : "—", m.trailingAvgNav !== undefined ? { value: m.trailingAvgNav, styleIdx: moneyStyleIdx } : "—"],
    ["Spending Rate / Net Real Growth / Illiquid / Liquid Cov", m.effectiveSpendingRatePct !== undefined ? { value: m.effectiveSpendingRatePct / 100, styleIdx: pctStyleIdx } : "—", m.netRealCorpusGrowthPct !== undefined ? { value: m.netRealCorpusGrowthPct / 100, styleIdx: pctStyleIdx } : "—", m.illiquidAllocationPct !== undefined ? { value: m.illiquidAllocationPct / 100, styleIdx: pctStyleIdx } : "—", m.liquidCoverageX !== undefined ? { value: Number(m.liquidCoverageX.toFixed(2)), styleIdx: xStyleIdx } : "—"],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Annual Spending / Prior-Year Spending", m.annualSpending !== undefined ? { value: m.annualSpending, styleIdx: moneyStyleIdx } : "—", m.priorYearSpending !== undefined ? { value: m.priorYearSpending, styleIdx: moneyStyleIdx } : "—"],
    ["Yale/Tobin Smoothing Wt / Policy Target Rate", m.smoothingWeightPct !== undefined ? { value: m.smoothingWeightPct / 100, styleIdx: pctStyleIdx } : "—", m.policyTargetSpendingPct !== undefined ? { value: m.policyTargetSpendingPct / 100, styleIdx: pctStyleIdx } : "—"],
    ["Nominal Return / CPI / Real Return", m.nominalReturnPct !== undefined ? { value: m.nominalReturnPct / 100, styleIdx: pctStyleIdx } : "—", m.cpiInflationPct !== undefined ? { value: m.cpiInflationPct / 100, styleIdx: pctStyleIdx } : "—", m.realReturnPct !== undefined ? { value: m.realReturnPct / 100, styleIdx: pctStyleIdx } : "—"],
    ["Liquid Assets / Illiquid Assets / Unfunded", m.liquidAssets !== undefined ? { value: m.liquidAssets, styleIdx: moneyStyleIdx } : "—", m.illiquidAssets !== undefined ? { value: m.illiquidAssets, styleIdx: moneyStyleIdx } : "—", m.unfundedCommitments !== undefined ? { value: m.unfundedCommitments, styleIdx: moneyStyleIdx } : "—"],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: EndowmentSpendingAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const bookRows: SimpleSheetInput["rows"] = [
    ["Asset Class", "Liquidity Tier", safeText(`Market Value (${ccy})`), "Target Weight", "Actual Weight", safeText(`Unfunded Commitments (${ccy})`)],
  ];

  if (report.assetClasses.length > 0) {
    const grouped = new Map<number, typeof report.assetClasses>();
    for (const r of report.assetClasses) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumMv = 0;
      let sumTw = 0;
      let sumAw = 0;
      let sumUf = 0;
      let hasMv = false;
      let hasTw = false;
      let hasAw = false;
      let hasUf = false;
      for (const ac of rows) {
        if (ac.marketValue !== undefined && Number.isFinite(ac.marketValue)) { sumMv += ac.marketValue; hasMv = true; }
        if (ac.targetWeightPct !== undefined && Number.isFinite(ac.targetWeightPct)) { sumTw += ac.targetWeightPct / 100; hasTw = true; }
        if (ac.actualWeightPct !== undefined && Number.isFinite(ac.actualWeightPct)) { sumAw += ac.actualWeightPct / 100; hasAw = true; }
        if (ac.unfundedCommitments !== undefined && Number.isFinite(ac.unfundedCommitments)) { sumUf += ac.unfundedCommitments; hasUf = true; }
        bookRows.push([
          safeText(ac.assetClass),
          safeText(ac.liquidityTier ?? "—"),
          moneyCell(ac.marketValue),
          pctCell(ac.targetWeightPct),
          pctCell(ac.actualWeightPct),
          moneyCell(ac.unfundedCommitments),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      bookRows.push([
        multiTbl ? `Total Endowment Portfolio (Schedule ${tblNum})` : "Total Endowment Portfolio",
        "—",
        hasMv ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumMv, styleIdx: moneyStyleIdx } : "—",
        hasTw ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumTw, styleIdx: pctStyleIdx } : "—",
        hasAw ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumAw, styleIdx: pctStyleIdx } : "—",
        hasUf ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumUf, styleIdx: moneyStyleIdx } : "—",
      ]);
      curRow++;
    }
  } else {
    bookRows.push([
      "Consolidated Endowment / SWF Portfolio (No Asset Class Schedule)",
      "Consolidated",
      moneyCell(m.endingNav),
      "—",
      m.endingNav !== undefined && Number.isFinite(m.endingNav) && m.endingNav > 0 ? pctCell(100) : "—",
      moneyCell(m.unfundedCommitments),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SWF_Endowment_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_SWF_Asset_Book", rows: bookRows },
  ]);
}

/**
 * v15.8.0 (1,710 CANONICAL FUNCTIONS · Enterprise Super-Engine #36):
 * Export a 2-tab live-formula Institutional Trade Finance, Factoring, LC & Forfaiting Audit Workbook:
 *  - Tab 1: `_Crossfoot_Trade_Finance_Audit` (Executive Scorecard, Live COUNTA/COUNTIF/IF Verdict, Deterministic Checks)
 *  - Tab 2: `_Crossfoot_TradeFin_Obligors` (Obligor Concentration & Trade Credit Insurance Schedule with live =SUM formulas!)
 */
export function exportTradeFinanceAuditXlsx(
  report: TradeFinanceAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Trade Finance, Factoring, LC & Forfaiting Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Borrower / Program", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["Trade Finance Score", `${m.tradeFinScore}/100 (${m.tradeFinGrade})`, "Overall Verdict", report.overallStatus],
    ["Gross AR / Eligible AR / Net Borrowing Base", m.grossReceivables !== undefined ? { value: m.grossReceivables, styleIdx: moneyStyleIdx } : "—", m.eligibleReceivables !== undefined ? { value: m.eligibleReceivables, styleIdx: moneyStyleIdx } : "—", m.netBorrowingBase !== undefined ? { value: m.netBorrowingBase, styleIdx: moneyStyleIdx } : "—"],
    ["Dilution / Net Advance / LC Util / Max Obligor", m.dilutionRatePct !== undefined ? { value: m.dilutionRatePct / 100, styleIdx: pctStyleIdx } : "—", m.netAdvanceRatePct !== undefined ? { value: m.netAdvanceRatePct / 100, styleIdx: pctStyleIdx } : "—", m.lcUtilizationPct !== undefined ? { value: m.lcUtilizationPct / 100, styleIdx: pctStyleIdx } : "—", m.maxObligorConcentrationPct !== undefined ? { value: m.maxObligorConcentrationPct / 100, styleIdx: pctStyleIdx } : "—"],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Funded Advances / Committed Facility Limit", m.fundedAdvances !== undefined ? { value: m.fundedAdvances, styleIdx: moneyStyleIdx } : "—", m.committedFacilityLimit !== undefined ? { value: m.committedFacilityLimit, styleIdx: moneyStyleIdx } : "—"],
    ["Total LC Outstandings / LC Sublimit", m.totalLcOutstandings !== undefined ? { value: m.totalLcOutstandings, styleIdx: moneyStyleIdx } : "—", m.lcSublimit !== undefined ? { value: m.lcSublimit, styleIdx: moneyStyleIdx } : "—"],
    ["Forfaiting Face / Net Proceeds / Effective Yield", m.forfaitingFaceValue !== undefined ? { value: m.forfaitingFaceValue, styleIdx: moneyStyleIdx } : "—", m.forfaitingNetProceeds !== undefined ? { value: m.forfaitingNetProceeds, styleIdx: moneyStyleIdx } : "—", m.effectiveDiscountYieldPct !== undefined ? { value: m.effectiveDiscountYieldPct / 100, styleIdx: pctStyleIdx } : "—"],
    ["SCF Outstandings / % of AP / SCF Tenor (Days)", m.scfOutstandings !== undefined ? { value: m.scfOutstandings, styleIdx: moneyStyleIdx } : "—", m.scfToApPct !== undefined ? { value: m.scfToApPct / 100, styleIdx: pctStyleIdx } : "—", m.scfTenorDays !== undefined ? Number(m.scfTenorDays.toFixed(1)) : "—"],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: TradeFinanceAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "X") return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
    return Number(v.toFixed(1));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";

  const bookRows: SimpleSheetInput["rows"] = [
    ["Obligor / Buyer", "Country", safeText(`Gross AR (${ccy})`), safeText(`Eligible AR (${ccy})`), safeText(`Credit Insurance Limit (${ccy})`), "Concentration"],
  ];

  if (report.obligors.length > 0) {
    const grouped = new Map<number, typeof report.obligors>();
    for (const r of report.obligors) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumG = 0;
      let sumE = 0;
      let sumI = 0;
      let sumC = 0;
      let hasG = false;
      let hasE = false;
      let hasI = false;
      let hasC = false;
      for (const ob of rows) {
        if (ob.grossReceivables !== undefined && Number.isFinite(ob.grossReceivables)) { sumG += ob.grossReceivables; hasG = true; }
        if (ob.eligibleReceivables !== undefined && Number.isFinite(ob.eligibleReceivables)) { sumE += ob.eligibleReceivables; hasE = true; }
        if (ob.creditInsuranceLimit !== undefined && Number.isFinite(ob.creditInsuranceLimit)) { sumI += ob.creditInsuranceLimit; hasI = true; }
        if (ob.concentrationPct !== undefined && Number.isFinite(ob.concentrationPct)) { sumC += ob.concentrationPct / 100; hasC = true; }
        bookRows.push([
          safeText(ob.obligorName),
          safeText(ob.country ?? "—"),
          moneyCell(ob.grossReceivables),
          moneyCell(ob.eligibleReceivables),
          moneyCell(ob.creditInsuranceLimit),
          pctCell(ob.concentrationPct),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      bookRows.push([
        multiTbl ? `Total Obligor Pool (Schedule ${tblNum})` : "Total Obligor Pool",
        "—",
        hasG ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumG, styleIdx: moneyStyleIdx } : "—",
        hasE ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumE, styleIdx: moneyStyleIdx } : "—",
        hasI ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumI, styleIdx: moneyStyleIdx } : "—",
        hasC ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumC, styleIdx: pctStyleIdx } : "—",
      ]);
      curRow++;
    }
  } else {
    bookRows.push([
      "Consolidated Trade Receivables Pool (No Obligor Schedule)",
      "Consolidated",
      moneyCell(m.grossReceivables),
      moneyCell(m.eligibleReceivables),
      "—",
      m.grossReceivables !== undefined && Number.isFinite(m.grossReceivables) && m.grossReceivables > 0 ? pctCell(100) : "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Trade_Finance_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_TradeFin_Obligors", rows: bookRows },
  ]);
}

export function exportAircraftEetcAuditXlsx(
  report: AircraftEetcAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const xCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(3)), styleIdx: xStyleIdx } : "—";
  const numCell = (v?: number, d = 2): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? Number(v.toFixed(d)) : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Aircraft, Railcar & Equipment Leasing ABS / EETC Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Trust / Issuer", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["EETC / ABS Score", `${m.eetcScore}/100 (${m.eetcGrade})`, "Overall Verdict", report.overallStatus],
    ["Half-Life Base / Appraised Fleet / Total Debt", moneyCell(m.halfLifeBaseValue), moneyCell(m.appraisedFleetValue), moneyCell(m.totalDebt)],
    ["Senior A LTV / Total LTV / DSCR / Liq Months", pctCell(m.classALtvPct), pctCell(m.totalLtvPct), xCell(m.dscrX), numCell(m.liquidityCoverageMonths, 1)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over EETC audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Monthly Rent / Annual Rent / Portfolio LRF", moneyCell(m.monthlyLeaseRevenue), moneyCell(m.annualLeaseRevenue), pctCell(m.leaseRateFactorPct)],
    ["CFADS / Annual Debt Service / Liquidity Facility", moneyCell(m.cfads), moneyCell(m.annualDebtService), moneyCell(m.liquidityFacilitySize)],
    ["Maint Reserves / Security Deposits / Maint Coverage", moneyCell(m.maintenanceReserveBalance), moneyCell(m.securityDeposits), pctCell(m.maintReserveCoveragePct)],
    ["WALT (Yrs) / Fleet Age (Yrs) / Utilization / Top Lessee", numCell(m.waltYears, 2), numCell(m.fleetAgeYears, 2), pctCell(m.fleetUtilizationPct), pctCell(m.maxLesseeConcPct)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: AircraftEetcAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "MULTIPLE") return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
    return Number(v.toFixed(2));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const fleetRows: SimpleSheetInput["rows"] = [
    ["Asset / Aircraft / Railcar", "MSN / Serial", "Lessee", "Age (Yrs)", "Rem Term (Yrs)", safeText(`Appraised Value (${ccy})`), safeText(`Monthly Rent (${ccy})`), "LRF (%)"],
  ];

  if (report.assets.length > 0) {
    const grouped = new Map<number, typeof report.assets>();
    for (const r of report.assets) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumVal = 0;
      let sumRent = 0;
      let hasVal = false;
      let hasRent = false;
      for (const a of rows) {
        if (a.appraisedValue !== undefined && Number.isFinite(a.appraisedValue)) { sumVal += a.appraisedValue; hasVal = true; }
        if (a.monthlyRent !== undefined && Number.isFinite(a.monthlyRent)) { sumRent += a.monthlyRent; hasRent = true; }
        fleetRows.push([
          safeText(a.assetLabel),
          safeText(a.serialMsn ?? "—"),
          safeText(a.lessee ?? "—"),
          a.ageYears !== undefined && Number.isFinite(a.ageYears) ? Number(a.ageYears.toFixed(2)) : "—",
          a.remainingLeaseYears !== undefined && Number.isFinite(a.remainingLeaseYears) ? Number(a.remainingLeaseYears.toFixed(2)) : "—",
          moneyCell(a.appraisedValue),
          moneyCell(a.monthlyRent),
          pctCell(a.lrfPct),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      fleetRows.push([
        multiTbl ? `Total Collateral Fleet (Schedule ${tblNum})` : "Total Collateral Fleet",
        "—",
        "—",
        "—",
        "—",
        hasVal ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumVal, styleIdx: moneyStyleIdx } : "—",
        hasRent ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumRent, styleIdx: moneyStyleIdx } : "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    fleetRows.push([
      "Consolidated Collateral Fleet (No Asset Schedule)",
      "—",
      "Consolidated",
      numCell(m.fleetAgeYears, 2),
      numCell(m.waltYears, 2),
      moneyCell(m.appraisedFleetValue),
      moneyCell(m.monthlyLeaseRevenue),
      pctCell(m.leaseRateFactorPct),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_EETC_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_EETC_Fleet", rows: fleetRows },
  ]);
}

export function exportPppInfraAuditXlsx(
  report: PppInfraAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const xCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(3)), styleIdx: xStyleIdx } : "—";
  const numCell = (v?: number, d = 2): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? Number(v.toFixed(d)) : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Infrastructure Debt & PPP / P3 Concession Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Concession / ProjectCo", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["PPP / Infra Score", `${m.pppScore}/100 (${m.pppGrade})`, "Overall Verdict", report.overallStatus],
    ["Gross Availability / Net Availability / CFADS", moneyCell(m.grossAvailabilityPayment), moneyCell(m.netAvailabilityPayment), moneyCell(m.cfads)],
    ["ADSCR / LLCR / PLCR / Concession Tail (Yrs)", xCell(m.adscrX), xCell(m.llcrX), xCell(m.plcrX), numCell(m.concessionTailYears, 1)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over PPP audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Deduction Rate / Asset Uptime / Debt Gearing", pctCell(m.deductionRatePct), pctCell(m.availabilityPct), pctCell(m.debtGearingPct)],
    ["Senior Debt / Annual Debt Service / Min Sched ADSCR", moneyCell(m.seniorDebtOutstanding), moneyCell(m.annualDebtService), xCell(m.minScheduleAdscrX)],
    ["DSRA Funding / MMRA Funding / Handback Funding", pctCell(m.dsraFundingRatioPct), pctCell(m.mmraFundingRatioPct), pctCell(m.handbackFundingPct)],
    ["Remaining Concession / Debt Tenor / Tail (Yrs)", numCell(m.remainingConcessionYears, 1), numCell(m.remainingDebtTenorYears, 1), numCell(m.concessionTailYears, 1)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: PppInfraAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "MULTIPLE") return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
    return Number(v.toFixed(2));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const wfRows: SimpleSheetInput["rows"] = [
    ["Period", safeText(`Availability Payment (${ccy})`), safeText(`Deductions (${ccy})`), safeText(`O&M / Lifecycle (${ccy})`), safeText(`CFADS (${ccy})`), safeText(`Debt Service (${ccy})`), "ADSCR (x)", safeText(`Senior Debt (${ccy})`)],
  ];

  if (report.periods.length > 0) {
    const grouped = new Map<number, typeof report.periods>();
    for (const r of report.periods) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumAv = 0, sumDed = 0, sumOm = 0, sumCf = 0, sumDs = 0;
      let hasAv = false, hasDed = false, hasOm = false, hasCf = false, hasDs = false;
      for (const p of rows) {
        if (p.availabilityPayment !== undefined && Number.isFinite(p.availabilityPayment)) { sumAv += p.availabilityPayment; hasAv = true; }
        if (p.deductions !== undefined && Number.isFinite(p.deductions)) { sumDed += p.deductions; hasDed = true; }
        if (p.omLifecycle !== undefined && Number.isFinite(p.omLifecycle)) { sumOm += p.omLifecycle; hasOm = true; }
        if (p.cfads !== undefined && Number.isFinite(p.cfads)) { sumCf += p.cfads; hasCf = true; }
        if (p.debtService !== undefined && Number.isFinite(p.debtService)) { sumDs += p.debtService; hasDs = true; }
        wfRows.push([
          safeText(p.periodLabel),
          moneyCell(p.availabilityPayment),
          moneyCell(p.deductions),
          moneyCell(p.omLifecycle),
          moneyCell(p.cfads),
          moneyCell(p.debtService),
          xCell(p.adscrX),
          moneyCell(p.seniorDebtBalance),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      wfRows.push([
        multiTbl ? `Total Concession Waterfall (Schedule ${tblNum})` : "Total Concession Waterfall",
        hasAv ? { formula: `=SUM(B${firstRow}:B${lastRow})`, value: sumAv, styleIdx: moneyStyleIdx } : "—",
        hasDed ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumDed, styleIdx: moneyStyleIdx } : "—",
        hasOm ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumOm, styleIdx: moneyStyleIdx } : "—",
        hasCf ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumCf, styleIdx: moneyStyleIdx } : "—",
        hasDs ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumDs, styleIdx: moneyStyleIdx } : "—",
        "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    wfRows.push([
      "Consolidated Concession (No Multi-Year Waterfall)",
      moneyCell(m.netAvailabilityPayment ?? m.grossAvailabilityPayment),
      moneyCell(m.performanceDeductions),
      moneyCell(m.omCosts),
      moneyCell(m.cfads),
      moneyCell(m.annualDebtService),
      xCell(m.adscrX),
      moneyCell(m.seniorDebtOutstanding),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_PPP_Infra_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_PPP_Waterfall", rows: wfRows },
  ]);
}

export function exportFundFinanceSubLineAuditXlsx(
  report: SubLineAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const xStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const xCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(3)), styleIdx: xStyleIdx } : "—";
  const numCell = (v?: number, d = 0): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? Number(v.toFixed(d)) : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Fund Finance, Subscription Line & NAV Lending Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Fund / Borrower", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["Fund Finance Score", `${m.subLineScore}/100 (${m.subLineGrade})`, "Overall Verdict", report.overallStatus],
    ["Total Commitments / Called / Uncalled Capital", moneyCell(m.totalFundCommitments), moneyCell(m.cumulativeCalledCapital), moneyCell(m.uncalledCapitalCommitments)],
    ["Net Borrowing Base / Usage / BB Coverage / NAV LTV", moneyCell(m.netBorrowingBase), moneyCell(m.totalFacilityUsage), xCell(m.borrowingBaseCoverageX), pctCell(m.navLtvPct)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over Fund Finance audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Included LP Share / Excluded LP Share / Eff Advance Rate", pctCell(m.includedLpSharePct), pctCell(m.excludedLpSharePct), pctCell(m.effectiveAdvanceRatePct)],
    ["Facility Size / Available Headroom / Unfunded Cov", moneyCell(m.facilityCommitmentSize), moneyCell(m.availableBorrowingCapacity), xCell(m.unfundedCoverageX)],
    ["Eligible Portfolio NAV / NAV Debt / NAV Asset Cov", moneyCell(m.eligiblePortfolioNav), moneyCell(m.navFacilityDebt), xCell(m.navAssetCoverageX)],
    ["Portfolio Companies / Top-1 Asset / Single-LP Max", numCell(m.eligiblePortfolioCount, 0), pctCell(m.topPortfolioAssetSharePct), pctCell(m.maxSingleLpSharePct)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: SubLineAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "MULTIPLE") return { value: Number(v.toFixed(3)), styleIdx: xStyleIdx };
    return Number(v.toFixed(0));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const rosterRows: SimpleSheetInput["rows"] = [
    ["LP Investor", "Credit Tier", safeText(`Total Commitment (${ccy})`), safeText(`Uncalled Commitment (${ccy})`), "Advance Rate (%)", safeText(`Borrowing Base (${ccy})`), "Status"],
  ];

  if (report.lpRows.length > 0) {
    const grouped = new Map<number, typeof report.lpRows>();
    for (const r of report.lpRows) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumComm = 0, sumUnc = 0, sumBb = 0;
      let hasComm = false, hasUnc = false, hasBb = false;
      for (const lp of rows) {
        if (lp.totalCommitment !== undefined && Number.isFinite(lp.totalCommitment)) { sumComm += lp.totalCommitment; hasComm = true; }
        if (lp.uncalledCommitment !== undefined && Number.isFinite(lp.uncalledCommitment)) { sumUnc += lp.uncalledCommitment; hasUnc = true; }
        if (lp.borrowingBaseContrib !== undefined && Number.isFinite(lp.borrowingBaseContrib)) { sumBb += lp.borrowingBaseContrib; hasBb = true; }
        rosterRows.push([
          safeText(lp.lpName),
          safeText(lp.creditTier ?? "—"),
          moneyCell(lp.totalCommitment),
          moneyCell(lp.uncalledCommitment),
          pctCell(lp.advanceRatePct),
          moneyCell(lp.borrowingBaseContrib),
          safeText(lp.status ?? "Active"),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      rosterRows.push([
        multiTbl ? `Total LP Borrowing Base Roster (Schedule ${tblNum})` : "Total LP Borrowing Base Roster",
        "—",
        hasComm ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumComm, styleIdx: moneyStyleIdx } : "—",
        hasUnc ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumUnc, styleIdx: moneyStyleIdx } : "—",
        "—",
        hasBb ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumBb, styleIdx: moneyStyleIdx } : "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    rosterRows.push([
      "Consolidated Fund Summary (No LP Roster Table)",
      "—",
      moneyCell(m.totalFundCommitments),
      moneyCell(m.uncalledCapitalCommitments),
      pctCell(m.effectiveAdvanceRatePct),
      moneyCell(m.netBorrowingBase ?? m.grossBorrowingBase),
      "Active",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_SubLine_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_SubLine_LP_Roster", rows: rosterRows },
  ]);
}

export function exportCarbonEtsTransitionAuditXlsx(
  report: CarbonEtsAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "EUR";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const numStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const numCell = (v?: number, d = 1): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(d)), styleIdx: numStyleIdx } : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Carbon Credits, ETS & SBTi Net-Zero Transition Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Entity / Issuer", safeText(engagement?.clientName || "—"), "Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["Carbon Transition Score", `${m.carbonScore}/100 (${m.carbonGrade})`, "Overall Verdict", report.overallStatus],
    ["Scope 1 / Scope 2 / Scope 3 / Total GHG (tCO2e)", numCell(m.scope1EmissionsTonnes, 0), numCell(m.scope2EmissionsTonnes, 0), numCell(m.scope3EmissionsTonnes, 0), numCell(m.totalGhgEmissionsTonnes, 0)],
    ["ETS Liability / IAS 37 Provision / CBAM / Hedge Cov", moneyCell(m.etsComplianceLiability), moneyCell(m.accruedCarbonProvision), moneyCell(m.cbamBorderLiability), pctCell(m.etsHedgeCoveragePct)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over Carbon ETS audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["YoY Reduction (SBTi) / Free Alloc Cov / Carbon % EBITDA", pctCell(m.yoyReductionPct), pctCell(m.freeAllocationCoveragePct), pctCell(m.carbonCostEbitdaPct)],
    ["Verified ETS / Free Alloc / Net Allowance Deficit (tCO2e)", numCell(m.verifiedEtsEmissionsTonnes, 0), numCell(m.freeEtsAllocationTonnes, 0), numCell(m.netAllowanceDeficitTonnes, 0)],
    ["Retired Offsets / Offset Reliance / Removal Share", numCell(m.retiredOffsetsTonnes, 0), pctCell(m.offsetReliancePct), pctCell(m.carbonRemovalSharePct)],
    ["Compliance Price / Carbon Intensity / Registry Verified", numCell(m.complianceCarbonPrice, 2), numCell(m.carbonIntensityPerM, 1), pctCell(m.verifiedRegistrySharePct)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: CarbonEtsAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "PRICE" || u === "INTENSITY") return { value: Number(v.toFixed(2)), styleIdx: numStyleIdx };
    return Number(v.toFixed(0));
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const facRows: SimpleSheetInput["rows"] = [
    ["Facility / Jurisdiction", "ETS Scheme", "Verified Emissions (tCO2e)", "Free Allocation (tCO2e)", "Net Deficit (tCO2e)", safeText(`Carbon Price (${ccy}/t)`), safeText(`Compliance Cost (${ccy})`), "Hedged (%)"],
  ];

  if (report.facilities.length > 0) {
    const grouped = new Map<number, typeof report.facilities>();
    for (const r of report.facilities) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumVer = 0, sumFree = 0, sumDef = 0, sumCost = 0;
      let hasVer = false, hasFree = false, hasDef = false, hasCost = false;
      for (const f of rows) {
        if (f.verifiedEmissionsTonnes !== undefined && Number.isFinite(f.verifiedEmissionsTonnes)) { sumVer += f.verifiedEmissionsTonnes; hasVer = true; }
        if (f.freeAllocationTonnes !== undefined && Number.isFinite(f.freeAllocationTonnes)) { sumFree += f.freeAllocationTonnes; hasFree = true; }
        if (f.netDeficitTonnes !== undefined && Number.isFinite(f.netDeficitTonnes)) { sumDef += f.netDeficitTonnes; hasDef = true; }
        if (f.complianceCost !== undefined && Number.isFinite(f.complianceCost)) { sumCost += f.complianceCost; hasCost = true; }
        facRows.push([
          safeText(f.facilityName),
          safeText(f.etsScheme ?? "—"),
          numCell(f.verifiedEmissionsTonnes, 0),
          numCell(f.freeAllocationTonnes, 0),
          numCell(f.netDeficitTonnes, 0),
          numCell(f.carbonPricePerTonne, 2),
          moneyCell(f.complianceCost),
          pctCell(f.hedgedPct),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      facRows.push([
        multiTbl ? `Total Facility ETS Schedule (Schedule ${tblNum})` : "Total Facility ETS Schedule",
        "—",
        hasVer ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumVer, styleIdx: numStyleIdx } : "—",
        hasFree ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumFree, styleIdx: numStyleIdx } : "—",
        hasDef ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumDef, styleIdx: numStyleIdx } : "—",
        "—",
        hasCost ? { formula: `=SUM(G${firstRow}:G${lastRow})`, value: sumCost, styleIdx: moneyStyleIdx } : "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    facRows.push([
      "Consolidated Entity (No Facility Schedule)",
      "—",
      numCell(m.verifiedEtsEmissionsTonnes, 0),
      numCell(m.freeEtsAllocationTonnes, 0),
      numCell(m.netAllowanceDeficitTonnes, 0),
      numCell(m.complianceCarbonPrice, 2),
      moneyCell(m.etsComplianceLiability),
      pctCell(m.etsHedgeCoveragePct),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Carbon_ETS_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Carbon_Facilities", rows: facRows },
  ]);
}

export function exportCreDebtConstructionAuditXlsx(
  report: CreDebtAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const numStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const numCell = (v?: number, d = 2): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(d)), styleIdx: numStyleIdx } : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional CRE Debt, Construction Loan & Mezzanine Drawdown Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Sponsor / Asset", safeText(engagement?.clientName || "—"), "Draw Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["CRE Debt Integrity Score", `${m.creDebtScore}/100 (${m.creDebtGrade})`, "Overall Verdict", report.overallStatus],
    ["Total Project Cost / Senior Loan / Mezzanine / Sponsor Equity", moneyCell(m.totalProjectCost), moneyCell(m.seniorLoanCommitment), moneyCell(m.mezzanineLoanCommitment), moneyCell(m.sponsorEquityCommitment)],
    ["Whole-Loan LTC / Stabilized LTV / Debt Yield / Stabilized DSCR", pctCell(m.ltcPct), pctCell(m.stabilizedLtvPct), pctCell(m.debtYieldPct), numCell(m.stabilizedDscrX, 2)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over CRE Debt audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Stabilized NOI / Exit Cap Rate / As-Stabilized Value", moneyCell(m.stabilizedNoi), pctCell(m.exitCapRatePct), moneyCell(m.stabilizedValue)],
    ["Cost to Complete / Unfunded Loan / In-Balance Surplus", moneyCell(m.costToComplete), moneyCell(m.unfundedLoanAvailability), moneyCell(m.balancingSurplusDeficit)],
    ["Hard-Cost Contingency / Interest Reserve Cov / Blended Rate", pctCell(m.contingencyPct), pctCell(m.interestReserveCoveragePct), pctCell(m.blendedRatePct)],
    ["Mezzanine DSCR / Funded Interest Reserve / Remaining Contingency", numCell(m.mezzDscrX, 2), moneyCell(m.fundedInterestReserve), moneyCell(m.remainingContingency)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: CreDebtAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    return { value: Number(v.toFixed(2)), styleIdx: numStyleIdx };
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const drawRows: SimpleSheetInput["rows"] = [
    ["Cost Line Item", "Category", safeText(`Revised Budget (${ccy})`), safeText(`Drawn to Date (${ccy})`), safeText(`Current Draw (${ccy})`), safeText(`Remaining Cost (${ccy})`), "% Complete", "Retainage (%)"],
  ];

  if (report.drawLines.length > 0) {
    const grouped = new Map<number, typeof report.drawLines>();
    for (const r of report.drawLines) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumBud = 0, sumDrw = 0, sumCur = 0, sumRem = 0;
      let hasBud = false, hasDrw = false, hasCur = false, hasRem = false;
      for (const d of rows) {
        if (d.revisedBudget !== undefined && Number.isFinite(d.revisedBudget)) { sumBud += d.revisedBudget; hasBud = true; }
        if (d.drawnToDate !== undefined && Number.isFinite(d.drawnToDate)) { sumDrw += d.drawnToDate; hasDrw = true; }
        if (d.currentDraw !== undefined && Number.isFinite(d.currentDraw)) { sumCur += d.currentDraw; hasCur = true; }
        if (d.remainingCost !== undefined && Number.isFinite(d.remainingCost)) { sumRem += d.remainingCost; hasRem = true; }
        drawRows.push([
          safeText(d.lineItem),
          safeText(d.costCategory ?? "—"),
          moneyCell(d.revisedBudget),
          moneyCell(d.drawnToDate),
          moneyCell(d.currentDraw),
          moneyCell(d.remainingCost),
          pctCell(d.pctComplete),
          pctCell(d.retainagePct),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      drawRows.push([
        multiTbl ? `Total Construction Draw Schedule (Schedule ${tblNum})` : "Total Construction Draw Schedule",
        "—",
        hasBud ? { formula: `=SUM(C${firstRow}:C${lastRow})`, value: sumBud, styleIdx: moneyStyleIdx } : "—",
        hasDrw ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumDrw, styleIdx: moneyStyleIdx } : "—",
        hasCur ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumCur, styleIdx: moneyStyleIdx } : "—",
        hasRem ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumRem, styleIdx: moneyStyleIdx } : "—",
        "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    drawRows.push([
      "Consolidated Project Budget (No Draw Schedule)",
      "—",
      moneyCell(m.totalProjectCost),
      moneyCell(m.costsIncurredToDate),
      "—",
      moneyCell(m.costToComplete),
      "—",
      "—",
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_CRE_Debt_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Draw_Schedule", rows: drawRows },
  ]);
}

export function exportShippingFleetDebtAuditXlsx(
  report: ShipDebtAuditReport,
  engagement?: EngagementMetadata,
): Uint8Array {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const moneyStyleIdx = ccy === "USD" ? 7 : 5;
  const pctStyleIdx = 4;
  const numStyleIdx = 5;

  const safeText = (v: string | undefined): string => {
    const cleaned = String(v ?? "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 32_760);
    return /^[=+\-@\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  };

  const moneyCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v, styleIdx: moneyStyleIdx } : "—";
  const pctCell = (v?: number): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: v / 100, styleIdx: pctStyleIdx } : "—";
  const numCell = (v?: number, d = 2): SimpleSheetInput["rows"][number][number] =>
    v !== undefined && Number.isFinite(v) ? { value: Number(v.toFixed(d)), styleIdx: numStyleIdx } : "—";

  const metaRows: SimpleSheetInput["rows"] = [
    ["Crossfoot Institutional Maritime Shipping, Fleet Mortgage & Poseidon Principles Audit (v" + report.version + ")", "", "", "", "", "", "", ""],
    ["Shipowner / Borrower", safeText(engagement?.clientName || "—"), "Reporting Period", safeText(engagement?.engagementPeriod || "—")],
    ["Source Model", safeText(report.sourceName), "Source Kind", report.sourceKind.toUpperCase()],
    ["Prepared By", safeText(engagement?.preparedBy || "—"), "Reviewer", safeText(engagement?.reviewer || "—")],
    ["Currency", safeText(ccy), "Evaluated At", safeText(report.evaluatedAtIso)],
    ["Fleet Credit Integrity Score", `${m.shipDebtScore}/100 (${m.shipDebtGrade})`, "Overall Verdict", report.overallStatus],
    ["Fleet Market Value / Ship Debt / Fleet LTV / ACR (VMC)", moneyCell(m.fleetMarketValue), moneyCell(m.totalShipDebt), pctCell(m.fleetLtvPct), pctCell(m.assetCoverRatioPct)],
    ["Fleet TCE / Cash Breakeven / Fleet DSCR / Poseidon Delta", numCell(m.tceDailyRate, 0), numCell(m.dailyCashBreakeven, 0), numCell(m.fleetDscrX, 2), pctCell(m.poseidonDeltaPct)],
  ];

  const firstCheckRow = metaRows.length + 13; // 21
  const lastCheckRow = Math.max(firstCheckRow, firstCheckRow + report.checks.length - 1);
  const hasChecks = report.checks.length > 0;
  const fTotal = hasChecks ? `=COUNTA(A${firstCheckRow}:A${lastCheckRow})` : "=0";
  const fPass = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"PASS")` : "=0";
  const fWarn = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"WARNING")` : "=0";
  const fFail = hasChecks ? `=COUNTIF(F${firstCheckRow}:F${lastCheckRow},"FAIL")` : "=0";

  const summaryRows: SimpleSheetInput["rows"] = [
    ["Metric", "Value", "Formula / Notes"],
    ["Total Checks Evaluated", { formula: fTotal, value: report.checks.length }, "Live COUNTA over Maritime Fleet Debt audit ledger"],
    ["PASS Checks", { formula: fPass, value: report.passCount }, "Live COUNTIF = PASS"],
    ["WATCH Checks", { formula: fWarn, value: report.warningCount }, "Live COUNTIF = WARNING"],
    ["FAIL Checks", { formula: fFail, value: report.failCount }, "Live COUNTIF = FAIL"],
    ["Live Formula Verdict", { formula: `=IF(B10=0,"INCOMPLETE",IF(B13>0,"FAIL",IF(B12>0,"WARNING","PASS")))`, value: report.overallStatus }, "Auto-recalculates in Excel & Calc"],
    ["Fleet Scrap Value / Fleet Total LDT / Avg Age (yrs)", moneyCell(m.fleetScrapValue), numCell(m.fleetTotalLdt, 0), numCell(m.fleetAvgAgeYears, 1)],
    ["Unrestricted Liquidity / Liquidity per Vessel / Charter Cov", moneyCell(m.unrestrictedLiquidity), moneyCell(m.liquidityPerVessel), pctCell(m.charterCoveragePct)],
    ["Actual AER / IMO Trajectory AER / Fleet Utilization", numCell(m.actualAer, 2), numCell(m.imoTrajectoryAer, 2), pctCell(m.fleetUtilizationPct)],
    ["Fleet EBITDA / Annual Debt Service / Vessel Count", moneyCell(m.fleetEbitda), moneyCell(m.annualDebtService), numCell(m.vesselCount, 0)],
    [],
    ["Check ID", "Category", "Proof / Check", "Expected", "Actual", "Status", "Source Refs", "Detail"],
  ];

  const metricCell = (
    v: number | undefined,
    u: ShipDebtAuditReport["checks"][number]["unit"],
  ): SimpleSheetInput["rows"][number][number] => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "MONEY") return { value: v, styleIdx: moneyStyleIdx };
    if (u === "PCT") return { value: v / 100, styleIdx: pctStyleIdx };
    if (u === "RATE_DAY" || u === "LDT") return { value: Number(v.toFixed(0)), styleIdx: numStyleIdx };
    return { value: Number(v.toFixed(2)), styleIdx: numStyleIdx };
  };

  const checkRows: SimpleSheetInput["rows"] = report.checks.map((c) => {
    const uniqRefs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))];
    return [
      safeText(c.id),
      safeText(c.category),
      safeText(c.title),
      metricCell(c.expectedValue, c.unit),
      metricCell(c.actualValue, c.unit),
      safeText(c.status),
      safeText(uniqRefs.join(", ") || "—"),
      safeText(c.detail),
    ];
  });

  const vesselRows: SimpleSheetInput["rows"] = [
    ["Vessel Name", "Type", "Age (yrs)", "LDT", safeText(`Market Value (${ccy})`), safeText(`Allocated Debt (${ccy})`), "LTV (%)", "ACR (%)", safeText(`TCE (${ccy}/day)`)],
  ];

  if (report.vessels.length > 0) {
    const grouped = new Map<number, typeof report.vessels>();
    for (const r of report.vessels) {
      const k = r.tableIdx ?? 0;
      const arr = grouped.get(k) ?? [];
      arr.push(r);
      grouped.set(k, arr);
    }
    const multiTbl = grouped.size > 1;
    let curRow = 2;
    let tblNum = 0;
    for (const [, rows] of grouped.entries()) {
      tblNum++;
      const firstRow = curRow;
      let sumLdt = 0, sumMv = 0, sumDebt = 0;
      let hasLdt = false, hasMv = false, hasDebt = false;
      for (const v of rows) {
        if (v.ldt !== undefined && Number.isFinite(v.ldt)) { sumLdt += Number(v.ldt.toFixed(0)); hasLdt = true; }
        if (v.marketValue !== undefined && Number.isFinite(v.marketValue)) { sumMv += v.marketValue; hasMv = true; }
        if (v.allocatedDebt !== undefined && Number.isFinite(v.allocatedDebt)) { sumDebt += v.allocatedDebt; hasDebt = true; }
        vesselRows.push([
          safeText(v.vesselName),
          safeText(v.vesselType ?? "—"),
          numCell(v.ageYears, 1),
          numCell(v.ldt, 0),
          moneyCell(v.marketValue),
          moneyCell(v.allocatedDebt),
          pctCell(v.vesselLtvPct),
          pctCell(v.vesselAcrPct),
          numCell(v.tceDailyRate, 0),
        ]);
        curRow++;
      }
      const lastRow = curRow - 1;
      vesselRows.push([
        multiTbl ? `Total Mortgaged Fleet (Schedule ${tblNum})` : "Total Mortgaged Fleet",
        "—",
        "—",
        hasLdt ? { formula: `=SUM(D${firstRow}:D${lastRow})`, value: sumLdt, styleIdx: numStyleIdx } : "—",
        hasMv ? { formula: `=SUM(E${firstRow}:E${lastRow})`, value: sumMv, styleIdx: moneyStyleIdx } : "—",
        hasDebt ? { formula: `=SUM(F${firstRow}:F${lastRow})`, value: sumDebt, styleIdx: moneyStyleIdx } : "—",
        "—",
        "—",
        "—",
      ]);
      curRow++;
    }
  } else {
    vesselRows.push([
      "Consolidated Fleet (No Vessel Schedule)",
      "—",
      numCell(m.fleetAvgAgeYears, 1),
      numCell(m.fleetTotalLdt, 0),
      moneyCell(m.fleetMarketValue),
      moneyCell(m.totalShipDebt),
      pctCell(m.fleetLtvPct),
      pctCell(m.assetCoverRatioPct),
      numCell(m.tceDailyRate, 0),
    ]);
  }

  const warningRows: SimpleSheetInput["rows"] =
    report.warnings.length > 0
      ? [[], ["Warnings / Scope Notes", "Detail"], ...report.warnings.map((w, i) => [`WARN-${i + 1}`, safeText(w)])]
      : [];

  return buildCleanXlsxBytes([
    { name: "_Crossfoot_Ship_Debt_Audit", rows: [...metaRows, ...summaryRows, ...checkRows, ...warningRows] },
    { name: "_Crossfoot_Vessel_Schedule", rows: vesselRows },
  ]);
}
