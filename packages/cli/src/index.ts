#!/usr/bin/env bun
/**
 * Crossfoot Headless CLI (`crossfoot audit`, `crossfoot rollover`, `crossfoot decrypt`).
 *
 * Hardened against RT3-12, RT3-13, RT3-14, RT3-15:
 *  - RT3-12: Writes AES-256-GCM `#k=...` key strictly to `stderr` (or `--key-out <file>` with 0600 perms),
 *            NEVER mixing secret keys into stdout Markdown or dropping keys under `--json`!
 *            Supports `CROSSFOOT_KEY` env var & `--key-file <path>` on `decrypt` (no key in `ps`!).
 *  - RT3-13: Strictly rejects missing flag values or `--flag` passed as a value (never disables `--fail-on-red`!).
 *  - RT3-14: Strictly validates `--locale` against `AUTO | US | EU`!
 *  - RT3-15: Enforces 50 MB PDF / 25 MB XLSX / 4 MB `.cfoot.enc` file size caps before reading, and
 *            refuses overwriting any source input path (including resolved symlinks)!
 */

import { existsSync, mkdirSync, readFileSync, realpathSync, statSync, writeFileSync } from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import * as pdfjsLegacy from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  KNOWN_FX_CURRENCIES,
  MAX_COVENANT_THRESHOLD_ABS,
  MAX_ENCRYPTED_PACK_BYTES,
  buildAuditJunitXml,
  buildAuditSarif210Json,
  buildAuditWorkpaperBundleZip,
  buildBinderMemoMarkdown,
  buildCapTableMemoMarkdown,
  buildCovenantCertificateMarkdown,
  buildDealRoomMemoMarkdown,
  buildDebtScheduleMemoMarkdown,
  buildExecutiveMemoMarkdown,
  buildForensicMemoMarkdown,
  buildFxAuditMemoMarkdown,
  buildKpiBenchmarkMarkdown,
  buildLeaseAuditMemoMarkdown,
  buildMergerAuditMemoMarkdown,
  buildModelAuditMarkdown,
  buildModelDiffMarkdown,
  buildOfflineReviewerHtml,
  buildPdfDiffMarkdown,
  buildRevRecAuditMemoMarkdown,
  buildTaxProvisionMemoMarkdown,
  buildSbcAuditMemoMarkdown,
  buildFixedAssetsMemoMarkdown,
  buildInventoryMemoMarkdown,
  buildCeclMemoMarkdown,
  buildPensionAuditMemoMarkdown,
  buildGoodwillAuditMemoMarkdown,
  buildHedgeAuditMemoMarkdown,
  buildSegmentAuditMemoMarkdown,
  buildProvisionAuditMemoMarkdown,
  buildConsolidationAuditMemoMarkdown,
  buildCashFlowAuditMemoMarkdown,
  buildEquityAuditMemoMarkdown,
  buildFairValueAuditMemoMarkdown,
  buildDebtAmortAuditMemoMarkdown,
  buildDiscontinuedOpsAuditMemoMarkdown,
  buildConvertibleDebtAuditMemoMarkdown,
  buildCapitalizedInterestAuditMemoMarkdown,
  buildSoftwareCapAuditMemoMarkdown,
  buildSecuritizationAuditMemoMarkdown,
  buildGovGrantsAuditMemoMarkdown,
  buildSecuritiesAuditMemoMarkdown,
  buildSaleLeasebackAuditMemoMarkdown,
  buildInsuranceAuditMemoMarkdown,
  buildFundNavAuditMemoMarkdown,
  buildExtractiveAuditMemoMarkdown,
  buildReitFfoAuditMemoMarkdown,
  buildBankCapitalAuditMemoMarkdown,
  buildAirlineFleetAuditMemoMarkdown,
  buildTelecomSubAuditMemoMarkdown,
  buildRetailHospitalityAuditMemoMarkdown,
  buildUtilityRateBaseAuditMemoMarkdown,
  buildPharmaPipelineAuditMemoMarkdown,
  buildSemiconductorAiInfraAuditMemoMarkdown,
  buildAutoEvOemAuditMemoMarkdown,
  buildDefenseAeroAuditMemoMarkdown,
  buildShippingLogisticsAuditMemoMarkdown,
  buildPaymentsFintechAuditMemoMarkdown,
  buildMediaAdtechAuditMemoMarkdown,
  buildHealthcareHospitalAuditMemoMarkdown,
  buildAgriCpgAuditMemoMarkdown,
  buildIndustrialEquipAuditMemoMarkdown,
  buildWealthBrokerageAuditMemoMarkdown,
  buildChemRefiningAuditMemoMarkdown,
  buildMarketplaceGigAuditMemoMarkdown,
  buildSportsEntertainmentAuditMemoMarkdown,
  buildStaffingConsultingAuditMemoMarkdown,
  buildWasteEnvAuditMemoMarkdown,
  buildEdtechEduAuditMemoMarkdown,
  buildCloudCyberAiAuditMemoMarkdown,
  buildConsumerLendingAuditMemoMarkdown,
  buildDataCenterInfraAuditMemoMarkdown,
  buildPrivateCreditBdcAuditMemoMarkdown,
  buildCleanEnergyAuditMemoMarkdown,
  buildLifeSciencesCroAuditMemoMarkdown,
  buildEquipmentLessorAuditMemoMarkdown,
  buildPackagingContainersAuditMemoMarkdown,
  buildHomebuilderAuditMemoMarkdown,
  buildLuxuryApparelAuditMemoMarkdown,
  buildRestaurantQsrAuditMemoMarkdown,
  buildGroceryPharmacyAuditMemoMarkdown,
  buildAutoDealershipAuditMemoMarkdown,
  buildInfoServicesRatingsAuditMemoMarkdown,
  buildExchangesMarketInfraAuditMemoMarkdown,
  buildMedtechDevicesAuditMemoMarkdown,
  buildEpcConstructionAggregatesAuditMemoMarkdown,
  buildInsuranceBrokersMgaAuditMemoMarkdown,
  buildTransportInfraConcessionsAuditMemoMarkdown,
  buildMiningMetalsRoyaltiesAuditMemoMarkdown,
  buildSaasAuditMemoMarkdown,
  buildSignOffLedgerCsv,
  buildValuationMemoMarkdown,
  buildVarianceBridgeMarkdown,
  computePeriodVarianceBridge,
  computeRolloverDiff,
  computeWorkingCapitalAndKpis,
  decryptWorkpaperPack,
  DEFAULT_CREDIT_COVENANTS,
  diffExcelModels,
  diffPdfFinancials,
  encryptWorkpaperPack,
  evaluateDebtCovenants,
  formatMicroMoney,
  parseInlineXbrlBytes,
  parseMappingRecipeJson,
  runBinderAudit,
  runCapTableAudit,
  runCrossfootAudit,
  runDebtScheduleAudit,
  runExecutiveDiligenceSuite,
  runForensicAudit,
  runFxTranslationAudit,
  runLeaseAudit,
  runMergerModelAudit,
  runRevRecAudit,
  runTaxProvisionAudit,
  runSbcAudit,
  runFixedAssetsAudit,
  runInventoryAudit,
  runCeclAudit,
  runPensionAudit,
  runGoodwillAudit,
  runHedgeAudit,
  runSegmentAudit,
  runProvisionAudit,
  runConsolidationAudit,
  runCashFlowAudit,
  runEquityAudit,
  runFairValueAudit,
  runDebtAmortAudit,
  runDiscontinuedOpsAudit,
  runConvertibleDebtAudit,
  runCapitalizedInterestAudit,
  runSoftwareCapAudit,
  runSecuritizationAudit,
  runGovGrantsAudit,
  runSecuritiesAudit,
  runSaleLeasebackAudit,
  runInsuranceAudit,
  runFundNavAudit,
  runExtractiveAudit,
  runReitFfoAudit,
  runBankCapitalAudit,
  runAirlineFleetAudit,
  runTelecomSubAudit,
  runRetailHospitalityAudit,
  runUtilityRateBaseAudit,
  runPharmaPipelineAudit,
  runSemiconductorAiInfraAudit,
  runAutoEvOemAudit,
  runDefenseAeroAudit,
  runShippingLogisticsAudit,
  runPaymentsFintechAudit,
  runMediaAdtechAudit,
  runHealthcareHospitalAudit,
  runAgriCpgAudit,
  runIndustrialEquipAudit,
  runWealthBrokerageAudit,
  runChemRefiningAudit,
  runMarketplaceGigAudit,
  runSportsEntertainmentAudit,
  runStaffingConsultingAudit,
  runWasteEnvAudit,
  runEdtechEduAudit,
  runCloudCyberAiAudit,
  runConsumerLendingAudit,
  runDataCenterInfraAudit,
  runPrivateCreditBdcAudit,
  runCleanEnergyAudit,
  runLifeSciencesCroAudit,
  runEquipmentLessorAudit,
  runPackagingContainersAudit,
  runHomebuilderAudit,
  runLuxuryApparelAudit,
  runRestaurantQsrAudit,
  runGroceryPharmacyAudit,
  runAutoDealershipAudit,
  runInfoServicesRatingsAudit,
  runExchangesMarketInfraAudit,
  runMedtechDevicesAudit,
  runEpcConstructionAggregatesAudit,
  runInsuranceBrokersMgaAudit,
  runTransportInfraConcessionsAudit,
  runMiningMetalsRoyaltiesAudit,
  runSpecialtyDistributionAudit,
  runLifeAnnuityReinsuranceAudit,
  runTimberForestryLumberAudit,
  renderTimberForestryAuditMarkdown,
  runOilfieldServicesDrillingAudit,
  renderOilfieldServicesAuditMarkdown,
  runSelfStorageColdStorageReitAudit,
  renderSelfStorageColdStorageAuditMarkdown,
  runHomeImprovementHardlinesAudit,
  renderHomeImprovementAuditMarkdown,
  runAerospaceMroEnginesAudit,
  renderAerospaceMroAuditMarkdown,
  runIndustrialGasesSpecialtyMaterialsAudit,
  renderIndustrialGasesAuditMarkdown,
  runTicInspectionLabsAudit,
  renderTicInspectionLabsAuditMarkdown,
  runBuildingSystemsAudit,
  renderBuildingSystemsAuditMarkdown,
  runWaterUtilitiesAudit,
  renderWaterUtilitiesAuditMarkdown,
  runSpaceSatellitesAudit,
  renderSpaceSatellitesAuditMarkdown,
  runCybersecurityObservabilityAudit,
  renderCybersecurityObservabilityAuditMarkdown,
  runHospitalityCruiseResortsAudit,
  renderHospitalityCruiseResortsAuditMarkdown,
  runRailcarIntermodalTerminalsAudit,
  renderRailcarIntermodalTerminalsAuditMarkdown,
  runClinicalDiagnosticsLabsAudit,
  renderClinicalDiagnosticsLabsAuditMarkdown,
  runNuclearPowerStorageAudit,
  renderNuclearPowerStorageAuditMarkdown,
  runCrossPillarConsistencyAudit,
  renderCrossPillarConsistencyMarkdown,
  runQoeForensicsAudit,
  renderQoeForensicsMarkdown,
  runLiquidityRunwayAudit,
  renderLiquidityRunwayMarkdown,
  runNarrativeFactCheck,
  renderNarrativeFactCheckMarkdown,
  runLboReturnsAudit,
  renderLboReturnsMarkdown,
  runCompsFootballFieldAudit,
  renderCompsFootballFieldMarkdown,
  runWaterfallExitAudit,
  renderWaterfallExitMarkdown,
  runSotpValuationAudit,
  renderSotpValuationMarkdown,
  runCreditRatingCapacityAudit,
  renderCreditRatingCapacityMarkdown,
  runNwcPegTrueUpAudit,
  renderNwcPegTrueUpMarkdown,
  runIpoEcmAudit,
  renderIpoEcmMarkdown,
  runCapitalAllocationAudit,
  renderCapitalAllocationMarkdown,
  runRestructuringRecoveryAudit,
  renderRestructuringRecoveryMarkdown,
  runProjectFinanceAudit,
  renderProjectFinanceMarkdown,
  runDividendRecapAudit,
  renderDividendRecapMarkdown,
  runSpinoffCarveoutAudit,
  renderSpinoffCarveoutMarkdown,
  runDirectLendingUnitrancheAudit,
  renderDirectLendingMarkdown,
  runConvertibleArbAudit,
  renderConvertibleArbMarkdown,
  runAblBorrowingBaseAudit,
  renderAblBorrowingBaseMarkdown,
  runReWaterfallPromoteAudit,
  renderReWaterfallMarkdown,
  runCloSecuritizationAudit,
  renderCloSecuritizationMarkdown,
  runPeSecondaryLpAudit,
  renderPeSecondaryLpMarkdown,
  runCommodityTradingVarAudit,
  renderCommodityTradingVarMarkdown,
  runSovereignMuniDsaAudit,
  renderSovereignMuniDsaMarkdown,
  runQuantPortfolioAttributionAudit,
  renderQuantAttributionMarkdown,
  runTreasuryIrsDurationAudit,
  renderTreasuryIrsMarkdown,
  runReinsuranceCatXolAudit,
  renderReinsuranceMarkdown,
  runCmbsRmbsPrepayAudit,
  renderCmbsRmbsMarkdown,
  runBaselCapitalAudit,
  renderBaselCapitalMarkdown,
  runPrimeBrokerageMarginAudit,
  renderPrimeBrokerageMarkdown,
  runFxDerivativesVolAudit,
  renderFxDerivativesMarkdown,
  runInsuranceAlmAudit,
  renderInsuranceAlmMarkdown,
  runPensionLdiAudit,
  renderPensionLdiMarkdown,
  runVentureDebtAudit,
  renderVentureDebtMarkdown,
  runEndowmentSpendingAudit,
  renderEndowmentSpendingMarkdown,
  runTradeFinanceAudit,
  renderTradeFinanceMarkdown,
  runAircraftEetcAudit,
  renderAircraftEetcMarkdown,
  runPppInfraAudit,
  renderPppInfraMarkdown,
  runFundFinanceSubLineAudit,
  renderFundFinanceSubLineMarkdown,
  runCarbonEtsTransitionAudit,
  renderCarbonEtsTransitionMarkdown,
  runCreDebtConstructionAudit,
  renderCreDebtConstructionMarkdown,
  runShippingFleetDebtAudit,
  renderShippingFleetDebtMarkdown,
  runSaasCohortAudit,
  runThreeStatementModelAudit,
  runValuationAudit,
  verifyAuditWorkpaperBundleZip,
  type CovenantDefinition,
  type CrossfootReport,
  type NumberLocale,
  type RoundingMode,
} from "@crossfoot/core";
import {
  exportAuditedXlsxFromModel,
  exportBinderAuditedXlsx,
  exportBinderAuditedXlsxFromModel,
  exportCapTableAuditXlsx,
  exportCovenantCertificateXlsx,
  exportDealRoomAuditXlsx,
  exportDebtScheduleAuditXlsx,
  exportForensicReportXlsx,
  exportFxTranslationAuditXlsx,
  exportKpiBenchmarkXlsx,
  exportLeaseAuditXlsx,
  exportMergerAuditXlsx,
  exportModelAuditXlsx,
  exportModelDiffXlsx,
  exportPdfDiffXlsx,
  exportRevRecAuditXlsx,
  exportTaxProvisionAuditXlsx,
  exportSbcAuditXlsx,
  exportFixedAssetsAuditXlsx,
  exportInventoryAuditXlsx,
  exportCeclAuditXlsx,
  exportPensionAuditXlsx,
  exportGoodwillAuditXlsx,
  exportHedgeAuditXlsx,
  exportSegmentAuditXlsx,
  exportProvisionAuditXlsx,
  exportConsolidationAuditXlsx,
  exportCashFlowAuditXlsx,
  exportEquityAuditXlsx,
  exportFairValueAuditXlsx,
  exportDebtAmortAuditXlsx,
  exportDiscontinuedOpsAuditXlsx,
  exportConvertibleDebtAuditXlsx,
  exportCapitalizedInterestAuditXlsx,
  exportSoftwareCapAuditXlsx,
  exportSecuritizationAuditXlsx,
  exportGovGrantsAuditXlsx,
  exportSecuritiesAuditXlsx,
  exportSaleLeasebackAuditXlsx,
  exportInsuranceAuditXlsx,
  exportFundNavAuditXlsx,
  exportExtractiveAuditXlsx,
  exportReitFfoAuditXlsx,
  exportBankCapitalAuditXlsx,
  exportAirlineFleetAuditXlsx,
  exportTelecomSubAuditXlsx,
  exportRetailHospitalityAuditXlsx,
  exportUtilityRateBaseAuditXlsx,
  exportPharmaPipelineAuditXlsx,
  exportSemiconductorAiInfraAuditXlsx,
  exportAutoEvOemAuditXlsx,
  exportDefenseAeroAuditXlsx,
  exportShippingLogisticsAuditXlsx,
  exportPaymentsFintechAuditXlsx,
  exportMediaAdtechAuditXlsx,
  exportHealthcareHospitalAuditXlsx,
  exportAgriCpgAuditXlsx,
  exportIndustrialEquipAuditXlsx,
  exportWealthBrokerageAuditXlsx,
  exportChemRefiningAuditXlsx,
  exportMarketplaceGigAuditXlsx,
  exportSportsEntertainmentAuditXlsx,
  exportStaffingConsultingAuditXlsx,
  exportWasteEnvAuditXlsx,
  exportEdtechEduAuditXlsx,
  exportCloudCyberAiAuditXlsx,
  exportConsumerLendingAuditXlsx,
  exportDataCenterInfraAuditXlsx,
  exportPrivateCreditBdcAuditXlsx,
  exportCleanEnergyAuditXlsx,
  exportLifeSciencesCroAuditXlsx,
  exportEquipmentLessorAuditXlsx,
  exportPackagingContainersAuditXlsx,
  exportHomebuilderAuditXlsx,
  exportLuxuryApparelAuditXlsx,
  exportRestaurantQsrAuditXlsx,
  exportGroceryPharmacyAuditXlsx,
  exportAutoDealershipAuditXlsx,
  exportInfoServicesRatingsAuditXlsx,
  exportExchangesMarketInfraAuditXlsx,
  exportMedtechDevicesAuditXlsx,
  exportEpcConstructionAggregatesAuditXlsx,
  exportInsuranceBrokersMgaAuditXlsx,
  exportTransportInfraConcessionsAuditXlsx,
  exportMiningMetalsRoyaltiesAuditXlsx,
  exportSpecialtyDistributionAuditXlsx,
  exportLifeAnnuityReinsuranceAuditXlsx,
  exportTimberForestryLumberAuditXlsx,
  exportOilfieldServicesDrillingAuditXlsx,
  exportSelfStorageColdStorageAuditXlsx,
  exportHomeImprovementHardlinesAuditXlsx,
  exportAerospaceMroAuditXlsx,
  exportIndustrialGasesAuditXlsx,
  exportTicInspectionLabsAuditXlsx,
  exportBuildingSystemsAuditXlsx,
  exportWaterUtilitiesAuditXlsx,
  exportSpaceSatellitesAuditXlsx,
  exportCybersecurityObservabilityAuditXlsx,
  exportHospitalityCruiseResortsAuditXlsx,
  exportRailcarIntermodalTerminalsAuditXlsx,
  exportClinicalDiagnosticsLabsAuditXlsx,
  exportNuclearPowerStorageAuditXlsx,
  exportCrossPillarConsistencyXlsx,
  exportQoeForensicsAuditXlsx,
  exportLiquidityRunwayAuditXlsx,
  exportNarrativeFactCheckXlsx,
  exportLboReturnsAuditXlsx,
  exportCompsFootballFieldAuditXlsx,
  exportWaterfallExitAuditXlsx,
  exportSotpValuationAuditXlsx,
  exportCreditRatingCapacityAuditXlsx,
  exportNwcPegTrueUpAuditXlsx,
  exportIpoEcmAuditXlsx,
  exportCapitalAllocationAuditXlsx,
  exportRestructuringRecoveryAuditXlsx,
  exportProjectFinanceAuditXlsx,
  exportDividendRecapAuditXlsx,
  exportSpinoffCarveoutAuditXlsx,
  exportDirectLendingAuditXlsx,
  exportConvertibleArbAuditXlsx,
  exportAblBorrowingBaseAuditXlsx,
  exportReWaterfallAuditXlsx,
  exportCloSecuritizationAuditXlsx,
  exportPeSecondaryLpAuditXlsx,
  exportCommodityTradingVarAuditXlsx,
  exportSovereignMuniDsaAuditXlsx,
  exportQuantAttributionAuditXlsx,
  exportTreasuryIrsAuditXlsx,
  exportReinsuranceCatAuditXlsx,
  exportCmbsRmbsAuditXlsx,
  exportBaselCapitalAuditXlsx,
  exportPrimeBrokerageMarginAuditXlsx,
  exportFxDerivativesVolAuditXlsx,
  exportInsuranceAlmAuditXlsx,
  exportPensionLdiAuditXlsx,
  exportVentureDebtAuditXlsx,
  exportEndowmentSpendingAuditXlsx,
  exportTradeFinanceAuditXlsx,
  exportAircraftEetcAuditXlsx,
  exportPppInfraAuditXlsx,
  exportFundFinanceSubLineAuditXlsx,
  exportCarbonEtsTransitionAuditXlsx,
  exportCreDebtConstructionAuditXlsx,
  exportShippingFleetDebtAuditXlsx,
  exportSaasCohortAuditXlsx,
  exportSensitivityXlsx,
  exportSurgicalAuditedXlsx,
  exportValuationAuditXlsx,
  exportVarianceBridgeXlsx,
  parseCsvWorkbook,
  parseSensitivityTargetRef,
  parseXlsxBytes,
  runModelSensitivityTable,
} from "@crossfoot/xlsx";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  type PdfJsModuleLike,
} from "@crossfoot/pdf";

const pdfjs = pdfjsLegacy as unknown as PdfJsModuleLike;

const MAX_PDF_BYTES = 50 * 1024 * 1024;
const MAX_XLSX_BYTES = 25 * 1024 * 1024;
const VALID_LOCALES = new Set<NumberLocale>(["AUTO", "US", "EU"]);
const VALID_ROUNDING = new Set<RoundingMode>([
  "half-away-from-zero",
  "half-to-even",
  "half-up",
  "truncate",
]);

function isZipBinary(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

function serializeReportJson(report: CrossfootReport): string {
  return JSON.stringify(
    report,
    (_key, val) => (typeof val === "bigint" ? val.toString() : val),
    2,
  );
}

function canonicalPath(p: string): string {
  const abs = resolve(p);
  try {
    return existsSync(abs) ? realpathSync(abs) : abs;
  } catch {
    return abs;
  }
}

function readBoundedFile(path: string, maxBytes: number, label: string): Uint8Array {
  const st = statSync(path);
  if (!st.isFile()) throw new Error(`${label} path is not a regular file: ${path}`);
  if (st.size > maxBytes) {
    throw new Error(`${label} exceeds ${(maxBytes / 1048576).toFixed(0)} MB safety limit (${(st.size / 1048576).toFixed(1)} MB).`);
  }
  return new Uint8Array(readFileSync(path));
}

function assertNotOverwritingInputs(outPath: string, inputPaths: string[]): void {
  const outCanon = canonicalPath(outPath);
  for (const inp of inputPaths) {
    if (canonicalPath(inp) === outCanon) {
      throw new Error(`Refusing to overwrite source input file '${outPath}'. Choose a distinct output path.`);
    }
  }
}

/** RT7-10: Refuse colliding output paths across any pair of --out-* / --key-out flags! */
function findOutputPathCollision(entries: Array<[string, string | boolean | undefined]>): string | null {
  const seen = new Map<string, string>();
  for (const [flagName, rawVal] of entries) {
    if (typeof rawVal !== "string") continue;
    const canon = canonicalPath(rawVal);
    const prevFlag = seen.get(canon);
    if (prevFlag) {
      return `Output path collision: '--${prevFlag}' and '--${flagName}' resolve to the same file '${rawVal}'. Choose distinct file paths.`;
    }
    seen.set(canon, flagName);
  }
  return null;
}

interface ParsedCliArgs {
  cmd: string;
  positionals: string[];
  flags: Map<string, string | boolean>;
  error?: string;
}

const VALUE_FLAGS = new Set([
  "deal-structure",
  "lease-type",
  "payment-timing",
  "materiality",
  "materiality-bps",
  "min-cash",
  "min-liquidity",
  "hold-years",
  "exit-proceeds",
  "share-price",
  "shares",
  "max-leverage",
  "min-coverage",
  "ebitda-shock",
  "rate-shock",
  "peg",
  "collar",
  "days-basis",
  "offer-price",
  "spread",
  "greenshoe-pct",
  "funding-rate",
  "tax-rate",
  "reorg-ev",
  "exit-multiple",
  "max-exit-leverage",
  "lockup-dscr",
  "default-dscr",
  "discount-rate",
  "min-cash-cov",
  "max-dissynergy-pct",
  "max-spinco-leverage",
  "max-fo-leverage",
  "max-total-leverage",
  "min-fccr",
  "max-conv-premium",
  "max-implied-vol",
  "min-carry-pct",
  "min-avail-pct",
  "dominion-pct",
  "max-dilution-pct",
  "max-ltc-pct",
  "min-dev-spread-bps",
  "min-gp-coinvest-pct",
  "max-ccc-pct",
  "min-was-bps",
  "max-warf",
  "max-wal",
  "periods-per-year",
  "max-overcommit-pct",
  "min-liquidity-cov",
  "min-pme",
  "max-fee-drag-bps",
  "max-hedge-pct",
  "min-margin-cov",
  "max-var-util-pct",
  "max-stress-pct",
  "max-debt-gdp-pct",
  "min-dscr",
  "min-mads-cov",
  "min-funded-pct",
  "max-interest-rev-pct",
  "max-te-pct",
  "min-sharpe",
  "min-ir",
  "min-active-share-pct",
  "max-drawdown-pct",
  "min-fixed-pct",
  "max-duration-yrs",
  "max-trapped-cash-pct",
  "min-scr-pct",
  "min-rbc-pct",
  "max-combined-pct",
  "max-pml-surplus-pct",
  "max-prem-surplus-x",
  "max-ltv-pct",
  "min-debt-yield-pct",
  "max-delinq-pct",
  "min-senior-ce-pct",
  "min-cet1-pct",
  "min-slr-pct",
  "min-lcr-pct",
  "min-nsfr-pct",
  "output-floor-pct",
  "max-gross-pct",
  "max-margin-util-pct",
  "min-excess-margin-pct",
  "max-fin-drag-bps",
  "max-single-prime-pct",
  "max-rehypo-pct",
  "max-xccy-basis-bps",
  "min-bf25-pct",
  "max-vol-pct",
  "max-single-pair-pct",
  "max-dur-gap-yrs",
  "min-al-pct",
  "min-spread-bps",
  "max-krd-gap-yrs",
  "min-funded-pct",
  "min-hedge-ratio-pct",
  "max-single-mandate-pct",
  "max-discount-rate-pct",
  "max-ltv-pct",
  "max-debt-to-arr-x",
  "min-runway-months",
  "max-warrant-dilution-pct",
  "max-spending-rate-pct",
  "max-illiquid-pct",
  "max-unfunded-to-liquid-pct",
  "min-liquid-coverage-x",
  "max-single-obligor-pct",
  "max-scf-tenor-days",
  "max-scf-ap-pct",
  "max-senior-ltv-pct",
  "min-liq-months",
  "max-fleet-age",
  "max-lessee-pct",
  "min-adscr",
  "min-llcr",
  "min-tail-years",
  "max-deduction-pct",
  "min-dsra-pct",
  "min-bb-coverage",
  "max-nav-ltv",
  "max-single-lp",
  "min-included-lp",
  "min-sbti-reduction",
  "min-hedge-coverage",
  "max-offset-reliance",
  "max-carbon-ebitda",
  "max-ltc",
  "max-ltv",
  "min-debt-yield",
  "min-contingency",
  "min-acr",
  "min-liq-per-vessel",
  "max-poseidon-delta",
  "currency",
  "rounding",
  "locale",
  "recipe",
  "client",
  "period",
  "prepared-by",
  "reviewer",
  "out-xlsx",
  "out-pdf",
  "out-html",
  "out-memo",
  "out-signoffs",
  "out-bundle",
  "out-sarif",
  "out-junit",
  "out-dir",
  "out-enc",
  "key-out",
  "output",
  "row-input",
  "row-values",
  "col-input",
  "col-values",
  "prior-pdf",
  "prior-xlsx",
  "pdf",
  "xlsx",
  "key",
  "key-file",
  "covenants",
  "prior-period",
  "current-period",
  "fx-rates",
  "local-currency",
  "reporting-currency",
]);

const BOOL_FLAGS = new Set(["json", "fail-on-red", "fail-on-breach", "help", "taxable"]);

export function parseCliArgs(argv: string[]): ParsedCliArgs {
  const cmd = argv[0] ?? "help";
  const positionals: string[] = [];
  const flags = new Map<string, string | boolean>();

  for (let i = 1; i < argv.length; i++) {
    const tok = argv[i]!;
    if (tok === "--") {
      positionals.push(...argv.slice(i + 1));
      break;
    }
    if (tok.startsWith("--")) {
      const eqIdx = tok.indexOf("=");
      if (eqIdx > 2) {
        const name = tok.slice(2, eqIdx);
        const val = tok.slice(eqIdx + 1);
        if (!VALUE_FLAGS.has(name)) {
          return { cmd, positionals, flags, error: `Unknown option '--${name}'.` };
        }
        if (!val) {
          return { cmd, positionals, flags, error: `Option '--${name}' requires a non-empty value.` };
        }
        flags.set(name, val);
      } else {
        const name = tok.slice(2);
        if (VALUE_FLAGS.has(name)) {
          const next = argv[i + 1];
          // RT3-13: Never silently drop missing values OR consume another `--flag` as a value!
          if (next === undefined || next.startsWith("--")) {
            return { cmd, positionals, flags, error: `Option '--${name}' requires a value.` };
          }
          flags.set(name, argv[++i]!);
        } else if (BOOL_FLAGS.has(name)) {
          flags.set(name, true);
        } else {
          return { cmd, positionals, flags, error: `Unknown option '--${name}'.` };
        }
      }
    } else {
      positionals.push(tok);
    }
  }
  return { cmd, positionals, flags };
}

function printHelp(): void {
  console.log(`Crossfoot CLI v${CROSSFOOT_VERSION} — Zero-Upload PDF <-> Excel Financial Tie-Out

Usage:
  crossfoot audit <pdf-path> <xlsx-or-csv-path> [options]
    --materiality <dollars>    Materiality threshold in whole dollars (default: 0)
    --materiality-bps <bps>    Relative materiality in basis points 0..10000 (e.g. 50 = 0.50%)
    --rounding <mode>          half-away-from-zero | half-to-even | half-up | truncate
    --locale <locale>          AUTO | US | EU
    --recipe <path.json>       Apply a saved Crossfoot Mapping Recipe JSON
    --client <name>            Client / Entity name for Partner Exception Memo
    --period <label>           Engagement period (e.g. "Q4 2025")
    --prepared-by <initials>   Preparer initials for cover memo
    --reviewer <initials>      Reviewer initials for sign-off block
    --out-xlsx <path.xlsx>     Write Surgical Audited .xlsx workbook
    --out-pdf <path.pdf>       Write Tickmarked PDF + Partner Exception Memo
    --out-html <path.html>     Write single-file Offline Reviewer HTML bundle
    --out-memo <path.md>       Write Board/Slack Markdown Exception Memo
    --out-signoffs <path.csv>  Write SOX/PCAOB Sign-Off Ledger template CSV (formula-injection safe)
    --out-bundle <path.zip>    Write complete Audit Workpaper .zip bundle (all 6 deliverables + SHA-256 MANIFEST.json)
    --out-sarif <path.sarif>   Write SARIF 2.1.0 report for GitHub Code Scanning / CI
    --out-junit <path.xml>     Write JUnit XML test report for Jenkins / GitLab / CircleCI
    --out-enc <path.cfoot.enc> Write AES-256-GCM encrypted pack (prints #k=... to stderr)
    --key-out <path.key>       Write #k=... key to a 0600 file instead of stderr
    --json                     Output full structured JSON report to stdout
    --fail-on-red              Exit with code 2 if any RED material break exists

  crossfoot binder --xlsx <model.xlsx|csv> <pdf1.pdf> <pdf2.pdf> [...]
    [--materiality <$>] [--materiality-bps <bps>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <path.xlsx>] [--out-memo <path.md>] [--json] [--fail-on-red]

  crossfoot diff <model_v1.xlsx|csv> <model_v2.xlsx|csv>
    [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path.xlsx>] [--out-memo <path.md>]
    [--json] [--fail-on-red]

  crossfoot pdf-diff <draft_v1.pdf> <proof_v2.pdf>
    [--materiality <$>] [--materiality-bps <bps>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--out-xlsx <path.xlsx>] [--out-memo <path.md>] [--json] [--fail-on-red]

  crossfoot rollover --prior-pdf <p1> --prior-xlsx <x1> --pdf <p2> --xlsx <x2>
    [--materiality <$>] [--materiality-bps <bps>] [--json] [--fail-on-red]

  crossfoot covenants <filing.pdf|ixbrl.htm> [model.xlsx|csv]
    [--covenants <rules.json>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--client <name>] [--period <label>] [--prepared-by <init>]
    [--out-xlsx <cert.xlsx>] [--out-memo <cert.md>] [--json] [--fail-on-breach]

  crossfoot forensics <model.xlsx|csv|filing.pdf|ixbrl.htm>
    [--locale <AUTO|US|EU>] [--client <name>] [--period <label>] [--prepared-by <init>]
    [--out-xlsx <forensic.xlsx>] [--out-memo <forensic.md>] [--json] [--fail-on-red]

  crossfoot variance <filing.pdf|ixbrl.htm|model.xlsx|csv>
    [--prior-period <label>] [--current-period <label>] [--locale <AUTO|US|EU>]
    [--client <name>] [--period <label>] [--prepared-by <init>]
    [--out-xlsx <variance.xlsx>] [--out-memo <variance.md>] [--json]

  crossfoot model-audit <model.xlsx|csv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>]
    [--out-xlsx <audit.xlsx>] [--out-memo <audit.md>] [--json] [--fail-on-red]

  crossfoot kpis <filing.pdf|ixbrl.htm|model.xlsx|csv>
    [--period <label>] [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <kpis.xlsx>] [--out-memo <kpis.md>] [--json] [--fail-on-red]

  crossfoot valuation <filing.pdf|ixbrl.htm|model.xlsx|csv>
    [--period <label>] [--materiality <$>] [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <valuation.xlsx>] [--out-memo <valuation.md>] [--json] [--fail-on-red]

  crossfoot fx <filing.pdf|ixbrl.htm|model.xlsx|csv>
    [--prior-period <label>] [--current-period <label>] [--local-currency <EUR>] [--reporting-currency <USD>]
    [--fx-rates '{"priorAvg":1.08,"currentAvg":1.12,"priorSpot":1.09,"currentSpot":1.14}'] [--materiality <$>]
    [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <fx.xlsx>] [--out-memo <fx.md>] [--json] [--fail-on-red]

  crossfoot saas <model.xlsx|csv|filing.pdf|ixbrl.htm>
    [--period <label>] [--materiality <$>] [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <saas.xlsx>] [--out-memo <saas.md>] [--json] [--fail-on-red]

  crossfoot captable <model.xlsx|csv|filing.pdf|ixbrl.htm>
    [--materiality <$>] [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <captable.xlsx>] [--out-memo <captable.md>] [--json] [--fail-on-red]

  crossfoot debt <model.xlsx|csv>
    [--period <label>] [--materiality <$>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <debt.xlsx>] [--out-memo <debt.md>] [--json] [--fail-on-red]

  crossfoot merger <model.xlsx|csv>
    [--deal-structure <stock|asset>] [--materiality <$>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <merger.xlsx>] [--out-memo <merger.md>] [--json] [--fail-on-red]

  crossfoot lease <model.xlsx|csv>
    [--lease-type <operating|finance>] [--payment-timing <end|beginning>] [--materiality <$>]
    [--client <name>] [--prepared-by <init>] [--out-xlsx <lease.xlsx>] [--out-memo <lease.md>] [--json] [--fail-on-red]

  crossfoot revrec <model.xlsx|csv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <revrec.xlsx>] [--out-memo <revrec.md>] [--json] [--fail-on-red]

  crossfoot tax <model.xlsx|csv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <tax.xlsx>] [--out-memo <tax.md>] [--json] [--fail-on-red]

  crossfoot sbc <model.xlsx|csv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <sbc.xlsx>] [--out-memo <sbc.md>] [--json] [--fail-on-red]

  crossfoot ppe <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <ppe.xlsx>] [--out-memo <ppe.md>] [--json] [--fail-on-red]

  crossfoot inventory <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <inv.xlsx>] [--out-memo <inv.md>] [--json] [--fail-on-red]

  crossfoot cecl <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cecl.xlsx>] [--out-memo <cecl.md>] [--json] [--fail-on-red]

  crossfoot pension <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <pension.xlsx>] [--out-memo <pension.md>] [--json] [--fail-on-red]

  crossfoot goodwill <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <goodwill.xlsx>] [--out-memo <goodwill.md>] [--json] [--fail-on-red]

  crossfoot hedge <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <hedge.xlsx>] [--out-memo <hedge.md>] [--json] [--fail-on-red]

  crossfoot segment <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <segment.xlsx>] [--out-memo <segment.md>] [--json] [--fail-on-red]

  crossfoot provisions <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <provisions.xlsx>] [--out-memo <provisions.md>] [--json] [--fail-on-red]

  crossfoot consolidate <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <consolidation.xlsx>] [--out-memo <consolidation.md>] [--json] [--fail-on-red]

  crossfoot cashflow <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cashflow.xlsx>] [--out-memo <cashflow.md>] [--json] [--fail-on-red]

  crossfoot equity <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <equity.xlsx>] [--out-memo <equity.md>] [--json] [--fail-on-red]

  crossfoot fairvalue <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <fairvalue.xlsx>] [--out-memo <fairvalue.md>] [--json] [--fail-on-red]

  crossfoot bondamort <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <eir.xlsx>] [--out-memo <eir.md>] [--json] [--fail-on-red]

  crossfoot discops <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <discops.xlsx>] [--out-memo <discops.md>] [--json] [--fail-on-red]

  crossfoot convertible <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <convertible.xlsx>] [--out-memo <convertible.md>] [--json] [--fail-on-red]

  crossfoot capint <model.xlsx|csv|tsv>
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <capint.xlsx>] [--out-memo <capint.md>] [--json] [--fail-on-red]

  crossfoot swcap <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <swcap.xlsx>] [--out-memo <swcap.md>] [--json] [--fail-on-red]

  crossfoot securitize <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <securitize.xlsx>] [--out-memo <securitize.md>] [--json] [--fail-on-red]

  crossfoot govgrants <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <govgrants.xlsx>] [--out-memo <govgrants.md>] [--json] [--fail-on-red]

  crossfoot securities <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <securities.xlsx>] [--out-memo <securities.md>] [--json] [--fail-on-red]

  crossfoot saleleaseback <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <slb.xlsx>] [--out-memo <slb.md>] [--json] [--fail-on-red]

  crossfoot insurance <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <insurance.xlsx>] [--out-memo <insurance.md>] [--json] [--fail-on-red]

  crossfoot fundnav <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <fundnav.xlsx>] [--out-memo <fundnav.md>] [--json] [--fail-on-red]

  crossfoot extractive <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <extractive.xlsx>] [--out-memo <extractive.md>] [--json] [--fail-on-red]

  crossfoot reit <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <reit.xlsx>] [--out-memo <reit.md>] [--json] [--fail-on-red]

  crossfoot bank <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <bank.xlsx>] [--out-memo <bank.md>] [--json] [--fail-on-red]

  crossfoot airline <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <airline.xlsx>] [--out-memo <airline.md>] [--json] [--fail-on-red]

  crossfoot telecom <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <telecom.xlsx>] [--out-memo <telecom.md>] [--json] [--fail-on-red]

  crossfoot retail <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <retail.xlsx>] [--out-memo <retail.md>] [--json] [--fail-on-red]

  crossfoot utility <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <utility.xlsx>] [--out-memo <utility.md>] [--json] [--fail-on-red]

  crossfoot pharma <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <pharma.xlsx>] [--out-memo <pharma.md>] [--json] [--fail-on-red]

  crossfoot semi <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <semi.xlsx>] [--out-memo <semi.md>] [--json] [--fail-on-red]

  crossfoot auto <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <auto.xlsx>] [--out-memo <auto.md>] [--json] [--fail-on-red]

  crossfoot defense <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <defense.xlsx>] [--out-memo <defense.md>] [--json] [--fail-on-red]

  crossfoot logistics <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <logistics.xlsx>] [--out-memo <logistics.md>] [--json] [--fail-on-red]

  crossfoot payments <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <payments.xlsx>] [--out-memo <payments.md>] [--json] [--fail-on-red]

  crossfoot media <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <media.xlsx>] [--out-memo <media.md>] [--json] [--fail-on-red]

  crossfoot healthcare <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <healthcare.xlsx>] [--out-memo <healthcare.md>] [--json] [--fail-on-red]

  crossfoot agricpg <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <agricpg.xlsx>] [--out-memo <agricpg.md>] [--json] [--fail-on-red]

  crossfoot industrial <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <industrial.xlsx>] [--out-memo <industrial.md>] [--json] [--fail-on-red]

  crossfoot wealth <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <wealth.xlsx>] [--out-memo <wealth.md>] [--json] [--fail-on-red]

  crossfoot chem <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <chem.xlsx>] [--out-memo <chem.md>] [--json] [--fail-on-red]

  crossfoot marketplace <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <marketplace.xlsx>] [--out-memo <marketplace.md>] [--json] [--fail-on-red]

  crossfoot entertainment <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <entertainment.xlsx>] [--out-memo <entertainment.md>] [--json] [--fail-on-red]

  crossfoot consulting <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <consulting.xlsx>] [--out-memo <consulting.md>] [--json] [--fail-on-red]

  crossfoot waste <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <waste.xlsx>] [--out-memo <waste.md>] [--json] [--fail-on-red]

  crossfoot edtech <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <edtech.xlsx>] [--out-memo <edtech.md>] [--json] [--fail-on-red]

  crossfoot cloud <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cloud.xlsx>] [--out-memo <cloud.md>] [--json] [--fail-on-red]

  crossfoot lending <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <lending.xlsx>] [--out-memo <lending.md>] [--json] [--fail-on-red]

  crossfoot datacenter <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <datacenter.xlsx>] [--out-memo <datacenter.md>] [--json] [--fail-on-red]

  crossfoot bdc <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <bdc.xlsx>] [--out-memo <bdc.md>] [--json] [--fail-on-red]

  crossfoot cleanenergy <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cleanenergy.xlsx>] [--out-memo <cleanenergy.md>] [--json] [--fail-on-red]

  crossfoot lifesci <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <lifesci.xlsx>] [--out-memo <lifesci.md>] [--json] [--fail-on-red]

  crossfoot lessor <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <lessor.xlsx>] [--out-memo <lessor.md>] [--json] [--fail-on-red]

  crossfoot packaging <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <packaging.xlsx>] [--out-memo <packaging.md>] [--json] [--fail-on-red]

  crossfoot homebuilder <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <homebuilder.xlsx>] [--out-memo <homebuilder.md>] [--json] [--fail-on-red]

  crossfoot luxury <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <luxury.xlsx>] [--out-memo <luxury.md>] [--json] [--fail-on-red]

  crossfoot restaurant <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <restaurant.xlsx>] [--out-memo <restaurant.md>] [--json] [--fail-on-red]

  crossfoot grocery <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <grocery.xlsx>] [--out-memo <grocery.md>] [--json] [--fail-on-red]

  crossfoot autodealer <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <autodealer.xlsx>] [--out-memo <autodealer.md>] [--json] [--fail-on-red]

  crossfoot infoservices <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <infoservices.xlsx>] [--out-memo <infoservices.md>] [--json] [--fail-on-red]

  crossfoot exchanges <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <exchanges.xlsx>] [--out-memo <exchanges.md>] [--json] [--fail-on-red]

  crossfoot medtech <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <medtech.xlsx>] [--out-memo <medtech.md>] [--json] [--fail-on-red]

  crossfoot epc <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <epc.xlsx>] [--out-memo <epc.md>] [--json] [--fail-on-red]

  crossfoot broker <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <broker.xlsx>] [--out-memo <broker.md>] [--json] [--fail-on-red]

  crossfoot infra <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <infra.xlsx>] [--out-memo <infra.md>] [--json] [--fail-on-red]

  crossfoot mining <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <mining.xlsx>] [--out-memo <mining.md>] [--json] [--fail-on-red]

  crossfoot dist <model.xlsx|csv|tsv>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <dist.xlsx>] [--out-memo <dist.md>] [--json] [--fail-on-red]

  crossfoot life <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <life.xlsx>] [--out-memo <life.md>] [--json] [--fail-on-red]

  crossfoot timber <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <timber.xlsx>] [--out-memo <timber.md>] [--json] [--fail-on-red]

  crossfoot ofs <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <ofs.xlsx>] [--out-memo <ofs.md>] [--json] [--fail-on-red]

  crossfoot storage <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <storage.xlsx>] [--out-memo <storage.md>] [--json] [--fail-on-red]

  crossfoot homeimp <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <homeimp.xlsx>] [--out-memo <homeimp.md>] [--json] [--fail-on-red]

  crossfoot aeromro <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <aeromro.xlsx>] [--out-memo <aeromro.md>] [--json] [--fail-on-red]

  crossfoot indgas <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <indgas.xlsx>] [--out-memo <indgas.md>] [--json] [--fail-on-red]

  crossfoot tic <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <tic.xlsx>] [--out-memo <tic.md>] [--json] [--fail-on-red]

  crossfoot bldg <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <bldg.xlsx>] [--out-memo <bldg.md>] [--json] [--fail-on-red]

  crossfoot water <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <water.xlsx>] [--out-memo <water.md>] [--json] [--fail-on-red]

  crossfoot space <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <space.xlsx>] [--out-memo <space.md>] [--json] [--fail-on-red]

  crossfoot cyber <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cyber.xlsx>] [--out-memo <cyber.md>] [--json] [--fail-on-red]

  crossfoot hospitality <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <hosp.xlsx>] [--out-memo <hosp.md>] [--json] [--fail-on-red]

  crossfoot railcar <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <rail.xlsx>] [--out-memo <rail.md>] [--json] [--fail-on-red]

  crossfoot diagnostics <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <diag.xlsx>] [--out-memo <diag.md>] [--json] [--fail-on-red]

  crossfoot nuclear <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <nuc.xlsx>] [--out-memo <nuc.md>] [--json] [--fail-on-red]

  crossfoot cross-check <model.xlsx|csv|tsv|pdf> [companion.xlsx|pdf]
    [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <xpillar.xlsx>] [--out-memo <xpillar.md>] [--json] [--fail-on-red]

  crossfoot qoe <model.xlsx|csv|tsv|pdf>
    [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <qoe.xlsx>] [--out-memo <qoe.md>] [--json] [--fail-on-red]

  crossfoot liquidity <model.xlsx|csv|tsv|pdf>
    [--min-cash <$>] [--min-liquidity <$>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <13w.xlsx>] [--out-memo <13w.md>] [--json] [--fail-on-red]

  crossfoot factcheck <model.xlsx|csv|tsv> <deck.txt|md|pdf>
    [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <factcheck.xlsx>] [--out-memo <factcheck.md>] [--json] [--fail-on-red]

  crossfoot lbo <model.xlsx|csv|tsv|pdf>
    [--hold-years <N>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <lbo.xlsx>] [--out-memo <lbo.md>] [--json] [--fail-on-red]

  crossfoot comps <model.xlsx|csv|tsv|pdf>
    [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <comps.xlsx>] [--out-memo <comps.md>] [--json] [--fail-on-red]

  crossfoot waterfall <model.xlsx|csv|tsv|pdf>
    [--exit-proceeds <$>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <waterfall.xlsx>] [--out-memo <waterfall.md>] [--json] [--fail-on-red]

  crossfoot sotp <model.xlsx|csv|tsv|pdf>
    [--share-price <$>] [--shares <N>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <sotp.xlsx>] [--out-memo <sotp.md>] [--json] [--fail-on-red]

  crossfoot credit <model.xlsx|csv|tsv|pdf>
    [--max-leverage <x>] [--min-coverage <x>] [--ebitda-shock <pct>] [--rate-shock <bps>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <credit.xlsx>] [--out-memo <credit.md>] [--json] [--fail-on-red]

  crossfoot nwc <model.xlsx|csv|tsv|pdf>
    [--peg <$>] [--collar <$>] [--days-basis <360|365>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <nwc.xlsx>] [--out-memo <nwc.md>] [--json] [--fail-on-red]

  crossfoot ipo <model.xlsx|csv|tsv|pdf>
    [--offer-price <$>] [--spread <pct>] [--greenshoe-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <ipo.xlsx>] [--out-memo <ipo.md>] [--json] [--fail-on-red]

  crossfoot capalloc <model.xlsx|csv|tsv|pdf>
    [--share-price <$>] [--funding-rate <pct>] [--tax-rate <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <capalloc.xlsx>] [--out-memo <capalloc.md>] [--json] [--fail-on-red]

  crossfoot rx <model.xlsx|csv|tsv|pdf>
    [--reorg-ev <$>] [--exit-multiple <x>] [--max-exit-leverage <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <rx.xlsx>] [--out-memo <rx.md>] [--json] [--fail-on-red]

  crossfoot projfin <model.xlsx|csv|tsv|pdf>
    [--lockup-dscr <x>] [--default-dscr <x>] [--discount-rate <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <pf.xlsx>] [--out-memo <pf.md>] [--json] [--fail-on-red]

  crossfoot divrecap <model.xlsx|csv|tsv|pdf>
    [--max-leverage <x>] [--min-cash-cov <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <divrecap.xlsx>] [--out-memo <divrecap.md>] [--json] [--fail-on-red]

  crossfoot spinoff <model.xlsx|csv|tsv|pdf>
    [--max-dissynergy-pct <pct>] [--max-spinco-leverage <x>] [--taxable] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <spinoff.xlsx>] [--out-memo <spinoff.md>] [--json] [--fail-on-red]

  crossfoot unitranche <model.xlsx|csv|tsv|pdf>
    [--max-fo-leverage <x>] [--max-total-leverage <x>] [--min-fccr <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <unitranche.xlsx>] [--out-memo <unitranche.md>] [--json] [--fail-on-red]

  crossfoot convarb <model.xlsx|csv|tsv|pdf>
    [--max-conv-premium <pct>] [--max-implied-vol <pct>] [--min-carry-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <convarb.xlsx>] [--out-memo <convarb.md>] [--json] [--fail-on-red]

  crossfoot abl <model.xlsx|csv|tsv|pdf>
    [--min-avail-pct <pct>] [--dominion-pct <pct>] [--max-dilution-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <abl_bbc.xlsx>] [--out-memo <abl_bbc.md>] [--json] [--fail-on-red]

  crossfoot rewaterfall <model.xlsx|csv|tsv|pdf>
    [--max-ltc-pct <pct>] [--min-dev-spread-bps <bps>] [--min-gp-coinvest-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <rewaterfall.xlsx>] [--out-memo <rewaterfall.md>] [--json] [--fail-on-red]

  crossfoot clo <model.xlsx|csv|tsv|pdf>
    [--max-ccc-pct <pct>] [--min-was-bps <bps>] [--max-warf <score>] [--max-wal <yrs>] [--periods-per-year <1|2|4|12>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <clo_audit.xlsx>] [--out-memo <clo_audit.md>] [--json] [--fail-on-red]

  crossfoot fof <model.xlsx|csv|tsv|pdf>
    [--max-overcommit-pct <pct>] [--min-liquidity-cov <x>] [--min-pme <x>] [--max-fee-drag-bps <bps>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <lp_fof_audit.xlsx>] [--out-memo <lp_fof_audit.md>] [--json] [--fail-on-red]

  crossfoot commodity <model.xlsx|csv|tsv|pdf>
    [--max-hedge-pct <pct>] [--min-margin-cov <x>] [--max-var-util-pct <pct>] [--max-stress-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <commodity_audit.xlsx>] [--out-memo <commodity_audit.md>] [--json] [--fail-on-red]
  crossfoot muni <model.xlsx|csv|tsv|pdf>
    [--max-debt-gdp-pct <pct>] [--min-dscr <x>] [--min-mads-cov <x>] [--min-funded-pct <pct>] [--max-interest-rev-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <muni_audit.xlsx>] [--out-memo <muni_audit.md>] [--json] [--fail-on-red]
  crossfoot attrib <model.xlsx|csv|tsv|pdf>
    [--max-te-pct <pct>] [--min-sharpe <x>] [--min-ir <x>] [--min-active-share-pct <pct>] [--max-drawdown-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <quant_attrib.xlsx>] [--out-memo <quant_attrib.md>] [--json] [--fail-on-red]
  crossfoot treasury <model.xlsx|csv|tsv|pdf>
    [--min-fixed-pct <pct>] [--max-hedge-pct <pct>] [--max-duration-yrs <yrs>] [--max-trapped-cash-pct <pct>] [--min-liquidity-cov <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <treasury_irs.xlsx>] [--out-memo <treasury_irs.md>] [--json] [--fail-on-red]
  crossfoot reins <model.xlsx|csv|tsv|pdf>
    [--min-scr-pct <pct>] [--min-rbc-pct <pct>] [--max-combined-pct <pct>] [--max-pml-surplus-pct <pct>] [--max-prem-surplus-x <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <reins_cat_xol.xlsx>] [--out-memo <reins_cat_xol.md>] [--json] [--fail-on-red]
  crossfoot cmbs <model.xlsx|csv|tsv|pdf>
    [--min-dscr <x>] [--max-ltv-pct <pct>] [--min-debt-yield-pct <pct>] [--max-delinq-pct <pct>] [--min-senior-ce-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cmbs_rmbs.xlsx>] [--out-memo <cmbs_rmbs.md>] [--json] [--fail-on-red]
  crossfoot basel <model.xlsx|csv|tsv|pdf>
    [--min-cet1-pct <pct>] [--min-slr-pct <pct>] [--min-lcr-pct <pct>] [--min-nsfr-pct <pct>] [--output-floor-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <basel_capital.xlsx>] [--out-memo <basel_capital.md>] [--json] [--fail-on-red]
  crossfoot prime <model.xlsx|csv|tsv|pdf>
    [--max-gross-pct <pct>] [--max-margin-util-pct <pct>] [--min-excess-margin-pct <pct>] [--max-fin-drag-bps <bps>] [--max-single-prime-pct <pct>] [--max-rehypo-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <prime_margin.xlsx>] [--out-memo <prime_margin.md>] [--json] [--fail-on-red]
  crossfoot fxderiv <model.xlsx|csv|tsv|pdf>
    [--max-xccy-basis-bps <bps>] [--min-bf25-pct <pct>] [--max-vol-pct <pct>] [--max-single-pair-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <fx_derivatives.xlsx>] [--out-memo <fx_derivatives.md>] [--json] [--fail-on-red]
  crossfoot alm <model.xlsx|csv|tsv|pdf>
    [--max-dur-gap-yrs <yrs>] [--min-al-pct <pct>] [--min-spread-bps <bps>] [--min-rbc-pct <pct>] [--min-scr-pct <pct>] [--max-krd-gap-yrs <yrs>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <insurance_alm.xlsx>] [--out-memo <insurance_alm.md>] [--json] [--fail-on-red]
  crossfoot ldi <model.xlsx|csv|tsv|pdf>
    [--min-funded-pct <pct>] [--min-hedge-ratio-pct <pct>] [--max-single-mandate-pct <pct>] [--max-discount-rate-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <pension_ldi.xlsx>] [--out-memo <pension_ldi.md>] [--json] [--fail-on-red]
  crossfoot vdebt <model.xlsx|csv|tsv|pdf>
    [--max-ltv-pct <pct>] [--max-debt-to-arr-x <x>] [--min-runway-months <mos>] [--max-warrant-dilution-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <venture_debt.xlsx>] [--out-memo <venture_debt.md>] [--json] [--fail-on-red]
  crossfoot swf <model.xlsx|csv|tsv|pdf>
    [--max-spending-rate-pct <pct>] [--max-illiquid-pct <pct>] [--max-unfunded-to-liquid-pct <pct>] [--min-liquid-coverage-x <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <swf_endowment.xlsx>] [--out-memo <swf_endowment.md>] [--json] [--fail-on-red]
  crossfoot tradefin <model.xlsx|csv|tsv|pdf>
    [--max-dilution-pct <pct>] [--max-single-obligor-pct <pct>] [--max-scf-tenor-days <days>] [--max-scf-ap-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <trade_finance.xlsx>] [--out-memo <trade_finance.md>] [--json] [--fail-on-red]
  crossfoot eetc <model.xlsx|csv|tsv|pdf>
    [--max-senior-ltv-pct <pct>] [--min-dscr <x>] [--min-liq-months <mos>] [--max-fleet-age <yrs>] [--max-lessee-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <eetc_audit.xlsx>] [--out-memo <eetc_audit.md>] [--json] [--fail-on-red]
  crossfoot ppp <model.xlsx|csv|tsv|pdf>
    [--min-adscr <x>] [--min-llcr <x>] [--min-tail-years <yrs>] [--max-deduction-pct <pct>] [--min-dsra-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <ppp_audit.xlsx>] [--out-memo <ppp_audit.md>] [--json] [--fail-on-red]
  crossfoot subline <model.xlsx|csv|tsv|pdf>
    [--min-bb-coverage <x>] [--max-nav-ltv <pct>] [--max-single-lp <pct>] [--min-included-lp <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <subline_audit.xlsx>] [--out-memo <subline_audit.md>] [--json] [--fail-on-red]
  crossfoot carbon <model.xlsx|csv|tsv|pdf>
    [--min-sbti-reduction <pct>] [--min-hedge-coverage <pct>] [--max-offset-reliance <pct>] [--max-carbon-ebitda <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <carbon_ets_audit.xlsx>] [--out-memo <carbon_ets_audit.md>] [--json] [--fail-on-red]
  crossfoot credebt <model.xlsx|csv|tsv|pdf>
    [--max-ltc <pct>] [--max-ltv <pct>] [--min-debt-yield <pct>] [--min-dscr <x>] [--min-contingency <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <cre_debt_audit.xlsx>] [--out-memo <cre_debt_audit.md>] [--json] [--fail-on-red]
  crossfoot shipping <model.xlsx|csv|tsv|pdf>
    [--max-ltv <pct>] [--min-acr <pct>] [--min-dscr <x>] [--min-liq-per-vessel <$M>] [--max-fleet-age <yrs>] [--max-poseidon-delta <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <shipping_debt_audit.xlsx>] [--out-memo <shipping_debt_audit.md>] [--json] [--fail-on-red]

  crossfoot diligence <filing.pdf|ixbrl.htm|model.xlsx|csv> [companion.xlsx|pdf]
    [--period <label>] [--prior-period <label>] [--current-period <label>] [--materiality <$>]
    [--local-currency <EUR>] [--reporting-currency <USD>] [--fx-rates <json>]
    [--locale <AUTO|US|EU>] [--client <name>] [--prepared-by <init>]
    [--out-xlsx <dealroom.xlsx>] [--out-memo <ic_memo.md>] [--json] [--fail-on-red]

  crossfoot verify <workpaper_bundle.zip> [--json]

  crossfoot batch <manifest.json> [--out-dir <dir>] [--json] [--fail-on-red]

  crossfoot ixbrl <sec_filing.htm> <model.xlsx|csv>
    [--materiality <$>] [--materiality-bps <bps>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--out-xlsx <path.xlsx>] [--out-memo <path.md>] [--out-sarif <path.sarif>] [--out-junit <path.xml>]
    [--json] [--fail-on-red]

  crossfoot sensitivity <model.xlsx|csv> --output <Sheet!Cell> --row-input <Sheet!Cell> --row-values <v1,v2,...>
    [--col-input <Sheet!Cell> --col-values <v1,v2,...>] [--out-xlsx <path.xlsx>] [--json] [--fail-on-red]

  crossfoot decrypt <path.cfoot.enc> [--key-file <path> | --key "#k=..." | CROSSFOOT_KEY env]
`);
}

async function ingestFiles(
  pdfPath: string,
  xlsxPath: string,
  locale: NumberLocale,
  roundingMode: RoundingMode,
) {
  const pdfBytes = readBoundedFile(pdfPath, MAX_PDF_BYTES, "PDF");
  const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
  const pdfName = basename(pdfPath);
  const xlsxName = basename(xlsxPath);

  const pdfModel = await extractPdfFinancials(pdfBytes, pdfjs, {
    fileName: pdfName,
    locale,
    roundingMode,
  });
  const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
  const xlsxModel = isCsv
    ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
    : await parseXlsxBytes(xlsxBytes, xlsxName);

  return { pdfBytes, xlsxBytes, pdfModel, xlsxModel };
}

export async function runCli(argv: string[]): Promise<number> {
  const { cmd, positionals, flags, error } = parseCliArgs(argv);
  if (error) {
    console.error(`Error: ${error}`);
    return 1;
  }
  if (cmd === "help" || cmd === "--help" || cmd === "-h" || flags.get("help")) {
    printHelp();
    return 0;
  }
  if (cmd === "--version" || cmd === "version") {
    console.log(CROSSFOOT_VERSION);
    return 0;
  }

  if (cmd === "verify") {
    const ALLOWED_VERIFY_FLAGS = new Set(["json"]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_VERIFY_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot verify'.`);
        return 1;
      }
    }
    const zipPath = positionals[0];
    if (!zipPath || positionals.length > 1) {
      console.error("Usage: crossfoot verify <workpaper_bundle.zip> [--json]");
      return 1;
    }
    const bytes = readBoundedFile(zipPath, 100 * 1024 * 1024, "Workpaper bundle (.zip)");
    const res = await verifyAuditWorkpaperBundleZip(bytes);
    // RT8-20: Sanitize terminal control/ANSI chars before printing untrusted manifest strings!
    const safeTerm = (s: string): string => s.replace(/[\x00-\x1f\x7f]/g, "?");
    if (flags.get("json")) {
      console.log(JSON.stringify(res, null, 2));
    } else {
      console.log(`Crossfoot Workpaper Bundle Verification: ${res.status}`);
      console.log(`  Bundle SHA-256: ${res.bundleSha256Hex}`);
      if (res.manifest) {
        console.log(
          `  Sources: PDF=${safeTerm(res.manifest.sourceDocuments.pdfFileName)} (${res.manifest.sourceDocuments.pdfSha256Hex.slice(0, 12)}…) | XLSX=${safeTerm(res.manifest.sourceDocuments.xlsxFileName)} (${res.manifest.sourceDocuments.xlsxSha256Hex.slice(0, 12)}…)`,
        );
        console.log(
          `  Summary: ${res.manifest.summary.redBreaks} RED | ${res.manifest.summary.amberReviews} AMBER | ${res.manifest.summary.greenVerified} GREEN | ${res.manifest.summary.signOffCount} Sign-Offs`,
        );
      }
      for (const fc of res.fileChecks) {
        console.log(`  [${fc.status}] ${safeTerm(fc.path)} (${fc.actualBytes ?? fc.expectedBytes ?? 0} bytes)`);
      }
      for (const e of res.errors) console.error(`  ERROR: ${safeTerm(e)}`);
    }
    if (res.status === "VERIFIED") return 0;
    return res.status === "TAMPERED" ? 2 : 1;
  }

  if (cmd === "batch") {
    const ALLOWED_BATCH_FLAGS = new Set(["out-dir", "json", "fail-on-red"]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BATCH_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot batch'.`);
        return 1;
      }
    }
    const manifestPath = positionals[0];
    if (!manifestPath || positionals.length > 1) {
      console.error("Usage: crossfoot batch <manifest.json> [--out-dir <dir>] [--json] [--fail-on-red]");
      return 1;
    }
    const rawManifestBytes = readBoundedFile(manifestPath, 4 * 1024 * 1024, "Batch manifest JSON");
    let rawParsed: unknown;
    try {
      rawParsed = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(rawManifestBytes));
    } catch {
      console.error(`Error: Invalid UTF-8 or JSON in batch manifest '${manifestPath}'.`);
      return 1;
    }
    // RT8-13: Strict upfront schema & type validation for manifest root and ALL pairs!
    if (!rawParsed || typeof rawParsed !== "object" || Array.isArray(rawParsed)) {
      console.error("Error: Batch manifest root must be a JSON object.");
      return 1;
    }
    const parsedBatch = rawParsed as Record<string, unknown>;
    const checkOptStr = (val: unknown, field: string): string | undefined | null => {
      if (val === undefined) return undefined;
      if (typeof val !== "string") {
        console.error(`Error: Batch manifest field '${field}' must be a string.`);
        return null;
      }
      return val;
    };
    const clientName = checkOptStr(parsedBatch["clientName"], "clientName");
    const engagementPeriod = checkOptStr(parsedBatch["engagementPeriod"], "engagementPeriod");
    const preparedBy = checkOptStr(parsedBatch["preparedBy"], "preparedBy");
    const reviewer = checkOptStr(parsedBatch["reviewer"], "reviewer");
    if (clientName === null || engagementPeriod === null || preparedBy === null || reviewer === null) return 1;

    const rawPairs = parsedBatch["pairs"];
    if (!Array.isArray(rawPairs) || rawPairs.length === 0) {
      console.error("Error: Batch manifest must include a non-empty 'pairs' array.");
      return 1;
    }
    if (rawPairs.length > 50) {
      console.error("Error: Batch manifest exceeds maximum 50 pairs safety cap.");
      return 1;
    }

    const baseDir = dirname(resolve(manifestPath));
    const outDirRaw = flags.get("out-dir");
    const outDir = typeof outDirRaw === "string" ? resolve(outDirRaw) : undefined;

    interface ValidatedBatchPair {
      name: string;
      resolvedPdf: string;
      resolvedXlsx: string;
      resolvedRecipe?: string;
      pairRecipe?: ReturnType<typeof parseMappingRecipeJson> extends infer R ? Exclude<R, null> : never;
      rounding: RoundingMode;
      locale: NumberLocale;
      materialityMicro: bigint;
      materialityBps: number;
      bundlePath?: string;
    }

    const validatedPairs: ValidatedBatchPair[] = [];
    const allInputPaths: string[] = [resolve(manifestPath)];
    const usedBundleNames = new Set<string>();

    // Pass 1 (RT8-12, RT8-13, RT8-20): Validate ALL pairs, load bounded recipes, inherit recipe policy, collect ALL input paths!
    for (let i = 0; i < rawPairs.length; i++) {
      const pRaw = rawPairs[i];
      if (!pRaw || typeof pRaw !== "object" || Array.isArray(pRaw)) {
        console.error(`Error: Batch pair #${i + 1} must be a JSON object.`);
        return 1;
      }
      const pair = pRaw as Record<string, unknown>;
      if (typeof pair["pdf"] !== "string" || !pair["pdf"].trim() || typeof pair["xlsx"] !== "string" || !pair["xlsx"].trim()) {
        console.error(`Error: Batch pair #${i + 1} requires non-empty string 'pdf' and 'xlsx' paths.`);
        return 1;
      }
      if (pair["name"] !== undefined && typeof pair["name"] !== "string") {
        console.error(`Error: Batch pair #${i + 1} 'name' must be a string.`);
        return 1;
      }
      if (pair["recipe"] !== undefined && (typeof pair["recipe"] !== "string" || !pair["recipe"].trim())) {
        console.error(`Error: Batch pair #${i + 1} 'recipe' must be a non-empty string path.`);
        return 1;
      }

      const resolvedPdf = resolve(baseDir, pair["pdf"]);
      const resolvedXlsx = resolve(baseDir, pair["xlsx"]);
      allInputPaths.push(resolvedPdf, resolvedXlsx);

      let resolvedRecipe: string | undefined;
      let pairRecipe: ValidatedBatchPair["pairRecipe"];
      if (typeof pair["recipe"] === "string") {
        resolvedRecipe = resolve(baseDir, pair["recipe"]);
        allInputPaths.push(resolvedRecipe);
        // RT8-13: Use bounded file reader + fatal UTF-8 decode for recipes!
        const recBytes = readBoundedFile(resolvedRecipe, 4 * 1024 * 1024, `Recipe JSON (pair #${i + 1})`);
        let recText: string;
        try {
          recText = new TextDecoder("utf-8", { fatal: true }).decode(recBytes);
        } catch {
          console.error(`Error: Batch pair #${i + 1} recipe '${pair["recipe"]}' is not valid UTF-8.`);
          return 1;
        }
        const recParsed = parseMappingRecipeJson(recText);
        if (!recParsed) {
          console.error(`Error: Batch pair #${i + 1} has invalid recipe JSON at '${pair["recipe"]}'.`);
          return 1;
        }
        pairRecipe = recParsed;
      }

      // RT8-20: Inherit recipe policy when pair omits rounding/materiality/materialityBps!
      let rounding: RoundingMode;
      if (pair["rounding"] === undefined) {
        rounding = pairRecipe?.roundingMode ?? "half-away-from-zero";
      } else if (typeof pair["rounding"] === "string" && VALID_ROUNDING.has(pair["rounding"] as RoundingMode)) {
        rounding = pair["rounding"] as RoundingMode;
      } else {
        console.error(`Error: Batch pair #${i + 1} has invalid rounding '${String(pair["rounding"])}'.`);
        return 1;
      }

      let locale: NumberLocale;
      if (pair["locale"] === undefined) {
        locale = "AUTO";
      } else if (typeof pair["locale"] === "string" && VALID_LOCALES.has(pair["locale"].toUpperCase() as NumberLocale)) {
        locale = pair["locale"].toUpperCase() as NumberLocale;
      } else {
        console.error(`Error: Batch pair #${i + 1} has invalid locale '${String(pair["locale"])}'.`);
        return 1;
      }

      let materialityMicro: bigint;
      if (pair["materiality"] === undefined) {
        materialityMicro = pairRecipe?.materialityMicro ?? 0n;
      } else if (
        typeof pair["materiality"] === "number" &&
        Number.isSafeInteger(pair["materiality"]) &&
        pair["materiality"] >= 0 &&
        pair["materiality"] <= 1_000_000_000_000
      ) {
        materialityMicro = BigInt(pair["materiality"]) * DECIMAL_SCALE;
      } else {
        console.error(`Error: Batch pair #${i + 1} materiality must be a safe non-negative integer <= 1e12.`);
        return 1;
      }

      let materialityBps: number;
      if (pair["materialityBps"] === undefined) {
        materialityBps = pairRecipe?.materialityBps ?? 0;
      } else if (
        typeof pair["materialityBps"] === "number" &&
        Number.isInteger(pair["materialityBps"]) &&
        pair["materialityBps"] >= 0 &&
        pair["materialityBps"] <= 10_000
      ) {
        materialityBps = pair["materialityBps"];
      } else {
        console.error(`Error: Batch pair #${i + 1} materialityBps must be an integer 0..10000.`);
        return 1;
      }

      const pairName = ((pair["name"] as string | undefined)?.trim() || basename(resolvedPdf)).slice(0, 80);
      let bundlePath: string | undefined;
      if (outDir) {
        const safeSlug = pairName.replace(/[^A-Za-z0-9._-]+/g, "_").replace(/^_+|_+$/g, "") || `pair_${i + 1}`;
        let fileName = `${String(i + 1).padStart(2, "0")}_${safeSlug}.zip`;
        let suffix = 2;
        while (usedBundleNames.has(fileName.toLowerCase())) {
          fileName = `${String(i + 1).padStart(2, "0")}_${safeSlug}_${suffix++}.zip`;
        }
        usedBundleNames.add(fileName.toLowerCase());
        bundlePath = join(outDir, fileName);
      }

      validatedPairs.push({
        name: pairName,
        resolvedPdf,
        resolvedXlsx,
        resolvedRecipe,
        pairRecipe,
        rounding,
        locale,
        materialityMicro,
        materialityBps,
        bundlePath,
      });
    }

    // RT8-12: Verify NO planned bundle output collides with ANY pair's input/recipe/manifest BEFORE writing anything!
    for (const vp of validatedPairs) {
      if (vp.bundlePath) assertNotOverwritingInputs(vp.bundlePath, allInputPaths);
    }

    // Pass 2: Execute all audits & build bundles in memory before writing to disk (atomic: no partial disk writes on pair #2 error!)
    const pendingWrites: Array<{ path: string; bytes: Uint8Array }> = [];
    const results: Array<{
      name: string;
      pdf: string;
      xlsx: string;
      redBreaks: number;
      amberReviews: number;
      greenVerified: number;
      xlsxStructuralIssues: number;
      footingBreaks: number;
      totalMaterialVarianceMicro: string;
      bundlePath?: string;
      bundleSha256Hex?: string;
    }> = [];

    let totalRed = 0;
    for (const vp of validatedPairs) {
      const { pdfBytes, xlsxBytes, pdfModel, xlsxModel } = await ingestFiles(
        vp.resolvedPdf,
        vp.resolvedXlsx,
        vp.locale,
        vp.rounding,
      );
      const rep = runCrossfootAudit(pdfModel, xlsxModel, {
        roundingMode: vp.rounding,
        materialityMicro: vp.materialityMicro,
        materialityBps: vp.materialityBps,
        recipe: vp.pairRecipe,
        engagement: {
          clientName,
          engagementPeriod,
          preparedBy,
          reviewer,
        },
      });
      totalRed += rep.summary.redBreaks;

      let bundleSha256Hex: string | undefined;
      if (vp.bundlePath) {
        const auditedXlsxBytes = isZipBinary(xlsxBytes)
          ? exportSurgicalAuditedXlsx(xlsxBytes, rep)
          : exportAuditedXlsxFromModel(xlsxModel, rep);
        const tickmarkedPdfBytes = await exportTickmarkedPdf(pdfBytes, rep);
        const bundle = await buildAuditWorkpaperBundleZip({
          report: rep,
          auditedXlsxBytes,
          tickmarkedPdfBytes,
          recipe: vp.pairRecipe,
        });
        pendingWrites.push({ path: vp.bundlePath, bytes: bundle.zipBytes });
        bundleSha256Hex = bundle.bundleSha256Hex;
      }

      results.push({
        name: vp.name,
        pdf: basename(vp.resolvedPdf),
        xlsx: basename(vp.resolvedXlsx),
        redBreaks: rep.summary.redBreaks,
        amberReviews: rep.summary.amberReviews,
        greenVerified: rep.summary.greenVerified,
        xlsxStructuralIssues: rep.summary.xlsxStructuralIssues,
        footingBreaks: rep.summary.footingBreaks,
        totalMaterialVarianceMicro: rep.summary.totalMaterialVarianceMicro.toString(),
        bundlePath: vp.bundlePath,
        bundleSha256Hex,
      });
    }

    if (outDir && pendingWrites.length > 0) {
      mkdirSync(outDir, { recursive: true });
      for (const w of pendingWrites) {
        writeFileSync(w.path, w.bytes);
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          {
            schemaVersion: "crossfoot.batch.v1",
            toolVersion: CROSSFOOT_VERSION,
            pairCount: results.length,
            totalRedBreaks: totalRed,
            results,
          },
          null,
          2,
        ),
      );
    } else {
      console.log(`Crossfoot Batch Portfolio Audit (${results.length} pair(s), ${totalRed} total RED break(s))`);
      for (const r of results) {
        console.log(
          `  - ${r.name}: ${r.redBreaks} RED | ${r.amberReviews} AMBER | ${r.greenVerified} GREEN | AST=${r.xlsxStructuralIssues} | Footing=${r.footingBreaks}${r.bundlePath ? ` -> ${basename(r.bundlePath)}` : ""}`,
        );
      }
    }
    return flags.get("fail-on-red") && totalRed > 0 ? 2 : 0;
  }

  if (cmd === "decrypt") {
    const encPath = positionals[0];
    let key = "";
    const keyFile = flags.get("key-file");
    if (typeof keyFile === "string") {
      key = readFileSync(keyFile, "utf-8").trim();
    } else if (typeof flags.get("key") === "string") {
      key = String(flags.get("key"));
    } else if (process.env["CROSSFOOT_KEY"]) {
      key = process.env["CROSSFOOT_KEY"].trim();
    }
    if (!encPath || !key) {
      console.error("Usage: crossfoot decrypt <file.cfoot.enc> [--key-file <path> | --key '#k=...' | CROSSFOOT_KEY env]");
      return 1;
    }
    const bytes = readBoundedFile(encPath, MAX_ENCRYPTED_PACK_BYTES, "Encrypted pack");
    const manifest = await decryptWorkpaperPack(bytes, key);
    if (!manifest) {
      console.error("Error: Decryption failed (wrong key, tampered ciphertext, or invalid pack).");
      return 1;
    }
    console.log(JSON.stringify(manifest, null, 2));
    return 0;
  }

  const rawRounding = String(flags.get("rounding") ?? "half-away-from-zero") as RoundingMode;
  if (!VALID_ROUNDING.has(rawRounding)) {
    console.error(`Invalid --rounding '${rawRounding}'. Valid: ${[...VALID_ROUNDING].join(", ")}`);
    return 1;
  }

  // RT3-14: Strictly validate --locale!
  const rawLocale = String(flags.get("locale") ?? "AUTO").toUpperCase() as NumberLocale;
  if (!VALID_LOCALES.has(rawLocale)) {
    console.error(`Invalid --locale '${rawLocale}'. Valid: AUTO, US, EU`);
    return 1;
  }

  const matStr = String(flags.get("materiality") ?? "0");
  // RT23-19: Commands with decimal dollar materiality (`debt`, `captable`, `saas`, `fx`, `valuation`, `diligence`) validate materiality directly!
  const DECIMAL_MAT_CMDS = new Set(["shipping", "credebt", "carbon", "subline", "ppp", "eetc", "tradefin", "swf", "vdebt", "ldi", "alm", "fxderiv", "prime", "basel", "cmbs", "reins", "treasury", "attrib", "muni", "commodity", "fof", "clo", "rewaterfall", "abl", "convarb", "unitranche", "spinoff", "divrecap", "projfin", "rx", "capalloc", "bdc", "datacenter", "lending", "cloud", "edtech", "waste", "consulting", "entertainment", "marketplace", "chem", "wealth", "industrial", "agricpg", "healthcare", "media", "payments", "logistics", "defense", "auto", "semi", "pharma", "utility", "retail", "telecom", "airline", "bank", "reit", "extractive", "fundnav", "insurance", "saleleaseback", "securities", "govgrants", "securitize", "swcap", "capint", "convertible", "discops", "bondamort", "fairvalue", "equity", "cashflow", "consolidate", "provisions", "segment", "hedge", "goodwill", "pension", "cecl", "inventory", "ppe", "sbc", "tax", "revrec", "lease", "merger", "debt", "captable", "saas", "fx", "valuation", "diligence"]);
  let materialityMicro = 0n;
  if (!DECIMAL_MAT_CMDS.has(cmd ?? "")) {
    if (!/^\d+$/.test(matStr)) {
      console.error(`Invalid --materiality '${matStr}': must be a non-negative integer dollar amount.`);
      return 1;
    }
    materialityMicro = BigInt(matStr) * DECIMAL_SCALE;
  }

  const matBpsStr = String(flags.get("materiality-bps") ?? "0");
  if (!/^\d+$/.test(matBpsStr) || Number(matBpsStr) > 10_000) {
    console.error(`Invalid --materiality-bps '${matBpsStr}': must be an integer 0..10000 (e.g. 50 = 0.50%).`);
    return 1;
  }
  const materialityBps = Number(matBpsStr);

  if (cmd === "sensitivity") {
    const ALLOWED_SENS_FLAGS = new Set([
      "output",
      "row-input",
      "row-values",
      "col-input",
      "col-values",
      "out-xlsx",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SENS_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot sensitivity'.`);
        return 1;
      }
    }
    const xlsxPath = positionals[0];
    const outRefRaw = flags.get("output");
    const rowInRaw = flags.get("row-input");
    const rowValsRaw = flags.get("row-values");
    const colInRaw = flags.get("col-input");
    const colValsRaw = flags.get("col-values");
    if (
      !xlsxPath ||
      positionals.length > 1 ||
      typeof outRefRaw !== "string" ||
      typeof rowInRaw !== "string" ||
      typeof rowValsRaw !== "string"
    ) {
      console.error(
        "Usage: crossfoot sensitivity <model.xlsx|csv> --output <Sheet!Cell> --row-input <Sheet!Cell> --row-values <v1,v2,...> [--col-input <Sheet!Cell> --col-values <v1,v2,...>] [--out-xlsx <path.xlsx>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    if ((colInRaw !== undefined) !== (colValsRaw !== undefined)) {
      console.error("Error: --col-input and --col-values must both be provided together for 2-way sensitivity.");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [xlsxPath]);

    const parseNumList = (raw: string, label: string): number[] | null => {
      const parts = raw
        .split(",")
        .map((s) => s.trim())
        .filter((s) => s.length > 0);
      if (parts.length === 0) {
        console.error(`Error: ${label} must contain at least one numeric value.`);
        return null;
      }
      const nums: number[] = [];
      for (const p of parts) {
        const n = Number(p);
        if (!Number.isFinite(n)) {
          console.error(`Error: Invalid number '${p}' in ${label}.`);
          return null;
        }
        nums.push(n);
      }
      return nums;
    };

    const rowValues = parseNumList(rowValsRaw, "--row-values");
    if (!rowValues) return 1;
    const colValues = typeof colValsRaw === "string" ? parseNumList(colValsRaw, "--col-values") : undefined;
    if (typeof colValsRaw === "string" && !colValues) return 1;

    const wbBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
    const wbName = basename(xlsxPath);
    const isCsv = wbName.toLowerCase().endsWith(".csv") || wbName.toLowerCase().endsWith(".tsv");
    const wbModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(wbBytes), wbName)
      : await parseXlsxBytes(wbBytes, wbName);

    const outputTarget = parseSensitivityTargetRef(outRefRaw, wbModel);
    const rowInput = parseSensitivityTargetRef(rowInRaw, wbModel);
    const colInput = typeof colInRaw === "string" ? parseSensitivityTargetRef(colInRaw, wbModel) : undefined;
    if (!outputTarget) {
      console.error(`Error: Invalid --output cell reference '${outRefRaw}'.`);
      return 1;
    }
    if (!rowInput) {
      console.error(`Error: Invalid --row-input cell reference '${rowInRaw}'.`);
      return 1;
    }
    if (typeof colInRaw === "string" && !colInput) {
      console.error(`Error: Invalid --col-input cell reference '${colInRaw}'.`);
      return 1;
    }

    let res;
    try {
      res = runModelSensitivityTable(wbModel, {
        outputTarget,
        rowInput,
        rowValues,
        colInput: colInput ?? undefined,
        colValues: colValues ?? undefined,
      });
      if (typeof outXlsx === "string") {
        writeFileSync(outXlsx, exportSensitivityXlsx(res));
      }
    } catch (err) {
      console.error(`Error: ${err instanceof Error ? err.message : String(err)}`);
      return 1;
    }

    const safeTerm = (s: string) => s.replace(/[\x00-\x1f\x7f]/g, "?");
    const fmtSensNum = (v: number | undefined): string => {
      if (v === undefined || !Number.isFinite(v)) return "N/A";
      return Math.abs(v) < 10 && v !== 0 ? Number(v.toPrecision(6)).toString() : v.toFixed(2);
    };

    if (flags.get("json")) {
      console.log(JSON.stringify(res, null, 2));
    } else {
      console.log(
        `Crossfoot What-If Sensitivity (${safeTerm(res.fileName)}): ${safeTerm(res.outputTarget.sheet)}!${res.outputTarget.address} (Base=${fmtSensNum(res.baseOutputValue)}, Min=${fmtSensNum(res.minValue)}, Max=${fmtSensNum(res.maxValue)}, Errors=${res.errorCount})`,
      );
      for (const w of res.warnings) console.error(`WARNING: ${safeTerm(w)}`);
      for (let r = 0; r < res.rowValues.length; r++) {
        const vals = res.grid[r]!
          .map((c) => (c.status === "OK" ? fmtSensNum(c.numericValue) : safeTerm(c.errorCode ?? "#ERR")))
          .join(" | ");
        console.log(`  ${res.rowValues[r]} => ${vals}`);
      }
    }
    return flags.get("fail-on-red") && res.errorCount > 0 ? 2 : 0;
  }

  if (cmd === "forensics") {
    const ALLOWED_FOR_FLAGS = new Set([
      "rounding",
      "locale",
      "client",
      "period",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_FOR_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot forensics'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error("Usage: crossfoot forensics <model.xlsx|csv|filing.pdf|ixbrl.htm> [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const forCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (forCol) {
      console.error(`Error: ${forCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    const forReport = runForensicAudit({ pdfModel, xlsxModel });
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportForensicReportXlsx(forReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildForensicMemoMarkdown(forReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(forReport, null, 2));
    } else {
      const safeMd = buildForensicMemoMarkdown(forReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    const hasRed = forReport.findings.some((f) => f.severity === "RED");
    // RT14-05: Fail closed (exit 2) under --fail-on-red on RED anomalies, 0 samples, or scanned PDFs!
    return flags.get("fail-on-red") && (hasRed || forReport.sampleSize === 0 || Boolean(pdfModel?.isScannedOrLowText)) ? 2 : 0;
  }

  if (cmd === "variance") {
    const ALLOWED_VAR_FLAGS = new Set([
      "prior-period",
      "current-period",
      "rounding",
      "locale",
      "client",
      "period",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_VAR_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot variance'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error("Usage: crossfoot variance <filing.pdf|ixbrl.htm|model.xlsx|csv> [--prior-period <p>] [--current-period <p>] [--out-xlsx <path>] [--out-memo <path>] [--json]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const varCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (varCol) {
      console.error(`Error: ${varCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    const reqPrior = typeof flags.get("prior-period") === "string" ? String(flags.get("prior-period")) : undefined;
    const reqCur = typeof flags.get("current-period") === "string" ? String(flags.get("current-period")) : undefined;
    const varReport = computePeriodVarianceBridge(
      { pdfModel, xlsxModel },
      { priorPeriod: reqPrior, currentPeriod: reqCur },
    );
    // RT15-06: Reject explicitly requested unknown periods with exit 1 instead of silently substituting!
    if (
      (reqPrior && varReport.warnings.some((w) => w.startsWith(`Requested prior period "`))) ||
      (reqCur && varReport.warnings.some((w) => w.startsWith(`Requested current period "`)))
    ) {
      for (const w of varReport.warnings) console.error(`Error: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      return 1;
    }
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportVarianceBridgeXlsx(varReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildVarianceBridgeMarkdown(varReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(varReport, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      for (const w of varReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildVarianceBridgeMarkdown(varReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return 0;
  }

  if (cmd === "model-audit") {
    const ALLOWED_MA_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MA_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot model-audit'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error("Usage: crossfoot model-audit <model.xlsx|csv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const maCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (maCol) {
      console.error(`Error: ${maCol}`);
      return 1;
    }

    const bytes = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
    const lower = targetPath.toLowerCase();
    const isCsv = lower.endsWith(".csv") || lower.endsWith(".tsv");
    const wbModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(bytes), basename(targetPath))
      : await parseXlsxBytes(bytes, basename(targetPath));

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    // RT16-17: Honor explicit `--materiality 0`; only default to $1.00 when `--materiality` is omitted!
    const tol = flags.has("materiality") ? materialityMicro : DECIMAL_SCALE;
    const maReport = runThreeStatementModelAudit(wbModel, { toleranceMicro: tol });
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportModelAuditXlsx(maReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildModelAuditMarkdown(maReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(maReport, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      for (const w of maReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildModelAuditMarkdown(maReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (maReport.failCount > 0 || maReport.checks.length === 0) ? 2 : 0;
  }

  if (cmd === "kpis") {
    const ALLOWED_KPI_FLAGS = new Set([
      "period",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_KPI_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot kpis'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error("Usage: crossfoot kpis <filing.pdf|ixbrl.htm|model.xlsx|csv> [--period <p>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const kpiCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (kpiCol) {
      console.error(`Error: ${kpiCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    // RT17-19: Reject empty `--period ""` explicitly instead of silently falling back to latest period!
    const hasPeriodFlag = flags.has("period");
    const reqPeriod = hasPeriodFlag ? String(flags.get("period") ?? "") : undefined;
    if (hasPeriodFlag && !reqPeriod?.trim()) {
      console.error("Error: --period must be a non-empty fiscal period label (e.g. FY2025 or Q4 2025).");
      return 1;
    }
    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: reqPeriod,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    const kpiReport = computeWorkingCapitalAndKpis({ pdfModel, xlsxModel }, { period: reqPeriod });
    if (hasPeriodFlag && kpiReport.warnings.some((w) => w.startsWith(`Requested period "`))) {
      for (const w of kpiReport.warnings) console.error(`Error: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      return 1;
    }
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportKpiBenchmarkXlsx(kpiReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildKpiBenchmarkMarkdown(kpiReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(kpiReport, null, 2));
    } else {
      for (const w of kpiReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildKpiBenchmarkMarkdown(kpiReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (kpiReport.alertCount > 0 || kpiReport.metrics.length === 0) ? 2 : 0;
  }

  if (cmd === "valuation") {
    const ALLOWED_VAL_FLAGS = new Set([
      "period",
      "materiality",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_VAL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot valuation'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot valuation <filing.pdf|ixbrl.htm|model.xlsx|csv> [--period <p>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const valCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (valCol) {
      console.error(`Error: ${valCol}`);
      return 1;
    }

    const hasPeriodFlag = flags.has("period");
    const reqPeriod = hasPeriodFlag ? String(flags.get("period") ?? "") : undefined;
    if (hasPeriodFlag && !reqPeriod?.trim()) {
      console.error("Error: --period must be a non-empty fiscal period label (e.g. FY2025 or Q4 2025).");
      return 1;
    }
    let valMateriality: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      valMateriality = mNum;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: reqPeriod,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    const valReport = runValuationAudit({ pdfModel, xlsxModel }, { period: reqPeriod, materiality: valMateriality });
    if (hasPeriodFlag && valReport.warnings.some((w) => w.startsWith(`Requested period "`))) {
      for (const w of valReport.warnings) console.error(`Error: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      return 1;
    }
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportValuationAuditXlsx(valReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildValuationMemoMarkdown(valReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(valReport, null, 2));
    } else {
      for (const w of valReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildValuationMemoMarkdown(valReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (valReport.failCount > 0 || valReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "fx") {
    const ALLOWED_FX_FLAGS = new Set([
      "prior-period",
      "current-period",
      "local-currency",
      "reporting-currency",
      "fx-rates",
      "materiality",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_FX_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot fx'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot fx <filing.pdf|ixbrl.htm|model.xlsx|csv> [--prior-period <p>] [--current-period <p>] [--local-currency <EUR>] [--reporting-currency <USD>] [--fx-rates <json>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const fxCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (fxCol) {
      console.error(`Error: ${fxCol}`);
      return 1;
    }

    const hasPriorFlag = flags.has("prior-period");
    const hasCurrentFlag = flags.has("current-period");
    const reqPrior = hasPriorFlag ? String(flags.get("prior-period") ?? "") : undefined;
    const reqCurrent = hasCurrentFlag ? String(flags.get("current-period") ?? "") : undefined;
    if (hasPriorFlag && !reqPrior?.trim()) {
      console.error("Error: --prior-period must be a non-empty fiscal period label.");
      return 1;
    }
    if (hasCurrentFlag && !reqCurrent?.trim()) {
      console.error("Error: --current-period must be a non-empty fiscal period label.");
      return 1;
    }

    let fxMateriality: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      fxMateriality = mNum;
    }

    let fxRatesOverride: { priorAvg: number; currentAvg: number; priorSpot?: number; currentSpot?: number } | undefined;
    if (flags.has("fx-rates")) {
      try {
        const parsed = JSON.parse(String(flags.get("fx-rates") ?? "")) as Record<string, unknown>;
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
          console.error("Error: --fx-rates must be a JSON object with priorAvg and currentAvg.");
          return 1;
        }
        // RT19-14: Reject JSON `null`, booleans, arrays, and strings (`Number(null)===0` / `Number(true)===1` bug!)
        const isJsonNum = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);
        if (!isJsonNum(parsed.priorAvg) || !isJsonNum(parsed.currentAvg)) {
          console.error("Error: --fx-rates priorAvg and currentAvg must be finite JSON numbers.");
          return 1;
        }
        if (parsed.priorSpot !== undefined && !isJsonNum(parsed.priorSpot)) {
          console.error("Error: --fx-rates priorSpot must be a finite JSON number when provided.");
          return 1;
        }
        if (parsed.currentSpot !== undefined && !isJsonNum(parsed.currentSpot)) {
          console.error("Error: --fx-rates currentSpot must be a finite JSON number when provided.");
          return 1;
        }
        fxRatesOverride = {
          priorAvg: parsed.priorAvg,
          currentAvg: parsed.currentAvg,
          priorSpot: parsed.priorSpot,
          currentSpot: parsed.currentSpot,
        };
      } catch (err) {
        console.error(`Error: Failed to parse --fx-rates JSON: ${err instanceof Error ? err.message : String(err)}`);
        return 1;
      }
    }

    // RT19-12 & RT19-23: Strictly validate `--local-currency` and `--reporting-currency` (reject bare flags/unknown codes!)
    let reqLocalCur: string | undefined;
    if (flags.has("local-currency")) {
      const raw = flags.get("local-currency");
      if (typeof raw !== "string" || !KNOWN_FX_CURRENCIES.has(raw.trim().toUpperCase())) {
        console.error(`Error: --local-currency must be a valid ISO currency code (got "${String(raw)}").`);
        return 1;
      }
      reqLocalCur = raw.trim().toUpperCase();
    }
    let reqRepCur: string | undefined;
    if (flags.has("reporting-currency")) {
      const raw = flags.get("reporting-currency");
      if (typeof raw !== "string" || !KNOWN_FX_CURRENCIES.has(raw.trim().toUpperCase())) {
        console.error(`Error: --reporting-currency must be a valid ISO currency code (got "${String(raw)}").`);
        return 1;
      }
      reqRepCur = raw.trim().toUpperCase();
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: reqCurrent,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };
    const fxReport = runFxTranslationAudit(
      { pdfModel, xlsxModel },
      {
        priorPeriod: reqPrior,
        currentPeriod: reqCurrent,
        localCurrency: reqLocalCur,
        reportingCurrency: reqRepCur,
        fxRatesOverride,
        materiality: fxMateriality,
      },
    );
    if (
      (hasPriorFlag && fxReport.warnings.some((w) => w.startsWith(`Requested prior period "`))) ||
      (hasCurrentFlag && fxReport.warnings.some((w) => w.startsWith(`Requested current period "`)))
    ) {
      for (const w of fxReport.warnings) console.error(`Error: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      return 1;
    }
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportFxTranslationAuditXlsx(fxReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildFxAuditMemoMarkdown(fxReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(fxReport, null, 2));
    } else {
      for (const w of fxReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildFxAuditMemoMarkdown(fxReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (fxReport.failCount > 0 || fxReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "diligence") {
    const ALLOWED_DIL_FLAGS = new Set([
      "period",
      "prior-period",
      "current-period",
      "local-currency",
      "reporting-currency",
      "fx-rates",
      "materiality",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DIL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot diligence'.`);
        return 1;
      }
    }
    // RT20-18: Support 1 OR 2 positional inputs (`<filing|model> [companion]`) so PDF covenants + Excel AST/3-Stmt run together!
    const targetPath = positionals[0];
    const secondPath = positionals[1];
    if (!targetPath || positionals.length > 2) {
      console.error(
        "Usage: crossfoot diligence <filing.pdf|ixbrl.htm|model.xlsx|csv> [companion.xlsx|pdf] [--period <p>] [--prior-period <p>] [--current-period <p>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const inputPaths = secondPath ? [targetPath, secondPath] : [targetPath];
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, inputPaths);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, inputPaths);
    const dilCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (dilCol) {
      console.error(`Error: ${dilCol}`);
      return 1;
    }

    // RT20-09: Reject empty/missing --period, --prior-period, --current-period and unknown ISO currencies!
    for (const pf of ["period", "prior-period", "current-period"] as const) {
      if (flags.has(pf)) {
        const pv = flags.get(pf);
        if (typeof pv !== "string" || !pv.trim()) {
          console.error(`Error: --${pf} requires a non-empty period value.`);
          return 1;
        }
      }
    }
    let dilLocalCcy: string | undefined;
    if (flags.has("local-currency")) {
      const raw = flags.get("local-currency");
      if (typeof raw !== "string" || !KNOWN_FX_CURRENCIES.has(raw.trim().toUpperCase())) {
        console.error(`Error: --local-currency must be a known 3-letter ISO currency code (got '${String(raw ?? "")}').`);
        return 1;
      }
      dilLocalCcy = raw.trim().toUpperCase();
    }
    let dilRepCcy: string | undefined;
    if (flags.has("reporting-currency")) {
      const raw = flags.get("reporting-currency");
      if (typeof raw !== "string" || !KNOWN_FX_CURRENCIES.has(raw.trim().toUpperCase())) {
        console.error(`Error: --reporting-currency must be a known 3-letter ISO currency code (got '${String(raw ?? "")}').`);
        return 1;
      }
      dilRepCcy = raw.trim().toUpperCase();
    }

    // RT20-04: Bound --materiality to safe micro-unit BigInt range (`<= 1e9` / `Number.isSafeInteger(Math.round(m * 1e6))`)!
    let dilMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      dilMat = mNum;
    }

    let fxRatesOverride: { priorAvg: number; currentAvg: number; priorSpot?: number; currentSpot?: number } | undefined;
    if (flags.has("fx-rates")) {
      try {
        const parsed = JSON.parse(String(flags.get("fx-rates") ?? "")) as Record<string, unknown>;
        const isJsonNum = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed) || !isJsonNum(parsed.priorAvg) || !isJsonNum(parsed.currentAvg)) {
          console.error("Error: --fx-rates must be a JSON object with finite numeric priorAvg and currentAvg.");
          return 1;
        }
        if ((parsed.priorSpot !== undefined && !isJsonNum(parsed.priorSpot)) || (parsed.currentSpot !== undefined && !isJsonNum(parsed.currentSpot))) {
          console.error("Error: --fx-rates priorSpot/currentSpot must be finite JSON numbers.");
          return 1;
        }
        fxRatesOverride = {
          priorAvg: parsed.priorAvg,
          currentAvg: parsed.currentAvg,
          priorSpot: parsed.priorSpot,
          currentSpot: parsed.currentSpot,
        };
      } catch (err) {
        console.error(`Error: Failed to parse --fx-rates JSON: ${err instanceof Error ? err.message : String(err)}`);
        return 1;
      }
    }

    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    for (const p of inputPaths) {
      const lower = p.toLowerCase();
      if (lower.endsWith(".xlsx")) {
        if (xlsxModel) {
          console.error("Error: 'crossfoot diligence' accepts at most one spreadsheet (.xlsx/.csv/.tsv) input.");
          return 1;
        }
        const b = readBoundedFile(p, MAX_XLSX_BYTES, "Spreadsheet");
        xlsxModel = await parseXlsxBytes(b, basename(p));
      } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
        if (xlsxModel) {
          console.error("Error: 'crossfoot diligence' accepts at most one spreadsheet (.xlsx/.csv/.tsv) input.");
          return 1;
        }
        const b = readBoundedFile(p, MAX_XLSX_BYTES, "CSV");
        xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(p));
      } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
        if (pdfModel) {
          console.error("Error: 'crossfoot diligence' accepts at most one document (.pdf/.htm/.xhtml) input.");
          return 1;
        }
        const b = readBoundedFile(p, MAX_PDF_BYTES, "iXBRL filing");
        pdfModel = (
          await parseInlineXbrlBytes(b, basename(p), { locale: rawLocale, roundingMode: rawRounding })
        ).asDocumentModel;
      } else {
        if (pdfModel) {
          console.error("Error: 'crossfoot diligence' accepts at most one document (.pdf/.htm/.xhtml) input.");
          return 1;
        }
        const b = readBoundedFile(p, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, {
          fileName: basename(p),
          locale: rawLocale,
          roundingMode: rawRounding,
        });
      }
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };

    const dilReport = runExecutiveDiligenceSuite(
      { pdfModel, xlsxModel },
      {
        period: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
        priorPeriod: typeof flags.get("prior-period") === "string" ? String(flags.get("prior-period")).trim() : undefined,
        currentPeriod: typeof flags.get("current-period") === "string" ? String(flags.get("current-period")).trim() : undefined,
        materiality: dilMat,
        fxOptions: {
          localCurrency: dilLocalCcy,
          reportingCurrency: dilRepCcy,
          fxRatesOverride,
        },
      },
    );

    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportDealRoomAuditXlsx(dilReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildDealRoomMemoMarkdown(dilReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(dilReport, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      for (const w of dilReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildDealRoomMemoMarkdown(dilReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    // RT20-09: Fail CI under --fail-on-red on CRITICAL, HIGH, INSUFFICIENT_DATA, or scanned/low-text PDFs!
    return flags.get("fail-on-red") &&
      (dilReport.criticalCount > 0 ||
        dilReport.highCount > 0 ||
        dilReport.overallVerdict === "INSUFFICIENT_DATA" ||
        Boolean(pdfModel?.isScannedOrLowText))
      ? 2
      : 0;
  }

  if (cmd === "saas") {
    const ALLOWED_SAAS_FLAGS = new Set([
      "period",
      "materiality",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SAAS_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot saas'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot saas <model.xlsx|csv|filing.pdf|ixbrl.htm> [--period <p>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    if (flags.has("period")) {
      const pv = flags.get("period");
      if (typeof pv !== "string" || !pv.trim()) {
        console.error("Error: --period requires a non-empty value.");
        return 1;
      }
    }
    let saasMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      saasMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const saasCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (saasCol) {
      console.error(`Error: ${saasCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };

    const saasReport = runSaasCohortAudit(
      { pdfModel, xlsxModel },
      {
        period: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
        materiality: saasMat,
      },
    );

    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportSaasCohortAuditXlsx(saasReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildSaasAuditMemoMarkdown(saasReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(saasReport, null, 2));
    } else {
      for (const w of saasReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildSaasAuditMemoMarkdown(saasReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    // RT21-15: Fail closed on scanned/low-text PDFs under --fail-on-red!
    return flags.get("fail-on-red") &&
      (saasReport.failCount > 0 || saasReport.overallStatus === "INCOMPLETE" || Boolean(pdfModel?.isScannedOrLowText))
      ? 2
      : 0;
  }

  if (cmd === "captable") {
    const ALLOWED_CAP_FLAGS = new Set([
      "materiality",
      "rounding",
      "locale",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CAP_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot captable'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot captable <model.xlsx|csv|filing.pdf|ixbrl.htm> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let capMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      capMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const capCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (capCol) {
      console.error(`Error: ${capCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else if (lower.endsWith(".htm") || lower.endsWith(".html") || lower.endsWith(".xhtml")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "iXBRL filing");
      pdfModel = (
        await parseInlineXbrlBytes(b, basename(targetPath), { locale: rawLocale, roundingMode: rawRounding })
      ).asDocumentModel;
    } else {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, {
        fileName: basename(targetPath),
        locale: rawLocale,
        roundingMode: rawRounding,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };

    const capReport = runCapTableAudit({ pdfModel, xlsxModel }, { materiality: capMat });
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportCapTableAuditXlsx(capReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildCapTableMemoMarkdown(capReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(capReport, null, 2));
    } else {
      for (const w of capReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      const safeMd = buildCapTableMemoMarkdown(capReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") &&
      (capReport.failCount > 0 || capReport.overallStatus === "INCOMPLETE" || Boolean(pdfModel?.isScannedOrLowText))
      ? 2
      : 0;
  }

  if (cmd === "debt") {
    const ALLOWED_DEBT_FLAGS = new Set([
      "period",
      "materiality",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DEBT_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot debt'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot debt <model.xlsx|csv> [--period <p>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    if (flags.has("period")) {
      const pv = flags.get("period");
      if (typeof pv !== "string" || !pv.trim()) {
        console.error("Error: --period requires a non-empty value.");
        return 1;
      }
    }
    let debtMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      debtMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const debtCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (debtCol) {
      console.error(`Error: ${debtCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8").decode(b), basename(targetPath));
    } else {
      console.error("Error: 'crossfoot debt' requires an .xlsx, .csv, or .tsv debt schedule workbook.");
      return 1;
    }

    const reqPeriod = typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined;
    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: reqPeriod,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };

    const debtReport = runDebtScheduleAudit({ xlsxModel }, { period: reqPeriod, materiality: debtMat });
    if (flags.has("period") && debtReport.warnings.some((w) => w.startsWith(`Requested period "`))) {
      for (const w of debtReport.warnings) console.error(`Error: ${w.replace(/[\x00-\x1f\x7f]/g, "?")}`);
      return 1;
    }
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportDebtScheduleAuditXlsx(debtReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildDebtScheduleMemoMarkdown(debtReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(debtReport, null, 2));
    } else {
      for (const w of debtReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      const safeMd = buildDebtScheduleMemoMarkdown(debtReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (debtReport.failCount > 0 || debtReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "merger") {
    const ALLOWED_MERGER_FLAGS = new Set([
      "deal-structure",
      "materiality",
      "client",
      "prepared-by",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MERGER_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot merger'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot merger <model.xlsx|csv> [--deal-structure <stock|asset>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let dealStructure: "STOCK" | "ASSET" | undefined;
    if (flags.has("deal-structure")) {
      const ds = String(flags.get("deal-structure") ?? "").trim().toUpperCase();
      if (ds !== "STOCK" && ds !== "ASSET") {
        console.error(`Error: --deal-structure must be 'stock' or 'asset' (got '${ds}').`);
        return 1;
      }
      dealStructure = ds;
    }
    let mMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      mMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const mCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (mCol) {
      console.error(`Error: ${mCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      // RT24-22: Strict UTF-8 decoding for CSV/TSV
      xlsxModel = await parseCsvWorkbook(new TextDecoder("utf-8", { fatal: true }).decode(b), basename(targetPath));
    } else {
      console.error("Error: 'crossfoot merger' requires an .xlsx, .csv, or .tsv merger model workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
    };

    const mReport = runMergerModelAudit({ xlsxModel }, { materiality: mMat, dealStructure });
    const safeMd = buildMergerAuditMemoMarkdown(mReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportMergerAuditXlsx(mReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      // RT24-22: Escape C1 control sequences (e.g. CSI \u009b) in terminal JSON output!
      console.log(JSON.stringify(mReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of mReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (mReport.failCount > 0 || mReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "lease") {
    const ALLOWED_LEASE_FLAGS = new Set([
      "lease-type",
      "payment-timing",
      "materiality",
      "locale",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LEASE_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot lease'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot lease <model.xlsx|csv> [--lease-type <operating|finance>] [--payment-timing <end|beginning>] [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let leaseType: "OPERATING" | "FINANCE" | undefined;
    if (flags.has("lease-type")) {
      const lt = String(flags.get("lease-type") ?? "").trim().toUpperCase();
      if (lt !== "OPERATING" && lt !== "FINANCE") {
        console.error(`Error: --lease-type must be 'operating' or 'finance' (got '${lt}').`);
        return 1;
      }
      leaseType = lt;
    }
    let paymentTiming: "END" | "BEGINNING" | undefined;
    if (flags.has("payment-timing")) {
      const pt = String(flags.get("payment-timing") ?? "").trim().toUpperCase();
      if (pt !== "END" && pt !== "BEGINNING") {
        console.error(`Error: --payment-timing must be 'end' or 'beginning' (got '${pt}').`);
        return 1;
      }
      paymentTiming = pt;
    }
    let lMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!mRaw || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      lMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const lCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lCol) {
      console.error(`Error: ${lCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot lease' requires an .xlsx, .csv, or .tsv lease schedule workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lReport = runLeaseAudit({ xlsxModel }, { materiality: lMat, leaseType, paymentTiming });
    // RT25-26: Normalize CRLF cleanly instead of turning `\r` into `?`!
    const safeMd = buildLeaseAuditMemoMarkdown(lReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Lease audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportLeaseAuditXlsx(lReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(lReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of lReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lReport.failCount > 0 || lReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "revrec") {
    const ALLOWED_REVREC_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_REVREC_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot revrec'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot revrec <model.xlsx|csv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let rMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      // RT26-21: Reject hex/scientific/invalid formats on --materiality!
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      rMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const rCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (rCol) {
      console.error(`Error: ${rCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot revrec' requires an .xlsx, .csv, or .tsv revenue recognition workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const rReport = runRevRecAudit({ xlsxModel }, { materiality: rMat });
    const safeMd = buildRevRecAuditMemoMarkdown(rReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (rReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: RevRec audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportRevRecAuditXlsx(rReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(rReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of rReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (rReport.failCount > 0 || rReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "tax") {
    const ALLOWED_TAX_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_TAX_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot tax'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot tax <model.xlsx|csv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let tMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      tMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const tCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (tCol) {
      console.error(`Error: ${tCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot tax' requires an .xlsx, .csv, or .tsv income tax provision workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const tReport = runTaxProvisionAudit({ xlsxModel }, { materiality: tMat });
    const safeMd = buildTaxProvisionMemoMarkdown(tReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (tReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Tax Provision audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportTaxProvisionAuditXlsx(tReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(tReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of tReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (tReport.failCount > 0 || tReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "sbc") {
    const ALLOWED_SBC_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SBC_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot sbc'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot sbc <model.xlsx|csv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let sMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      sMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const sCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (sCol) {
      console.error(`Error: ${sCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot sbc' requires an .xlsx, .csv, or .tsv stock-based compensation workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const sReport = runSbcAudit({ xlsxModel }, { materiality: sMat });
    const safeMd = buildSbcAuditMemoMarkdown(sReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (sReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: SBC audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSbcAuditXlsx(sReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(sReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of sReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (sReport.failCount > 0 || sReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "ppe") {
    const ALLOWED_PPE_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PPE_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot ppe'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot ppe <model.xlsx|csv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let pMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      pMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const pCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pCol) {
      console.error(`Error: ${pCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot ppe' requires an .xlsx, .csv, or .tsv fixed assets / intangibles workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const pReport = runFixedAssetsAudit({ xlsxModel }, { materiality: pMat });
    const safeMd = buildFixedAssetsMemoMarkdown(pReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (pReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Fixed Assets audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportFixedAssetsAuditXlsx(pReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(pReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of pReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pReport.failCount > 0 || pReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "inventory") {
    const ALLOWED_INV_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_INV_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot inventory'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot inventory <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let iMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      iMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const iCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (iCol) {
      console.error(`Error: ${iCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot inventory' requires an .xlsx, .csv, or .tsv inventory valuation workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const iReport = runInventoryAudit({ xlsxModel }, { materiality: iMat });
    const safeMd = buildInventoryMemoMarkdown(iReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (iReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Inventory audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportInventoryAuditXlsx(iReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(iReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of iReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (iReport.failCount > 0 || iReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cecl") {
    const ALLOWED_CECL_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CECL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot cecl'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cecl <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let cMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      cMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const cCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (cCol) {
      console.error(`Error: ${cCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot cecl' requires an .xlsx, .csv, or .tsv CECL / AR Aging workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cReport = runCeclAudit({ xlsxModel }, { materiality: cMat });
    const safeMd = buildCeclMemoMarkdown(cReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (cReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CECL audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCeclAuditXlsx(cReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(cReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of cReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cReport.failCount > 0 || cReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "pension") {
    const ALLOWED_PENSION_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PENSION_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot pension'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot pension <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let pMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      pMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const pCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pCol) {
      console.error(`Error: ${pCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot pension' requires an .xlsx, .csv, or .tsv ASC 715 Pension/OPEB workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const pReport = runPensionAudit({ xlsxModel }, { materiality: pMat });
    const safeMd = buildPensionAuditMemoMarkdown(pReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (pReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Pension audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportPensionAuditXlsx(pReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(pReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of pReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pReport.failCount > 0 || pReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "goodwill") {
    const ALLOWED_GOODWILL_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_GOODWILL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot goodwill'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot goodwill <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let gwMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      gwMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const gwCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (gwCol) {
      console.error(`Error: ${gwCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot goodwill' requires an .xlsx, .csv, or .tsv ASC 350 / IAS 36 Goodwill workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const gwReport = runGoodwillAudit({ xlsxModel }, { materiality: gwMat });
    const safeMd = buildGoodwillAuditMemoMarkdown(gwReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (gwReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Goodwill audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportGoodwillAuditXlsx(gwReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(gwReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of gwReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (gwReport.failCount > 0 || gwReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "hedge") {
    const ALLOWED_HEDGE_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_HEDGE_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot hedge'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot hedge <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let hdgMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      hdgMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const hdgCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (hdgCol) {
      console.error(`Error: ${hdgCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot hedge' requires an .xlsx, .csv, or .tsv ASC 815 / IFRS 9 Derivatives & Hedge workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const hdgReport = runHedgeAudit({ xlsxModel }, { materiality: hdgMat });
    const safeMd = buildHedgeAuditMemoMarkdown(hdgReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (hdgReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Hedge audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportHedgeAuditXlsx(hdgReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(hdgReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of hdgReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (hdgReport.failCount > 0 || hdgReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "segment") {
    const ALLOWED_SEG_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SEG_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot segment'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot segment <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let segMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      segMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const segCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (segCol) {
      console.error(`Error: ${segCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot segment' requires an .xlsx, .csv, or .tsv ASC 280 / IFRS 8 Segment Reporting workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const segReport = runSegmentAudit({ xlsxModel }, { materiality: segMat });
    const safeMd = buildSegmentAuditMemoMarkdown(segReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (segReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Segment audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSegmentAuditXlsx(segReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(segReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of segReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (segReport.failCount > 0 || segReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "provisions") {
    const ALLOWED_PROV_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PROV_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot provisions'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot provisions <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let provMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      provMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const provCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (provCol) {
      console.error(`Error: ${provCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot provisions' requires an .xlsx, .csv, or .tsv ASC 410/420/450/460 or IAS 37 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const provReport = runProvisionAudit({ xlsxModel }, { materiality: provMat });
    const safeMd = buildProvisionAuditMemoMarkdown(provReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (provReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Provisions audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportProvisionAuditXlsx(provReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(provReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of provReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (provReport.failCount > 0 || provReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "consolidate") {
    const ALLOWED_CONSOL_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CONSOL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot consolidate'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot consolidate <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let consolMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      consolMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const consolCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (consolCol) {
      console.error(`Error: ${consolCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot consolidate' requires an .xlsx, .csv, or .tsv ASC 810 / ASC 323 or IFRS 10 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const consolReport = runConsolidationAudit({ xlsxModel }, { materiality: consolMat });
    const safeMd = buildConsolidationAuditMemoMarkdown(consolReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (consolReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Consolidation audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportConsolidationAuditXlsx(consolReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(consolReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of consolReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (consolReport.failCount > 0 || consolReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cashflow") {
    const ALLOWED_CF_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot cashflow'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cashflow <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let cfMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      cfMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const cfCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (cfCol) {
      console.error(`Error: ${cfCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot cashflow' requires an .xlsx, .csv, or .tsv ASC 230 / IAS 7 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cfReport = runCashFlowAudit({ xlsxModel }, { materiality: cfMat });
    const safeMd = buildCashFlowAuditMemoMarkdown(cfReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (cfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cash Flow audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCashFlowAuditXlsx(cfReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(cfReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of cfReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cfReport.failCount > 0 || cfReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "equity") {
    const ALLOWED_EQ_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EQ_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot equity'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot equity <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let eqMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      eqMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const eqCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (eqCol) {
      console.error(`Error: ${eqCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot equity' requires an .xlsx, .csv, or .tsv ASC 505 / IAS 1 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const eqReport = runEquityAudit({ xlsxModel }, { materiality: eqMat });
    const safeMd = buildEquityAuditMemoMarkdown(eqReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (eqReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Equity audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportEquityAuditXlsx(eqReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(eqReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of eqReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (eqReport.failCount > 0 || eqReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "fairvalue") {
    const ALLOWED_FV_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_FV_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot fairvalue'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot fairvalue <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let fvMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      fvMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const fvCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (fvCol) {
      console.error(`Error: ${fvCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot fairvalue' requires an .xlsx, .csv, or .tsv ASC 820 / IFRS 13 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const fvReport = runFairValueAudit({ xlsxModel }, { materiality: fvMat });
    const safeMd = buildFairValueAuditMemoMarkdown(fvReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (fvReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Fair Value audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportFairValueAuditXlsx(fvReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(fvReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of fvReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (fvReport.failCount > 0 || fvReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "bondamort") {
    const ALLOWED_EIR_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EIR_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot bondamort'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot bondamort <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let eirMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      eirMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const eirCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (eirCol) {
      console.error(`Error: ${eirCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot bondamort' requires an .xlsx, .csv, or .tsv ASC 835-30 / IFRS 9 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const eirReport = runDebtAmortAudit({ xlsxModel }, { materiality: eirMat });
    const safeMd = buildDebtAmortAuditMemoMarkdown(eirReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (eirReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Debt EIR audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportDebtAmortAuditXlsx(eirReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(eirReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of eirReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (eirReport.failCount > 0 || eirReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "discops") {
    const ALLOWED_DISC_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DISC_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot discops'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot discops <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let discMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      discMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const discCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (discCol) {
      console.error(`Error: ${discCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot discops' requires an .xlsx, .csv, or .tsv ASC 205-20 / IFRS 5 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const discReport = runDiscontinuedOpsAudit({ xlsxModel }, { materiality: discMat });
    const safeMd = buildDiscontinuedOpsAuditMemoMarkdown(discReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (discReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Discontinued Operations audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportDiscontinuedOpsAuditXlsx(discReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(discReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of discReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (discReport.failCount > 0 || discReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "convertible") {
    const ALLOWED_CONV_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CONV_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot convertible'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot convertible <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let convMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      convMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const convCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (convCol) {
      console.error(`Error: ${convCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot convertible' requires an .xlsx, .csv, or .tsv ASC 470-20 / ASU 2020-06 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const convReport = runConvertibleDebtAudit({ xlsxModel }, { materiality: convMat });
    const safeMd = buildConvertibleDebtAuditMemoMarkdown(convReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (convReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Convertible Debt audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportConvertibleDebtAuditXlsx(convReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(convReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of convReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (convReport.failCount > 0 || convReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "capint") {
    const ALLOWED_CI_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CI_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot capint'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot capint <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let ciMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      ciMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const ciCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (ciCol) {
      console.error(`Error: ${ciCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot capint' requires an .xlsx, .csv, or .tsv ASC 835-20 / IAS 23 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ciReport = runCapitalizedInterestAudit({ xlsxModel }, { materiality: ciMat });
    const safeMd = buildCapitalizedInterestAuditMemoMarkdown(ciReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ciReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Capitalized Interest audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCapitalizedInterestAuditXlsx(ciReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(ciReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of ciReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ciReport.failCount > 0 || ciReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "swcap") {
    const ALLOWED_SW_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SW_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot swcap'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot swcap <model.xlsx|csv|tsv> [--materiality <$>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let swMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      swMat = mNum;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const swCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (swCol) {
      console.error(`Error: ${swCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot swcap' requires an .xlsx, .csv, or .tsv ASC 350-40 / ASC 340-40 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    let swCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      swCurrency = cRaw;
    }

    const swReport = runSoftwareCapAudit({ xlsxModel }, { materiality: swMat, currency: swCurrency });
    const safeMd = buildSoftwareCapAuditMemoMarkdown(swReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (swReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Software Capitalization audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSoftwareCapAuditXlsx(swReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(swReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of swReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (swReport.failCount > 0 || swReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "securitize") {
    const ALLOWED_SEC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SEC_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot securitize'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot securitize <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let secMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      secMat = mNum;
    }
    let secCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      secCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const secCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (secCol) {
      console.error(`Error: ${secCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot securitize' requires an .xlsx, .csv, or .tsv ASC 860 / ASU 2022-04 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const secReport = runSecuritizationAudit({ xlsxModel }, { materiality: secMat, currency: secCurrency });
    const safeMd = buildSecuritizationAuditMemoMarkdown(secReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (secReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Securitization / Supplier Finance audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSecuritizationAuditXlsx(secReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(secReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of secReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (secReport.failCount > 0 || secReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "govgrants") {
    const ALLOWED_GG_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_GG_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot govgrants'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot govgrants <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let ggMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      ggMat = mNum;
    }
    let ggCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      ggCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const ggCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (ggCol) {
      console.error(`Error: ${ggCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot govgrants' requires an .xlsx, .csv, or .tsv ASC 832 / IAS 20 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ggReport = runGovGrantsAudit({ xlsxModel }, { materiality: ggMat, currency: ggCurrency });
    const safeMd = buildGovGrantsAuditMemoMarkdown(ggReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ggReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Government Grants / Tax Credits audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportGovGrantsAuditXlsx(ggReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(ggReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of ggReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ggReport.failCount > 0 || ggReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "securities") {
    const ALLOWED_SEC320_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SEC320_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot securities'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot securities <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let sMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      sMat = mNum;
    }
    let sCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      sCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const sCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (sCol) {
      console.error(`Error: ${sCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot securities' requires an .xlsx, .csv, or .tsv ASC 320 / IFRS 9 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const sReport = runSecuritiesAudit({ xlsxModel }, { materiality: sMat, currency: sCurrency });
    const safeMd = buildSecuritiesAuditMemoMarkdown(sReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (sReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Marketable Securities audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSecuritiesAuditXlsx(sReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(sReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of sReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (sReport.failCount > 0 || sReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "saleleaseback") {
    const ALLOWED_SLB_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SLB_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot saleleaseback'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot saleleaseback <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let slbMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      slbMat = mNum;
    }
    let slbCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      slbCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const slbCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (slbCol) {
      console.error(`Error: ${slbCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot saleleaseback' requires an .xlsx, .csv, or .tsv ASC 842-40 / IFRS 16 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const slbReport = runSaleLeasebackAudit({ xlsxModel }, { materiality: slbMat, currency: slbCurrency });
    const safeMd = buildSaleLeasebackAuditMemoMarkdown(slbReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (slbReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Sale-Leaseback audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSaleLeasebackAuditXlsx(slbReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(slbReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of slbReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (slbReport.failCount > 0 || slbReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "insurance") {
    const ALLOWED_INS_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_INS_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot insurance'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot insurance <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let insMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      insMat = mNum;
    }
    let insCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      insCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const insCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (insCol) {
      console.error(`Error: ${insCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot insurance' requires an .xlsx, .csv, or .tsv ASC 944 / IFRS 17 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const insReport = runInsuranceAudit({ xlsxModel }, { materiality: insMat, currency: insCurrency });
    const safeMd = buildInsuranceAuditMemoMarkdown(insReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (insReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Insurance audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportInsuranceAuditXlsx(insReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(insReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of insReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (insReport.failCount > 0 || insReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "fundnav") {
    const ALLOWED_FUND_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_FUND_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot fundnav'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot fundnav <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let fundMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      fundMat = mNum;
    }
    let fundCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      fundCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const fundCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (fundCol) {
      console.error(`Error: ${fundCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot fundnav' requires an .xlsx, .csv, or .tsv ASC 946 / ILPA fund NAV workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const fundReport = runFundNavAudit({ xlsxModel }, { materiality: fundMat, currency: fundCurrency });
    const safeMd = buildFundNavAuditMemoMarkdown(fundReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (fundReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Fund NAV audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportFundNavAuditXlsx(fundReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(fundReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of fundReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (fundReport.failCount > 0 || fundReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "extractive") {
    const ALLOWED_EXT_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EXT_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot extractive'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot extractive <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let extMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      extMat = mNum;
    }
    let extCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      extCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const extCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (extCol) {
      console.error(`Error: ${extCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot extractive' requires an .xlsx, .csv, or .tsv ASC 932 / SEC 4-10 workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const extReport = runExtractiveAudit({ xlsxModel }, { materiality: extMat, currency: extCurrency });
    const safeMd = buildExtractiveAuditMemoMarkdown(extReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (extReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Extractive reserves audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportExtractiveAuditXlsx(extReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(extReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of extReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (extReport.failCount > 0 || extReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "reit") {
    const ALLOWED_REIT_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_REIT_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot reit'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot reit <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let reitMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      reitMat = mNum;
    }
    let reitCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      reitCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const reitCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (reitCol) {
      console.error(`Error: ${reitCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot reit' requires an .xlsx, .csv, or .tsv NAREIT / EPRA REIT workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const reitReport = runReitFfoAudit({ xlsxModel }, { materiality: reitMat, currency: reitCurrency });
    const safeMd = buildReitFfoAuditMemoMarkdown(reitReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (reitReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: REIT FFO/NOI audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportReitFfoAuditXlsx(reitReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(reitReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of reitReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (reitReport.failCount > 0 || reitReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "bank") {
    const ALLOWED_BANK_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BANK_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot bank'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot bank <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let bankMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      bankMat = mNum;
    }
    let bankCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      bankCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const bankCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (bankCol) {
      console.error(`Error: ${bankCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot bank' requires an .xlsx, .csv, or .tsv Basel III / FFIEC Call Report workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const bankReport = runBankCapitalAudit({ xlsxModel }, { materiality: bankMat, currency: bankCurrency });
    const safeMd = buildBankCapitalAuditMemoMarkdown(bankReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (bankReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Bank Basel III audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportBankCapitalAuditXlsx(bankReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(bankReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of bankReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (bankReport.failCount > 0 || bankReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "airline") {
    const ALLOWED_AIR_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_AIR_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot airline'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot airline <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let airMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      airMat = mNum;
    }
    let airCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      airCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const airCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (airCol) {
      console.error(`Error: ${airCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot airline' requires an .xlsx, .csv, or .tsv aviation/fleet workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const airReport = runAirlineFleetAudit({ xlsxModel }, { materiality: airMat, currency: airCurrency });
    const safeMd = buildAirlineFleetAuditMemoMarkdown(airReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (airReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Aviation & Fleet Economics audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportAirlineFleetAuditXlsx(airReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(airReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of airReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (airReport.failCount > 0 || airReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "telecom") {
    const ALLOWED_TEL_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_TEL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot telecom'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot telecom <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let telMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      telMat = mNum;
    }
    let telCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      telCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const telCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (telCol) {
      console.error(`Error: ${telCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot telecom' requires an .xlsx, .csv, or .tsv telecom/subscriber workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const telReport = runTelecomSubAudit({ xlsxModel }, { materiality: telMat, currency: telCurrency });
    const safeMd = buildTelecomSubAuditMemoMarkdown(telReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (telReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Telecom Subscriber Economics audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportTelecomSubAuditXlsx(telReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(telReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of telReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (telReport.failCount > 0 || telReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "retail") {
    const ALLOWED_RET_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_RET_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot retail'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot retail <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let retMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      retMat = mNum;
    }
    let retCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      retCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const retCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (retCol) {
      console.error(`Error: ${retCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot retail' requires an .xlsx, .csv, or .tsv retail/e-commerce/hospitality workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const retReport = runRetailHospitalityAudit({ xlsxModel }, { materiality: retMat, currency: retCurrency });
    const safeMd = buildRetailHospitalityAuditMemoMarkdown(retReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (retReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Retail & Hospitality Unit Economics audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportRetailHospitalityAuditXlsx(retReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(retReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of retReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (retReport.failCount > 0 || retReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "utility") {
    const ALLOWED_UTIL_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_UTIL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot utility'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot utility <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let utilMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      utilMat = mNum;
    }
    let utilCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      utilCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const utilCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (utilCol) {
      console.error(`Error: ${utilCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot utility' requires an .xlsx, .csv, or .tsv utility/power workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const utilReport = runUtilityRateBaseAudit({ xlsxModel }, { materiality: utilMat, currency: utilCurrency });
    const safeMd = buildUtilityRateBaseAuditMemoMarkdown(utilReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (utilReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Utility & Power Rate-Base audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportUtilityRateBaseAuditXlsx(utilReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(utilReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of utilReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (utilReport.failCount > 0 || utilReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "pharma") {
    const ALLOWED_PHARMA_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PHARMA_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot pharma'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot pharma <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let pharmaMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      pharmaMat = mNum;
    }
    let pharmaCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      pharmaCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const pharmaCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pharmaCol) {
      console.error(`Error: ${pharmaCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot pharma' requires an .xlsx, .csv, or .tsv pharma/biotech workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const pharmaReport = runPharmaPipelineAudit({ xlsxModel }, { materiality: pharmaMat, currency: pharmaCurrency });
    const safeMd = buildPharmaPipelineAuditMemoMarkdown(pharmaReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (pharmaReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Pharma / Biotech Pipeline & GTN audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportPharmaPipelineAuditXlsx(pharmaReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(pharmaReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of pharmaReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pharmaReport.failCount > 0 || pharmaReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "semi") {
    const ALLOWED_SEMI_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SEMI_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot semi'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot semi <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let semiMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      semiMat = mNum;
    }
    let semiCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      semiCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const semiCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (semiCol) {
      console.error(`Error: ${semiCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot semi' requires an .xlsx, .csv, or .tsv semiconductor/AI infra workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const semiReport = runSemiconductorAiInfraAudit({ xlsxModel }, { materiality: semiMat, currency: semiCurrency });
    const safeMd = buildSemiconductorAiInfraAuditMemoMarkdown(semiReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (semiReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Semiconductor & AI Infra audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSemiconductorAiInfraAuditXlsx(semiReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(semiReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of semiReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (semiReport.failCount > 0 || semiReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "auto") {
    const ALLOWED_AUTO_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_AUTO_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot auto'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot auto <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let autoMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      autoMat = mNum;
    }
    let autoCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      autoCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const autoCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (autoCol) {
      console.error(`Error: ${autoCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot auto' requires an .xlsx, .csv, or .tsv automotive/EV OEM workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const autoReport = runAutoEvOemAudit({ xlsxModel }, { materiality: autoMat, currency: autoCurrency });
    const safeMd = buildAutoEvOemAuditMemoMarkdown(autoReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (autoReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Automotive & EV OEM audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportAutoEvOemAuditXlsx(autoReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(autoReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of autoReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (autoReport.failCount > 0 || autoReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "defense") {
    const ALLOWED_DEF_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DEF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot defense'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot defense <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let defMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      defMat = mNum;
    }
    let defCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      defCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const defCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (defCol) {
      console.error(`Error: ${defCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot defense' requires an .xlsx, .csv, or .tsv defense/aerospace workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const defReport = runDefenseAeroAudit({ xlsxModel }, { materiality: defMat, currency: defCurrency });
    const safeMd = buildDefenseAeroAuditMemoMarkdown(defReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (defReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Defense & Aerospace audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportDefenseAeroAuditXlsx(defReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(defReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of defReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (defReport.failCount > 0 || defReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "logistics") {
    const ALLOWED_LOG_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LOG_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot logistics'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot logistics <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let logMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      logMat = mNum;
    }
    let logCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      logCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const logCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (logCol) {
      console.error(`Error: ${logCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot logistics' requires an .xlsx, .csv, or .tsv shipping/logistics workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const logReport = runShippingLogisticsAudit({ xlsxModel }, { materiality: logMat, currency: logCurrency });
    const safeMd = buildShippingLogisticsAuditMemoMarkdown(logReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (logReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Shipping & Logistics audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportShippingLogisticsAuditXlsx(logReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(logReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of logReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (logReport.failCount > 0 || logReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "payments") {
    const ALLOWED_PAY_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PAY_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot payments'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot payments <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let payMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (!/^\d+(?:\.\d+)?$/.test(mRaw) || !Number.isFinite(mNum) || mNum < 0 || !Number.isSafeInteger(Math.round(mNum * 1_000_000))) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds.");
        return 1;
      }
      payMat = mNum;
    }
    let payCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw}").`);
        return 1;
      }
      payCurrency = cRaw;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const payCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (payCol) {
      console.error(`Error: ${payCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot payments' requires an .xlsx, .csv, or .tsv payments/fintech workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const payReport = runPaymentsFintechAudit({ xlsxModel }, { materiality: payMat, currency: payCurrency });
    const safeMd = buildPaymentsFintechAuditMemoMarkdown(payReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (payReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Payments & FinTech audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportPaymentsFintechAuditXlsx(payReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(payReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of payReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (payReport.failCount > 0 || payReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "media") {
    const ALLOWED_MEDIA_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MEDIA_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot media'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot media <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let medMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const mNum = Number(mRaw);
      if (
        !/^\d+(?:\.\d+)?$/.test(mRaw) ||
        !Number.isFinite(mNum) ||
        mNum < 0 ||
        !Number.isSafeInteger(Math.round(mNum * 1_000_000)) ||
        (mNum > 0 && Math.round(mNum * 1_000_000) === 0)
      ) {
        console.error("Error: --materiality must be a non-negative finite decimal number within safe precision bounds (>= 0.000001 if non-zero).");
        return 1;
      }
      medMat = mNum;
    }
    let medCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        // RT65-19: Strip ANSI & C0/C1 control chars before echoing invalid --currency to stderr!
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      medCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const medCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (medCol) {
      console.error(`Error: ${medCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot media' requires an .xlsx, .csv, or .tsv media/streaming/adtech workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const medReport = runMediaAdtechAudit({ xlsxModel }, { materiality: medMat, currency: medCurrency });
    const safeMd = buildMediaAdtechAuditMemoMarkdown(medReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (medReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Media & AdTech audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportMediaAdtechAuditXlsx(medReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(medReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of medReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (medReport.failCount > 0 || medReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "healthcare") {
    const ALLOWED_HC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_HC_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot healthcare'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot healthcare <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let hcMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      hcMat = parsedM;
    }
    let hcCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      hcCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const hcCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (hcCol) {
      console.error(`Error: ${hcCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot healthcare' requires an .xlsx, .csv, or .tsv healthcare/hospital/managed-care workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const hcReport = runHealthcareHospitalAudit({ xlsxModel }, { materiality: hcMat, currency: hcCurrency });
    const safeMd = buildHealthcareHospitalAuditMemoMarkdown(hcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (hcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Healthcare audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportHealthcareHospitalAuditXlsx(hcReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(hcReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of hcReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (hcReport.failCount > 0 || hcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "agricpg") {
    const ALLOWED_AGRI_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_AGRI_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot agricpg'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot agricpg <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let agriMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      agriMat = parsedM;
    }
    let agriCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      agriCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const agriCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (agriCol) {
      console.error(`Error: ${agriCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot agricpg' requires an .xlsx, .csv, or .tsv agriculture/timberland/CPG workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const agriReport = runAgriCpgAudit({ xlsxModel }, { materiality: agriMat, currency: agriCurrency });
    const safeMd = buildAgriCpgAuditMemoMarkdown(agriReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (agriReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Agriculture & CPG audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportAgriCpgAuditXlsx(agriReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(agriReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of agriReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (agriReport.failCount > 0 || agriReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "industrial") {
    const ALLOWED_IND_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_IND_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot industrial'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot industrial <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let indMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      indMat = parsedM;
    }
    let indCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      indCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const indCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (indCol) {
      console.error(`Error: ${indCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot industrial' requires an .xlsx, .csv, or .tsv industrial/equipment-rental/EPC workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const indReport = runIndustrialEquipAudit({ xlsxModel }, { materiality: indMat, currency: indCurrency });
    const safeMd = buildIndustrialEquipAuditMemoMarkdown(indReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (indReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Industrial Equipment & EPC audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportIndustrialEquipAuditXlsx(indReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(indReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of indReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (indReport.failCount > 0 || indReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "wealth") {
    const ALLOWED_WM_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_WM_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot wealth'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot wealth <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let wmMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      wmMat = parsedM;
    }
    let wmCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      wmCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const wmCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (wmCol) {
      console.error(`Error: ${wmCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot wealth' requires an .xlsx, .csv, or .tsv asset/wealth management or brokerage workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const wmReport = runWealthBrokerageAudit({ xlsxModel }, { materiality: wmMat, currency: wmCurrency });
    const safeMd = buildWealthBrokerageAuditMemoMarkdown(wmReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (wmReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Asset & Wealth Management audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportWealthBrokerageAuditXlsx(wmReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(wmReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of wmReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (wmReport.failCount > 0 || wmReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "chem") {
    const ALLOWED_CHEM_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CHEM_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot chem'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot chem <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let chemMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      chemMat = parsedM;
    }
    let chemCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      chemCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const chemCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (chemCol) {
      console.error(`Error: ${chemCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot chem' requires an .xlsx, .csv, or .tsv chemicals/petrochemicals/refining workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const chemReport = runChemRefiningAudit({ xlsxModel }, { materiality: chemMat, currency: chemCurrency });
    const safeMd = buildChemRefiningAuditMemoMarkdown(chemReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (chemReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Chemicals & Refining audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportChemRefiningAuditXlsx(chemReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(chemReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of chemReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (chemReport.failCount > 0 || chemReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "marketplace") {
    const ALLOWED_MKT_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MKT_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot marketplace'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot marketplace <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let mktMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      mktMat = parsedM;
    }
    let mktCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      mktCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const mktCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (mktCol) {
      console.error(`Error: ${mktCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot marketplace' requires an .xlsx, .csv, or .tsv marketplace/gig platform workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const mktReport = runMarketplaceGigAudit({ xlsxModel }, { materiality: mktMat, currency: mktCurrency });
    const safeMd = buildMarketplaceGigAuditMemoMarkdown(mktReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (mktReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Marketplace & Gig Platform audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportMarketplaceGigAuditXlsx(mktReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(mktReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of mktReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (mktReport.failCount > 0 || mktReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "entertainment") {
    const ALLOWED_ENT_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_ENT_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot entertainment'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot entertainment <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let entMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      entMat = parsedM;
    }
    let entCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      entCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const entCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (entCol) {
      console.error(`Error: ${entCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot entertainment' requires an .xlsx, .csv, or .tsv entertainment/sports/cruise/casino workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const entReport = runSportsEntertainmentAudit({ xlsxModel }, { materiality: entMat, currency: entCurrency });
    const safeMd = buildSportsEntertainmentAuditMemoMarkdown(entReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (entReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Entertainment, Sports, Cruise & Casino audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSportsEntertainmentAuditXlsx(entReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(entReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of entReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (entReport.failCount > 0 || entReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "consulting") {
    const ALLOWED_PRO_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PRO_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot consulting'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot consulting <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let proMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      proMat = parsedM;
    }
    let proCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      proCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const proCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (proCol) {
      console.error(`Error: ${proCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot consulting' requires an .xlsx, .csv, or .tsv consulting/IT services/staffing workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const proReport = runStaffingConsultingAudit({ xlsxModel }, { materiality: proMat, currency: proCurrency });
    const safeMd = buildStaffingConsultingAuditMemoMarkdown(proReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (proReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Consulting & Staffing audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportStaffingConsultingAuditXlsx(proReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(proReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of proReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (proReport.failCount > 0 || proReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "waste") {
    const ALLOWED_WASTE_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_WASTE_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot waste'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot waste <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let wasteMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      wasteMat = parsedM;
    }
    let wasteCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      wasteCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const wasteCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (wasteCol) {
      console.error(`Error: ${wasteCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot waste' requires an .xlsx, .csv, or .tsv waste/environmental/recycling workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const wasteReport = runWasteEnvAudit({ xlsxModel }, { materiality: wasteMat, currency: wasteCurrency });
    const safeMd = buildWasteEnvAuditMemoMarkdown(wasteReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (wasteReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Waste & Environmental audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportWasteEnvAuditXlsx(wasteReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(wasteReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of wasteReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (wasteReport.failCount > 0 || wasteReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "edtech") {
    const ALLOWED_EDU_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EDU_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot edtech'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot edtech <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let eduMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      eduMat = parsedM;
    }
    let eduCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      eduCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const eduCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (eduCol) {
      console.error(`Error: ${eduCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot edtech' requires an .xlsx, .csv, or .tsv EdTech/higher-education workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const eduReport = runEdtechEduAudit({ xlsxModel }, { materiality: eduMat, currency: eduCurrency });
    const safeMd = buildEdtechEduAuditMemoMarkdown(eduReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (eduReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: EdTech & Higher Education audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportEdtechEduAuditXlsx(eduReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(eduReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of eduReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (eduReport.failCount > 0 || eduReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cloud") {
    const ALLOWED_CLD_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CLD_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot cloud'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cloud <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let cldMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      cldMat = parsedM;
    }
    let cldCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      cldCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const cldCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (cldCol) {
      console.error(`Error: ${cldCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot cloud' requires an .xlsx, .csv, or .tsv cybersecurity/cloud/consumption-AI workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cldReport = runCloudCyberAiAudit({ xlsxModel }, { materiality: cldMat, currency: cldCurrency });
    const safeMd = buildCloudCyberAiAuditMemoMarkdown(cldReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (cldReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cloud/Cyber/AI audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCloudCyberAiAuditXlsx(cldReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(cldReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of cldReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cldReport.failCount > 0 || cldReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "lending") {
    const ALLOWED_LEND_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LEND_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot lending'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot lending <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let lendMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      lendMat = parsedM;
    }
    let lendCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      lendCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const lendCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lendCol) {
      console.error(`Error: ${lendCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot lending' requires an .xlsx, .csv, or .tsv consumer lending/BNPL/card workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lendReport = runConsumerLendingAudit({ xlsxModel }, { materiality: lendMat, currency: lendCurrency });
    const safeMd = buildConsumerLendingAuditMemoMarkdown(lendReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lendReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Consumer Lending audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportConsumerLendingAuditXlsx(lendReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(lendReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of lendReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lendReport.failCount > 0 || lendReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "datacenter") {
    const ALLOWED_DC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot datacenter'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot datacenter <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let dcMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      dcMat = parsedM;
    }
    let dcCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      dcCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const dcCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (dcCol) {
      console.error(`Error: ${dcCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot datacenter' requires an .xlsx, .csv, or .tsv data center/digital infrastructure workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const dcReport = runDataCenterInfraAudit({ xlsxModel }, { materiality: dcMat, currency: dcCurrency });
    const safeMd = buildDataCenterInfraAuditMemoMarkdown(dcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (dcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Data Center audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportDataCenterInfraAuditXlsx(dcReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(dcReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of dcReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (dcReport.failCount > 0 || dcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "bdc") {
    const ALLOWED_BDC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BDC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot bdc'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot bdc <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let bdcMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      bdcMat = parsedM;
    }
    let bdcCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      bdcCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const bdcCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (bdcCol) {
      console.error(`Error: ${bdcCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot bdc' requires an .xlsx, .csv, or .tsv Private Credit / BDC workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const bdcReport = runPrivateCreditBdcAudit({ xlsxModel }, { materiality: bdcMat, currency: bdcCurrency });
    const safeMd = buildPrivateCreditBdcAuditMemoMarkdown(bdcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (bdcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Private Credit / BDC audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportPrivateCreditBdcAuditXlsx(bdcReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(bdcReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of bdcReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (bdcReport.failCount > 0 || bdcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cleanenergy") {
    const ALLOWED_CE_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CE_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot cleanenergy'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cleanenergy <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let ceMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      ceMat = parsedM;
    }
    let ceCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      ceCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const ceCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (ceCol) {
      console.error(`Error: ${ceCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot cleanenergy' requires an .xlsx, .csv, or .tsv Clean Energy / Renewables workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ceReport = runCleanEnergyAudit({ xlsxModel }, { materiality: ceMat, currency: ceCurrency });
    const safeMd = buildCleanEnergyAuditMemoMarkdown(ceReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ceReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Clean Energy audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCleanEnergyAuditXlsx(ceReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(ceReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of ceReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ceReport.failCount > 0 || ceReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "lifesci") {
    const ALLOWED_LS_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LS_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot lifesci'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot lifesci <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let lsMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      lsMat = parsedM;
    }
    let lsCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      lsCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const lsCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lsCol) {
      console.error(`Error: ${lsCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot lifesci' requires an .xlsx, .csv, or .tsv Life Sciences / CRO / CDMO workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lsReport = runLifeSciencesCroAudit({ xlsxModel }, { materiality: lsMat, currency: lsCurrency });
    const safeMd = buildLifeSciencesCroAuditMemoMarkdown(lsReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Life Sciences / CRO audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportLifeSciencesCroAuditXlsx(lsReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(lsReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of lsReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lsReport.failCount > 0 || lsReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "lessor") {
    const ALLOWED_LSR_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LSR_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot lessor'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot lessor <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let lsrMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      lsrMat = parsedM;
    }
    let lsrCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      lsrCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const lsrCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lsrCol) {
      console.error(`Error: ${lsrCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot lessor' requires an .xlsx, .csv, or .tsv Equipment Lessor workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lsrReport = runEquipmentLessorAudit({ xlsxModel }, { materiality: lsrMat, currency: lsrCurrency });
    const safeMd = buildEquipmentLessorAuditMemoMarkdown(lsrReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lsrReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Equipment Lessor audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportEquipmentLessorAuditXlsx(lsrReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(lsrReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of lsrReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lsrReport.failCount > 0 || lsrReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "packaging") {
    const ALLOWED_PKG_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PKG_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot packaging'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot packaging <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let pkgMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      pkgMat = parsedM;
    }
    let pkgCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      pkgCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const pkgCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pkgCol) {
      console.error(`Error: ${pkgCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot packaging' requires an .xlsx, .csv, or .tsv Packaging / Containers workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const pkgReport = runPackagingContainersAudit({ xlsxModel }, { materiality: pkgMat, currency: pkgCurrency });
    const safeMd = buildPackagingContainersAuditMemoMarkdown(pkgReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (pkgReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Packaging / Containers audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportPackagingContainersAuditXlsx(pkgReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(pkgReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of pkgReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pkgReport.failCount > 0 || pkgReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "homebuilder") {
    const ALLOWED_HB_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_HB_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot homebuilder'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot homebuilder <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let hbMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (
        !mRaw ||
        !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) ||
        !Number.isFinite(parsedM) ||
        parsedM < 0 ||
        parsedM > 1e12
      ) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      hbMat = parsedM;
    }
    let hbCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        const safeC = cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${safeC}").`);
        return 1;
      }
      hbCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const hbCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (hbCol) {
      console.error(`Error: ${hbCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot homebuilder' requires an .xlsx, .csv, or .tsv Homebuilders / Residential Dev workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const hbReport = runHomebuilderAudit({ xlsxModel }, { materiality: hbMat, currency: hbCurrency });
    const safeMd = buildHomebuilderAuditMemoMarkdown(hbReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (hbReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Homebuilders audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportHomebuilderAuditXlsx(hbReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(hbReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of hbReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (hbReport.failCount > 0 || hbReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "luxury") {
    const ALLOWED_LUX_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LUX_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot luxury'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot luxury <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let luxMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      luxMat = parsedM;
    }
    let luxCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      luxCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const luxCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (luxCol) {
      console.error(`Error: ${luxCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot luxury' requires an .xlsx, .csv, or .tsv Luxury / Apparel workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const luxReport = runLuxuryApparelAudit({ xlsxModel }, { materiality: luxMat, currency: luxCurrency });
    const safeMd = buildLuxuryApparelAuditMemoMarkdown(luxReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (luxReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Luxury / Apparel audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportLuxuryApparelAuditXlsx(luxReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(luxReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of luxReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (luxReport.failCount > 0 || luxReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "restaurant") {
    const ALLOWED_QSR_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_QSR_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot restaurant'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot restaurant <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let qsrMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      qsrMat = parsedM;
    }
    let qsrCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      qsrCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const qsrCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (qsrCol) {
      console.error(`Error: ${qsrCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot restaurant' requires an .xlsx, .csv, or .tsv Restaurant / QSR workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const qsrReport = runRestaurantQsrAudit({ xlsxModel }, { materiality: qsrMat, currency: qsrCurrency });
    const safeMd = buildRestaurantQsrAuditMemoMarkdown(qsrReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (qsrReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Restaurant / QSR audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportRestaurantQsrAuditXlsx(qsrReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(qsrReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of qsrReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (qsrReport.failCount > 0 || qsrReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "grocery") {
    const ALLOWED_GROC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_GROC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot grocery'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot grocery <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let grocMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      grocMat = parsedM;
    }
    let grocCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      grocCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const grocCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (grocCol) {
      console.error(`Error: ${grocCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot grocery' requires an .xlsx, .csv, or .tsv Grocery / Pharmacy / Club workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const grocReport = runGroceryPharmacyAudit({ xlsxModel }, { materiality: grocMat, currency: grocCurrency });
    const safeMd = buildGroceryPharmacyAuditMemoMarkdown(grocReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (grocReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Grocery / Pharmacy / Club audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportGroceryPharmacyAuditXlsx(grocReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(grocReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of grocReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (grocReport.failCount > 0 || grocReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "autodealer") {
    const ALLOWED_AUTO_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_AUTO_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot autodealer'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot autodealer <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let autoMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      autoMat = parsedM;
    }
    let autoCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      autoCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const autoCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (autoCol) {
      console.error(`Error: ${autoCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot autodealer' requires an .xlsx, .csv, or .tsv Auto Dealership / Aftermarket Parts workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const autoReport = runAutoDealershipAudit({ xlsxModel }, { materiality: autoMat, currency: autoCurrency });
    const safeMd = buildAutoDealershipAuditMemoMarkdown(autoReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (autoReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Auto Dealership / Aftermarket Parts audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportAutoDealershipAuditXlsx(autoReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(autoReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of autoReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (autoReport.failCount > 0 || autoReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "infoservices") {
    const ALLOWED_INFO_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_INFO_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot infoservices'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot infoservices <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let infoMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      infoMat = parsedM;
    }
    let infoCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      infoCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const infoCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (infoCol) {
      console.error(`Error: ${infoCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot infoservices' requires an .xlsx, .csv, or .tsv Information Services / Ratings workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const infoReport = runInfoServicesRatingsAudit({ xlsxModel }, { materiality: infoMat, currency: infoCurrency });
    const safeMd = buildInfoServicesRatingsAuditMemoMarkdown(infoReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (infoReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Info Services / Ratings audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportInfoServicesRatingsAuditXlsx(infoReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(infoReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of infoReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (infoReport.failCount > 0 || infoReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "exchanges") {
    const ALLOWED_EXCH_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EXCH_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot exchanges'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot exchanges <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let exchMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      exchMat = parsedM;
    }
    let exchCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      exchCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const exchCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (exchCol) {
      console.error(`Error: ${exchCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot exchanges' requires an .xlsx, .csv, or .tsv Financial Exchanges / Clearinghouse workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const exchReport = runExchangesMarketInfraAudit({ xlsxModel }, { materiality: exchMat, currency: exchCurrency });
    const safeMd = buildExchangesMarketInfraAuditMemoMarkdown(exchReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (exchReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Exchanges / Clearinghouses audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportExchangesMarketInfraAuditXlsx(exchReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(exchReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of exchReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (exchReport.failCount > 0 || exchReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "medtech") {
    const ALLOWED_MEDT_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MEDT_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot medtech'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot medtech <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let medtMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      medtMat = parsedM;
    }
    let medtCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      medtCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const medtCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (medtCol) {
      console.error(`Error: ${medtCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot medtech' requires an .xlsx, .csv, or .tsv MedTech / Medical Devices workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const medtReport = runMedtechDevicesAudit({ xlsxModel }, { materiality: medtMat, currency: medtCurrency });
    const safeMd = buildMedtechDevicesAuditMemoMarkdown(medtReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (medtReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: MedTech audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportMedtechDevicesAuditXlsx(medtReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(medtReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of medtReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (medtReport.failCount > 0 || medtReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "epc") {
    const ALLOWED_EPC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_EPC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot epc'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot epc <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let epcMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      epcMat = parsedM;
    }
    let epcCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      epcCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const epcCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (epcCol) {
      console.error(`Error: ${epcCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot epc' requires an .xlsx, .csv, or .tsv Engineering/EPC or Aggregates workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const epcReport = runEpcConstructionAggregatesAudit({ xlsxModel }, { materiality: epcMat, currency: epcCurrency });
    const safeMd = buildEpcConstructionAggregatesAuditMemoMarkdown(epcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (epcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: EPC audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportEpcConstructionAggregatesAuditXlsx(epcReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(epcReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of epcReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (epcReport.failCount > 0 || epcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "broker") {
    const ALLOWED_BRK_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BRK_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot broker'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot broker <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let brkMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      brkMat = parsedM;
    }
    let brkCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      brkCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const brkCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (brkCol) {
      console.error(`Error: ${brkCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot broker' requires an .xlsx, .csv, or .tsv Insurance Broker / MGA workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const brkReport = runInsuranceBrokersMgaAudit({ xlsxModel }, { materiality: brkMat, currency: brkCurrency });
    const safeMd = buildInsuranceBrokersMgaAuditMemoMarkdown(brkReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (brkReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Insurance Broker audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportInsuranceBrokersMgaAuditXlsx(brkReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(brkReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of brkReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (brkReport.failCount > 0 || brkReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "infra") {
    const ALLOWED_INFRA_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_INFRA_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot infra'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot infra <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let infraMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      infraMat = parsedM;
    }
    let infraCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      infraCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const infraCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (infraCol) {
      console.error(`Error: ${infraCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot infra' requires an .xlsx, .csv, or .tsv Transport Infrastructure workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const infraReport = runTransportInfraConcessionsAudit({ xlsxModel, sourceName: basename(targetPath), materiality: infraMat, currency: infraCurrency });
    const safeMd = buildTransportInfraConcessionsAuditMemoMarkdown(infraReport)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (infraReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Transport Infrastructure audit is NOT_DETECTED (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportTransportInfraConcessionsAuditXlsx(infraReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(infraReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of infraReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (infraReport.failCount > 0 || infraReport.overallStatus === "NOT_DETECTED") ? 2 : 0;
  }

  if (cmd === "mining") {
    const ALLOWED_MIN_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_MIN_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot mining'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot mining <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let minMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      minMat = parsedM;
    }
    let minCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      minCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const minCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (minCol) {
      console.error(`Error: ${minCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot mining' requires an .xlsx, .csv, or .tsv Metals/Mining/Royalty workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const minReport = runMiningMetalsRoyaltiesAudit({ xlsxModel, sourceName: basename(targetPath), materiality: minMat, currency: minCurrency });
    const safeMd = buildMiningMetalsRoyaltiesAuditMemoMarkdown(minReport)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (minReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Metals & Mining audit is NOT_DETECTED (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportMiningMetalsRoyaltiesAuditXlsx(minReport, engagement));
      }
    }
    if (typeof outMemo === "string") writeFileSync(outMemo, safeMd, "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(minReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of minReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (minReport.failCount > 0 || minReport.overallStatus === "NOT_DETECTED") ? 2 : 0;
  }

  if (cmd === "dist") {
    const ALLOWED_DIST_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DIST_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot dist'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot dist <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let distMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      distMat = parsedM;
    }
    let distCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      distCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const distCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (distCol) {
      console.error(`Error: ${distCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else {
      console.error("Error: 'crossfoot dist' requires an .xlsx, .csv, or .tsv Specialty/Wholesale Distribution workbook.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const distReport = runSpecialtyDistributionAudit({ xlsxModel, sourceName: basename(targetPath) }, { materiality: distMat, currency: distCurrency });
    const safeMd = distReport.markdownSummary
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (distReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Specialty Distribution audit is NOT_DETECTED (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSpecialtyDistributionAuditXlsx(distReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (distReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Specialty Distribution audit is NOT_DETECTED (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(distReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of distReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (distReport.failCount > 0 || distReport.overallStatus === "NOT_DETECTED") ? 2 : 0;
  }

  if (cmd === "life") {
    const ALLOWED_LIFE_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LIFE_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot life'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot life <model.xlsx|csv|tsv> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let lifeMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      lifeMat = parsedM;
    }
    let lifeCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      lifeCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const lifeCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lifeCol) {
      console.error(`Error: ${lifeCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      // RT97-22: Support .pdf life/annuity filings via extractPdfFinancials!
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot life' requires an .xlsx, .csv, .tsv, or .pdf Life Insurance/Annuity filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lifeReport = runLifeAnnuityReinsuranceAudit({ xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) }, { materiality: lifeMat, currency: lifeCurrency });
    const safeMd = lifeReport.markdownSummary
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lifeReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Life/Annuity audit is NOT_DETECTED (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportLifeAnnuityReinsuranceAuditXlsx(lifeReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (lifeReport.overallStatus === "NOT_DETECTED") {
        console.error("WARNING: Life/Annuity audit is NOT_DETECTED (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(lifeReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of lifeReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lifeReport.failCount > 0 || lifeReport.overallStatus === "NOT_DETECTED") ? 2 : 0;
  }

  if (cmd === "timber") {
    const ALLOWED_TIMBER_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_TIMBER_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot timber'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot timber <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let timberMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      timberMat = parsedM;
    }
    let timberCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      timberCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const timberCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (timberCol) {
      console.error(`Error: ${timberCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot timber' requires an .xlsx, .csv, .tsv, or .pdf Timberland/Forestry filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const timberReport = runTimberForestryLumberAudit({ xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) }, { materiality: timberMat, currency: timberCurrency });
    const safeMd = renderTimberForestryAuditMarkdown(timberReport)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (timberReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Timberland/Forestry audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportTimberForestryLumberAuditXlsx(timberReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (timberReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Timberland/Forestry audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(timberReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of timberReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (timberReport.failCount > 0 || timberReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "ofs") {
    const ALLOWED_OFS_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_OFS_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot ofs'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot ofs <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let ofsMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      ofsMat = parsedM;
    }
    let ofsCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      ofsCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const ofsCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (ofsCol) {
      console.error(`Error: ${ofsCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot ofs' requires an .xlsx, .csv, .tsv, or .pdf Oilfield Services/Drilling filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ofsReport = runOilfieldServicesDrillingAudit({ xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) }, { materiality: ofsMat, currency: ofsCurrency });
    const safeMd = renderOilfieldServicesAuditMarkdown(ofsReport)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ofsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: OFS/Drilling audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportOilfieldServicesDrillingAuditXlsx(ofsReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (ofsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: OFS/Drilling audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(ofsReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of ofsReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ofsReport.failCount > 0 || ofsReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "storage") {
    const ALLOWED_STOR_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_STOR_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot storage'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot storage <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let storMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      storMat = parsedM;
    }
    let storCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      storCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const storCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (storCol) {
      console.error(`Error: ${storCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot storage' requires an .xlsx, .csv, .tsv, or .pdf Self-Storage/Cold-Storage REIT filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const storReport = runSelfStorageColdStorageReitAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: storMat, currency: storCurrency },
    );
    const safeMd = renderSelfStorageColdStorageAuditMarkdown(storReport)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (storReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Storage REIT audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSelfStorageColdStorageAuditXlsx(storReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (storReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Storage REIT audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(storReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of storReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (storReport.failCount > 0 || storReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "homeimp") {
    const ALLOWED_HIMP_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_HIMP_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot homeimp'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot homeimp <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let himpMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsedM = Number(mRaw);
      if (!mRaw || !/^(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsedM) || parsedM < 0 || parsedM > 1e12) {
        console.error(`Error: --materiality must be a finite number in [0, 1e12] (got "${mRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      himpMat = parsedM;
    }
    let himpCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      himpCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const himpCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (himpCol) {
      console.error(`Error: ${himpCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot homeimp' requires an .xlsx, .csv, .tsv, or .pdf Home Improvement/Hardlines filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const himpReport = runHomeImprovementHardlinesAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: himpMat, currency: himpCurrency },
    );
    const safeMd = renderHomeImprovementAuditMarkdown(himpReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (himpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Home Improvement audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportHomeImprovementHardlinesAuditXlsx(himpReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (himpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Home Improvement audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(himpReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of himpReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (himpReport.failCount > 0 || himpReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "aeromro") {
    const ALLOWED_AERO_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_AERO_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot aeromro'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot aeromro <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let aeroMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      aeroMat = parsed === 0 ? 0 : parsed;
    }
    let aeroCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      aeroCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const aeroCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (aeroCol) {
      console.error(`Error: ${aeroCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot aeromro' requires an .xlsx, .csv, .tsv, or .pdf Aerospace/MRO filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const aeroReport = runAerospaceMroEnginesAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: aeroMat, currency: aeroCurrency },
    );
    const safeMd = renderAerospaceMroAuditMarkdown(aeroReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (aeroReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Aerospace MRO audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportAerospaceMroAuditXlsx(aeroReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (aeroReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Aerospace MRO audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(aeroReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of aeroReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (aeroReport.failCount > 0 || aeroReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "indgas") {
    const ALLOWED_IGAS_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_IGAS_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot indgas'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot indgas <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let igasMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      igasMat = parsed === 0 ? 0 : parsed;
    }
    let igasCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      igasCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const igasCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (igasCol) {
      console.error(`Error: ${igasCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot indgas' requires an .xlsx, .csv, .tsv, or .pdf Industrial Gases/Specialty Materials filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const igasReport = runIndustrialGasesSpecialtyMaterialsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: igasMat, currency: igasCurrency },
    );
    const safeMd = renderIndustrialGasesAuditMarkdown(igasReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (igasReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Industrial Gases audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportIndustrialGasesAuditXlsx(igasReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (igasReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Industrial Gases audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(igasReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of igasReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (igasReport.failCount > 0 || igasReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "tic") {
    const ALLOWED_TIC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_TIC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot tic'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot tic <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let ticMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      ticMat = parsed === 0 ? 0 : parsed;
    }
    let ticCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      ticCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const ticCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (ticCol) {
      console.error(`Error: ${ticCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot tic' requires an .xlsx, .csv, .tsv, or .pdf TIC / Testing & Certification filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ticReport = runTicInspectionLabsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: ticMat, currency: ticCurrency },
    );
    const safeMd = renderTicInspectionLabsAuditMarkdown(ticReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ticReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: TIC & Environmental Labs audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportTicInspectionLabsAuditXlsx(ticReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (ticReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: TIC & Environmental Labs audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(ticReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of ticReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ticReport.failCount > 0 || ticReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "bldg") {
    const ALLOWED_BLDG_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BLDG_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot bldg'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot bldg <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let bldgMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      bldgMat = parsed === 0 ? 0 : parsed;
    }
    let bldgCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      bldgCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const bldgCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (bldgCol) {
      console.error(`Error: ${bldgCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot bldg' requires an .xlsx, .csv, .tsv, or .pdf Building Systems / Elevators / HVAC filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const bldgReport = runBuildingSystemsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: bldgMat, currency: bldgCurrency },
    );
    const safeMd = renderBuildingSystemsAuditMarkdown(bldgReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (bldgReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Building Systems audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportBuildingSystemsAuditXlsx(bldgReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (bldgReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Building Systems audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(bldgReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of bldgReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (bldgReport.failCount > 0 || bldgReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "water") {
    const ALLOWED_WATER_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_WATER_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot water'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot water <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let waterMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      waterMat = parsed === 0 ? 0 : parsed;
    }
    let waterCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      waterCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const waterCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (waterCol) {
      console.error(`Error: ${waterCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot water' requires an .xlsx, .csv, .tsv, or .pdf Water Utility / Treatment filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const waterReport = runWaterUtilitiesAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: waterMat, currency: waterCurrency },
    );
    const safeMd = renderWaterUtilitiesAuditMarkdown(waterReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (waterReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Water Utilities audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportWaterUtilitiesAuditXlsx(waterReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (waterReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Water Utilities audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(waterReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of waterReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (waterReport.failCount > 0 || waterReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "space") {
    const ALLOWED_SPACE_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_SPACE_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot space'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot space <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let spaceMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      spaceMat = parsed === 0 ? 0 : parsed;
    }
    let spaceCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      spaceCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const spaceCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (spaceCol) {
      console.error(`Error: ${spaceCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot space' requires an .xlsx, .csv, .tsv, or .pdf Space / Satellite / Launch filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const spaceReport = runSpaceSatellitesAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: spaceMat, currency: spaceCurrency },
    );
    const safeMd = renderSpaceSatellitesAuditMarkdown(spaceReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (spaceReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Space & Satellites audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportSpaceSatellitesAuditXlsx(spaceReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (spaceReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Space & Satellites audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(spaceReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of spaceReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (spaceReport.failCount > 0 || spaceReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cyber") {
    const ALLOWED_CYBER_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_CYBER_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot cyber'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cyber <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let cyberMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      cyberMat = parsed === 0 ? 0 : parsed;
    }
    let cyberCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      cyberCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const cyberCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (cyberCol) {
      console.error(`Error: ${cyberCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot cyber' requires an .xlsx, .csv, .tsv, or .pdf Cybersecurity / Observability filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cyberReport = runCybersecurityObservabilityAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: cyberMat, currency: cyberCurrency },
    );
    const safeMd = renderCybersecurityObservabilityAuditMarkdown(cyberReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (cyberReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cybersecurity & Observability audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportCybersecurityObservabilityAuditXlsx(cyberReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (cyberReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cybersecurity & Observability audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(cyberReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of cyberReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cyberReport.failCount > 0 || cyberReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "hospitality") {
    const ALLOWED_HOSP_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_HOSP_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot hospitality'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot hospitality <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let hospMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      hospMat = parsed === 0 ? 0 : parsed;
    }
    let hospCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      hospCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const hospCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (hospCol) {
      console.error(`Error: ${hospCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot hospitality' requires an .xlsx, .csv, .tsv, or .pdf Hotel / Cruise / Casino Resort filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const hospReport = runHospitalityCruiseResortsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: hospMat, currency: hospCurrency },
    );
    const safeMd = renderHospitalityCruiseResortsAuditMarkdown(hospReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (hospReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Hospitality, Cruise & Resorts audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportHospitalityCruiseResortsAuditXlsx(hospReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (hospReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Hospitality, Cruise & Resorts audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(hospReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of hospReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (hospReport.failCount > 0 || hospReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "railcar") {
    const ALLOWED_RAIL_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_RAIL_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot railcar'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot railcar <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let railMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      railMat = parsed === 0 ? 0 : parsed;
    }
    let railCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      railCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const railCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (railCol) {
      console.error(`Error: ${railCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot railcar' requires an .xlsx, .csv, .tsv, or .pdf Railcar / Intermodal / Port Terminal filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const railReport = runRailcarIntermodalTerminalsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: railMat, currency: railCurrency },
    );
    const safeMd = renderRailcarIntermodalTerminalsAuditMarkdown(railReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (railReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Railcar, Intermodal & Port Terminals audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportRailcarIntermodalTerminalsAuditXlsx(railReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (railReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Railcar, Intermodal & Port Terminals audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(railReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of railReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (railReport.failCount > 0 || railReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "diagnostics") {
    const ALLOWED_DIAG_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DIAG_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot diagnostics'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot diagnostics <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let diagMat: number | undefined;
    if (flags.has("materiality")) {
      const mRaw = String(flags.get("materiality") ?? "").trim();
      const parsed = Number(mRaw);
      if (!mRaw || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(mRaw) || !Number.isFinite(parsed) || parsed < 0) {
        console.error("Error: --materiality must be a non-negative finite number.");
        return 1;
      }
      diagMat = parsed === 0 ? 0 : parsed;
    }
    let diagCurrency: string | undefined;
    if (flags.has("currency")) {
      const cRaw = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(cRaw)) {
        console.error(`Error: --currency must be a 3-letter ISO currency code (got "${cRaw.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}").`);
        return 1;
      }
      diagCurrency = cRaw;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const diagCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (diagCol) {
      console.error(`Error: ${diagCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "Spreadsheet");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot diagnostics' requires an .xlsx, .csv, .tsv, or .pdf Clinical Diagnostics / Reference Lab filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const diagReport = runClinicalDiagnosticsLabsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: diagMat, currency: diagCurrency },
    );
    const safeMd = renderClinicalDiagnosticsLabsAuditMarkdown(diagReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (diagReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Clinical Diagnostics & Reference Labs audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportClinicalDiagnosticsLabsAuditXlsx(diagReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (diagReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Clinical Diagnostics & Reference Labs audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(diagReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of diagReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (diagReport.failCount > 0 || diagReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "nuclear") {
    const ALLOWED_NUC_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_NUC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot nuclear'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot nuclear <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let nucMat: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const parsed = Number(trimmed);
      if (!trimmed || !Number.isFinite(parsed) || parsed < 0 || (parsed === 0 && /[1-9]/.test(trimmed))) {
        console.error("Error: --materiality must be a non-negative finite number (no underflow).");
        return 1;
      }
      nucMat = parsed;
    }
    let nucCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      nucCurrency = c;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    // RT112-06: Guard against overwriting input file, output path collisions & invalid UTF-8 CSV/TSV bytes!
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const nucCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (nucCol) {
      console.error(`Error: ${nucCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "XLSX");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV/TSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot nuclear' requires an .xlsx, .csv, .tsv, or .pdf Nuclear, Uranium/SWU or Grid BESS filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const nucReport = runNuclearPowerStorageAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { materiality: nucMat, currency: nucCurrency },
    );
    const safeMd = renderNuclearPowerStorageAuditMarkdown(nucReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (nucReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Nuclear, Uranium & Grid BESS audit is INCOMPLETE (0 checks); skipping empty --out-xlsx workbook write.");
      } else {
        writeFileSync(outXlsx, exportNuclearPowerStorageAuditXlsx(nucReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (nucReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Nuclear, Uranium & Grid BESS audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(nucReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of nucReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (nucReport.failCount > 0 || nucReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cross-check") {
    const ALLOWED_XP_FLAGS = new Set([
      "materiality",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_XP_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot cross-check'.`);
        return 1;
      }
    }
    if (positionals.length < 1 || positionals.length > 2) {
      console.error(
        "Usage: crossfoot cross-check <model.xlsx|csv|tsv|pdf> [companion.xlsx|pdf] [--materiality <$>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let xpMat: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const parsed = Number(trimmed);
      // RT113-15: Enforce safe-integer micro-unit bound matching crossfoot diligence!
      if (
        !trimmed ||
        !Number.isFinite(parsed) ||
        parsed < 0 ||
        (parsed === 0 && /[1-9]/.test(trimmed)) ||
        !Number.isSafeInteger(Math.round(parsed * 1_000_000))
      ) {
        console.error("Error: --materiality must be a non-negative finite number within safe precision bounds.");
        return 1;
      }
      xpMat = parsed;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, positionals);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, positionals);
    const xpCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (xpCol) {
      console.error(`Error: ${xpCol}`);
      return 1;
    }

    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    // RT113-07: Reject duplicate-kind positional inputs (2 spreadsheets or 2 PDFs) instead of silently overwriting!
    for (const fp of positionals) {
      const lower = fp.toLowerCase();
      if (lower.endsWith(".xlsx")) {
        if (xlsxModel) {
          console.error("Error: 'crossfoot cross-check' accepts at most one spreadsheet (.xlsx/.csv/.tsv) and one PDF.");
          return 1;
        }
        const b = readBoundedFile(fp, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(fp));
      } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
        if (xlsxModel) {
          console.error("Error: 'crossfoot cross-check' accepts at most one spreadsheet (.xlsx/.csv/.tsv) and one PDF.");
          return 1;
        }
        const b = readBoundedFile(fp, MAX_XLSX_BYTES, "CSV/TSV");
        let csvText: string;
        try {
          csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV input is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(csvText, basename(fp));
      } else if (lower.endsWith(".pdf")) {
        if (pdfModel) {
          console.error("Error: 'crossfoot cross-check' accepts at most one PDF document and one spreadsheet.");
          return 1;
        }
        const b = readBoundedFile(fp, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(fp) });
      } else {
        console.error(`Error: Unsupported input format for 'crossfoot cross-check': ${fp}`);
        return 1;
      }
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const dr = runExecutiveDiligenceSuite(
      { xlsxModel, pdfModel },
      { materiality: xpMat, period: engagement.engagementPeriod },
    );
    const xpReport =
      dr.crossPillarConsistency ??
      runCrossPillarConsistencyAudit(dr as unknown as Record<string, unknown>, { materiality: xpMat });
    const safeMd = renderCrossPillarConsistencyMarkdown(xpReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (xpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cross-Pillar Consistency audit is INCOMPLETE (<2 overlapping pillars); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportCrossPillarConsistencyXlsx(xpReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (xpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Cross-Pillar Consistency audit is INCOMPLETE (<2 overlapping pillars); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(xpReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of xpReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (xpReport.failCount > 0 || xpReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "qoe") {
    const ALLOWED_QOE_FLAGS = new Set([
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_QOE_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot qoe'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot qoe <model.xlsx|csv|tsv|pdf> [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let qoeCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      qoeCurrency = c;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const qoeCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (qoeCol) {
      console.error(`Error: ${qoeCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "XLSX");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV/TSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot qoe' requires an .xlsx, .csv, .tsv, or .pdf financial statement filing.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const qoeReport = runQoeForensicsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { currency: qoeCurrency },
    );
    const safeMd = renderQoeForensicsMarkdown(qoeReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (qoeReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: QoE Forensics audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportQoeForensicsAuditXlsx(qoeReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (qoeReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: QoE Forensics audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(qoeReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of qoeReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (qoeReport.failCount > 0 || qoeReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "liquidity") {
    const ALLOWED_LIQ_FLAGS = new Set([
      "min-cash",
      "min-liquidity",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LIQ_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot liquidity'.`);
        return 1;
      }
    }
    const targetPath = positionals[0];
    if (!targetPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot liquidity <model.xlsx|csv|tsv|pdf> [--min-cash <$>] [--min-liquidity <$>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const parseNonNegFlag = (name: string): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = flags.get(name);
      const n = typeof raw === "string" && raw.trim() ? Number(raw.trim()) : Number.NaN;
      if (!Number.isFinite(n) || n < 0) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --${name} must be a non-negative finite number (got "${safeRaw}").`);
        return "ERR";
      }
      return n;
    };
    const minCashCov = parseNonNegFlag("min-cash");
    if (minCashCov === "ERR") return 1;
    const minLiqCov = parseNonNegFlag("min-liquidity");
    if (minLiqCov === "ERR") return 1;
    const liqMat = parseNonNegFlag("materiality");
    if (liqMat === "ERR") return 1;

    let liqCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      liqCurrency = c;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [targetPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [targetPath]);
    const liqCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (liqCol) {
      console.error(`Error: ${liqCol}`);
      return 1;
    }

    const lower = targetPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (lower.endsWith(".xlsx")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "XLSX");
      xlsxModel = await parseXlsxBytes(b, basename(targetPath));
    } else if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
      const b = readBoundedFile(targetPath, MAX_XLSX_BYTES, "CSV/TSV");
      let csvText: string;
      try {
        csvText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV input is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(csvText, basename(targetPath));
    } else if (lower.endsWith(".pdf")) {
      const b = readBoundedFile(targetPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(targetPath) });
    } else {
      console.error("Error: 'crossfoot liquidity' requires an .xlsx, .csv, .tsv, or .pdf 13-week cash flow schedule.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const liqReport = runLiquidityRunwayAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(targetPath) },
      { currency: liqCurrency, materiality: liqMat, minCashCovenant: minCashCov, minLiquidityCovenant: minLiqCov },
    );
    const safeMd = renderLiquidityRunwayMarkdown(liqReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (liqReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: 13-Week Liquidity audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportLiquidityRunwayAuditXlsx(liqReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (liqReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: 13-Week Liquidity audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(liqReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of liqReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (liqReport.failCount > 0 || liqReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "factcheck") {
    const ALLOWED_NFC_FLAGS = new Set([
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_NFC_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot factcheck'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    const deckPath = positionals[1];
    if (!modelPath || !deckPath || positionals.length > 2) {
      console.error(
        "Usage: crossfoot factcheck <model.xlsx|csv|tsv> <deck.txt|md|pdf> [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let nfcCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a 3-letter ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      nfcCurrency = c;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath, deckPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath, deckPath]);
    const nfcCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (nfcCol) {
      console.error(`Error: ${nfcCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>>;
    if (mLow.endsWith(".xlsx")) {
      const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
      xlsxModel = await parseXlsxBytes(b, basename(modelPath));
    } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
      const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
      let txt: string;
      try {
        txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV model is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
    } else {
      console.error("Error: first argument to 'crossfoot factcheck' must be an .xlsx, .csv, or .tsv model.");
      return 1;
    }

    const dLow = deckPath.toLowerCase();
    let narrativeText: string | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (dLow.endsWith(".pdf")) {
      const b = readBoundedFile(deckPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(deckPath) });
    } else if (dLow.endsWith(".txt") || dLow.endsWith(".md") || dLow.endsWith(".markdown")) {
      const b = readBoundedFile(deckPath, MAX_XLSX_BYTES, "Narrative");
      try {
        narrativeText = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: narrative document is not valid UTF-8.");
        return 1;
      }
    } else {
      console.error("Error: second argument to 'crossfoot factcheck' must be a .txt, .md, or .pdf board deck / earnings release.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const nfcReport = runNarrativeFactCheck(
      {
        xlsxModel,
        pdfDoc: pdfModel,
        narrativeText,
        sourceName: basename(modelPath),
        narrativeSourceName: basename(deckPath),
      },
      { currency: nfcCurrency },
    );
    const safeMd = renderNarrativeFactCheckMarkdown(nfcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (nfcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Narrative Fact-Check is INCOMPLETE (0 claims); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportNarrativeFactCheckXlsx(nfcReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (nfcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Narrative Fact-Check is INCOMPLETE (0 claims); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(JSON.stringify(nfcReport, null, 2).replace(/[\x7f-\x9f]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`));
    } else {
      for (const w of nfcReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (nfcReport.failCount > 0 || nfcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "lbo") {
    const ALLOWED_LBO_FLAGS = new Set([
      "hold-years",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_LBO_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot lbo'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot lbo <model.xlsx|csv|tsv|pdf> [--hold-years <N>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let lboCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      lboCurrency = c;
    }
    let lboHoldYears: number | undefined;
    if (flags.has("hold-years")) {
      const raw = flags.get("hold-years");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const n = trimmed !== "" ? Number(trimmed) : Number.NaN;
      if (!Number.isFinite(n) || n < 0.1 || n > 50) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --hold-years must be a number in [0.1, 50] (got "${safeRaw}").`);
        return 1;
      }
      lboHoldYears = n;
    }
    let lboMateriality: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const n = trimmed !== "" ? Number(trimmed) : Number.NaN;
      if (!Number.isFinite(n) || n < 0) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --materiality must be a non-negative number (got "${safeRaw}").`);
        return 1;
      }
      lboMateriality = n;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath]);
    const lboCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (lboCol) {
      console.error(`Error: ${lboCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    if (mLow.endsWith(".xlsx")) {
      const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
      xlsxModel = await parseXlsxBytes(b, basename(modelPath));
    } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
      const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
      let txt: string;
      try {
        txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
      } catch {
        console.error("Error: CSV/TSV model is not valid UTF-8.");
        return 1;
      }
      xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
    } else if (mLow.endsWith(".pdf")) {
      const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
      pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
    } else {
      console.error("Error: input to 'crossfoot lbo' must be an .xlsx, .csv, .tsv, or .pdf LBO model.");
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const lboReport = runLboReturnsAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      { currency: lboCurrency, materiality: lboMateriality, holdYears: lboHoldYears },
    );
    const safeMd = renderLboReturnsMarkdown(lboReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (lboReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: LBO Returns Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportLboReturnsAuditXlsx(lboReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (lboReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: LBO Returns Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(lboReport, null, 2).replace(/[\x7f-\x9f\u2028\u2029]/g, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`),
      );
    } else {
      for (const w of lboReport.warnings) console.error(`WARNING: ${w.replace(/[\x00-\x1f\x7f-\x9f]/g, "?")}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (lboReport.failCount > 0 || lboReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "comps") {
    const ALLOWED_COMPS_FLAGS = new Set([
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_COMPS_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot comps'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot comps <model.xlsx|csv|tsv|pdf> [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    let compsCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${safeRaw}").`);
        return 1;
      }
      compsCurrency = c;
    }
    let compsMateriality: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const n = trimmed !== "" ? Number(trimmed) : Number.NaN;
      if (!Number.isFinite(n) || n < 0) {
        const safeRaw = String(raw ?? "").replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Error: --materiality must be a non-negative number (got "${safeRaw}").`);
        return 1;
      }
      compsMateriality = n;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath]);
    const compsCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (compsCol) {
      console.error(`Error: ${compsCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot comps' must be an .xlsx, .csv, .tsv, or .pdf Comps / Valuation workbook.");
        return 1;
      }
    } catch (err) {
      const msg = (err instanceof Error ? err.message : String(err)).replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
      console.error(`Error reading '${modelPath}': ${msg}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const compsReport = runCompsFootballFieldAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      { currency: compsCurrency, materiality: compsMateriality },
    );
    const safeMd = renderCompsFootballFieldMarkdown(compsReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (compsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Comps & Football-Field Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportCompsFootballFieldAuditXlsx(compsReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (compsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Comps & Football-Field Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(compsReport, null, 2).replace(
          /[\x7f-\x9f\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of compsReport.warnings) {
        const cleanW = w
          .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)/g, "")
          .replace(/[\x00-\x1f\x7f-\x9f\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
        console.error(`WARNING: ${cleanW}`);
      }
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (compsReport.failCount > 0 || compsReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "waterfall") {
    const ALLOWED_WF_FLAGS = new Set([
      "exit-proceeds",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_WF_FLAGS.has(fk)) {
        const safeFk = fk.replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
        console.error(`Unsupported flag '--${safeFk}' for 'crossfoot waterfall'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot waterfall <model.xlsx|csv|tsv|pdf> [--exit-proceeds <$>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    let wfCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      wfCurrency = c;
    }
    let wfExitProceeds: number | undefined;
    if (flags.has("exit-proceeds")) {
      const raw = flags.get("exit-proceeds");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      // RT119-23: Accept plain numeric dollars as well as "$100M", "100M", "1.5B", "100,000,000"
      const parseCliMoney = (txt: string): number => {
        if (!txt) return Number.NaN;
        let s = txt.replace(/^(?:US\$|C\$|A\$|S\$|HK\$|CHF|EUR|GBP|JPY|INR|KRW|CAD|AUD|SGD|USD|[$€£¥₹₩])\s*/i, "").trim();
        let mult = 1;
        const m = s.match(/^([+-]?[0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\s*$/i);
        if (m) {
          s = m[1]!.trim();
          const u = m[2]!.toLowerCase();
          if (u === "b" || u === "bn") mult = 1e9;
          else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
          else if (u === "k") mult = 1e3;
        }
        s = s.replace(/,/g, "").replace(/\s+/g, "");
        if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return Number.NaN;
        return Number(s) * mult;
      };
      const n = parseCliMoney(trimmed);
      if (!Number.isFinite(n) || n < 0) {
        console.error(`Error: --exit-proceeds must be a non-negative dollar amount (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      wfExitProceeds = n;
    }
    let wfMateriality: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const trimmed = typeof raw === "string" ? raw.trim() : "";
      const n = trimmed !== "" ? Number(trimmed) : Number.NaN;
      if (!Number.isFinite(n) || n < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      wfMateriality = n;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath]);
    const wfCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (wfCol) {
      console.error(`Error: ${wfCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot waterfall' must be an .xlsx, .csv, .tsv, or .pdf Waterfall workbook.");
        return 1;
      }
    } catch (err) {
      const msg = (err instanceof Error ? err.message : String(err)).replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
      console.error(`Error reading '${modelPath}': ${msg}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const wfReport = runWaterfallExitAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      { currency: wfCurrency, materiality: wfMateriality, exitProceeds: wfExitProceeds },
    );
    const safeMd = renderWaterfallExitMarkdown(wfReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (wfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Exit Waterfall Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        writeFileSync(outXlsx, exportWaterfallExitAuditXlsx(wfReport, engagement));
      }
    }
    if (typeof outMemo === "string") {
      if (wfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Exit Waterfall Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        writeFileSync(outMemo, safeMd, "utf-8");
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(wfReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of wfReport.warnings) {
        const cleanW = w
          .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
          .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
        console.error(`WARNING: ${cleanW}`);
      }
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (wfReport.failCount > 0 || wfReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  // v13.0.0 (LANDMARK 1,430 CANONICAL FNS!!): Institutional Sum-of-the-Parts (SOTP) Valuation & HoldCo Discount Audit CLI!
  if (cmd === "sotp") {
    const ALLOWED_SOTP_FLAGS = new Set([
      "share-price",
      "shares",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_SOTP_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot sotp'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot sotp <model.xlsx|csv|tsv|pdf> [--share-price <$>] [--shares <N>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }
    const parseCliNum = (txt: string, allowMult: boolean): number => {
      if (!txt) return Number.NaN;
      let s = txt.replace(/^(?:US\$|C\$|A\$|S\$|HK\$|CHF|EUR|GBP|JPY|INR|KRW|CAD|AUD|SGD|USD|[$€£¥₹₩])\s*/i, "").trim();
      let mult = 1;
      if (allowMult) {
        const m = s.match(/^([+-]?[0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\s*$/i);
        if (m) {
          s = m[1]!.trim();
          const u = m[2]!.toLowerCase();
          if (u === "b" || u === "bn") mult = 1e9;
          else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
          else if (u === "k") mult = 1e3;
        }
      }
      s = s.replace(/,/g, "").replace(/\s+/g, "");
      if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return Number.NaN;
      return Number(s) * mult;
    };

    let sotpCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      sotpCurrency = c;
    }
    let sotpSharePrice: number | undefined;
    if (flags.has("share-price")) {
      const raw = flags.get("share-price");
      const n = parseCliNum(typeof raw === "string" ? raw.trim() : "", false);
      if (!Number.isFinite(n) || n <= 0) {
        console.error(`Error: --share-price must be a positive share price (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      sotpSharePrice = n;
    }
    let sotpShares: number | undefined;
    if (flags.has("shares")) {
      const raw = flags.get("shares");
      const n = parseCliNum(typeof raw === "string" ? raw.trim() : "", true);
      if (!Number.isFinite(n) || n <= 0) {
        console.error(`Error: --shares must be a positive share count (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      sotpShares = n;
    }
    let sotpMateriality: number | undefined;
    if (flags.has("materiality")) {
      const raw = flags.get("materiality");
      const n = parseCliNum(typeof raw === "string" ? raw.trim() : "", true);
      if (!Number.isFinite(n) || n < 0) {
        console.error(`Error: --materiality must be a non-negative dollar amount (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      sotpMateriality = n;
    }
    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath]);
    const sotpCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (sotpCol) {
      console.error(`Error: ${sotpCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot sotp' must be an .xlsx, .csv, .tsv, or .pdf SOTP valuation workbook.");
        return 1;
      }
    } catch (err) {
      const msg = cleanErrVal(err instanceof Error ? err.message : String(err));
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${msg}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const sotpReport = runSotpValuationAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      { currency: sotpCurrency, materiality: sotpMateriality, currentSharePrice: sotpSharePrice, fullyDilutedShares: sotpShares },
    );
    const safeMd = renderSotpValuationMarkdown(sotpReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (sotpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: SOTP Valuation Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportSotpValuationAuditXlsx(sotpReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (typeof outMemo === "string") {
      if (sotpReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: SOTP Valuation Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(sotpReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of sotpReport.warnings) {
        const cleanW = cleanErrVal(w);
        console.error(`WARNING: ${cleanW}`);
      }
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (sotpReport.failCount > 0 || sotpReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  // v13.1.0 (1,440 CANONICAL FNS!!): Institutional Credit Rating, Debt Capacity, Covenant Headroom & Maturity Wall Stress CLI!
  if (cmd === "credit") {
    const ALLOWED_CREDIT_FLAGS = new Set([
      "max-leverage",
      "min-coverage",
      "ebitda-shock",
      "rate-shock",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_CREDIT_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot credit'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot credit <model.xlsx|csv|tsv|pdf> [--max-leverage <x>] [--min-coverage <x>] [--ebitda-shock <pct>] [--rate-shock <bps>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let creditCurrency: string | undefined;
    if (flags.has("currency")) {
      const raw = flags.get("currency");
      const c = typeof raw === "string" ? raw.trim().toUpperCase() : "";
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(raw)}").`);
        return 1;
      }
      creditCurrency = c;
    }
    // RT121-31: Enforce per-flag allowed unit suffix (multiples only strip x/×, shock % only strips %, bps/materiality strip nothing!)
    const parsePosOpt = (flagName: string, minVal: number, maxVal: number, suffixRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(flagName)) return undefined;
      const raw = flags.get(flagName);
      const t0 = typeof raw === "string" ? raw.trim() : "";
      const t = suffixRe ? t0.replace(suffixRe, "").trim() : t0;
      const n = t !== "" ? Number(t) : Number.NaN;
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${flagName} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };
    const maxLevOpt = parsePosOpt("max-leverage", 0.1, 50, /[x×]$/i);
    if (maxLevOpt === "ERR") return 1;
    const minCovOpt = parsePosOpt("min-coverage", 0.1, 50, /[x×]$/i);
    if (minCovOpt === "ERR") return 1;
    const ebitdaShockOpt = parsePosOpt("ebitda-shock", 0, 90, /%$/);
    if (ebitdaShockOpt === "ERR") return 1;
    const rateShockOpt = parsePosOpt("rate-shock", 0, 2000, /\s*bps$/i);
    if (rateShockOpt === "ERR") return 1;
    const matOpt = parsePosOpt("materiality", 0, 1e15);
    if (matOpt === "ERR") return 1;

    const outXlsx = flags.get("out-xlsx");
    if (outXlsx === true || (typeof outXlsx === "string" && !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a non-empty file path.");
      return 1;
    }
    const outMemo = flags.get("out-memo");
    if (outMemo === true || (typeof outMemo === "string" && !outMemo.trim())) {
      console.error("Error: --out-memo requires a non-empty file path.");
      return 1;
    }
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (flags.get(sf) === true || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty string value.`);
        return 1;
      }
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [modelPath]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [modelPath]);
    const crdCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (crdCol) {
      console.error(`Error: ${crdCol}`);
      return 1;
    }

    const mLow = modelPath.toLowerCase();
    let xlsxModel: Awaited<ReturnType<typeof parseXlsxBytes>> | undefined;
    let pdfModel: Awaited<ReturnType<typeof extractPdfFinancials>> | undefined;
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot credit' must be an .xlsx, .csv, .tsv, or .pdf credit memo workbook.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const crdReport = runCreditRatingCapacityAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: creditCurrency,
        materiality: matOpt,
        maxLeverageCovenant: maxLevOpt,
        minCoverageCovenant: minCovOpt,
        ebitdaShockPct: ebitdaShockOpt,
        rateShockBps: rateShockOpt,
      },
    );
    const safeMd = renderCreditRatingCapacityMarkdown(crdReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (crdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Credit Rating & Debt Capacity Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCreditRatingCapacityAuditXlsx(crdReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (typeof outMemo === "string") {
      if (crdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Credit Rating & Debt Capacity Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(crdReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of crdReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (crdReport.failCount > 0 || crdReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "nwc") {
    const ALLOWED_NWC_FLAGS = new Set([
      "peg",
      "collar",
      "days-basis",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_NWC_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot nwc'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot nwc <model.xlsx|csv|tsv|pdf> [--peg <$>] [--collar <$>] [--days-basis <360|365>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let nwcCurrency: string | undefined;
    if (flags.has("currency")) {
      const c = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(String(flags.get("currency") ?? ""))}").`);
        return 1;
      }
      nwcCurrency = c;
    }

    const parseMoneyFlag = (name: string, allowNeg: boolean): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      if (!raw) {
        console.error(`Error: --${name} must be a finite numeric amount (got "").`);
        return "ERR";
      }
      // RT122-22: Strict decimal validation (reject "$", "$M", "M", hex "0x10", "1,,,2"; support € / £ / ¥ / MM / BN)
      let s = raw.replace(/^(?:US\$|C\$|A\$|[$€£¥₹₩])\s*/i, "").trim();
      let mult = 1;
      const suf = s.match(/(BN|MM|[BMK])$/i);
      if (suf) {
        const u = suf[1]!.toUpperCase();
        s = s.slice(0, s.length - suf[1]!.length).trim();
        mult = u === "B" || u === "BN" ? 1e9 : u === "M" || u === "MM" ? 1e6 : 1e3;
      }
      if (!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a ${allowNeg ? "finite" : "non-negative"} decimal amount (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s.replace(/,/g, "")) * mult;
      if (!Number.isFinite(n) || (!allowNeg && n < 0)) {
        console.error(`Error: --${name} must be a ${allowNeg ? "finite" : "non-negative"} amount (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const pegOpt = parseMoneyFlag("peg", true);
    if (pegOpt === "ERR") return 1;
    const collarOpt = parseMoneyFlag("collar", false);
    if (collarOpt === "ERR") return 1;

    let daysBasisOpt: number | undefined;
    if (flags.has("days-basis")) {
      const rawDb = String(flags.get("days-basis") ?? "").trim();
      if (!/^(?:360|365)$/.test(rawDb)) {
        console.error(`Error: --days-basis must be 360 or 365 (got "${cleanErrVal(rawDb)}").`);
        return 1;
      }
      daysBasisOpt = Number(rawDb);
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      const mVal = Number(rawM);
      if (!rawM || !Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (typeof outXlsx === "string" && (!outXlsx.trim() || !outXlsx.trim().toLowerCase().endsWith(".xlsx"))) {
      console.error(`Error: --out-xlsx must end with .xlsx (got "${cleanErrVal(outXlsx)}").`);
      return 1;
    }
    if (typeof outMemo === "string" && (!outMemo.trim() || !/\.(?:md|markdown|txt)$/i.test(outMemo.trim()))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt (got "${cleanErrVal(outMemo)}").`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runNwcPegTrueUpAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runNwcPegTrueUpAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot nwc' must be an .xlsx, .csv, .tsv, or .pdf NWC Peg workbook.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const nwcReport = runNwcPegTrueUpAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: nwcCurrency,
        materiality: matOpt,
        targetPeg: pegOpt,
        collar: collarOpt,
        daysBasis: daysBasisOpt,
      },
    );
    const safeMd = renderNwcPegTrueUpMarkdown(nwcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (nwcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: NWC Peg & Closing True-Up Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportNwcPegTrueUpAuditXlsx(nwcReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (typeof outMemo === "string") {
      if (nwcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: NWC Peg & Closing True-Up Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(nwcReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of nwcReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (nwcReport.failCount > 0 || nwcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "ipo") {
    const ALLOWED_IPO_FLAGS = new Set([
      "offer-price",
      "spread",
      "greenshoe-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_IPO_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot ipo'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot ipo <model.xlsx|csv|tsv|pdf> [--offer-price <$>] [--spread <pct>] [--greenshoe-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let ipoCurrency: string | undefined;
    if (flags.has("currency")) {
      const c = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(String(flags.get("currency") ?? ""))}").`);
        return 1;
      }
      ipoCurrency = c;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const offerPriceOpt = parseDecOpt("offer-price", 0.01, 1e6, /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|[$€£¥₹₩])\s*/i);
    if (offerPriceOpt === "ERR") return 1;
    const spreadOpt = parseDecOpt("spread", 0, 25, /%$/);
    if (spreadOpt === "ERR") return 1;
    const shoePctOpt = parseDecOpt("greenshoe-pct", 0, 30, /%$/);
    if (shoePctOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (typeof outXlsx === "string" && (!outXlsx.trim() || !outXlsx.trim().toLowerCase().endsWith(".xlsx"))) {
      console.error(`Error: --out-xlsx must end with .xlsx (got "${cleanErrVal(outXlsx)}").`);
      return 1;
    }
    if (typeof outMemo === "string" && (!outMemo.trim() || !/\.(?:md|markdown|txt)$/i.test(outMemo.trim()))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt (got "${cleanErrVal(outMemo)}").`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runIpoEcmAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runIpoEcmAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot ipo' must be an .xlsx, .csv, .tsv, or .pdf IPO / S-1 workbook.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ipoReport = runIpoEcmAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: ipoCurrency,
        materiality: matOpt,
        offerPrice: offerPriceOpt,
        grossSpreadPct: spreadOpt,
        maxGreenshoePct: shoePctOpt,
      },
    );
    const safeMd = renderIpoEcmMarkdown(ipoReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (ipoReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: IPO & ECM Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportIpoEcmAuditXlsx(ipoReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (typeof outMemo === "string") {
      if (ipoReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: IPO & ECM Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(ipoReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of ipoReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ipoReport.failCount > 0 || ipoReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "capalloc") {
    const ALLOWED_CAPALLOC_FLAGS = new Set([
      "share-price",
      "funding-rate",
      "tax-rate",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_CAPALLOC_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot capalloc'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot capalloc <model.xlsx|csv|tsv|pdf> [--share-price <$>] [--funding-rate <pct>] [--tax-rate <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let capCurrency: string | undefined;
    if (flags.has("currency")) {
      const c = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(String(flags.get("currency") ?? ""))}").`);
        return 1;
      }
      capCurrency = c;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const sharePriceOpt = parseDecOpt("share-price", 0.01, 1e9, /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i);
    if (sharePriceOpt === "ERR") return 1;
    const fundingRateOpt = parseDecOpt("funding-rate", 0, 50, /%$/);
    if (fundingRateOpt === "ERR") return 1;
    const taxRateOpt = parseDecOpt("tax-rate", 0, 60, /%$/);
    if (taxRateOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCapitalAllocationAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCapitalAllocationAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot capalloc' must be an .xlsx, .csv, .tsv, or .pdf Capital Allocation workbook.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const capReport = runCapitalAllocationAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: capCurrency,
        materiality: matOpt,
        sharePrice: sharePriceOpt,
        fundingRatePct: fundingRateOpt,
        taxRatePct: taxRateOpt,
      },
    );
    const safeMd = renderCapitalAllocationMarkdown(capReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (typeof outXlsx === "string") {
      if (capReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Capital Allocation Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCapitalAllocationAuditXlsx(capReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (typeof outMemo === "string") {
      if (capReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Capital Allocation Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(capReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of capReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (capReport.failCount > 0 || capReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "rx") {
    const ALLOWED_RX_FLAGS = new Set([
      "reorg-ev",
      "exit-multiple",
      "max-exit-leverage",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_RX_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot rx'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot rx <model.xlsx|csv|tsv|pdf> [--reorg-ev <$>] [--exit-multiple <x>] [--max-exit-leverage <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let rxCurrency: string | undefined;
    if (flags.has("currency")) {
      const c = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(String(flags.get("currency") ?? ""))}").`);
        return 1;
      }
      rxCurrency = c;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const parseRxMoneyOpt = (name: string, minVal: number, maxVal: number): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      let s = raw
        .replace(/^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i, "")
        .replace(/,/g, "")
        .trim();
      let mult = 1;
      const sm = s.match(/(BN|MM|MN|[BMK])$/i);
      if (sm) {
        const suf = sm[1]!.toUpperCase();
        s = s.slice(0, s.length - suf.length).trim();
        if (suf === "B" || suf === "BN") mult = 1e9;
        else if (suf === "M" || suf === "MM" || suf === "MN") mult = 1e6;
        else if (suf === "K") mult = 1e3;
      }
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s) * mult;
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const reorgEvOpt = parseRxMoneyOpt("reorg-ev", 0, 1e14);
    if (reorgEvOpt === "ERR") return 1;
    const exitMultOpt = parseDecOpt("exit-multiple", 0.5, 50, /[x×]$/i);
    if (exitMultOpt === "ERR") return 1;
    const maxLevOpt = parseDecOpt("max-exit-leverage", 0.5, 25, /[x×]$/i);
    if (maxLevOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runRestructuringRecoveryAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runRestructuringRecoveryAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot rx' must be an .xlsx, .csv, .tsv, or .pdf Restructuring / Chapter 11 Recovery workbook.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const rxReport = runRestructuringRecoveryAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: rxCurrency,
        materiality: matOpt,
        reorgEv: reorgEvOpt,
        exitMultiple: exitMultOpt,
        maxExitLeverageX: maxLevOpt,
      },
    );
    const safeMd = renderRestructuringRecoveryMarkdown(rxReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (outXlsx) {
      if (rxReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Restructuring & Recovery Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportRestructuringRecoveryAuditXlsx(rxReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (rxReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Restructuring & Recovery Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(rxReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of rxReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (rxReport.failCount > 0 || rxReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "projfin") {
    const ALLOWED_PF_FLAGS = new Set([
      "lockup-dscr",
      "default-dscr",
      "discount-rate",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "")
        .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
        .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    for (const k of flags.keys()) {
      if (!ALLOWED_PF_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot projfin'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot projfin <model.xlsx|csv|tsv|pdf> [--lockup-dscr <x>] [--default-dscr <x>] [--discount-rate <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    let pfCurrency: string | undefined;
    if (flags.has("currency")) {
      const c = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!/^[A-Z]{3}$/.test(c) || !KNOWN_FX_CURRENCIES.has(c)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(String(flags.get("currency") ?? ""))}").`);
        return 1;
      }
      pfCurrency = c;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const lockupOpt = parseDecOpt("lockup-dscr", 0.5, 10, /[x×]$/i);
    if (lockupOpt === "ERR") return 1;
    const defaultOpt = parseDecOpt("default-dscr", 0.5, 10, /[x×]$/i);
    if (defaultOpt === "ERR") return 1;
    const effLockup = lockupOpt ?? 1.15;
    const effDefault = defaultOpt ?? 1.05;
    if (effLockup < effDefault) {
      console.error(`Error: --lockup-dscr (${effLockup}x) must be >= --default-dscr (${effDefault}x).`);
      return 1;
    }
    const discRateOpt = parseDecOpt("discount-rate", 0, 40, /%$/);
    if (discRateOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runProjectFinanceAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runProjectFinanceAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot projfin' must be an .xlsx, .csv, .tsv, or .pdf Project Finance model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const pfReport = runProjectFinanceAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: pfCurrency,
        materiality: matOpt,
        lockupDscrX: lockupOpt,
        defaultDscrX: defaultOpt,
        discountRatePct: discRateOpt,
      },
    );
    const safeMd = renderProjectFinanceMarkdown(pfReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (outXlsx) {
      if (pfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Project Finance Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportProjectFinanceAuditXlsx(pfReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (pfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Project Finance Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(pfReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of pfReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pfReport.failCount > 0 || pfReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "divrecap") {
    const ALLOWED_DR_FLAGS = new Set([
      "max-leverage",
      "min-cash-cov",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    // RT130-19: Strip BiDi/zero-width Trojan-Source chars from stderr messages AND accept optional + / scientific notation!
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_DR_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot divrecap'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot divrecap <model.xlsx|csv|tsv|pdf> [--max-leverage <x>] [--min-cash-cov <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_DR_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "RMB", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let drCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_DR_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      drCurrency = rawC;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxLevOpt = parseDecOpt("max-leverage", 1, 20, /[x×]$/i);
    if (maxLevOpt === "ERR") return 1;
    const minCovOpt = parseDecOpt("min-cash-cov", 0.5, 20, /[x×]$/i);
    if (minCovOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runDividendRecapAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runDividendRecapAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot divrecap' must be an .xlsx, .csv, .tsv, or .pdf Dividend Recap model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const drReport = runDividendRecapAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: drCurrency,
        materiality: matOpt,
        maxLeverageX: maxLevOpt,
        minCashCoverageX: minCovOpt,
      },
    );
    const safeMd = renderDividendRecapMarkdown(drReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (outXlsx) {
      if (drReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Dividend Recap Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportDividendRecapAuditXlsx(drReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (drReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Dividend Recap Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(drReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of drReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (drReport.failCount > 0 || drReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "spinoff") {
    const ALLOWED_SO_FLAGS = new Set([
      "max-dissynergy-pct",
      "max-spinco-leverage",
      "taxable",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    // RT130-19: Strip BiDi/zero-width Trojan-Source chars from stderr messages AND accept optional + / scientific notation!
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_SO_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot spinoff'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot spinoff <model.xlsx|csv|tsv|pdf> [--max-dissynergy-pct <pct>] [--max-spinco-leverage <x>] [--taxable] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_SO_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "RMB", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let soCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_SO_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      soCurrency = rawC;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxDisSynOpt = parseDecOpt("max-dissynergy-pct", 0, 50, /%$/);
    if (maxDisSynOpt === "ERR") return 1;
    const maxSpinLevOpt = parseDecOpt("max-spinco-leverage", 0.5, 20, /[x×]$/i);
    if (maxSpinLevOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0) {
        console.error(`Error: --materiality must be a non-negative number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runSpinoffCarveoutAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runSpinoffCarveoutAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot spinoff' must be an .xlsx, .csv, .tsv, or .pdf Spin-Off model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const soReport = runSpinoffCarveoutAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: soCurrency,
        materiality: matOpt,
        maxDisSynergyPct: maxDisSynOpt,
        maxSpincoLeverageX: maxSpinLevOpt,
        taxFreeSection355: !Boolean(flags.get("taxable")),
      },
    );
    const safeMd = renderSpinoffCarveoutMarkdown(soReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    if (outXlsx) {
      if (soReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Spin-Off Carve-Out Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportSpinoffCarveoutAuditXlsx(soReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (soReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Spin-Off Carve-Out Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(soReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of soReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (soReport.failCount > 0 || soReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "unitranche") {
    const ALLOWED_DL_FLAGS = new Set([
      "max-fo-leverage",
      "max-total-leverage",
      "min-fccr",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    // RT130-19: Strip BiDi/zero-width Trojan-Source chars from stderr messages AND accept optional + / scientific notation!
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_DL_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot unitranche'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot unitranche <model.xlsx|csv|tsv|pdf> [--max-fo-leverage <x>] [--max-total-leverage <x>] [--min-fccr <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_DL_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "RMB", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let dlCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_DL_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      dlCurrency = rawC;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, stripRe?: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = stripRe ? raw.replace(stripRe, "").trim() : raw;
      if (!/^\d+(?:\.\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxFoLevOpt = parseDecOpt("max-fo-leverage", 0.25, 15, /[x×]$/i);
    if (maxFoLevOpt === "ERR") return 1;
    const maxTotLevOpt = parseDecOpt("max-total-leverage", 0.5, 25, /[x×]$/i);
    if (maxTotLevOpt === "ERR") return 1;
    // RT129-21: Compare against effective defaults (2.5x / 6.0x) so single-flag inversions also fail fast!
    const effFoMax = maxFoLevOpt ?? 2.5;
    const effTotMax = maxTotLevOpt ?? 6.0;
    if (effFoMax > effTotMax) {
      console.error(`Error: effective --max-fo-leverage (${effFoMax}) cannot exceed effective --max-total-leverage (${effTotMax}).`);
      return 1;
    }
    const minFccrOpt = parseDecOpt("min-fccr", 0.25, 10, /[x×]$/i);
    if (minFccrOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\d+(?:\.\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative decimal number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runDirectLendingUnitrancheAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runDirectLendingUnitrancheAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot unitranche' must be an .xlsx, .csv, .tsv, or .pdf Direct Lending Unitranche model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const dlReport = runDirectLendingUnitrancheAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: dlCurrency,
        materiality: matOpt,
        maxFirstOutLeverageX: maxFoLevOpt,
        maxTotalLeverageX: maxTotLevOpt,
        minFccrX: minFccrOpt,
      },
    );
    const safeMd = renderDirectLendingMarkdown(dlReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (dlReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Direct Lending Unitranche Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportDirectLendingAuditXlsx(dlReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (dlReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Direct Lending Unitranche Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(dlReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of dlReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (dlReport.failCount > 0 || dlReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "convarb") {
    const ALLOWED_CB_FLAGS = new Set([
      "max-conv-premium",
      "max-implied-vol",
      "min-carry-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    // RT130-19: Strip BiDi/zero-width Trojan-Source chars from stderr messages AND accept optional + / scientific notation!
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CB_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot convarb'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot convarb <model.xlsx|csv|tsv|pdf> [--max-conv-premium <pct>] [--max-implied-vol <pct>] [--min-carry-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CB_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "RMB", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let cbCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CB_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      cbCurrency = rawC;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number, allowNeg = false): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(/%$/, "").trim();
      const re = allowNeg ? /^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/ : /^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/;
      if (!re.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxConvPremOpt = parseDecOpt("max-conv-premium", 0, 500, false);
    if (maxConvPremOpt === "ERR") return 1;
    const maxImpVolOpt = parseDecOpt("max-implied-vol", 1, 500, false);
    if (maxImpVolOpt === "ERR") return 1;
    const minCarryOpt = parseDecOpt("min-carry-pct", -100, 100, true);
    if (minCarryOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runConvertibleArbAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runConvertibleArbAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot convarb' must be an .xlsx, .csv, .tsv, or .pdf Convertible Arbitrage model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cbReport = runConvertibleArbAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: cbCurrency,
        materiality: matOpt,
        maxConvPremiumPct: maxConvPremOpt,
        maxImpliedVolPct: maxImpVolOpt,
        minCarryPct: minCarryOpt,
      },
    );
    const safeMd = renderConvertibleArbMarkdown(cbReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (cbReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Convertible Bond Arbitrage Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportConvertibleArbAuditXlsx(cbReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (cbReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Convertible Bond Arbitrage Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(cbReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of cbReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cbReport.failCount > 0 || cbReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "abl") {
    const ALLOWED_ABL_FLAGS = new Set([
      "min-avail-pct",
      "dominion-pct",
      "max-dilution-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_ABL_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot abl'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot abl <model.xlsx|csv|tsv|pdf> [--min-avail-pct <pct>] [--dominion-pct <pct>] [--max-dilution-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_ABL_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let ablCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_ABL_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      ablCurrency = rawC;
    }

    const parseDecOpt = (name: string, minVal: number, maxVal: number): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(/%$/, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minAvailOpt = parseDecOpt("min-avail-pct", 0, 100);
    if (minAvailOpt === "ERR") return 1;
    const dominionOpt = parseDecOpt("dominion-pct", 0.1, 100);
    if (dominionOpt === "ERR") return 1;
    const maxDilutionOpt = parseDecOpt("max-dilution-pct", 0.1, 100);
    if (maxDilutionOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runAblBorrowingBaseAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runAblBorrowingBaseAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot abl' must be an .xlsx, .csv, .tsv, or .pdf ABL Borrowing Base model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const ablReport = runAblBorrowingBaseAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: ablCurrency,
        materiality: matOpt,
        minAvailPct: minAvailOpt,
        dominionPct: dominionOpt,
        maxDilutionPct: maxDilutionOpt,
      },
    );
    const safeMd = renderAblBorrowingBaseMarkdown(ablReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (ablReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: ABL Borrowing Base Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportAblBorrowingBaseAuditXlsx(ablReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (ablReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: ABL Borrowing Base Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(ablReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of ablReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ablReport.failCount > 0 || ablReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "rewaterfall") {
    const ALLOWED_RE_FLAGS = new Set([
      "max-ltc-pct",
      "min-dev-spread-bps",
      "min-gp-coinvest-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_RE_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot rewaterfall'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot rewaterfall <model.xlsx|csv|tsv|pdf> [--max-ltc-pct <pct>] [--min-dev-spread-bps <bps>] [--min-gp-coinvest-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_RE_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let reCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_RE_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      reCurrency = rawC;
    }

    // RT132-18: Enforce flag-specific unit suffixes so --max-ltc-pct rejects "bps" and --min-dev-spread-bps rejects "%"!
    const parseDecOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "bps"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/bps$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxLtcOpt = parseDecOpt("max-ltc-pct", 1, 100, "pct");
    if (maxLtcOpt === "ERR") return 1;
    const minSpreadOpt = parseDecOpt("min-dev-spread-bps", 0, 5000, "bps");
    if (minSpreadOpt === "ERR") return 1;
    const minGpOpt = parseDecOpt("min-gp-coinvest-pct", 0, 100, "pct");
    if (minGpOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runReWaterfallPromoteAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runReWaterfallPromoteAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot rewaterfall' must be an .xlsx, .csv, .tsv, or .pdf Real Estate Waterfall model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const reReport = runReWaterfallPromoteAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: reCurrency,
        materiality: matOpt,
        maxLtcPct: maxLtcOpt,
        minDevSpreadBps: minSpreadOpt,
        minGpCoinvestPct: minGpOpt,
      },
    );
    const safeMd = renderReWaterfallMarkdown(reReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (reReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Real Estate Development Waterfall Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportReWaterfallAuditXlsx(reReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (reReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Real Estate Development Waterfall Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(reReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of reReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (reReport.failCount > 0 || reReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "clo") {
    const ALLOWED_CLO_FLAGS = new Set([
      "max-ccc-pct",
      "min-was-bps",
      "max-warf",
      "max-wal",
      "periods-per-year",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CLO_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot clo'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot clo <model.xlsx|csv|tsv|pdf> [--max-ccc-pct <pct>] [--min-was-bps <bps>] [--max-warf <score>] [--max-wal <yrs>] [--periods-per-year <1|2|4|12>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CLO_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let cloCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CLO_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      cloCurrency = rawC;
    }

    const parseCloOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "bps" | "num" | "yrs"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s =
        unitKind === "pct"
          ? raw.replace(/%$/, "").trim()
          : unitKind === "bps"
            ? raw.replace(/bps$/i, "").trim()
            : unitKind === "yrs"
              ? raw.replace(/(?:yrs?|years?)$/i, "").trim()
              : raw;
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxCccOpt = parseCloOpt("max-ccc-pct", 0, 50, "pct");
    if (maxCccOpt === "ERR") return 1;
    const minWasOpt = parseCloOpt("min-was-bps", 0, 5000, "bps");
    if (minWasOpt === "ERR") return 1;
    const maxWarfOpt = parseCloOpt("max-warf", 100, 10000, "num");
    if (maxWarfOpt === "ERR") return 1;
    const maxWalOpt = parseCloOpt("max-wal", 0.5, 30, "yrs");
    if (maxWalOpt === "ERR") return 1;

    let periodsOpt: number | undefined;
    if (flags.has("periods-per-year")) {
      const rawP = String(flags.get("periods-per-year") ?? "").trim();
      if (!/^(?:1|2|4|12)$/.test(rawP)) {
        console.error(`Error: --periods-per-year must be 1, 2, 4, or 12 (got "${cleanErrVal(rawP)}").`);
        return 1;
      }
      periodsOpt = Number(rawP);
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCloSecuritizationAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCloSecuritizationAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot clo' must be an .xlsx, .csv, .tsv, or .pdf CLO Trustee / Securitization model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cloReport = runCloSecuritizationAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: cloCurrency,
        materiality: matOpt,
        maxCccPct: maxCccOpt,
        minWasBps: minWasOpt,
        maxWarf: maxWarfOpt,
        maxWalYears: maxWalOpt,
        periodsPerYear: periodsOpt,
      },
    );
    const safeMd = renderCloSecuritizationMarkdown(cloReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (cloReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CLO & Securitization Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCloSecuritizationAuditXlsx(cloReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (cloReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CLO & Securitization Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(cloReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of cloReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cloReport.failCount > 0 || cloReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "fof") {
    const ALLOWED_FOF_FLAGS = new Set([
      "max-overcommit-pct",
      "min-liquidity-cov",
      "min-pme",
      "max-fee-drag-bps",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_FOF_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot fof'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot fof <model.xlsx|csv|tsv|pdf> [--max-overcommit-pct <pct>] [--min-liquidity-cov <x>] [--min-pme <x>] [--max-fee-drag-bps <bps>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_FOF_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let fofCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_FOF_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      fofCurrency = rawC;
    }

    const parseFofOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult" | "bps"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s =
        unitKind === "pct"
          ? raw.replace(/%$/, "").trim()
          : unitKind === "bps"
            ? raw.replace(/bps$/i, "").trim()
            : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxOverOpt = parseFofOpt("max-overcommit-pct", 50, 500, "pct");
    if (maxOverOpt === "ERR") return 1;
    const minLiqOpt = parseFofOpt("min-liquidity-cov", 0, 20, "mult");
    if (minLiqOpt === "ERR") return 1;
    const minPmeOpt = parseFofOpt("min-pme", 0.1, 10, "mult");
    if (minPmeOpt === "ERR") return 1;
    const maxDragOpt = parseFofOpt("max-fee-drag-bps", 0, 5000, "bps");
    if (maxDragOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runPeSecondaryLpAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runPeSecondaryLpAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot fof' must be an .xlsx, .csv, .tsv, or .pdf PE Fund-of-Funds / Secondary LP model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const fofReport = runPeSecondaryLpAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: fofCurrency,
        materiality: matOpt,
        maxOvercommitPct: maxOverOpt,
        minLiquidityCov: minLiqOpt,
        minPme: minPmeOpt,
        maxFeeDragBps: maxDragOpt,
      },
    );
    const safeMd = renderPeSecondaryLpMarkdown(fofReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (fofReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: PE Fund-of-Funds / Secondary LP Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportPeSecondaryLpAuditXlsx(fofReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (fofReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: PE Fund-of-Funds / Secondary LP Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(fofReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of fofReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (fofReport.failCount > 0 || fofReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "commodity") {
    const ALLOWED_CMD_FLAGS = new Set([
      "max-hedge-pct",
      "min-margin-cov",
      "max-var-util-pct",
      "max-stress-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CMD_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot commodity'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot commodity <model.xlsx|csv|tsv|pdf> [--max-hedge-pct <pct>] [--min-margin-cov <x>] [--max-var-util-pct <pct>] [--max-stress-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CMD_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let cmdCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CMD_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      cmdCurrency = rawC;
    }

    const parseCmdOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxHedgeOpt = parseCmdOpt("max-hedge-pct", 10, 200, "pct");
    if (maxHedgeOpt === "ERR") return 1;
    const minMarginOpt = parseCmdOpt("min-margin-cov", 0.5, 20, "mult");
    if (minMarginOpt === "ERR") return 1;
    const maxVarUtilOpt = parseCmdOpt("max-var-util-pct", 10, 100, "pct");
    if (maxVarUtilOpt === "ERR") return 1;
    const maxStressOpt = parseCmdOpt("max-stress-pct", 5, 100, "pct");
    if (maxStressOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCommodityTradingVarAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCommodityTradingVarAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot commodity' must be an .xlsx, .csv, .tsv, or .pdf Commodity Trading / Hedge Book model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const cmdReport = runCommodityTradingVarAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: cmdCurrency,
        materiality: matOpt,
        maxHedgePct: maxHedgeOpt,
        minMarginCov: minMarginOpt,
        maxVarUtilPct: maxVarUtilOpt,
        maxStressPct: maxStressOpt,
      },
    );
    const safeMd = renderCommodityTradingVarMarkdown(cmdReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (cmdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Commodity Trading & VaR Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCommodityTradingVarAuditXlsx(cmdReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (cmdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Commodity Trading & VaR Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(cmdReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of cmdReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cmdReport.failCount > 0 || cmdReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "muni") {
    const ALLOWED_MUNI_FLAGS = new Set([
      "max-debt-gdp-pct",
      "min-dscr",
      "min-mads-cov",
      "min-funded-pct",
      "max-interest-rev-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_MUNI_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot muni'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot muni <model.xlsx|csv|tsv|pdf> [--max-debt-gdp-pct <pct>] [--min-dscr <x>] [--min-mads-cov <x>] [--min-funded-pct <pct>] [--max-interest-rev-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_MUNI_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let muniCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_MUNI_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      muniCurrency = rawC;
    }

    const parseMuniOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxDebtGdpOpt = parseMuniOpt("max-debt-gdp-pct", 10, 300, "pct");
    if (maxDebtGdpOpt === "ERR") return 1;
    const minDscrOpt = parseMuniOpt("min-dscr", 0.5, 10, "mult");
    if (minDscrOpt === "ERR") return 1;
    const minMadsOpt = parseMuniOpt("min-mads-cov", 0.5, 10, "mult");
    if (minMadsOpt === "ERR") return 1;
    const minFundedOpt = parseMuniOpt("min-funded-pct", 10, 120, "pct");
    if (minFundedOpt === "ERR") return 1;
    const maxIntRevOpt = parseMuniOpt("max-interest-rev-pct", 1, 50, "pct");
    if (maxIntRevOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runSovereignMuniDsaAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runSovereignMuniDsaAudit>[0]["pdfDoc"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot muni' must be an .xlsx, .csv, .tsv, or .pdf Sovereign/Municipal DSA model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const muniReport = runSovereignMuniDsaAudit(
      { xlsxModel, pdfDoc: pdfModel, sourceName: basename(modelPath) },
      {
        currency: muniCurrency,
        materiality: matOpt,
        maxDebtGdpPct: maxDebtGdpOpt,
        minDscr: minDscrOpt,
        minMadsCov: minMadsOpt,
        minFundedPct: minFundedOpt,
        maxInterestRevPct: maxIntRevOpt,
      },
    );
    const safeMd = renderSovereignMuniDsaMarkdown(muniReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (muniReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Sovereign & Municipal DSA Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportSovereignMuniDsaAuditXlsx(muniReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (muniReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Sovereign & Municipal DSA Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(muniReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of muniReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (muniReport.failCount > 0 || muniReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "attrib") {
    const ALLOWED_ATTRIB_FLAGS = new Set([
      "max-te-pct",
      "min-sharpe",
      "min-ir",
      "min-active-share-pct",
      "max-drawdown-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_ATTRIB_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot attrib'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot attrib <model.xlsx|csv|tsv|pdf> [--max-te-pct <pct>] [--min-sharpe <x>] [--min-ir <x>] [--min-active-share-pct <pct>] [--max-drawdown-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_ATTRIB_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR", "TRY",
    ]);
    let attribCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_ATTRIB_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      attribCurrency = rawC;
    }

    const parseAttribOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/[x×]$/i, "").trim();
      if (!/^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxTeOpt = parseAttribOpt("max-te-pct", 0.1, 100, "pct");
    if (maxTeOpt === "ERR") return 1;
    const minSharpeOpt = parseAttribOpt("min-sharpe", -5, 10, "mult");
    if (minSharpeOpt === "ERR") return 1;
    const minIrOpt = parseAttribOpt("min-ir", -5, 10, "mult");
    if (minIrOpt === "ERR") return 1;
    const minActiveShareOpt = parseAttribOpt("min-active-share-pct", 0, 100, "pct");
    if (minActiveShareOpt === "ERR") return 1;
    const maxDrawdownOpt = parseAttribOpt("max-drawdown-pct", 0.1, 100, "pct");
    if (maxDrawdownOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runQuantPortfolioAttributionAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runQuantPortfolioAttributionAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot attrib' must be an .xlsx, .csv, .tsv, or .pdf Portfolio Attribution model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const attribReport = runQuantPortfolioAttributionAudit(
      { xlsxModel, pdfModel },
      {
        currency: attribCurrency,
        materiality: matOpt,
        maxTePct: maxTeOpt,
        minSharpe: minSharpeOpt,
        minIr: minIrOpt,
        minActiveSharePct: minActiveShareOpt,
        maxDrawdownPct: maxDrawdownOpt,
      },
    );
    const safeMd = renderQuantAttributionMarkdown(attribReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (attribReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Quantitative Portfolio Attribution Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportQuantAttributionAuditXlsx(attribReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (attribReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Quantitative Portfolio Attribution Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(attribReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of attribReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (attribReport.failCount > 0 || attribReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "treasury") {
    const ALLOWED_TREASURY_FLAGS = new Set([
      "min-fixed-pct",
      "max-hedge-pct",
      "max-duration-yrs",
      "max-trapped-cash-pct",
      "min-liquidity-cov",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_TREASURY_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot treasury'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot treasury <model.xlsx|csv|tsv|pdf> [--min-fixed-pct <pct>] [--max-hedge-pct <pct>] [--max-duration-yrs <yrs>] [--max-trapped-cash-pct <pct>] [--min-liquidity-cov <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_TREASURY_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR", "TRY",
    ]);
    let treasuryCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_TREASURY_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      treasuryCurrency = rawC;
    }

    const parseTreasuryOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult" | "yrs"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s =
        unitKind === "pct"
          ? raw.replace(/%$/, "").trim()
          : unitKind === "yrs"
            ? raw.replace(/\s*(?:yrs?|years?)$/i, "").trim()
            : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minFixedOpt = parseTreasuryOpt("min-fixed-pct", 0, 100, "pct");
    if (minFixedOpt === "ERR") return 1;
    const maxHedgeOpt = parseTreasuryOpt("max-hedge-pct", 50, 200, "pct");
    if (maxHedgeOpt === "ERR") return 1;
    if (minFixedOpt !== undefined && maxHedgeOpt !== undefined && minFixedOpt > maxHedgeOpt) {
      console.error(`Error: --min-fixed-pct (${minFixedOpt}%) cannot exceed --max-hedge-pct (${maxHedgeOpt}%).`);
      return 1;
    }
    const maxDurOpt = parseTreasuryOpt("max-duration-yrs", 0.25, 30, "yrs");
    if (maxDurOpt === "ERR") return 1;
    const maxTrappedOpt = parseTreasuryOpt("max-trapped-cash-pct", 1, 95, "pct");
    if (maxTrappedOpt === "ERR") return 1;
    const minLiqCovOpt = parseTreasuryOpt("min-liquidity-cov", 0.25, 10, "mult");
    if (minLiqCovOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runTreasuryIrsDurationAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runTreasuryIrsDurationAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot treasury' must be an .xlsx, .csv, .tsv, or .pdf Treasury/IRS model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const treasuryReport = runTreasuryIrsDurationAudit(
      { xlsxModel, pdfModel },
      {
        currency: treasuryCurrency,
        materiality: matOpt,
        minFixedPct: minFixedOpt,
        maxHedgePct: maxHedgeOpt,
        maxDurationYrs: maxDurOpt,
        maxTrappedCashPct: maxTrappedOpt,
        minLiquidityCov: minLiqCovOpt,
      },
    );
    const safeMd = renderTreasuryIrsMarkdown(treasuryReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (treasuryReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Treasury & IRS Duration Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportTreasuryIrsAuditXlsx(treasuryReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (treasuryReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Treasury & IRS Duration Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(treasuryReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of treasuryReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (treasuryReport.failCount > 0 || treasuryReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "reins") {
    const ALLOWED_REINS_FLAGS = new Set([
      "min-scr-pct",
      "min-rbc-pct",
      "max-combined-pct",
      "max-pml-surplus-pct",
      "max-prem-surplus-x",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_REINS_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot reins'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot reins <model.xlsx|csv|tsv|pdf> [--min-scr-pct <pct>] [--min-rbc-pct <pct>] [--max-combined-pct <pct>] [--max-pml-surplus-pct <pct>] [--max-prem-surplus-x <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_REINS_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR", "BMD",
    ]);
    let reinsCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_REINS_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      reinsCurrency = rawC;
    }

    const parseReinsOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minScrOpt = parseReinsOpt("min-scr-pct", 100, 1000, "pct");
    if (minScrOpt === "ERR") return 1;
    const minRbcOpt = parseReinsOpt("min-rbc-pct", 150, 2000, "pct");
    if (minRbcOpt === "ERR") return 1;
    const maxCombOpt = parseReinsOpt("max-combined-pct", 50, 150, "pct");
    if (maxCombOpt === "ERR") return 1;
    const maxPmlOpt = parseReinsOpt("max-pml-surplus-pct", 1, 100, "pct");
    if (maxPmlOpt === "ERR") return 1;
    const maxPremSurpOpt = parseReinsOpt("max-prem-surplus-x", 0.25, 10, "mult");
    if (maxPremSurpOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runReinsuranceCatXolAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runReinsuranceCatXolAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot reins' must be an .xlsx, .csv, .tsv, or .pdf Reinsurance / Cat XoL model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    // RT139-15: Validate non-empty engagement metadata flags
    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const reinsReport = runReinsuranceCatXolAudit(
      { xlsxModel, pdfModel },
      {
        currency: reinsCurrency,
        materiality: matOpt,
        minScrPct: minScrOpt,
        minRbcPct: minRbcOpt,
        maxCombinedRatioPct: maxCombOpt,
        maxPmlSurplusPct: maxPmlOpt,
        maxPremSurplusX: maxPremSurpOpt,
      },
    );
    const safeMd = renderReinsuranceMarkdown(reinsReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (reinsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Reinsurance & Cat XoL Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportReinsuranceCatAuditXlsx(reinsReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (reinsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Reinsurance & Cat XoL Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(reinsReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of reinsReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (reinsReport.failCount > 0 || reinsReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "cmbs") {
    const ALLOWED_CMBS_FLAGS = new Set([
      "min-dscr",
      "max-ltv-pct",
      "min-debt-yield-pct",
      "max-delinq-pct",
      "min-senior-ce-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CMBS_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot cmbs'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot cmbs <model.xlsx|csv|tsv|pdf> [--min-dscr <x>] [--max-ltv-pct <pct>] [--min-debt-yield-pct <pct>] [--max-delinq-pct <pct>] [--min-senior-ce-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CMBS_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let cmbsCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CMBS_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      cmbsCurrency = rawC;
    }

    const parseCmbsOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "mult"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/[x×]$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minDscrOpt = parseCmbsOpt("min-dscr", 0.5, 10, "mult");
    if (minDscrOpt === "ERR") return 1;
    const maxLtvOpt = parseCmbsOpt("max-ltv-pct", 10, 120, "pct");
    if (maxLtvOpt === "ERR") return 1;
    const minDyOpt = parseCmbsOpt("min-debt-yield-pct", 1, 40, "pct");
    if (minDyOpt === "ERR") return 1;
    const maxDelinqOpt = parseCmbsOpt("max-delinq-pct", 0.1, 50, "pct");
    if (maxDelinqOpt === "ERR") return 1;
    const minCeOpt = parseCmbsOpt("min-senior-ce-pct", 0, 80, "pct");
    if (minCeOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCmbsRmbsPrepayAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCmbsRmbsPrepayAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot cmbs' must be an .xlsx, .csv, .tsv, or .pdf CMBS/RMBS model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const cmbsReport = runCmbsRmbsPrepayAudit(
      { xlsxModel, pdfModel },
      {
        currency: cmbsCurrency,
        materiality: matOpt,
        minDscr: minDscrOpt,
        maxLtvPct: maxLtvOpt,
        minDebtYieldPct: minDyOpt,
        maxDelinqPct: maxDelinqOpt,
        minSeniorCePct: minCeOpt,
      },
    );
    const safeMd = renderCmbsRmbsMarkdown(cmbsReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (cmbsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CMBS / RMBS Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCmbsRmbsAuditXlsx(cmbsReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (cmbsReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CMBS / RMBS Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(cmbsReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of cmbsReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (cmbsReport.failCount > 0 || cmbsReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "basel") {
    const ALLOWED_BASEL_FLAGS = new Set([
      "min-cet1-pct",
      "min-slr-pct",
      "min-lcr-pct",
      "min-nsfr-pct",
      "output-floor-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_BASEL_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot basel'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot basel <model.xlsx|csv|tsv|pdf> [--min-cet1-pct <pct>] [--min-slr-pct <pct>] [--min-lcr-pct <pct>] [--min-nsfr-pct <pct>] [--output-floor-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_BASEL_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let baselCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_BASEL_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      baselCurrency = rawC;
    }

    const parseBaselPct = (name: string, minVal: number, maxVal: number): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(/%$/, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minCet1Opt = parseBaselPct("min-cet1-pct", 1, 30);
    if (minCet1Opt === "ERR") return 1;
    const minSlrOpt = parseBaselPct("min-slr-pct", 1, 20);
    if (minSlrOpt === "ERR") return 1;
    const minLcrOpt = parseBaselPct("min-lcr-pct", 50, 300);
    if (minLcrOpt === "ERR") return 1;
    const minNsfrOpt = parseBaselPct("min-nsfr-pct", 50, 300);
    if (minNsfrOpt === "ERR") return 1;
    const outputFloorOpt = parseBaselPct("output-floor-pct", 40, 100);
    if (outputFloorOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runBaselCapitalAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runBaselCapitalAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot basel' must be an .xlsx, .csv, .tsv, or .pdf Basel III / IV Capital model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const baselReport = runBaselCapitalAudit(
      { xlsxModel, pdfModel },
      {
        currency: baselCurrency,
        materiality: matOpt,
        minCet1Pct: minCet1Opt,
        minSlrPct: minSlrOpt,
        minLcrPct: minLcrOpt,
        minNsfrPct: minNsfrOpt,
        outputFloorPct: outputFloorOpt,
      },
    );
    const safeMd = renderBaselCapitalMarkdown(baselReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (baselReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Basel III / IV Capital Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportBaselCapitalAuditXlsx(baselReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (baselReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Basel III / IV Capital Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(baselReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of baselReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (baselReport.failCount > 0 || baselReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "prime") {
    const ALLOWED_PRIME_FLAGS = new Set([
      "max-gross-pct",
      "max-margin-util-pct",
      "min-excess-margin-pct",
      "max-fin-drag-bps",
      "max-single-prime-pct",
      "max-rehypo-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_PRIME_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot prime'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot prime <model.xlsx|csv|tsv|pdf> [--max-gross-pct <pct>] [--max-margin-util-pct <pct>] [--min-excess-margin-pct <pct>] [--max-fin-drag-bps <bps>] [--max-single-prime-pct <pct>] [--max-rehypo-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_PRIME_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let primeCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_PRIME_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      primeCurrency = rawC;
    }

    const parsePrimeOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "bps"): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/\s*bps$/i, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxGrossOpt = parsePrimeOpt("max-gross-pct", 50, 2000, "pct");
    if (maxGrossOpt === "ERR") return 1;
    const maxUtilOpt = parsePrimeOpt("max-margin-util-pct", 10, 100, "pct");
    if (maxUtilOpt === "ERR") return 1;
    const minExcessOpt = parsePrimeOpt("min-excess-margin-pct", 0, 95, "pct");
    if (minExcessOpt === "ERR") return 1;
    const maxDragOpt = parsePrimeOpt("max-fin-drag-bps", 10, 5000, "bps");
    if (maxDragOpt === "ERR") return 1;
    const maxConcOpt = parsePrimeOpt("max-single-prime-pct", 10, 100, "pct");
    if (maxConcOpt === "ERR") return 1;
    const maxRehypoOpt = parsePrimeOpt("max-rehypo-pct", 50, 200, "pct");
    if (maxRehypoOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runPrimeBrokerageMarginAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runPrimeBrokerageMarginAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot prime' must be an .xlsx, .csv, .tsv, or .pdf Prime Brokerage / Margin model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const primeReport = runPrimeBrokerageMarginAudit(
      { xlsxModel, pdfModel },
      {
        currency: primeCurrency,
        materiality: matOpt,
        maxGrossExposurePct: maxGrossOpt,
        maxMarginUtilPct: maxUtilOpt,
        minExcessMarginPct: minExcessOpt,
        maxFinancingDragBps: maxDragOpt,
        maxSinglePrimePct: maxConcOpt,
        maxRehypoPct: maxRehypoOpt,
      },
    );
    const safeMd = renderPrimeBrokerageMarkdown(primeReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (primeReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Prime Brokerage Margin Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportPrimeBrokerageMarginAuditXlsx(primeReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (primeReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Prime Brokerage Margin Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(primeReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of primeReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (primeReport.failCount > 0 || primeReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "fxderiv") {
    const ALLOWED_FXD_FLAGS = new Set([
      "max-xccy-basis-bps",
      "min-bf25-pct",
      "max-vol-pct",
      "max-single-pair-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_FXD_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot fxderiv'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot fxderiv <model.xlsx|csv|tsv|pdf> [--max-xccy-basis-bps <bps>] [--min-bf25-pct <pct>] [--max-vol-pct <pct>] [--max-single-pair-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_FXD_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let fxdCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_FXD_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      fxdCurrency = rawC;
    }

    const parseFxdOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "bps", allowNeg = false): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = unitKind === "pct" ? raw.replace(/%$/, "").trim() : raw.replace(/\s*bps$/i, "").trim();
      const numRe = allowNeg ? /^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/ : /^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/;
      if (!numRe.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxBasisOpt = parseFxdOpt("max-xccy-basis-bps", 1, 2000, "bps");
    if (maxBasisOpt === "ERR") return 1;
    const minBf25Opt = parseFxdOpt("min-bf25-pct", -10, 20, "pct", true);
    if (minBf25Opt === "ERR") return 1;
    const maxVolOpt = parseFxdOpt("max-vol-pct", 10, 500, "pct");
    if (maxVolOpt === "ERR") return 1;
    const maxPairOpt = parseFxdOpt("max-single-pair-pct", 10, 100, "pct");
    if (maxPairOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runFxDerivativesVolAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runFxDerivativesVolAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot fxderiv' must be an .xlsx, .csv, .tsv, or .pdf FX Derivatives / XCCY / Vol Smile model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const fxdReport = runFxDerivativesVolAudit(
      { xlsxModel, pdfModel },
      {
        currency: fxdCurrency,
        materiality: matOpt,
        maxXccyBasisBps: maxBasisOpt,
        minBf25Pct: minBf25Opt,
        maxVolPct: maxVolOpt,
        maxSinglePairPct: maxPairOpt,
      },
    );
    const safeMd = renderFxDerivativesMarkdown(fxdReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (fxdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: FX Derivatives & Volatility Smile Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportFxDerivativesVolAuditXlsx(fxdReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (fxdReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: FX Derivatives & Volatility Smile Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(fxdReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of fxdReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (fxdReport.failCount > 0 || fxdReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "alm") {
    const ALLOWED_ALM_FLAGS = new Set([
      "max-dur-gap-yrs",
      "min-al-pct",
      "min-spread-bps",
      "min-rbc-pct",
      "min-scr-pct",
      "max-krd-gap-yrs",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_ALM_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot alm'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot alm <model.xlsx|csv|tsv|pdf> [--max-dur-gap-yrs <yrs>] [--min-al-pct <pct>] [--min-spread-bps <bps>] [--min-rbc-pct <pct>] [--min-scr-pct <pct>] [--max-krd-gap-yrs <yrs>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_ALM_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let almCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_ALM_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      almCurrency = rawC;
    }

    const parseAlmOpt = (name: string, minVal: number, maxVal: number, unitKind: "pct" | "bps" | "yrs", allowNeg = false): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s =
        unitKind === "pct"
          ? raw.replace(/%$/, "").trim()
          : unitKind === "bps"
            ? raw.replace(/\s*bps$/i, "").trim()
            : raw.replace(/\s*(?:yrs?|years?|y)$/i, "").trim();
      const numRe = allowNeg ? /^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/ : /^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/;
      if (!numRe.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxDurGapOpt = parseAlmOpt("max-dur-gap-yrs", 0.1, 15, "yrs");
    if (maxDurGapOpt === "ERR") return 1;
    const minAlOpt = parseAlmOpt("min-al-pct", 80, 200, "pct");
    if (minAlOpt === "ERR") return 1;
    const minSpreadOpt = parseAlmOpt("min-spread-bps", -200, 1000, "bps", true);
    if (minSpreadOpt === "ERR") return 1;
    const minRbcOpt = parseAlmOpt("min-rbc-pct", 100, 1000, "pct");
    if (minRbcOpt === "ERR") return 1;
    const minScrOpt = parseAlmOpt("min-scr-pct", 100, 500, "pct");
    if (minScrOpt === "ERR") return 1;
    const maxKrdGapOpt = parseAlmOpt("max-krd-gap-yrs", 0.1, 10, "yrs");
    if (maxKrdGapOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runInsuranceAlmAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runInsuranceAlmAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot alm' must be an .xlsx, .csv, .tsv, or .pdf Insurance ALM / KRD model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const almReport = runInsuranceAlmAudit(
      { xlsxModel, pdfModel },
      {
        currency: almCurrency,
        materiality: matOpt,
        maxDurationGapYrs: maxDurGapOpt,
        minAssetLiabPct: minAlOpt,
        minSpreadBps: minSpreadOpt,
        minRbcPct: minRbcOpt,
        minScrPct: minScrOpt,
        maxKrdBucketGapYrs: maxKrdGapOpt,
      },
    );
    const safeMd = renderInsuranceAlmMarkdown(almReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (almReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Insurance ALM Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportInsuranceAlmAuditXlsx(almReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (almReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Insurance ALM Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(almReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of almReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (almReport.failCount > 0 || almReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "ldi") {
    const ALLOWED_LDI_FLAGS = new Set([
      "min-funded-pct",
      "min-hedge-ratio-pct",
      "max-single-mandate-pct",
      "max-discount-rate-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_LDI_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot ldi'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot ldi <model.xlsx|csv|tsv|pdf> [--min-funded-pct <pct>] [--min-hedge-ratio-pct <pct>] [--max-single-mandate-pct <pct>] [--max-discount-rate-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_LDI_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let ldiCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_LDI_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      ldiCurrency = rawC;
    }

    const parseLdiPct = (name: string, minVal: number, maxVal: number): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(/%$/, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minFundedOpt = parseLdiPct("min-funded-pct", 50, 150);
    if (minFundedOpt === "ERR") return 1;
    const minHedgeOpt = parseLdiPct("min-hedge-ratio-pct", 0, 120);
    if (minHedgeOpt === "ERR") return 1;
    const maxMandateOpt = parseLdiPct("max-single-mandate-pct", 10, 100);
    if (maxMandateOpt === "ERR") return 1;
    const maxDiscOpt = parseLdiPct("max-discount-rate-pct", 1, 20);
    if (maxDiscOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runPensionLdiAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runPensionLdiAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot ldi' must be an .xlsx, .csv, .tsv, or .pdf Pension LDI / ASC 715 model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const ldiReport = runPensionLdiAudit(
      { xlsxModel, pdfModel },
      {
        currency: ldiCurrency,
        materiality: matOpt,
        minFundedPct: minFundedOpt,
        minHedgeRatioPct: minHedgeOpt,
        maxSingleMandatePct: maxMandateOpt,
        maxDiscountRatePct: maxDiscOpt,
      },
    );
    const safeMd = renderPensionLdiMarkdown(ldiReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (ldiReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Pension LDI Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportPensionLdiAuditXlsx(ldiReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (ldiReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Pension LDI Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(ldiReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of ldiReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (ldiReport.failCount > 0 || ldiReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "vdebt") {
    const ALLOWED_VDEBT_FLAGS = new Set([
      "max-ltv-pct",
      "max-debt-to-arr-x",
      "min-runway-months",
      "max-warrant-dilution-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_VDEBT_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot vdebt'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot vdebt <model.xlsx|csv|tsv|pdf> [--max-ltv-pct <pct>] [--max-debt-to-arr-x <x>] [--min-runway-months <mos>] [--max-warrant-dilution-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_VDEBT_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let vdebtCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_VDEBT_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      vdebtCurrency = rawC;
    }

    const parseVdebtOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxLtvOpt = parseVdebtOpt("max-ltv-pct", 5, 60, /%$/);
    if (maxLtvOpt === "ERR") return 1;
    const maxDebtArrOpt = parseVdebtOpt("max-debt-to-arr-x", 0.25, 4.0, /x$/i);
    if (maxDebtArrOpt === "ERR") return 1;
    const minRunwayOpt = parseVdebtOpt("min-runway-months", 3, 36, /(?:months?|mos?\.?|m)$/i);
    if (minRunwayOpt === "ERR") return 1;
    const maxWarrantOpt = parseVdebtOpt("max-warrant-dilution-pct", 0.25, 15, /%$/);
    if (maxWarrantOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runVentureDebtAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runVentureDebtAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot vdebt' must be an .xlsx, .csv, .tsv, or .pdf Private Credit / Venture Debt model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const vdebtReport = runVentureDebtAudit(
      { xlsxModel, pdfModel },
      {
        currency: vdebtCurrency,
        materiality: matOpt,
        maxLtvPct: maxLtvOpt,
        maxDebtToArrX: maxDebtArrOpt,
        minRunwayMonths: minRunwayOpt,
        maxWarrantDilutionPct: maxWarrantOpt,
      },
    );
    const safeMd = renderVentureDebtMarkdown(vdebtReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (vdebtReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Venture Debt Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportVentureDebtAuditXlsx(vdebtReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (vdebtReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Venture Debt Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(vdebtReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of vdebtReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (vdebtReport.failCount > 0 || vdebtReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "swf") {
    const ALLOWED_SWF_FLAGS = new Set([
      "max-spending-rate-pct",
      "max-illiquid-pct",
      "max-unfunded-to-liquid-pct",
      "min-liquid-coverage-x",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_SWF_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot swf'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot swf <model.xlsx|csv|tsv|pdf> [--max-spending-rate-pct <pct>] [--max-illiquid-pct <pct>] [--max-unfunded-to-liquid-pct <pct>] [--min-liquid-coverage-x <x>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_SWF_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let swfCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_SWF_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      swfCurrency = rawC;
    }

    const parseSwfOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxSpendOpt = parseSwfOpt("max-spending-rate-pct", 2, 10, /%$/);
    if (maxSpendOpt === "ERR") return 1;
    const maxIlliqOpt = parseSwfOpt("max-illiquid-pct", 15, 85, /%$/);
    if (maxIlliqOpt === "ERR") return 1;
    const maxUnfundOpt = parseSwfOpt("max-unfunded-to-liquid-pct", 10, 100, /%$/);
    if (maxUnfundOpt === "ERR") return 1;
    const minLiqCovOpt = parseSwfOpt("min-liquid-coverage-x", 1.0, 10.0, /x$/i);
    if (minLiqCovOpt === "ERR") return 1;

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runEndowmentSpendingAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runEndowmentSpendingAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot swf' must be an .xlsx, .csv, .tsv, or .pdf SWF / Endowment Spending Policy model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const swfReport = runEndowmentSpendingAudit(
      { xlsxModel, pdfModel },
      {
        currency: swfCurrency,
        materiality: matOpt,
        maxSpendingRatePct: maxSpendOpt,
        maxIlliquidPct: maxIlliqOpt,
        maxUnfundedToLiquidPct: maxUnfundOpt,
        minLiquidCoverageX: minLiqCovOpt,
      },
    );
    const safeMd = renderEndowmentSpendingMarkdown(swfReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (swfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: SWF / Endowment Spending Policy Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportEndowmentSpendingAuditXlsx(swfReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (swfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: SWF / Endowment Spending Policy Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(swfReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of swfReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (swfReport.failCount > 0 || swfReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "tradefin") {
    const ALLOWED_TF_FLAGS = new Set([
      "max-dilution-pct",
      "max-single-obligor-pct",
      "max-scf-tenor-days",
      "max-scf-ap-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_TF_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot tradefin'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot tradefin <model.xlsx|csv|tsv|pdf> [--max-dilution-pct <pct>] [--max-single-obligor-pct <pct>] [--max-scf-tenor-days <days>] [--max-scf-ap-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_TF_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let tfCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_TF_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      tfCurrency = rawC;
    }

    const parseTfOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxDilOpt = parseTfOpt("max-dilution-pct", 1, 25, /%$/);
    if (maxDilOpt === "ERR") return 1;
    if (maxDilOpt !== undefined && maxDilOpt > 10) {
      console.error(`NOTE: --max-dilution-pct (${maxDilOpt}%) exceeds non-overridable 10.0% FAIL ceiling.`);
    }
    const maxOblOpt = parseTfOpt("max-single-obligor-pct", 5, 50, /%$/);
    if (maxOblOpt === "ERR") return 1;
    if (maxOblOpt !== undefined && maxOblOpt > 30) {
      console.error(`NOTE: --max-single-obligor-pct (${maxOblOpt}%) exceeds non-overridable 30.0% FAIL ceiling.`);
    }
    const maxTenorOpt = parseTfOpt("max-scf-tenor-days", 30, 360, /(?:days?|d)$/i);
    if (maxTenorOpt === "ERR") return 1;
    if (maxTenorOpt !== undefined && !Number.isInteger(maxTenorOpt)) {
      console.error(`Error: --max-scf-tenor-days must be an integer number of days in [30, 360] (got "${cleanErrVal(flags.get("max-scf-tenor-days"))}").`);
      return 1;
    }
    if (maxTenorOpt !== undefined && maxTenorOpt > 180) {
      console.error(`NOTE: --max-scf-tenor-days (${maxTenorOpt}d) exceeds non-overridable 180d FAIL ceiling.`);
    }
    const maxScfApOpt = parseTfOpt("max-scf-ap-pct", 5, 80, /%$/);
    if (maxScfApOpt === "ERR") return 1;
    if (maxScfApOpt !== undefined && maxScfApOpt > 60) {
      console.error(`NOTE: --max-scf-ap-pct (${maxScfApOpt}%) exceeds non-overridable 60.0% FAIL ceiling.`);
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runTradeFinanceAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runTradeFinanceAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot tradefin' must be an .xlsx, .csv, .tsv, or .pdf Trade Finance / Factoring / LC / Forfaiting model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const tfReport = runTradeFinanceAudit(
      { xlsxModel, pdfModel },
      {
        currency: tfCurrency,
        materiality: matOpt,
        maxDilutionPct: maxDilOpt,
        maxSingleObligorPct: maxOblOpt,
        maxScfTenorDays: maxTenorOpt,
        maxScfApPct: maxScfApOpt,
      },
    );
    const safeMd = renderTradeFinanceMarkdown(tfReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (tfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Trade Finance Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportTradeFinanceAuditXlsx(tfReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (tfReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Trade Finance Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(tfReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of tfReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (tfReport.failCount > 0 || tfReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "eetc") {
    const ALLOWED_EETC_FLAGS = new Set([
      "max-senior-ltv-pct",
      "min-dscr",
      "min-liq-months",
      "max-fleet-age",
      "max-lessee-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_EETC_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot eetc'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot eetc <model.xlsx|csv|tsv|pdf> [--max-senior-ltv-pct <pct>] [--min-dscr <x>] [--min-liq-months <mos>] [--max-fleet-age <yrs>] [--max-lessee-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_EETC_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let eetcCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_EETC_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      eetcCurrency = rawC;
    }

    const parseEetcOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxSeniorLtvOpt = parseEetcOpt("max-senior-ltv-pct", 20, 85, /%$/);
    if (maxSeniorLtvOpt === "ERR") return 1;
    if (maxSeniorLtvOpt !== undefined && maxSeniorLtvOpt > 70) {
      console.error(`NOTE: --max-senior-ltv-pct (${maxSeniorLtvOpt}%) exceeds non-overridable 70.0% FAIL ceiling.`);
    }
    const minDscrOpt = parseEetcOpt("min-dscr", 1.0, 3.0, /x$/i);
    if (minDscrOpt === "ERR") return 1;
    if (minDscrOpt !== undefined && minDscrOpt < 1.1) {
      console.error(`NOTE: --min-dscr (${minDscrOpt}x) is below non-overridable 1.10x FAIL floor.`);
    }
    const minLiqOpt = parseEetcOpt("min-liq-months", 6, 36, /(?:mos?|months?|m)$/i);
    if (minLiqOpt === "ERR") return 1;
    if (minLiqOpt !== undefined && minLiqOpt < 12) {
      console.error(`NOTE: --min-liq-months (${minLiqOpt}m) is below non-overridable 12m FAIL floor.`);
    }
    const maxAgeOpt = parseEetcOpt("max-fleet-age", 3, 25, /(?:yrs?|years?|y)$/i);
    if (maxAgeOpt === "ERR") return 1;
    if (maxAgeOpt !== undefined && maxAgeOpt > 15) {
      console.error(`NOTE: --max-fleet-age (${maxAgeOpt} yrs) exceeds non-overridable 15.0 yr FAIL ceiling.`);
    }
    const maxLesseeOpt = parseEetcOpt("max-lessee-pct", 5, 50, /%$/);
    if (maxLesseeOpt === "ERR") return 1;
    if (maxLesseeOpt !== undefined && maxLesseeOpt > 35) {
      console.error(`NOTE: --max-lessee-pct (${maxLesseeOpt}%) exceeds non-overridable 35.0% FAIL ceiling.`);
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runAircraftEetcAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runAircraftEetcAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot eetc' must be an .xlsx, .csv, .tsv, or .pdf Aircraft / Railcar ABS / EETC model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const eetcReport = runAircraftEetcAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: eetcCurrency,
        materiality: matOpt,
        maxSeniorLtvPct: maxSeniorLtvOpt,
        minDscrX: minDscrOpt,
        minLiquidityMonths: minLiqOpt,
        maxFleetAgeYears: maxAgeOpt,
        maxLesseeConcPct: maxLesseeOpt,
      },
    });
    const safeMd = renderAircraftEetcMarkdown(eetcReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (eetcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Aircraft / Railcar EETC Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportAircraftEetcAuditXlsx(eetcReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (eetcReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Aircraft / Railcar EETC Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(eetcReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of eetcReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (eetcReport.failCount > 0 || eetcReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "ppp") {
    const ALLOWED_PPP_FLAGS = new Set([
      "min-adscr",
      "min-llcr",
      "min-tail-years",
      "max-deduction-pct",
      "min-dsra-pct",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_PPP_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot ppp'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot ppp <model.xlsx|csv|tsv|pdf> [--min-adscr <x>] [--min-llcr <x>] [--min-tail-years <yrs>] [--max-deduction-pct <pct>] [--min-dsra-pct <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_PPP_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let pppCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_PPP_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      pppCurrency = rawC;
    }

    const parsePppOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minAdscrOpt = parsePppOpt("min-adscr", 1.0, 3.0, /x$/i);
    if (minAdscrOpt === "ERR") return 1;
    if (minAdscrOpt !== undefined && minAdscrOpt < 1.05) {
      console.error(`NOTE: --min-adscr (${minAdscrOpt}x) is below non-overridable 1.05x FAIL floor.`);
    }
    const minLlcrOpt = parsePppOpt("min-llcr", 1.0, 3.5, /x$/i);
    if (minLlcrOpt === "ERR") return 1;
    if (minLlcrOpt !== undefined && minLlcrOpt < 1.1) {
      console.error(`NOTE: --min-llcr (${minLlcrOpt}x) is below non-overridable 1.10x FAIL floor.`);
    }
    const minTailOpt = parsePppOpt("min-tail-years", 0.5, 15, /(?:yrs?|years?|y)$/i);
    if (minTailOpt === "ERR") return 1;
    if (minTailOpt !== undefined && minTailOpt < 1.0) {
      console.error(`NOTE: --min-tail-years (${minTailOpt} yrs) is below non-overridable 1.0 yr FAIL floor.`);
    }
    const maxDedOpt = parsePppOpt("max-deduction-pct", 0.5, 10, /%$/);
    if (maxDedOpt === "ERR") return 1;
    if (maxDedOpt !== undefined && maxDedOpt > 5.0) {
      console.error(`NOTE: --max-deduction-pct (${maxDedOpt}%) exceeds non-overridable 5.0% FAIL ceiling.`);
    }
    const minDsraOpt = parsePppOpt("min-dsra-pct", 25, 150, /%$/);
    if (minDsraOpt === "ERR") return 1;
    if (minDsraOpt !== undefined && minDsraOpt < 50) {
      console.error(`NOTE: --min-dsra-pct (${minDsraOpt}%) is below non-overridable 50% FAIL floor.`);
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runPppInfraAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runPppInfraAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot ppp' must be an .xlsx, .csv, .tsv, or .pdf Infrastructure Debt / PPP Concession model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const pppReport = runPppInfraAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: pppCurrency,
        materiality: matOpt,
        minAdscrX: minAdscrOpt,
        minLlcrX: minLlcrOpt,
        minTailYears: minTailOpt,
        maxDeductionPct: maxDedOpt,
        minDsraPct: minDsraOpt,
      },
    });
    const safeMd = renderPppInfraMarkdown(pppReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (pppReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Infrastructure PPP Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportPppInfraAuditXlsx(pppReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (pppReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Infrastructure PPP Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(pppReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of pppReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (pppReport.failCount > 0 || pppReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "subline") {
    const ALLOWED_SUBLINE_FLAGS = new Set([
      "min-bb-coverage",
      "max-nav-ltv",
      "max-single-lp",
      "min-included-lp",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_SUBLINE_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot subline'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot subline <model.xlsx|csv|tsv|pdf> [--min-bb-coverage <x>] [--max-nav-ltv <pct>] [--max-single-lp <pct>] [--min-included-lp <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_SUBLINE_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let subCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_SUBLINE_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      subCurrency = rawC;
    }

    const parseSubOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minBbCovOpt = parseSubOpt("min-bb-coverage", 1.0, 10.0, /x$/i);
    if (minBbCovOpt === "ERR") {
      console.error("NOTE: 1.00x is the non-overridable Mandatory Prepayment Borrowing Base Coverage floor.");
      return 1;
    }
    const maxNavLtvOpt = parseSubOpt("max-nav-ltv", 1.0, 40.0, /%$/);
    if (maxNavLtvOpt === "ERR") {
      console.error("NOTE: 40.0% is the non-overridable NAV LTV mandatory deleveraging ceiling.");
      return 1;
    }
    const maxSingleLpOpt = parseSubOpt("max-single-lp", 1.0, 35.0, /%$/);
    if (maxSingleLpOpt === "ERR") {
      console.error("NOTE: 35.0% is the non-overridable Single-LP concentration ceiling.");
      return 1;
    }
    const minInclLpOpt = parseSubOpt("min-included-lp", 35.0, 100.0, /%$/);
    if (minInclLpOpt === "ERR") {
      console.error("NOTE: 35.0% is the non-overridable Included LP institutional quality floor.");
      return 1;
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runFundFinanceSubLineAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runFundFinanceSubLineAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot subline' must be an .xlsx, .csv, .tsv, or .pdf Fund Finance / Sub-Line model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const subReport = runFundFinanceSubLineAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: subCurrency,
        materiality: matOpt,
        minBbCoverageX: minBbCovOpt,
        maxNavLtvPct: maxNavLtvOpt,
        maxSingleLpPct: maxSingleLpOpt,
        minIncludedLpPct: minInclLpOpt,
      },
    });
    const safeMd = renderFundFinanceSubLineMarkdown(subReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (subReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Fund Finance / Sub-Line Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportFundFinanceSubLineAuditXlsx(subReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (subReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Fund Finance / Sub-Line Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(subReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of subReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (subReport.failCount > 0 || subReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "carbon") {
    const ALLOWED_CARBON_FLAGS = new Set([
      "min-sbti-reduction",
      "min-hedge-coverage",
      "max-offset-reliance",
      "max-carbon-ebitda",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CARBON_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot carbon'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot carbon <model.xlsx|csv|tsv|pdf> [--min-sbti-reduction <pct>] [--min-hedge-coverage <pct>] [--max-offset-reliance <pct>] [--max-carbon-ebitda <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CARBON_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let carbonCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CARBON_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      carbonCurrency = rawC;
    }

    const parseCarbOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const minSbtiOpt = parseCarbOpt("min-sbti-reduction", 0, 25, /%$/);
    if (minSbtiOpt === "ERR") {
      console.error("NOTE: 0.0% (emissions growth < 0%) is the non-overridable SBTi transition pathway breach floor.");
      return 1;
    }
    const minHedgeOpt = parseCarbOpt("min-hedge-coverage", 25, 100, /%$/);
    if (minHedgeOpt === "ERR") {
      console.error("NOTE: 25.0% is the non-overridable ETS allowance hedge coverage floor.");
      return 1;
    }
    const maxOffsetOpt = parseCarbOpt("max-offset-reliance", 1, 50, /%$/);
    if (maxOffsetOpt === "ERR") {
      console.error("NOTE: 50.0% is the non-overridable SBTi greenwashing offset reliance ceiling.");
      return 1;
    }
    const maxEbitdaOpt = parseCarbOpt("max-carbon-ebitda", 1, 25, /%$/);
    if (maxEbitdaOpt === "ERR") {
      console.error("NOTE: 25.0% is the non-overridable carbon compliance EBITDA solvency stress ceiling.");
      return 1;
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCarbonEtsTransitionAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCarbonEtsTransitionAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot carbon' must be an .xlsx, .csv, .tsv, or .pdf Carbon ETS / Transition model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const carbonReport = runCarbonEtsTransitionAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: carbonCurrency,
        materiality: matOpt,
        minSbtiReductionPct: minSbtiOpt,
        minHedgeCoveragePct: minHedgeOpt,
        maxOffsetReliancePct: maxOffsetOpt,
        maxCarbonEbitdaPct: maxEbitdaOpt,
      },
    });
    const safeMd = renderCarbonEtsTransitionMarkdown(carbonReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (carbonReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Carbon ETS Transition Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCarbonEtsTransitionAuditXlsx(carbonReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (carbonReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Carbon ETS Transition Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(carbonReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of carbonReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (carbonReport.failCount > 0 || carbonReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "credebt") {
    const ALLOWED_CREDEBT_FLAGS = new Set([
      "max-ltc",
      "max-ltv",
      "min-debt-yield",
      "min-dscr",
      "min-contingency",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_CREDEBT_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot credebt'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot credebt <model.xlsx|csv|tsv|pdf> [--max-ltc <pct>] [--max-ltv <pct>] [--min-debt-yield <pct>] [--min-dscr <x>] [--min-contingency <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_CRE_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let creCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_CRE_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      creCurrency = rawC;
    }

    const parseCreOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxLtcOpt = parseCreOpt("max-ltc", 20, 85, /%$/);
    if (maxLtcOpt === "ERR") {
      console.error("NOTE: 85.0% is the non-overridable institutional construction Loan-to-Cost (LTC) ceiling.");
      return 1;
    }
    const maxLtvOpt = parseCreOpt("max-ltv", 20, 80, /%$/);
    if (maxLtvOpt === "ERR") {
      console.error("NOTE: 80.0% is the non-overridable stabilized Loan-to-Value (LTV) takeout ceiling.");
      return 1;
    }
    const minDyOpt = parseCreOpt("min-debt-yield", 6, 25, /%$/);
    if (minDyOpt === "ERR") {
      console.error("NOTE: 6.0% is the non-overridable institutional stabilized Debt Yield floor.");
      return 1;
    }
    const minDscrOpt = parseCreOpt("min-dscr", 1, 5, /x$/i);
    if (minDscrOpt === "ERR") {
      console.error("NOTE: 1.00x is the non-overridable stabilized DSCR debt-service break-even floor.");
      return 1;
    }
    const minContOpt = parseCreOpt("min-contingency", 2, 25, /%$/);
    if (minContOpt === "ERR") {
      console.error("NOTE: 2.0% is the non-overridable hard-cost contingency floor.");
      return 1;
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runCreDebtConstructionAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runCreDebtConstructionAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot credebt' must be an .xlsx, .csv, .tsv, or .pdf CRE Debt / Construction Loan model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const creReport = runCreDebtConstructionAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: creCurrency,
        materiality: matOpt,
        maxLtcPct: maxLtcOpt,
        maxLtvPct: maxLtvOpt,
        minDebtYieldPct: minDyOpt,
        minDscrX: minDscrOpt,
        minContingencyPct: minContOpt,
      },
    });
    const safeMd = renderCreDebtConstructionMarkdown(creReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (creReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CRE Debt Construction Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportCreDebtConstructionAuditXlsx(creReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (creReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: CRE Debt Construction Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(creReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of creReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (creReport.failCount > 0 || creReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "shipping") {
    const ALLOWED_SHIP_FLAGS = new Set([
      "max-ltv",
      "min-acr",
      "min-dscr",
      "min-liq-per-vessel",
      "max-fleet-age",
      "max-poseidon-delta",
      "materiality",
      "currency",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    const cleanErrVal = (v: unknown) =>
      String(v ?? "").replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?").slice(0, 200);
    for (const k of flags.keys()) {
      if (!ALLOWED_SHIP_FLAGS.has(k)) {
        console.error(`Error: Unknown flag '--${cleanErrVal(k)}' for 'crossfoot shipping'.`);
        return 1;
      }
    }
    const modelPath = positionals[0];
    if (!modelPath || positionals.length > 1) {
      console.error(
        "Usage: crossfoot shipping <model.xlsx|csv|tsv|pdf> [--max-ltv <pct>] [--min-acr <pct>] [--min-dscr <x>] [--min-liq-per-vessel <$M>] [--max-fleet-age <yrs>] [--max-poseidon-delta <pct>] [--materiality <$>] [--currency <ISO>] [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]",
      );
      return 1;
    }

    const VALID_SHIP_CURRENCIES = new Set([
      "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "NZD", "CHF", "INR", "KRW", "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD", "PLN", "AED", "SAR",
    ]);
    let shipCurrency: string | undefined;
    if (flags.has("currency")) {
      const rawC = String(flags.get("currency") ?? "").trim().toUpperCase();
      if (!VALID_SHIP_CURRENCIES.has(rawC)) {
        console.error(`Error: --currency must be a supported ISO-4217 code (got "${cleanErrVal(rawC)}").`);
        return 1;
      }
      shipCurrency = rawC;
    }

    const parseShipOpt = (name: string, minVal: number, maxVal: number, sufRe: RegExp, allowSigned = false): number | undefined | "ERR" => {
      if (!flags.has(name)) return undefined;
      const raw = String(flags.get(name) ?? "").trim();
      const s = raw.replace(sufRe, "").trim();
      const numRe = allowSigned ? /^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/ : /^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/;
      if (!numRe.test(s)) {
        console.error(`Error: --${name} must be a finite number in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      const n = Number(s);
      if (!Number.isFinite(n) || n < minVal || n > maxVal) {
        console.error(`Error: --${name} must be in [${minVal}, ${maxVal}] (got "${cleanErrVal(raw)}").`);
        return "ERR";
      }
      return n;
    };

    const maxLtvOpt = parseShipOpt("max-ltv", 20, 80, /%$/);
    if (maxLtvOpt === "ERR") {
      console.error("NOTE: 80.0% is the non-overridable ship mortgage Fleet LTV ceiling.");
      return 1;
    }
    const minAcrOpt = parseShipOpt("min-acr", 115, 250, /%$/);
    if (minAcrOpt === "ERR") {
      console.error("NOTE: 115.0% is the non-overridable Minimum Security Value (VMC / ACR) collateral floor.");
      return 1;
    }
    const minDscrOpt = parseShipOpt("min-dscr", 1, 5, /x$/i);
    if (minDscrOpt === "ERR") {
      console.error("NOTE: 1.00x is the non-overridable Fleet DSCR debt-service break-even floor.");
      return 1;
    }
    const minLiqOpt = parseShipOpt("min-liq-per-vessel", 0.5, 10, /m$/i);
    if (minLiqOpt === "ERR") {
      console.error("NOTE: $0.5M/vessel is the non-overridable maritime minimum free liquidity floor.");
      return 1;
    }
    const maxAgeOpt = parseShipOpt("max-fleet-age", 5, 20, /(?:yrs?|years?)$/i);
    if (maxAgeOpt === "ERR") {
      console.error("NOTE: 20.0 years is the non-overridable commercial fleet obsolescence age ceiling.");
      return 1;
    }
    const maxPosOpt = parseShipOpt("max-poseidon-delta", -10, 15, /%$/, true);
    if (maxPosOpt === "ERR") {
      console.error("NOTE: +15.0% is the non-overridable Poseidon Principles stranded-asset AER alignment ceiling.");
      return 1;
    }

    let matOpt: number | undefined;
    if (flags.has("materiality")) {
      const rawM = String(flags.get("materiality") ?? "").trim();
      if (!/^\+?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(rawM)) {
        console.error(`Error: --materiality must be a non-negative finite number (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      const mVal = Number(rawM);
      if (!Number.isFinite(mVal) || mVal < 0 || mVal > 1e15) {
        console.error(`Error: --materiality must be a finite number in [0, 1e15] (got "${cleanErrVal(rawM)}").`);
        return 1;
      }
      matOpt = mVal;
    }

    for (const sf of ["client", "period", "prepared-by", "reviewer"] as const) {
      if (flags.has(sf) && (typeof flags.get(sf) !== "string" || !String(flags.get(sf)).trim())) {
        console.error(`Error: --${sf} requires a non-empty value.`);
        return 1;
      }
    }

    const rawOutXlsx = flags.get("out-xlsx");
    const rawOutMemo = flags.get("out-memo");
    const outXlsx = typeof rawOutXlsx === "string" ? rawOutXlsx.trim() : undefined;
    const outMemo = typeof rawOutMemo === "string" ? rawOutMemo.trim() : undefined;
    if (typeof rawOutXlsx === "string" && (!outXlsx || !outXlsx.toLowerCase().endsWith(".xlsx") || /^\.xlsx$/i.test(basename(outXlsx)))) {
      console.error(`Error: --out-xlsx must end with .xlsx and have a filename (got "${cleanErrVal(rawOutXlsx)}").`);
      return 1;
    }
    if (typeof rawOutMemo === "string" && (!outMemo || !/\.(?:md|markdown|txt)$/i.test(outMemo) || /^\.(?:md|markdown|txt)$/i.test(basename(outMemo)))) {
      console.error(`Error: --out-memo must end with .md, .markdown, or .txt and have a filename (got "${cleanErrVal(rawOutMemo)}").`);
      return 1;
    }
    const colErr = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (colErr) {
      console.error(`Error: ${cleanErrVal(colErr)}`);
      return 1;
    }
    try {
      if (outXlsx) assertNotOverwritingInputs(outXlsx, [modelPath]);
      if (outMemo) assertNotOverwritingInputs(outMemo, [modelPath]);
    } catch (err) {
      console.error(`Error: ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    let xlsxModel: Parameters<typeof runShippingFleetDebtAudit>[0]["xlsxModel"];
    let pdfModel: Parameters<typeof runShippingFleetDebtAudit>[0]["pdfModel"];
    const mLow = modelPath.toLowerCase();
    try {
      if (mLow.endsWith(".xlsx")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "XLSX");
        xlsxModel = await parseXlsxBytes(b, basename(modelPath));
      } else if (mLow.endsWith(".csv") || mLow.endsWith(".tsv")) {
        const b = readBoundedFile(modelPath, MAX_XLSX_BYTES, "CSV/TSV");
        let txt: string;
        try {
          txt = new TextDecoder("utf-8", { fatal: true }).decode(b);
        } catch {
          console.error("Error: CSV/TSV model is not valid UTF-8.");
          return 1;
        }
        xlsxModel = await parseCsvWorkbook(txt, basename(modelPath));
      } else if (mLow.endsWith(".pdf")) {
        const b = readBoundedFile(modelPath, MAX_PDF_BYTES, "PDF");
        pdfModel = await extractPdfFinancials(b, pdfjs, { fileName: basename(modelPath) });
      } else {
        console.error("Error: input to 'crossfoot shipping' must be an .xlsx, .csv, .tsv, or .pdf Maritime Shipping / Fleet Financing model.");
        return 1;
      }
    } catch (err) {
      console.error(`Error reading '${cleanErrVal(modelPath)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
      return 1;
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")).trim() : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")).trim() : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")).trim() : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")).trim() : undefined,
    };

    const shipReport = runShippingFleetDebtAudit({
      xlsxModel,
      pdfModel,
      options: {
        currency: shipCurrency,
        materiality: matOpt,
        maxLtvPct: maxLtvOpt,
        minAcrPct: minAcrOpt,
        minDscrX: minDscrOpt,
        minLiqPerVesselM: minLiqOpt,
        maxFleetAgeYears: maxAgeOpt,
        maxPoseidonDeltaPct: maxPosOpt,
      },
    });
    const safeMd = renderShippingFleetDebtMarkdown(shipReport, engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "?");
    if (outXlsx) {
      if (shipReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Maritime Shipping Fleet Debt Audit is INCOMPLETE (0 checks); skipping empty --out-xlsx write.");
      } else {
        try {
          writeFileSync(outXlsx, exportShippingFleetDebtAuditXlsx(shipReport, engagement));
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outXlsx)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }
    if (outMemo) {
      if (shipReport.overallStatus === "INCOMPLETE") {
        console.error("WARNING: Maritime Shipping Fleet Debt Audit is INCOMPLETE (0 checks); skipping empty --out-memo write.");
      } else {
        try {
          writeFileSync(outMemo, safeMd, "utf-8");
        } catch (err) {
          console.error(`Error writing '${cleanErrVal(outMemo)}': ${cleanErrVal(err instanceof Error ? err.message : String(err))}`);
          return 1;
        }
      }
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(shipReport, null, 2).replace(
          /[\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g,
          (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, "0")}`,
        ),
      );
    } else {
      for (const w of shipReport.warnings) console.error(`WARNING: ${cleanErrVal(w)}`);
      console.log(safeMd);
    }
    return flags.get("fail-on-red") && (shipReport.failCount > 0 || shipReport.overallStatus === "INCOMPLETE") ? 2 : 0;
  }

  if (cmd === "covenants") {
    const ALLOWED_COV_FLAGS = new Set([
      "covenants",
      "rounding",
      "locale",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-breach",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_COV_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot covenants'.`);
        return 1;
      }
    }
    const docPath = positionals[0];
    const xlsxPath = positionals[1];
    if (!docPath || positionals.length > 2) {
      console.error("Usage: crossfoot covenants <filing.pdf|ixbrl.htm> [model.xlsx|csv] [--covenants <rules.json>] [--out-xlsx <cert.xlsx>] [--out-memo <cert.md>] [--json] [--fail-on-breach]");
      return 1;
    }
    const covRulesPath = flags.get("covenants");
    const inputPaths = [docPath];
    if (xlsxPath) inputPaths.push(xlsxPath);
    if (typeof covRulesPath === "string") inputPaths.push(covRulesPath);

    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, inputPaths);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, inputPaths);
    const covCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (covCol) {
      console.error(`Error: ${covCol}`);
      return 1;
    }

    let customCovenants: CovenantDefinition[] | undefined;
    if (typeof covRulesPath === "string") {
      // RT13-09: Fatal UTF-8 decode + try/catch JSON.parse + full schema validation & 200-rule cap!
      let parsed: unknown;
      try {
        const rawJson = new TextDecoder("utf-8", { fatal: true }).decode(
          readBoundedFile(covRulesPath, 2 * 1024 * 1024, "Covenant rules JSON"),
        );
        parsed = JSON.parse(rawJson) as unknown;
      } catch (err) {
        console.error(`Error: Failed to parse --covenants JSON: ${err instanceof Error ? err.message : String(err)}`);
        return 1;
      }
      if (!Array.isArray(parsed) || parsed.length === 0 || parsed.length > 200) {
        console.error("Error: --covenants JSON must be a non-empty array of 1..200 CovenantDefinition objects.");
        return 1;
      }
      for (const item of parsed) {
        if (!item || typeof item !== "object") {
          console.error("Error: Invalid covenant rule entry in --covenants JSON.");
          return 1;
        }
        const c = item as CovenantDefinition;
        const validNumAliases =
          Array.isArray(c.numeratorAliases) &&
          c.numeratorAliases.length > 0 &&
          c.numeratorAliases.every((a) => typeof a === "string" && a.trim().length > 0);
        const validDenAliases =
          c.denominatorAliases === undefined ||
          (Array.isArray(c.denominatorAliases) &&
            c.denominatorAliases.every((a) => typeof a === "string" && a.trim().length > 0));
        const validBools =
          (c.denominatorIsExpense === undefined || typeof c.denominatorIsExpense === "boolean") &&
          (c.nonPositiveDenominatorBreaches === undefined || typeof c.nonPositiveDenominatorBreaches === "boolean");
        if (
          typeof c.id !== "string" ||
          !c.id.trim() ||
          typeof c.name !== "string" ||
          !c.name.trim() ||
          !validNumAliases ||
          !validDenAliases ||
          !validBools ||
          !["<=", ">=", "<", ">"].includes(c.operator) ||
          typeof c.threshold !== "number" ||
          !Number.isFinite(c.threshold) ||
          Math.abs(c.threshold) >= MAX_COVENANT_THRESHOLD_ABS ||
          !["x", "%", "$"].includes(c.unit)
        ) {
          console.error("Error: Invalid covenant rule entry in --covenants JSON.");
          return 1;
        }
      }
      customCovenants = parsed as CovenantDefinition[];
    }

    const lowerDoc = docPath.toLowerCase();
    const isHtml = lowerDoc.endsWith(".htm") || lowerDoc.endsWith(".html") || lowerDoc.endsWith(".xhtml");
    const docBytes = readBoundedFile(docPath, MAX_PDF_BYTES, isHtml ? "iXBRL filing" : "PDF");
    const pdfModel = isHtml
      ? (
          await parseInlineXbrlBytes(docBytes, basename(docPath), {
            locale: rawLocale,
            roundingMode: rawRounding,
          })
        ).asDocumentModel
      : await extractPdfFinancials(docBytes, pdfjs, {
          fileName: basename(docPath),
          locale: rawLocale,
          roundingMode: rawRounding,
        });

    let report: CrossfootReport | undefined;
    if (xlsxPath) {
      const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
      const xlsxName = basename(xlsxPath);
      const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
      const xlsxModel = isCsv
        ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
        : await parseXlsxBytes(xlsxBytes, xlsxName);
      report = runCrossfootAudit(pdfModel, xlsxModel, {
        roundingMode: rawRounding,
        materialityMicro,
        materialityBps,
      });
    }

    const engagement = {
      clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
      engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
      preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
      reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
    };

    const covReport = evaluateDebtCovenants(pdfModel, {
      covenants: customCovenants ?? DEFAULT_CREDIT_COVENANTS,
      report,
    });

    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportCovenantCertificateXlsx(covReport, engagement));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildCovenantCertificateMarkdown(covReport, engagement), "utf-8");

    if (flags.get("json")) {
      console.log(JSON.stringify(covReport, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      const safeMd = buildCovenantCertificateMarkdown(covReport, engagement).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMd);
    }
    const failOnBreach = Boolean(flags.get("fail-on-breach") || flags.get("fail-on-red"));
    const evaluatedCount = covReport.passCount + covReport.breachCount + covReport.ambiguousCount;
    // RT13-08: Fail closed (exit 2) under --fail-on-breach on breaches, scanned PDFs, or 0 evaluated covenants!
    return failOnBreach && (covReport.breachCount > 0 || covReport.warnings.length > 0 || evaluatedCount === 0) ? 2 : 0;
  }

  if (cmd === "ixbrl") {
    const ALLOWED_IXBRL_FLAGS = new Set([
      "materiality",
      "materiality-bps",
      "rounding",
      "locale",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "out-xlsx",
      "out-memo",
      "out-sarif",
      "out-junit",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_IXBRL_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot ixbrl'.`);
        return 1;
      }
    }
    const ixbrlPath = positionals[0];
    const xlsxPath = positionals[1];
    if (!ixbrlPath || !xlsxPath || positionals.length > 2) {
      console.error("Usage: crossfoot ixbrl <sec_filing.htm> <model.xlsx|csv> [options]");
      return 1;
    }
    const inputPaths = [ixbrlPath, xlsxPath];
    const outFlags = ["out-xlsx", "out-memo", "out-sarif", "out-junit"] as const;
    const outEntries: Array<[string, string | boolean | undefined]> = outFlags.map((k) => [k, flags.get(k)]);
    for (const [, op] of outEntries) {
      if (typeof op === "string") assertNotOverwritingInputs(op, inputPaths);
    }
    const ixCol = findOutputPathCollision(outEntries);
    if (ixCol) {
      console.error(`Error: ${ixCol}`);
      return 1;
    }

    const ixBytes = readBoundedFile(ixbrlPath, 25 * 1024 * 1024, "iXBRL filing");
    const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
    const ixParsed = await parseInlineXbrlBytes(ixBytes, basename(ixbrlPath), {
      locale: rawLocale,
      roundingMode: rawRounding,
    });
    const xlsxName = basename(xlsxPath);
    const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
    const xlsxModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
      : await parseXlsxBytes(xlsxBytes, xlsxName);

    const report = runCrossfootAudit(ixParsed.asDocumentModel, xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
      engagement: {
        clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
        engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
        preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
        reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
      },
    });

    const outXlsx = flags.get("out-xlsx");
    if (typeof outXlsx === "string") {
      writeFileSync(
        outXlsx,
        isZipBinary(xlsxBytes) ? exportSurgicalAuditedXlsx(xlsxBytes, report) : exportAuditedXlsxFromModel(xlsxModel, report),
      );
    }
    const outMemo = flags.get("out-memo");
    if (typeof outMemo === "string") writeFileSync(outMemo, buildExecutiveMemoMarkdown(report), "utf-8");
    const outSarif = flags.get("out-sarif");
    if (typeof outSarif === "string") writeFileSync(outSarif, buildAuditSarif210Json(report), "utf-8");
    const outJunit = flags.get("out-junit");
    if (typeof outJunit === "string") writeFileSync(outJunit, buildAuditJunitXml(report), "utf-8");

    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          {
            ixbrlFacts: ixParsed.facts.length,
            ixbrlTagFindings: ixParsed.tagFindings,
            report,
          },
          (_k, v) => (typeof v === "bigint" ? v.toString() : v),
          2,
        ),
      );
    } else {
      // RT10-12: Strip terminal ANSI/control chars (except \n/\t) before printing untrusted filing labels to stdout!
      const safeMemo = buildExecutiveMemoMarkdown(report).replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "?");
      console.log(safeMemo);
      console.log(
        `\niXBRL Summary: ${ixParsed.facts.length} facts · ${ixParsed.tagFindings.length} tag finding(s) · ${report.summary.redBreaks} RED | ${report.summary.amberReviews} AMBER | ${report.summary.greenVerified} GREEN`,
      );
    }
    const hasRedTag = ixParsed.tagFindings.some((f) => f.severity === "RED");
    const noExtractedFacts = ixParsed.facts.length === 0 || ixParsed.asDocumentModel.allNumericCells.length === 0;
    return flags.get("fail-on-red") && (report.summary.redBreaks > 0 || hasRedTag || noExtractedFacts) ? 2 : 0;
  }

  if (cmd === "pdf-diff") {
    const ALLOWED_PDF_DIFF_FLAGS = new Set([
      "materiality",
      "materiality-bps",
      "rounding",
      "locale",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PDF_DIFF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot pdf-diff'.`);
        return 1;
      }
    }
    const v1Path = positionals[0];
    const v2Path = positionals[1];
    if (!v1Path || !v2Path || positionals.length > 2) {
      console.error("Usage: crossfoot pdf-diff <draft_v1.pdf> <proof_v2.pdf> [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [v1Path, v2Path]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [v1Path, v2Path]);
    const pdfDiffCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pdfDiffCol) {
      console.error(`Error: ${pdfDiffCol}`);
      return 1;
    }

    const b1 = readBoundedFile(v1Path, MAX_PDF_BYTES, `PDF (${v1Path})`);
    const b2 = readBoundedFile(v2Path, MAX_PDF_BYTES, `PDF (${v2Path})`);
    const p1 = await extractPdfFinancials(b1, pdfjs, { fileName: basename(v1Path), locale: rawLocale, roundingMode: rawRounding });
    const p2 = await extractPdfFinancials(b2, pdfjs, { fileName: basename(v2Path), locale: rawLocale, roundingMode: rawRounding });
    const diff = diffPdfFinancials(p1, p2, { materialityMicro, materialityBps });

    // RT6-03: Surface scanned/low-text PDF warnings prominently on stderr!
    for (const w of diff.warnings) console.error(`WARNING: ${w}`);
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportPdfDiffXlsx(diff));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildPdfDiffMarkdown(diff), "utf-8");
    if (flags.get("json")) {
      console.log(JSON.stringify(diff, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      console.log(buildPdfDiffMarkdown(diff));
    }
    return flags.get("fail-on-red") && (diff.summary.redCount > 0 || diff.warnings.length > 0) ? 2 : 0;
  }

  if (cmd === "diff") {
    const ALLOWED_DIFF_FLAGS = new Set([
      "materiality",
      "materiality-bps",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DIFF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot diff'.`);
        return 1;
      }
    }
    const v1Path = positionals[0];
    const v2Path = positionals[1];
    if (!v1Path || !v2Path || positionals.length > 2) {
      console.error("Usage: crossfoot diff <model_v1.xlsx|csv> <model_v2.xlsx|csv> [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [v1Path, v2Path]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [v1Path, v2Path]);
    const diffCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (diffCol) {
      console.error(`Error: ${diffCol}`);
      return 1;
    }

    const parseModelPath = async (p: string) => {
      const b = readBoundedFile(p, MAX_XLSX_BYTES, `Spreadsheet (${p})`);
      const nm = basename(p);
      const isCsv = nm.toLowerCase().endsWith(".csv") || nm.toLowerCase().endsWith(".tsv");
      return isCsv ? parseCsvWorkbook(new TextDecoder("utf-8").decode(b), nm) : parseXlsxBytes(b, nm);
    };
    const priorWb = await parseModelPath(v1Path);
    const curWb = await parseModelPath(v2Path);
    const diff = diffExcelModels(priorWb, curWb, { materialityMicro, materialityBps });

    if (typeof outXlsx === "string") {
      writeFileSync(outXlsx, exportModelDiffXlsx(diff));
    }
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildModelDiffMarkdown(diff), "utf-8");
    }
    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          diff,
          (_k, v) => (typeof v === "bigint" ? v.toString() : v),
          2,
        ),
      );
    } else {
      console.log(buildModelDiffMarkdown(diff));
    }
    return flags.get("fail-on-red") && diff.summary.redCount > 0 ? 2 : 0;
  }

  if (cmd === "binder") {
    // RT4-21: Explicitly reject unsupported flags in `binder` (e.g. `--pdf` silently dropping a PDF!)
    const ALLOWED_BINDER_FLAGS = new Set([
      "xlsx",
      "out-xlsx",
      "out-memo",
      "rounding",
      "materiality",
      "materiality-bps",
      "locale",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BINDER_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot binder'. Pass PDF paths as positional arguments after --xlsx <model.xlsx>.`);
        return 1;
      }
    }

    const xlsxPath = String(flags.get("xlsx") ?? "");
    const pdfPaths = positionals;
    if (!xlsxPath || pdfPaths.length < 1) {
      console.error("Usage: crossfoot binder --xlsx <model.xlsx> <pdf1.pdf> [pdf2.pdf ...] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const MAX_BINDER_PDFS = 25;
    if (pdfPaths.length > MAX_BINDER_PDFS) {
      console.error(`Binder PDF count (${pdfPaths.length}) exceeds maximum safety limit (${MAX_BINDER_PDFS}).`);
      return 1;
    }
    const inputPaths = [xlsxPath, ...pdfPaths];
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    // RT31-18: Reject bare boolean `--out-xlsx` / `--out-memo` without a path!
    if (flags.has("out-xlsx") && (typeof outXlsx !== "string" || !outXlsx.trim())) {
      console.error("Error: --out-xlsx requires a file path.");
      return 1;
    }
    if (flags.has("out-memo") && (typeof outMemo !== "string" || !outMemo.trim())) {
      console.error("Error: --out-memo requires a file path.");
      return 1;
    }
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, inputPaths);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, inputPaths);
    const binderCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (binderCol) {
      console.error(`Error: ${binderCol}`);
      return 1;
    }

    const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
    const xlsxName = basename(xlsxPath);
    const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
    const xlsxModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
      : await parseXlsxBytes(xlsxBytes, xlsxName);

    // RT4-21: Disambiguate duplicate basenames (e.g. `v1/report.pdf` vs `v2/report.pdf`)!
    const baseCounts = new Map<string, number>();
    for (const pp of pdfPaths) {
      const b = basename(pp);
      baseCounts.set(b, (baseCounts.get(b) ?? 0) + 1);
    }
    const usedNames = new Set<string>();
    const disambiguateName = (pp: string): string => {
      const b = basename(pp);
      if ((baseCounts.get(b) ?? 0) <= 1 && !usedNames.has(b)) {
        usedNames.add(b);
        return b;
      }
      const parts = pp.replace(/\\/g, "/").split("/").filter(Boolean);
      let cand = parts.length >= 2 ? `${parts[parts.length - 2]}/${b}` : b;
      let idx = 2;
      while (usedNames.has(cand)) {
        cand = `${parts.length >= 2 ? `${parts[parts.length - 2]}/` : ""}${b} (#${idx++})`;
      }
      usedNames.add(cand);
      return cand;
    };

    const pdfModels = [];
    for (const pp of pdfPaths) {
      const pb = readBoundedFile(pp, MAX_PDF_BYTES, `PDF (${pp})`);
      pdfModels.push(
        await extractPdfFinancials(pb, pdfjs, {
          fileName: disambiguateName(pp),
          locale: rawLocale,
          roundingMode: rawRounding,
        }),
      );
    }

    const binder = runBinderAudit(pdfModels, xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
      engagement: {
        clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
        engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
        preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
        reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
      },
    });

    if (typeof outXlsx === "string") {
      // RT4-21: Support CSV/TSV master workbooks cleanly via exportBinderAuditedXlsxFromModel!
      const outBytes = isZipBinary(xlsxBytes)
        ? exportBinderAuditedXlsx(xlsxBytes, binder)
        : exportBinderAuditedXlsxFromModel(xlsxModel, binder);
      writeFileSync(outXlsx, outBytes);
    }
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildBinderMemoMarkdown(binder), "utf-8");
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          binder,
          (_k, v) => (typeof v === "bigint" ? v.toString() : v),
          2,
        ),
      );
    } else {
      console.log(buildBinderMemoMarkdown(binder));
    }
    return flags.get("fail-on-red") && binder.summary.totalRedBreaks > 0 ? 2 : 0;
  }

  if (cmd === "rollover") {
    const priorPdfPath = String(flags.get("prior-pdf") ?? "");
    const priorXlsxPath = String(flags.get("prior-xlsx") ?? "");
    const curPdfPath = String(flags.get("pdf") ?? "");
    const curXlsxPath = String(flags.get("xlsx") ?? "");
    if (!priorPdfPath || !priorXlsxPath || !curPdfPath || !curXlsxPath) {
      console.error("Usage: crossfoot rollover --prior-pdf <p1> --prior-xlsx <x1> --pdf <p2> --xlsx <x2>");
      return 1;
    }
    const priorIn = await ingestFiles(priorPdfPath, priorXlsxPath, rawLocale, rawRounding);
    const curIn = await ingestFiles(curPdfPath, curXlsxPath, rawLocale, rawRounding);
    const priorRep = runCrossfootAudit(priorIn.pdfModel, priorIn.xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
    });
    const curRep = runCrossfootAudit(curIn.pdfModel, curIn.xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
    });
    const diff = computeRolloverDiff(priorRep, curRep);
    if (flags.get("json")) {
      console.log(JSON.stringify(diff, null, 2));
    } else {
      console.log(`Crossfoot Rollover Diff (${diff.priorPackName} -> ${diff.currentPackName}): ${diff.items.length} change(s)`);
      for (const item of diff.items) {
        console.log(`  [${item.severity}] [${item.kind}] ${item.label}: ${item.priorSummary} -> ${item.currentSummary}`);
      }
    }
    return flags.get("fail-on-red") && diff.items.some((i) => i.severity === "RED") ? 2 : 0;
  }

  if (cmd === "audit") {
    const pdfPath = positionals[0] ?? String(flags.get("pdf") ?? "");
    const xlsxPath = positionals[1] ?? String(flags.get("xlsx") ?? "");
    if (!pdfPath || !xlsxPath) {
      console.error("Usage: crossfoot audit <pdf-path> <xlsx-or-csv-path> [options]");
      return 1;
    }

    const inputPaths = [pdfPath, xlsxPath];
    let recipe;
    const recipePath = flags.get("recipe");
    if (typeof recipePath === "string") {
      inputPaths.push(recipePath);
      const parsed = parseMappingRecipeJson(readFileSync(recipePath, "utf-8"));
      if (!parsed) {
        console.error(`Invalid Crossfoot Mapping Recipe JSON at ${recipePath}`);
        return 1;
      }
      recipe = parsed;
    }

    const outputFlagNames = [
      "out-xlsx",
      "out-pdf",
      "out-html",
      "out-memo",
      "out-signoffs",
      "out-bundle",
      "out-sarif",
      "out-junit",
      "out-enc",
      "key-out",
    ] as const;
    const outputEntries: Array<[string, string | boolean | undefined]> = outputFlagNames.map((k) => [k, flags.get(k)]);
    for (const [, op] of outputEntries) {
      if (typeof op === "string") assertNotOverwritingInputs(op, inputPaths);
    }
    const auditCol = findOutputPathCollision(outputEntries);
    if (auditCol) {
      console.error(`Error: ${auditCol}`);
      return 1;
    }

    const { pdfBytes, xlsxBytes, pdfModel, xlsxModel } = await ingestFiles(
      pdfPath,
      xlsxPath,
      rawLocale,
      rawRounding,
    );

    const report = runCrossfootAudit(pdfModel, xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
      recipe,
      engagement: {
        clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
        engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
        preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
        reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
      },
    });

    // RT7-10: Cache generated audited XLSX & tickmarked PDF so --out-bundle reuses exact bytes!
    let cachedAuditedXlsx: Uint8Array | undefined;
    const getAuditedXlsx = (): Uint8Array => {
      if (!cachedAuditedXlsx) {
        cachedAuditedXlsx = isZipBinary(xlsxBytes)
          ? exportSurgicalAuditedXlsx(xlsxBytes, report)
          : exportAuditedXlsxFromModel(xlsxModel, report);
      }
      return cachedAuditedXlsx;
    };

    let cachedTickmarkedPdf: Uint8Array | undefined;
    const getTickmarkedPdf = async (): Promise<Uint8Array> => {
      if (!cachedTickmarkedPdf) {
        cachedTickmarkedPdf = await exportTickmarkedPdf(pdfBytes, report);
      }
      return cachedTickmarkedPdf;
    };

    const outXlsx = flags.get("out-xlsx");
    if (typeof outXlsx === "string") {
      writeFileSync(outXlsx, getAuditedXlsx());
    }

    const outPdf = flags.get("out-pdf");
    if (typeof outPdf === "string") {
      writeFileSync(outPdf, await getTickmarkedPdf());
    }

    const outHtml = flags.get("out-html");
    if (typeof outHtml === "string") {
      writeFileSync(outHtml, buildOfflineReviewerHtml(report), "utf-8");
    }

    const outMemo = flags.get("out-memo");
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildExecutiveMemoMarkdown(report), "utf-8");
    }
    const outSignOffs = flags.get("out-signoffs");
    if (typeof outSignOffs === "string") {
      writeFileSync(outSignOffs, buildSignOffLedgerCsv(report), "utf-8");
    }
    const outSarif = flags.get("out-sarif");
    if (typeof outSarif === "string") {
      writeFileSync(outSarif, buildAuditSarif210Json(report), "utf-8");
    }
    const outJunit = flags.get("out-junit");
    if (typeof outJunit === "string") {
      writeFileSync(outJunit, buildAuditJunitXml(report), "utf-8");
    }
    const outBundle = flags.get("out-bundle");
    if (typeof outBundle === "string") {
      const bundle = await buildAuditWorkpaperBundleZip({
        report,
        auditedXlsxBytes: getAuditedXlsx(),
        tickmarkedPdfBytes: await getTickmarkedPdf(),
        recipe,
      });
      writeFileSync(outBundle, bundle.zipBytes);
    }

    const outEnc = flags.get("out-enc");
    if (typeof outEnc === "string") {
      const enc = await encryptWorkpaperPack(report);
      writeFileSync(outEnc, enc.fileBytes);
      const keyOut = flags.get("key-out");
      if (typeof keyOut === "string") {
        // RT3-12: Write key to restricted 0600 file!
        writeFileSync(keyOut, enc.keyFragment + "\n", { encoding: "utf-8", mode: 0o600 });
      } else {
        // RT3-12: Always emit key strictly to stderr (NEVER mixed into stdout Markdown or dropped under --json!)
        console.error(`Crossfoot AES-256-GCM Pack Key (share out-of-band): ${enc.keyFragment}`);
      }
    }

    if (flags.get("json")) {
      console.log(serializeReportJson(report));
    } else {
      console.log(buildExecutiveMemoMarkdown(report));
      console.log(
        `\nSummary: ${report.summary.redBreaks} RED | ${report.summary.amberReviews} AMBER | ${report.summary.greenVerified} GREEN | Variance: ${formatMicroMoney(report.summary.totalMaterialVarianceMicro)} (${report.elapsedMs}ms)`,
      );
    }

    if (flags.get("fail-on-red") && report.summary.redBreaks > 0) {
      return 2;
    }
    return 0;
  }

  console.error(`Unknown command '${cmd}'. Run 'crossfoot --help'.`);
  return 1;
}

if (import.meta.main) {
  runCli(process.argv.slice(2))
    .then((code) => {
      process.exit(code);
    })
    .catch((err) => {
      const msg = (err instanceof Error ? err.message : String(err)).replace(/[\x00-\x1f\x7f-\x9f]/g, "?");
      console.error(`Crossfoot CLI error: ${msg}`);
      process.exit(1);
    });
}
