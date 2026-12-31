/**
 * Crossfoot v12.1.0 — 99-Pillar Institutional M&A / QoE & Investment Committee (IC) Deal-Room Diligence Suite! (1,340 CANONICAL EXCEL FUNCTIONS!)
 *
 * Orchestrates ALL 99 deterministic Crossfoot financial verification engines in a single zero-upload pass (weights sum = 100%: 1×2% + 98×1% = 100% EXACT!).
 *  1. Core Excel AST Formula Verification Pillar (2% × 1 = 2%)
 *  2..92. Institutional Accounting, Valuation & Vertical Sector Pillars (1% each × 91 = 91%, incl. 36. DOT Form 41 / IATA Aviation through 91. Railcar/Intermodal/Ports and 92. Clinical Diagnostics, Reference Labs & Molecular Oncology!)
 * 93..99. Cross-Cutting Financial & Forensic Pillars (1% each × 7 = 7%: ASC 830 FX, SaaS ARR/NDR, Cap Table/ASC 260, Working Capital KPIs, Debt Covenants, Benford Forensics, Multi-Period Variance Bridge)
 * (Total weights = 1×2% + 98×1% = 100% EXACT!)
 *
 * Produces:
 *  - Weighted Composite Institutional Diligence Score (`0..100`, Grade `A+..F`) scoring ONLY applicable pillars
 *    with actual data coverage (zero artificial penalty for absent optional modules!)
 *  - Unified, severity-ranked Executive Red-Flag Register (`CRITICAL`, `HIGH`, `MEDIUM`, `LOW`) with clickable Excel cell refs
 *  - Investment Committee Executive Memo Markdown (`buildDealRoomMemoMarkdown`)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";
import { runThreeStatementModelAudit, type ThreeStatementAuditReport } from "./modelAudit.ts";
import { runValuationAudit, type ValuationAuditReport } from "./valuation.ts";
import { runFxTranslationAudit, type FxAuditOptions, type FxTranslationAuditReport } from "./fx.ts";
import { computeWorkingCapitalAndKpis, type KpiBenchmarkReport } from "./kpis.ts";
import {
  DEFAULT_CREDIT_COVENANTS,
  evaluateDebtCovenants,
  type CovenantComplianceReport,
  type CovenantDefinition,
} from "./covenants.ts";
import { runForensicAudit, type ForensicAuditReport } from "./forensics.ts";
import { computePeriodVarianceBridge, type PeriodVarianceBridgeReport } from "./variance.ts";
import { runSaasCohortAudit, type SaasCohortAuditReport } from "./saasCohort.ts";
import { runCapTableAudit, type CapTableAuditReport } from "./capTable.ts";
import { runDebtScheduleAudit, type DebtScheduleAuditReport } from "./debtSchedule.ts";
import { runMergerModelAudit, type MergerAuditReport } from "./mergerAudit.ts";
import { runLeaseAudit, type LeaseAuditReport } from "./leaseAudit.ts";
import { runRevRecAudit, type RevRecAuditReport } from "./revRecAudit.ts";
import { runTaxProvisionAudit, type TaxProvisionAuditReport } from "./taxProvisionAudit.ts";
import { runSbcAudit, type SbcAuditReport } from "./sbcAudit.ts";
import { runFixedAssetsAudit, type FixedAssetsAuditReport } from "./fixedAssetsAudit.ts";
import { runInventoryAudit, type InventoryAuditReport } from "./inventoryAudit.ts";
import { runCeclAudit, type CeclAuditReport } from "./ceclAudit.ts";
import { runPensionAudit, type PensionAuditReport } from "./pensionAudit.ts";
import { runGoodwillAudit, type GoodwillAuditReport } from "./goodwillAudit.ts";
import { parsePureTemporalPeriod, runHedgeAudit, type HedgeAuditReport } from "./hedgeAudit.ts";
import { runSegmentAudit, type SegmentAuditReport } from "./segmentAudit.ts";
import { runProvisionAudit, type ProvisionAuditReport } from "./provisionAudit.ts";
import { runConsolidationAudit, type ConsolidationAuditReport } from "./consolidationAudit.ts";
import { runCashFlowAudit, type CashFlowAuditReport } from "./cashFlowAudit.ts";
import { runEquityAudit, type EquityAuditReport } from "./equityAudit.ts";
import { runFairValueAudit, type FairValueAuditReport } from "./fairValueAudit.ts";
import { runDebtAmortAudit, type DebtAmortAuditReport } from "./debtAmortAudit.ts";
import { runDiscontinuedOpsAudit, type DiscOpsAuditReport } from "./discontinuedOpsAudit.ts";
import { runConvertibleDebtAudit, type ConvertibleDebtAuditReport } from "./convertibleDebtAudit.ts";
import { runCapitalizedInterestAudit, type CapIntAuditReport } from "./capitalizedInterestAudit.ts";
import { runSoftwareCapAudit, type SoftwareCapAuditReport } from "./softwareCapAudit.ts";
import { runSecuritizationAudit, type SecuritizationAuditReport } from "./securitizationAudit.ts";
import { runGovGrantsAudit, type GovGrantAuditReport } from "./govGrantsAudit.ts";
import { runSecuritiesAudit, type SecuritiesAuditReport } from "./securitiesAudit.ts";
import { runSaleLeasebackAudit, type SlbAuditReport } from "./saleLeasebackAudit.ts";
import { runInsuranceAudit, type InsuranceAuditReport } from "./insuranceAudit.ts";
import { runFundNavAudit, type FundNavAuditReport } from "./fundNavAudit.ts";
import { runExtractiveAudit, volumeUnitToBase, type ExtractiveAuditReport } from "./extractiveAudit.ts";
import { runReitFfoAudit, type ReitAuditReport } from "./reitFfoAudit.ts";
import { runBankCapitalAudit, type BankAuditReport } from "./bankCapitalAudit.ts";
import { runAirlineFleetAudit, type AirlineAuditReport } from "./airlineFleetAudit.ts";
import { runTelecomSubAudit, type TelecomAuditReport } from "./telecomSubAudit.ts";
import { runRetailHospitalityAudit, type RetailAuditReport } from "./retailHospitalityAudit.ts";
import { runUtilityRateBaseAudit, type UtilityAuditReport } from "./utilityRateBaseAudit.ts";
import { runPharmaPipelineAudit, type PharmaAuditReport } from "./pharmaPipelineAudit.ts";
import { runSemiconductorAiInfraAudit, type SemiAuditReport } from "./semiconductorAiInfraAudit.ts";
import { runAutoEvOemAudit, type AutoAuditReport } from "./autoEvOemAudit.ts";
import { runDefenseAeroAudit, type DefenseAuditReport } from "./defenseAeroAudit.ts";
import { runShippingLogisticsAudit, formatLogisticsMoney, type LogisticsAuditReport } from "./shippingLogisticsAudit.ts";
import { runPaymentsFintechAudit, formatPaymentsMoney, type PaymentsAuditReport } from "./paymentsFintechAudit.ts";
import { runMediaAdtechAudit, formatMediaMoney, type MediaAuditReport } from "./mediaAdtechAudit.ts";
import { runHealthcareHospitalAudit, formatHealthcareMoney, type HealthcareAuditReport } from "./healthcareHospitalAudit.ts";
import { runAgriCpgAudit, formatAgriCpgMoney, type AgriCpgAuditReport } from "./agriCpgAudit.ts";
import { runIndustrialEquipAudit, type IndEquipAuditReport } from "./industrialEquipAudit.ts";
import { runWealthBrokerageAudit, type WealthAuditReport } from "./wealthBrokerageAudit.ts";
import { runChemRefiningAudit, type ChemAuditReport } from "./chemRefiningAudit.ts";
import { runMarketplaceGigAudit, type MarketplaceAuditReport } from "./marketplaceGigAudit.ts";
import { runSportsEntertainmentAudit, formatEntUnitMoney, type EntAuditReport } from "./sportsEntertainmentAudit.ts";
import { runStaffingConsultingAudit, formatProUnitMoney, type ProAuditReport } from "./staffingConsultingAudit.ts";
import { runWasteEnvAudit, formatWasteUnitMoney, type WasteAuditReport } from "./wasteEnvAudit.ts";
import { runEdtechEduAudit, formatEduUnitMoney, type EduAuditReport } from "./edtechEduAudit.ts";
import { runCloudCyberAiAudit, type CloudAuditReport } from "./cloudCyberAiAudit.ts";
import { runConsumerLendingAudit, type LendAuditReport } from "./consumerLendingAudit.ts";
import { runDataCenterInfraAudit, type DcAuditReport } from "./dataCenterInfraAudit.ts";
import { runPrivateCreditBdcAudit, type BdcAuditReport } from "./privateCreditBdcAudit.ts";
import { runCleanEnergyAudit, type CleanEnergyAuditReport } from "./cleanEnergyAudit.ts";
import { runLifeSciencesCroAudit, type LifeSciAuditReport } from "./lifeSciencesCroAudit.ts";
import { runEquipmentLessorAudit, type LessorAuditReport } from "./equipmentLessorAudit.ts";
import { runPackagingContainersAudit, type PkgAuditReport } from "./packagingContainersAudit.ts";
import { runHomebuilderAudit, type HbAuditReport } from "./homebuilderAudit.ts";
import { runLuxuryApparelAudit, type LuxAuditReport } from "./luxuryApparelAudit.ts";
import { runRestaurantQsrAudit, type QsrAuditReport } from "./restaurantQsrAudit.ts";
import { runGroceryPharmacyAudit, type GrocAuditReport } from "./groceryPharmacyAudit.ts";
import { runAutoDealershipAudit, type AutoDlrAuditReport } from "./autoDealershipAudit.ts";
import { runInfoServicesRatingsAudit, type InfoSvcAuditReport } from "./infoServicesRatingsAudit.ts";
import { runExchangesMarketInfraAudit, type ExchAuditReport } from "./exchangesMarketInfraAudit.ts";
import { runMedtechDevicesAudit, type MedtechAuditReport } from "./medtechDevicesAudit.ts";
import { runEpcConstructionAggregatesAudit, type EpcAuditReport } from "./epcConstructionAggregatesAudit.ts";
import { runInsuranceBrokersMgaAudit, type BrokerAuditReport } from "./insuranceBrokersMgaAudit.ts";
import { runTransportInfraConcessionsAudit, type InfraAuditReport } from "./transportInfraConcessionsAudit.ts";
import { runMiningMetalsRoyaltiesAudit, formatMiningCurrencySymbol, type MiningAuditReport } from "./miningMetalsRoyaltiesAudit.ts";
import { runSpecialtyDistributionAudit, formatDistributionMoney, type DistributionAuditReport } from "./specialtyDistributionAudit.ts";
import { runLifeAnnuityReinsuranceAudit, formatLifeAnnuityMoney, type LifeAnnuityAuditReport } from "./lifeAnnuityReinsuranceAudit.ts";
import { runTimberForestryLumberAudit, formatTimberMoney, formatTimberAcres, type TimberForestryAuditReport } from "./timberForestryLumberAudit.ts";
import { runOilfieldServicesDrillingAudit, formatOfsMoney, formatOfsCurrencySymbol, type OfsDrillingAuditReport } from "./oilfieldServicesDrillingAudit.ts";
import { runSelfStorageColdStorageReitAudit, formatStorageMoney, formatStorageCurrencySymbol, type StorageReitAuditReport } from "./selfStorageColdStorageReitAudit.ts";
import { runHomeImprovementHardlinesAudit, formatHomeImpMoney, formatHomeImpCurrencySymbol, type HomeImpAuditReport } from "./homeImprovementHardwareRetailAudit.ts";
import { runAerospaceMroEnginesAudit, formatAeroMroMoney, type AeroMroAuditReport } from "./aerospaceMroEnginesAudit.ts";
import { runIndustrialGasesSpecialtyMaterialsAudit, formatIndGasMoney, type IndGasAuditReport } from "./industrialGasesSpecialtyMaterialsAudit.ts";
import { runTicInspectionLabsAudit, formatTicMoney, type TicAuditReport } from "./ticInspectionLabsAudit.ts";
import { runBuildingSystemsAudit, formatBldgSysMoney, type BldgSysAuditReport } from "./buildingSystemsElevatorsHvacAudit.ts";
import { runWaterUtilitiesAudit, formatWaterMoney, type WaterAuditReport } from "./waterUtilitiesTreatmentAudit.ts";
import { runSpaceSatellitesAudit, formatSpaceMoney, type SpaceAuditReport } from "./spaceSatellitesGeospatialAudit.ts";
import { runCybersecurityObservabilityAudit, formatCyberMoney, type CyberAuditReport } from "./cybersecurityObservabilityAudit.ts";
import { runHospitalityCruiseResortsAudit, formatHospMoney, type HospAuditReport } from "./hospitalityResortsCruiseGamingAudit.ts";
import { runRailcarIntermodalTerminalsAudit, formatRailMoney, type RailAuditReport } from "./railcarIntermodalTerminalsAudit.ts";
import { runClinicalDiagnosticsLabsAudit, formatDiagMoney, type DiagAuditReport } from "./clinicalDiagnosticsLabsAudit.ts";
import { runNuclearPowerStorageAudit, formatNucMoney, type NucAuditReport } from "./nuclearPowerStorageAudit.ts";
import { runCrossPillarConsistencyAudit, type CrossPillarConsistencyReport } from "./crossPillarConsistency.ts";

export type DiligencePillarId =
  | "EXCEL_AST"
  | "THREE_STATEMENT"
  | "VALUATION_DCF"
  | "DEBT_SCHEDULE"
  | "MERGER_PPA"
  | "LEASE_ASC842"
  | "REV_REC_ASC606"
  | "TAX_ASC740"
  | "SBC_ASC718"
  | "PPE_ASC360"
  | "INVENTORY_ASC330"
  | "CECL_ASC326"
  | "PENSION_ASC715"
  | "GOODWILL_ASC350"
  | "HEDGE_ASC815"
  | "SEGMENT_ASC280"
  | "PROVISIONS_ASC410"
  | "CONSOLIDATION_ASC810"
  | "CASHFLOW_ASC230"
  | "EQUITY_ASC505"
  | "FAIRVALUE_ASC820"
  | "DEBT_AMORT_ASC835"
  | "DISC_OPS_ASC205"
  | "CONVERTIBLE_ASC470"
  | "CAP_INTEREST_ASC835"
  | "SOFTWARE_CAP_ASC350"
  | "SECURITIZATION_ASC860"
  | "GOV_GRANTS_ASC832"
  | "SECURITIES_ASC320"
  | "SALE_LEASEBACK_ASC842"
  | "INSURANCE_ASC944"
  | "FUND_NAV_ASC946"
  | "EXTRACTIVE_ASC932"
  | "REIT_NAREIT_FFO"
  | "BANK_BASEL3_CAPITAL"
  | "AIRLINE_FLEET_ECONOMICS"
  | "TELECOM_SUBSCRIBER_ECONOMICS"
  | "RETAIL_HOSPITALITY_UNIT_ECON"
  | "UTILITY_RATE_BASE"
  | "PHARMA_PIPELINE_ECON"
  | "SEMICONDUCTOR_AI_INFRA"
  | "AUTO_EV_OEM_ECON"
  | "DEFENSE_AERO_CONTRACTS"
  | "SHIPPING_LOGISTICS"
  | "PAYMENTS_FINTECH"
  | "MEDIA_ADTECH"
  | "HEALTHCARE_HOSPITAL_PAYER"
  | "AGRI_CPG_ECON"
  | "INDUSTRIAL_EQUIP_MRO"
  | "WEALTH_BROKERAGE"
  | "CHEM_REFINING_MATERIALS"
  | "MARKETPLACE_GIG_ECON"
  | "SPORTS_ENTERTAINMENT_VENUE"
  | "STAFFING_CONSULTING_PRO"
  | "WASTE_ENV_CIRCULAR"
  | "EDTECH_HIGHER_ED"
  | "CLOUD_CYBER_AI"
  | "CONSUMER_LENDING_BNPL"
  | "DATA_CENTER_DIGITAL_INFRA"
  | "PRIVATE_CREDIT_BDC"
  | "CLEAN_ENERGY_RENEWABLES"
  | "LIFE_SCIENCES_CRO_CDMO"
  | "EQUIPMENT_LESSOR_FLEET"
  | "PACKAGING_PAPER_CONTAINERS"
  | "HOMEBUILDER_RESIDENTIAL"
  | "LUXURY_APPAREL_BRANDS"
  | "RESTAURANT_QSR_FRANCHISE"
  | "GROCERY_PHARMACY_CLUBS"
  | "AUTO_DEALERSHIPS_AFTERMARKET"
  | "INFO_SERVICES_RATINGS"
  | "EXCHANGES_MARKET_INFRA"
  | "MEDTECH_DEVICES_DIAG"
  | "EPC_CONSTRUCTION_AGGREGATES"
  | "INSURANCE_BROKERS_MGA"
  | "AIRPORTS_TOLLROADS_INFRA"
  | "MINING_METALS_ROYALTIES"
  | "SPECIALTY_DISTRIBUTION_WHOLESALE"
  | "LIFE_ANNUITY_REINSURANCE"
  | "TIMBER_FORESTRY_REITS"
  | "OILFIELD_SERVICES_DRILLING"
  | "SELF_STORAGE_COLD_REITS"
  | "HOME_IMPROVEMENT_HARDLINES"
  | "AEROSPACE_MRO_ENGINES"
  | "SPECIALTY_CHEMICALS_GASES"
  | "TIC_INSPECTION_LABS"
  | "BUILDING_SYSTEMS_HVAC"
  | "WATER_UTILITIES_TREATMENT"
  | "SPACE_SATELLITES_GEOSPATIAL"
  | "CYBERSECURITY_OBSERVABILITY"
  | "HOSPITALITY_CRUISE_RESORTS"
  | "RAILCAR_INTERMODAL_TERMINALS"
  | "CLINICAL_DIAGNOSTICS_LABS"
  | "NUCLEAR_POWER_STORAGE"
  | "FX_TRANSLATION"
  | "SAAS_COHORT"
  | "CAP_TABLE"
  | "WORKING_CAPITAL_KPIS"
  | "DEBT_COVENANTS"
  | "BENFORD_FORENSICS"
  | "VARIANCE_BRIDGE";

export type DiligencePillarStatus = "PASS" | "WARNING" | "FAIL" | "NOT_APPLICABLE";

export type RedFlagPriority = "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";

export interface DealRoomCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DiligencePillarSummary {
  id: DiligencePillarId;
  name: string;
  status: DiligencePillarStatus;
  score: number | null; // 0..100 when applicable, null when NOT_APPLICABLE
  weight: number;
  passCount: number;
  warningCount: number;
  failCount: number;
  headline: string;
}

export interface ExecutiveRedFlag {
  id: string;
  pillar: DiligencePillarId;
  pillarName: string;
  priority: RedFlagPriority;
  severity: AuditSeverity;
  title: string;
  detail: string;
  refs: DealRoomCellRef[];
}

export interface DealRoomDiligenceReport {
  sourceName: string;
  evaluatedAtIso: string;
  compositeScore: number; // 0..100
  grade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
  overallVerdict: "IC_READY" | "REVIEW_REQUIRED" | "HOLD_CRITICAL_BREAKS" | "INSUFFICIENT_DATA";
  applicablePillarCount: number;
  pillars: DiligencePillarSummary[];
  redFlags: ExecutiveRedFlag[];
  criticalCount: number;
  highCount: number;
  mediumCount: number;
  // Full underlying pillar reports for drill-down & multi-tab export
  modelAudit?: ThreeStatementAuditReport;
  valuation?: ValuationAuditReport;
  debtSchedule?: DebtScheduleAuditReport;
  mergerPpa?: MergerAuditReport;
  leaseAudit?: LeaseAuditReport;
  revRecAudit?: RevRecAuditReport;
  taxAudit?: TaxProvisionAuditReport;
  sbcAudit?: SbcAuditReport;
  fixedAssetsAudit?: FixedAssetsAuditReport;
  inventoryAudit?: InventoryAuditReport;
  ceclAudit?: CeclAuditReport;
  pensionAudit?: PensionAuditReport;
  goodwillAudit?: GoodwillAuditReport;
  hedgeAudit?: HedgeAuditReport;
  segmentAudit?: SegmentAuditReport;
  provisionAudit?: ProvisionAuditReport;
  consolidationAudit?: ConsolidationAuditReport;
  cashFlowAudit?: CashFlowAuditReport;
  equityAudit?: EquityAuditReport;
  fairValueAudit?: FairValueAuditReport;
  debtAmortAudit?: DebtAmortAuditReport;
  discOpsAudit?: DiscOpsAuditReport;
  convertibleDebtAudit?: ConvertibleDebtAuditReport;
  capitalizedInterestAudit?: CapIntAuditReport;
  softwareCapAudit?: SoftwareCapAuditReport;
  securitizationAudit?: SecuritizationAuditReport;
  govGrantsAudit?: GovGrantAuditReport;
  securitiesAudit?: SecuritiesAuditReport;
  saleLeasebackAudit?: SlbAuditReport;
  insuranceAudit?: InsuranceAuditReport;
  fundNavAudit?: FundNavAuditReport;
  extractiveAudit?: ExtractiveAuditReport;
  reitAudit?: ReitAuditReport;
  bankAudit?: BankAuditReport;
  airlineAudit?: AirlineAuditReport;
  telecomAudit?: TelecomAuditReport;
  retailAudit?: RetailAuditReport;
  utilityAudit?: UtilityAuditReport;
  pharmaAudit?: PharmaAuditReport;
  semiAudit?: SemiAuditReport;
  autoAudit?: AutoAuditReport;
  defenseAudit?: DefenseAuditReport;
  logisticsAudit?: LogisticsAuditReport;
  paymentsAudit?: PaymentsAuditReport;
  mediaAudit?: MediaAuditReport;
  healthcareAudit?: HealthcareAuditReport;
  agriCpgAudit?: AgriCpgAuditReport;
  industrialAudit?: IndEquipAuditReport;
  wealthAudit?: WealthAuditReport;
  chemAudit?: ChemAuditReport;
  marketplaceAudit?: MarketplaceAuditReport;
  entertainmentAudit?: EntAuditReport;
  consultingAudit?: ProAuditReport;
  wasteAudit?: WasteAuditReport;
  edtechAudit?: EduAuditReport;
  cloudAudit?: CloudAuditReport;
  lendingAudit?: LendAuditReport;
  dataCenterAudit?: DcAuditReport;
  privateCreditAudit?: BdcAuditReport;
  cleanEnergyAudit?: CleanEnergyAuditReport;
  lifeSciencesAudit?: LifeSciAuditReport;
  equipmentLessorAudit?: LessorAuditReport;
  packagingAudit?: PkgAuditReport;
  homebuilderAudit?: HbAuditReport;
  luxuryApparelAudit?: LuxAuditReport;
  restaurantQsrAudit?: QsrAuditReport;
  groceryPharmacyAudit?: GrocAuditReport;
  autoDealershipAudit?: AutoDlrAuditReport;
  infoServicesRatingsAudit?: InfoSvcAuditReport;
  exchangesMarketInfraAudit?: ExchAuditReport;
  medtechDevicesAudit?: MedtechAuditReport;
  epcConstructionAudit?: EpcAuditReport;
  insuranceBrokerAudit?: BrokerAuditReport;
  transportInfraAudit?: InfraAuditReport;
  miningMetalsAudit?: MiningAuditReport;
  distributionAudit?: DistributionAuditReport;
  lifeAnnuityAudit?: LifeAnnuityAuditReport;
  timberForestryAudit?: TimberForestryAuditReport;
  ofsDrillingAudit?: OfsDrillingAuditReport;
  storageReitAudit?: StorageReitAuditReport;
  homeImpAudit?: HomeImpAuditReport;
  aeroMroAudit?: AeroMroAuditReport;
  indGasAudit?: IndGasAuditReport;
  ticAudit?: TicAuditReport;
  bldgSysAudit?: BldgSysAuditReport;
  waterAudit?: WaterAuditReport;
  spaceAudit?: SpaceAuditReport;
  cyberAudit?: CyberAuditReport;
  hospAudit?: HospAuditReport;
  railAudit?: RailAuditReport;
  diagAudit?: DiagAuditReport;
  nucAudit?: NucAuditReport;
  fx?: FxTranslationAuditReport;
  saas?: SaasCohortAuditReport;
  capTable?: CapTableAuditReport;
  kpis?: KpiBenchmarkReport;
  covenants?: CovenantComplianceReport;
  forensics?: ForensicAuditReport;
  variance?: PeriodVarianceBridgeReport;
  crossPillarConsistency?: CrossPillarConsistencyReport;
  warnings: string[];
}

export interface DealRoomOptions {
  period?: string;
  priorPeriod?: string;
  currentPeriod?: string;
  materiality?: number;
  /** RT20-17: Optional exact micro-unit tolerance for 3-Statement audit (preserves Web Studio $0 exact match parity). */
  toleranceMicro?: bigint;
  covenants?: CovenantDefinition[];
  fxOptions?: FxAuditOptions;
}

function scoreToGrade(score: number, hasApplicable: boolean): DealRoomDiligenceReport["grade"] {
  if (!hasApplicable) return "N/A";
  if (score >= 95) return "A+";
  if (score >= 88) return "A";
  if (score >= 78) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

function priorityRank(p: RedFlagPriority): number {
  if (p === "CRITICAL") return 0;
  if (p === "HIGH") return 1;
  if (p === "MEDIUM") return 2;
  return 3;
}

/**
 * Execute the full 56-pillar Crossfoot Institutional IC Deal-Room Diligence Suite.
 */
export function runExecutiveDiligenceSuite(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: DealRoomOptions,
): DealRoomDiligenceReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "deal_room_pack";
  const warnings: string[] = [];
  const warningSeen = new Set<string>();
  const addWarning = (w: string) => {
    const clean = w.trim();
    if (!clean || warningSeen.has(clean)) return;
    warningSeen.add(clean);
    warnings.push(clean);
  };
  const pillars: DiligencePillarSummary[] = [];
  const redFlags: ExecutiveRedFlag[] = [];

  // RT20-04: Strictly validate materiality before converting to BigInt micro-units (never throw RangeError on NaN/Infinity/1e305!).
  let safeMateriality: number | undefined;
  if (opts?.materiality !== undefined) {
    const m = opts.materiality;
    if (typeof m === "number" && Number.isFinite(m) && m >= 0 && Number.isSafeInteger(Math.round(m * 1_000_000))) {
      safeMateriality = m;
    } else {
      addWarning(`Ignoring invalid materiality option (${String(m)}); falling back to default rounding tolerance.`);
    }
  }
  const safeToleranceMicro: bigint | undefined =
    opts?.toleranceMicro !== undefined && opts.toleranceMicro >= 0n
      ? opts.toleranceMicro
      : safeMateriality !== undefined
        ? BigInt(Math.round(safeMateriality * 1_000_000))
        : undefined;

  const pushFlag = (
    pillar: DiligencePillarId,
    pillarName: string,
    priority: RedFlagPriority,
    severity: AuditSeverity,
    title: string,
    detail: string,
    refs: DealRoomCellRef[] = [],
  ) => {
    redFlags.push({
      id: "RF-0", // RT20-18: Assigned sequentially RF-1..N AFTER priority sorting!
      pillar,
      pillarName,
      priority,
      severity,
      title,
      detail,
      refs,
    });
  };

  // RT20-06: Surface scanned/low-text PDFs as an explicit HIGH diligence red flag so they NEVER score IC_READY!
  if (input.pdfModel && (input.pdfModel.isScannedOrLowText || input.pdfModel.scannedPages.length > 0)) {
    const pagesNote =
      input.pdfModel.scannedPages.length > 0 ? `pages ${input.pdfModel.scannedPages.join(", ")}` : "document body";
    const msg = `Scanned or low-text PDF detected (${pagesNote}) — automated extraction may be incomplete; manual review required before IC sign-off.`;
    addWarning(msg);
    pushFlag("DEBT_COVENANTS", "Document Extraction Integrity", "HIGH", "RED", "Scanned / Low-Text PDF Filing", msg);
  }
  if (input.pdfModel?.warnings) {
    for (const w of input.pdfModel.warnings) addWarning(w);
  }
  if (input.xlsxModel?.warnings) {
    for (const w of input.xlsxModel.warnings) addWarning(w);
  }

  // ── Pillar 1: Excel Formula AST & Structural Integrity (Weight 8) ──
  if (input.xlsxModel) {
    const fList = input.xlsxModel.structuralFindings;
    let formulaCount = 0;
    let unsupportedFormulaCount = 0;
    for (const sh of input.xlsxModel.sheets) {
      for (const c of sh.cells.values()) {
        if (c.formula) {
          formulaCount++;
          if (c.staleCheckStatus === "STALE_CHECK_UNSUPPORTED") unsupportedFormulaCount++;
        }
      }
    }
    const redAst = fList.filter((f) => f.severity === "RED");
    const amberAst = fList.filter((f) => f.severity === "AMBER");

    // RT20-02: Static-value workbook with 0 formulas & 0 structural findings MUST be NOT_APPLICABLE (not 100/100 PASS!).
    if (formulaCount === 0 && fList.length === 0) {
      addWarning("Excel workbook contains 0 formulas (static values only) — Excel Formula AST Integrity marked N/A.");
      pillars.push({
        id: "EXCEL_AST",
        name: "Excel Formula AST Integrity",
        status: "NOT_APPLICABLE",
        score: null,
        weight: 1,
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        headline: "0 formulas found (static values only) — AST integrity N/A.",
      });
    } else {
      const verifiedFormulaCount = Math.max(0, formulaCount - unsupportedFormulaCount);
      const unsupportedPenalty = Math.min(20, unsupportedFormulaCount * 4);
      const astScore = Math.max(0, Math.round(100 - redAst.length * 18 - amberAst.length * 6 - unsupportedPenalty));
      const astStatus: DiligencePillarStatus =
        redAst.length > 0
          ? "FAIL"
          : amberAst.length > 0 || unsupportedFormulaCount > 0
            ? "WARNING"
            : "PASS";
      const unsupportedSuffix =
        unsupportedFormulaCount > 0 ? ` (${unsupportedFormulaCount} unsupported skipped)` : "";
      pillars.push({
        id: "EXCEL_AST",
        name: "Excel Formula AST Integrity",
        status: astStatus,
        score: astScore,
        weight: 1,
        passCount: verifiedFormulaCount,
        warningCount: amberAst.length + (unsupportedFormulaCount > 0 ? 1 : 0),
        failCount: redAst.length,
        headline:
          redAst.length > 0
            ? `${redAst.length} structural formula break(s), ${amberAst.length} warning(s) across ${verifiedFormulaCount} of ${formulaCount} formulas${unsupportedSuffix}`
            : amberAst.length > 0
              ? `${amberAst.length} formula warning(s) across ${verifiedFormulaCount} of ${formulaCount} formulas${unsupportedSuffix}`
              : unsupportedFormulaCount > 0
                ? `${verifiedFormulaCount} of ${formulaCount} formulas verified (${unsupportedFormulaCount} unsupported skipped)`
                : `${formulaCount} formulas verified with 0 structural breaks`,
      });
      // RT20-03: Emit ALL red & amber AST findings BEFORE priority sorting — NEVER slice before counting!
      for (const f of redAst) {
        pushFlag(
          "EXCEL_AST",
          "Excel Formula AST Integrity",
          f.kind === "CIRCULAR_REFERENCE" || f.kind === "FORMULA_ERROR" || f.kind === "STALE_CACHED_VALUE" ? "CRITICAL" : "HIGH",
          "RED",
          `${f.kind.replace(/_/g, " ")} at ${f.sheet}!${f.address}`,
          f.detail,
          [{ sheet: f.sheet, address: f.address }],
        );
      }
      for (const f of amberAst) {
        pushFlag(
          "EXCEL_AST",
          "Excel Formula AST Integrity",
          "MEDIUM",
          "AMBER",
          `${f.kind.replace(/_/g, " ")} at ${f.sheet}!${f.address}`,
          f.detail,
          [{ sheet: f.sheet, address: f.address }],
        );
      }
      if (unsupportedFormulaCount > 0) {
        const msg = `${unsupportedFormulaCount} of ${formulaCount} formula(s) use syntax/functions not verified by the MIT evaluator — spot-check in Excel before IC approval.`;
        addWarning(msg);
        pushFlag(
          "EXCEL_AST",
          "Excel Formula AST Integrity",
          "MEDIUM",
          "AMBER",
          `${unsupportedFormulaCount} Unsupported Excel Formula(s) Skipped`,
          msg,
        );
      }
    }
  } else {
    pillars.push({
      id: "EXCEL_AST",
      name: "Excel Formula AST Integrity",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Excel workbook loaded (PDF-only diligence).",
    });
  }

  // ── Pillar 2: 3-Statement Integrated Financial Model Audit (Weight 6) ──
  let modelAudit: ThreeStatementAuditReport | undefined;
  if (input.xlsxModel) {
    modelAudit = runThreeStatementModelAudit(input.xlsxModel, {
      toleranceMicro: safeToleranceMicro,
    });
    for (const w of modelAudit.warnings) addWarning(w);
    if (modelAudit.checks.length > 0) {
      const maScore = Math.max(0, Math.round(100 - modelAudit.failCount * 28 - modelAudit.warningCount * 8));
      const maStatus: DiligencePillarStatus =
        modelAudit.failCount > 0 ? "FAIL" : modelAudit.warningCount > 0 ? "WARNING" : "PASS";
      pillars.push({
        id: "THREE_STATEMENT",
        name: "3-Statement Model Audit",
        status: maStatus,
        score: maScore,
        weight: 1,
        passCount: modelAudit.passCount,
        warningCount: modelAudit.warningCount,
        failCount: modelAudit.failCount,
        headline: `${modelAudit.overallStatus}: ${modelAudit.passCount} Pass · ${modelAudit.warningCount} Warn · ${modelAudit.failCount} Fail`,
      });
      for (const c of modelAudit.checks) {
        if (c.status === "FAIL") {
          pushFlag(
            "THREE_STATEMENT",
            "3-Statement Model Audit",
            "CRITICAL",
            "RED",
            c.title,
            c.detail,
            c.refs.map((r) => ({ sheet: r.sheet, address: r.address, label: r.label })),
          );
        } else if (c.status === "WARNING") {
          pushFlag(
            "THREE_STATEMENT",
            "3-Statement Model Audit",
            "MEDIUM",
            "AMBER",
            c.title,
            c.detail,
            c.refs.map((r) => ({ sheet: r.sheet, address: r.address, label: r.label })),
          );
        }
      }
    } else {
      pillars.push({
        id: "THREE_STATEMENT",
        name: "3-Statement Model Audit",
        status: "NOT_APPLICABLE",
        score: null,
        weight: 1,
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        headline: "No 3-statement identities (BS/CF/IS) detected.",
      });
    }
  } else {
    pillars.push({
      id: "THREE_STATEMENT",
      name: "3-Statement Model Audit",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "Requires Excel workbook.",
    });
  }

  // ── Pillar 3: DCF, EV Bridge & Multiples Valuation Audit (Weight 1 — rebalanced 2->1 for v12.0.0 98-pillar exact 100%) ──
  const valuation = runValuationAudit(input, { period: opts?.period, materiality: safeMateriality });
  if (valuation.overallStatus !== "INCOMPLETE") {
    for (const w of valuation.warnings) addWarning(w);
    const valScore = Math.max(0, Math.round(100 - valuation.failCount * 25 - valuation.warningCount * 8));
    pillars.push({
      id: "VALUATION_DCF",
      name: "DCF, EV Bridge & Multiples",
      status: valuation.overallStatus,
      score: valScore,
      weight: 1,
      passCount: valuation.passCount,
      warningCount: valuation.warningCount,
      failCount: valuation.failCount,
      headline: `${valuation.periodEvaluated}: ${valuation.multiples.length} Multiples · ${valuation.passCount} Pass · ${valuation.warningCount} Warn · ${valuation.failCount} Fail`,
    });
    for (const c of valuation.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "VALUATION_DCF",
          "DCF, EV Bridge & Multiples",
          c.kind === "GORDON_GROWTH" || c.kind === "EV_BRIDGE" || c.kind === "VALUATION_EVAL_ERROR" ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("VALUATION_DCF", "DCF, EV Bridge & Multiples", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "VALUATION_DCF",
      name: "DCF, EV Bridge & Multiples",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No EV Bridge / DCF valuation lines detected.",
    });
  }

  // ── Pillar 4: LBO / Debt Schedule, PIK Interest & Cash Sweep Audit (Weight 1 — rebalanced 2->1 for v11.9.0 97-pillar exact 100%) ──
  const debtSchedule = runDebtScheduleAudit(input, { period: opts?.period, materiality: safeMateriality });
  if (debtSchedule.overallStatus !== "INCOMPLETE") {
    for (const w of debtSchedule.warnings) addWarning(w);
    const debtScore = Math.max(0, Math.round(100 - debtSchedule.failCount * 24 - debtSchedule.warningCount * 8));
    pillars.push({
      id: "DEBT_SCHEDULE",
      name: "LBO / Debt Schedule & Sweep",
      status: debtSchedule.overallStatus,
      score: debtScore,
      weight: 1,
      passCount: debtSchedule.passCount,
      warningCount: debtSchedule.warningCount,
      failCount: debtSchedule.failCount,
      headline: `${debtSchedule.metrics.trancheCount} Tranches (${debtSchedule.periodEvaluated ?? "Multi-Period"}): ${debtSchedule.passCount} Pass · ${debtSchedule.warningCount} Warn · ${debtSchedule.failCount} Fail`,
    });
    for (const c of debtSchedule.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "DEBT_SCHEDULE",
          "LBO / Debt Schedule & Sweep",
          c.kind === "DEBT_ROLLFORWARD_WATERFALL" ||
            c.kind === "DEBT_NON_NEGATIVE" ||
            c.kind === "REVOLVER_COMMITMENT_CAP" ||
            c.kind === "CASH_SWEEP_CAP" ||
            c.kind === "DEBT_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("DEBT_SCHEDULE", "LBO / Debt Schedule & Sweep", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "DEBT_SCHEDULE",
      name: "LBO / Debt Schedule & Sweep",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No LBO / multi-tranche debt roll-forward schedule detected.",
    });
  }

  // ── Pillar 5: M&A Purchase Price Allocation (ASC 805 PPA / Goodwill) & EPS Accretion/Dilution (Weight 1 — rebalanced 2->1 for v11.8.0 96-pillar exact 100%) ──
  const mergerPpa = runMergerModelAudit(input, { materiality: safeMateriality });
  if (mergerPpa.overallStatus !== "INCOMPLETE") {
    for (const w of mergerPpa.warnings) addWarning(w);
    const mScore = Math.max(0, Math.round(100 - mergerPpa.failCount * 24 - mergerPpa.warningCount * 8));
    pillars.push({
      id: "MERGER_PPA",
      name: "M&A PPA (ASC 805) & Accretion",
      status: mergerPpa.overallStatus,
      score: mScore,
      weight: 1,
      passCount: mergerPpa.passCount,
      warningCount: mergerPpa.warningCount,
      failCount: mergerPpa.failCount,
      headline: `${mergerPpa.sheetEvaluated ?? "Merger Model"}${mergerPpa.metrics.verdictLabel ? ` (${mergerPpa.metrics.verdictLabel})` : ""}: ${mergerPpa.passCount} Pass · ${mergerPpa.warningCount} Warn · ${mergerPpa.failCount} Fail`,
    });
    for (const c of mergerPpa.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "MERGER_PPA",
          "M&A PPA (ASC 805) & Accretion",
          c.kind === "SOURCES_USES_BALANCE" ||
            c.kind === "ASC805_DTL_CREATION" ||
            c.kind === "ASC805_GOODWILL_PROOF" ||
            c.kind === "MERGER_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("MERGER_PPA", "M&A PPA (ASC 805) & Accretion", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "MERGER_PPA",
      name: "M&A PPA (ASC 805) & Accretion",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No M&A Sources & Uses, ASC 805 PPA, or EPS Accretion/Dilution schedule detected.",
    });
  }

  // ── Pillar 6: ASC 842 / IFRS 16 Lease Liability & ROU Asset Amortization Audit (Weight 1 — rebalanced 2->1 for v11.7.0 95-pillar exact 100%) ──
  const leaseAudit = runLeaseAudit(input, { materiality: safeMateriality });
  if (leaseAudit.overallStatus !== "INCOMPLETE") {
    for (const w of leaseAudit.warnings) addWarning(w);
    const lScore = Math.max(0, Math.round(100 - leaseAudit.failCount * 24 - leaseAudit.warningCount * 8));
    pillars.push({
      id: "LEASE_ASC842",
      name: "ASC 842 / IFRS 16 Leases",
      status: leaseAudit.overallStatus,
      score: lScore,
      weight: 1,
      passCount: leaseAudit.passCount,
      warningCount: leaseAudit.warningCount,
      failCount: leaseAudit.failCount,
      headline: `${leaseAudit.metrics.standardLabel} (${leaseAudit.metrics.periodCount} periods): ${leaseAudit.passCount} Pass · ${leaseAudit.warningCount} Warn · ${leaseAudit.failCount} Fail`,
    });
    for (const c of leaseAudit.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "LEASE_ASC842",
          "ASC 842 / IFRS 16 Leases",
          c.kind === "LEASE_PV_INITIAL_LIABILITY" ||
            c.kind === "ROU_ASSET_INITIAL_PROOF" ||
            c.kind === "LEASE_LIABILITY_ROLLFORWARD" ||
            c.kind === "LEASE_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("LEASE_ASC842", "ASC 842 / IFRS 16 Leases", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "LEASE_ASC842",
      name: "ASC 842 / IFRS 16 Leases",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 842 / IFRS 16 lease liability or ROU asset schedule detected.",
    });
  }

  // ── Pillar 7: ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit (Weight 1 — rebalanced 2->1 for v11.6.0 94-pillar exact 100%) ──
  const revRecAudit = runRevRecAudit(input, { materiality: safeMateriality });
  if (revRecAudit.overallStatus !== "INCOMPLETE") {
    for (const w of revRecAudit.warnings) addWarning(w);
    // RT26-03: Deduplicate algebraically equivalent same-period BILLINGS_RECONCILIATION failures when DEFERRED_REV_ROLLFORWARD already failed!
    const failedDefRevPeriods = new Set(
      revRecAudit.checks
        .filter((c) => c.kind === "DEFERRED_REV_ROLLFORWARD" && c.status === "FAIL" && c.period)
        .map((c) => c.period!),
    );
    const distinctFailChecks = revRecAudit.checks.filter(
      (c) =>
        c.status === "FAIL" &&
        !(c.kind === "BILLINGS_RECONCILIATION" && c.period && failedDefRevPeriods.has(c.period)),
    );
    const rrScore = Math.max(0, Math.round(100 - distinctFailChecks.length * 24 - revRecAudit.warningCount * 8));
    pillars.push({
      id: "REV_REC_ASC606",
      name: "ASC 606 / IFRS 15 RevRec & RPO",
      status: revRecAudit.overallStatus,
      score: rrScore,
      weight: 1,
      passCount: revRecAudit.passCount,
      warningCount: revRecAudit.warningCount,
      failCount: revRecAudit.failCount,
      headline: `${revRecAudit.metrics.standardLabel} (${revRecAudit.metrics.periodCount} periods${revRecAudit.metrics.sspObligationCount > 0 ? ` · ${revRecAudit.metrics.sspObligationCount} SSP POs` : ""}): ${revRecAudit.passCount} Pass · ${revRecAudit.warningCount} Warn · ${revRecAudit.failCount} Fail`,
    });
    for (const c of revRecAudit.checks) {
      if (c.status === "FAIL") {
        if (c.kind === "BILLINGS_RECONCILIATION" && c.period && failedDefRevPeriods.has(c.period)) continue;
        pushFlag(
          "REV_REC_ASC606",
          "ASC 606 / IFRS 15 RevRec & RPO",
          c.kind === "DEFERRED_REV_ROLLFORWARD" ||
            c.kind === "BILLINGS_RECONCILIATION" ||
            c.kind === "RPO_WATERFALL_BRIDGE" ||
            c.kind === "ASC606_SSP_ALLOCATION" ||
            c.kind === "REVREC_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("REV_REC_ASC606", "ASC 606 / IFRS 15 RevRec & RPO", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "REV_REC_ASC606",
      name: "ASC 606 / IFRS 15 RevRec & RPO",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 606 deferred revenue rollforward, RPO waterfall, or SSP table detected.",
    });
  }

  // ── Pillar 8: ASC 740 / IAS 12 Income Tax Provision, ETR Rate Rec, DTA/DTL & NOL Audit (Weight 1 — rebalanced 2->1 for v11.5.0 93-pillar exact 100%) ──
  const taxAudit = runTaxProvisionAudit(input, { materiality: safeMateriality });
  if (taxAudit.overallStatus !== "INCOMPLETE") {
    for (const w of taxAudit.warnings) addWarning(w);
    // RT27-18: Deduplicate cascading same-period ETR / Rate-Rec failures when TOTAL_TAX_PROVISION_SUM already failed!
    const failedProvPeriods = new Set(
      taxAudit.checks
        .filter((c) => c.kind === "TOTAL_TAX_PROVISION_SUM" && c.status === "FAIL" && c.period)
        .map((c) => c.period!),
    );
    const isCascadingTaxFail = (c: (typeof taxAudit.checks)[number]) =>
      c.status === "FAIL" &&
      Boolean(c.period) &&
      failedProvPeriods.has(c.period!) &&
      (c.kind === "EFFECTIVE_TAX_RATE_PROOF" || c.kind === "STATUTORY_TO_ETR_RATE_REC");
    const distinctTaxFails = taxAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingTaxFail(c));
    const tScore = Math.max(0, Math.round(100 - distinctTaxFails.length * 24 - taxAudit.warningCount * 8));
    pillars.push({
      id: "TAX_ASC740",
      name: "ASC 740 / IAS 12 Tax Provision",
      status: taxAudit.overallStatus,
      score: tScore,
      weight: 1,
      passCount: taxAudit.passCount,
      warningCount: taxAudit.warningCount,
      failCount: taxAudit.failCount,
      headline: `${taxAudit.metrics.standardLabel} (${taxAudit.metrics.periodCount} periods${taxAudit.metrics.latestEffectiveTaxRatePct !== undefined ? ` · ETR ${(taxAudit.metrics.latestEffectiveTaxRatePct * 100).toFixed(1)}%` : ""}): ${taxAudit.passCount} Pass · ${taxAudit.warningCount} Warn · ${taxAudit.failCount} Fail`,
    });
    for (const c of taxAudit.checks) {
      if (c.status === "FAIL") {
        if (isCascadingTaxFail(c)) continue;
        pushFlag(
          "TAX_ASC740",
          "ASC 740 / IAS 12 Tax Provision",
          c.kind === "TOTAL_TAX_PROVISION_SUM" ||
            c.kind === "STATUTORY_TO_ETR_RATE_REC" ||
            c.kind === "DTA_VALUATION_ALLOWANCE_NET_PROOF" ||
            c.kind === "DEFERRED_TAX_ROLLFORWARD" ||
            c.kind === "TAX_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("TAX_ASC740", "ASC 740 / IAS 12 Tax Provision", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "TAX_ASC740",
      name: "ASC 740 / IAS 12 Tax Provision",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 740 / IAS 12 tax provision, ETR reconciliation, DTA/DTL, or NOL schedule detected.",
    });
  }

  // ── Pillar 9: ASC 718 / IFRS 2 Stock-Based Compensation, Black-Scholes & Vesting Audit (Weight 1 — rebalanced 2->1 for v11.4.0 92-pillar exact 100%) ──
  const sbcAudit = runSbcAudit(input, { materiality: safeMateriality });
  if (sbcAudit.overallStatus !== "INCOMPLETE") {
    for (const w of sbcAudit.warnings) addWarning(w);
    const sScore = Math.max(0, Math.round(100 - sbcAudit.failCount * 24 - sbcAudit.warningCount * 8));
    pillars.push({
      id: "SBC_ASC718",
      name: "ASC 718 / IFRS 2 SBC & Options",
      status: sbcAudit.overallStatus,
      score: sScore,
      weight: 1,
      passCount: sbcAudit.passCount,
      warningCount: sbcAudit.warningCount,
      failCount: sbcAudit.failCount,
      headline: `${sbcAudit.metrics.standardLabel} (${sbcAudit.metrics.periodCount} periods): ${sbcAudit.passCount} Pass · ${sbcAudit.warningCount} Warn · ${sbcAudit.failCount} Fail`,
    });
    for (const c of sbcAudit.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "SBC_ASC718",
          "ASC 718 / IFRS 2 SBC & Options",
          c.kind === "SBC_BS_FAIR_VALUE_PROOF" ||
            c.kind === "SBC_GRANT_ROLLFORWARD" ||
            c.kind === "SBC_UNRECOGNIZED_ROLLFORWARD" ||
            c.kind === "SBC_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SBC_ASC718", "ASC 718 / IFRS 2 SBC & Options", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SBC_ASC718",
      name: "ASC 718 / IFRS 2 SBC & Options",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 718 / IFRS 2 stock-based compensation, Black-Scholes grant, or option rollforward detected.",
    });
  }

  // ── Pillar 10: ASC 360 / IAS 16 Fixed Assets (PP&E) & ASC 350 Intangibles Audit (Weight 1 — rebalanced 2->1 for v11.3.0 91-pillar exact 100%) ──
  const fixedAssetsAudit = runFixedAssetsAudit(input, { materiality: safeMateriality });
  if (fixedAssetsAudit.overallStatus !== "INCOMPLETE") {
    for (const w of fixedAssetsAudit.warnings) addWarning(w);
    const faScore = Math.max(0, Math.round(100 - fixedAssetsAudit.failCount * 24 - fixedAssetsAudit.warningCount * 8));
    pillars.push({
      id: "PPE_ASC360",
      name: "ASC 360 PP&E & Intangibles",
      status: fixedAssetsAudit.overallStatus,
      score: faScore,
      weight: 1,
      passCount: fixedAssetsAudit.passCount,
      warningCount: fixedAssetsAudit.warningCount,
      failCount: fixedAssetsAudit.failCount,
      headline: `${fixedAssetsAudit.metrics.standardLabel} (${fixedAssetsAudit.metrics.periodCount} periods): ${fixedAssetsAudit.passCount} Pass · ${fixedAssetsAudit.warningCount} Warn · ${fixedAssetsAudit.failCount} Fail`,
    });
    for (const c of fixedAssetsAudit.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "PPE_ASC360",
          "ASC 360 PP&E & Intangibles",
          c.kind === "PPE_GROSS_COST_ROLLFORWARD" ||
            c.kind === "PPE_ACCUM_DEPR_ROLLFORWARD" ||
            c.kind === "PPE_NET_BOOK_VALUE_PROOF" ||
            c.kind === "INTANGIBLES_ROLLFORWARD" ||
            c.kind === "PPE_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("PPE_ASC360", "ASC 360 PP&E & Intangibles", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PPE_ASC360",
      name: "ASC 360 PP&E & Intangibles",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 360 / IAS 16 PP&E rollforward, depreciation, disposal, or ASC 350 intangibles schedule detected.",
    });
  }

  // ── Pillar 11: ASC 330 / IAS 2 Inventory Valuation (FIFO/LIFO/NRV) & COGS Rollforward Audit (Weight 5) ──
  const inventoryAudit = runInventoryAudit(input, { materiality: safeMateriality });
  if (inventoryAudit.overallStatus !== "INCOMPLETE") {
    for (const w of inventoryAudit.warnings) addWarning(w);
    // RT30-13: Deduplicate cascading same-period END_INVENTORY failures when INV_ROLLFORWARD_COGS_PROOF already failed!
    const failedInvRfPeriods = new Set(
      inventoryAudit.checks
        .filter((c) => c.kind === "INV_ROLLFORWARD_COGS_PROOF" && c.status === "FAIL" && c.period)
        .map((c) => c.period!),
    );
    const isCascadingInvFail = (c: (typeof inventoryAudit.checks)[number]) =>
      c.status === "FAIL" &&
      Boolean(c.period) &&
      failedInvRfPeriods.has(c.period!) &&
      (c.kind === "INV_COMPONENTS_SUM_PROOF" || c.kind === "INV_UNIT_COST_PROOF" || c.kind === "INV_LCNRV_CEILING_PROOF");
    const distinctInvFails = inventoryAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingInvFail(c));
    const invScore = Math.max(0, Math.round(100 - distinctInvFails.length * 24 - inventoryAudit.warningCount * 8));
    pillars.push({
      id: "INVENTORY_ASC330",
      name: "ASC 330 / IAS 2 Inventory",
      status: inventoryAudit.overallStatus,
      score: invScore,
      weight: 1,
      passCount: inventoryAudit.passCount,
      warningCount: inventoryAudit.warningCount,
      failCount: inventoryAudit.failCount,
      headline: `${inventoryAudit.metrics.standardLabel} (${inventoryAudit.metrics.periodCount} periods): ${inventoryAudit.passCount} Pass · ${inventoryAudit.warningCount} Warn · ${inventoryAudit.failCount} Fail`,
    });
    for (const c of inventoryAudit.checks) {
      if (c.status === "FAIL") {
        if (isCascadingInvFail(c)) continue;
        pushFlag(
          "INVENTORY_ASC330",
          "ASC 330 / IAS 2 Inventory",
          c.kind === "INV_ROLLFORWARD_COGS_PROOF" ||
            c.kind === "INV_LIFO_RESERVE_PROOF" ||
            c.kind === "INV_LCNRV_CEILING_PROOF" ||
            c.kind === "INV_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("INVENTORY_ASC330", "ASC 330 / IAS 2 Inventory", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "INVENTORY_ASC330",
      name: "ASC 330 / IAS 2 Inventory",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 330 / IAS 2 inventory rollforward, LIFO reserve, LCNRV, or unit costing schedule detected.",
    });
  }

  // ── Pillar 12: ASC 326 / IFRS 9 CECL Allowance for Credit Losses & AR Aging Audit (Weight 1 — rebalanced 2->1 in v11.1.0; 91-pillar exact 100% in v11.3.0) ──
  const ceclAudit = runCeclAudit(input, { materiality: safeMateriality });
  if (ceclAudit.overallStatus !== "INCOMPLETE") {
    for (const w of ceclAudit.warnings) addWarning(w);
    // RT31-03: NEVER suppress Conflicting GROSS_AR/NET_AR checks or independent Net AR breaks!
    // Only mark Ending Net AR cascading when same-period Allowance Rollforward failed AND reported Net AR actually equals Gross AR - |expectedEndAllowance|!
    const failedCeclRfExpectedByPeriod = new Map<string, number>();
    for (const c of ceclAudit.checks) {
      if (
        c.kind === "CECL_ALLOWANCE_ROLLFORWARD_PROOF" &&
        c.status === "FAIL" &&
        c.period &&
        c.title.includes("Allowance for Credit Losses Rollforward") &&
        c.expectedValue !== undefined
      ) {
        failedCeclRfExpectedByPeriod.set(c.period, c.expectedValue);
      }
    }
    const schedByPeriod = new Map(ceclAudit.schedule.map((s) => [s.period, s]));
    const isCascadingCeclFail = (c: (typeof ceclAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || c.kind !== "CECL_NET_AR_PROOF") return false;
      if (c.title.includes("Conflicting") || !c.title.includes("Ending Net Accounts Receivable Tie-Out")) return false;
      const expAllow = failedCeclRfExpectedByPeriod.get(c.period);
      const snap = schedByPeriod.get(c.period);
      if (expAllow === undefined || snap?.grossAr === undefined || c.actualValue === undefined) return false;
      const netAtExpAllow = snap.grossAr - Math.abs(expAllow);
      return Math.abs(c.actualValue - netAtExpAllow) <= Math.max(0.5, Math.abs(netAtExpAllow) * 1e-4);
    };
    const distinctCeclFails = ceclAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingCeclFail(c));
    const cScore = Math.max(0, Math.round(100 - distinctCeclFails.length * 24 - ceclAudit.warningCount * 8));
    pillars.push({
      id: "CECL_ASC326",
      name: "ASC 326 / IFRS 9 CECL & AR Aging",
      status: ceclAudit.overallStatus,
      score: cScore,
      weight: 1,
      passCount: ceclAudit.passCount,
      warningCount: ceclAudit.warningCount,
      failCount: ceclAudit.failCount,
      headline: `${ceclAudit.metrics.standardLabel} (${ceclAudit.metrics.periodCount} periods): ${ceclAudit.passCount} Pass · ${ceclAudit.warningCount} Warn · ${ceclAudit.failCount} Fail`,
    });
    for (const c of ceclAudit.checks) {
      if (c.status === "FAIL") {
        if (isCascadingCeclFail(c)) continue;
        pushFlag(
          "CECL_ASC326",
          "ASC 326 / IFRS 9 CECL & AR Aging",
          c.kind === "CECL_ALLOWANCE_ROLLFORWARD_PROOF" ||
            c.kind === "CECL_EXPECTED_LOSS_MATRIX_PROOF" ||
            c.kind === "CECL_AGING_BUCKET_SUM_PROOF" ||
            c.kind === "CECL_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CECL_ASC326", "ASC 326 / IFRS 9 CECL & AR Aging", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CECL_ASC326",
      name: "ASC 326 / IFRS 9 CECL & AR Aging",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 326 / IFRS 9 CECL allowance rollforward or AR aging loss-rate matrix detected.",
    });
  }

  // ── Pillar 13: ASC 715 / IAS 19 Defined Benefit Pension & OPEB Plan Audit (Weight 1 — rebalanced 2->1 in v11.0.0; 91-pillar exact 100% in v11.3.0) ──
  const pensionAudit = runPensionAudit(input, { materiality: safeMateriality });
  if (pensionAudit.overallStatus !== "INCOMPLETE") {
    for (const w of pensionAudit.warnings) addWarning(w);
    // RT32-10: Prevent 5x CRITICAL cascading double-penalization when a single Ending PBO / Ending Plan Assets typo cascades into downstream Funded Status/Ratio/NPL/Carryforward!
    const failedEndBalPeriods = new Set(
      pensionAudit.checks
        .filter(
          (c) =>
            c.status === "FAIL" &&
            c.period &&
            (c.title.includes("Projected Benefit Obligation (PBO) Rollforward") ||
              c.title.includes("Fair Value of Plan Assets Rollforward")),
        )
        .map((c) => c.period!),
    );
    const failedEndBalPrevPeriods = new Set<string>();
    for (let i = 0; i < pensionAudit.schedule.length - 1; i++) {
      if (failedEndBalPeriods.has(pensionAudit.schedule[i]!.period)) {
        failedEndBalPrevPeriods.add(pensionAudit.schedule[i + 1]!.period);
      }
    }
    const isCascadingPensionDerived = (c: (typeof pensionAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period) return false;
      if (c.kind === "PENSION_FUNDED_STATUS_PROOF" && failedEndBalPeriods.has(c.period)) return true;
      if (c.title.includes("Opening Carryforward") && failedEndBalPrevPeriods.has(c.period)) return true;
      return false;
    };
    const distinctPenFails = pensionAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingPensionDerived(c));
    const pScore = Math.max(0, Math.round(100 - distinctPenFails.length * 24 - pensionAudit.warningCount * 8));
    pillars.push({
      id: "PENSION_ASC715",
      name: "ASC 715 / IAS 19 Pension & OPEB",
      status: pensionAudit.overallStatus,
      score: pScore,
      weight: 1,
      passCount: pensionAudit.passCount,
      warningCount: pensionAudit.warningCount,
      failCount: pensionAudit.failCount,
      headline: `${pensionAudit.metrics.standardLabel} (${pensionAudit.metrics.periodCount} periods${pensionAudit.metrics.latestFundedRatioPct !== undefined ? ` · Funded ${(pensionAudit.metrics.latestFundedRatioPct * 100).toFixed(1)}%` : ""}): ${pensionAudit.passCount} Pass · ${pensionAudit.warningCount} Warn · ${pensionAudit.failCount} Fail`,
    });
    for (const c of pensionAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingPensionDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "PENSION_PBO_ROLLFORWARD_PROOF" ||
            c.kind === "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF" ||
            (c.kind === "PENSION_FUNDED_STATUS_PROOF" && !c.title.includes("Funded Ratio")) ||
            c.kind === "PENSION_NPBC_PROOF" ||
            c.kind === "PENSION_EVAL_ERROR");
        pushFlag(
          "PENSION_ASC715",
          "ASC 715 / IAS 19 Pension & OPEB",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("PENSION_ASC715", "ASC 715 / IAS 19 Pension & OPEB", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PENSION_ASC715",
      name: "ASC 715 / IAS 19 Pension & OPEB",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 715 / IAS 19 defined benefit pension PBO, plan assets, or NPBC schedule detected.",
    });
  }

  // ── Pillar 14: ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit (Weight 1) ──
  const goodwillAudit = runGoodwillAudit(input, { materiality: safeMateriality });
  if (goodwillAudit.overallStatus !== "INCOMPLETE") {
    for (const w of goodwillAudit.warnings) addWarning(w);
    // RT33-16: Only treat Gross-to-Net / Carryforward as cascading when their reported/expected value ACTUALLY matches the expected rollforward balance (never suppress independent breaks!)
    const failedGwRfExpectedByPeriod = new Map<string, number>();
    for (const c of goodwillAudit.checks) {
      if (
        c.status === "FAIL" &&
        c.period &&
        c.title.includes("Goodwill Carrying Amount Rollforward") &&
        c.expectedValue !== undefined
      ) {
        failedGwRfExpectedByPeriod.set(c.period, c.expectedValue);
      }
    }
    const temporalSnaps = goodwillAudit.schedule.filter(
      (s) => !/^(?:total|grand\s+total|consolidated|combined)/i.test(s.period) && /\b(?:fy|20\d{2}|19\d{2}|q[1-4]|h[12]|year|y\d)\b/i.test(s.period),
    );
    const failedGwRfPrevExpectedByNextPeriod = new Map<string, number>();
    for (let i = 0; i < temporalSnaps.length - 1; i++) {
      const expEnd = failedGwRfExpectedByPeriod.get(temporalSnaps[i]!.period);
      if (expEnd !== undefined) failedGwRfPrevExpectedByNextPeriod.set(temporalSnaps[i + 1]!.period, expEnd);
    }
    const isCascadingGwDerived = (c: (typeof goodwillAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period) return false;
      if (c.title.includes("Gross Goodwill - Accumulated Impairment")) {
        const expEnd = failedGwRfExpectedByPeriod.get(c.period);
        if (expEnd !== undefined && c.expectedValue !== undefined) {
          return Math.abs(c.expectedValue - expEnd) <= Math.max(0.5, Math.abs(expEnd) * 1e-4);
        }
      }
      if (c.title.includes("Opening Carryforward")) {
        const prevExpEnd = failedGwRfPrevExpectedByNextPeriod.get(c.period);
        if (prevExpEnd !== undefined && c.actualValue !== undefined) {
          return Math.abs(c.actualValue - prevExpEnd) <= Math.max(0.5, Math.abs(prevExpEnd) * 1e-4);
        }
      }
      return false;
    };
    const distinctGwFails = goodwillAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingGwDerived(c));
    const gwScore = Math.max(0, Math.round(100 - distinctGwFails.length * 24 - goodwillAudit.warningCount * 8));
    pillars.push({
      id: "GOODWILL_ASC350",
      name: "ASC 350 / IAS 36 Goodwill Impairment",
      status: goodwillAudit.overallStatus,
      score: gwScore,
      weight: 1,
      passCount: goodwillAudit.passCount,
      warningCount: goodwillAudit.warningCount,
      failCount: goodwillAudit.failCount,
      headline: `${goodwillAudit.metrics.standardLabel} (${goodwillAudit.metrics.periodCount} periods/units${goodwillAudit.metrics.latestHeadroomPct !== undefined ? ` · Headroom ${(goodwillAudit.metrics.latestHeadroomPct * 100).toFixed(1)}%` : ""}): ${goodwillAudit.passCount} Pass · ${goodwillAudit.warningCount} Warn · ${goodwillAudit.failCount} Fail`,
    });
    for (const c of goodwillAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingGwDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "GW_ROLLFORWARD_PROOF" ||
            c.kind === "GW_IMPAIRMENT_CHARGE_PROOF" ||
            (c.kind === "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF" && !c.title.includes("Headroom %")) ||
            c.kind === "GW_EVAL_ERROR" ||
            c.title.includes("Gordon Growth Convergence"));
        pushFlag(
          "GOODWILL_ASC350",
          "ASC 350 / IAS 36 Goodwill Impairment",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("GOODWILL_ASC350", "ASC 350 / IAS 36 Goodwill Impairment", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "GOODWILL_ASC350",
      name: "ASC 350 / IAS 36 Goodwill Impairment",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 350-20 / IAS 36 goodwill rollforward or reporting unit impairment test detected.",
    });
  }

  // ── Pillar 15: ASC 815 / IFRS 9 Derivatives, Hedge Effectiveness, AOCI & Fair Value Basis Audit (Weight 1) ──
  const hedgeAudit = runHedgeAudit(input, { materiality: safeMateriality });
  if (hedgeAudit.overallStatus !== "INCOMPLETE") {
    for (const w of hedgeAudit.warnings) addWarning(w);
    // RT34-05: Per-sheet + chronologically-sorted same-granularity expected-value-gated cascading downgrade (ZERO cross-sheet collision!)
    const failedAociRfExpBySheetPeriod = new Map<string, number>();
    for (const c of hedgeAudit.checks) {
      if (
        c.status === "FAIL" &&
        c.period &&
        c.kind === "HEDGE_AOCI_ROLLFORWARD_PROOF" &&
        c.title.includes("Rollforward Break") &&
        c.expectedValue !== undefined
      ) {
        failedAociRfExpBySheetPeriod.set(`${c.sheet}\0${c.period}`, c.expectedValue);
      }
    }
    const failedAociPrevExpByNextSheetPeriod = new Map<string, number>();
    const hedgeSnapsBySheetGran = new Map<string, Array<{ sheet: string; period: string; seq: number }>>();
    for (const s of hedgeAudit.schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${parsed.granularity}`;
      let arr = hedgeSnapsBySheetGran.get(gk);
      if (!arr) {
        arr = [];
        hedgeSnapsBySheetGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, period: s.period, seq: parsed.seq });
    }
    for (const [, arr] of hedgeSnapsBySheetGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        const expEnd = failedAociRfExpBySheetPeriod.get(`${arr[i]!.sheet}\0${arr[i]!.period}`);
        if (expEnd !== undefined) {
          failedAociPrevExpByNextSheetPeriod.set(`${arr[i + 1]!.sheet}\0${arr[i + 1]!.period}`, expEnd);
        }
      }
    }
    const isCascadingHedgeDerived = (c: (typeof hedgeAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period) return false;
      if (c.title.includes("Opening Carryforward Break")) {
        const prevExpEnd = failedAociPrevExpByNextSheetPeriod.get(`${c.sheet}\0${c.period}`);
        if (prevExpEnd !== undefined && c.actualValue !== undefined) {
          return Math.abs(c.actualValue - prevExpEnd) <= Math.max(0.5, Math.abs(prevExpEnd) * 1e-4);
        }
      }
      return false;
    };
    const distinctHedgeFails = hedgeAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingHedgeDerived(c));
    const hScore = Math.max(0, Math.round(100 - distinctHedgeFails.length * 24 - hedgeAudit.warningCount * 8));
    pillars.push({
      id: "HEDGE_ASC815",
      name: "ASC 815 / IFRS 9 Derivatives & Hedges",
      status: hedgeAudit.overallStatus,
      score: hScore,
      weight: 1,
      passCount: hedgeAudit.passCount,
      warningCount: hedgeAudit.warningCount,
      failCount: hedgeAudit.failCount,
      headline: `${hedgeAudit.metrics.standardLabel} (${hedgeAudit.metrics.periodCount} periods/hedges${hedgeAudit.metrics.latestEffectivenessRatioPct !== undefined ? ` · Eff ${(hedgeAudit.metrics.latestEffectivenessRatioPct * 100).toFixed(1)}%` : ""}): ${hedgeAudit.passCount} Pass · ${hedgeAudit.warningCount} Warn · ${hedgeAudit.failCount} Fail`,
    });
    for (const c of hedgeAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingHedgeDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "HEDGE_EFFECTIVENESS_PROOF" ||
            c.kind === "HEDGE_CASH_FLOW_SPLIT_PROOF" ||
            c.kind === "HEDGE_AOCI_ROLLFORWARD_PROOF" ||
            c.kind === "HEDGE_FAIR_VALUE_BASIS_PROOF" ||
            c.kind === "HEDGE_EVAL_ERROR");
        pushFlag(
          "HEDGE_ASC815",
          "ASC 815 / IFRS 9 Derivatives & Hedges",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("HEDGE_ASC815", "ASC 815 / IFRS 9 Derivatives & Hedges", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "HEDGE_ASC815",
      name: "ASC 815 / IFRS 9 Derivatives & Hedges",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 815 / IFRS 9 derivatives, hedge effectiveness, or AOCI hedge rollforward schedule detected.",
    });
  }

  // ── Pillar 16: ASC 280 / IFRS 8 & ASU 2023-07 Segment Reporting & Geographic Disaggregation Audit (Weight 1) ──
  const segmentAudit = runSegmentAudit(input, { materiality: safeMateriality });
  if (segmentAudit.overallStatus !== "INCOMPLETE") {
    for (const w of segmentAudit.warnings) addWarning(w);
    // RT35-12: Root-cause cascading deduplication — if a single segment Total Revenue cell breaks CHECK 1A (Composition),
    // downgrade strictly cascading CHECK 1B (Consolidated Roll-Up) and CHECK 2A (ASU 2023-07 Expenses on same segment) from CRITICAL to HIGH!
    const failedSegCompKeys = new Set<string>();
    const failedSegCompSheets = new Set<string>();
    for (const c of segmentAudit.checks) {
      if (c.status === "FAIL" && c.title.includes("Segment Revenue Composition Break") && c.period) {
        failedSegCompKeys.add(`${c.sheet}\0${c.period}`);
        failedSegCompSheets.add(c.sheet);
      }
    }
    const isCascadingSegDerived = (c: (typeof segmentAudit.checks)[number]) => {
      if (c.status !== "FAIL") return false;
      if (c.title.includes("Consolidated Segment Revenue Roll-Up Break") && failedSegCompSheets.has(c.sheet)) return true;
      if (c.title.includes("Significant Segment Expenses Break") && c.period && failedSegCompKeys.has(`${c.sheet}\0${c.period}`)) return true;
      return false;
    };
    const distinctSegFails = segmentAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSegDerived(c));
    const segScore = Math.max(0, Math.round(100 - distinctSegFails.length * 24 - segmentAudit.warningCount * 8));
    pillars.push({
      id: "SEGMENT_ASC280",
      name: "ASC 280 / IFRS 8 Segment Reporting",
      status: segmentAudit.overallStatus,
      score: segScore,
      weight: 1,
      passCount: segmentAudit.passCount,
      warningCount: segmentAudit.warningCount,
      failCount: segmentAudit.failCount,
      headline: `${segmentAudit.metrics.standardLabel} (${segmentAudit.metrics.reportableSegmentCount} segments${segmentAudit.metrics.reportableExternalRevCoveragePct !== undefined ? ` · ${(segmentAudit.metrics.reportableExternalRevCoveragePct * 100).toFixed(1)}% Rev` : ""}): ${segmentAudit.passCount} Pass · ${segmentAudit.warningCount} Warn · ${segmentAudit.failCount} Fail`,
    });
    for (const c of segmentAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSegDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "SEG_REVENUE_ROLLUP_PROOF" ||
            c.kind === "SEG_PROFIT_BRIDGE_PROOF" ||
            c.kind === "SEG_75PCT_THRESHOLD_PROOF" ||
            c.kind === "SEG_EVAL_ERROR");
        pushFlag(
          "SEGMENT_ASC280",
          "ASC 280 / IFRS 8 Segment Reporting",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SEGMENT_ASC280", "ASC 280 / IFRS 8 Segment Reporting", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SEGMENT_ASC280",
      name: "ASC 280 / IFRS 8 Segment Reporting",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 280 / IFRS 8 operating segment roll-up or geographic disaggregation schedule detected.",
    });
  }

  // ── Pillar 17: ASC 410/420/450/460 & IAS 37 ARO, Restructuring, Warranty & Contingencies Audit (Weight 4) ──
  const provisionAudit = runProvisionAudit(input, { materiality: safeMateriality });
  if (provisionAudit.overallStatus !== "INCOMPLETE") {
    for (const w of provisionAudit.warnings) addWarning(w);
    // Expected-value-gated cascading downgrade: if a reserve rollforward breaks, avoid double-CRITICAL on derived Opening Carryforward!
    const failedProvRfExpByKey = new Map<string, number>();
    for (const c of provisionAudit.checks) {
      if (c.status === "FAIL" && c.period && c.title.includes("Rollforward Break") && c.expectedValue !== undefined) {
        failedProvRfExpByKey.set(`${c.sheet}\0${c.kind}\0${c.period}`, c.expectedValue);
      }
    }
    const provSnapsBySheetGran = new Map<string, Array<{ sheet: string; period: string; seq: number }>>();
    for (const s of provisionAudit.schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${parsed.granularity}`;
      let arr = provSnapsBySheetGran.get(gk);
      if (!arr) {
        arr = [];
        provSnapsBySheetGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, period: s.period, seq: parsed.seq });
    }
    const prevExpByNextKey = new Map<string, number>();
    for (const [, arr] of provSnapsBySheetGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        for (const k of [
          "PROV_ARO_ROLLFORWARD_PROOF",
          "PROV_RESTRUCTURING_ROLLFORWARD_PROOF",
          "PROV_WARRANTY_ROLLFORWARD_PROOF",
          "PROV_CONTINGENCY_RANGE_PROOF",
        ]) {
          const expEnd = failedProvRfExpByKey.get(`${arr[i]!.sheet}\0${k}\0${arr[i]!.period}`);
          if (expEnd !== undefined) {
            prevExpByNextKey.set(`${arr[i + 1]!.sheet}\0${k}\0${arr[i + 1]!.period}`, expEnd);
          }
        }
      }
    }
    // RT36-09: Expected-value-gated cascading downgrade across Opening Carryforward, ARO Current/Non-Current Split & Unaccrued Exposure!
    const provSnapBySheetPeriod = new Map<string, (typeof provisionAudit.schedule)[number]>();
    for (const s of provisionAudit.schedule) {
      const k = `${s.sheet}\0${s.period}`;
      if (!provSnapBySheetPeriod.has(k)) provSnapBySheetPeriod.set(k, s);
    }
    const isCascadingProvDerived = (c: (typeof provisionAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period) return false;
      if (c.title.includes("Opening Carryforward Break")) {
        const prevExp = prevExpByNextKey.get(`${c.sheet}\0${c.kind}\0${c.period}`);
        return prevExp !== undefined && c.actualValue !== undefined && Math.abs(c.actualValue - prevExp) <= Math.max(0.5, Math.abs(prevExp) * 1e-4);
      }
      if (c.title.includes("ARO Current / Non-Current Split Break")) {
        const expEnd = failedProvRfExpByKey.get(`${c.sheet}\0PROV_ARO_ROLLFORWARD_PROOF\0${c.period}`);
        return expEnd !== undefined && c.expectedValue !== undefined && Math.abs(c.expectedValue - expEnd) <= Math.max(0.5, Math.abs(expEnd) * 1e-4);
      }
      if (c.title.includes("Unaccrued Reasonably Possible Exposure Break")) {
        const expEnd = failedProvRfExpByKey.get(`${c.sheet}\0PROV_CONTINGENCY_RANGE_PROOF\0${c.period}`);
        const snap = provSnapBySheetPeriod.get(`${c.sheet}\0${c.period}`);
        if (expEnd !== undefined && snap?.lossRangeHigh !== undefined && c.actualValue !== undefined) {
          const expUnaccAtRf = Math.max(0, snap.lossRangeHigh - expEnd);
          return Math.abs(c.actualValue - expUnaccAtRf) <= Math.max(0.5, Math.abs(expUnaccAtRf) * 1e-4);
        }
      }
      return false;
    };
    const distinctProvFails = provisionAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingProvDerived(c));
    const provScore = Math.max(0, Math.round(100 - distinctProvFails.length * 24 - provisionAudit.warningCount * 8));
    pillars.push({
      id: "PROVISIONS_ASC410",
      name: "ASC 410/450 ARO & Provisions",
      status: provisionAudit.overallStatus,
      score: provScore,
      weight: 1,
      passCount: provisionAudit.passCount,
      warningCount: provisionAudit.warningCount,
      failCount: provisionAudit.failCount,
      headline: `${provisionAudit.metrics.standardLabel} (${provisionAudit.metrics.periodCount} periods): ${provisionAudit.passCount} Pass · ${provisionAudit.warningCount} Warn · ${provisionAudit.failCount} Fail`,
    });
    for (const c of provisionAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingProvDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "PROV_ARO_ROLLFORWARD_PROOF" ||
            c.kind === "PROV_RESTRUCTURING_ROLLFORWARD_PROOF" ||
            c.kind === "PROV_WARRANTY_ROLLFORWARD_PROOF" ||
            c.kind === "PROV_CONTINGENCY_RANGE_PROOF" ||
            c.kind === "PROV_EVAL_ERROR");
        pushFlag(
          "PROVISIONS_ASC410",
          "ASC 410/450 ARO & Provisions",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("PROVISIONS_ASC410", "ASC 410/450 ARO & Provisions", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PROVISIONS_ASC410",
      name: "ASC 410/450 ARO & Provisions",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 410 ARO, ASC 420 restructuring, ASC 460 warranty, or ASC 450 legal contingency schedule detected.",
    });
  }

  // ── Pillar 18: ASC 810 / ASC 323 & IFRS 10 Intercompany Consolidation, NCI & Equity-Method Audit (Weight 4) ──
  const consolidationAudit = runConsolidationAudit(input, { materiality: safeMateriality });
  if (consolidationAudit.overallStatus !== "INCOMPLETE") {
    for (const w of consolidationAudit.warnings) addWarning(w);
    const failedConRfExpByKey = new Map<string, number>();
    for (const c of consolidationAudit.checks) {
      if (c.status === "FAIL" && c.period && c.title.includes("Rollforward Break") && c.expectedValue !== undefined) {
        failedConRfExpByKey.set(`${c.sheet}\0${c.kind}\0${c.period}`, c.expectedValue);
      }
    }
    const conSnapsBySheetGran = new Map<string, Array<{ sheet: string; period: string; seq: number }>>();
    for (const s of consolidationAudit.schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${parsed.granularity}`;
      let arr = conSnapsBySheetGran.get(gk);
      if (!arr) {
        arr = [];
        conSnapsBySheetGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, period: s.period, seq: parsed.seq });
    }
    const prevConExpByNextKey = new Map<string, number>();
    for (const [, arr] of conSnapsBySheetGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        for (const k of ["CONSOL_NCI_ROLLFORWARD_PROOF", "CONSOL_EQUITY_METHOD_PROOF"]) {
          const expEnd = failedConRfExpByKey.get(`${arr[i]!.sheet}\0${k}\0${arr[i]!.period}`);
          if (expEnd !== undefined) {
            prevConExpByNextKey.set(`${arr[i + 1]!.sheet}\0${k}\0${arr[i + 1]!.period}`, expEnd);
          }
        }
      }
    }
    // RT37-13: Expand expected-value-gated cascading downgrades across BS Identity, NCI Attribution, NCI Rollforward & Equity-Method Rollforward!
    const failedBsRollupSheets = new Set<string>();
    const failedNciShareByKey = new Map<string, { exp: number; act: number }>();
    const failedEmEarnByKey = new Map<string, { exp: number; act: number }>();
    for (const c of consolidationAudit.checks) {
      if (c.status !== "FAIL") continue;
      if (
        (c.title.includes("Consolidating Roll-Up Break:") &&
          /\b(?:total\s+assets|total\s+liabilities|total\s+(?:stockholders'?\s+|shareholders'?\s+)?equity)\b/i.test(c.title)) ||
        c.title.includes("Uneliminated Intercompany Balance Break:")
      ) {
        failedBsRollupSheets.add(c.sheet);
      }
      if (c.period && c.title.includes("NCI Share of Subsidiary Net Income Break") && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedNciShareByKey.set(`${c.sheet}\0${c.period}`, { exp: c.expectedValue, act: c.actualValue });
      }
      if (c.period && c.title.includes("ASC 323 Equity in Earnings of Affiliates Break") && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedEmEarnByKey.set(`${c.sheet}\0${c.period}`, { exp: c.expectedValue, act: c.actualValue });
      }
    }
    const isCascadingConDerived = (c: (typeof consolidationAudit.checks)[number]) => {
      if (c.status !== "FAIL") return false;
      if (c.title.includes("Consolidated Balance Sheet Out-of-Balance Break")) {
        return failedBsRollupSheets.has(c.sheet);
      }
      if (!c.period) return false;
      if (c.title.includes("Opening Carryforward Break")) {
        const prevExp = prevConExpByNextKey.get(`${c.sheet}\0${c.kind}\0${c.period}`);
        return prevExp !== undefined && c.actualValue !== undefined && Math.abs(c.actualValue - prevExp) <= Math.max(0.5, Math.abs(prevExp) * 1e-4);
      }
      if (c.title.includes("Consolidated Net Income Attribution Break") || c.title.includes("ASC 810 NCI Rollforward Break")) {
        const nciDelta = failedNciShareByKey.get(`${c.sheet}\0${c.period}`);
        if (nciDelta && c.expectedValue !== undefined && c.actualValue !== undefined) {
          const correctedExp = c.expectedValue + (nciDelta.exp - nciDelta.act);
          return Math.abs(c.actualValue - correctedExp) <= Math.max(0.5, Math.abs(correctedExp) * 1e-4);
        }
      }
      if (c.title.includes("ASC 323 Equity-Method Rollforward Break")) {
        const emDelta = failedEmEarnByKey.get(`${c.sheet}\0${c.period}`);
        if (emDelta && c.expectedValue !== undefined && c.actualValue !== undefined) {
          const correctedExp = c.expectedValue + (emDelta.exp - emDelta.act);
          return Math.abs(c.actualValue - correctedExp) <= Math.max(0.5, Math.abs(correctedExp) * 1e-4);
        }
      }
      return false;
    };
    const distinctConFails = consolidationAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingConDerived(c));
    const conScore = Math.max(0, Math.round(100 - distinctConFails.length * 24 - consolidationAudit.warningCount * 8));
    pillars.push({
      id: "CONSOLIDATION_ASC810",
      name: "ASC 810 Consolidation, NCI & Equity-Method",
      status: consolidationAudit.overallStatus,
      score: conScore,
      weight: 1,
      passCount: consolidationAudit.passCount,
      warningCount: consolidationAudit.warningCount,
      failCount: consolidationAudit.failCount,
      headline: `${consolidationAudit.metrics.standardLabel} (${consolidationAudit.rollupLines.length} roll-up lines · ${consolidationAudit.metrics.periodCount} periods): ${consolidationAudit.passCount} Pass · ${consolidationAudit.warningCount} Warn · ${consolidationAudit.failCount} Fail`,
    });
    for (const c of consolidationAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingConDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "CONSOL_ROLLUP_PROOF" ||
            c.kind === "CONSOL_ELIM_PROOF" ||
            c.kind === "CONSOL_NCI_ROLLFORWARD_PROOF" ||
            c.kind === "CONSOL_EQUITY_METHOD_PROOF" ||
            c.kind === "CONSOL_EVAL_ERROR");
        pushFlag(
          "CONSOLIDATION_ASC810",
          "ASC 810 Consolidation, NCI & Equity-Method",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CONSOLIDATION_ASC810", "ASC 810 Consolidation, NCI & Equity-Method", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CONSOLIDATION_ASC810",
      name: "ASC 810 Consolidation, NCI & Equity-Method",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 810 consolidating worksheet, intercompany elimination, NCI rollforward, or ASC 323 equity-method schedule detected.",
    });
  }

  // ── Pillar 19: ASC 230 / IAS 7 Statement of Cash Flows, Working Capital Bridge & Free Cash Flow Audit (Weight 4) ──
  const cashFlowAudit = runCashFlowAudit(input, { materiality: safeMateriality });
  if (cashFlowAudit.overallStatus !== "INCOMPLETE") {
    for (const w of cashFlowAudit.warnings) addWarning(w);
    // RT38-10 & RT38-15: Expected-value-gated cascading downgrades across Net Change, FCF, Ending Cash Rollforward, ASU 2016-18 Restricted Cash & Opening Carryforward!
    const failedCfCfoDeltaByKey = new Map<string, number>();
    const failedCfSubDeltaByKey = new Map<string, number>();
    const failedCfNetChgDeltaByKey = new Map<string, number>();
    const failedCfEndExpByKey = new Map<string, number>();
    for (const c of cashFlowAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}\0${c.period}`;
      if (
        c.title.includes("Operating Cash Flow Reconciliation Break") ||
        c.title.includes("Direct-Method Operating Cash Flow Break")
      ) {
        failedCfCfoDeltaByKey.set(k, c.expectedValue - c.actualValue);
        failedCfSubDeltaByKey.set(k, (failedCfSubDeltaByKey.get(k) ?? 0) + (c.expectedValue - c.actualValue));
      } else if (
        c.title.includes("Investing Cash Flow (CFI) Subtotal Break") ||
        c.title.includes("Financing Cash Flow (CFF) Subtotal Break")
      ) {
        failedCfSubDeltaByKey.set(k, (failedCfSubDeltaByKey.get(k) ?? 0) + (c.expectedValue - c.actualValue));
      } else if (c.title.includes("Net Change in Cash Reconciliation Break")) {
        failedCfNetChgDeltaByKey.set(k, c.expectedValue - c.actualValue);
      } else if (c.title.includes("Cash & Equivalents Rollforward Break")) {
        failedCfEndExpByKey.set(k, c.expectedValue);
      }
    }
    const cfSnapsBySheetGran = new Map<string, Array<{ sheet: string; period: string; seq: number }>>();
    for (const s of cashFlowAudit.schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${parsed.granularity}`;
      let arr = cfSnapsBySheetGran.get(gk);
      if (!arr) {
        arr = [];
        cfSnapsBySheetGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, period: s.period, seq: parsed.seq });
    }
    const prevCfEndExpByNextKey = new Map<string, number>();
    for (const [, arr] of cfSnapsBySheetGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        const expEnd = failedCfEndExpByKey.get(`${arr[i]!.sheet}\0${arr[i]!.period}`);
        if (expEnd !== undefined) {
          prevCfEndExpByNextKey.set(`${arr[i + 1]!.sheet}\0${arr[i + 1]!.period}`, expEnd);
        }
      }
    }
    const cfCascadeTol = (ref: number) => Math.max(safeMateriality ?? 0, 0.5, Math.abs(ref) * 1e-6);
    const isCascadingCfDerived = (c: (typeof cashFlowAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period) return false;
      const k = `${c.sheet}\0${c.period}`;
      if (c.title.includes("Cash Opening Carryforward Break")) {
        const prevExp = prevCfEndExpByNextKey.get(k);
        return prevExp !== undefined && c.actualValue !== undefined && Math.abs(c.actualValue - prevExp) <= cfCascadeTol(prevExp);
      }
      if (c.title.includes("Net Change in Cash Reconciliation Break") && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const subDelta = failedCfSubDeltaByKey.get(k);
        if (subDelta !== undefined) {
          const corrected = c.expectedValue + subDelta;
          return Math.abs(c.actualValue - corrected) <= cfCascadeTol(corrected);
        }
      }
      if (c.title.includes("Free Cash Flow Reconciliation Break") && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const cfoDelta = failedCfCfoDeltaByKey.get(k);
        if (cfoDelta !== undefined) {
          const corrected = c.expectedValue + cfoDelta;
          return Math.abs(c.actualValue - corrected) <= cfCascadeTol(corrected);
        }
      }
      if (c.title.includes("Cash & Equivalents Rollforward Break") && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const delta = failedCfNetChgDeltaByKey.get(k) ?? failedCfSubDeltaByKey.get(k);
        if (delta !== undefined) {
          const corrected = c.expectedValue + delta;
          return Math.abs(c.actualValue - corrected) <= cfCascadeTol(corrected);
        }
      }
      if (c.title.includes("ASU 2016-18 Restricted Cash Reconciliation Break") && c.expectedValue !== undefined) {
        const expEnd = failedCfEndExpByKey.get(k);
        if (expEnd !== undefined && Math.abs(c.expectedValue - expEnd) <= cfCascadeTol(expEnd)) {
          return true;
        }
      }
      return false;
    };
    const distinctCfFails = cashFlowAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingCfDerived(c));
    const cfScore = Math.max(0, Math.round(100 - distinctCfFails.length * 24 - cashFlowAudit.warningCount * 8));
    pillars.push({
      id: "CASHFLOW_ASC230",
      name: "ASC 230 / IAS 7 Cash Flow & FCF",
      status: cashFlowAudit.overallStatus,
      score: cfScore,
      weight: 1,
      passCount: cashFlowAudit.passCount,
      warningCount: cashFlowAudit.warningCount,
      failCount: cashFlowAudit.failCount,
      headline: `${cashFlowAudit.metrics.standardLabel} (${cashFlowAudit.metrics.methodLabel}, ${cashFlowAudit.metrics.periodCount} periods): ${cashFlowAudit.passCount} Pass · ${cashFlowAudit.warningCount} Warn · ${cashFlowAudit.failCount} Fail`,
    });
    for (const c of cashFlowAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingCfDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "CF_OPERATING_PROOF" ||
            c.kind === "CF_INVESTING_FINANCING_PROOF" ||
            c.kind === "CF_CASH_BRIDGE_PROOF" ||
            c.kind === "CF_FCF_QUALITY_PROOF" ||
            c.kind === "CF_EVAL_ERROR");
        pushFlag(
          "CASHFLOW_ASC230",
          "ASC 230 / IAS 7 Cash Flow & FCF",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CASHFLOW_ASC230", "ASC 230 / IAS 7 Cash Flow & FCF", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CASHFLOW_ASC230",
      name: "ASC 230 / IAS 7 Cash Flow & FCF",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 230 / IAS 7 Statement of Cash Flows or Free Cash Flow reconciliation detected.",
    });
  }

  // ── Pillar 20: ASC 505 / IAS 1 Statement of Stockholders' Equity, Retained Earnings, Treasury & Shares Audit (Weight 1) ──
  const equityAudit = runEquityAudit(input, { materiality: safeMateriality });
  if (equityAudit.overallStatus !== "INCOMPLETE") {
    for (const w of equityAudit.warnings) addWarning(w);
    // RT39-07: Key rollforward failures by accountKey (RE / AOCI / TREASURY / SHARES) so RE, AOCI & Treasury NEVER collide!
    const failedEqRfExpByKey = new Map<string, number>();
    // RT39-08: Track Path A horizontal break variances per sheet & Path B share-count primary breaks per sheet+period!
    const horizFailDiffsBySheet = new Map<string, number[]>();
    const shareBridgeFailedBySheetPeriod = new Set<string>();
    const sharesIssuedFailedBySheetPeriod = new Set<string>();
    for (const c of equityAudit.checks) {
      if (c.status !== "FAIL") continue;
      if (c.period && c.title.includes("Rollforward Break") && c.expectedValue !== undefined) {
        const acct = c.accountKey ?? c.kind;
        failedEqRfExpByKey.set(`${c.sheet}\0${acct}\0${c.period}`, c.expectedValue);
      }
      if (c.kind === "EQ_HORIZONTAL_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const arr = horizFailDiffsBySheet.get(c.sheet) ?? [];
        arr.push(Math.abs(c.actualValue - c.expectedValue));
        horizFailDiffsBySheet.set(c.sheet, arr);
      }
      if (c.period && c.accountKey === "SHARES_BRIDGE") {
        shareBridgeFailedBySheetPeriod.add(`${c.sheet}\0${c.period}`);
      }
      if (c.period && (c.accountKey === "SHARES_ISSUED" || c.accountKey === "SHARES_TREASURY_EXCEEDS_ISSUED")) {
        sharesIssuedFailedBySheetPeriod.add(`${c.sheet}\0${c.period}`);
      }
    }
    const eqSnapsBySheetGran = new Map<string, Array<{ sheet: string; period: string; seq: number }>>();
    for (const s of equityAudit.schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${parsed.granularity}`;
      let arr = eqSnapsBySheetGran.get(gk);
      if (!arr) {
        arr = [];
        eqSnapsBySheetGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, period: s.period, seq: parsed.seq });
    }
    const prevEqExpByNextKey = new Map<string, number>();
    for (const [, arr] of eqSnapsBySheetGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        for (const acct of ["RE", "AOCI", "TREASURY", "SHARES"]) {
          const expEnd = failedEqRfExpByKey.get(`${arr[i]!.sheet}\0${acct}\0${arr[i]!.period}`);
          if (expEnd !== undefined) {
            prevEqExpByNextKey.set(`${arr[i + 1]!.sheet}\0${acct}\0${arr[i + 1]!.period}`, expEnd);
          }
        }
      }
    }
    const eqCascadeTol = (ref: number) => Math.max(safeMateriality ?? 0, 1, Math.abs(ref) * 1e-4);
    const isCascadingEqDerived = (c: (typeof equityAudit.checks)[number]) => {
      if (c.status !== "FAIL") return false;
      // 1. Chronological Opening Carryforward Break cascading from prior period Rollforward Break of the SAME account!
      if (c.period && c.title.includes("Opening Carryforward Break")) {
        const acct = c.accountKey ?? c.kind;
        const prevExp = prevEqExpByNextKey.get(`${c.sheet}\0${acct}\0${c.period}`);
        return prevExp !== undefined && c.actualValue !== undefined && Math.abs(c.actualValue - prevExp) <= eqCascadeTol(prevExp);
      }
      // 2. RT39-08: Path A matrix vertical column rollforward break with variance matching a horizontal cross-foot break on the same sheet!
      if (
        !c.period &&
        c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" &&
        c.expectedValue !== undefined &&
        c.actualValue !== undefined
      ) {
        const vDiff = Math.abs(c.actualValue - c.expectedValue);
        const hDiffs = horizFailDiffsBySheet.get(c.sheet) ?? [];
        return hDiffs.some((hd) => Math.abs(vDiff - hd) <= eqCascadeTol(hd));
      }
      // 3. RT39-08: Path B Par Value Break or Share Count Bridge Break cascading from a Shares Issued failure in the same sheet+period!
      if (c.period) {
        const spk = `${c.sheet}\0${c.period}`;
        if (c.accountKey === "PAR_VALUE" && (shareBridgeFailedBySheetPeriod.has(spk) || sharesIssuedFailedBySheetPeriod.has(spk))) {
          return true;
        }
        if (c.accountKey === "SHARES_BRIDGE" && sharesIssuedFailedBySheetPeriod.has(spk)) {
          return true;
        }
      }
      return false;
    };
    const distinctEqFails = equityAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingEqDerived(c));
    const eqScore = Math.max(0, Math.round(100 - distinctEqFails.length * 24 - equityAudit.warningCount * 8));
    pillars.push({
      id: "EQUITY_ASC505",
      name: "ASC 505 / IAS 1 Stockholders' Equity",
      status: equityAudit.overallStatus,
      score: eqScore,
      weight: 1,
      passCount: equityAudit.passCount,
      warningCount: equityAudit.warningCount,
      failCount: equityAudit.failCount,
      headline: `${equityAudit.metrics.standardLabel} (${equityAudit.metrics.matrixRowCount} matrix rows · ${equityAudit.metrics.periodCount} periods): ${equityAudit.passCount} Pass · ${equityAudit.warningCount} Warn · ${equityAudit.failCount} Fail`,
    });
    for (const c of equityAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingEqDerived(c);
        const isCriticalPrimary =
          !isDerived &&
          (c.kind === "EQ_HORIZONTAL_PROOF" ||
            c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" ||
            c.kind === "EQ_SHARE_COUNT_PROOF" ||
            c.kind === "EQ_DIVIDEND_BUYBACK_PROOF" ||
            c.kind === "EQ_EVAL_ERROR");
        pushFlag(
          "EQUITY_ASC505",
          "ASC 505 / IAS 1 Stockholders' Equity",
          isCriticalPrimary ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("EQUITY_ASC505", "ASC 505 / IAS 1 Stockholders' Equity", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EQUITY_ASC505",
      name: "ASC 505 / IAS 1 Stockholders' Equity",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 505 / IAS 1 Statement of Stockholders' Equity, Retained Earnings, Treasury Stock, or Share Count schedule detected.",
    });
  }

  // ── Pillar 21: ASC 820 / IFRS 13 Fair Value Measurement Hierarchy & Level 3 Rollforward Audit (Weight 4) ──
  const fairValueAudit = runFairValueAudit(input, { materiality: safeMateriality });
  if (fairValueAudit.overallStatus !== "INCOMPLETE") {
    for (const w of fairValueAudit.warnings) addWarning(w);
    // RT40-13: Isolate horizontal diffs by (sheet, section) and cascade ONLY to TOT-column vertical proofs;
    //          also isolate L3 rollforward failures by (sheet, accountKey, period) AND cascade L3_EARNINGS_SPLIT -> L3_ROLLFORWARD!
    const fvHorizDiffsBySheetSec = new Map<string, number[]>();
    const fvL3FailedExpByKey = new Map<string, number>();
    const fvEarningsSplitDiffBySheetSecPeriod = new Map<string, number>();
    const extractSecFromAcct = (acct?: string): string => {
      if (!acct) return "GENERAL";
      if (acct.includes("LIABILITIES")) return "LIABILITIES";
      if (acct.includes("ASSETS")) return "ASSETS";
      return "GENERAL";
    };
    for (const c of fairValueAudit.checks) {
      if (c.status !== "FAIL") continue;
      if (c.kind === "FV_HIERARCHY_HORIZONTAL_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const sec = extractSecFromAcct(c.accountKey);
        const key = `${c.sheet}\0${sec}`;
        const arr = fvHorizDiffsBySheetSec.get(key) ?? [];
        arr.push(Math.abs(c.actualValue - c.expectedValue));
        fvHorizDiffsBySheetSec.set(key, arr);
      }
      if (c.period && c.title.includes("Level 3 Rollforward Break") && c.expectedValue !== undefined) {
        fvL3FailedExpByKey.set(`${c.sheet}\0${c.accountKey ?? "L3_ROLLFORWARD"}\0${c.period}`, c.expectedValue);
      }
      if (
        c.period &&
        c.accountKey?.startsWith("L3_EARNINGS_SPLIT") &&
        c.expectedValue !== undefined &&
        c.actualValue !== undefined
      ) {
        const secTag = c.accountKey.replace("L3_EARNINGS_SPLIT_", "");
        fvEarningsSplitDiffBySheetSecPeriod.set(`${c.sheet}\0${secTag}\0${c.period}`, Math.abs(c.actualValue - c.expectedValue));
      }
    }
    const fvSnapsBySheetSecGran = new Map<string, Array<{ sheet: string; section: string; period: string; seq: number }>>();
    for (const s of fairValueAudit.level3Schedule) {
      const parsed = parsePureTemporalPeriod(s.period);
      if (!parsed) continue;
      const gk = `${s.sheet}\0${s.section}\0${parsed.granularity}`;
      let arr = fvSnapsBySheetSecGran.get(gk);
      if (!arr) {
        arr = [];
        fvSnapsBySheetSecGran.set(gk, arr);
      }
      arr.push({ sheet: s.sheet, section: s.section, period: s.period, seq: parsed.seq });
    }
    const prevL3ExpByNextKey = new Map<string, number>();
    for (const [, arr] of fvSnapsBySheetSecGran.entries()) {
      arr.sort((a, b) => a.seq - b.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        if (arr[i + 1]!.seq !== arr[i]!.seq + 1) continue;
        const acctKey = `L3_ROLLFORWARD_${arr[i]!.section}`;
        const expEnd = fvL3FailedExpByKey.get(`${arr[i]!.sheet}\0${acctKey}\0${arr[i]!.period}`);
        if (expEnd !== undefined) {
          prevL3ExpByNextKey.set(`${arr[i + 1]!.sheet}\0${acctKey}\0${arr[i + 1]!.period}`, expEnd);
        }
      }
    }
    const fvCascadeTol = (ref: number) => Math.max(safeMateriality ?? 0, 1, Math.abs(ref) * 1e-4);
    const isCascadingFvDerived = (c: (typeof fairValueAudit.checks)[number]) => {
      if (c.status !== "FAIL") return false;
      // 1. Chronological Level 3 Opening Carryforward Break cascading from prior period Rollforward Break of the SAME section!
      if (c.period && c.title.includes("Level 3 Opening Carryforward Break")) {
        const prevExp = prevL3ExpByNextKey.get(`${c.sheet}\0${c.accountKey ?? "L3_ROLLFORWARD"}\0${c.period}`);
        return prevExp !== undefined && c.actualValue !== undefined && Math.abs(c.actualValue - prevExp) <= fvCascadeTol(prevExp);
      }
      // 2. Hierarchy Vertical Roll-Up Break on TOT column ONLY when a horizontal break exists in the SAME (sheet, section) with matching variance!
      if (
        c.kind === "FV_HIERARCHY_VERTICAL_PROOF" &&
        c.accountKey?.includes("_TOT_") &&
        c.expectedValue !== undefined &&
        c.actualValue !== undefined
      ) {
        const sec = extractSecFromAcct(c.accountKey);
        const vDiff = Math.abs(c.actualValue - c.expectedValue);
        const hDiffs = fvHorizDiffsBySheetSec.get(`${c.sheet}\0${sec}`) ?? [];
        return hDiffs.some((hd) => Math.abs(vDiff - hd) <= fvCascadeTol(hd));
      }
      // 3. Level 3 Rollforward Break cascading from a Level 3 Earnings Split Break of identical variance in the SAME (sheet, section, period)!
      if (
        c.period &&
        c.title.includes("Level 3 Rollforward Break") &&
        c.accountKey?.startsWith("L3_ROLLFORWARD_") &&
        c.expectedValue !== undefined &&
        c.actualValue !== undefined
      ) {
        const secTag = c.accountKey.replace("L3_ROLLFORWARD_", "");
        const splitDiff = fvEarningsSplitDiffBySheetSecPeriod.get(`${c.sheet}\0${secTag}\0${c.period}`);
        const rfDiff = Math.abs(c.actualValue - c.expectedValue);
        return splitDiff !== undefined && Math.abs(rfDiff - splitDiff) <= fvCascadeTol(splitDiff);
      }
      return false;
    };
    const distinctFvFails = fairValueAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingFvDerived(c));
    const fvScore = Math.max(0, Math.round(100 - distinctFvFails.length * 24 - fairValueAudit.warningCount * 8));
    pillars.push({
      id: "FAIRVALUE_ASC820",
      name: "ASC 820 / IFRS 13 Fair Value",
      status: fairValueAudit.overallStatus,
      score: fvScore,
      weight: 1,
      passCount: fairValueAudit.passCount,
      warningCount: fairValueAudit.warningCount,
      failCount: fairValueAudit.failCount,
      headline: `${fairValueAudit.metrics.standardLabel} (${fairValueAudit.metrics.hierarchyRowCount} hierarchy rows · ${fairValueAudit.metrics.level3PeriodCount} L3 periods · ${fairValueAudit.metrics.inputBoundCount} inputs): ${fairValueAudit.passCount} Pass · ${fairValueAudit.warningCount} Warn · ${fairValueAudit.failCount} Fail`,
    });
    for (const c of fairValueAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingFvDerived(c);
        pushFlag(
          "FAIRVALUE_ASC820",
          "ASC 820 / IFRS 13 Fair Value",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("FAIRVALUE_ASC820", "ASC 820 / IFRS 13 Fair Value", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "FAIRVALUE_ASC820",
      name: "ASC 820 / IFRS 13 Fair Value",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 820 / IFRS 13 Fair Value Hierarchy (Level 1/2/3), Level 3 Rollforward, or Unobservable Input schedule detected.",
    });
  }

  // ── Pillar 22: ASC 835-30 / IFRS 9 Debt Issuance Costs, Bond Discount/Premium & EIR Amortization (Weight 4) ──
  const debtAmortAudit = runDebtAmortAudit(input, { materiality: safeMateriality });
  if (debtAmortAudit.overallStatus !== "INCOMPLETE") {
    for (const w of debtAmortAudit.warnings) addWarning(w);
    // RT41-09: Exact causal cascading — match exact prior period for Opening Carryforward, cascade Interest->Amortization,
    //          cascade Carrying Value->Rollforward/Maturity Par, and NEVER mask Over-Amortized Negative / Unamortized breaks!
    const eirInterestFailPeriods = new Set<string>();
    const eirAmortFailPeriods = new Set<string>();
    const eirCvFailPeriods = new Set<string>();
    const eirRollforwardFailBySheetPeriod = new Map<string, number>();
    for (const c of debtAmortAudit.checks) {
      if (c.status !== "FAIL") continue;
      if (c.period && c.kind === "EIR_INTEREST_EXPENSE_PROOF") {
        eirInterestFailPeriods.add(`${c.sheet}\0${c.period}`);
      }
      if (c.period && c.kind === "EIR_AMORTIZATION_BRIDGE") {
        eirAmortFailPeriods.add(`${c.sheet}\0${c.period}`);
      }
      if (c.period && c.kind === "EIR_CARRYING_VALUE_PROOF") {
        eirCvFailPeriods.add(`${c.sheet}\0${c.period}`);
      }
      if (c.period && c.title.startsWith("Carrying Value Rollforward Break") && c.expectedValue !== undefined) {
        eirRollforwardFailBySheetPeriod.set(`${c.sheet}\0${c.period}`, c.expectedValue);
      }
    }
    const eirCascadeTol = (ref: number) => Math.max(safeMateriality ?? 0, 0.05, Math.abs(ref) * 1e-4);
    const isCascadingEirDerived = (c: (typeof debtAmortAudit.checks)[number]) => {
      if (c.status !== "FAIL") return false;
      const spk = c.period ? `${c.sheet}\0${c.period}` : "";
      // 1. Amortization Bridge Break caused by Effective Interest or Cash Coupon typo on the SAME (sheet, period)
      if (c.period && c.kind === "EIR_AMORTIZATION_BRIDGE" && eirInterestFailPeriods.has(spk)) {
        return true;
      }
      // 2. Carrying Value Rollforward Break caused by Net Carrying Value Break or Amortization Break on the SAME (sheet, period)
      //    (NEVER mask Over-Amortized Negative / Unamortized Rollforward / unrelated Opening Carryforward!)
      if (
        c.period &&
        c.title.startsWith("Carrying Value Rollforward Break") &&
        (eirCvFailPeriods.has(spk) || eirAmortFailPeriods.has(spk) || eirInterestFailPeriods.has(spk))
      ) {
        return true;
      }
      // 3. Maturity Par Convergence Break caused by Net Carrying Value Break on the SAME (sheet, period)
      if (c.period && c.title.startsWith("Maturity Par Convergence Break") && eirCvFailPeriods.has(spk)) {
        return true;
      }
      // 4. Opening Carryforward Break caused by the EXACT immediately preceding period's Carrying Value Rollforward Break!
      if (c.period && c.title.includes("Opening Carryforward Break") && c.actualValue !== undefined) {
        const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
        if (mPrev) {
          const prevPeriod = mPrev[1]!.trim();
          const prevExp = eirRollforwardFailBySheetPeriod.get(`${c.sheet}\0${prevPeriod}`);
          if (prevExp !== undefined && Math.abs(c.actualValue - prevExp) <= eirCascadeTol(prevExp)) {
            return true;
          }
        }
      }
      return false;
    };
    const distinctEirFails = debtAmortAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingEirDerived(c));
    const eirScore = Math.max(0, Math.round(100 - distinctEirFails.length * 24 - debtAmortAudit.warningCount * 8));
    pillars.push({
      id: "DEBT_AMORT_ASC835",
      name: "ASC 835-30 / IFRS 9 EIR & DIC",
      status: debtAmortAudit.overallStatus,
      score: eirScore,
      weight: 1,
      passCount: debtAmortAudit.passCount,
      warningCount: debtAmortAudit.warningCount,
      failCount: debtAmortAudit.failCount,
      headline: `${debtAmortAudit.metrics.standardLabel} (${debtAmortAudit.metrics.periodCount} periods): ${debtAmortAudit.passCount} Pass · ${debtAmortAudit.warningCount} Warn · ${debtAmortAudit.failCount} Fail`,
    });
    for (const c of debtAmortAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingEirDerived(c);
        pushFlag(
          "DEBT_AMORT_ASC835",
          "ASC 835-30 / IFRS 9 EIR & DIC",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("DEBT_AMORT_ASC835", "ASC 835-30 / IFRS 9 EIR & DIC", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "DEBT_AMORT_ASC835",
      name: "ASC 835-30 / IFRS 9 EIR & DIC",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 835-30 / IFRS 9 Effective Interest Rate (EIR) amortization or unamortized debt discount/DIC schedule detected.",
    });
  }

  // ── Pillar 23: ASC 205-20 / ASC 360-10-45 / IFRS 5 Discontinued Operations, HFS & Disposal Gain Audit (Weight 2) ──
  const discOpsAudit = runDiscontinuedOpsAudit(input, { materiality: safeMateriality });
  if (discOpsAudit.overallStatus !== "INCOMPLETE") {
    for (const w of discOpsAudit.warnings) addWarning(w);
    // RT42-07: Algebraic residual-verified causal cascading — NEVER mask independent breaks or illegal HFS write-ups,
    //          AND cascade HFS_NET_ASSETS -> HFS_LOWER_OF_CV_FVLCTS / HFS_IMPAIRMENT_BRIDGE when repCv originated from HFS_NET_ASSETS!
    const failedDiscByKey = new Map<string, { delta: number; refAddrs: Set<string> }>();
    for (const c of discOpsAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const delta =
          c.expectedValue !== undefined && c.actualValue !== undefined
            ? Math.abs(c.actualValue - c.expectedValue)
            : NaN;
        failedDiscByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, {
          delta,
          refAddrs: new Set(c.refs.map((r) => `${r.sheet}!${r.address}`)),
        });
      }
    }
    const deltaMatches = (childDelta: number, parentDelta: number) =>
      Number.isFinite(childDelta) &&
      Number.isFinite(parentDelta) &&
      Math.abs(childDelta - parentDelta) <= Math.max(safeMateriality ?? 0, 1, parentDelta * 0.05);
    const isCascadingDiscDerived = (c: (typeof discOpsAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cDelta =
        c.expectedValue !== undefined && c.actualValue !== undefined
          ? Math.abs(c.actualValue - c.expectedValue)
          : NaN;
      if (c.accountKey === "DISC_TAX_BRIDGE") {
        const p = failedDiscByKey.get(`${pfx}DISPOSAL_GAIN`);
        if (p && deltaMatches(cDelta, p.delta)) return true;
      }
      if (c.accountKey === "INCOME_BRIDGE") {
        const pTax = failedDiscByKey.get(`${pfx}DISC_TAX_BRIDGE`);
        const pDisp = failedDiscByKey.get(`${pfx}DISPOSAL_GAIN`);
        if ((pTax && deltaMatches(cDelta, pTax.delta)) || (pDisp && deltaMatches(cDelta, pDisp.delta))) {
          return true;
        }
      }
      if (c.accountKey === "HFS_LOWER_OF_CV_FVLCTS" || c.accountKey === "HFS_IMPAIRMENT_BRIDGE") {
        // NEVER suppress an independent Illegal HFS Write-Up above Carrying Value via FVLCTS!
        if (c.accountKey === "HFS_LOWER_OF_CV_FVLCTS" && !c.title.includes("Illegal HFS Write-Up")) {
          const pFv = failedDiscByKey.get(`${pfx}HFS_FVLCTS`);
          if (pFv && deltaMatches(cDelta, pFv.delta)) return true;
        }
        // Cascade when HFS_NET_ASSETS broke AND this check consumed that exact HFS_NET_ASSETS cell as repCv!
        const pNet = failedDiscByKey.get(`${pfx}HFS_NET_ASSETS`);
        if (
          pNet &&
          deltaMatches(cDelta, pNet.delta) &&
          c.refs.some((r) => pNet.refAddrs.has(`${r.sheet}!${r.address}`))
        ) {
          return true;
        }
      }
      return false;
    };
    const distinctDiscFails = discOpsAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingDiscDerived(c));
    const discScore = Math.max(0, Math.round(100 - distinctDiscFails.length * 24 - discOpsAudit.warningCount * 8));
    pillars.push({
      id: "DISC_OPS_ASC205",
      name: "ASC 205-20 / IFRS 5 Disc Ops & HFS",
      status: discOpsAudit.overallStatus,
      score: discScore,
      weight: 1,
      passCount: discOpsAudit.passCount,
      warningCount: discOpsAudit.warningCount,
      failCount: discOpsAudit.failCount,
      headline: `${discOpsAudit.metrics.standardLabel} (${discOpsAudit.metrics.periodCount} periods): ${discOpsAudit.passCount} Pass · ${discOpsAudit.warningCount} Warn · ${discOpsAudit.failCount} Fail`,
    });
    for (const c of discOpsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingDiscDerived(c);
        pushFlag(
          "DISC_OPS_ASC205",
          "ASC 205-20 / IFRS 5 Disc Ops & HFS",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("DISC_OPS_ASC205", "ASC 205-20 / IFRS 5 Disc Ops & HFS", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "DISC_OPS_ASC205",
      name: "ASC 205-20 / IFRS 5 Disc Ops & HFS",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 205-20 / IFRS 5 Discontinued Operations, Held-for-Sale (HFS) valuation, or carve-out disposal schedule detected.",
    });
  }

  // ── Pillar 24: ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt, If-Converted EPS & Capped Call Audit (Weight 2) ──
  const convertibleDebtAudit = runConvertibleDebtAudit(input, { materiality: safeMateriality });
  if (convertibleDebtAudit.overallStatus !== "INCOMPLETE") {
    for (const w of convertibleDebtAudit.warnings) addWarning(w);
    const failedConvByKey = new Map<string, number>();
    for (const c of convertibleDebtAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const delta =
          c.expectedValue !== undefined && c.actualValue !== undefined
            ? Math.abs(c.actualValue - c.expectedValue)
            : NaN;
        failedConvByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, delta);
      }
    }
    const convDeltaMatches = (childD: number, parentD: number) =>
      Number.isFinite(childD) && Number.isFinite(parentD) && Math.abs(childD - parentD) <= Math.max(safeMateriality ?? 0, 1, parentD * 0.05);
    const isCascadingConvDerived = (c: (typeof convertibleDebtAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cD = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
      // Only cascade when algebraic residual matches parent break (NEVER mask independent EPS/anti-dilution breaks!)
      if (c.accountKey === "ADJ_DILUTED_NI" && !c.title.includes("Anti-Dilutive")) {
        const pAt = failedConvByKey.get(`${pfx}AFTER_TAX_INT`);
        if (pAt !== undefined && convDeltaMatches(cD, pAt)) return true;
      }
      if (c.accountKey === "ADJ_DILUTED_SHARES" && !c.title.includes("Anti-Dilutive")) {
        const pSh = failedConvByKey.get(`${pfx}CONV_SHARES`);
        if (pSh !== undefined && convDeltaMatches(cD, pSh)) return true;
      }
      // RT43-11: Only cascade ANTIDILUTION_CAP when DILUTED_EPS itself passed (so an independent Diluted EPS cap breach stays CRITICAL!)
      if (c.accountKey === "ANTIDILUTION_CAP" && !failedConvByKey.has(`${pfx}DILUTED_EPS`)) {
        if (failedConvByKey.has(`${pfx}ADJ_DILUTED_NI`) || failedConvByKey.has(`${pfx}ADJ_DILUTED_SHARES`)) return true;
      }
      return false;
    };
    const distinctConvFails = convertibleDebtAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingConvDerived(c));
    const convScore = Math.max(0, Math.round(100 - distinctConvFails.length * 24 - convertibleDebtAudit.warningCount * 8));
    pillars.push({
      id: "CONVERTIBLE_ASC470",
      name: "ASC 470-20 / ASU 2020-06 Convertibles",
      status: convertibleDebtAudit.overallStatus,
      score: convScore,
      weight: 1,
      passCount: convertibleDebtAudit.passCount,
      warningCount: convertibleDebtAudit.warningCount,
      failCount: convertibleDebtAudit.failCount,
      headline: `${convertibleDebtAudit.metrics.standardLabel} (${convertibleDebtAudit.metrics.periodCount} periods/tranches): ${convertibleDebtAudit.passCount} Pass · ${convertibleDebtAudit.warningCount} Warn · ${convertibleDebtAudit.failCount} Fail`,
    });
    for (const c of convertibleDebtAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingConvDerived(c);
        pushFlag(
          "CONVERTIBLE_ASC470",
          "ASC 470-20 / ASU 2020-06 Convertibles",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CONVERTIBLE_ASC470", "ASC 470-20 / ASU 2020-06 Convertibles", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CONVERTIBLE_ASC470",
      name: "ASC 470-20 / ASU 2020-06 Convertibles",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt, If-Converted Diluted EPS, or Capped Call schedule detected.",
    });
  }

  // ── Pillar 25: ASC 835-20 / IAS 23 Capitalized Interest, WAAE, Avoidable Interest Cap & CIP Audit (Weight 2) ──
  const capitalizedInterestAudit = runCapitalizedInterestAudit(input, { materiality: safeMateriality });
  if (capitalizedInterestAudit.overallStatus !== "INCOMPLETE") {
    for (const w of capitalizedInterestAudit.warnings) addWarning(w);
    // RT44-10: Full algebraic cascading (including CIP_ROLLFORWARD -> next-period CIP_CARRYFORWARD,
    //          GEN_CAP_RATE/WAAE_SPLIT -> AVOID_GENERAL, and AVOID_* -> AVOID_TOTAL -> CAPINT_CEILING)!
    const failedCiByKey = new Map<string, { delta: number; expected?: number; actual?: number }>();
    for (const c of capitalizedInterestAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const delta = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
        failedCiByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, {
          delta,
          expected: c.expectedValue,
          actual: c.actualValue,
        });
      }
    }
    const ciDeltaMatches = (cD: number, pD: number) =>
      Number.isFinite(cD) && Number.isFinite(pD) && Math.abs(cD - pD) <= Math.max(safeMateriality ?? 0, 1, pD * 0.05);
    const isCascadingCiDerived = (c: (typeof capitalizedInterestAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cD = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
      // 1. Consecutive-period CIP_ROLLFORWARD -> CIP_CARRYFORWARD cascade
      if (c.accountKey === "CIP_CARRYFORWARD" && c.actualValue !== undefined) {
        const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
        if (mPrev) {
          const prevPeriod = mPrev[1]!.trim();
          const pRf = failedCiByKey.get(`${c.sheet}\0${prevPeriod}\0CIP_ROLLFORWARD`);
          if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
            return true;
          }
        }
      }
      // 2. GEN_CAP_RATE / WAAE_SPLIT -> AVOID_GENERAL cascade
      if (c.accountKey === "AVOID_GENERAL") {
        if (failedCiByKey.has(`${pfx}GEN_CAP_RATE`) || failedCiByKey.has(`${pfx}WAAE_SPLIT`)) return true;
      }
      if (c.accountKey === "AVOID_TOTAL") {
        const pSp = failedCiByKey.get(`${pfx}AVOID_SPECIFIC`);
        const pGn = failedCiByKey.get(`${pfx}AVOID_GENERAL`);
        if ((pSp && ciDeltaMatches(cD, pSp.delta)) || (pGn && ciDeltaMatches(cD, pGn.delta))) return true;
      }
      if (c.accountKey === "CAPINT_CEILING" && !c.title.includes("Illegal Over-Capitalization")) {
        const pAv = failedCiByKey.get(`${pfx}AVOID_TOTAL`);
        if (pAv && ciDeltaMatches(cD, pAv.delta)) return true;
      }
      return false;
    };
    const distinctCiFails = capitalizedInterestAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingCiDerived(c));
    const ciScore = Math.max(0, Math.round(100 - distinctCiFails.length * 24 - capitalizedInterestAudit.warningCount * 8));
    pillars.push({
      id: "CAP_INTEREST_ASC835",
      name: "ASC 835-20 / IAS 23 Cap Interest & CIP",
      status: capitalizedInterestAudit.overallStatus,
      score: ciScore,
      weight: 1,
      passCount: capitalizedInterestAudit.passCount,
      warningCount: capitalizedInterestAudit.warningCount,
      failCount: capitalizedInterestAudit.failCount,
      headline: `${capitalizedInterestAudit.metrics.standardLabel} (${capitalizedInterestAudit.metrics.periodCount} periods): ${capitalizedInterestAudit.passCount} Pass · ${capitalizedInterestAudit.warningCount} Warn · ${capitalizedInterestAudit.failCount} Fail`,
    });
    for (const c of capitalizedInterestAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingCiDerived(c);
        pushFlag(
          "CAP_INTEREST_ASC835",
          "ASC 835-20 / IAS 23 Cap Interest & CIP",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CAP_INTEREST_ASC835", "ASC 835-20 / IAS 23 Cap Interest & CIP", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CAP_INTEREST_ASC835",
      name: "ASC 835-20 / IAS 23 Cap Interest & CIP",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 835-20 / IAS 23 Capitalized Interest, WAAE, Avoidable Interest, or CIP rollforward schedule detected.",
    });
  }

  // ── Pillar 26: ASC 350-40 / IAS 38 Internal-Use Software Capitalization & ASC 340-40 Deferred Commissions Audit (Weight 2) ──
  const softwareCapAudit = runSoftwareCapAudit(input, { materiality: safeMateriality });
  if (softwareCapAudit.overallStatus !== "INCOMPLETE") {
    for (const w of softwareCapAudit.warnings) addWarning(w);
    // RT45-08: Signed delta tracking & full cascade graph (Gross/Accum -> NBV Proof & NBV Rollforward, RD Bridge -> Cap Rate, NBV Proof -> Carryforward)!
    const failedSwByKey = new Map<string, { signedDelta: number; absDelta: number; expected?: number; actual?: number }>();
    for (const c of softwareCapAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const signedDelta = c.expectedValue !== undefined && c.actualValue !== undefined ? c.actualValue - c.expectedValue : NaN;
        failedSwByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, {
          signedDelta,
          absDelta: Math.abs(signedDelta),
          expected: c.expectedValue,
          actual: c.actualValue,
        });
      }
    }
    const swSignedDeltaMatches = (cS: number, pS: number) =>
      Number.isFinite(cS) && Number.isFinite(pS) && Math.abs(cS - pS) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pS) * 0.05);
    const isCascadingSwDerived = (c: (typeof softwareCapAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cS = c.expectedValue !== undefined && c.actualValue !== undefined ? c.actualValue - c.expectedValue : NaN;
      // 1. Gross / Accum Amort rollforward break cascading into End NBV proof OR End NBV rollforward (with signed delta match!)
      if (c.accountKey === "SW_NBV_GROSS_NET" || c.accountKey === "SW_NBV_ROLLFORWARD") {
        const pGr = failedSwByKey.get(`${pfx}SW_GROSS_ROLLFORWARD`);
        const pAm = failedSwByKey.get(`${pfx}SW_AMORT_ROLLFORWARD`);
        // If End Gross is overstated (+d), End NBV = End Gross - Accum is overstated (+d) (same sign);
        // if End Gross is overstated (+d) but End NBV didn't move, SW_NBV_GROSS_NET has cS = -d (opposite sign to pGr).
        // For SW_NBV_GROSS_NET: EndGross typo (+d) makes expected NBV higher (+d), so actual - expected = -d!
        // For SW_NBV_ROLLFORWARD: EndGross typo (+d) propagated into EndNBV (+d) makes actual - expected = +d!
        if (c.accountKey === "SW_NBV_GROSS_NET") {
          if (pGr && swSignedDeltaMatches(cS, -pGr.signedDelta)) return true;
          if (pAm && swSignedDeltaMatches(cS, pAm.signedDelta)) return true;
        } else {
          if (pGr && swSignedDeltaMatches(cS, pGr.signedDelta)) return true;
          if (pAm && swSignedDeltaMatches(cS, -pAm.signedDelta)) return true;
        }
      }
      // 2. RD_CAP_BRIDGE -> SW_CAP_RATE_PROOF cascade in same period
      if (c.accountKey === "SW_CAP_RATE_PROOF" && failedSwByKey.has(`${pfx}RD_CAP_BRIDGE`)) {
        return true;
      }
      // 3. Consecutive-period carryforward cascades (including SW_NBV_GROSS_NET -> SW_NBV_CARRYFORWARD!)
      const carryPairs: Array<[string, string[]]> = [
        ["SW_GROSS_CARRYFORWARD", ["SW_GROSS_ROLLFORWARD"]],
        ["SW_ACCUM_CARRYFORWARD", ["SW_AMORT_ROLLFORWARD"]],
        ["SW_NBV_CARRYFORWARD", ["SW_NBV_ROLLFORWARD", "SW_NBV_GROSS_NET"]],
        ["COMM_CARRYFORWARD", ["COMM_ROLLFORWARD"]],
      ];
      for (const [carryKey, rfKeys] of carryPairs) {
        if (c.accountKey === carryKey && c.actualValue !== undefined) {
          const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
          if (mPrev) {
            for (const rfKey of rfKeys) {
              const pRf = failedSwByKey.get(`${c.sheet}\0${mPrev[1]!.trim()}\0${rfKey}`);
              if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
                return true;
              }
            }
          }
        }
      }
      return false;
    };
    const distinctSwFails = softwareCapAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSwDerived(c));
    const swScore = Math.max(0, Math.round(100 - distinctSwFails.length * 24 - softwareCapAudit.warningCount * 8));
    pillars.push({
      id: "SOFTWARE_CAP_ASC350",
      name: "ASC 350-40 Software Cap & ASC 340-40",
      status: softwareCapAudit.overallStatus,
      score: swScore,
      weight: 1,
      passCount: softwareCapAudit.passCount,
      warningCount: softwareCapAudit.warningCount,
      failCount: softwareCapAudit.failCount,
      headline: `${softwareCapAudit.metrics.standardLabel} (${softwareCapAudit.metrics.periodCount} periods): ${softwareCapAudit.passCount} Pass · ${softwareCapAudit.warningCount} Warn · ${softwareCapAudit.failCount} Fail`,
    });
    for (const c of softwareCapAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSwDerived(c);
        pushFlag(
          "SOFTWARE_CAP_ASC350",
          "ASC 350-40 Software Cap & ASC 340-40",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SOFTWARE_CAP_ASC350", "ASC 350-40 Software Cap & ASC 340-40", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SOFTWARE_CAP_ASC350",
      name: "ASC 350-40 Software Cap & ASC 340-40",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 350-40 / IAS 38 internal-use software capitalization or ASC 340-40 deferred commissions schedule detected.",
    });
  }

  // ── Pillar 27: ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Audit (Weight 2) ──
  const securitizationAudit = runSecuritizationAudit(input, { materiality: safeMateriality });
  if (securitizationAudit.overallStatus !== "INCOMPLETE") {
    for (const w of securitizationAudit.warnings) addWarning(w);
    // RT46-07: Precision cascade graph (Loss -> Fee matching variance, Rollforward -> Exceeds AP, Cap -> Availability ONLY when un-floored!)
    const failedSecByKey = new Map<string, { delta: number; expected?: number; actual?: number }>();
    for (const c of securitizationAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const delta = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
        failedSecByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, { delta, expected: c.expectedValue, actual: c.actualValue });
      }
    }
    const secSchedByKey = new Map<string, (typeof securitizationAudit.schedule)[number]>();
    for (const s of securitizationAudit.schedule) secSchedByKey.set(`${s.sheet}\0${s.period}`, s);
    const isCascadingSecDerived = (c: (typeof securitizationAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cD = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
      // 1. SEC_LOSS_ON_SALE -> SEC_FACTORING_FEE cascade when residual variance matches!
      if (c.accountKey === "SEC_FACTORING_FEE") {
        const pLoss = failedSecByKey.get(`${pfx}SEC_LOSS_ON_SALE`);
        if (pLoss && Number.isFinite(cD) && Number.isFinite(pLoss.delta) && Math.abs(cD - pLoss.delta) <= Math.max(safeMateriality ?? 0, 1, pLoss.delta * 0.05)) {
          return true;
        }
      }
      // 2. SUPP_FIN_ROLLFORWARD -> SUPP_FIN_EXCEEDS_AP cascade when true expected Ending SF <= Total AP!
      if (c.accountKey === "SUPP_FIN_EXCEEDS_AP") {
        const pSf = failedSecByKey.get(`${pfx}SUPP_FIN_ROLLFORWARD`);
        if (pSf?.expected !== undefined && c.expectedValue !== undefined && pSf.expected <= c.expectedValue + Math.max(safeMateriality ?? 0, 1)) {
          return true;
        }
      }
      // 3. SEC_BORROWING_BASE_CAP / SEC_COMMITMENT_CAP -> SEC_AVAILABILITY_PROOF ONLY when actual matches un-floored (cap - drawn)!
      if (c.accountKey === "SEC_AVAILABILITY_PROOF" && c.actualValue !== undefined) {
        const snap = secSchedByKey.get(`${c.sheet}\0${c.period}`);
        if (snap?.drawnFacilityBalance !== undefined && (failedSecByKey.has(`${pfx}SEC_BORROWING_BASE_CAP`) || failedSecByKey.has(`${pfx}SEC_COMMITMENT_CAP`))) {
          const tol = Math.max(safeMateriality ?? 0, 1);
          const bbRaw =
            snap.eligibleReceivables !== undefined && snap.advanceRate !== undefined
              ? snap.eligibleReceivables * snap.advanceRate - snap.drawnFacilityBalance
              : undefined;
          const commRaw =
            snap.facilityCommitment !== undefined ? snap.facilityCommitment - snap.drawnFacilityBalance : undefined;
          if (
            (bbRaw !== undefined && Math.abs(c.actualValue - bbRaw) <= tol) ||
            (commRaw !== undefined && Math.abs(c.actualValue - commRaw) <= tol)
          ) {
            return true;
          }
        }
      }
      // 4. Consecutive-period carryforward cascades
      const carryPairs: Array<[string, string]> = [
        ["SEC_CARRYFORWARD", "SEC_ROLLFORWARD"],
        ["SUPP_FIN_CARRYFORWARD", "SUPP_FIN_ROLLFORWARD"],
      ];
      for (const [carryKey, rfKey] of carryPairs) {
        if (c.accountKey === carryKey && c.actualValue !== undefined) {
          const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
          if (mPrev) {
            const pRf = failedSecByKey.get(`${c.sheet}\0${mPrev[1]!.trim()}\0${rfKey}`);
            if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
              return true;
            }
          }
        }
      }
      return false;
    };
    const distinctSecFails = securitizationAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSecDerived(c));
    const secScore = Math.max(0, Math.round(100 - distinctSecFails.length * 24 - securitizationAudit.warningCount * 8));
    pillars.push({
      id: "SECURITIZATION_ASC860",
      name: "ASC 860 Factoring & ASU 2022-04",
      status: securitizationAudit.overallStatus,
      score: secScore,
      weight: 1,
      passCount: securitizationAudit.passCount,
      warningCount: securitizationAudit.warningCount,
      failCount: securitizationAudit.failCount,
      headline: `${securitizationAudit.metrics.standardLabel} (${securitizationAudit.metrics.periodCount} periods): ${securitizationAudit.passCount} Pass · ${securitizationAudit.warningCount} Warn · ${securitizationAudit.failCount} Fail`,
    });
    for (const c of securitizationAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSecDerived(c);
        pushFlag(
          "SECURITIZATION_ASC860",
          "ASC 860 Factoring & ASU 2022-04",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SECURITIZATION_ASC860", "ASC 860 Factoring & ASU 2022-04", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SECURITIZATION_ASC860",
      name: "ASC 860 Factoring & ASU 2022-04",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 860 / IFRS 9 AR factoring, securitization, or ASU 2022-04 supplier finance schedule detected.",
    });
  }

  // ── Pillar 28: ASC 832 / IAS 20 Government Grants, CHIPS Act / IRA §45X & §48E Tax Credits Audit (Weight 2) ──
  const govGrantsAudit = runGovGrantsAudit(input, { materiality: safeMateriality });
  if (govGrantsAudit.overallStatus !== "INCOMPLETE") {
    for (const w of govGrantsAudit.warnings) addWarning(w);
    const failedGgByKey = new Map<string, { expected?: number; actual?: number }>();
    for (const c of govGrantsAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        failedGgByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, { expected: c.expectedValue, actual: c.actualValue });
      }
    }
    const isCascadingGgDerived = (c: (typeof govGrantsAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      // RT47-11: TAX_CREDIT_PROCEEDS_EXCEEDS_FACE -> TAX_CREDIT_TRANSFER_LOSS when reported loss is floored at 0!
      if (
        c.accountKey === "TAX_CREDIT_TRANSFER_LOSS" &&
        c.actualValue !== undefined &&
        Math.abs(c.actualValue) <= Math.max(safeMateriality ?? 0, 1) &&
        failedGgByKey.has(`${c.sheet}\0${c.period}\0TAX_CREDIT_PROCEEDS_EXCEEDS_FACE`)
      ) {
        return true;
      }
      const carryPairs: Array<[string, string]> = [
        ["GRANT_DEF_CARRYFORWARD", "GRANT_DEFERRED_ROLLFORWARD"],
        ["GRANT_REC_CARRYFORWARD", "GRANT_REC_ROLLFORWARD"],
      ];
      for (const [carryKey, rfKey] of carryPairs) {
        if (c.accountKey === carryKey && c.actualValue !== undefined) {
          const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
          if (mPrev) {
            const pRf = failedGgByKey.get(`${c.sheet}\0${mPrev[1]!.trim()}\0${rfKey}`);
            if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
              return true;
            }
          }
        }
      }
      return false;
    };
    const distinctGgFails = govGrantsAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingGgDerived(c));
    const ggScore = Math.max(0, Math.round(100 - distinctGgFails.length * 24 - govGrantsAudit.warningCount * 8));
    pillars.push({
      id: "GOV_GRANTS_ASC832",
      name: "ASC 832 / IAS 20 Gov Grants & IRA Credits",
      status: govGrantsAudit.overallStatus,
      score: ggScore,
      weight: 1,
      passCount: govGrantsAudit.passCount,
      warningCount: govGrantsAudit.warningCount,
      failCount: govGrantsAudit.failCount,
      headline: `${govGrantsAudit.metrics.standardLabel} (${govGrantsAudit.metrics.periodCount} periods): ${govGrantsAudit.passCount} Pass · ${govGrantsAudit.warningCount} Warn · ${govGrantsAudit.failCount} Fail`,
    });
    for (const c of govGrantsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingGgDerived(c);
        pushFlag(
          "GOV_GRANTS_ASC832",
          "ASC 832 / IAS 20 Gov Grants & IRA Credits",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("GOV_GRANTS_ASC832", "ASC 832 / IAS 20 Gov Grants & IRA Credits", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "GOV_GRANTS_ASC832",
      name: "ASC 832 / IAS 20 Gov Grants & IRA Credits",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 832 / IAS 20 government grant or IRA §45X / §48E transferable tax credit schedule detected.",
    });
  }

  // ── Pillar 29: ASC 320 / ASC 321 / IFRS 9 Marketable Debt & Equity Securities Audit (Weight 2) ──
  const securitiesAudit = runSecuritiesAudit(input, { materiality: safeMateriality });
  if (securitiesAudit.overallStatus !== "INCOMPLETE") {
    for (const w of securitiesAudit.warnings) addWarning(w);
    const failedSec320ByKey = new Map<string, { expected?: number; actual?: number; delta: number }>();
    for (const c of securitiesAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        const delta = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
        failedSec320ByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, { expected: c.expectedValue, actual: c.actualValue, delta });
      }
    }
    const isCascadingSec320Derived = (c: (typeof securitiesAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      const cD = c.expectedValue !== undefined && c.actualValue !== undefined ? Math.abs(c.actualValue - c.expectedValue) : NaN;
      const tolMatch = (d1: number, d2: number) =>
        Number.isFinite(d1) && Number.isFinite(d2) && Math.abs(d1 - d2) <= Math.max(safeMateriality ?? 0, 1, d2 * 0.02);
      // RT48-09: Delta-matched single-typo cascades (never double-penalize AFS/HTM typo into Total/NetUnreal/HTM_FV!)
      if (c.accountKey === "PORTFOLIO_TOTAL_SUM") {
        const pAfs = failedSec320ByKey.get(`${pfx}AFS_FV_BRIDGE`);
        const pHtm = failedSec320ByKey.get(`${pfx}HTM_NET_CV_PROOF`);
        if ((pAfs && tolMatch(cD, pAfs.delta)) || (pHtm && tolMatch(cD, pHtm.delta))) return true;
      }
      if (c.accountKey === "AFS_NET_UNREAL_PROOF") {
        const pAfs = failedSec320ByKey.get(`${pfx}AFS_FV_BRIDGE`);
        if (pAfs && tolMatch(cD, pAfs.delta)) return true;
      }
      if (c.accountKey === "HTM_FV_BRIDGE") {
        const pHtm = failedSec320ByKey.get(`${pfx}HTM_NET_CV_PROOF`);
        if (pHtm && tolMatch(cD, pHtm.delta)) return true;
      }
      const carryPairs: Array<[string, string]> = [
        ["AOCI_CARRYFORWARD", "AOCI_ROLLFORWARD"],
        ["SEC_ACL_CARRYFORWARD", "SEC_ACL_ROLLFORWARD"],
      ];
      for (const [carryKey, rfKey] of carryPairs) {
        if (c.accountKey === carryKey && c.actualValue !== undefined) {
          const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
          if (mPrev) {
            const pRf = failedSec320ByKey.get(`${c.sheet}\0${mPrev[1]!.trim()}\0${rfKey}`);
            if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
              return true;
            }
          }
        }
      }
      return false;
    };
    const distinctSec320Fails = securitiesAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSec320Derived(c));
    const s320Score = Math.max(0, Math.round(100 - distinctSec320Fails.length * 24 - securitiesAudit.warningCount * 8));
    pillars.push({
      id: "SECURITIES_ASC320",
      name: "ASC 320 / IFRS 9 Marketable Securities",
      status: securitiesAudit.overallStatus,
      score: s320Score,
      weight: 1,
      passCount: securitiesAudit.passCount,
      warningCount: securitiesAudit.warningCount,
      failCount: securitiesAudit.failCount,
      headline: `${securitiesAudit.metrics.standardLabel} (${securitiesAudit.metrics.periodCount} periods): ${securitiesAudit.passCount} Pass · ${securitiesAudit.warningCount} Warn · ${securitiesAudit.failCount} Fail`,
    });
    for (const c of securitiesAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSec320Derived(c);
        pushFlag(
          "SECURITIES_ASC320",
          "ASC 320 / IFRS 9 Marketable Securities",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SECURITIES_ASC320", "ASC 320 / IFRS 9 Marketable Securities", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SECURITIES_ASC320",
      name: "ASC 320 / IFRS 9 Marketable Securities",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 320 / ASC 321 / IFRS 9 marketable debt or equity securities (AFS/HTM) schedule detected.",
    });
  }

  // ── Pillar 30: ASC 842-40 / IFRS 16.100 Sale-Leaseback & ASC 845 Non-Monetary Exchanges Audit (Weight 2) ──
  const saleLeasebackAudit = runSaleLeasebackAudit(input, { materiality: safeMateriality });
  if (saleLeasebackAudit.overallStatus !== "INCOMPLETE") {
    for (const w of saleLeasebackAudit.warnings) addWarning(w);
    const failedSlbByKey = new Map<string, { expected?: number; actual?: number }>();
    for (const c of saleLeasebackAudit.checks) {
      if (c.status === "FAIL" && c.period && c.accountKey) {
        failedSlbByKey.set(`${c.sheet}\0${c.period}\0${c.accountKey}`, { expected: c.expectedValue, actual: c.actualValue });
      }
    }
    const isCascadingSlbDerived = (c: (typeof saleLeasebackAudit.checks)[number]) => {
      if (c.status !== "FAIL" || !c.period || !c.accountKey) return false;
      const pfx = `${c.sheet}\0${c.period}\0`;
      // RT49-08: Single FV/PV typo cascades:
      // 1) When SLB_OFFMKT_FINANCING_PROOF or SLB_OFFMKT_PREPAID_PROOF fails (FV typo), downstream SLB_RECOGNIZED_GAIN_LOSS & SLB_IFRS_INITIAL_ROU in same period are derived!
      // 2) When SLB_RECOGNIZED_GAIN_LOSS fails in an IFRS 16 schedule (PV typo), paired SLB_IFRS_INITIAL_ROU in same period is derived!
      if (
        (c.accountKey === "SLB_RECOGNIZED_GAIN_LOSS" || c.accountKey === "SLB_IFRS_INITIAL_ROU") &&
        (failedSlbByKey.has(`${pfx}SLB_OFFMKT_FINANCING_PROOF`) || failedSlbByKey.has(`${pfx}SLB_OFFMKT_PREPAID_PROOF`))
      ) {
        return true;
      }
      if (c.accountKey === "SLB_IFRS_INITIAL_ROU" && failedSlbByKey.has(`${pfx}SLB_RECOGNIZED_GAIN_LOSS`)) {
        return true;
      }
      if (c.accountKey === "FAILED_SLB_CARRYFORWARD" && c.actualValue !== undefined) {
        const mPrev = c.title.match(/\((.+?)\s*->\s*(.+?)\)$/);
        if (mPrev) {
          const pRf = failedSlbByKey.get(`${c.sheet}\0${mPrev[1]!.trim()}\0FAILED_SLB_ROLLFORWARD`);
          if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= Math.max(safeMateriality ?? 0, 1, Math.abs(pRf.expected) * 1e-4)) {
            return true;
          }
        }
      }
      return false;
    };
    const distinctSlbFails = saleLeasebackAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSlbDerived(c));
    const slbScore = Math.max(0, Math.round(100 - distinctSlbFails.length * 24 - saleLeasebackAudit.warningCount * 8));
    pillars.push({
      id: "SALE_LEASEBACK_ASC842",
      name: "ASC 842-40 Sale-Leaseback & ASC 845",
      status: saleLeasebackAudit.overallStatus,
      score: slbScore,
      weight: 1,
      passCount: saleLeasebackAudit.passCount,
      warningCount: saleLeasebackAudit.warningCount,
      failCount: saleLeasebackAudit.failCount,
      headline: `${saleLeasebackAudit.metrics.standardLabel} (${saleLeasebackAudit.metrics.periodCount} periods): ${saleLeasebackAudit.passCount} Pass · ${saleLeasebackAudit.warningCount} Warn · ${saleLeasebackAudit.failCount} Fail`,
    });
    for (const c of saleLeasebackAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSlbDerived(c);
        pushFlag(
          "SALE_LEASEBACK_ASC842",
          "ASC 842-40 Sale-Leaseback & ASC 845",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SALE_LEASEBACK_ASC842", "ASC 842-40 Sale-Leaseback & ASC 845", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SALE_LEASEBACK_ASC842",
      name: "ASC 842-40 Sale-Leaseback & ASC 845",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 842-40 / IFRS 16 sale-leaseback or ASC 845 non-monetary exchange schedule detected.",
    });
  }

  // ── Pillar 31: ASC 944 / IFRS 17 Insurance Loss-Reserve & IBNR Rollforward, Combined Ratio, DAC & CSM Audit (Weight 2) ──
  const insuranceAudit = runInsuranceAudit(input, { materiality: safeMateriality });
  for (const w of insuranceAudit.warnings) addWarning(w);
  if (insuranceAudit.overallStatus !== "INCOMPLETE") {
    const failedInsResRf = new Map<string, { expected?: number; actual?: number }>();
    const failedInsCsmRf = new Map<string, { expected?: number; actual?: number }>();
    const failedInsDacRf = new Map<string, { expected?: number; actual?: number }>();
    const failedInsGwpNwp = new Map<string, { expected: number; actual: number }>();
    const failedInsNwpNep = new Map<string, { expected: number; actual: number }>();
    const failedInsIncurred = new Map<string, { expected: number; actual: number }>();
    const failedInsEndGrossNet = new Map<string, { expected: number; actual: number }>();
    const failedInsLossRatio = new Map<string, { expected: number; actual: number }>();
    const failedInsExpRatio = new Map<string, { expected: number; actual: number }>();
    const schedByKey = new Map<string, (typeof insuranceAudit.schedule)[number]>();
    for (const s of insuranceAudit.schedule) schedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of insuranceAudit.checks) {
      if (c.status !== "FAIL" || !c.period) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "INS_NET_RES_ROLLFORWARD") {
        failedInsResRf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_CSM_ROLLFORWARD") {
        failedInsCsmRf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_DAC_ROLLFORWARD") {
        failedInsDacRf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_GWP_TO_NWP_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsGwpNwp.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_NWP_TO_NEP_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsNwpNep.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_INCURRED_SUM_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsIncurred.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_END_GROSS_TO_NET_RES" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsEndGrossNet.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_LOSS_RATIO_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsLossRatio.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "INS_EXPENSE_RATIO_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        failedInsExpRatio.set(k, { expected: c.expectedValue, actual: c.actualValue });
      }
    }
    const isCascadingInsDerived = (c: (typeof insuranceAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = schedByKey.get(key);
      const tolOf = (base: number) => Math.max(safeMateriality ?? 0, 1, Math.abs(base) * 1e-4);

      // RT50-06: Only suppress INS_COMBINED_RATIO_PROOF if explained by upstream Loss/Expense ratio error (never suppress independent combined-ratio breaks!)
      if (c.accountKey === "INS_COMBINED_RATIO_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const lrErr = failedInsLossRatio.get(key);
        const erErr = failedInsExpRatio.get(key);
        if (lrErr || erErr) {
          const upstreamDelta = (lrErr ? lrErr.actual - lrErr.expected : 0) + (erErr ? erErr.actual - erErr.expected : 0);
          if (Math.abs(c.actualValue - (c.expectedValue - upstreamDelta)) <= 0.002) return true;
        }
      }
      // RT50-06: Deduplicate NWP typo -> NWP_TO_NEP break
      if (c.accountKey === "INS_NWP_TO_NEP_PROOF" && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const gwpErr = failedInsGwpNwp.get(key);
        if (gwpErr) {
          const nwpDelta = gwpErr.actual - gwpErr.expected;
          if (Math.abs(c.actualValue - (c.expectedValue - nwpDelta)) <= tolOf(c.expectedValue)) return true;
        }
      }
      // RT50-06: Deduplicate NET_INCURRED typo -> Reserve Rollforward / Loss Ratio / UW Income breaks
      const incErr = failedInsIncurred.get(key);
      if (incErr && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const incDelta = incErr.actual - incErr.expected;
        if (c.accountKey === "INS_NET_RES_ROLLFORWARD" && Math.abs(c.actualValue - (c.expectedValue - incDelta)) <= tolOf(c.expectedValue)) {
          return true;
        }
        if (c.accountKey === "INS_UW_INCOME_PROOF" && Math.abs(c.actualValue - (c.expectedValue + incDelta)) <= tolOf(c.expectedValue)) {
          return true;
        }
        if (c.accountKey === "INS_LOSS_RATIO_PROOF" && sched?.netEarnedPremiums && sched.netEarnedPremiums > 0) {
          const expTrueLr = incErr.expected / sched.netEarnedPremiums;
          if (Math.abs(c.actualValue - expTrueLr) <= 0.002) return true;
        }
      }
      // RT50-06: Deduplicate NEP typo -> Loss Ratio / Expense Ratio / UW Income breaks
      const nepErr = failedInsNwpNep.get(key);
      if (nepErr && c.expectedValue !== undefined && c.actualValue !== undefined) {
        const nepDelta = nepErr.actual - nepErr.expected;
        if (c.accountKey === "INS_UW_INCOME_PROOF" && Math.abs(c.actualValue - (c.expectedValue - nepDelta)) <= tolOf(c.expectedValue)) {
          return true;
        }
        if (c.accountKey === "INS_LOSS_RATIO_PROOF" && sched?.netIncurredLosses !== undefined && nepErr.expected > 0) {
          if (Math.abs(c.actualValue - sched.netIncurredLosses / nepErr.expected) <= 0.002) return true;
        }
        if (c.accountKey === "INS_EXPENSE_RATIO_PROOF" && sched?.underwritingExpenses !== undefined && nepErr.expected > 0) {
          if (Math.abs(c.actualValue - Math.abs(sched.underwritingExpenses) / nepErr.expected) <= 0.002) return true;
        }
      }
      // RT50-06: Deduplicate END_NET_RES typo -> END_GROSS_TO_NET_RES vs NET_RES_ROLLFORWARD / CASE_IBNR_SUM
      const endNetErr = failedInsEndGrossNet.get(key);
      if (endNetErr && c.expectedValue !== undefined && c.actualValue !== undefined) {
        if (c.accountKey === "INS_NET_RES_ROLLFORWARD" && Math.abs(c.expectedValue - endNetErr.expected) <= tolOf(endNetErr.expected)) {
          return true;
        }
        if (c.accountKey === "INS_CASE_IBNR_SUM" && Math.abs(c.expectedValue - endNetErr.expected) <= tolOf(endNetErr.expected)) {
          return true;
        }
      }
      // RT50-05: Support multi-word period labels like "FY 2024 -> FY 2025" in carryforward cascade dedup!
      if (
        (c.accountKey === "INS_NET_RES_CARRYFORWARD" ||
          c.accountKey === "INS_CSM_CARRYFORWARD" ||
          c.accountKey === "INS_DAC_CARRYFORWARD") &&
        c.actualValue !== undefined
      ) {
        const rfMap =
          c.accountKey === "INS_NET_RES_CARRYFORWARD"
            ? failedInsResRf
            : c.accountKey === "INS_CSM_CARRYFORWARD"
              ? failedInsCsmRf
              : failedInsDacRf;
        const m = c.title.match(/\(([^)]+?)\s*->\s*[^)]+\)$/);
        if (m) {
          const pRf = rfMap.get(`${c.sheet}::${m[1]!.trim()}`);
          if (pRf?.expected !== undefined && Math.abs(c.actualValue - pRf.expected) <= tolOf(pRf.expected)) {
            return true;
          }
        }
      }
      return false;
    };
    const distinctInsFails = insuranceAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingInsDerived(c));
    const insScore = Math.max(0, Math.round(100 - distinctInsFails.length * 24 - insuranceAudit.warningCount * 8));
    pillars.push({
      id: "INSURANCE_ASC944",
      name: "ASC 944 / IFRS 17 Insurance & CSM",
      status: insuranceAudit.overallStatus,
      score: insScore,
      weight: 1,
      passCount: insuranceAudit.passCount,
      warningCount: insuranceAudit.warningCount,
      failCount: insuranceAudit.failCount,
      // RT50-03: Multiply decimal latestCombinedRatioPct by 100 for human-readable percentage display!
      headline: `${insuranceAudit.metrics.standardLabel} (${insuranceAudit.metrics.periodCount} periods${insuranceAudit.metrics.latestCombinedRatioPct !== undefined ? ` · CR ${(insuranceAudit.metrics.latestCombinedRatioPct * 100).toFixed(1)}%` : ""}): ${insuranceAudit.passCount} Pass · ${insuranceAudit.warningCount} Warn · ${insuranceAudit.failCount} Fail`,
    });
    for (const c of insuranceAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingInsDerived(c);
        pushFlag(
          "INSURANCE_ASC944",
          "ASC 944 / IFRS 17 Insurance & CSM",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("INSURANCE_ASC944", "ASC 944 / IFRS 17 Insurance & CSM", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "INSURANCE_ASC944",
      name: "ASC 944 / IFRS 17 Insurance & CSM",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 944 / IFRS 17 insurance loss-reserve, underwriting combined ratio, DAC, or CSM schedule detected.",
    });
  }

  // ── Pillar 32: ASC 946 / IFRS 10 PE/VC/Hedge Fund NAV Waterfall, Carried Interest & ILPA Multiples Audit (Weight 2) ──
  const fundNavAudit = runFundNavAudit(input, { materiality: safeMateriality });
  for (const w of fundNavAudit.warnings) addWarning(w);
  if (fundNavAudit.overallStatus !== "INCOMPLETE") {
    const failedNavRf = new Map<string, { expected: number; actual: number }>();
    const failedUnfTie = new Map<string, { expected: number; actual: number }>();
    const failedUnfRf = new Map<string, Array<{ expected: number; actual: number }>>();
    const failedDpi = new Map<string, { expected: number; actual: number }>();
    const failedRvpi = new Map<string, { expected: number; actual: number }>();
    const fundSchedByKey = new Map<string, (typeof fundNavAudit.schedule)[number]>();
    for (const s of fundNavAudit.schedule) fundSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of fundNavAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "FUND_PCAP_NAV_ROLLFORWARD") {
        failedNavRf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "FUND_UNFUNDED_COMMITMENT_TIE") {
        failedUnfTie.set(k, { expected: c.expectedValue, actual: c.actualValue });
        const arr = failedUnfRf.get(k) ?? [];
        arr.push({ expected: c.expectedValue, actual: c.actualValue });
        failedUnfRf.set(k, arr);
      } else if (c.accountKey === "FUND_UNFUNDED_ROLLFORWARD") {
        const arr = failedUnfRf.get(k) ?? [];
        arr.push({ expected: c.expectedValue, actual: c.actualValue });
        failedUnfRf.set(k, arr);
      } else if (c.accountKey === "FUND_DPI_PROOF") {
        failedDpi.set(k, { expected: c.expectedValue, actual: c.actualValue });
      } else if (c.accountKey === "FUND_RVPI_PROOF") {
        failedRvpi.set(k, { expected: c.expectedValue, actual: c.actualValue });
      }
    }
    const isCascadingFundDerived = (c: (typeof fundNavAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = fundSchedByKey.get(key);
      // RT51-10: Tight residual tolerance (never $50k slack on $500M funds!)
      const tightTol = Math.max(safeMateriality ?? 0, 1);

      // RT51-10: TVPI cascade tolerance 0.006 matches multTol=0.0055 (never masks independent 0.019x breaks!)
      if (c.accountKey === "FUND_TVPI_PROOF") {
        const dErr = failedDpi.get(key);
        const rErr = failedRvpi.get(key);
        if (dErr || rErr) {
          const upstreamDelta = (dErr ? dErr.actual - dErr.expected : 0) + (rErr ? rErr.actual - rErr.expected : 0);
          if (Math.abs(c.actualValue - (c.expectedValue - upstreamDelta)) <= 0.006) return true;
        }
      }
      // RT51-10: END_NAV typo -> LP_GP_NAV_SPLIT and RVPI_PROOF dedup!
      const navErr = failedNavRf.get(key);
      if (navErr) {
        if (c.accountKey === "FUND_LP_GP_NAV_SPLIT" && Math.abs(c.expectedValue - navErr.expected) <= tightTol) return true;
        if (c.accountKey === "FUND_RVPI_PROOF" && sched?.cumulativePaidIn && sched.cumulativePaidIn > 0) {
          if (Math.abs(c.actualValue - navErr.expected / sched.cumulativePaidIn) <= 0.006) return true;
        }
      }
      // RT51-10: CUM_PAID_IN typo (or END_UNFUNDED typo) -> DPI / RVPI / UNFUNDED_ROLLFORWARD cross-dedup!
      const unfTieErr = failedUnfTie.get(key);
      if (unfTieErr) {
        if (c.accountKey === "FUND_UNFUNDED_ROLLFORWARD" && Math.abs(c.expectedValue - unfTieErr.expected) <= tightTol) {
          return true;
        }
        if (sched?.totalCommitments !== undefined && sched.endUnfundedCommitment !== undefined) {
          const impliedPaidIn = sched.totalCommitments - sched.endUnfundedCommitment + Math.abs(sched.recallableDistributions ?? 0);
          if (impliedPaidIn > 0) {
            if (c.accountKey === "FUND_DPI_PROOF" && sched.cumulativeDistributions !== undefined) {
              if (Math.abs(c.actualValue - Math.abs(sched.cumulativeDistributions) / impliedPaidIn) <= 0.006) return true;
            }
            if (c.accountKey === "FUND_RVPI_PROOF" && sched.endNav !== undefined) {
              if (Math.abs(c.actualValue - sched.endNav / impliedPaidIn) <= 0.006) return true;
            }
          }
        }
      }
      // RT51-10: Use structured c.priorPeriod (never fragile title regex!) and check all failedUnfRf entries!
      if (c.accountKey === "FUND_NAV_CARRYFORWARD" && c.priorPeriod) {
        const pRf = failedNavRf.get(`${c.sheet}::${c.priorPeriod}`);
        if (pRf && Math.abs(c.actualValue - pRf.expected) <= tightTol) return true;
      }
      if (c.accountKey === "FUND_UNFUNDED_CARRYFORWARD" && c.priorPeriod) {
        const pArr = failedUnfRf.get(`${c.sheet}::${c.priorPeriod}`);
        const actVal = c.actualValue;
        if (pArr && pArr.some((pRf) => Math.abs(actVal - pRf.expected) <= tightTol)) return true;
      }
      return false;
    };
    const distinctFundFails = fundNavAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingFundDerived(c));
    const fundScore = Math.max(0, Math.round(100 - distinctFundFails.length * 24 - fundNavAudit.warningCount * 8));
    pillars.push({
      id: "FUND_NAV_ASC946",
      name: "ASC 946 / ILPA PE & VC Fund NAV",
      status: fundNavAudit.overallStatus,
      score: fundScore,
      weight: 1,
      passCount: fundNavAudit.passCount,
      warningCount: fundNavAudit.warningCount,
      failCount: fundNavAudit.failCount,
      headline: `${fundNavAudit.metrics.standardLabel} (${fundNavAudit.metrics.periodCount} periods${fundNavAudit.metrics.latestTvpi !== undefined ? ` · TVPI ${fundNavAudit.metrics.latestTvpi.toFixed(2)}x` : ""}): ${fundNavAudit.passCount} Pass · ${fundNavAudit.warningCount} Warn · ${fundNavAudit.failCount} Fail`,
    });
    for (const c of fundNavAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingFundDerived(c);
        pushFlag(
          "FUND_NAV_ASC946",
          "ASC 946 / ILPA PE & VC Fund NAV",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("FUND_NAV_ASC946", "ASC 946 / ILPA PE & VC Fund NAV", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "FUND_NAV_ASC946",
      name: "ASC 946 / ILPA PE & VC Fund NAV",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 946 / ILPA partner capital account, fund NAV waterfall, commitment, or TVPI/DPI/RVPI schedule detected.",
    });
  }

  // ── Pillar 33: ASC 932 / SEC Reg S-X 4-10 / IFRS 6 Oil, Gas & Mining Extractive Reserves, DD&A & SMOG Audit (Weight 2) ──
  const extractiveAudit = runExtractiveAudit(input, { materiality: safeMateriality });
  for (const w of extractiveAudit.warnings) addWarning(w);
  if (extractiveAudit.overallStatus !== "INCOMPLETE") {
    const failedProvedRf = new Map<string, { expected: number; actual: number }>();
    const failedSmog = new Map<string, { expected: number; actual: number }>();
    const failedPreTax = new Map<string, { expected: number; actual: number }>();
    const failedAfterTax = new Map<string, { expected: number; actual: number }>();
    const failedCeilLimit = new Map<string, { expected: number; actual: number }>();
    const failedDdaRate = new Map<string, { expected: number; actual: number }>();
    const extSchedByKey = new Map<string, (typeof extractiveAudit.schedule)[number]>();
    for (const s of extractiveAudit.schedule) extSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of extractiveAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "EXT_PROVED_RESERVE_RF") failedProvedRf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "EXT_SMOG_FINAL_PROOF") failedSmog.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "EXT_SMOG_PRETAX_NCF") failedPreTax.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "EXT_SMOG_AFTERTAX_NCF") failedAfterTax.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "EXT_CEILING_LIMIT_PROOF") failedCeilLimit.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "EXT_DDA_RATE_PROOF") failedDdaRate.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }
    const isCascadingExtDerived = (c: (typeof extractiveAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const tightTol = Math.max(safeMateriality ?? 0, 1, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const volTolFor = (refVal: number) => Math.min(0.05, Math.max(1e-6, Math.abs(refVal) * 1e-4));
      const provedErr = failedProvedRf.get(key);
      const sched = extSchedByKey.get(key);
      if (provedErr && c.accountKey === "EXT_PDP_PUD_SUM" && Math.abs(c.expectedValue - provedErr.expected) <= volTolFor(provedErr.expected)) {
        return true;
      }
      // RT52-12: Single-cell END_PROVED typo fanning out into EXT_DDA_RATE_PROOF!
      if (provedErr && c.accountKey === "EXT_DDA_RATE_PROOF" && sched?.depletableCostPool !== undefined) {
        const effVolMult = volumeUnitToBase(sched.volumeUnit) / (sched.ddaRateUnitMultiplier ?? 1);
        const prodMag = sched.production !== undefined ? Math.abs(sched.production) : 0;
        const trueDenom = provedErr.expected + prodMag;
        if (trueDenom > 1e-6) {
          const trueRate = sched.depletableCostPool / (trueDenom * effVolMult);
          const rateTol = Math.min(0.02, Math.max(1e-4, Math.abs(trueRate) * 0.005));
          if (Math.abs(c.actualValue - trueRate) <= rateTol) return true;
        }
      }
      if (c.accountKey === "EXT_PROVED_CARRYFORWARD" && c.priorPeriod) {
        const pRf = failedProvedRf.get(`${c.sheet}::${c.priorPeriod}`);
        if (pRf && Math.abs(c.actualValue - pRf.expected) <= volTolFor(pRf.expected)) return true;
      }
      if (c.accountKey === "EXT_SMOG_CARRYFORWARD" && c.priorPeriod) {
        const pSm = failedSmog.get(`${c.sheet}::${c.priorPeriod}`);
        if (pSm && Math.abs(c.actualValue - pSm.expected) <= tightTol) return true;
      }
      const preErr = failedPreTax.get(key);
      if (preErr && c.accountKey === "EXT_SMOG_AFTERTAX_NCF") {
        const d = preErr.actual - preErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const aftErr = failedAfterTax.get(key);
      if (aftErr && c.accountKey === "EXT_SMOG_FINAL_PROOF") {
        const d = aftErr.actual - aftErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const smErr = failedSmog.get(key);
      if (smErr && c.accountKey === "EXT_CEILING_LIMIT_PROOF") {
        const d = smErr.actual - smErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const clErr = failedCeilLimit.get(key);
      if (clErr && c.accountKey === "EXT_CEILING_CUSHION_PROOF") {
        const d = clErr.actual - clErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const rateErr = failedDdaRate.get(key);
      if (rateErr && c.accountKey === "EXT_DDA_EXPENSE_PROOF" && sched?.production !== undefined) {
        const effVolMult = volumeUnitToBase(sched.volumeUnit) / (sched.ddaRateUnitMultiplier ?? 1);
        const expTrue = Math.abs(sched.production) * effVolMult * rateErr.expected;
        if (Math.abs(c.actualValue - expTrue) <= Math.max(tightTol, Math.abs(expTrue) * 0.005)) return true;
      }
      return false;
    };
    const distinctExtFails = extractiveAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingExtDerived(c));
    const extScore = Math.max(0, Math.round(100 - distinctExtFails.length * 24 - extractiveAudit.warningCount * 8));
    pillars.push({
      id: "EXTRACTIVE_ASC932",
      name: "ASC 932 / SEC 4-10 Oil, Gas & Mining",
      status: extractiveAudit.overallStatus,
      score: extScore,
      weight: 1,
      passCount: extractiveAudit.passCount,
      warningCount: extractiveAudit.warningCount,
      failCount: extractiveAudit.failCount,
      headline: `${extractiveAudit.metrics.standardLabel} (${extractiveAudit.metrics.periodCount} periods${extractiveAudit.metrics.latestReserveLifeYears !== undefined ? ` · R/P ${extractiveAudit.metrics.latestReserveLifeYears.toFixed(1)}y` : ""}): ${extractiveAudit.passCount} Pass · ${extractiveAudit.warningCount} Warn · ${extractiveAudit.failCount} Fail`,
    });
    for (const c of extractiveAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingExtDerived(c);
        pushFlag(
          "EXTRACTIVE_ASC932",
          "ASC 932 / SEC 4-10 Oil, Gas & Mining",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("EXTRACTIVE_ASC932", "ASC 932 / SEC 4-10 Oil, Gas & Mining", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EXTRACTIVE_ASC932",
      name: "ASC 932 / SEC 4-10 Oil, Gas & Mining",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No ASC 932 / SEC Reg S-X 4-10 proved reserves, unit-of-production DD&A, SMOG / PV-10, or full-cost ceiling schedule detected.",
    });
  }

  // ── Pillar 34: NAREIT / EPRA Commercial Real Estate / REIT FFO, AFFO, Same-Store NOI, Cap Rate & DSCR Audit (Weight 2) ──
  const reitAudit = runReitFfoAudit(input, { materiality: safeMateriality });
  for (const w of reitAudit.warnings) addWarning(w);
  if (reitAudit.overallStatus !== "INCOMPLETE") {
    // RT53-11: Deduplicate single-cell fan-out across NAREIT FFO -> Core FFO -> AFFO / FFO per Share, AFFO/sh -> Payout, SS-NOI -> SS-NOI Growth, NOI -> Margin/GAV/Debt Yield/DSCR, GAV -> NAV/LTV, NAV -> NAV/sh!
    const failedNareitFfo = new Map<string, { expected: number; actual: number }>();
    const failedCoreFfo = new Map<string, { expected: number; actual: number }>();
    const failedAffo = new Map<string, { expected: number; actual: number }>();
    const failedAffoPs = new Map<string, { expected: number; actual: number }>();
    const failedNoi = new Map<string, { expected: number; actual: number }>();
    const failedSsNoi = new Map<string, { expected: number; actual: number }>();
    const failedGav = new Map<string, { expected: number; actual: number }>();
    const failedNav = new Map<string, { expected: number; actual: number }>();
    const reitSchedByKey = new Map<string, (typeof reitAudit.schedule)[number]>();
    for (const s of reitAudit.schedule) reitSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of reitAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "REIT_NAREIT_FFO_PROOF") failedNareitFfo.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_CORE_FFO_PROOF") failedCoreFfo.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_AFFO_PROOF") failedAffo.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_AFFO_PER_SHARE_PROOF") failedAffoPs.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_NOI_PROOF") failedNoi.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_SS_NOI_PROOF") failedSsNoi.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_CAP_RATE_GAV_PROOF") failedGav.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "REIT_NAV_BRIDGE_PROOF") failedNav.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }
    const isCascadingReitDerived = (c: (typeof reitAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const tightTol = Math.max(safeMateriality ?? 0, 1, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const sched = reitSchedByKey.get(key);

      const nareitErr = failedNareitFfo.get(key);
      if (nareitErr && c.accountKey === "REIT_CORE_FFO_PROOF") {
        const d = nareitErr.actual - nareitErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      if (nareitErr && c.accountKey === "REIT_NAREIT_FFO_PER_SHARE_PROOF" && sched?.dilutedShares && sched.dilutedShares > 0) {
        if (Math.abs(c.actualValue - nareitErr.expected / sched.dilutedShares) <= 0.015) return true;
      }
      const coreErr = failedCoreFfo.get(key);
      if (coreErr && c.accountKey === "REIT_CORE_FFO_PER_SHARE_PROOF" && sched?.dilutedShares && sched.dilutedShares > 0) {
        if (Math.abs(c.actualValue - coreErr.expected / sched.dilutedShares) <= 0.015) return true;
      }
      const primaryFfoErr = coreErr ?? nareitErr;
      if (primaryFfoErr && c.accountKey === "REIT_AFFO_PROOF") {
        const d = primaryFfoErr.actual - primaryFfoErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      if (primaryFfoErr && c.accountKey === "REIT_FFO_PER_SHARE_PROOF" && sched?.dilutedShares && sched.dilutedShares > 0) {
        if (Math.abs(c.actualValue - primaryFfoErr.expected / sched.dilutedShares) <= 0.015) return true;
      }
      const affoErr = failedAffo.get(key);
      if (affoErr && c.accountKey === "REIT_AFFO_PER_SHARE_PROOF" && sched?.dilutedShares && sched.dilutedShares > 0) {
        if (Math.abs(c.actualValue - affoErr.expected / sched.dilutedShares) <= 0.015) return true;
      }
      if (affoErr && c.accountKey === "REIT_AFFO_PAYOUT_PROOF" && sched?.dividendsPaid !== undefined && Math.abs(affoErr.expected) > 1e-6) {
        if (Math.abs(c.actualValue - Math.abs(sched.dividendsPaid) / affoErr.expected) <= 0.0015) return true;
      }
      const affoPsErr = failedAffoPs.get(key);
      if (affoPsErr && c.accountKey === "REIT_AFFO_PAYOUT_PROOF" && sched?.dividendsPerShare !== undefined && Math.abs(affoPsErr.expected) > 1e-6) {
        if (Math.abs(c.actualValue - Math.abs(sched.dividendsPerShare) / affoPsErr.expected) <= 0.0015) return true;
      }
      const ssErr = failedSsNoi.get(key);
      if (ssErr && c.accountKey === "REIT_SS_NOI_GROWTH_PROOF" && c.priorPeriod) {
        const prevSched = reitSchedByKey.get(`${c.sheet}::${c.priorPeriod}`);
        if (prevSched?.sameStoreNoi !== undefined && Math.abs(prevSched.sameStoreNoi) > 1e-6) {
          const trueGrowth = (ssErr.expected - prevSched.sameStoreNoi) / Math.abs(prevSched.sameStoreNoi);
          if (Math.abs(c.actualValue - trueGrowth) <= 0.0015) return true;
        }
      }
      const noiErr = failedNoi.get(key);
      if (noiErr && c.accountKey === "REIT_NOI_MARGIN_PROOF" && sched?.rentalRevenue && sched.rentalRevenue > 0) {
        if (Math.abs(c.actualValue - noiErr.expected / sched.rentalRevenue) <= 0.0015) return true;
      }
      if (noiErr && c.accountKey === "REIT_CAP_RATE_GAV_PROOF" && sched?.impliedCapRate && sched.impliedCapRate > 0) {
        const annTrue = sched.noiIsAnnualized ? noiErr.expected : noiErr.expected * sched.periodsPerYear;
        if (Math.abs(c.actualValue - annTrue / sched.impliedCapRate) <= tightTol) return true;
      }
      if (noiErr && c.accountKey === "REIT_DEBT_YIELD_PROOF" && sched?.totalDebt && sched.totalDebt > 0) {
        const annTrue = sched.noiIsAnnualized ? noiErr.expected : noiErr.expected * sched.periodsPerYear;
        if (Math.abs(c.actualValue - annTrue / sched.totalDebt) <= 0.0015) return true;
      }
      if (noiErr && c.accountKey === "REIT_DSCR_PROOF") {
        const svc = sched?.totalDebtService !== undefined ? Math.abs(sched.totalDebtService) : sched?.interestExpense !== undefined ? Math.abs(sched.interestExpense) + Math.abs(sched.principalAmort ?? 0) : 0;
        const dscrNum = sched?.debtServiceIsAnnualized && !sched.noiIsAnnualized ? noiErr.expected * sched.periodsPerYear : noiErr.expected;
        if (svc > 0 && Math.abs(c.actualValue - dscrNum / svc) <= 0.015) return true;
      }
      const gavErr = failedGav.get(key);
      if (gavErr && c.accountKey === "REIT_NAV_BRIDGE_PROOF") {
        const d = gavErr.actual - gavErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      if (gavErr && c.accountKey === "REIT_LTV_PROOF" && sched?.totalDebt !== undefined && gavErr.expected > 0) {
        if (Math.abs(c.actualValue - sched.totalDebt / gavErr.expected) <= 0.0015) return true;
      }
      const navErr = failedNav.get(key);
      if (navErr && c.accountKey === "REIT_NAV_PER_SHARE_PROOF" && sched?.dilutedShares && sched.dilutedShares > 0) {
        if (Math.abs(c.actualValue - navErr.expected / sched.dilutedShares) <= 0.015) return true;
      }
      return false;
    };
    const distinctReitFails = reitAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingReitDerived(c));
    const reitScore = Math.max(0, Math.round(100 - distinctReitFails.length * 24 - reitAudit.warningCount * 8));
    pillars.push({
      id: "REIT_NAREIT_FFO",
      name: "NAREIT / EPRA REIT FFO, NOI & NAV",
      status: reitAudit.overallStatus,
      score: reitScore,
      weight: 1,
      passCount: reitAudit.passCount,
      warningCount: reitAudit.warningCount,
      failCount: reitAudit.failCount,
      headline: `${reitAudit.metrics.standardLabel} (${reitAudit.metrics.periodCount} periods${reitAudit.metrics.latestCapRatePct !== undefined ? ` · Cap ${(reitAudit.metrics.latestCapRatePct * 100).toFixed(2)}%` : ""}): ${reitAudit.passCount} Pass · ${reitAudit.warningCount} Warn · ${reitAudit.failCount} Fail`,
    });
    for (const c of reitAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingReitDerived(c);
        pushFlag(
          "REIT_NAREIT_FFO",
          "NAREIT / EPRA REIT FFO, NOI & NAV",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("REIT_NAREIT_FFO", "NAREIT / EPRA REIT FFO, NOI & NAV", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "REIT_NAREIT_FFO",
      name: "NAREIT / EPRA REIT FFO, NOI & NAV",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No NAREIT / EPRA REIT FFO, AFFO, Same-Store NOI, Cap Rate valuation, or CRE debt schedule detected.",
    });
  }

  // ── Pillar 35: Basel III / FFIEC Call Report Bank Capital Adequacy, NIM, Efficiency & Liquidity Audit (Weight 2) ──
  const bankAudit = runBankCapitalAudit(input, { materiality: safeMateriality });
  for (const w of bankAudit.warnings) addWarning(w);
  if (bankAudit.overallStatus !== "INCOMPLETE") {
    // Deduplicate single-cell fan-out (Tier 1 Stack -> Total Cap / Tier 1 Ratio / Leverage; Total Cap -> Total RBC; TCE -> TCE/TA; NII -> NIM / Total Rev / PPNR / Efficiency; Total Rev -> PPNR / Efficiency)
    const failedTier1 = new Map<string, { expected: number; actual: number }>();
    const failedTotCap = new Map<string, { expected: number; actual: number }>();
    const failedTce = new Map<string, { expected: number; actual: number }>();
    const failedTangAssets = new Map<string, { expected: number; actual: number }>();
    const failedNii = new Map<string, { expected: number; actual: number }>();
    const failedTotRev = new Map<string, { expected: number; actual: number }>();
    const bankSchedByKey = new Map<string, (typeof bankAudit.schedule)[number]>();
    for (const s of bankAudit.schedule) bankSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of bankAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "BANK_TIER1_STACK_PROOF") failedTier1.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "BANK_TOTAL_CAP_STACK_PROOF") failedTotCap.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "BANK_TCE_PROOF") failedTce.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "BANK_TANGIBLE_ASSETS_PROOF") failedTangAssets.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "BANK_NII_PROOF") failedNii.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "BANK_TOTAL_REV_PROOF") failedTotRev.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }
    const isCascadingBankDerived = (c: (typeof bankAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = bankSchedByKey.get(key);
      // RT54-12: Use sheet-scale moneyTol from bankAudit schedule instead of hardcoded $1!
      const tightTol = Math.max(
        safeMateriality ?? 0,
        sched?.moneyTol ?? 1,
        1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)),
      );

      const t1Err = failedTier1.get(key);
      if (t1Err && c.accountKey === "BANK_TOTAL_CAP_STACK_PROOF") {
        const d = t1Err.actual - t1Err.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      if (t1Err && c.accountKey === "BANK_TIER1_RATIO_PROOF" && sched?.rwa && sched.rwa > 0) {
        if (Math.abs(c.actualValue - t1Err.expected / sched.rwa) <= 0.0015) return true;
      }
      if (t1Err && c.accountKey === "BANK_TIER1_LEVERAGE_PROOF" && sched?.leverageExposure && sched.leverageExposure > 0) {
        if (Math.abs(c.actualValue - t1Err.expected / sched.leverageExposure) <= 0.0015) return true;
      }
      if (t1Err && c.accountKey === "BANK_SLR_PROOF" && sched?.slrExposure && sched.slrExposure > 0) {
        if (Math.abs(c.actualValue - t1Err.expected / sched.slrExposure) <= 0.0015) return true;
      }
      const tcErr = failedTotCap.get(key);
      if (tcErr && c.accountKey === "BANK_TOTAL_RBC_RATIO_PROOF" && sched?.rwa && sched.rwa > 0) {
        if (Math.abs(c.actualValue - tcErr.expected / sched.rwa) <= 0.0015) return true;
      }
      const tceErr = failedTce.get(key);
      const taErr = failedTangAssets.get(key);
      if ((tceErr || taErr) && c.accountKey === "BANK_TCE_RATIO_PROOF") {
        const trueTce = tceErr ? tceErr.expected : sched?.tangibleCommonEquity;
        const trueTa = taErr ? taErr.expected : sched?.tangibleAssets;
        if (trueTce !== undefined && trueTa !== undefined && trueTa > 0) {
          if (Math.abs(c.actualValue - trueTce / trueTa) <= 0.0015) return true;
        }
      }
      const niiErr = failedNii.get(key);
      if (niiErr && c.accountKey === "BANK_NIM_PROOF" && sched?.avgEarningAssets && sched.avgEarningAssets > 0) {
        const annTrue = sched.niiIsAnnualized ? niiErr.expected : niiErr.expected * sched.periodsPerYear;
        if (Math.abs(c.actualValue - annTrue / sched.avgEarningAssets) <= 0.0015) return true;
      }
      if (niiErr && c.accountKey === "BANK_TOTAL_REV_PROOF") {
        const d = niiErr.actual - niiErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      // RT54-12: Also deduplicate NII -> PPNR / Efficiency directly when Total Revenue row is omitted!
      if (niiErr && sched?.totalRevenue === undefined && sched?.nonInterestIncome !== undefined) {
        const trueRev = niiErr.expected + sched.nonInterestIncome;
        if (c.accountKey === "BANK_PPNR_PROOF" && sched.nonInterestExpense !== undefined) {
          const truePpnr = trueRev - Math.abs(sched.nonInterestExpense);
          if (Math.abs(c.actualValue - truePpnr) <= tightTol) return true;
        }
        if (c.accountKey === "BANK_EFFICIENCY_RATIO_PROOF" && sched.nonInterestExpense !== undefined && trueRev > 0) {
          if (Math.abs(c.actualValue - Math.abs(sched.nonInterestExpense) / trueRev) <= 0.0015) return true;
        }
      }
      const revErr = failedTotRev.get(key);
      if (revErr && c.accountKey === "BANK_PPNR_PROOF") {
        const d = revErr.actual - revErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      if (revErr && c.accountKey === "BANK_EFFICIENCY_RATIO_PROOF" && sched?.nonInterestExpense !== undefined && revErr.expected > 0) {
        if (Math.abs(c.actualValue - Math.abs(sched.nonInterestExpense) / revErr.expected) <= 0.0015) return true;
      }
      return false;
    };
    const distinctBankFails = bankAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingBankDerived(c));
    const bankScore = Math.max(0, Math.round(100 - distinctBankFails.length * 24 - bankAudit.warningCount * 8));
    pillars.push({
      id: "BANK_BASEL3_CAPITAL",
      name: "Basel III / FFIEC Bank Capital & NIM",
      status: bankAudit.overallStatus,
      score: bankScore,
      weight: 1,
      passCount: bankAudit.passCount,
      warningCount: bankAudit.warningCount,
      failCount: bankAudit.failCount,
      headline: `${bankAudit.metrics.standardLabel} (${bankAudit.metrics.periodCount} periods${bankAudit.metrics.latestCet1Ratio !== undefined ? ` · CET1 ${(bankAudit.metrics.latestCet1Ratio * 100).toFixed(2)}%` : ""}): ${bankAudit.passCount} Pass · ${bankAudit.warningCount} Warn · ${bankAudit.failCount} Fail`,
    });
    for (const c of bankAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingBankDerived(c);
        pushFlag(
          "BANK_BASEL3_CAPITAL",
          "Basel III / FFIEC Bank Capital & NIM",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("BANK_BASEL3_CAPITAL", "Basel III / FFIEC Bank Capital & NIM", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "BANK_BASEL3_CAPITAL",
      name: "Basel III / FFIEC Bank Capital & NIM",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Basel III / FFIEC Call Report capital adequacy, NIM, efficiency ratio, LCR, or NSFR schedule detected.",
    });
  }

  // ── Pillar 36: DOT Form 41 / IATA Aviation, Shipping & Fleet Economics Audit (Weight 2) ──
  const airlineAudit = runAirlineFleetAudit(input, { materiality: safeMateriality });
  for (const w of airlineAudit.warnings) addWarning(w);
  if (airlineAudit.overallStatus !== "INCOMPLETE") {
    // Deduplicate single-cell fan-out (RT55-11: Rev Bridge -> RASM/OperInc/EBITDAR Margin; OperInc -> EBITDA -> EBITDAR -> Margin/AdjLev; AdjDebt -> AdjLev; RASM/CASM -> Unit Spread; LF/Yield -> PRASM; Fuel -> CASM-ex Fuel)
    const failedRevBridge = new Map<string, { expected: number; actual: number }>();
    const failedOpInc = new Map<string, { expected: number; actual: number }>();
    const failedEbitda = new Map<string, { expected: number; actual: number }>();
    const failedEbitdar = new Map<string, { expected: number; actual: number }>();
    const failedAdjDebt = new Map<string, { expected: number; actual: number }>();
    const failedRasm = new Map<string, { expected: number; actual: number }>();
    const failedCasm = new Map<string, { expected: number; actual: number }>();
    const failedLf = new Map<string, { expected: number; actual: number }>();
    const failedYield = new Map<string, { expected: number; actual: number }>();
    const failedFuel = new Map<string, { expected: number; actual: number }>();
    const airSchedByKey = new Map<string, (typeof airlineAudit.schedule)[number]>();
    for (const s of airlineAudit.schedule) airSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of airlineAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "AIR_REV_BRIDGE_PROOF") failedRevBridge.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_OPER_INC_PROOF") failedOpInc.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_EBITDA_PROOF") failedEbitda.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_EBITDAR_PROOF") failedEbitdar.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_ADJ_DEBT_PROOF") failedAdjDebt.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_RASM_PROOF") failedRasm.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_CASM_PROOF") failedCasm.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_LOAD_FACTOR_PROOF") failedLf.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_YIELD_PROOF") failedYield.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "AIR_FUEL_COST_PROOF") failedFuel.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }
    const isCascadingAirDerived = (c: (typeof airlineAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = airSchedByKey.get(key);
      const tightTol = Math.max(
        safeMateriality ?? 0,
        sched?.moneyTol ?? 1,
        1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)),
      );
      const subunit = sched && (sched.currency === "JPY" || sched.currency === "KRW" || sched.currency === "VND" || sched.currency === "IDR") ? 1 : 100;
      const revErr = failedRevBridge.get(key);
      if (revErr && c.accountKey === "AIR_RASM_PROOF" && sched?.asm && sched.asm > 0) {
        if (Math.abs(c.actualValue - (revErr.expected / sched.asm) * subunit) <= 0.025) return true;
      }
      if (revErr && c.accountKey === "AIR_OPER_INC_PROOF") {
        const d = revErr.actual - revErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const opErr = failedOpInc.get(key);
      if (opErr && c.accountKey === "AIR_EBITDA_PROOF") {
        const d = opErr.actual - opErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const ebitdaErr = failedEbitda.get(key);
      if (ebitdaErr && c.accountKey === "AIR_EBITDAR_PROOF") {
        const d = ebitdaErr.actual - ebitdaErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue - d)) <= tightTol) return true;
      }
      const ebitdarErr = failedEbitdar.get(key);
      if ((ebitdarErr || revErr) && c.accountKey === "AIR_EBITDAR_MARGIN_PROOF") {
        const trueEb = ebitdarErr ? ebitdarErr.expected : sched?.ebitdar;
        const trueRev = revErr ? revErr.expected : sched?.totalRevenue;
        if (trueEb !== undefined && trueRev !== undefined && trueRev > 0) {
          if (Math.abs(c.actualValue - trueEb / trueRev) <= 0.0015) return true;
        }
      }
      const adjDebtErr = failedAdjDebt.get(key);
      if ((ebitdarErr || adjDebtErr) && c.accountKey === "AIR_ADJ_LEVERAGE_PROOF") {
        const trueDebt = adjDebtErr ? adjDebtErr.expected : sched?.adjustedDebt;
        const baseEb = ebitdarErr ? ebitdarErr.expected : sched?.ebitdar;
        const trueEbitdar = baseEb !== undefined ? (sched?.ebitdarIsAnnualized ? baseEb : baseEb * (sched?.periodsPerYear ?? 1)) : undefined;
        if (trueDebt !== undefined && trueEbitdar !== undefined && trueEbitdar > 0) {
          if (Math.abs(c.actualValue - trueDebt / trueEbitdar) <= 0.025) return true;
        }
      }
      // RT55-11: Compare reported Unit Spread against propagated cell difference (rasmActual - casmActual)!
      const rasmErr = failedRasm.get(key);
      const casmErr = failedCasm.get(key);
      if ((rasmErr || casmErr) && c.accountKey === "AIR_UNIT_SPREAD_PROOF") {
        const cellR = rasmErr ? rasmErr.actual : sched?.rasmCents;
        const cellC = casmErr ? casmErr.actual : sched?.casmCents;
        if (cellR !== undefined && cellC !== undefined && Math.abs(c.actualValue - (cellR - cellC)) <= 0.04) return true;
      }
      const lfErr = failedLf.get(key);
      const yldErr = failedYield.get(key);
      if ((lfErr || yldErr) && c.accountKey === "AIR_PRASM_YIELD_LF_PROOF") {
        const trueLf = lfErr ? lfErr.expected : sched?.loadFactor;
        const trueYld = yldErr ? yldErr.expected : sched?.passengerYieldCents;
        if (trueLf !== undefined && trueYld !== undefined && Math.abs(c.actualValue - trueLf * trueYld) <= 0.03) return true;
      }
      const fuelErr = failedFuel.get(key);
      if (fuelErr && c.accountKey === "AIR_CASM_EX_FUEL_PROOF" && sched?.totalOpEx !== undefined && sched.asm && sched.asm > 0) {
        const trueCasmEx = ((Math.abs(sched.totalOpEx) - Math.abs(fuelErr.expected)) / sched.asm) * subunit;
        if (Math.abs(c.actualValue - trueCasmEx) <= 0.03) return true;
      }
      return false;
    };
    const distinctAirFails = airlineAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingAirDerived(c));
    const airScore = Math.max(0, Math.round(100 - distinctAirFails.length * 24 - airlineAudit.warningCount * 8));
    pillars.push({
      id: "AIRLINE_FLEET_ECONOMICS",
      name: "DOT / IATA Aviation & Fleet KPIs",
      status: airlineAudit.overallStatus,
      score: airScore,
      weight: 1,
      passCount: airlineAudit.passCount,
      warningCount: airlineAudit.warningCount,
      failCount: airlineAudit.failCount,
      headline: `${airlineAudit.metrics.standardLabel} (${airlineAudit.metrics.periodCount} periods${airlineAudit.metrics.latestLoadFactor !== undefined ? ` · LF ${(airlineAudit.metrics.latestLoadFactor * 100).toFixed(1)}%` : ""}): ${airlineAudit.passCount} Pass · ${airlineAudit.warningCount} Warn · ${airlineAudit.failCount} Fail`,
    });
    for (const c of airlineAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingAirDerived(c);
        pushFlag(
          "AIRLINE_FLEET_ECONOMICS",
          "DOT / IATA Aviation & Fleet KPIs",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("AIRLINE_FLEET_ECONOMICS", "DOT / IATA Aviation & Fleet KPIs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AIRLINE_FLEET_ECONOMICS",
      name: "DOT / IATA Aviation & Fleet KPIs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No DOT Form 41 / IATA airline RASM/CASM, fuel, EBITDAR or fleet utilization schedule detected.",
    });
  }

  // ── Pillar 37: FCC / IFRS Telecom, Media & Cable Subscriber Economics Audit (Weight 2) ──
  const telecomAudit = runTelecomSubAudit(input, { materiality: safeMateriality });
  for (const w of telecomAudit.warnings) addWarning(w);
  if (telecomAudit.overallStatus !== "INCOMPLETE") {
    const failedNetAdds = new Map<string, { expected: number; actual: number }>();
    const failedRoll = new Map<string, { expected: number; actual: number }>();
    const failedAvgSubs = new Map<string, { expected: number; actual: number }>();
    const failedChurn = new Map<string, { expected: number; actual: number }>();
    const failedArpu = new Map<string, { expected: number; actual: number }>();
    const failedSac = new Map<string, { expected: number; actual: number }>();
    const failedLtv = new Map<string, { expected: number; actual: number }>();
    const telSchedByKey = new Map<string, (typeof telecomAudit.schedule)[number]>();
    for (const s of telecomAudit.schedule) telSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of telecomAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "TEL_NET_ADDS_PROOF") failedNetAdds.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_SUB_ROLLFORWARD_PROOF") failedRoll.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_AVG_SUBS_PROOF") failedAvgSubs.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_CHURN_RATE_PROOF") failedChurn.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_ARPU_PROOF") failedArpu.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_SAC_PROOF") failedSac.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "TEL_LTV_PROOF") failedLtv.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }
    const isCascadingTelDerived = (c: (typeof telecomAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = telSchedByKey.get(key);
      const tightSubTol = Math.max(sched?.subTol ?? 1, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const naErr = failedNetAdds.get(key);
      if (naErr && c.accountKey === "TEL_SUB_ROLLFORWARD_PROOF") {
        const d = naErr.actual - naErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue + d)) <= tightSubTol) return true;
      }
      const rollErr = failedRoll.get(key);
      if (rollErr && c.accountKey === "TEL_AVG_SUBS_PROOF" && sched?.begSubscribers !== undefined) {
        if (Math.abs(c.actualValue - (sched.begSubscribers + rollErr.expected) / 2) <= tightSubTol) return true;
      }
      // RT56-07: If prior period Ending Subscribers failed rollforward (actual != expected) and current period Beginning Subscribers ties to the uncorrupted expected ending balance, carryforward is a derived cascade!
      if (c.accountKey === "TEL_SUB_CARRYFORWARD_PROOF" && c.priorPeriod) {
        const prevRollErr = failedRoll.get(`${c.sheet}::${c.priorPeriod}`);
        if (prevRollErr && Math.abs(c.actualValue - prevRollErr.expected) <= tightSubTol) return true;
      }
      const avgErr = failedAvgSubs.get(key);
      if (avgErr && c.accountKey === "TEL_CHURN_RATE_PROOF" && sched?.disconnections !== undefined && avgErr.expected > 0) {
        const base = Math.abs(sched.disconnections) / (avgErr.expected * sched.monthsInPeriod);
        const expC = sched.churnIsAnnual ? base * 12 : base;
        if (Math.abs(c.actualValue - expC) <= 0.0015) return true;
      }
      if (avgErr && c.accountKey === "TEL_ARPU_PROOF" && avgErr.expected > 0) {
        const rev = sched?.serviceRevenue ?? sched?.totalRevenue;
        if (rev !== undefined) {
          const base = rev / (avgErr.expected * sched!.monthsInPeriod);
          const expA = sched!.arpuIsAnnual ? base * 12 : base;
          if (Math.abs(c.actualValue - expA) <= Math.max(0.025, 0.002 * Math.abs(expA))) return true;
        }
      }
      const churnErr = failedChurn.get(key);
      const arpuErr = failedArpu.get(key);
      const derivedCellLtv = (() => {
        if (!(churnErr || arpuErr) || !sched?.grossMargin || sched.grossMargin <= 0) return undefined;
        const cellA = arpuErr
          ? (sched.arpuIsAnnual ? arpuErr.actual / 12 : arpuErr.actual)
          : (sched.arpu !== undefined ? (sched.arpuIsAnnual ? sched.arpu / 12 : sched.arpu) : undefined);
        const cellC = churnErr ? (sched.churnIsAnnual ? churnErr.actual / 12 : churnErr.actual) : sched.monthlyChurnRate;
        if (cellA !== undefined && cellC !== undefined && cellC > 1e-6) {
          return (cellA * sched.grossMargin) / cellC;
        }
        return undefined;
      })();
      if (derivedCellLtv !== undefined && c.accountKey === "TEL_LTV_PROOF") {
        if (Math.abs(c.actualValue - derivedCellLtv) <= Math.max(1.0, 0.005 * Math.abs(derivedCellLtv))) return true;
      }
      const ltvErr = failedLtv.get(key);
      const sacErr = failedSac.get(key);
      if ((ltvErr || sacErr || (sched?.subscriberLtv === undefined && derivedCellLtv !== undefined)) && c.accountKey === "TEL_LTV_SAC_PROOF") {
        const cellLtv = ltvErr ? ltvErr.actual : (sched?.subscriberLtv ?? derivedCellLtv);
        const cellSac = sacErr ? sacErr.actual : sched?.sac;
        if (cellLtv !== undefined && cellSac !== undefined && cellSac > 1e-6) {
          if (Math.abs(c.actualValue - cellLtv / cellSac) <= Math.max(0.025, 0.005 * Math.abs(cellLtv / cellSac))) return true;
        }
      }
      return false;
    };
    const distinctTelFails = telecomAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingTelDerived(c));
    const telScore = Math.max(0, Math.round(100 - distinctTelFails.length * 24 - telecomAudit.warningCount * 8));
    pillars.push({
      id: "TELECOM_SUBSCRIBER_ECONOMICS",
      name: "FCC / IFRS Telecom & Subscriber KPIs",
      status: telecomAudit.overallStatus,
      score: telScore,
      weight: 1,
      passCount: telecomAudit.passCount,
      warningCount: telecomAudit.warningCount,
      failCount: telecomAudit.failCount,
      headline: `${telecomAudit.metrics.standardLabel} (${telecomAudit.metrics.periodCount} periods${telecomAudit.metrics.latestMonthlyChurn !== undefined ? ` · Churn ${(telecomAudit.metrics.latestMonthlyChurn * 100).toFixed(2)}%` : ""}): ${telecomAudit.passCount} Pass · ${telecomAudit.warningCount} Warn · ${telecomAudit.failCount} Fail`,
    });
    for (const c of telecomAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingTelDerived(c);
        pushFlag(
          "TELECOM_SUBSCRIBER_ECONOMICS",
          "FCC / IFRS Telecom & Subscriber KPIs",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("TELECOM_SUBSCRIBER_ECONOMICS", "FCC / IFRS Telecom & Subscriber KPIs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "TELECOM_SUBSCRIBER_ECONOMICS",
      name: "FCC / IFRS Telecom & Subscriber KPIs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No FCC / IFRS telecom subscriber rollforward, ARPU, churn, SAC/LTV, OIBDA, CapEx or tower tenancy schedule detected.",
    });
  }

  // ── Pillar 38: SEC / NRF Retail, E-Commerce & USALI Hospitality Unit Economics Audit (Weight 2) ──
  const retailAudit = runRetailHospitalityAudit(input, { materiality: safeMateriality });
  for (const w of retailAudit.warnings) addWarning(w);
  if (retailAudit.overallStatus !== "INCOMPLETE") {
    const failedRetNet = new Map<string, { expected: number; actual: number }>();
    const failedRetRoll = new Map<string, { expected: number; actual: number }>();
    const failedRetOcc = new Map<string, { expected: number; actual: number }>();
    const failedRetAdr = new Map<string, { expected: number; actual: number }>();
    const failedRetGp = new Map<string, { expected: number; actual: number }>();
    const failedRetFw = new Map<string, { expected: number; actual: number }>();
    const retSchedByKey = new Map<string, (typeof retailAudit.schedule)[number]>();
    for (const s of retailAudit.schedule) retSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of retailAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "RET_NET_STORES_PROOF") failedRetNet.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "RET_STORE_ROLLFORWARD_PROOF") failedRetRoll.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "HOSP_OCCUPANCY_PROOF") failedRetOcc.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "HOSP_ADR_PROOF") failedRetAdr.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "RET_GROSS_PROFIT_PROOF") failedRetGp.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "RET_FOUR_WALL_EBITDA_PROOF") failedRetFw.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }

    const isCascadingRetDerived = (c: (typeof retailAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = retSchedByKey.get(key);
      const tightStoreTol = Math.max(sched?.storeTol ?? 0.5, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const tightMoneyTol = Math.max(sched?.moneyTol ?? 1, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const naErr = failedRetNet.get(key);
      if (naErr && c.accountKey === "RET_STORE_ROLLFORWARD_PROOF") {
        const d = naErr.actual - naErr.expected;
        if (Math.abs(c.actualValue - (c.expectedValue + d)) <= tightStoreTol) return true;
      }
      const rollErr = failedRetRoll.get(key);
      if (rollErr && c.accountKey === "RET_AVG_STORES_PROOF" && sched?.begStores !== undefined) {
        if (Math.abs(c.actualValue - (sched.begStores + rollErr.expected) / 2) <= tightStoreTol) return true;
      }
      if (c.accountKey === "RET_STORE_CARRYFORWARD_PROOF" && c.priorPeriod) {
        const prevRoll = failedRetRoll.get(`${c.sheet}::${c.priorPeriod}`);
        if (prevRoll && Math.abs(c.actualValue - prevRoll.expected) <= tightStoreTol) return true;
      }
      const occErr = failedRetOcc.get(key);
      const adrErr = failedRetAdr.get(key);
      if ((occErr || adrErr) && c.accountKey === "HOSP_REVPAR_PROOF") {
        const cellOcc = occErr ? occErr.expected : sched?.occupancyRate;
        const cellAdr = adrErr ? adrErr.expected : sched?.adr;
        if (cellOcc !== undefined && cellAdr !== undefined) {
          const expFromTrue = cellAdr * cellOcc;
          if (Math.abs(c.actualValue - expFromTrue) <= Math.max(0.05, 0.005 * Math.abs(expFromTrue))) return true;
        }
      }
      const gpErr = failedRetGp.get(key);
      if (gpErr && c.accountKey === "RET_GROSS_MARGIN_PROOF" && sched?.netSales && sched.netSales > 0) {
        if (Math.abs(c.actualValue - gpErr.expected / sched.netSales) <= 0.0015) return true;
      }
      if (gpErr && c.accountKey === "RET_FOUR_WALL_EBITDA_PROOF" && sched?.storeOpex !== undefined) {
        if (Math.abs(c.actualValue - (gpErr.expected - Math.abs(sched.storeOpex))) <= tightMoneyTol) return true;
      }
      if (gpErr && c.accountKey === "RET_GMROI_PROOF" && sched?.avgInventory && sched.avgInventory > 0) {
        const annF = 12 / sched.monthsInPeriod;
        const expTrue = (gpErr.expected * annF) / sched.avgInventory;
        if (Math.abs(c.actualValue - expTrue) <= Math.max(0.025, 0.005 * Math.abs(expTrue))) return true;
      }
      // RT57-10: 2-hop cascade GP -> 4-Wall EBITDA (passed via cell GP) -> 4-Wall EBITDA Margin (retains true margin)!
      if (
        gpErr &&
        c.accountKey === "RET_FOUR_WALL_MARGIN_PROOF" &&
        sched?.storeOpex !== undefined &&
        sched?.netSales &&
        sched.netSales > 0
      ) {
        if (Math.abs(c.actualValue - (gpErr.expected - Math.abs(sched.storeOpex)) / sched.netSales) <= 0.0015) return true;
      }
      const fwErr = failedRetFw.get(key);
      if (fwErr && c.accountKey === "RET_FOUR_WALL_MARGIN_PROOF" && sched?.netSales && sched.netSales > 0) {
        if (Math.abs(c.actualValue - fwErr.expected / sched.netSales) <= 0.0015) return true;
      }
      return false;
    };

    const distinctRetFails = retailAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingRetDerived(c));
    const retScore = Math.max(0, Math.round(100 - distinctRetFails.length * 24 - retailAudit.warningCount * 8));
    pillars.push({
      id: "RETAIL_HOSPITALITY_UNIT_ECON",
      name: "Retail, E-Commerce & Hospitality KPIs",
      status: retailAudit.overallStatus,
      score: retScore,
      weight: 1,
      passCount: retailAudit.passCount,
      warningCount: retailAudit.warningCount,
      failCount: retailAudit.failCount,
      headline: `${retailAudit.metrics.standardLabel} (${retailAudit.metrics.periodCount} periods${retailAudit.metrics.latestCompSalesGrowth !== undefined ? ` · Comp ${(retailAudit.metrics.latestCompSalesGrowth * 100).toFixed(2)}%` : retailAudit.metrics.latestRevpar !== undefined ? ` · RevPAR ${retailAudit.metrics.latestRevpar.toFixed(2)}` : ""}): ${retailAudit.passCount} Pass · ${retailAudit.warningCount} Warn · ${retailAudit.failCount} Fail`,
    });
    for (const c of retailAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingRetDerived(c);
        pushFlag(
          "RETAIL_HOSPITALITY_UNIT_ECON",
          "Retail, E-Commerce & Hospitality KPIs",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("RETAIL_HOSPITALITY_UNIT_ECON", "Retail, E-Commerce & Hospitality KPIs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "RETAIL_HOSPITALITY_UNIT_ECON",
      name: "Retail, E-Commerce & Hospitality KPIs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No SEC/NRF retail store rollforward, comp sales, GMV/take-rate/AOV, USALI RevPAR/ADR, 4-wall EBITDA or GMROI schedule detected.",
    });
  }

  // ── Pillar 39: FERC / ASC 980 Regulated Utilities & Power Generation Rate-Base Economics Audit (Weight 2) ──
  const utilityAudit = runUtilityRateBaseAudit(input, { materiality: safeMateriality });
  for (const w of utilityAudit.warnings) addWarning(w);
  if (utilityAudit.overallStatus !== "INCOMPLETE") {
    const failedUtilRoll = new Map<string, { expected: number; actual: number }>();
    const failedUtilAvg = new Map<string, { expected: number; actual: number }>();
    const failedUtilCapStruct = new Map<string, { expected: number; actual: number }>();
    const failedUtilWacc = new Map<string, { expected: number; actual: number }>();
    const failedUtilRet = new Map<string, { expected: number; actual: number }>();
    const utilSchedByKey = new Map<string, (typeof utilityAudit.schedule)[number]>();
    for (const s of utilityAudit.schedule) utilSchedByKey.set(`${s.sheet}::${s.period}`, s);

    for (const c of utilityAudit.checks) {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) continue;
      const k = `${c.sheet}::${c.period}`;
      if (c.accountKey === "UTIL_RATEBASE_ROLLFORWARD_PROOF") failedUtilRoll.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "UTIL_AVG_RATEBASE_PROOF") failedUtilAvg.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "UTIL_CAP_STRUCT_SUM_PROOF") failedUtilCapStruct.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "UTIL_WACC_PROOF") failedUtilWacc.set(k, { expected: c.expectedValue, actual: c.actualValue });
      else if (c.accountKey === "UTIL_ALLOWED_RETURN_PROOF") failedUtilRet.set(k, { expected: c.expectedValue, actual: c.actualValue });
    }

    const isCascadingUtilDerived = (c: (typeof utilityAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || !c.period || c.expectedValue === undefined || c.actualValue === undefined) return false;
      const key = `${c.sheet}::${c.period}`;
      const sched = utilSchedByKey.get(key);
      const tightTol = Math.max(sched?.moneyTol ?? 1, 1e-9 * Math.max(1, Math.abs(c.expectedValue), Math.abs(c.actualValue)));
      const annF = sched ? 12 / sched.monthsInPeriod : 1;
      const rollErr = failedUtilRoll.get(key);
      if (rollErr && c.accountKey === "UTIL_AVG_RATEBASE_PROOF" && sched?.begRateBase !== undefined) {
        if (Math.abs(c.actualValue - (sched.begRateBase + rollErr.expected) / 2) <= tightTol) return true;
      }
      if (c.accountKey === "UTIL_RATEBASE_CARRYFORWARD_PROOF" && c.priorPeriod) {
        const prevRoll = failedUtilRoll.get(`${c.sheet}::${c.priorPeriod}`);
        if (prevRoll && Math.abs(c.actualValue - prevRoll.expected) <= tightTol) return true;
      }
      // RT58-14: rollErr -> UTIL_ALLOWED_RETURN_PROOF when AVG_RATE_BASE is absent (using END_RATE_BASE or derived avg)
      if (rollErr && c.accountKey === "UTIL_ALLOWED_RETURN_PROOF" && sched?.allowedRor !== undefined) {
        const trueRb = sched.begRateBase !== undefined ? (sched.begRateBase + rollErr.expected) / 2 : rollErr.expected;
        if (Math.abs(c.actualValue - (trueRb * sched.allowedRor) / annF) <= tightTol) return true;
      }
      // RT58-14: avgErr -> UTIL_ALLOWED_RETURN_PROOF
      const avgErr = failedUtilAvg.get(key);
      if (avgErr && c.accountKey === "UTIL_ALLOWED_RETURN_PROOF" && sched?.allowedRor !== undefined) {
        if (Math.abs(c.actualValue - (avgErr.expected * sched.allowedRor) / annF) <= tightTol) return true;
      }
      // RT58-14: capStructErr -> UTIL_WACC_PROOF (when debt ratio typo breaks Equity+Debt=100% AND WACC!)
      const capErr = failedUtilCapStruct.get(key);
      if (capErr && c.accountKey === "UTIL_WACC_PROOF" && sched?.equityRatio !== undefined && sched?.allowedRoe !== undefined && sched?.costOfDebt !== undefined) {
        const trueWacc = sched.equityRatio * sched.allowedRoe + (1 - sched.equityRatio) * sched.costOfDebt;
        const altWacc = sched.debtRatio !== undefined ? (1 - sched.debtRatio) * sched.allowedRoe + sched.debtRatio * sched.costOfDebt : undefined;
        if (Math.abs(c.actualValue - trueWacc) <= 0.0015 || (altWacc !== undefined && Math.abs(c.actualValue - altWacc) <= 0.0015)) {
          return true;
        }
      }
      const waccErr = failedUtilWacc.get(key);
      const rbUsed = sched?.avgRateBase ?? sched?.endRateBase;
      if (waccErr && c.accountKey === "UTIL_ALLOWED_RETURN_PROOF" && rbUsed !== undefined) {
        if (Math.abs(c.actualValue - (rbUsed * waccErr.expected) / annF) <= tightTol) return true;
      }
      // RT58-14: waccErr -> UTIL_REV_REQ_PROOF when ALLOWED_RETURN row is omitted
      if (waccErr && c.accountKey === "UTIL_REV_REQ_PROOF" && rbUsed !== undefined && sched?.omExpense !== undefined && sched?.regDepreciation !== undefined) {
        const taxV = sched.taxExpense ?? 0;
        const expRetFromTrueWacc = (rbUsed * waccErr.expected) / annF;
        if (Math.abs(c.actualValue - (sched.omExpense + sched.regDepreciation + expRetFromTrueWacc + taxV)) <= tightTol) return true;
      }
      const retErr = failedUtilRet.get(key);
      if (retErr && c.accountKey === "UTIL_REV_REQ_PROOF" && sched?.omExpense !== undefined && sched?.regDepreciation !== undefined) {
        const taxV = sched.taxExpense ?? 0;
        if (Math.abs(c.actualValue - (sched.omExpense + sched.regDepreciation + retErr.expected + taxV)) <= tightTol) return true;
      }
      return false;
    };

    const distinctUtilFails = utilityAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingUtilDerived(c));
    const utilScore = Math.max(0, Math.round(100 - distinctUtilFails.length * 24 - utilityAudit.warningCount * 8));
    pillars.push({
      id: "UTILITY_RATE_BASE",
      name: "FERC / ASC 980 Utilities & Power",
      status: utilityAudit.overallStatus,
      score: utilScore,
      weight: 1,
      passCount: utilityAudit.passCount,
      warningCount: utilityAudit.warningCount,
      failCount: utilityAudit.failCount,
      headline: `${utilityAudit.metrics.standardLabel} (${utilityAudit.metrics.periodCount} periods${utilityAudit.metrics.latestAllowedRoe !== undefined ? ` · ROE ${(utilityAudit.metrics.latestAllowedRoe * 100).toFixed(2)}%` : utilityAudit.metrics.latestCapacityFactor !== undefined ? ` · CF ${(utilityAudit.metrics.latestCapacityFactor * 100).toFixed(1)}%` : ""}): ${utilityAudit.passCount} Pass · ${utilityAudit.warningCount} Warn · ${utilityAudit.failCount} Fail`,
    });
    for (const c of utilityAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingUtilDerived(c);
        pushFlag(
          "UTILITY_RATE_BASE",
          "FERC / ASC 980 Utilities & Power",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("UTILITY_RATE_BASE", "FERC / ASC 980 Utilities & Power", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "UTILITY_RATE_BASE",
      name: "FERC / ASC 980 Utilities & Power",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No FERC / ASC 980 regulated utility rate base, allowed ROE/WACC, revenue requirement, capacity factor, heat rate or FFO/Debt schedule detected.",
    });
  }

  // ── Pillar 40: Institutional Pharma, Biotech & MedTech R&D Pipeline, rNPV & GTN Economics (Weight 2) ──
  const pharmaAudit = runPharmaPipelineAudit(input, { materiality: safeMateriality });
  for (const w of pharmaAudit.warnings) addWarning(w);
  if (pharmaAudit.overallStatus !== "INCOMPLETE") {
    // RT59-12: Key schedules by sheet::period::colIdx to handle duplicate period headers + add all 1-hop & 2-hop cascades!
    const failedGtnTotal = new Map<string, { expected: number; actual: number }>();
    const failedGtnBridge = new Map<string, { expected: number; actual: number }>();
    const failedRoyalty = new Map<string, { expected: number; actual: number }>();
    const failedCumPos = new Map<string, { expected: number; actual: number }>();
    const failedLiqSum = new Map<string, { expected: number; actual: number }>();
    const pharmaSchedByKey = new Map<string, (typeof pharmaAudit.schedule)[number]>();
    for (const s of pharmaAudit.schedule) {
      pharmaSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    }
    for (const c of pharmaAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      if (c.accountKey === "PHARMA_GTN_TOTAL_PROOF") failedGtnTotal.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "PHARMA_GTN_BRIDGE_PROOF") failedGtnBridge.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "PHARMA_ROYALTY_PROOF") failedRoyalty.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "PHARMA_CUMULATIVE_POS_PROOF") failedCumPos.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "PHARMA_LIQUIDITY_SUM_PROOF") failedLiqSum.set(k, { expected: c.expected, actual: c.actual });
    }
    const isCascadingPharmaDerived = (c: (typeof pharmaAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      const sched = pharmaSchedByKey.get(k);
      const moneyTightTol = Math.max(
        sched?.moneyTol ?? 0,
        safeMateriality ?? 0,
        1e-3,
        0.005 * Math.max(1, Math.abs(c.actual)),
      );
      const pctTightTol = 0.0025;

      const gtnErr = failedGtnTotal.get(k);
      const bridgeErr = failedGtnBridge.get(k);
      const royErr = failedRoyalty.get(k);

      if (gtnErr && sched?.grossProductSales !== undefined) {
        if (c.accountKey === "PHARMA_GTN_BRIDGE_PROOF") {
          if (Math.abs(c.actual - (sched.grossProductSales - gtnErr.expected)) <= moneyTightTol) return true;
        }
        if (c.accountKey === "PHARMA_GTN_RATE_PROOF" && sched.grossProductSales > 0) {
          if (Math.abs(c.actual - gtnErr.expected / sched.grossProductSales) <= pctTightTol) return true;
        }
      }
      // RT59-12: GTN_BRIDGE (Net Product Sales typo) -> TOTAL_REV / GROSS_MARGIN / RD_INTENSITY / PATENT_CLIFF
      const trueNetSales =
        bridgeErr?.expected ??
        (gtnErr && sched?.grossProductSales !== undefined ? sched.grossProductSales - gtnErr.expected : undefined);
      if (trueNetSales !== undefined) {
        if (c.accountKey === "PHARMA_TOTAL_REV_PROOF") {
          const expTot = trueNetSales + (sched?.collaborationRevenue ?? 0) + (sched?.royaltyRevenue ?? 0);
          if (Math.abs(c.actual - expTot) <= moneyTightTol) return true;
        }
        if (c.accountKey === "PHARMA_GROSS_MARGIN_PROOF" && sched?.cogs !== undefined && trueNetSales > 0) {
          const expGm = (trueNetSales - sched.cogs) / trueNetSales;
          if (Math.abs(c.actual - expGm) <= pctTightTol) return true;
        }
        if (c.accountKey === "PHARMA_RD_INTENSITY_PROOF" && sched?.totalRevenue === undefined && sched?.rdExpense !== undefined && trueNetSales > 0) {
          const expRd = sched.rdExpense / trueNetSales;
          if (Math.abs(c.actual - expRd) <= pctTightTol) return true;
        }
        if (c.accountKey === "PHARMA_PATENT_CLIFF_PROOF" && sched?.loeRevenue !== undefined && trueNetSales > 0) {
          const expCliff = sched.loeRevenue / trueNetSales;
          if (Math.abs(c.actual - expCliff) <= pctTightTol) return true;
        }
      }
      // RT59-12: ROYALTY_PROOF (Royalty Revenue typo) -> TOTAL_REV_PROOF
      if (royErr && c.accountKey === "PHARMA_TOTAL_REV_PROOF" && sched?.netProductSales !== undefined) {
        const expTot = sched.netProductSales + (sched.collaborationRevenue ?? 0) + royErr.expected;
        if (Math.abs(c.actual - expTot) <= moneyTightTol) return true;
      }
      const posErr = failedCumPos.get(k);
      if (posErr) {
        if (c.accountKey === "PHARMA_RISK_ADJ_PEAK_PROOF" && sched?.unadjustedPeakSales !== undefined) {
          if (Math.abs(c.actual - sched.unadjustedPeakSales * posErr.expected) <= moneyTightTol) return true;
        }
        if (c.accountKey === "PHARMA_RNPV_PROOF" && sched?.unriskedNpv !== undefined) {
          const rdC = sched.riskAdjustedRdCost ?? 0;
          if (Math.abs(c.actual - (sched.unriskedNpv * posErr.expected - rdC)) <= moneyTightTol) return true;
        }
      }
      const liqErr = failedLiqSum.get(k);
      if (liqErr && c.accountKey === "PHARMA_CASH_RUNWAY_PROOF" && sched?.operatingCashBurn && sched.operatingCashBurn > 0) {
        const annBurn = sched.operatingCashBurn * sched.burnAnnualizationFactor;
        const expYrs = liqErr.expected / annBurn;
        const expInUnit = c.unit === "MONTHS" ? expYrs * 12 : c.unit === "QUARTERS" ? expYrs * 4 : expYrs;
        const runTol =
          c.unit === "MONTHS"
            ? Math.max(0.25, 0.01 * expInUnit)
            : c.unit === "QUARTERS"
              ? Math.max(0.1, 0.01 * expInUnit)
              : Math.max(0.05, 0.01 * expInUnit);
        if (Math.abs(c.actual - expInUnit) <= runTol) return true;
      }
      return false;
    };

    const distinctPharmaFails = pharmaAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingPharmaDerived(c));
    const pharmaScore = Math.max(0, Math.round(100 - distinctPharmaFails.length * 24 - pharmaAudit.warningCount * 8));
    pillars.push({
      id: "PHARMA_PIPELINE_ECON",
      name: "Pharma / Biotech Pipeline & GTN",
      status: pharmaAudit.overallStatus,
      score: pharmaScore,
      weight: 1,
      passCount: pharmaAudit.passCount,
      warningCount: pharmaAudit.warningCount,
      failCount: pharmaAudit.failCount,
      headline: `${pharmaAudit.metrics.standardLabel} (${pharmaAudit.metrics.periodCount} periods${pharmaAudit.metrics.latestGtnDiscountRatePct !== undefined ? ` · GTN ${(pharmaAudit.metrics.latestGtnDiscountRatePct * 100).toFixed(1)}%` : pharmaAudit.metrics.latestCumulativePosPct !== undefined ? ` · PoS ${(pharmaAudit.metrics.latestCumulativePosPct * 100).toFixed(1)}%` : ""}): ${pharmaAudit.passCount} Pass · ${pharmaAudit.warningCount} Warn · ${pharmaAudit.failCount} Fail`,
    });
    for (const c of pharmaAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingPharmaDerived(c);
        pushFlag(
          "PHARMA_PIPELINE_ECON",
          "Pharma / Biotech Pipeline & GTN",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("PHARMA_PIPELINE_ECON", "Pharma / Biotech Pipeline & GTN", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PHARMA_PIPELINE_ECON",
      name: "Pharma / Biotech Pipeline & GTN",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Pharma / Biotech Gross-to-Net (GTN) revenue bridge, clinical PoS/rNPV, royalty, patent cliff or cash runway schedule detected.",
    });
  }

  // ── Pillar 41: Institutional Semiconductor, Foundry & AI Data Center Infrastructure Economics (Weight 1 — rebalanced in v8.2.0 for 40×2% + 20×1% = 100%) ──
  const semiAudit = runSemiconductorAiInfraAudit(input, { materiality: safeMateriality });
  for (const w of semiAudit.warnings) addWarning(w);
  if (semiAudit.overallStatus !== "INCOMPLETE") {
    // RT60-08: Complete 4-family cascade dedup (WaferRev, NetCapEx, Book-to-Bill, GPU IT Power -> PUE/RackDensity/RevPerMW/RevPerKwMo)!
    const failedWaferRev = new Map<string, { expected: number; actual: number }>();
    const failedNetCapex = new Map<string, { expected: number; actual: number }>();
    const failedBtb = new Map<string, { expected: number; actual: number }>();
    const failedGpuPower = new Map<string, { expected: number; actual: number }>();
    const semiSchedByKey = new Map<string, (typeof semiAudit.schedule)[number]>();
    for (const s of semiAudit.schedule) semiSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    for (const c of semiAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      if (c.accountKey === "SEMI_WAFER_REV_PROOF") failedWaferRev.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "SEMI_NET_CAPEX_PROOF") failedNetCapex.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "SEMI_BOOK_TO_BILL_PROOF") failedBtb.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "AI_GPU_CLUSTER_POWER_PROOF") failedGpuPower.set(k, { expected: c.expected, actual: c.actual });
    }
    const isCascadingSemiDerived = (c: (typeof semiAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      const sched = semiSchedByKey.get(k);
      const moneyTightTol =
        safeMateriality !== undefined
          ? Math.max(safeMateriality, 1e-3, 1e-6 * Math.max(1, Math.abs(c.actual)))
          : Math.max(sched?.moneyTol ?? 0, 1e-3, 0.005 * Math.max(1, Math.abs(c.actual)));
      const pctTightTol = Math.max(0.0025, 0.005 * Math.abs(c.actual));

      // 1. Wafer Revenue typo -> Gross Margin, CapEx Intensity, Book-to-Bill, Backlog Coverage (when Total Rev absent or equals Wafer Rev)
      const wErr = failedWaferRev.get(k);
      if (wErr && wErr.expected > 0) {
        const revMatchesWafer =
          sched?.totalRevenue === undefined || Math.abs(sched.totalRevenue - wErr.actual) <= moneyTightTol;
        if (revMatchesWafer) {
          if (c.accountKey === "SEMI_GROSS_MARGIN_PROOF" && sched?.cogs !== undefined) {
            if (Math.abs(c.actual - (wErr.expected - sched.cogs) / wErr.expected) <= pctTightTol) return true;
          }
          if (c.accountKey === "SEMI_CAPEX_INTENSITY_PROOF") {
            const capUsed = sched?.grossCapex ?? (sched?.netCapex !== undefined ? Math.abs(sched.netCapex) : undefined);
            if (capUsed !== undefined && Math.abs(c.actual - capUsed / wErr.expected) <= pctTightTol) return true;
          }
          if (c.accountKey === "SEMI_BOOK_TO_BILL_PROOF" && sched?.netBookings !== undefined && sched.billings === undefined) {
            const expB = sched.netBookings / wErr.expected;
            if (Math.abs(c.actual - expB) <= Math.max(0.015, 0.005 * expB)) return true;
          }
          if (c.accountKey === "SEMI_BACKLOG_COV_PROOF" && sched?.orderBacklog !== undefined) {
            const expYrs = sched.orderBacklog / (wErr.expected * sched.annualizationFactor);
            const expInU = c.unit === "QUARTERS" ? expYrs * 4 : expYrs;
            const bTol = c.unit === "QUARTERS" ? Math.max(0.1, 0.01 * expInU) : Math.max(0.05, 0.01 * expInU);
            if (Math.abs(c.actual - expInU) <= bTol) return true;
          }
        }
      }

      // 2. Net CapEx typo -> CapEx Intensity
      const ncErr = failedNetCapex.get(k);
      if (ncErr && c.accountKey === "SEMI_CAPEX_INTENSITY_PROOF" && sched?.totalRevenue && sched.totalRevenue > 0) {
        if (Math.abs(c.actual - Math.abs(ncErr.expected) / sched.totalRevenue) <= pctTightTol) return true;
      }

      // 3. Book-to-Bill (wrong Billings) -> Backlog Coverage when Total Revenue omitted or equals Billings
      const btbErr = failedBtb.get(k);
      if (
        btbErr &&
        c.accountKey === "SEMI_BACKLOG_COV_PROOF" &&
        sched?.orderBacklog !== undefined &&
        sched?.netBookings !== undefined &&
        btbErr.actual > 0
      ) {
        const impliedTrueBillings = sched.netBookings / btbErr.actual;
        const revIsBillings =
          sched.totalRevenue === undefined ||
          (sched.billings !== undefined && Math.abs(sched.totalRevenue - sched.billings) <= moneyTightTol);
        if (revIsBillings && impliedTrueBillings > 0) {
          const expYrs = sched.orderBacklog / (impliedTrueBillings * sched.annualizationFactor);
          const expInU = c.unit === "QUARTERS" ? expYrs * 4 : expYrs;
          const bTol = c.unit === "QUARTERS" ? Math.max(0.1, 0.01 * expInU) : Math.max(0.05, 0.01 * expInU);
          if (Math.abs(c.actual - expInU) <= bTol) return true;
        }
      }

      // 4. GPU Cluster IT Power typo (linked to Critical IT Load MW) -> PUE, Rack Density, Rev/MW-yr, Rev/kW-mo
      const gpuErr = failedGpuPower.get(k);
      if (
        gpuErr &&
        gpuErr.expected > 0 &&
        sched?.criticalItLoadMw !== undefined &&
        Math.abs(sched.criticalItLoadMw - gpuErr.actual) <= Math.max(0.05, 0.01 * gpuErr.actual)
      ) {
        if (c.accountKey === "AI_DC_PUE_PROOF" && sched.totalFacilityPowerMw !== undefined) {
          const expP = sched.totalFacilityPowerMw / gpuErr.expected;
          if (Math.abs(c.actual - expP) <= Math.max(0.015, 0.005 * expP)) return true;
        }
        if (c.accountKey === "AI_DC_RACK_DENSITY_PROOF" && sched.deployedRacks && sched.deployedRacks > 0) {
          const expD = (gpuErr.expected * 1000) / sched.deployedRacks;
          if (Math.abs(c.actual - expD) <= Math.max(0.25, 0.01 * expD)) return true;
        }
        const effRev = sched.dcRevenue ?? sched.totalRevenue;
        if (effRev !== undefined && sched.leasedPowerMw === undefined) {
          const annRev = effRev * sched.annualizationFactor;
          if (c.accountKey === "AI_DC_REV_PER_MW_PROOF") {
            const expRm = annRev / gpuErr.expected;
            if (Math.abs(c.actual - expRm) <= Math.max(0.015, 0.01 * expRm)) return true;
          }
          if (c.accountKey === "AI_DC_REV_PER_KW_MO_PROOF") {
            const expKw = annRev / (gpuErr.expected * 1000 * 12);
            if (Math.abs(c.actual - expKw) <= Math.max(0.5, 0.01 * expKw)) return true;
          }
        }
      }
      return false;
    };

    const distinctSemiFails = semiAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingSemiDerived(c));
    const semiScore = Math.max(0, Math.round(100 - distinctSemiFails.length * 24 - semiAudit.warningCount * 8));
    const semiTagParts: string[] = [];
    if (semiAudit.metrics.latestFabUtilizationPct !== undefined) {
      semiTagParts.push(`Fab Util ${(semiAudit.metrics.latestFabUtilizationPct * 100).toFixed(1)}%`);
    }
    if (semiAudit.metrics.latestPue !== undefined) {
      semiTagParts.push(`PUE ${semiAudit.metrics.latestPue.toFixed(2)}`);
    }
    pillars.push({
      id: "SEMICONDUCTOR_AI_INFRA",
      name: "Semiconductor, Foundry & AI Infra",
      status: semiAudit.overallStatus,
      score: semiScore,
      weight: 1,
      passCount: semiAudit.passCount,
      warningCount: semiAudit.warningCount,
      failCount: semiAudit.failCount,
      headline: `${semiAudit.metrics.standardLabel} (${semiAudit.metrics.periodCount} periods${semiTagParts.length > 0 ? ` · ${semiTagParts.join(" · ")}` : ""}): ${semiAudit.passCount} Pass · ${semiAudit.warningCount} Warn · ${semiAudit.failCount} Fail`,
    });
    for (const c of semiAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSemiDerived(c);
        pushFlag(
          "SEMICONDUCTOR_AI_INFRA",
          "Semiconductor, Foundry & AI Infra",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SEMICONDUCTOR_AI_INFRA", "Semiconductor, Foundry & AI Infra", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SEMICONDUCTOR_AI_INFRA",
      name: "Semiconductor, Foundry & AI Infra",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Semiconductor / Foundry wafer, Book-to-Bill, CHIPS CapEx, DIO, or AI Data Center PUE/MW/GPU cluster schedule detected.",
    });
  }

  // ── Pillar 42: Institutional Automotive, EV & Mobility OEM Economics (Weight 1 — rebalanced in v8.1.0 for 41×2% + 18×1% = 100%) ──
  const autoAudit = runAutoEvOemAudit(input, { materiality: safeMateriality });
  for (const w of autoAudit.warnings) addWarning(w);
  if (autoAudit.overallStatus !== "INCOMPLETE") {
    const failedInvRoll = new Map<string, { expected: number; actual: number }>();
    const failedVehRev = new Map<string, { expected: number; actual: number }>();
    const failedTotRev = new Map<string, { expected: number; actual: number }>();
    const autoSchedByKey = new Map<string, (typeof autoAudit.schedule)[number]>();
    for (const s of autoAudit.schedule) autoSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    for (const c of autoAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      if (c.accountKey === "AUTO_INV_ROLL_PROOF") failedInvRoll.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "AUTO_VEHICLE_REV_PROOF") failedVehRev.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "AUTO_TOTAL_REV_PROOF") failedTotRev.set(k, { expected: c.expected, actual: c.actual });
    }
    const isCascadingAutoDerived = (c: (typeof autoAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      const sched = autoSchedByKey.get(k);
      const moneyTightTol =
        safeMateriality !== undefined
          ? Math.max(safeMateriality, 1e-3, 1e-6 * Math.max(1, Math.abs(c.actual)))
          : Math.max(sched?.moneyTol ?? 0, 1e-3, 0.005 * Math.max(1, Math.abs(c.actual)));
      const pctTightTol = Math.max(0.0025, 0.005 * Math.abs(c.actual));

      const invErr = failedInvRoll.get(k);
      if (invErr && c.accountKey === "AUTO_DAYS_SUPPLY_PROOF" && sched?.vehiclesDelivered && sched.vehiclesDelivered > 0) {
        const expDays = (invErr.expected / (sched.vehiclesDelivered * sched.annualizationFactor)) * sched.calendarDays;
        if (Math.abs(c.actual - expDays) <= Math.max(1.0, 0.015 * expDays)) return true;
      }
      if (c.accountKey === "AUTO_INV_CARRY_PROOF" && c.priorPeriod) {
        for (const [fk, fv] of failedInvRoll.entries()) {
          if (fk.startsWith(`${c.sheet}::${c.priorPeriod}::`)) {
            if (Math.abs(c.actual - fv.expected) <= Math.max(1, 0.005 * Math.abs(fv.expected))) return true;
          }
        }
      }
      const vrErr = failedVehRev.get(k);
      if (vrErr && c.accountKey === "AUTO_TOTAL_REV_PROOF") {
        const expTot = vrErr.expected + (sched?.zevCreditsRev ?? 0) + (sched?.autoLeasingRev ?? 0);
        if (Math.abs(c.actual - expTot) <= moneyTightTol) return true;
      }
      const trErr = failedTotRev.get(k);
      const revCandidates: number[] = [];
      if (trErr) revCandidates.push(trErr.expected);
      if (vrErr) revCandidates.push(vrErr.expected + (sched?.zevCreditsRev ?? 0) + (sched?.autoLeasingRev ?? 0));
      if (revCandidates.length > 0 && sched?.autoCogs !== undefined) {
        if (c.accountKey === "AUTO_GM_TOTAL_PROOF") {
          for (const trueTotRev of revCandidates) {
            if (trueTotRev > 0 && Math.abs(c.actual - (trueTotRev - sched.autoCogs) / trueTotRev) <= pctTightTol) {
              return true;
            }
          }
        }
        if (c.accountKey === "AUTO_GM_EX_CREDITS_PROOF" && sched.zevCreditsRev !== undefined) {
          for (const trueTotRev of revCandidates) {
            const trueEx = trueTotRev - sched.zevCreditsRev;
            if (trueEx > 0 && Math.abs(c.actual - (trueEx - sched.autoCogs) / trueEx) <= pctTightTol) {
              return true;
            }
          }
        }
      }
      return false;
    };

    const distinctAutoFails = autoAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingAutoDerived(c));
    const autoScore = Math.max(0, Math.round(100 - distinctAutoFails.length * 24 - autoAudit.warningCount * 8));
    const autoTags: string[] = [];
    if (autoAudit.metrics.latestAutoGrossMarginExCreditsPct !== undefined) {
      autoTags.push(`GM ex-ZEV ${(autoAudit.metrics.latestAutoGrossMarginExCreditsPct * 100).toFixed(1)}%`);
    }
    if (autoAudit.metrics.latestDaysSupply !== undefined) {
      autoTags.push(`Days Supply ${autoAudit.metrics.latestDaysSupply.toFixed(1)}d`);
    }
    pillars.push({
      id: "AUTO_EV_OEM_ECON",
      name: "Automotive, EV & Mobility OEM",
      status: autoAudit.overallStatus,
      score: autoScore,
      weight: 1,
      passCount: autoAudit.passCount,
      warningCount: autoAudit.warningCount,
      failCount: autoAudit.failCount,
      headline: `${autoAudit.metrics.standardLabel} (${autoAudit.metrics.periodCount} periods${autoTags.length > 0 ? ` · ${autoTags.join(" · ")}` : ""}): ${autoAudit.passCount} Pass · ${autoAudit.warningCount} Warn · ${autoAudit.failCount} Fail`,
    });
    for (const c of autoAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingAutoDerived(c);
        pushFlag(
          "AUTO_EV_OEM_ECON",
          "Automotive, EV & Mobility OEM",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("AUTO_EV_OEM_ECON", "Automotive, EV & Mobility OEM", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AUTO_EV_OEM_ECON",
      name: "Automotive, EV & Mobility OEM",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Automotive / EV OEM vehicle deliveries, ASP, ZEV credit gross margin, battery pack $/kWh, days supply or warranty schedule detected.",
    });
  }

  // ── Pillar 43: Institutional Defense, Aerospace & Government Contracting Economics (Weight 1 — rebalanced in v8.0.0; 41×2% + 18×1% = 100%) ──
  const defenseAudit = runDefenseAeroAudit(input, { materiality: safeMateriality });
  for (const w of defenseAudit.warnings) addWarning(w);
  if (defenseAudit.overallStatus !== "INCOMPLETE") {
    const failedBkBridge = new Map<string, { expected: number; actual: number }>();
    const failedBkRoll = new Map<string, { expected: number; actual: number }>();
    const passedBkRoll = new Set<string>();
    const failedPctComp = new Map<string, { expected: number; actual: number }>();
    const failedFcfBridge = new Map<string, { expected: number; actual: number }>();
    const defSchedByKey = new Map<string, (typeof defenseAudit.schedule)[number]>();
    for (const s of defenseAudit.schedule) defSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    for (const c of defenseAudit.checks) {
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      if (c.status === "PASS" && c.accountKey === "DEF_BACKLOG_ROLL_PROOF") {
        passedBkRoll.add(k);
        continue;
      }
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      if (c.accountKey === "DEF_BACKLOG_BRIDGE_PROOF") failedBkBridge.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "DEF_BACKLOG_ROLL_PROOF") failedBkRoll.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "DEF_EAC_PCT_COMPLETE_PROOF") failedPctComp.set(k, { expected: c.expected, actual: c.actual });
      if (c.accountKey === "DEF_FCF_BRIDGE_PROOF") failedFcfBridge.set(k, { expected: c.expected, actual: c.actual });
    }
    const isCascadingDefDerived = (c: (typeof defenseAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      const sched = defSchedByKey.get(k);
      const moneyTightTol =
        safeMateriality !== undefined
          ? Math.max(safeMateriality, 1e-3, 1e-6 * Math.max(1, Math.abs(c.actual)))
          : Math.max(sched?.moneyTol ?? 0, 1e-3, 0.005 * Math.max(1, Math.abs(c.actual)));
      const pctTightTol = safeMateriality === 0 ? 1e-6 : Math.max(0.0025, 0.005 * Math.abs(c.actual));

      const bkBridgeErr = failedBkBridge.get(k);
      const bkRollErr = failedBkRoll.get(k);
      const trueBkCandidates: number[] = [];
      if (bkBridgeErr && !passedBkRoll.has(k)) trueBkCandidates.push(bkBridgeErr.expected);
      if (bkRollErr) trueBkCandidates.push(bkRollErr.expected);

      if (bkBridgeErr && c.accountKey === "DEF_BACKLOG_ROLL_PROOF" && typeof c.expected === "number") {
        if (Math.abs(bkBridgeErr.expected - c.expected) <= moneyTightTol) return true;
      }
      if (trueBkCandidates.length > 0 && c.accountKey === "DEF_BACKLOG_COV_PROOF" && sched?.revenue && sched.revenue > 0) {
        for (const tb of trueBkCandidates) {
          const expCov = tb / (sched.revenue * sched.annualizationFactor);
          const covTol = safeMateriality === 0 ? 1e-6 : Math.max(0.05, 0.015 * Math.abs(expCov));
          if (Math.abs(c.actual - expCov) <= covTol) return true;
        }
      }
      if (trueBkCandidates.length > 0 && c.accountKey === "DEF_FUNDED_RATIO_PROOF" && sched?.fundedBacklog !== undefined) {
        for (const tb of trueBkCandidates) {
          if (tb > 0 && Math.abs(c.actual - sched.fundedBacklog / tb) <= pctTightTol) return true;
        }
      }
      if (c.accountKey === "DEF_BACKLOG_CARRY_PROOF" && c.priorPeriod) {
        for (const [fk, fv] of [...failedBkBridge.entries(), ...failedBkRoll.entries()]) {
          if (fk.startsWith(`${c.sheet}::${c.priorPeriod}::`)) {
            if (Math.abs(c.actual - fv.expected) <= moneyTightTol) return true;
          }
        }
      }
      const pcErr = failedPctComp.get(k);
      if (pcErr && c.accountKey === "DEF_EAC_CUM_REV_PROOF" && sched?.contractValue !== undefined) {
        if (Math.abs(c.actual - sched.contractValue * pcErr.expected) <= moneyTightTol) return true;
      }
      const fcfErr = failedFcfBridge.get(k);
      if (fcfErr && c.accountKey === "DEF_FCF_CONV_PROOF" && sched?.netIncome && sched.netIncome > 0) {
        if (Math.abs(c.actual - fcfErr.expected / sched.netIncome) <= pctTightTol) return true;
      }
      return false;
    };

    const distinctDefFails = defenseAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingDefDerived(c));
    const defScore = Math.max(0, Math.round(100 - distinctDefFails.length * 24 - defenseAudit.warningCount * 8));
    const defTags: string[] = [];
    if (defenseAudit.metrics.latestBookToBill !== undefined) {
      defTags.push(`BtB ${defenseAudit.metrics.latestBookToBill.toFixed(2)}x`);
    }
    if (defenseAudit.metrics.latestFundedSharePct !== undefined) {
      defTags.push(`Funded ${(defenseAudit.metrics.latestFundedSharePct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "DEFENSE_AERO_CONTRACTS",
      name: "Defense, Aerospace & Gov Contracting",
      status: defenseAudit.overallStatus,
      score: defScore,
      weight: 1,
      passCount: defenseAudit.passCount,
      warningCount: defenseAudit.warningCount,
      failCount: defenseAudit.failCount,
      headline: `${defenseAudit.metrics.standardLabel} (${defenseAudit.metrics.periodCount} periods${defTags.length > 0 ? ` · ${defTags.join(" · ")}` : ""}): ${defenseAudit.passCount} Pass · ${defenseAudit.warningCount} Warn · ${defenseAudit.failCount} Fail`,
    });
    for (const c of defenseAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingDefDerived(c);
        pushFlag(
          "DEFENSE_AERO_CONTRACTS",
          "Defense, Aerospace & Gov Contracting",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("DEFENSE_AERO_CONTRACTS", "Defense, Aerospace & Gov Contracting", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "DEFENSE_AERO_CONTRACTS",
      name: "Defense, Aerospace & Gov Contracting",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Defense / Aerospace funded backlog, book-to-bill, FFP/Cost-Plus mix, or ASC 606 Cost-to-Cost EAC schedule detected.",
    });
  }

  // ── Pillar 44: Institutional Maritime Shipping, Freight Logistics & Rail Economics (Weight 1) ──
  const logisticsAudit = runShippingLogisticsAudit(input, { materiality: safeMateriality });
  for (const w of logisticsAudit.warnings) addWarning(w);
  if (logisticsAudit.overallStatus !== "INCOMPLETE") {
    const failedAvailDays = new Map<string, { expected: number; actual: number }>();
    const failedRevProofs = new Map<string, Array<{ expected: number; actual: number; revRefs: Set<string> }>>();
    const failedOpRatio = new Map<string, { expected: number; actual: number }>();
    const logSchedByKey = new Map<string, (typeof logisticsAudit.schedule)[number]>();
    for (const s of logisticsAudit.schedule) logSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    for (const c of logisticsAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      if (c.accountKey === "LOG_AVAIL_DAYS_PROOF") failedAvailDays.set(k, { expected: c.expected, actual: c.actual });
      if (
        c.accountKey === "LOG_TEU_FREIGHT_REV_PROOF" ||
        c.accountKey === "LOG_RAIL_RTM_REV_PROOF" ||
        c.accountKey === "LOG_LTL_SHIPMENT_REV_PROOF" ||
        c.accountKey === "LOG_LTL_CWT_REV_PROOF" ||
        c.accountKey === "LOG_PARCEL_ADV_REV_PROOF"
      ) {
        const list = failedRevProofs.get(k) ?? [];
        const revRef = c.refs[c.refs.length - 1];
        list.push({
          expected: c.expected,
          actual: c.actual,
          revRefs: new Set(revRef ? [`${revRef.sheet}!${revRef.address}`] : c.refs.map((r) => `${r.sheet}!${r.address}`)),
        });
        failedRevProofs.set(k, list);
      }
      if (c.accountKey === "LOG_OPERATING_RATIO_PROOF") failedOpRatio.set(k, { expected: c.expected, actual: c.actual });
    }
    const isCascadingLogDerived = (c: (typeof logisticsAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx ?? 0}`;
      const sched = logSchedByKey.get(k);
      // RT63-13: Tighter cascade check tolerance (1e-6 under materiality=0, 5e-4 default) + exact cell-ref matching!
      const pctTightTol = safeMateriality === 0 ? 1e-6 : 5e-4;
      const checkRefKeys = new Set(c.refs.map((r) => `${r.sheet}!${r.address}`));

      const availErr = failedAvailDays.get(k);
      if (availErr && c.accountKey === "LOG_FLEET_UTIL_PROOF" && sched?.operatingDays !== undefined && availErr.expected > 0) {
        if (Math.abs(c.actual - sched.operatingDays / availErr.expected) <= pctTightTol) return true;
      }
      const revErrList = failedRevProofs.get(k) ?? [];
      for (const revErr of revErrList) {
        if (revErr.expected <= 0) continue;
        const sharesRevRef = [...revErr.revRefs].some((rk) => checkRefKeys.has(rk));
        if (!sharesRevRef) continue;
        if (c.accountKey === "LOG_OPERATING_RATIO_PROOF" && sched?.operatingExp !== undefined) {
          if (Math.abs(c.actual - sched.operatingExp / revErr.expected) <= pctTightTol) return true;
        }
        if (c.accountKey === "LOG_EBITDA_MARGIN_PROOF" && sched?.ebitda !== undefined) {
          if (Math.abs(c.actual - sched.ebitda / revErr.expected) <= pctTightTol) return true;
        }
        if (c.accountKey === "LOG_BUNKER_SHARE_PROOF" && sched?.bunkerExp !== undefined) {
          if (Math.abs(c.actual - sched.bunkerExp / revErr.expected) <= pctTightTol) return true;
        }
      }
      const orErr = failedOpRatio.get(k);
      // RT63-12: Compare against reported OR (`1 - orErr.actual`) as well as computed (`1 - orErr.expected`)!
      if (orErr && c.accountKey === "LOG_OP_MARGIN_OR_PROOF") {
        if (
          Math.abs(c.actual - (1.0 - orErr.actual)) <= pctTightTol ||
          Math.abs(c.actual - (1.0 - orErr.expected)) <= pctTightTol
        ) {
          return true;
        }
      }
      return false;
    };

    const distinctLogFails = logisticsAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingLogDerived(c));
    const logScore = Math.max(0, Math.round(100 - distinctLogFails.length * 24 - logisticsAudit.warningCount * 8));
    const logTags: string[] = [];
    if (logisticsAudit.metrics.latestOperatingRatioPct !== undefined) {
      logTags.push(`OR ${(logisticsAudit.metrics.latestOperatingRatioPct * 100).toFixed(1)}%`);
    }
    if (logisticsAudit.metrics.latestTceRatePerDay !== undefined) {
      // RT63-14: Use source currency instead of hardcoded `$`!
      logTags.push(
        `TCE ${formatLogisticsMoney(logisticsAudit.metrics.latestTceRatePerDay, logisticsAudit.metrics.latestTceRateCurrency ?? logisticsAudit.currency)}/d`,
      );
    }
    pillars.push({
      id: "SHIPPING_LOGISTICS",
      name: "Maritime Shipping, Rail & Freight Logistics",
      status: logisticsAudit.overallStatus,
      score: logScore,
      weight: 1,
      passCount: logisticsAudit.passCount,
      warningCount: logisticsAudit.warningCount,
      failCount: logisticsAudit.failCount,
      headline: `${logisticsAudit.metrics.standardLabel} (${logisticsAudit.metrics.periodCount} periods${logTags.length > 0 ? ` · ${logTags.join(" · ")}` : ""}): ${logisticsAudit.passCount} Pass · ${logisticsAudit.warningCount} Warn · ${logisticsAudit.failCount} Fail`,
    });
    for (const c of logisticsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLogDerived(c);
        pushFlag(
          "SHIPPING_LOGISTICS",
          "Maritime Shipping, Rail & Freight Logistics",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SHIPPING_LOGISTICS", "Maritime Shipping, Rail & Freight Logistics", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SHIPPING_LOGISTICS",
      name: "Maritime Shipping, Rail & Freight Logistics",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Maritime Shipping TCE/TEU/Bunker, Class I Rail RTM, LTL CWT, or Freight Operating Ratio schedule detected.",
    });
  }

  // ── Pillar 45: Institutional Payments, FinTech, Card Networks & Merchant Acquiring Economics (Weight 1) ──
  const paymentsAudit = runPaymentsFintechAudit(input, { materiality: safeMateriality });
  for (const w of paymentsAudit.warnings) addWarning(w);
  if (paymentsAudit.overallStatus !== "INCOMPLETE") {
    const failedTpv = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedG2n = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedGp = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedMerchRoll = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedMerchRollByRef = new Map<string, { expected: number; actual: number }>();
    const paySchedByKey = new Map<string, (typeof paymentsAudit.schedule)[number]>();
    for (const s of paymentsAudit.schedule) {
      paySchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    }
    for (const c of paymentsAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx}`;
      const lastRef = c.refs[c.refs.length - 1]?.address;
      if (c.accountKey === "PAY_TPV_PROOF") failedTpv.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
      if (c.accountKey === "PAY_GROSS_TO_NET_PROOF") failedG2n.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
      if (c.accountKey === "PAY_GROSS_PROFIT_PROOF") failedGp.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
      if (c.accountKey === "PAY_MERCHANT_ROLLFORWARD_PROOF") {
        failedMerchRoll.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
        if (lastRef) failedMerchRollByRef.set(`${c.sheet}!${lastRef}`, { expected: c.expected, actual: c.actual });
      }
    }
    const isCascadingPayDerived = (c: (typeof paymentsAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const actualNum = c.actual;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx}`;
      const sched = paySchedByKey.get(k);
      // RT64-08: Respect safeMateriality === 0 strictly!
      const moneyTol =
        safeMateriality === 0
          ? 1e-4
          : Math.max(sched?.moneyTol ?? 0, safeMateriality ?? 0, 1e-3, 0.005 * Math.max(1, Math.abs(actualNum)));
      const tpmTol = safeMateriality === 0 ? 0.01 : Math.max(1, 0.005 * Math.abs(actualNum));
      const countTol = safeMateriality === 0 ? 0.5 : Math.max(1, 0.002 * Math.max(1, Math.abs(actualNum)));
      const bpsTightTol = safeMateriality === 0 ? 1e-5 : 0.0005;
      const pctTightTol = safeMateriality === 0 ? 1e-4 : 0.0025;
      const refAddrs = new Set(c.refs.map((r) => r.address));

      const tpvErr = failedTpv.get(k);
      if (tpvErr && tpvErr.expected > 0 && (!tpvErr.refAddr || refAddrs.has(tpvErr.refAddr))) {
        if (c.accountKey === "PAY_GROSS_TAKE_RATE_PROOF" && sched?.grossProcRev !== undefined) {
          if (Math.abs(actualNum - sched.grossProcRev / tpvErr.expected) <= bpsTightTol) return true;
        }
        if (c.accountKey === "PAY_NET_TAKE_RATE_PROOF") {
          const rev = sched?.netTakeRateUsedTotalRev ? sched.totalNetRev : (sched?.netProcRev ?? sched?.totalNetRev);
          if (rev !== undefined && Math.abs(actualNum - rev / tpvErr.expected) <= bpsTightTol) return true;
        }
        if (c.accountKey === "PAY_LOSS_RATE_PROOF" && sched?.fraudChargebackLoss !== undefined) {
          if (Math.abs(actualNum - Math.abs(sched.fraudChargebackLoss) / tpvErr.expected) <= bpsTightTol) return true;
        }
        if (c.accountKey === "PAY_CROSS_BORDER_SHARE_PROOF" && sched?.crossBorderVol !== undefined) {
          if (Math.abs(actualNum - sched.crossBorderVol / tpvErr.expected) <= pctTightTol) return true;
        }
        // RT64-07: Check Ending, Average (beg+end)/2, and Beginning merchant bases for TPV/Merchant!
        if (c.accountKey === "PAY_TPV_PER_MERCHANT_PROOF") {
          const bases: number[] = [];
          if (sched?.endMerchants && sched.endMerchants > 0) bases.push(sched.endMerchants);
          if (sched?.begMerchants && sched?.endMerchants && sched.begMerchants + sched.endMerchants > 0) {
            bases.push((sched.begMerchants + sched.endMerchants) / 2);
          }
          if (sched?.begMerchants && sched.begMerchants > 0) bases.push(sched.begMerchants);
          if (bases.some((b) => Math.abs(actualNum - tpvErr.expected / b) <= tpmTol)) return true;
        }
      }

      const g2nErr = failedG2n.get(k);
      if (g2nErr && (!g2nErr.refAddr || refAddrs.has(g2nErr.refAddr))) {
        if (c.accountKey === "PAY_NET_TAKE_RATE_PROOF" && !sched?.netTakeRateUsedTotalRev && sched?.tpv && sched.tpv > 0) {
          if (Math.abs(actualNum - g2nErr.expected / sched.tpv) <= bpsTightTol) return true;
        }
        if (c.accountKey === "PAY_GROSS_PROFIT_PROOF" && sched?.procDirectCost !== undefined) {
          if (Math.abs(actualNum - (g2nErr.expected - Math.abs(sched.procDirectCost))) <= moneyTol) return true;
        }
        if (c.accountKey === "PAY_GROSS_MARGIN_PROOF" && sched?.grossProfit !== undefined && g2nErr.expected > 0) {
          if (Math.abs(actualNum - sched.grossProfit / g2nErr.expected) <= pctTightTol) return true;
        }
      }

      // RT64-19: Check BOTH netProcRev and totalNetRev (matching grossMarginUsedTotalRev) for gpErr -> PAY_GROSS_MARGIN_PROOF!
      const gpErr = failedGp.get(k);
      if (gpErr && c.accountKey === "PAY_GROSS_MARGIN_PROOF" && (!gpErr.refAddr || refAddrs.has(gpErr.refAddr))) {
        const rev = sched?.grossMarginUsedTotalRev ? sched.totalNetRev : (sched?.netProcRev ?? sched?.totalNetRev);
        if (rev && rev > 0 && Math.abs(actualNum - gpErr.expected / rev) <= pctTightTol) return true;
      }

      // RT64-07: Cascade Merchant Rollforward -> Carryforward (next period), Avg/End TPV/Merchant & Avg/End Churn!
      if (c.accountKey === "PAY_MERCHANT_CARRYFORWARD_PROOF") {
        const prevRef = c.refs[0];
        if (prevRef) {
          const prevErr = failedMerchRollByRef.get(`${prevRef.sheet}!${prevRef.address}`);
          if (prevErr && Math.abs(actualNum - prevErr.expected) <= countTol) return true;
        }
      }

      const mErr = failedMerchRoll.get(k);
      if (mErr && mErr.expected > 0) {
        if (c.accountKey === "PAY_TPV_PER_MERCHANT_PROOF" && sched?.tpv !== undefined) {
          const bases: number[] = [mErr.expected];
          if (sched.begMerchants !== undefined && sched.begMerchants + mErr.expected > 0) {
            bases.push((sched.begMerchants + mErr.expected) / 2);
          }
          if (bases.some((b) => Math.abs(actualNum - sched.tpv! / b) <= tpmTol)) return true;
        }
        if (c.accountKey === "PAY_MERCHANT_CHURN_PROOF" && sched?.churnedMerchants !== undefined) {
          const absChurned = Math.abs(sched.churnedMerchants);
          const bases: number[] = [mErr.expected];
          if (sched.begMerchants !== undefined && sched.begMerchants + mErr.expected > 0) {
            bases.push((sched.begMerchants + mErr.expected) / 2);
          }
          if (bases.some((b) => Math.abs(actualNum - absChurned / b) <= pctTightTol)) return true;
        }
      }
      return false;
    };

    const distinctPayFails = paymentsAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingPayDerived(c));
    const payScore = Math.max(0, Math.round(100 - distinctPayFails.length * 24 - paymentsAudit.warningCount * 8));
    const payTags: string[] = [];
    if (paymentsAudit.metrics.latestTpv !== undefined) {
      payTags.push(`TPV ${formatPaymentsMoney(paymentsAudit.metrics.latestTpv, paymentsAudit.metrics.latestTpvCurrency ?? paymentsAudit.currency)}`);
    }
    if (paymentsAudit.metrics.latestNetTakeRatePct !== undefined) {
      payTags.push(`Net Take ${(paymentsAudit.metrics.latestNetTakeRatePct * 10000).toFixed(1)} bps`);
    }
    pillars.push({
      id: "PAYMENTS_FINTECH",
      name: "Payments, FinTech & Merchant Acquiring",
      status: paymentsAudit.overallStatus,
      score: payScore,
      weight: 1,
      passCount: paymentsAudit.passCount,
      warningCount: paymentsAudit.warningCount,
      failCount: paymentsAudit.failCount,
      headline: `${paymentsAudit.metrics.standardLabel} (${paymentsAudit.metrics.periodCount} periods${payTags.length > 0 ? ` · ${payTags.join(" · ")}` : ""}): ${paymentsAudit.passCount} Pass · ${paymentsAudit.warningCount} Warn · ${paymentsAudit.failCount} Fail`,
    });
    for (const c of paymentsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingPayDerived(c);
        pushFlag(
          "PAYMENTS_FINTECH",
          "Payments, FinTech & Merchant Acquiring",
          isDerived ? "HIGH" : "CRITICAL",
          "RED",
          c.label,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("PAYMENTS_FINTECH", "Payments, FinTech & Merchant Acquiring", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PAYMENTS_FINTECH",
      name: "Payments, FinTech & Merchant Acquiring",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Payments TPV/GPV, Gross-to-Net Interchange Waterfall, Take Rate (bps), Chargeback Loss or Active Merchant schedule detected.",
    });
  }

  // ── Pillar 46: Institutional Media, Streaming, Gaming & Digital Advertising Economics (Weight 1) ──
  const mediaAudit = runMediaAdtechAudit(input, { materiality: safeMateriality });
  for (const w of mediaAudit.warnings) addWarning(w);
  if (mediaAudit.overallStatus !== "INCOMPLETE") {
    const failedSubRoll = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedSubRollByRef = new Map<string, { expected: number; actual: number }>();
    const failedArmRev = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const failedCpmRev = new Map<string, { expected: number; actual: number; refAddr?: string }>();
    const medSchedByKey = new Map<string, (typeof mediaAudit.schedule)[number]>();
    for (const s of mediaAudit.schedule) {
      medSchedByKey.set(`${s.sheet}::${s.period}::${s.periodColIdx}`, s);
    }
    for (const c of mediaAudit.checks) {
      if (c.status !== "FAIL" || typeof c.expected !== "number" || typeof c.actual !== "number") continue;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx}`;
      const lastRef = c.refs[c.refs.length - 1]?.address;
      if (c.accountKey === "MEDIA_SUB_ROLLFORWARD_PROOF") {
        failedSubRoll.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
        if (lastRef) failedSubRollByRef.set(`${c.sheet}!${lastRef}`, { expected: c.expected, actual: c.actual });
      }
      if (c.accountKey === "MEDIA_ARM_REV_PROOF") failedArmRev.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
      if (c.accountKey === "MEDIA_CPM_REV_PROOF") failedCpmRev.set(k, { expected: c.expected, actual: c.actual, refAddr: lastRef });
    }
    const isCascadingMediaDerived = (c: (typeof mediaAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL" || typeof c.actual !== "number") return false;
      const actualNum = c.actual;
      const k = `${c.sheet}::${c.period}::${c.periodColIdx}`;
      const sched = medSchedByKey.get(k);
      const moneyTol =
        safeMateriality === 0
          ? 1e-4
          : Math.max(sched?.moneyTol ?? 0, safeMateriality ?? 0, 1e-3, 0.005 * Math.max(1, Math.abs(actualNum)));
      const countTol = safeMateriality === 0 ? 0.5 : Math.max(1, 0.002 * Math.max(1, Math.abs(actualNum)));
      const pctTightTol = safeMateriality === 0 ? 1e-4 : 0.0025;
      const refAddrs = new Set(c.refs.map((r) => r.address));

      if (c.accountKey === "MEDIA_SUB_CARRYFORWARD_PROOF") {
        const prevRef = c.refs[0];
        if (prevRef) {
          const prevErr = failedSubRollByRef.get(`${prevRef.sheet}!${prevRef.address}`);
          if (prevErr && Math.abs(actualNum - prevErr.expected) <= countTol) return true;
        }
      }

      const srErr = failedSubRoll.get(k);
      if (srErr && srErr.expected > 0) {
        if (c.accountKey === "MEDIA_NET_ADDS_PROOF" && sched?.begSubs !== undefined) {
          if (Math.abs(actualNum - (srErr.expected - sched.begSubs)) <= countTol) return true;
        }
        if (c.accountKey === "MEDIA_ARM_REV_PROOF" && sched?.monthlyArm !== undefined) {
          const bases: number[] = [srErr.expected];
          if (sched.begSubs !== undefined && sched.begSubs + srErr.expected > 0) {
            bases.push((sched.begSubs + srErr.expected) / 2);
          }
          if (bases.some((b) => Math.abs(actualNum - b * sched.monthlyArm! * sched.monthsInPeriod) <= moneyTol)) return true;
        }
        if (c.accountKey === "MEDIA_SUB_CHURN_PROOF" && sched?.churnedSubs !== undefined) {
          // RT65-17: Honor isAnnualizedChurn (12 / monthsInPeriod) in addition to isMonthlyChurn!
          const divM = sched.isMonthlyChurn ? sched.monthsInPeriod : 1;
          const annMult = sched.isAnnualizedChurn && !sched.isMonthlyChurn && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          const absC = Math.abs(sched.churnedSubs);
          const bases: number[] = [srErr.expected];
          if (sched.begSubs !== undefined && sched.begSubs + srErr.expected > 0) {
            bases.push((sched.begSubs + srErr.expected) / 2);
          }
          if (bases.some((b) => Math.abs(actualNum - (absC / b / divM) * annMult) <= pctTightTol)) return true;
        }
      }

      const armErr = failedArmRev.get(k);
      if (armErr && armErr.expected > 0 && (!armErr.refAddr || refAddrs.has(armErr.refAddr))) {
        if (c.accountKey === "MEDIA_CONTENT_AMORT_RATIO_PROOF" && !sched?.contentAmortUsedTotalRev && sched?.contentAmort !== undefined) {
          if (Math.abs(actualNum - Math.abs(sched.contentAmort) / armErr.expected) <= pctTightTol) return true;
        }
        if (c.accountKey === "MEDIA_GROSS_MARGIN_PROOF" && sched?.grossMarginUsedSubRev && sched?.grossProfit !== undefined) {
          if (Math.abs(actualNum - sched.grossProfit / armErr.expected) <= pctTightTol) return true;
        }
      }

      const cpmErr = failedCpmRev.get(k);
      if (cpmErr && cpmErr.expected > 0 && (!cpmErr.refAddr || refAddrs.has(cpmErr.refAddr))) {
        if (c.accountKey === "MEDIA_ADTECH_TAKE_RATE_PROOF" && sched?.grossMediaSpend && sched.grossMediaSpend > 0) {
          if (Math.abs(actualNum - cpmErr.expected / sched.grossMediaSpend) <= pctTightTol) return true;
        }
        // RT65-17: Cascade MEDIA_CPM_REV_PROOF -> MEDIA_GROSS_MARGIN_PROOF when Ad Revenue is the GM denominator!
        if (c.accountKey === "MEDIA_GROSS_MARGIN_PROOF" && sched?.grossMarginUsedAdRev && sched?.grossProfit !== undefined) {
          if (Math.abs(actualNum - sched.grossProfit / cpmErr.expected) <= pctTightTol) return true;
        }
      }
      return false;
    };

    const distinctMedFails = mediaAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingMediaDerived(c));
    const medScore = Math.max(0, Math.round(100 - distinctMedFails.length * 24 - mediaAudit.warningCount * 8));
    const medTags: string[] = [];
    if (mediaAudit.metrics.latestMonthlyArm !== undefined) {
      medTags.push(`ARM ${formatMediaMoney(mediaAudit.metrics.latestMonthlyArm, mediaAudit.metrics.latestArmCurrency ?? mediaAudit.currency)}/mo`);
    }
    if (mediaAudit.metrics.latestEcpm !== undefined) {
      medTags.push(`eCPM ${formatMediaMoney(mediaAudit.metrics.latestEcpm, mediaAudit.metrics.latestEcpmCurrency ?? mediaAudit.currency)}`);
    }
    if (mediaAudit.metrics.latestDauMauPct !== undefined) {
      medTags.push(`DAU/MAU ${(mediaAudit.metrics.latestDauMauPct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "MEDIA_ADTECH",
      name: "Media, Streaming, Gaming & AdTech",
      status: mediaAudit.overallStatus,
      score: medScore,
      weight: 1,
      passCount: mediaAudit.passCount,
      warningCount: mediaAudit.warningCount,
      failCount: mediaAudit.failCount,
      headline: `${mediaAudit.metrics.standardLabel} (${mediaAudit.metrics.periodCount} periods${medTags.length > 0 ? ` · ${medTags.join(" · ")}` : ""}): ${mediaAudit.passCount} Pass · ${mediaAudit.warningCount} Warn · ${mediaAudit.failCount} Fail`,
    });
    for (const c of mediaAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingMediaDerived(c);
        pushFlag("MEDIA_ADTECH", "Media, Streaming, Gaming & AdTech", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("MEDIA_ADTECH", "Media, Streaming, Gaming & AdTech", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "MEDIA_ADTECH",
      name: "Media, Streaming, Gaming & AdTech",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Streaming Subscribers/ARM, Digital Ad Impressions/eCPM/CTR, AdTech Take Rate, DAU/MAU, ASC 926 Content or Gaming Bookings schedule detected.",
    });
  }

  // ── Pillar 47: Healthcare Systems, Hospitals, Managed Care & Payer Economics (Weight 1) ──
  const healthcareAudit = runHealthcareHospitalAudit(input, { materiality: safeMateriality });
  if (healthcareAudit.overallStatus !== "INCOMPLETE") {
    for (const w of healthcareAudit.warnings) addWarning(w);
    const hcSchedByKey = new Map(healthcareAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    // RT66-01 & RT66-02: Track upstream PMPM/member breaks separately from MLR/OCR breaks so HC_MLR_PROOF NEVER self-suppresses!
    const hcPmpmBrokenPeriods = new Set<string>();
    const hcPmpmBrokenRefs = new Set<string>();
    const hcRatioBrokenPeriods = new Set<string>();
    const hcRatioBrokenRefs = new Set<string>();
    for (const c of healthcareAudit.checks) {
      if (c.status !== "FAIL") continue;
      const pk = `${c.sheet}|${c.periodColIdx}`;
      if (
        c.accountKey === "HC_PMPM_REV_PROOF" ||
        c.accountKey === "HC_PMPM_COST_PROOF" ||
        c.accountKey === "HC_MEMBER_ROLLFORWARD_PROOF"
      ) {
        hcPmpmBrokenPeriods.add(pk);
        for (const r of c.refs) hcPmpmBrokenRefs.add(`${r.sheet}!${r.address}`);
      } else if (c.accountKey === "HC_MLR_PROOF" || c.accountKey === "HC_OCR_PROOF") {
        hcRatioBrokenPeriods.add(pk);
        for (const r of c.refs) hcRatioBrokenRefs.add(`${r.sheet}!${r.address}`);
      }
    }
    const isCascadingHcDerived = (c: HealthcareAuditReport["checks"][number]): boolean => {
      const pk = `${c.sheet}|${c.periodColIdx}`;
      const sched = hcSchedByKey.get(pk);
      if (c.accountKey === "HC_MLR_PROOF" || c.accountKey === "HC_DCP_PROOF") {
        if (!hcPmpmBrokenPeriods.has(pk)) return false;
        const sharesPmpmRef = c.refs.some((r) => hcPmpmBrokenRefs.has(`${r.sheet}!${r.address}`));
        if (!sharesPmpmRef) return false;
        return sched?.premiumRevenue !== undefined || sched?.medicalClaims !== undefined;
      }
      if (c.accountKey === "HC_COMBINED_RATIO_PROOF") {
        if (!hcRatioBrokenPeriods.has(pk) && !hcPmpmBrokenPeriods.has(pk)) return false;
        return c.refs.some(
          (r) => hcRatioBrokenRefs.has(`${r.sheet}!${r.address}`) || hcPmpmBrokenRefs.has(`${r.sheet}!${r.address}`),
        );
      }
      return false;
    };
    const distinctHcFails = healthcareAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingHcDerived(c));
    const hcScore = Math.max(0, Math.round(100 - distinctHcFails.length * 24 - healthcareAudit.warningCount * 8));
    const hcTags: string[] = [];
    if (healthcareAudit.metrics.latestMlrPct !== undefined) {
      hcTags.push(`MLR ${(healthcareAudit.metrics.latestMlrPct * 100).toFixed(1)}%`);
    }
    if (healthcareAudit.metrics.latestDcpDays !== undefined) {
      hcTags.push(`DCP ${healthcareAudit.metrics.latestDcpDays.toFixed(1)}d`);
    }
    if (healthcareAudit.metrics.latestOccupancyPct !== undefined) {
      hcTags.push(`Occ ${(healthcareAudit.metrics.latestOccupancyPct * 100).toFixed(1)}%`);
    }
    if (healthcareAudit.metrics.latestRevPerAdjAdm !== undefined) {
      hcTags.push(
        `Rev/AdjAdm ${formatHealthcareMoney(healthcareAudit.metrics.latestRevPerAdjAdm, healthcareAudit.metrics.latestRevAdmCurrency ?? healthcareAudit.currency)}`,
      );
    }
    pillars.push({
      id: "HEALTHCARE_HOSPITAL_PAYER",
      name: "Healthcare, Hospitals & Managed Care",
      status: healthcareAudit.overallStatus,
      score: hcScore,
      weight: 1,
      passCount: healthcareAudit.passCount,
      warningCount: healthcareAudit.warningCount,
      failCount: healthcareAudit.failCount,
      headline: `${healthcareAudit.metrics.standardLabel} (${healthcareAudit.metrics.periodCount} periods${hcTags.length > 0 ? ` · ${hcTags.join(" · ")}` : ""}): ${healthcareAudit.passCount} Pass · ${healthcareAudit.warningCount} Warn · ${healthcareAudit.failCount} Fail`,
    });
    for (const c of healthcareAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingHcDerived(c);
        pushFlag("HEALTHCARE_HOSPITAL_PAYER", "Healthcare, Hospitals & Managed Care", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("HEALTHCARE_HOSPITAL_PAYER", "Healthcare, Hospitals & Managed Care", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "HEALTHCARE_HOSPITAL_PAYER",
      name: "Healthcare, Hospitals & Managed Care",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Managed Care MLR/PMPM/IBNR DCP or Hospital Bed Occupancy/ALOS/Adjusted Admissions/Days in AR schedule detected.",
    });
  }

  // ── Pillar 48: Agriculture, Timberland, Food Processing & CPG Economics (Weight 1) ──
  const agriCpgAudit = runAgriCpgAudit(input, { materiality: safeMateriality });
  if (agriCpgAudit.overallStatus !== "INCOMPLETE") {
    for (const w of agriCpgAudit.warnings) addWarning(w);
    // RT67-12: Fine-grained upstream cascade tracking (Organic -> Reported Bridge; Gross-to-Net -> Trade Promo % / Net Sales ratios ONLY when implied expected matches; Gross Profit -> Gross Margin)!
    const agriSchedByKey = new Map(agriCpgAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    const agriOrgBroken = new Set<string>();
    const agriGtnBroken = new Map<string, number>(); // periodKey -> implied expected netSales
    const agriGpBroken = new Map<string, number>(); // periodKey -> implied expected grossProfit
    for (const c of agriCpgAudit.checks) {
      if (c.status !== "FAIL") continue;
      const pk = `${c.sheet}|${c.periodColIdx}`;
      if (c.accountKey === "AGRI_ORGANIC_GROWTH_PROOF") agriOrgBroken.add(pk);
      else if (c.accountKey === "AGRI_GROSS_TO_NET_PROOF" && typeof c.expected === "number") agriGtnBroken.set(pk, c.expected);
      else if (c.accountKey === "AGRI_GROSS_PROFIT_PROOF" && typeof c.expected === "number") agriGpBroken.set(pk, c.expected);
    }
    const isCascadingAgriDerived = (c: AgriCpgAuditReport["checks"][number]): boolean => {
      const pk = `${c.sheet}|${c.periodColIdx}`;
      const sched = agriSchedByKey.get(pk);
      if (c.accountKey === "AGRI_REPORTED_GROWTH_BRIDGE_PROOF") {
        return agriOrgBroken.has(pk);
      }
      if (c.accountKey === "AGRI_TRADE_PROMO_PCT_PROOF") {
        if (!agriGtnBroken.has(pk) || !sched || !sched.grossSales || sched.grossSales <= 0 || sched.netSales === undefined) return false;
        const impliedPromoPct = Math.abs(sched.grossSales - sched.netSales) / sched.grossSales;
        return typeof c.actual === "number" && Math.abs(c.actual - impliedPromoPct) <= 0.005;
      }
      if (c.accountKey === "AGRI_GROSS_MARGIN_PROOF") {
        if (agriGpBroken.has(pk) && sched && sched.netSales && sched.netSales > 0) {
          const impliedGm = agriGpBroken.get(pk)! / sched.netSales;
          if (typeof c.actual === "number" && Math.abs(c.actual - impliedGm) <= 0.005) return true;
        }
        if (agriGtnBroken.has(pk) && sched && sched.grossProfit !== undefined) {
          const impNet = agriGtnBroken.get(pk)!;
          if (impNet > 0 && typeof c.actual === "number" && Math.abs(c.actual - sched.grossProfit / impNet) <= 0.005) return true;
        }
        return false;
      }
      if (c.accountKey === "AGRI_EBITDA_MARGIN_PROOF" && agriGtnBroken.has(pk) && sched && sched.ebitda !== undefined) {
        const impNet = agriGtnBroken.get(pk)!;
        return impNet > 0 && typeof c.actual === "number" && Math.abs(c.actual - sched.ebitda / impNet) <= 0.005;
      }
      if (c.accountKey === "AGRI_AP_INTENSITY_PROOF" && agriGtnBroken.has(pk) && sched && sched.apSpend !== undefined) {
        const impNet = agriGtnBroken.get(pk)!;
        return impNet > 0 && typeof c.actual === "number" && Math.abs(c.actual - Math.abs(sched.apSpend) / impNet) <= 0.005;
      }
      if (c.accountKey === "AGRI_SHRINKAGE_PCT_PROOF" && agriGtnBroken.has(pk) && sched && sched.shrinkageCost !== undefined) {
        const impNet = agriGtnBroken.get(pk)!;
        return impNet > 0 && typeof c.actual === "number" && Math.abs(c.actual - Math.abs(sched.shrinkageCost) / impNet) <= 0.005;
      }
      return false;
    };
    const distinctAgriFails = agriCpgAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingAgriDerived(c));
    const agriScore = Math.max(0, Math.round(100 - distinctAgriFails.length * 24 - agriCpgAudit.warningCount * 8));
    const agriTags: string[] = [];
    if (agriCpgAudit.metrics.latestOrganicGrowthPct !== undefined) {
      agriTags.push(`Org ${(agriCpgAudit.metrics.latestOrganicGrowthPct * 100).toFixed(1)}%`);
    }
    if (agriCpgAudit.metrics.latestTradePromoPct !== undefined) {
      agriTags.push(`Trade ${(agriCpgAudit.metrics.latestTradePromoPct * 100).toFixed(1)}%`);
    }
    if (agriCpgAudit.metrics.latestGrossMarginPct !== undefined) {
      agriTags.push(`GM ${(agriCpgAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    }
    if (agriCpgAudit.metrics.latestCrushMarginPerUnit !== undefined) {
      agriTags.push(
        `Crush ${formatAgriCpgMoney(agriCpgAudit.metrics.latestCrushMarginPerUnit, agriCpgAudit.metrics.latestCrushCurrency ?? agriCpgAudit.currency)}/u`,
      );
    }
    pillars.push({
      id: "AGRI_CPG_ECON",
      name: "Agriculture, Timberland & CPG",
      status: agriCpgAudit.overallStatus,
      score: agriScore,
      weight: 1,
      passCount: agriCpgAudit.passCount,
      warningCount: agriCpgAudit.warningCount,
      failCount: agriCpgAudit.failCount,
      headline: `${agriCpgAudit.metrics.standardLabel} (${agriCpgAudit.metrics.periodCount} periods${agriTags.length > 0 ? ` · ${agriTags.join(" · ")}` : ""}): ${agriCpgAudit.passCount} Pass · ${agriCpgAudit.warningCount} Warn · ${agriCpgAudit.failCount} Fail`,
    });
    for (const c of agriCpgAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingAgriDerived(c);
        pushFlag("AGRI_CPG_ECON", "Agriculture, Timberland & CPG", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("AGRI_CPG_ECON", "Agriculture, Timberland & CPG", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AGRI_CPG_ECON",
      name: "Agriculture, Timberland & CPG",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No CPG Organic Growth/Trade Promo/A&P, Agribusiness Crush Margin, Crop Yield or Timberland Harvest schedule detected.",
    });
  }

  // ── Pillar 49: Industrial Machinery, Equipment Rental, MRO & Construction Engineering (Weight 1) ──
  const industrialAudit = runIndustrialEquipAudit(input, { materiality: safeMateriality });
  if (industrialAudit.overallStatus !== "INCOMPLETE") {
    for (const w of industrialAudit.warnings) addWarning(w);
    const indOecBroken = new Set<string>();
    const indBacklogBroken = new Set<string>();
    const indPocBroken = new Set<string>();
    const indGpBroken = new Set<string>();
    for (const c of industrialAudit.checks) {
      if (c.status !== "FAIL") continue;
      const pk = `${c.sheet}|${c.periodColIdx}`;
      if (c.accountKey === "IND_OEC_ROLLFORWARD_PROOF") indOecBroken.add(pk);
      else if (c.accountKey === "IND_BACKLOG_ROLLFORWARD_PROOF") indBacklogBroken.add(pk);
      else if (c.accountKey === "IND_POC_PCT_PROOF") indPocBroken.add(pk);
      else if (c.accountKey === "IND_GROSS_PROFIT_PROOF") indGpBroken.add(pk);
    }
    const isCascadingIndDerived = (c: IndEquipAuditReport["checks"][number]): boolean => {
      const pk = `${c.sheet}|${c.periodColIdx}`;
      if (c.accountKey === "IND_DOLLAR_UTIL_PROOF" && indOecBroken.has(pk)) return true;
      if (c.accountKey === "IND_BACKLOG_MONTHS_PROOF" && indBacklogBroken.has(pk)) return true;
      if (c.accountKey === "IND_POC_REV_PROOF" && indPocBroken.has(pk)) return true;
      if (c.accountKey === "IND_GROSS_MARGIN_PROOF" && indGpBroken.has(pk)) return true;
      return false;
    };
    const distinctIndFails = industrialAudit.checks.filter((c) => c.status === "FAIL" && !isCascadingIndDerived(c));
    const indScore = Math.max(0, Math.round(100 - distinctIndFails.length * 24 - industrialAudit.warningCount * 8));
    const indTags: string[] = [];
    if (industrialAudit.metrics.latestTimeUtilPct !== undefined) {
      indTags.push(`TimeUtil ${(industrialAudit.metrics.latestTimeUtilPct * 100).toFixed(1)}%`);
    }
    if (industrialAudit.metrics.latestDollarUtilPct !== undefined) {
      indTags.push(`$Util ${(industrialAudit.metrics.latestDollarUtilPct * 100).toFixed(1)}%`);
    }
    if (industrialAudit.metrics.latestBookToBill !== undefined) {
      indTags.push(`B2B ${industrialAudit.metrics.latestBookToBill.toFixed(2)}x`);
    }
    if (industrialAudit.metrics.latestPocPct !== undefined) {
      indTags.push(`POC ${(industrialAudit.metrics.latestPocPct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "INDUSTRIAL_EQUIP_MRO",
      name: "Industrial Equipment, MRO & EPC",
      status: industrialAudit.overallStatus,
      score: indScore,
      weight: 1,
      passCount: industrialAudit.passCount,
      warningCount: industrialAudit.warningCount,
      failCount: industrialAudit.failCount,
      headline: `${industrialAudit.metrics.standardLabel} (${industrialAudit.metrics.periodCount} periods${indTags.length > 0 ? ` · ${indTags.join(" · ")}` : ""}): ${industrialAudit.passCount} Pass · ${industrialAudit.warningCount} Warn · ${industrialAudit.failCount} Fail`,
    });
    for (const c of industrialAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingIndDerived(c);
        pushFlag("INDUSTRIAL_EQUIP_MRO", "Industrial Equipment, MRO & EPC", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("INDUSTRIAL_EQUIP_MRO", "Industrial Equipment, MRO & EPC", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "INDUSTRIAL_EQUIP_MRO",
      name: "Industrial Equipment, MRO & EPC",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Rental Fleet OEC/Utilization, Industrial Aftermarket/Book-to-Bill/Backlog or Construction POC/CIE/BIE schedule detected.",
    });
  }

  // ── Pillar 50: Institutional Asset & Wealth Management, Private Banking & Brokerage Economics (Weight 1 — v7.9.0; 41×2% + 18×1% = 100%) ──
  const wealthAudit = runWealthBrokerageAudit(input, { materiality: safeMateriality });
  if (wealthAudit.overallStatus !== "INCOMPLETE") {
    for (const w of wealthAudit.warnings) addWarning(w);
    const wmFails = wealthAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingWmDerived = (c: (typeof wmFails)[number]): boolean => {
      if (c.accountKey === "WM_FEE_RATE_BPS_PROOF") {
        return wmFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WM_AUM_ROLLFORWARD_PROOF");
      }
      if (c.accountKey === "WM_FEE_BASED_MIX_PROOF") {
        return wmFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WM_AUM_ROLLFORWARD_PROOF");
      }
      if (c.accountKey === "WM_PRETAX_BRIDGE_PROOF") {
        return wmFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WM_TOTAL_REV_BRIDGE_PROOF");
      }
      if (c.accountKey === "WM_PRETAX_MARGIN_PROOF") {
        return wmFails.some(
          (o) =>
            o.sheet === c.sheet &&
            o.period === c.period &&
            (o.accountKey === "WM_PRETAX_BRIDGE_PROOF" || o.accountKey === "WM_TOTAL_REV_BRIDGE_PROOF"),
        );
      }
      if (c.accountKey === "WM_COMP_RATIO_PROOF") {
        return wmFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WM_TOTAL_REV_BRIDGE_PROOF");
      }
      return false;
    };
    const wmIndepFails = wmFails.filter((c) => !isCascadingWmDerived(c)).length;
    const wmDerivedFails = wmFails.length - wmIndepFails;
    const wmScore = Math.max(0, Math.round(100 - wmIndepFails * 25 - wmDerivedFails * 8 - wealthAudit.warningCount * 8));
    const wmTags: string[] = [];
    if (wealthAudit.metrics.latestNnaGrowthPct !== undefined) {
      wmTags.push(`NNA ${(wealthAudit.metrics.latestNnaGrowthPct * 100).toFixed(1)}%`);
    }
    if (wealthAudit.metrics.latestEffectiveFeeBps !== undefined) {
      wmTags.push(`Fee ${wealthAudit.metrics.latestEffectiveFeeBps.toFixed(1)}bps`);
    }
    if (wealthAudit.metrics.latestCompRatioPct !== undefined) {
      wmTags.push(`Comp ${(wealthAudit.metrics.latestCompRatioPct * 100).toFixed(1)}%`);
    }
    if (wealthAudit.metrics.latestPreTaxMarginPct !== undefined) {
      wmTags.push(`PTM ${(wealthAudit.metrics.latestPreTaxMarginPct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "WEALTH_BROKERAGE",
      name: "Asset & Wealth Management",
      status: wealthAudit.overallStatus,
      score: wmScore,
      weight: 1,
      passCount: wealthAudit.passCount,
      warningCount: wealthAudit.warningCount,
      failCount: wealthAudit.failCount,
      headline: `${wealthAudit.metrics.standardLabel} (${wealthAudit.metrics.periodCount} periods${wmTags.length > 0 ? ` · ${wmTags.join(" · ")}` : ""}): ${wealthAudit.passCount} Pass · ${wealthAudit.warningCount} Warn · ${wealthAudit.failCount} Fail`,
    });
    for (const c of wealthAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingWmDerived(c);
        pushFlag("WEALTH_BROKERAGE", "Asset & Wealth Management", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("WEALTH_BROKERAGE", "Asset & Wealth Management", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "WEALTH_BROKERAGE",
      name: "Asset & Wealth Management",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No AUM Rollforward, Advisory Fee Rate (bps), Client Cash Sweep, Brokerage DARTs or Wealth P&L schedule detected.",
    });
  }

  // ── Pillar 51: Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Economics (Weight 1 — v8.0.0; 41×2% + 18×1% = 100%) ──
  const chemAudit = runChemRefiningAudit(input, { materiality: safeMateriality });
  if (chemAudit.overallStatus !== "INCOMPLETE") {
    for (const w of chemAudit.warnings) addWarning(w);
    const chemFails = chemAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingChemDerived = (c: (typeof chemFails)[number]): boolean => {
      if (c.accountKey === "CHEM_CAPTURE_RATE_PROOF") {
        return chemFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CHEM_CRACK_SPREAD_PROOF");
      }
      if (c.accountKey === "CHEM_REFINING_MARGIN_PROOF") {
        return chemFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CHEM_THROUGHPUT_PROOF");
      }
      if (c.accountKey === "CHEM_GROSS_MARGIN_PROOF") {
        return chemFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CHEM_GROSS_PROFIT_PROOF");
      }
      if (c.accountKey === "CHEM_EBITDA_MARGIN_PROOF" || c.accountKey === "CHEM_FEEDSTOCK_PCT_PROOF" || c.accountKey === "CHEM_GROSS_PROFIT_PROOF") {
        return chemFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CHEM_VOL_REV_PROOF");
      }
      return false;
    };
    const chemIndepFails = chemFails.filter((c) => !isCascadingChemDerived(c)).length;
    const chemDerivedFails = chemFails.length - chemIndepFails;
    const chemScore = Math.max(0, Math.round(100 - chemIndepFails * 25 - chemDerivedFails * 8 - chemAudit.warningCount * 8));
    const chemTags: string[] = [];
    if (chemAudit.metrics.latestCrackSpread321 !== undefined) {
      chemTags.push(`3-2-1 ${chemAudit.metrics.latestCrackSpread321.toFixed(1)}/bbl`);
    }
    if (chemAudit.metrics.latestCaptureRatePct !== undefined) {
      chemTags.push(`Capture ${(chemAudit.metrics.latestCaptureRatePct * 100).toFixed(1)}%`);
    }
    if (chemAudit.metrics.latestPlantUtilPct !== undefined) {
      chemTags.push(`Util ${(chemAudit.metrics.latestPlantUtilPct * 100).toFixed(1)}%`);
    }
    if (chemAudit.metrics.latestEbitdaMarginPct !== undefined) {
      chemTags.push(`EBITDA ${(chemAudit.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "CHEM_REFINING_MATERIALS",
      name: "Chemicals, Refining & Materials",
      status: chemAudit.overallStatus,
      score: chemScore,
      weight: 1,
      passCount: chemAudit.passCount,
      warningCount: chemAudit.warningCount,
      failCount: chemAudit.failCount,
      headline: `${chemAudit.metrics.standardLabel} (${chemAudit.metrics.periodCount} periods${chemTags.length > 0 ? ` · ${chemTags.join(" · ")}` : ""}): ${chemAudit.passCount} Pass · ${chemAudit.warningCount} Warn · ${chemAudit.failCount} Fail`,
    });
    for (const c of chemAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingChemDerived(c);
        pushFlag("CHEM_REFINING_MATERIALS", "Chemicals, Refining & Materials", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CHEM_REFINING_MATERIALS", "Chemicals, Refining & Materials", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CHEM_REFINING_MATERIALS",
      name: "Chemicals, Refining & Materials",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Refining 3-2-1 Crack Spread, Throughput/Capture, Chemical Unit Margin or Feedstock Intensity schedule detected.",
    });
  }

  // ── Pillar 52: Institutional Marketplace, Ride-Sharing, Food Delivery & Two-Sided Gig Platforms Economics (Weight 1 — v8.1.0; 41×2% + 18×1% = 100%) ──
  const marketplaceAudit = runMarketplaceGigAudit(input, { materiality: safeMateriality });
  if (marketplaceAudit.overallStatus !== "INCOMPLETE") {
    for (const w of marketplaceAudit.warnings) addWarning(w);
    const mktFails = marketplaceAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingMktDerived = (c: (typeof mktFails)[number]): boolean => {
      if (
        c.accountKey === "MKT_GROSS_TAKE_RATE_PROOF" ||
        c.accountKey === "MKT_NET_TAKE_RATE_PROOF" ||
        c.accountKey === "MKT_CONTRIB_GMV_PCT_PROOF" ||
        c.accountKey === "MKT_MKT_GMV_PCT_PROOF" ||
        c.accountKey === "MKT_EBITDA_GMV_PCT_PROOF"
      ) {
        if (mktFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "MKT_GMV_ORDERS_AOV_PROOF")) return true;
      }
      if (
        c.accountKey === "MKT_NET_TAKE_RATE_PROOF" ||
        c.accountKey === "MKT_CONTRIBUTION_BRIDGE_PROOF" ||
        c.accountKey === "MKT_EBITDA_REV_PCT_PROOF"
      ) {
        if (mktFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "MKT_NET_REV_WATERFALL_PROOF")) return true;
      }
      if (c.accountKey === "MKT_CONTRIB_PER_ORDER_PROOF" || c.accountKey === "MKT_CONTRIB_GMV_PCT_PROOF" || c.accountKey === "MKT_CONTRIB_REV_PCT_PROOF") {
        if (mktFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "MKT_CONTRIBUTION_BRIDGE_PROOF")) return true;
      }
      if (c.accountKey === "MKT_MAPC_CARRYFORWARD_PROOF") {
        // RT71-11: Scope carryforward dedup strictly to the exact prior period in the same series (never cross-series Q1->FY!)
        if (mktFails.some((o) => o.sheet === c.sheet && o.accountKey === "MKT_MAPC_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`))) return true;
      }
      return false;
    };
    const mktIndepFails = mktFails.filter((c) => !isCascadingMktDerived(c)).length;
    const mktDerivedFails = mktFails.length - mktIndepFails;
    const mktScore = Math.max(0, Math.round(100 - mktIndepFails * 25 - mktDerivedFails * 8 - marketplaceAudit.warningCount * 8));
    const mktTags: string[] = [];
    if (marketplaceAudit.metrics.latestNetTakeRatePct !== undefined) {
      mktTags.push(`Take ${(marketplaceAudit.metrics.latestNetTakeRatePct * 100).toFixed(1)}%`);
    }
    if (marketplaceAudit.metrics.latestContribMarginGmvPct !== undefined) {
      mktTags.push(`Contrib/GMV ${(marketplaceAudit.metrics.latestContribMarginGmvPct * 100).toFixed(1)}%`);
    }
    if (marketplaceAudit.metrics.latestOrderFrequency !== undefined) {
      mktTags.push(`Freq ${marketplaceAudit.metrics.latestOrderFrequency.toFixed(1)}x`);
    }
    pillars.push({
      id: "MARKETPLACE_GIG_ECON",
      name: "Marketplace, Ride-Share & Gig",
      status: marketplaceAudit.overallStatus,
      score: mktScore,
      weight: 1,
      passCount: marketplaceAudit.passCount,
      warningCount: marketplaceAudit.warningCount,
      failCount: marketplaceAudit.failCount,
      headline: `${marketplaceAudit.metrics.standardLabel} (${marketplaceAudit.metrics.periodCount} periods${mktTags.length > 0 ? ` · ${mktTags.join(" · ")}` : ""}): ${marketplaceAudit.passCount} Pass · ${marketplaceAudit.warningCount} Warn · ${marketplaceAudit.failCount} Fail`,
    });
    for (const c of marketplaceAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingMktDerived(c);
        pushFlag("MARKETPLACE_GIG_ECON", "Marketplace, Ride-Share & Gig", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("MARKETPLACE_GIG_ECON", "Marketplace, Ride-Share & Gig", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "MARKETPLACE_GIG_ECON",
      name: "Marketplace, Ride-Share & Gig",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Marketplace GMV/Gross Bookings, Take Rate, MAPCs Rollforward, Order Frequency or Unit Contribution schedule detected.",
    });
  }

  // ── Pillar 53: HISTORIC 60-Pillar Milestone — Institutional Live Entertainment, Sports Franchises, Theme Parks, Cruises & Casinos (Weight 1 — v8.2.0; 40×2% + 20×1% = 100%) ──
  const entertainmentAudit = runSportsEntertainmentAudit(input, { materiality: safeMateriality });
  if (entertainmentAudit.overallStatus !== "INCOMPLETE") {
    for (const w of entertainmentAudit.warnings) addWarning(w);
    const entFails = entertainmentAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingEntDerived = (c: (typeof entFails)[number]): boolean => {
      if (c.accountKey === "ENT_GGR_BRIDGE_PROOF") {
        if (entFails.some((o) => o.sheet === c.sheet && o.period === c.period && (o.accountKey === "ENT_TABLE_HOLD_PROOF" || o.accountKey === "ENT_SLOT_HOLD_PROOF"))) return true;
      }
      if (c.accountKey === "ENT_SPORTS_REV_BRIDGE_PROOF") {
        // RT72-11: Gate/Ticket Revenue break cascades into Sports Franchise Revenue Bridge!
        if (entFails.some((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "ENT_TICKET_REV_PROOF")) return true;
      }
      if (c.accountKey === "ENT_PAYROLL_PCT_PROOF" || c.accountKey === "ENT_EBITDA_MARGIN_PROOF") {
        if (
          entFails.some(
            (o) =>
              o.sheet === c.sheet &&
              o.period === c.period &&
              (o.accountKey === "ENT_SPORTS_REV_BRIDGE_PROOF" ||
                o.accountKey === "ENT_ATTEND_PERCAP_REV_PROOF" ||
                o.accountKey === "ENT_GGR_BRIDGE_PROOF" ||
                o.accountKey === "ENT_CRUISE_NET_YIELD_PROOF"),
          )
        ) {
          return true;
        }
      }
      return false;
    };
    const entIndepFails = entFails.filter((c) => !isCascadingEntDerived(c)).length;
    const entDerivedFails = entFails.length - entIndepFails;
    const entScore = Math.max(0, Math.round(100 - entIndepFails * 25 - entDerivedFails * 8 - entertainmentAudit.warningCount * 8));
    const entTags: string[] = [];
    if (entertainmentAudit.metrics.latestUtilizationPct !== undefined) {
      entTags.push(`Util ${(entertainmentAudit.metrics.latestUtilizationPct * 100).toFixed(1)}%`);
    }
    if (entertainmentAudit.metrics.latestCruiseNetYield !== undefined) {
      const yCcy = entertainmentAudit.metrics.latestCruiseNetYieldCurrency ?? entertainmentAudit.currency;
      entTags.push(`Yield ${formatEntUnitMoney(entertainmentAudit.metrics.latestCruiseNetYield, yCcy)}/ALBD`);
    }
    if (entertainmentAudit.metrics.latestTableHoldPct !== undefined) {
      entTags.push(`Hold ${(entertainmentAudit.metrics.latestTableHoldPct * 100).toFixed(1)}%`);
    }
    if (entertainmentAudit.metrics.latestEbitdaMarginPct !== undefined) {
      entTags.push(`EBITDAR ${(entertainmentAudit.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "SPORTS_ENTERTAINMENT_VENUE",
      name: "Entertainment, Sports & Casinos",
      status: entertainmentAudit.overallStatus,
      score: entScore,
      weight: 1,
      passCount: entertainmentAudit.passCount,
      warningCount: entertainmentAudit.warningCount,
      failCount: entertainmentAudit.failCount,
      headline: `${entertainmentAudit.metrics.standardLabel} (${entertainmentAudit.metrics.periodCount} periods${entTags.length > 0 ? ` · ${entTags.join(" · ")}` : ""}): ${entertainmentAudit.passCount} Pass · ${entertainmentAudit.warningCount} Warn · ${entertainmentAudit.failCount} Fail`,
    });
    for (const c of entertainmentAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingEntDerived(c);
        pushFlag("SPORTS_ENTERTAINMENT_VENUE", "Entertainment, Sports & Casinos", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("SPORTS_ENTERTAINMENT_VENUE", "Entertainment, Sports & Casinos", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SPORTS_ENTERTAINMENT_VENUE",
      name: "Entertainment, Sports & Casinos",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Live Entertainment, Sports Franchise, Theme Park, Cruise (ALBD/Net Yield) or Casino (Drop/Hold/GGR) schedule detected.",
    });
  }

  // ── Pillar 54: Institutional Professional Services, IT Consulting, Management Advisory & Staffing (Weight 1 — v8.3.0; 39×2% + 22×1% = 100%) ──
  const consultingAudit = runStaffingConsultingAudit(input, { materiality: safeMateriality });
  if (consultingAudit.overallStatus !== "INCOMPLETE") {
    for (const w of consultingAudit.warnings) addWarning(w);
    const proFails = consultingAudit.checks.filter((c) => c.status === "FAIL");
    const proSchedByKey = new Map(consultingAudit.schedule.map((s) => [`${s.sheet}|${s.period}`, s]));
    // RT73-07: Fine-grained upstream cascade dedup — catches HC rollforward -> Attrition/Rev-per-FTE/fallback Hours,
    // and avoids falsely suppressing independent P&L/margin breaks when an unrelated upstream operand failed!
    const isCascadingProDerived = (c: (typeof proFails)[number]): boolean => {
      const sched = proSchedByKey.get(`${c.sheet}|${c.period}`);
      const hcFail = proFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "PRO_HEADCOUNT_ROLLFORWARD_PROOF");
      if (c.accountKey === "PRO_ATTRITION_RATE_PROOF" || c.accountKey === "PRO_REV_PER_FTE_PROOF") {
        if (hcFail) return true;
      }
      if (c.accountKey === "PRO_BILLABLE_HOURS_PROOF" && hcFail && sched && sched.billableHeadcount === undefined) {
        return true;
      }
      if (c.accountKey === "PRO_HEADCOUNT_CARRYFORWARD_PROOF") {
        if (proFails.some((o) => o.sheet === c.sheet && o.accountKey === "PRO_HEADCOUNT_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`))) {
          return true;
        }
      }
      if (c.accountKey === "PRO_BILLING_REV_PROOF") {
        const hrsFail = proFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "PRO_BILLABLE_HOURS_PROOF");
        if (hrsFail && typeof hrsFail.expected === "number" && sched?.realizedBillRate !== undefined && typeof c.actual === "number") {
          const impliedRev = hrsFail.expected * sched.realizedBillRate;
          if (Math.abs(c.actual - impliedRev) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impliedRev))) return true;
        }
      }
      const revFail = proFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "PRO_BILLING_REV_PROOF");
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const impRev = revFail.expected;
        if (c.accountKey === "PRO_REV_PER_FTE_PROOF") {
          const hc = sched.endHeadcount ?? sched.billableHeadcount;
          if (hc && hc > 0) {
            const impRpf = impRev / hc;
            if (Math.abs(c.actual - impRpf) <= Math.max(500, 0.01 * Math.abs(impRpf))) return true;
          }
        } else if (c.accountKey === "PRO_BOOK_TO_BILL_PROOF" && sched.newBookings !== undefined) {
          if (Math.abs(c.actual - sched.newBookings / impRev) <= 0.02) return true;
        } else if (c.accountKey === "PRO_BACKLOG_COVERAGE_PROOF" && sched.backlog !== undefined) {
          const impMos = sched.backlog / (impRev / Math.max(1, sched.monthsInPeriod));
          if (Math.abs(c.actual - impMos) <= 0.15) return true;
        } else if (c.accountKey === "PRO_GROSS_PROFIT_PROOF" && sched.costOfServices !== undefined) {
          const impGp = impRev - Math.abs(sched.costOfServices);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "PRO_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / impRev) <= 0.005) return true;
        } else if (c.accountKey === "PRO_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / impRev) <= 0.005) return true;
        }
      }
      if (c.accountKey === "PRO_GROSS_MARGIN_PROOF") {
        const gpFail = proFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "PRO_GROSS_PROFIT_PROOF");
        if (gpFail && typeof gpFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
      }
      return false;
    };
    const proIndepFails = proFails.filter((c) => !isCascadingProDerived(c)).length;
    const proDerivedFails = proFails.length - proIndepFails;
    const proScore = Math.max(0, Math.round(100 - proIndepFails * 25 - proDerivedFails * 8 - consultingAudit.warningCount * 8));
    const proTags: string[] = [];
    if (consultingAudit.metrics.latestUtilizationPct !== undefined) {
      proTags.push(`Util ${(consultingAudit.metrics.latestUtilizationPct * 100).toFixed(1)}%`);
    }
    if (consultingAudit.metrics.latestRealizedBillRate !== undefined) {
      const brCcy = consultingAudit.metrics.latestRealizedBillRateCurrency ?? consultingAudit.currency;
      proTags.push(`Bill ${formatProUnitMoney(consultingAudit.metrics.latestRealizedBillRate, brCcy)}/hr`);
    }
    if (consultingAudit.metrics.latestBookToBill !== undefined) {
      proTags.push(`B2B ${consultingAudit.metrics.latestBookToBill.toFixed(2)}x`);
    }
    if (consultingAudit.metrics.latestAttritionRatePct !== undefined) {
      proTags.push(`Attr ${(consultingAudit.metrics.latestAttritionRatePct * 100).toFixed(1)}%`);
    }
    pillars.push({
      id: "STAFFING_CONSULTING_PRO",
      name: "Consulting, IT Services & Staffing",
      status: consultingAudit.overallStatus,
      score: proScore,
      weight: 1,
      passCount: consultingAudit.passCount,
      warningCount: consultingAudit.warningCount,
      failCount: consultingAudit.failCount,
      headline: `${consultingAudit.metrics.standardLabel} (${consultingAudit.metrics.periodCount} periods${proTags.length > 0 ? ` · ${proTags.join(" · ")}` : ""}): ${consultingAudit.passCount} Pass · ${consultingAudit.warningCount} Warn · ${consultingAudit.failCount} Fail`,
    });
    for (const c of consultingAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingProDerived(c);
        pushFlag("STAFFING_CONSULTING_PRO", "Consulting, IT Services & Staffing", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("STAFFING_CONSULTING_PRO", "Consulting, IT Services & Staffing", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "STAFFING_CONSULTING_PRO",
      name: "Consulting, IT Services & Staffing",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Professional Services, IT Consulting or Staffing (Utilization, Bill/Pay Rate, Headcount Rollforward, Attrition or Book-to-Bill) schedule detected.",
    });
  }

  // ── Pillar 55: Institutional Waste Management, Environmental Services & Circular Recycling (Weight 1 — v8.4.0; 38×2% + 24×1% = 100%) ──
  const wasteAudit = runWasteEnvAudit(input, { materiality: safeMateriality });
  if (wasteAudit.overallStatus !== "INCOMPLETE") {
    for (const w of wasteAudit.warnings) addWarning(w);
    const wFails = wasteAudit.checks.filter((c) => c.status === "FAIL");
    const wSchedByKey = new Map(wasteAudit.schedule.map((s) => [`${s.sheet}|${s.period}`, s]));
    // RT74-08: Exact numeric-substitution cascade dedup — never suppress independent breaks & catch Total Revenue -> GP/GM/EBITDA cascades!
    const isCascadingWasteDerived = (c: (typeof wFails)[number]): boolean => {
      const sched = wSchedByKey.get(`${c.sheet}|${c.period}`);
      if (c.accountKey === "WASTE_REPORTED_GROWTH_PROOF" && sched && typeof c.actual === "number") {
        const orgFail = wFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WASTE_ORGANIC_GROWTH_PROOF");
        if (orgFail && typeof orgFail.expected === "number") {
          const impRep = orgFail.expected + (sched.acquisitionsPct ?? 0) + (sched.commodityFuelPct ?? 0) + (sched.fxGrowthPct ?? 0);
          if (Math.abs(c.actual - impRep) <= 0.003) return true;
        }
      }
      if (c.accountKey === "WASTE_REV_MIX_PROOF" && sched && typeof c.actual === "number" && typeof c.expected === "number") {
        const subFails = wFails.filter(
          (o) =>
            o.sheet === c.sheet &&
            o.period === c.period &&
            (o.accountKey === "WASTE_LANDFILL_REV_PROOF" || o.accountKey === "WASTE_ROUTE_REV_PROOF" || o.accountKey === "WASTE_RECYCLING_REV_PROOF") &&
            typeof o.expected === "number" &&
            typeof o.actual === "number",
        );
        if (subFails.length > 0) {
          const adjustedSum = c.expected + subFails.reduce((acc, o) => acc + ((o.expected as number) - (o.actual as number)), 0);
          if (Math.abs(c.actual - adjustedSum) <= Math.max(sched.moneyTol, 0.005 * Math.abs(adjustedSum))) return true;
        }
      }
      if (c.accountKey === "WASTE_CLOSURE_CARRYFORWARD_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = wFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "WASTE_CLOSURE_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          if (Math.abs(c.actual - rfFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(rfFail.expected))) return true;
        }
      }
      const mixFail = wFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WASTE_REV_MIX_PROOF");
      if (mixFail && typeof mixFail.expected === "number" && mixFail.expected > 0 && sched && typeof c.actual === "number") {
        const impRev = mixFail.expected;
        if (c.accountKey === "WASTE_GROSS_PROFIT_PROOF" && sched.operatingCosts !== undefined) {
          const impGp = impRev - Math.abs(sched.operatingCosts);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "WASTE_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / impRev) <= 0.005) return true;
        } else if (c.accountKey === "WASTE_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / impRev) <= 0.005) return true;
        }
      }
      if (c.accountKey === "WASTE_GROSS_MARGIN_PROOF") {
        const gpFail = wFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WASTE_GROSS_PROFIT_PROOF");
        if (gpFail && typeof gpFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
      }
      if (c.accountKey === "WASTE_FCF_CONV_PROOF") {
        const fcfFail = wFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "WASTE_FCF_PROOF");
        if (fcfFail && typeof fcfFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
          if (Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
        }
      }
      return false;
    };
    const wIndepFails = wFails.filter((c) => !isCascadingWasteDerived(c)).length;
    const wDerivedFails = wFails.length - wIndepFails;
    const wScore = Math.max(0, Math.round(100 - wIndepFails * 25 - wDerivedFails * 8 - wasteAudit.warningCount * 8));
    const wTags: string[] = [];
    if (wasteAudit.metrics.latestCorePricePct !== undefined) wTags.push(`Price ${(wasteAudit.metrics.latestCorePricePct * 100).toFixed(1)}%`);
    if (wasteAudit.metrics.latestTippingFee !== undefined) {
      const tCcy = wasteAudit.metrics.latestTippingFeeCurrency ?? wasteAudit.currency;
      wTags.push(`Tip ${formatWasteUnitMoney(wasteAudit.metrics.latestTippingFee, tCcy)}/t`);
    }
    if (wasteAudit.metrics.latestInternalizationPct !== undefined) wTags.push(`Int ${(wasteAudit.metrics.latestInternalizationPct * 100).toFixed(1)}%`);
    if (wasteAudit.metrics.latestEbitdaMarginPct !== undefined) wTags.push(`EBITDA ${(wasteAudit.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "WASTE_ENV_CIRCULAR",
      name: "Waste, Landfills & Recycling",
      status: wasteAudit.overallStatus,
      score: wScore,
      weight: 1,
      passCount: wasteAudit.passCount,
      warningCount: wasteAudit.warningCount,
      failCount: wasteAudit.failCount,
      headline: `${wasteAudit.metrics.standardLabel} (${wasteAudit.metrics.periodCount} periods${wTags.length > 0 ? ` · ${wTags.join(" · ")}` : ""}): ${wasteAudit.passCount} Pass · ${wasteAudit.warningCount} Warn · ${wasteAudit.failCount} Fail`,
    });
    for (const c of wasteAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingWasteDerived(c);
        pushFlag("WASTE_ENV_CIRCULAR", "Waste, Landfills & Recycling", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("WASTE_ENV_CIRCULAR", "Waste, Landfills & Recycling", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "WASTE_ENV_CIRCULAR",
      name: "Waste, Landfills & Recycling",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Waste Management, Landfill Tipping/Airspace, Internalization, Recycling Commodity or Closure ARO schedule detected.",
    });
  }

  // ── Pillar 56: Institutional EdTech, Higher Education, For-Profit Schools & Online Learning (Weight 1 — v8.5.0) ──
  const edtechAudit = runEdtechEduAudit(input, { materiality: safeMateriality });
  if (edtechAudit.overallStatus !== "INCOMPLETE") {
    for (const w of edtechAudit.warnings) addWarning(w);
    const eduFails = edtechAudit.checks.filter((c) => c.status === "FAIL");
    const eduSchedByKey = new Map(edtechAudit.schedule.map((s) => [`${s.sheet}|${s.period}`, s]));
    const isCascadingEduDerived = (c: (typeof eduFails)[number]): boolean => {
      const sched = eduSchedByKey.get(`${c.sheet}|${c.period}`);
      const rpsMatches = (actualRps: number, revVal: number, denomCands: number[]): boolean => {
        const annF = sched && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        for (const d of denomCands) {
          if (d <= 0) continue;
          const raw = revVal / d;
          for (const exp of annF !== 1 ? [raw, raw * annF] : [raw]) {
            if (Math.abs(actualRps - exp) <= Math.max(50, 0.01 * Math.abs(exp))) return true;
          }
        }
        return false;
      };
      if (c.accountKey === "EDU_ENROLL_CARRYFORWARD_PROOF" && typeof c.actual === "number") {
        const rfFail = eduFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "EDU_ENROLL_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          const cTol = Math.max(1, 0.005 * Math.abs(rfFail.expected));
          if (Math.abs(c.actual - rfFail.expected) <= cTol) return true;
        }
      }
      if (c.accountKey === "EDU_REV_PER_STUDENT_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = eduFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "EDU_ENROLL_ROLLFORWARD_PROOF");
        const revForRps = sched.totalRevenue ?? sched.subscriptionRevenue;
        if (rfFail && typeof rfFail.expected === "number" && rfFail.expected > 0 && revForRps !== undefined) {
          const denoms = [rfFail.expected];
          if (sched.begEnrollments !== undefined && sched.begEnrollments + rfFail.expected > 0) {
            denoms.push((sched.begEnrollments + rfFail.expected) / 2);
          }
          if (rpsMatches(c.actual, revForRps, denoms)) return true;
        }
      }
      const subFail = eduFails.find(
        (o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "EDU_SUB_REV_PROOF" && typeof o.expected === "number" && typeof o.actual === "number",
      );
      if (c.accountKey === "EDU_REV_MIX_PROOF" && sched && typeof c.actual === "number" && typeof c.expected === "number") {
        if (subFail) {
          const adjSum = c.expected + ((subFail.expected as number) - (subFail.actual as number));
          if (Math.abs(c.actual - adjSum) <= Math.max(sched.moneyTol, 0.005 * Math.abs(adjSum))) return true;
        }
      }
      const mixFail = eduFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "EDU_REV_MIX_PROOF");
      const impRevCandidates: number[] = [];
      if (mixFail && typeof mixFail.expected === "number" && mixFail.expected > 0) impRevCandidates.push(mixFail.expected);
      if (subFail && typeof subFail.expected === "number" && typeof subFail.actual === "number" && sched) {
        if (sched.totalRevenue !== undefined) {
          const propRev = sched.totalRevenue + (subFail.expected - subFail.actual);
          if (propRev > 0) impRevCandidates.push(propRev);
        } else if (subFail.expected > 0) {
          impRevCandidates.push(subFail.expected);
        }
      }
      if (impRevCandidates.length > 0 && sched && typeof c.actual === "number") {
        for (const impRev of impRevCandidates) {
          if (c.accountKey === "EDU_REV_PER_STUDENT_PROOF") {
            const denoms: number[] = [];
            if (sched.endEnrollments && sched.endEnrollments > 0) denoms.push(sched.endEnrollments);
            if (sched.begEnrollments !== undefined && sched.endEnrollments !== undefined && sched.begEnrollments + sched.endEnrollments > 0) {
              denoms.push((sched.begEnrollments + sched.endEnrollments) / 2);
            }
            if (rpsMatches(c.actual, impRev, denoms)) return true;
          } else if (c.accountKey === "EDU_REV_SHARE_PROOF" && sched.instructorPayouts !== undefined) {
            if (Math.abs(c.actual - Math.abs(sched.instructorPayouts) / impRev) <= 0.005) return true;
          } else if (c.accountKey === "EDU_TITLE_IV_PCT_PROOF" && sched.titleIvRevenue !== undefined) {
            if (Math.abs(c.actual - sched.titleIvRevenue / impRev) <= 0.005) return true;
          } else if (c.accountKey === "EDU_SM_INTENSITY_PROOF" && sched.salesMarketing !== undefined) {
            if (Math.abs(c.actual - Math.abs(sched.salesMarketing) / impRev) <= 0.005) return true;
          } else if (c.accountKey === "EDU_GROSS_PROFIT_PROOF" && sched.costOfRevenue !== undefined) {
            const impGp = impRev - Math.abs(sched.costOfRevenue);
            if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
          } else if (c.accountKey === "EDU_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
            if (Math.abs(c.actual - sched.grossProfit / impRev) <= 0.005) return true;
          } else if (c.accountKey === "EDU_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
            if (Math.abs(c.actual - sched.adjEbitda / impRev) <= 0.005) return true;
          }
        }
      }
      if (c.accountKey === "EDU_GROSS_MARGIN_PROOF") {
        const gpFail = eduFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "EDU_GROSS_PROFIT_PROOF");
        if (gpFail && typeof gpFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
      }
      return false;
    };
    const eduIndepFails = eduFails.filter((c) => !isCascadingEduDerived(c)).length;
    const eduDerivedFails = eduFails.length - eduIndepFails;
    const eduScore = Math.max(0, Math.round(100 - eduIndepFails * 25 - eduDerivedFails * 8 - edtechAudit.warningCount * 8));
    const eduTags: string[] = [];
    if (edtechAudit.metrics.latestDauMauPct !== undefined) eduTags.push(`DAU/MAU ${(edtechAudit.metrics.latestDauMauPct * 100).toFixed(1)}%`);
    if (edtechAudit.metrics.latestRetentionPct !== undefined) eduTags.push(`Ret ${(edtechAudit.metrics.latestRetentionPct * 100).toFixed(1)}%`);
    if (edtechAudit.metrics.latestRevPerStudent !== undefined) {
      const rCcy = edtechAudit.metrics.latestRevPerStudentCurrency ?? edtechAudit.currency;
      eduTags.push(`Rev/Stu ${formatEduUnitMoney(edtechAudit.metrics.latestRevPerStudent, rCcy)}`);
    }
    if (edtechAudit.metrics.latestTitleIvPct !== undefined) eduTags.push(`TitleIV ${(edtechAudit.metrics.latestTitleIvPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "EDTECH_HIGHER_ED",
      name: "EdTech & Higher Education",
      status: edtechAudit.overallStatus,
      score: eduScore,
      weight: 1,
      passCount: edtechAudit.passCount,
      warningCount: edtechAudit.warningCount,
      failCount: edtechAudit.failCount,
      headline: `${edtechAudit.metrics.standardLabel} (${edtechAudit.metrics.periodCount} periods${eduTags.length > 0 ? ` · ${eduTags.join(" · ")}` : ""}): ${edtechAudit.passCount} Pass · ${edtechAudit.warningCount} Warn · ${edtechAudit.failCount} Fail`,
    });
    for (const c of edtechAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingEduDerived(c);
        pushFlag("EDTECH_HIGHER_ED", "EdTech & Higher Education", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("EDTECH_HIGHER_ED", "EdTech & Higher Education", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EDTECH_HIGHER_ED",
      name: "EdTech & Higher Education",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No EdTech (DAU/MAU, Paid Conversion, ARPU), Higher-Education Enrollment Rollforward, Student Retention or Title IV 90/10 schedule detected.",
    });
  }

  // ── Pillar 57: Institutional Cybersecurity, Cloud Infrastructure (IaaS/PaaS) & Consumption-Metered AI Platforms (Weight 1 — v8.6.0; 36×2% + 28×1% = 100%) ──
  const cloudAudit = runCloudCyberAiAudit(input, { materiality: safeMateriality });
  if (cloudAudit.overallStatus !== "INCOMPLETE") {
    for (const w of cloudAudit.warnings) addWarning(w);
    const cldFails = cloudAudit.checks.filter((c) => c.status === "FAIL");
    const cldSchedByKey = new Map(cloudAudit.schedule.map((s) => [`${s.sheet}|${s.period}`, s]));
    const isCascadingCloudDerived = (c: (typeof cldFails)[number]): boolean => {
      const sched = cldSchedByKey.get(`${c.sheet}|${c.period}`);
      const consFail = cldFails.find(
        (o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_CONSUMPTION_REV_PROOF" && typeof o.expected === "number" && typeof o.actual === "number",
      );
      if (c.accountKey === "CLD_REV_MIX_PROOF" && sched && typeof c.actual === "number" && typeof c.expected === "number") {
        if (consFail) {
          const adjSum = c.expected + ((consFail.expected as number) - (consFail.actual as number));
          if (Math.abs(c.actual - adjSum) <= Math.max(sched.moneyTol, 0.005 * Math.abs(adjSum))) return true;
        }
      }
      if (c.accountKey === "CLD_RPO_CARRYFORWARD_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = cldFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "CLD_RPO_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          if (Math.abs(c.actual - rfFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(rfFail.expected))) return true;
        }
      }
      if (c.accountKey === "CLD_CRPO_MIX_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = cldFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_RPO_ROLLFORWARD_PROOF");
        if (rfFail && typeof rfFail.expected === "number" && rfFail.expected > 0 && sched.crpo !== undefined) {
          if (Math.abs(c.actual - sched.crpo / rfFail.expected) <= 0.005) return true;
        }
      }
      const mixFail = cldFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_REV_MIX_PROOF");
      const impRevCands: number[] = [];
      if (mixFail && typeof mixFail.expected === "number" && mixFail.expected > 0) impRevCands.push(mixFail.expected);
      if (consFail && typeof consFail.expected === "number" && typeof consFail.actual === "number" && sched) {
        if (sched.totalRevenue !== undefined) {
          const propRev = sched.totalRevenue + (consFail.expected - consFail.actual);
          if (propRev > 0) impRevCands.push(propRev);
        } else if (consFail.expected > 0) {
          impRevCands.push(consFail.expected);
        }
      }
      if (impRevCands.length > 0 && sched && typeof c.actual === "number") {
        for (const impRev of impRevCands) {
          if (c.accountKey === "CLD_RPO_ROLLFORWARD_PROOF" && sched.begRpo !== undefined && sched.rpoBookings !== undefined) {
            const impEnd = sched.begRpo + sched.rpoBookings - impRev;
            if (Math.abs(c.actual - impEnd) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEnd))) return true;
          } else if (c.accountKey === "CLD_CRPO_COVERAGE_PROOF" && sched.crpo !== undefined) {
            const impAnn = impRev * (12 / Math.max(1, sched.monthsInPeriod));
            if (Math.abs(c.actual - sched.crpo / impAnn) <= 0.03) return true;
          } else if (c.accountKey === "CLD_HOSTING_INTENSITY_PROOF" && sched.hostingGpuCogs !== undefined) {
            if (Math.abs(c.actual - Math.abs(sched.hostingGpuCogs) / impRev) <= 0.005) return true;
          } else if (c.accountKey === "CLD_GROSS_PROFIT_PROOF" && sched.costOfRevenue !== undefined) {
            const impGp = impRev - Math.abs(sched.costOfRevenue);
            if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
          } else if (c.accountKey === "CLD_GROSS_MARGIN_PROOF") {
            if (sched.grossProfit !== undefined && Math.abs(c.actual - sched.grossProfit / impRev) <= 0.005) return true;
            if (sched.costOfRevenue !== undefined && Math.abs(c.actual - (impRev - Math.abs(sched.costOfRevenue)) / impRev) <= 0.005) return true;
          } else if (c.accountKey === "CLD_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
            if (Math.abs(c.actual - sched.fcf / impRev) <= 0.005) return true;
          } else if (c.accountKey === "CLD_RULE_OF_40_PROOF" && sched.revenueGrowthPct !== undefined) {
            if (sched.fcf !== undefined && Math.abs(c.actual - (sched.revenueGrowthPct + sched.fcf / impRev)) <= 0.005) return true;
            if (sched.operatingIncome !== undefined && Math.abs(c.actual - (sched.revenueGrowthPct + sched.operatingIncome / impRev)) <= 0.005) return true;
          }
        }
      }
      if (c.accountKey === "CLD_GROSS_MARGIN_PROOF") {
        const gpFail = cldFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_GROSS_PROFIT_PROOF");
        if (gpFail && typeof gpFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
      }
      const fcfFail = cldFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_FCF_PROOF");
      if (c.accountKey === "CLD_FCF_MARGIN_PROOF" && fcfFail && typeof fcfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (c.accountKey === "CLD_RULE_OF_40_PROOF" && sched?.revenueGrowthPct !== undefined && typeof c.actual === "number") {
        const fcfMFail = cldFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "CLD_FCF_MARGIN_PROOF");
        if (fcfMFail && typeof fcfMFail.expected === "number" && Math.abs(c.actual - (sched.revenueGrowthPct + fcfMFail.expected)) <= 0.005) return true;
        if (fcfFail && typeof fcfFail.expected === "number" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - (sched.revenueGrowthPct + fcfFail.expected / sched.totalRevenue)) <= 0.005) return true;
        }
      }
      return false;
    };
    const cldIndepFails = cldFails.filter((c) => !isCascadingCloudDerived(c)).length;
    const cldDerivedFails = cldFails.length - cldIndepFails;
    const cldScore = Math.max(0, Math.round(100 - cldIndepFails * 25 - cldDerivedFails * 8 - cloudAudit.warningCount * 8));
    const cldTags: string[] = [];
    if (cloudAudit.metrics.latestRuleOf40Pct !== undefined) cldTags.push(`R40 ${(cloudAudit.metrics.latestRuleOf40Pct * 100).toFixed(1)}%`);
    if (cloudAudit.metrics.latestCrpoCoverage !== undefined) cldTags.push(`cRPO ${cloudAudit.metrics.latestCrpoCoverage.toFixed(2)}x`);
    if (cloudAudit.metrics.latestGrossMarginPct !== undefined) cldTags.push(`GM ${(cloudAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (cloudAudit.metrics.latestMultiModulePct !== undefined) cldTags.push(`MultiMod ${(cloudAudit.metrics.latestMultiModulePct * 100).toFixed(1)}%`);
    pillars.push({
      id: "CLOUD_CYBER_AI",
      name: "Cloud, Cyber & Consumption AI",
      status: cloudAudit.overallStatus,
      score: cldScore,
      weight: 1,
      passCount: cloudAudit.passCount,
      warningCount: cloudAudit.warningCount,
      failCount: cloudAudit.failCount,
      headline: `${cloudAudit.metrics.standardLabel} (${cloudAudit.metrics.periodCount} periods${cldTags.length > 0 ? ` · ${cldTags.join(" · ")}` : ""}): ${cloudAudit.passCount} Pass · ${cloudAudit.warningCount} Warn · ${cloudAudit.failCount} Fail`,
    });
    for (const c of cloudAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingCloudDerived(c);
        pushFlag("CLOUD_CYBER_AI", "Cloud, Cyber & Consumption AI", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CLOUD_CYBER_AI", "Cloud, Cyber & Consumption AI", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CLOUD_CYBER_AI",
      name: "Cloud, Cyber & Consumption AI",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Cybersecurity, Cloud Infrastructure (IaaS/PaaS) or Consumption-Metered AI (Compute Credits, RPO/cRPO, Multi-Module, GPU Hosting COGS or Rule of 40) schedule detected.",
    });
  }

  // ── Pillar 58: Institutional Consumer Lending, BNPL, Specialty Finance & Credit Card Issuers (Weight 1 — HISTORIC v8.7.0; 35×2% + 30×1% = 100%) ──
  const lendingAudit = runConsumerLendingAudit(input, { materiality: safeMateriality });
  if (lendingAudit.overallStatus !== "INCOMPLETE") {
    for (const w of lendingAudit.warnings) addWarning(w);
    const lFails = lendingAudit.checks.filter((c) => c.status === "FAIL");
    const lSchedByKey = new Map(lendingAudit.schedule.map((s) => [`${s.sheet}|${s.period}`, s]));
    const isCascadingLendDerived = (c: (typeof lFails)[number]): boolean => {
      const sched = lSchedByKey.get(`${c.sheet}|${c.period}`);
      const annF = sched ? 12 / Math.max(1, sched.monthsInPeriod) : 1;
      if (c.accountKey === "LEND_LOAN_CARRYFORWARD_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = lFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "LEND_LOAN_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          if (Math.abs(c.actual - rfFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(rfFail.expected))) return true;
        }
      }
      const rfFail = lFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "LEND_LOAN_ROLLFORWARD_PROOF");
      if (rfFail && typeof rfFail.expected === "number" && rfFail.expected > 0 && sched && typeof c.actual === "number") {
        const impEnd = rfFail.expected;
        const impDenoms = [impEnd];
        if (sched.begLoans !== undefined && sched.begLoans + impEnd > 0) impDenoms.push((sched.begLoans + impEnd) / 2);
        if (c.accountKey === "LEND_DELINQ_30_PROOF" && sched.delinq30Loans !== undefined) {
          if (Math.abs(c.actual - sched.delinq30Loans / impEnd) <= 0.005) return true;
        } else if (c.accountKey === "LEND_CECL_COVERAGE_PROOF" && sched.ceclAllowance !== undefined) {
          if (Math.abs(c.actual - sched.ceclAllowance / impEnd) <= 0.005) return true;
        } else if (c.accountKey === "LEND_PORTFOLIO_YIELD_PROOF" && sched.interestFeeIncome !== undefined) {
          if (impDenoms.some((d) => Math.abs((c.actual as number) - (sched.interestFeeIncome! * annF) / d) <= 0.005)) return true;
        } else if (c.accountKey === "LEND_NCO_RATE_PROOF" && sched.netChargeOffs !== undefined) {
          if (impDenoms.some((d) => Math.abs((c.actual as number) - (sched.netChargeOffs! * annF) / d) <= 0.005)) return true;
        }
      }
      const ncoBridgeFail = lFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "LEND_NCO_BRIDGE_PROOF");
      if (ncoBridgeFail && typeof ncoBridgeFail.expected === "number" && ncoBridgeFail.expected > 0 && sched && typeof c.actual === "number") {
        const impNco = ncoBridgeFail.expected;
        if (c.accountKey === "LEND_RESERVE_TO_NCO_PROOF" && sched.ceclAllowance !== undefined) {
          if (Math.abs(c.actual - sched.ceclAllowance / (impNco * annF)) <= 0.05) return true;
        } else if (c.accountKey === "LEND_NCO_RATE_PROOF") {
          const denoms: number[] = [];
          if (sched.avgLoans && sched.avgLoans > 0) denoms.push(sched.avgLoans);
          if (sched.begLoans !== undefined && sched.endLoans !== undefined && sched.begLoans + sched.endLoans > 0) denoms.push((sched.begLoans + sched.endLoans) / 2);
          if (sched.endLoans && sched.endLoans > 0) denoms.push(sched.endLoans);
          if (denoms.some((d) => Math.abs((c.actual as number) - (impNco * annF) / d) <= 0.005)) return true;
        }
      }
      if (c.accountKey === "LEND_RISK_ADJ_MARGIN_PROOF" && sched && typeof c.actual === "number") {
        const yFail = lFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "LEND_PORTFOLIO_YIELD_PROOF");
        const cFail = lFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "LEND_COF_PROOF");
        const nFail = lFails.find((o) => o.sheet === c.sheet && o.period === c.period && o.accountKey === "LEND_NCO_RATE_PROOF");
        // RT77-11: Propagate implied Yield/NCO from LEND_NCO_BRIDGE_PROOF and LEND_LOAN_ROLLFORWARD_PROOF even when intermediate % rows are absent!
        if (yFail || cFail || nFail || ncoBridgeFail || rfFail) {
          const impDenoms: number[] = [];
          if (rfFail && typeof rfFail.expected === "number" && rfFail.expected > 0) {
            impDenoms.push(rfFail.expected);
            if (sched.begLoans !== undefined && sched.begLoans + rfFail.expected > 0) impDenoms.push((sched.begLoans + rfFail.expected) / 2);
          }
          const baseDenoms: number[] = [...impDenoms];
          if (sched.avgLoans && sched.avgLoans > 0) baseDenoms.push(sched.avgLoans);
          if (sched.begLoans !== undefined && sched.endLoans !== undefined && sched.begLoans + sched.endLoans > 0) {
            baseDenoms.push((sched.begLoans + sched.endLoans) / 2);
          }
          if (sched.endLoans && sched.endLoans > 0) baseDenoms.push(sched.endLoans);

          const impYCands: number[] = [];
          if (typeof yFail?.expected === "number") impYCands.push(yFail.expected);
          if (sched.interestFeeIncome !== undefined) {
            for (const d of impDenoms) impYCands.push((sched.interestFeeIncome * annF) / d);
          }
          if (sched.portfolioYieldPct !== undefined) impYCands.push(sched.portfolioYieldPct);

          const impCCands: number[] = [];
          if (typeof cFail?.expected === "number") impCCands.push(cFail.expected);
          if (sched.costOfFundsPct !== undefined) impCCands.push(sched.costOfFundsPct);

          const impNCands: number[] = [];
          if (typeof nFail?.expected === "number") impNCands.push(nFail.expected);
          if (ncoBridgeFail && typeof ncoBridgeFail.expected === "number" && ncoBridgeFail.expected >= 0) {
            for (const d of baseDenoms) impNCands.push((ncoBridgeFail.expected * annF) / d);
          }
          if (sched.netChargeOffs !== undefined) {
            for (const d of impDenoms) impNCands.push((sched.netChargeOffs * annF) / d);
          }
          if (sched.ncoRatePct !== undefined) impNCands.push(sched.ncoRatePct);

          for (const iy of impYCands) {
            for (const ic of impCCands) {
              for (const inc of impNCands) {
                if (Math.abs(c.actual - (iy - ic - inc)) <= 0.005) return true;
              }
            }
          }
        }
      }
      return false;
    };
    const lIndepFails = lFails.filter((c) => !isCascadingLendDerived(c)).length;
    const lDerivedFails = lFails.length - lIndepFails;
    const lScore = Math.max(0, Math.round(100 - lIndepFails * 25 - lDerivedFails * 8 - lendingAudit.warningCount * 8));
    const lTags: string[] = [];
    if (lendingAudit.metrics.latestPortfolioYieldPct !== undefined) lTags.push(`Yield ${(lendingAudit.metrics.latestPortfolioYieldPct * 100).toFixed(1)}%`);
    if (lendingAudit.metrics.latestNcoRatePct !== undefined) lTags.push(`NCO ${(lendingAudit.metrics.latestNcoRatePct * 100).toFixed(2)}%`);
    if (lendingAudit.metrics.latestDelinq30Pct !== undefined) lTags.push(`30+DPD ${(lendingAudit.metrics.latestDelinq30Pct * 100).toFixed(2)}%`);
    if (lendingAudit.metrics.latestRiskAdjMarginPct !== undefined) lTags.push(`RAM ${(lendingAudit.metrics.latestRiskAdjMarginPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "CONSUMER_LENDING_BNPL",
      name: "Consumer Lending, BNPL & Cards",
      status: lendingAudit.overallStatus,
      score: lScore,
      weight: 1,
      passCount: lendingAudit.passCount,
      warningCount: lendingAudit.warningCount,
      failCount: lendingAudit.failCount,
      headline: `${lendingAudit.metrics.standardLabel} (${lendingAudit.metrics.periodCount} periods${lTags.length > 0 ? ` · ${lTags.join(" · ")}` : ""}): ${lendingAudit.passCount} Pass · ${lendingAudit.warningCount} Warn · ${lendingAudit.failCount} Fail`,
    });
    for (const c of lendingAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLendDerived(c);
        pushFlag("CONSUMER_LENDING_BNPL", "Consumer Lending, BNPL & Cards", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CONSUMER_LENDING_BNPL", "Consumer Lending, BNPL & Cards", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CONSUMER_LENDING_BNPL",
      name: "Consumer Lending, BNPL & Cards",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Consumer Lending, BNPL (Originations/MDR), Credit Card Receivables Rollforward, NCO Rate, 30+ DPD Delinquency or Risk-Adjusted Margin schedule detected.",
    });
  }

  // ── Pillar 59: Institutional Data Centers, Colocation, Fiber & Digital Infrastructure (Weight 1 — v8.8.0; 34×2% + 32×1% = 100%) ──
  const dataCenterAudit = runDataCenterInfraAudit(input, { materiality: safeMateriality });
  if (dataCenterAudit.overallStatus !== "INCOMPLETE") {
    for (const w of dataCenterAudit.warnings) addWarning(w);
    const dcFails = dataCenterAudit.checks.filter((c) => c.status === "FAIL");
    // RT78-15: Key by periodColIdx (never duplicate period header string!) & respect usedBundledSiteOpex!
    const dcSchedByKey = new Map(dataCenterAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    const isCascadingDcDerived = (c: (typeof dcFails)[number]): boolean => {
      const sched = dcSchedByKey.get(`${c.sheet}|${c.periodColIdx}`);
      if (c.accountKey === "DC_MW_CARRYFORWARD_PROOF" && typeof c.actual === "number") {
        const mwFail = dcFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "DC_MW_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (mwFail && typeof mwFail.expected === "number") {
          const tol = Math.max(0.1, 0.005 * Math.abs(mwFail.expected));
          if (Math.abs(c.actual - mwFail.expected) <= tol) return true;
        }
      }
      const mwFail = dcFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "DC_MW_ROLLFORWARD_PROOF");
      if (mwFail && typeof mwFail.expected === "number" && mwFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "DC_UTILIZATION_PROOF" && sched.billedItLoadMw !== undefined) {
          if (Math.abs(c.actual - sched.billedItLoadMw / mwFail.expected) <= 0.005) return true;
        }
      }
      const coloFail = dcFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "DC_COLO_REV_PROOF");
      const mixFail = dcFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "DC_REV_MIX_PROOF");
      const noiBridgeFail = dcFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "DC_NOI_BRIDGE_PROOF");
      const impRevs: number[] = [];
      if (mixFail && typeof mixFail.expected === "number" && mixFail.expected > 0) impRevs.push(mixFail.expected);
      if (coloFail && typeof coloFail.expected === "number" && sched) {
        const impMix = coloFail.expected + (sched.interconnectRev ?? 0) + (sched.powerManagedRev ?? 0);
        if (impMix > 0) impRevs.push(impMix);
      }
      const calcNoi = (rev: number): number => {
        const pwr =
          !sched?.usedBundledSiteOpex && sched?.powerExpense !== undefined
            ? sched.powerExpense < 0 && sched.siteOpex !== undefined && sched.siteOpex > 0
              ? sched.powerExpense
              : Math.abs(sched.powerExpense)
            : 0;
        const site = sched?.siteOpex !== undefined ? Math.abs(sched.siteOpex) : 0;
        return rev - pwr - site;
      };
      if (c.accountKey === "DC_REV_MIX_PROOF" && coloFail && typeof coloFail.expected === "number" && sched && typeof c.actual === "number") {
        const impTotal = coloFail.expected + (sched.interconnectRev ?? 0) + (sched.powerManagedRev ?? 0);
        if (Math.abs(c.actual - impTotal) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impTotal))) return true;
      }
      if (impRevs.length > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "DC_INTERCONNECT_PCT_PROOF" && sched.interconnectRev !== undefined) {
          if (impRevs.some((r) => Math.abs((c.actual as number) - sched.interconnectRev! / r) <= 0.005)) return true;
        } else if (c.accountKey === "DC_POWER_COST_PCT_PROOF" && sched.powerExpense !== undefined) {
          if (impRevs.some((r) => Math.abs((c.actual as number) - Math.abs(sched.powerExpense!) / r) <= 0.005)) return true;
        } else if (c.accountKey === "DC_NOI_BRIDGE_PROOF") {
          if (impRevs.some((r) => Math.abs((c.actual as number) - calcNoi(r)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(r)))) return true;
        }
      }
      if (c.accountKey === "DC_NOI_MARGIN_PROOF" && sched && typeof c.actual === "number" && (noiBridgeFail || impRevs.length > 0)) {
        const noiCands: number[] = [];
        if (noiBridgeFail && typeof noiBridgeFail.expected === "number") noiCands.push(noiBridgeFail.expected);
        for (const r of impRevs) noiCands.push(calcNoi(r));
        if (sched.dcNoi !== undefined) noiCands.push(sched.dcNoi);
        const revCands = [...impRevs, ...(sched.totalDcRev && sched.totalDcRev > 0 ? [sched.totalDcRev] : [])];
        for (const n of noiCands) {
          for (const r of revCands) {
            if (r > 0 && Math.abs(c.actual - n / r) <= 0.005) return true;
          }
        }
      }
      return false;
    };
    const dcIndepFails = dcFails.filter((c) => !isCascadingDcDerived(c)).length;
    const dcDerivedFails = dcFails.length - dcIndepFails;
    const dcScore = Math.max(0, Math.round(100 - dcIndepFails * 25 - dcDerivedFails * 8 - dataCenterAudit.warningCount * 8));
    const dcTags: string[] = [];
    if (dataCenterAudit.metrics.latestEndOpMw !== undefined) dcTags.push(`${dataCenterAudit.metrics.latestEndOpMw.toFixed(0)} MW`);
    if (dataCenterAudit.metrics.latestUtilizationPct !== undefined) dcTags.push(`Util ${(dataCenterAudit.metrics.latestUtilizationPct * 100).toFixed(1)}%`);
    if (dataCenterAudit.metrics.latestPue !== undefined) dcTags.push(`PUE ${dataCenterAudit.metrics.latestPue.toFixed(2)}`);
    if (dataCenterAudit.metrics.latestNoiMarginPct !== undefined) dcTags.push(`NOI ${(dataCenterAudit.metrics.latestNoiMarginPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "DATA_CENTER_DIGITAL_INFRA",
      name: "Data Centers & Digital Infra",
      status: dataCenterAudit.overallStatus,
      score: dcScore,
      weight: 1,
      passCount: dataCenterAudit.passCount,
      warningCount: dataCenterAudit.warningCount,
      failCount: dataCenterAudit.failCount,
      headline: `${dataCenterAudit.metrics.standardLabel} (${dataCenterAudit.metrics.periodCount} periods${dcTags.length > 0 ? ` · ${dcTags.join(" · ")}` : ""}): ${dataCenterAudit.passCount} Pass · ${dataCenterAudit.warningCount} Warn · ${dataCenterAudit.failCount} Fail`,
    });
    for (const c of dataCenterAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingDcDerived(c);
        pushFlag("DATA_CENTER_DIGITAL_INFRA", "Data Centers & Digital Infra", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("DATA_CENTER_DIGITAL_INFRA", "Data Centers & Digital Infra", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "DATA_CENTER_DIGITAL_INFRA",
      name: "Data Centers & Digital Infra",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Data Center, Colocation (kW × $/kW-mo), Critical IT Load (MW), PUE, Interconnection Mix or Development Yield on Cost schedule detected.",
    });
  }

  // ── Pillar 60: Institutional Private Credit, 1940 Act BDCs & Direct Lending (Weight 1 — v9.0.0; 32×2% + 36×1% = 100%) ──
  const privateCreditAudit = runPrivateCreditBdcAudit(input, { materiality: safeMateriality });
  if (privateCreditAudit.overallStatus !== "INCOMPLETE") {
    for (const w of privateCreditAudit.warnings) addWarning(w);
    const bFails = privateCreditAudit.checks.filter((c) => c.status === "FAIL");
    const bSchedByKey = new Map(privateCreditAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    const isCascadingBdcDerived = (c: (typeof bFails)[number]): boolean => {
      const sched = bSchedByKey.get(`${c.sheet}|${c.periodColIdx}`);
      if (c.accountKey === "BDC_PORTFOLIO_CARRYFORWARD_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = bFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "BDC_PORTFOLIO_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          if (Math.abs(c.actual - rfFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(rfFail.expected))) return true;
        }
      }
      const rfFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_PORTFOLIO_ROLLFORWARD_PROOF");
      if (rfFail && typeof rfFail.expected === "number" && rfFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "BDC_FV_TO_COST_PROOF" && sched.endPortfolioCost && sched.endPortfolioCost > 0) {
          if (Math.abs(c.actual - rfFail.expected / sched.endPortfolioCost) <= 0.005) return true;
        } else if (c.accountKey === "BDC_NON_ACCRUAL_FV_PROOF" && sched.nonAccrualFv !== undefined && typeof c.expected === "number") {
          const impNaFv = sched.nonAccrualFv / rfFail.expected;
          const tightTol = Math.min(0.0025, Math.max(0.0005, 0.05 * Math.abs(impNaFv)));
          if (Math.abs(c.actual - impNaFv) <= tightTol && Math.abs(c.actual - impNaFv) < Math.abs(c.actual - c.expected)) return true;
        }
      }
      const incFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_INCOME_MIX_PROOF");
      const niiFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_NII_BRIDGE_PROOF");
      const niiPsFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_NII_PS_PROOF");
      const navPsFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_NAV_PS_PROOF");
      const dteFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_DEBT_TO_EQUITY_PROOF");
      const fvCostFail = bFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "BDC_FV_TO_COST_PROOF");
      // RT79-07: use signed effectiveTotalExpenses instead of Math.abs(...)
      const schedExp =
        sched?.effectiveTotalExpenses ??
        ((sched?.interestFinancingExp ?? 0) + (sched?.mgmtIncentiveFees ?? 0) + (sched?.otherOpex ?? 0));
      if (incFail && typeof incFail.expected === "number" && incFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "BDC_PIK_PCT_PROOF" && sched.pikInterestInc !== undefined) {
          if (Math.abs(c.actual - sched.pikInterestInc / incFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "BDC_NII_BRIDGE_PROOF") {
          const impNii = incFail.expected - schedExp;
          if (Math.abs(c.actual - impNii) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impNii))) return true;
        }
      }
      if (c.accountKey === "BDC_NII_PS_PROOF" && sched && typeof c.actual === "number") {
        const sh = sched.weightedAvgShares ?? sched.endingShares;
        const niiCands: number[] = [];
        if (niiFail && typeof niiFail.expected === "number") niiCands.push(niiFail.expected);
        if (incFail && typeof incFail.expected === "number") niiCands.push(incFail.expected - schedExp);
        if (sh && sh > 0 && niiCands.some((n) => Math.abs((c.actual as number) - n / sh) <= Math.max(0.02, 0.005 * Math.abs(n / sh)))) {
          return true;
        }
        // RT79-12: shared Ending Shares root cause (when NII/sh fell back to endingShares and NAV/sh also failed on endingShares)
        if (!sched.weightedAvgShares && navPsFail && sched.totalNav && sched.navPerShare && sched.navPerShare > 0 && sched.nii !== undefined) {
          const impEndSh = sched.totalNav / sched.navPerShare;
          if (impEndSh > 0 && Math.abs(c.actual - sched.nii / impEndSh) <= Math.max(0.02, 0.005 * Math.abs(sched.nii / impEndSh))) return true;
        }
      }
      if (c.accountKey === "BDC_DIV_COVERAGE_PROOF" && sched && sched.divPerShare && sched.divPerShare > 0 && typeof c.actual === "number") {
        const sh = sched.weightedAvgShares ?? sched.endingShares;
        const psCands: number[] = [];
        if (niiPsFail && typeof niiPsFail.expected === "number") psCands.push(niiPsFail.expected);
        if (sh && sh > 0 && niiFail && typeof niiFail.expected === "number") psCands.push(niiFail.expected / sh);
        if (psCands.some((p) => Math.abs((c.actual as number) - p / sched.divPerShare!) <= 0.01)) return true;
      }
      // RT79-12: shared Total Debt root cause (Debt-to-Equity -> 1940 Act Asset Coverage: AssetCov = 1 + 1/DTE)
      if (c.accountKey === "BDC_ASSET_COVERAGE_PROOF" && dteFail && sched && typeof c.actual === "number") {
        if (sched.debtToEquity && sched.debtToEquity > 0) {
          const impAcFromDte = 1 + 1 / sched.debtToEquity;
          if (Math.abs(c.actual - impAcFromDte) <= 0.015) return true;
        }
      }
      // RT79-12: shared Total NAV root cause (NAV/Share -> Debt-to-Equity & 1940 Act Asset Coverage)
      if (navPsFail && sched && sched.navPerShare && sched.navPerShare > 0 && typeof c.actual === "number") {
        const navSh = sched.endingShares ?? sched.weightedAvgShares;
        if (navSh && navSh > 0 && sched.totalDebt && sched.totalDebt > 0) {
          const impNav = sched.navPerShare * navSh;
          if (c.accountKey === "BDC_DEBT_TO_EQUITY_PROOF" && Math.abs(c.actual - sched.totalDebt / impNav) <= 0.025) return true;
          if (c.accountKey === "BDC_ASSET_COVERAGE_PROOF" && Math.abs(c.actual - (impNav + sched.totalDebt) / sched.totalDebt) <= 0.015) return true;
        }
      }
      // RT79-12: shared Ending Portfolio Cost root cause (FV/Cost -> Non-Accrual Cost %)
      if (c.accountKey === "BDC_NON_ACCRUAL_COST_PROOF" && fvCostFail && sched && sched.endPortfolioFv && sched.fvToCostPct && sched.fvToCostPct > 0 && sched.nonAccrualCost !== undefined && typeof c.actual === "number" && typeof c.expected === "number") {
        const impCost = sched.endPortfolioFv / sched.fvToCostPct;
        const impNaCost = sched.nonAccrualCost / impCost;
        const tightTol = Math.min(0.0025, Math.max(0.0005, 0.05 * Math.abs(impNaCost)));
        if (Math.abs(c.actual - impNaCost) <= tightTol && Math.abs(c.actual - impNaCost) < Math.abs(c.actual - c.expected)) return true;
      }
      return false;
    };
    const bIndepFails = bFails.filter((c) => !isCascadingBdcDerived(c)).length;
    const bDerivedFails = bFails.length - bIndepFails;
    const bScore = Math.max(0, Math.round(100 - bIndepFails * 25 - bDerivedFails * 8 - privateCreditAudit.warningCount * 8));
    const bTags: string[] = [];
    if (privateCreditAudit.metrics.latestPikSharePct !== undefined) bTags.push(`PIK ${(privateCreditAudit.metrics.latestPikSharePct * 100).toFixed(1)}%`);
    if (privateCreditAudit.metrics.latestDivCoveragePct !== undefined) bTags.push(`DivCov ${(privateCreditAudit.metrics.latestDivCoveragePct * 100).toFixed(0)}%`);
    if (privateCreditAudit.metrics.latestDebtToEquity !== undefined) bTags.push(`D/E ${privateCreditAudit.metrics.latestDebtToEquity.toFixed(2)}x`);
    if (privateCreditAudit.metrics.latestAssetCoveragePct !== undefined) bTags.push(`1940Act ${(privateCreditAudit.metrics.latestAssetCoveragePct * 100).toFixed(0)}%`);
    pillars.push({
      id: "PRIVATE_CREDIT_BDC",
      name: "Private Credit & 1940 Act BDCs",
      status: privateCreditAudit.overallStatus,
      score: bScore,
      weight: 1,
      passCount: privateCreditAudit.passCount,
      warningCount: privateCreditAudit.warningCount,
      failCount: privateCreditAudit.failCount,
      headline: `${privateCreditAudit.metrics.standardLabel} (${privateCreditAudit.metrics.periodCount} periods${bTags.length > 0 ? ` · ${bTags.join(" · ")}` : ""}): ${privateCreditAudit.passCount} Pass · ${privateCreditAudit.warningCount} Warn · ${privateCreditAudit.failCount} Fail`,
    });
    for (const c of privateCreditAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingBdcDerived(c);
        pushFlag("PRIVATE_CREDIT_BDC", "Private Credit & 1940 Act BDCs", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("PRIVATE_CREDIT_BDC", "Private Credit & 1940 Act BDCs", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PRIVATE_CREDIT_BDC",
      name: "Private Credit & 1940 Act BDCs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Private Credit, 1940 Act BDC (PIK Income %, NII Dividend Coverage, Non-Accrual Cost/FV, NAV/Share or Asset Coverage) schedule detected.",
    });
  }

  // ── Pillar 61: Institutional Clean Energy, Renewables, BESS Battery Storage & IRA Tax Credits Audit (Weight 1 — 32×2% + 36×1% = 100%) ──
  const cleanEnergyAudit = runCleanEnergyAudit(input, { materiality: safeMateriality });
  if (cleanEnergyAudit.overallStatus !== "INCOMPLETE") {
    for (const w of cleanEnergyAudit.warnings) addWarning(w);
    const ceFails = cleanEnergyAudit.checks.filter((c) => c.status === "FAIL");
    const ceSchedByKey = new Map(cleanEnergyAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    const isCascadingCeDerived = (c: (typeof ceFails)[number]): boolean => {
      const sched = ceSchedByKey.get(`${c.sheet}|${c.periodColIdx}`);
      if (c.accountKey === "CE_CAPACITY_CARRYFORWARD_PROOF" && typeof c.actual === "number") {
        const rfFail = ceFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "CE_CAPACITY_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          if (Math.abs(c.actual - rfFail.expected) <= Math.max(1, 0.005 * Math.abs(rfFail.expected))) return true;
        }
      }
      const rfFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_CAPACITY_ROLLFORWARD_PROOF");
      const genFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_GENERATION_PHYSICS_PROOF");
      const ppaFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_PPA_REV_PROOF");
      const revFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_REVENUE_MIX_PROOF");
      const ebFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_EBITDA_BRIDGE_PROOF");
      const cafdFail = ceFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "CE_CAFD_BRIDGE_PROOF");
      // RT80-10: Capacity Rollforward -> Generation Physics cascade
      if (c.accountKey === "CE_GENERATION_PHYSICS_PROOF" && rfFail && typeof rfFail.expected === "number" && sched?.capacityFactorPct && sched.periodHours > 0 && typeof c.actual === "number") {
        const expEnd = rfFail.expected * sched.capacityFactorPct * sched.periodHours;
        const expAvg = sched.begCapacityMw !== undefined ? ((sched.begCapacityMw + rfFail.expected) / 2) * sched.capacityFactorPct * sched.periodHours : expEnd;
        const tol = Math.max(500, 0.015 * Math.max(expEnd, expAvg, c.actual));
        if (Math.abs(c.actual - expEnd) <= tol || Math.abs(c.actual - expAvg) <= tol) return true;
      }
      if (c.accountKey === "CE_PPA_REV_PROOF" && genFail && typeof genFail.expected === "number" && sched?.avgPpaPricePerMwh && typeof c.actual === "number") {
        const impRev = genFail.expected * sched.avgPpaPricePerMwh;
        if (Math.abs(c.actual - impRev) <= Math.max(sched.moneyTol, 0.01 * Math.abs(impRev))) return true;
      }
      // RT80-10: Generation Physics -> IRA PTC Proof cascade (when PTC uses Total Generation)
      if (c.accountKey === "CE_PTC_PROOF" && genFail && typeof genFail.expected === "number" && sched && sched.ptcEligibleMwh === undefined && sched.ptcRatePerMwh && typeof c.actual === "number") {
        const impPtc = genFail.expected * sched.ptcRatePerMwh;
        if (Math.abs(c.actual - impPtc) <= Math.max(sched.moneyTol, 0.01 * Math.abs(impPtc))) return true;
      }
      if (c.accountKey === "CE_REVENUE_MIX_PROOF" && ppaFail && typeof ppaFail.expected === "number" && sched && typeof c.actual === "number") {
        const impTot = ppaFail.expected + (sched.storageCapacityRev ?? 0) + (sched.recCarbonRev ?? 0);
        if (Math.abs(c.actual - impTot) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impTot))) return true;
      }
      // RT80-10: Revenue Mix -> EBITDA Bridge cascade (both ex-TC and inc-PTC/ITC)
      if (c.accountKey === "CE_EBITDA_BRIDGE_PROOF" && revFail && typeof revFail.expected === "number" && sched?.effectiveTotalOpex !== undefined && typeof c.actual === "number") {
        const impEb = revFail.expected - sched.effectiveTotalOpex;
        const impEbTc = impEb + (sched.ptcCredits ?? 0) + (sched.itcCredits ?? 0);
        if (
          Math.abs(c.actual - impEb) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEb)) ||
          Math.abs(c.actual - impEbTc) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEbTc))
        ) {
          return true;
        }
      }
      if (c.accountKey === "CE_EBITDA_MARGIN_PROOF" && sched && typeof c.actual === "number") {
        if (ebFail && typeof ebFail.expected === "number" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - ebFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / revFail.expected) <= 0.005) return true;
        }
      }
      const effDs = sched?.effectiveDebtService ?? (sched?.debtService !== undefined ? Math.abs(sched.debtService) : undefined);
      const effMc = sched?.effectiveMaintCapex ?? 0;
      const effTe = sched?.effectiveTaxEqDist ?? 0;
      if (c.accountKey === "CE_CAFD_BRIDGE_PROOF" && ebFail && typeof ebFail.expected === "number" && sched && effDs !== undefined && typeof c.actual === "number") {
        const impCafd = ebFail.expected - effDs - effMc - effTe;
        if (Math.abs(c.actual - impCafd) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impCafd))) return true;
      }
      if (c.accountKey === "CE_CAFD_PAYOUT_PROOF" && cafdFail && typeof cafdFail.expected === "number" && cafdFail.expected > 0 && sched?.distributionsPaid !== undefined && typeof c.actual === "number") {
        if (Math.abs(c.actual - Math.abs(sched.distributionsPaid) / cafdFail.expected) <= 0.01) return true;
      }
      if (c.accountKey === "CE_LEVERAGE_PROOF" && ebFail && typeof ebFail.expected === "number" && ebFail.expected > 0 && sched?.netDebt !== undefined && typeof c.actual === "number") {
        if (Math.abs(c.actual - sched.netDebt / ebFail.expected) <= 0.06) return true;
      }
      if (c.accountKey === "CE_DSCR_PROOF" && sched && typeof c.actual === "number") {
        if (ebFail && typeof ebFail.expected === "number" && effDs && effDs > 0) {
          const impCfads = ebFail.expected - effMc - effTe;
          if (Math.abs(c.actual - impCfads / effDs) <= 0.03) return true;
        }
        // RT80-10: Shared Debt Service or MaintCapEx/TaxEquity root cause between CAFD Bridge and Project DSCR!
        if (cafdFail && sched.adjEbitda !== undefined && sched.cafd !== undefined) {
          // Case A: Bad Debt Service -> implied DS = adjEbitda - effMc - effTe - cafd
          const impDs = sched.adjEbitda - effMc - effTe - sched.cafd;
          const cfadsBase = sched.cfads ?? sched.adjEbitda - effMc - effTe;
          if (impDs > 0 && Math.abs(c.actual - cfadsBase / impDs) <= 0.03) return true;
          // Case B: Bad MaintCapEx / TaxEqDist (when CFADS derived) -> implied CFADS = effDs + cafd
          if (effDs && effDs > 0 && Math.abs(c.actual - (effDs + sched.cafd) / effDs) <= 0.03) return true;
        }
      }
      return false;
    };
    const ceIndepFails = ceFails.filter((c) => !isCascadingCeDerived(c)).length;
    const ceDerivedFails = ceFails.length - ceIndepFails;
    const ceScore = Math.max(0, Math.round(100 - ceIndepFails * 25 - ceDerivedFails * 8 - cleanEnergyAudit.warningCount * 8));
    const ceTags: string[] = [];
    if (cleanEnergyAudit.metrics.latestCapacityMw !== undefined) ceTags.push(`${Math.round(cleanEnergyAudit.metrics.latestCapacityMw)} MW`);
    if (cleanEnergyAudit.metrics.latestCapacityFactorPct !== undefined) ceTags.push(`CF ${(cleanEnergyAudit.metrics.latestCapacityFactorPct * 100).toFixed(1)}%`);
    if (cleanEnergyAudit.metrics.latestCafdPayoutPct !== undefined) ceTags.push(`Payout ${(cleanEnergyAudit.metrics.latestCafdPayoutPct * 100).toFixed(0)}%`);
    if (cleanEnergyAudit.metrics.latestProjectDscr !== undefined) ceTags.push(`DSCR ${cleanEnergyAudit.metrics.latestProjectDscr.toFixed(2)}x`);
    pillars.push({
      id: "CLEAN_ENERGY_RENEWABLES",
      name: "Clean Energy, Renewables, BESS & IRA Credits",
      status: cleanEnergyAudit.overallStatus,
      score: ceScore,
      weight: 1,
      passCount: cleanEnergyAudit.passCount,
      warningCount: cleanEnergyAudit.warningCount,
      failCount: cleanEnergyAudit.failCount,
      headline: `${cleanEnergyAudit.metrics.standardLabel} (${cleanEnergyAudit.metrics.periodCount} periods${ceTags.length > 0 ? ` · ${ceTags.join(" · ")}` : ""}): ${cleanEnergyAudit.passCount} Pass · ${cleanEnergyAudit.warningCount} Warn · ${cleanEnergyAudit.failCount} Fail`,
    });
    for (const c of cleanEnergyAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingCeDerived(c);
        pushFlag("CLEAN_ENERGY_RENEWABLES", "Clean Energy, Renewables, BESS & IRA Credits", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CLEAN_ENERGY_RENEWABLES", "Clean Energy, Renewables, BESS & IRA Credits", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CLEAN_ENERGY_RENEWABLES",
      name: "Clean Energy, Renewables, BESS & IRA Credits",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Clean Energy, Renewables, BESS Battery Storage (Capacity MW, Generation MWh, PPA $/MWh, IRA PTC/ITC, CAFD or Project DSCR) schedule detected.",
    });
  }

  // ── Pillar 62: Institutional Life Sciences Tools, CROs, CDMOs & Molecular Diagnostics Audit (Weight 1 — 31×2% + 38×1% = 100%) ──
  const lifeSciencesAudit = runLifeSciencesCroAudit(input, { materiality: safeMateriality });
  if (lifeSciencesAudit.overallStatus !== "INCOMPLETE") {
    for (const w of lifeSciencesAudit.warnings) addWarning(w);
    const lsFails = lifeSciencesAudit.checks.filter((c) => c.status === "FAIL");
    const lsSchedByKey = new Map(lifeSciencesAudit.schedule.map((s) => [`${s.sheet}|${s.periodColIdx}`, s]));
    const isCascadingLsDerived = (c: (typeof lsFails)[number]): boolean => {
      const sched = lsSchedByKey.get(`${c.sheet}|${c.periodColIdx}`);
      if (c.accountKey === "LS_BACKLOG_CARRYFORWARD_PROOF" && sched && typeof c.actual === "number") {
        const rfFail = lsFails.find(
          (o) => o.sheet === c.sheet && o.accountKey === "LS_BACKLOG_ROLLFORWARD_PROOF" && c.label.includes(`(${o.period} ->`),
        );
        if (rfFail && typeof rfFail.expected === "number") {
          const priorSched = lsSchedByKey.get(`${rfFail.sheet}|${rfFail.periodColIdx}`);
          const tol = Math.max(sched.moneyTol, priorSched?.moneyTol ?? 0, 0.005 * Math.abs(rfFail.expected));
          if (Math.abs(c.actual - rfFail.expected) <= tol) return true;
        }
      }
      const rfFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_BACKLOG_ROLLFORWARD_PROOF");
      const ptFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_PULL_THROUGH_PROOF");
      const revFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_REVENUE_MIX_PROOF");
      const gpFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_GROSS_PROFIT_PROOF");
      const gmFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_GROSS_MARGIN_PROOF");
      const ebFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_EBITDA_BRIDGE_PROOF");
      const ebMgnFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_EBITDA_MARGIN_PROOF");
      const fcfFail = lsFails.find((o) => o.sheet === c.sheet && o.periodColIdx === c.periodColIdx && o.accountKey === "LS_FCF_BRIDGE_PROOF");

      // RT81-11: Shared Net New Awards / Backlog Burn root cause between Backlog Rollforward, Book-to-Bill & Backlog Conversion
      if (rfFail && sched && typeof c.actual === "number" && sched.begBacklog !== undefined && sched.endBacklog !== undefined) {
        const fx = sched.backlogFxAdj ?? 0;
        const burn = sched.backlogRevRecog !== undefined ? Math.abs(sched.backlogRevRecog) : undefined;
        if (c.accountKey === "LS_BOOK_TO_BILL_PROOF") {
          // Case A: Bad Net New Awards -> implied Awards = End - Beg + Burn - FX
          if (burn !== undefined && burn > 0) {
            const impAwards = sched.endBacklog - sched.begBacklog + burn - fx;
            if (Math.abs(c.actual - impAwards / burn) <= 0.03) return true;
          }
          // Case B: Bad Backlog Burn -> implied Burn = Beg + Awards - End + FX
          if (sched.netNewAwards !== undefined) {
            const impBurn = sched.begBacklog + sched.netNewAwards - sched.endBacklog + fx;
            if (impBurn > 0 && Math.abs(c.actual - sched.netNewAwards / impBurn) <= 0.03) return true;
          }
        }
        if (c.accountKey === "LS_BACKLOG_CONV_PROOF" && sched.begBacklog > 0 && sched.netNewAwards !== undefined) {
          const impBurn = sched.begBacklog + sched.netNewAwards - sched.endBacklog + fx;
          if (Math.abs(c.actual - impBurn / sched.begBacklog) <= 0.005) return true;
        }
      }

      if (c.accountKey === "LS_REVENUE_MIX_PROOF" && ptFail && typeof ptFail.expected === "number" && sched && typeof c.actual === "number") {
        const impRev = (sched.instrumentsRev ?? 0) + ptFail.expected + (sched.servicesRev ?? 0);
        if (Math.abs(c.actual - impRev) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impRev))) return true;
      }
      // RT81-11: Consumables typo -> Pull-Through -> Recurring Mix cascade!
      if (c.accountKey === "LS_RECURRING_MIX_PROOF" && ptFail && typeof ptFail.expected === "number" && sched && typeof c.actual === "number") {
        const impRec = ptFail.expected + (sched.servicesRev ?? 0);
        const totBase = revFail && typeof revFail.expected === "number" ? (sched.instrumentsRev ?? 0) + impRec : sched.totalRevenue;
        if (totBase && totBase > 0 && Math.abs(c.actual - impRec / totBase) <= 0.005) return true;
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "LS_RECURRING_MIX_PROOF") {
          const rec = (sched.consumablesRev ?? 0) + (sched.servicesRev ?? 0);
          if (Math.abs(c.actual - rec / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LS_GROSS_PROFIT_PROOF" && sched.cogs !== undefined) {
          const impGp = revFail.expected - sched.cogs;
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "LS_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LS_RD_INTENSITY_PROOF" && sched.rdExpense !== undefined) {
          if (Math.abs(c.actual - sched.rdExpense / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LS_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LS_EBITDA_BRIDGE_PROOF" && sched.cogs !== undefined && sched.daExpense !== undefined) {
          const impEb = revFail.expected - sched.cogs - (sched.rdExpense ?? 0) - (sched.sgaExpense ?? 0) + sched.daExpense;
          if (Math.abs(c.actual - impEb) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEb))) return true;
        }
      }
      // RT81-11: Gross Profit -> Gross Margin & EBITDA Bridge cascade!
      if (c.accountKey === "LS_GROSS_MARGIN_PROOF" && gpFail && typeof gpFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (c.accountKey === "LS_EBITDA_BRIDGE_PROOF" && sched && typeof c.actual === "number" && sched.daExpense !== undefined) {
        const gpCands: number[] = [];
        if (gpFail && typeof gpFail.expected === "number") gpCands.push(gpFail.expected);
        if (gmFail && sched.totalRevenue && sched.grossMarginPct !== undefined) gpCands.push(sched.totalRevenue * sched.grossMarginPct);
        if (gpCands.some((gp) => {
          const impEb = gp - (sched.rdExpense ?? 0) - (sched.sgaExpense ?? 0) + sched.daExpense!;
          return Math.abs((c.actual as number) - impEb) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEb));
        })) return true;
      }
      if (ebFail && typeof ebFail.expected === "number" && ebFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "LS_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - ebFail.expected / sched.totalRevenue) <= 0.005) return true;
        } else if (c.accountKey === "LS_FCF_CONVERSION_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / ebFail.expected) <= 0.01) return true;
        }
      }
      // RT81-11: Shared Adj EBITDA (via EBITDA Margin when bridge absent) & FCF Bridge -> FCF Conversion cascades!
      if (c.accountKey === "LS_FCF_CONVERSION_PROOF" && sched && typeof c.actual === "number") {
        if (ebMgnFail && sched.totalRevenue && sched.adjEbitdaMarginPct && sched.adjEbitdaMarginPct > 0 && sched.fcf !== undefined) {
          const impEb = sched.totalRevenue * sched.adjEbitdaMarginPct;
          if (Math.abs(c.actual - sched.fcf / impEb) <= 0.01) return true;
        }
        if (fcfFail && typeof fcfFail.expected === "number" && sched.adjEbitda && sched.adjEbitda > 0) {
          if (Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.01) return true;
        }
      }
      return false;
    };
    const lsIndepFails = lsFails.filter((c) => !isCascadingLsDerived(c)).length;
    const lsDerivedFails = lsFails.length - lsIndepFails;
    const lsScore = Math.max(0, Math.round(100 - lsIndepFails * 25 - lsDerivedFails * 8 - lifeSciencesAudit.warningCount * 8));
    const lsTags: string[] = [];
    if (lifeSciencesAudit.metrics.latestBookToBill !== undefined) lsTags.push(`B2B ${lifeSciencesAudit.metrics.latestBookToBill.toFixed(2)}x`);
    if (lifeSciencesAudit.metrics.latestRecurringMixPct !== undefined) lsTags.push(`Rec ${(lifeSciencesAudit.metrics.latestRecurringMixPct * 100).toFixed(0)}%`);
    if (lifeSciencesAudit.metrics.latestBioreactorUtilPct !== undefined) lsTags.push(`BioUtil ${(lifeSciencesAudit.metrics.latestBioreactorUtilPct * 100).toFixed(0)}%`);
    if (lifeSciencesAudit.metrics.latestFcfConversionPct !== undefined) lsTags.push(`FCF ${(lifeSciencesAudit.metrics.latestFcfConversionPct * 100).toFixed(0)}%`);
    pillars.push({
      id: "LIFE_SCIENCES_CRO_CDMO",
      name: "Life Sciences Tools, CROs & CDMOs",
      status: lifeSciencesAudit.overallStatus,
      score: lsScore,
      weight: 1,
      passCount: lifeSciencesAudit.passCount,
      warningCount: lifeSciencesAudit.warningCount,
      failCount: lifeSciencesAudit.failCount,
      headline: `${lifeSciencesAudit.metrics.standardLabel} (${lifeSciencesAudit.metrics.periodCount} periods${lsTags.length > 0 ? ` · ${lsTags.join(" · ")}` : ""}): ${lifeSciencesAudit.passCount} Pass · ${lifeSciencesAudit.warningCount} Warn · ${lifeSciencesAudit.failCount} Fail`,
    });
    for (const c of lifeSciencesAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLsDerived(c);
        pushFlag("LIFE_SCIENCES_CRO_CDMO", "Life Sciences Tools, CROs & CDMOs", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("LIFE_SCIENCES_CRO_CDMO", "Life Sciences Tools, CROs & CDMOs", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "LIFE_SCIENCES_CRO_CDMO",
      name: "Life Sciences Tools, CROs & CDMOs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Life Sciences Tools, CRO or CDMO (Backlog Rollforward, Book-to-Bill, Consumables Pull-Through, Bioreactor kL Utilization or FCF Conversion) schedule detected.",
    });
  }

  // ── Pillar 63: Institutional Aviation, Railcar & Container Equipment Lessors (Weight 1 — 30×2% + 40×1% = 100%!) ──
  const equipmentLessorAudit = runEquipmentLessorAudit(input, { materiality: safeMateriality });
  for (const w of equipmentLessorAudit.warnings) addWarning(w);
  if (equipmentLessorAudit.overallStatus !== "INCOMPLETE") {
    const lsrFails = equipmentLessorAudit.checks.filter((c) => c.status === "FAIL");
    const lsrFailMap = new Map<string, (typeof lsrFails)[number]>();
    for (const c of lsrFails) lsrFailMap.set(`${c.sheet}::${c.period}::${c.accountKey}`, c);
    const lsrSchedMap = new Map<string, (typeof equipmentLessorAudit.schedule)[number]>();
    for (const s of equipmentLessorAudit.schedule) lsrSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingLsrDerived = (c: (typeof lsrFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = lsrSchedMap.get(`${c.sheet}::${c.period}`);
      const nbvFail = lsrFailMap.get(k("LESSOR_FLEET_NBV_ROLLFORWARD_PROOF"));
      const cntFail = lsrFailMap.get(k("LESSOR_FLEET_COUNT_ROLLFORWARD_PROOF"));
      const revFail = lsrFailMap.get(k("LESSOR_LEASE_REVENUE_MIX_PROOF"));
      const gainFail = lsrFailMap.get(k("LESSOR_GAIN_ON_SALE_BRIDGE_PROOF"));
      const yldFail = lsrFailMap.get(k("LESSOR_LEASE_YIELD_PROOF"));
      const codFail = lsrFailMap.get(k("LESSOR_COST_OF_DEBT_PROOF"));
      const ebtFail = lsrFailMap.get(k("LESSOR_PRETAX_INCOME_PROOF"));
      const deFail = lsrFailMap.get(k("LESSOR_DEBT_EQUITY_PROOF"));

      if (c.accountKey === "LESSOR_FLEET_NBV_CARRYFORWARD_PROOF" && typeof c.actual === "number") {
        const m = c.label.match(/\(([^)]+?)\s*->\s*[^)]+\)$/);
        if (m) {
          const priorPeriod = m[1]!.trim();
          const priorRf = lsrFailMap.get(`${c.sheet}::${priorPeriod}::LESSOR_FLEET_NBV_ROLLFORWARD_PROOF`);
          const priorSched = lsrSchedMap.get(`${c.sheet}::${priorPeriod}`);
          if (priorRf && typeof priorRf.expected === "number") {
            const tol = Math.max(priorSched?.moneyTol ?? sched?.moneyTol ?? 100, 0.005 * Math.abs(priorRf.expected));
            if (Math.abs(c.actual - priorRf.expected) <= tol) return true;
          }
        }
      }
      if (c.accountKey === "LESSOR_FLEET_COUNT_CARRYFORWARD_PROOF" && typeof c.actual === "number") {
        const m = c.label.match(/\(([^)]+?)\s*->\s*[^)]+\)$/);
        if (m) {
          const priorPeriod = m[1]!.trim();
          const priorCnt = lsrFailMap.get(`${c.sheet}::${priorPeriod}::LESSOR_FLEET_COUNT_ROLLFORWARD_PROOF`);
          if (priorCnt && typeof priorCnt.expected === "number" && Math.abs(c.actual - priorCnt.expected) <= 1) return true;
        }
      }
      if (c.accountKey === "LESSOR_LEASE_YIELD_PROOF" && nbvFail && typeof nbvFail.expected === "number" && sched?.basicLeaseRents !== undefined && typeof c.actual === "number") {
        const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        const impAvg = sched.begFleetNbvValid && sched.begFleetNbv !== undefined ? (sched.begFleetNbv + nbvFail.expected) / 2 : nbvFail.expected;
        if (impAvg > 0 && Math.abs(c.actual - (sched.basicLeaseRents * annF) / impAvg) <= 0.005) return true;
      }
      if (c.accountKey === "LESSOR_FLEET_UTIL_PROOF" && cntFail && typeof cntFail.expected === "number" && cntFail.expected > 0 && sched?.leasedUnits !== undefined && typeof c.actual === "number") {
        if (Math.abs(c.actual - sched.leasedUnits / cntFail.expected) <= 0.005) return true;
      }
      if (gainFail && typeof gainFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "LESSOR_GAIN_ON_SALE_MARGIN_PROOF") {
          const denom =
            sched.gainOnSaleMarginDenom === "NBV"
              ? Math.abs(sched.fleetDisposalsNbv ?? 0)
              : sched.gainOnSaleMarginDenom === "PROCEEDS"
                ? Math.abs(sched.salesProceeds ?? 0)
                : sched.salesProceeds && Math.abs(sched.salesProceeds) > 0
                  ? Math.abs(sched.salesProceeds)
                  : Math.abs(sched.fleetDisposalsNbv ?? 0);
          if (denom > 0 && Math.abs(c.actual - gainFail.expected / denom) <= 0.005) return true;
        }
        if (c.accountKey === "LESSOR_LEASE_REVENUE_MIX_PROOF") {
          const impRev = (sched.basicLeaseRents ?? 0) + (sched.maintReserveRev ?? 0) + gainFail.expected + (sched.otherLeaseRev ?? 0);
          if (Math.abs(c.actual - impRev) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impRev))) return true;
        }
      }
      if (c.accountKey === "LESSOR_NET_SPREAD_PROOF" && (yldFail || codFail) && typeof c.actual === "number") {
        const effY = yldFail && typeof yldFail.expected === "number" ? yldFail.expected : sched?.leaseYieldPct;
        const effC = codFail && typeof codFail.expected === "number" ? codFail.expected : sched?.costOfDebtPct;
        if (effY !== undefined && effC !== undefined && Math.abs(c.actual - (effY - effC)) <= 0.005) return true;
      }
      if (c.accountKey === "LESSOR_PRETAX_INCOME_PROOF" && revFail && typeof revFail.expected === "number" && sched && typeof c.actual === "number") {
        const impEbt =
          revFail.expected -
          Math.abs(sched.fleetDepreciation ?? 0) -
          Math.abs(sched.interestExpense ?? 0) -
          (sched.sgaOutflow ?? 0) -
          Math.abs(sched.fleetImpairments ?? 0);
        if (Math.abs(c.actual - impEbt) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEbt))) return true;
      }
      // RT82-18: Single-driver Total Debt typo (DEBT_EQUITY -> COST_OF_DEBT) & Interest Expense typo (COST_OF_DEBT -> PRETAX_INCOME / INTEREST_COV)
      if (c.accountKey === "LESSOR_COST_OF_DEBT_PROOF" && deFail && sched?.totalEquity && sched.totalEquity > 0 && sched.interestExpense !== undefined && typeof c.actual === "number" && typeof deFail.actual === "number") {
        const impDebt = deFail.actual * sched.totalEquity;
        const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        if (impDebt > 0 && Math.abs(c.actual - (Math.abs(sched.interestExpense) * annF) / impDebt) <= 0.005) return true;
      }
      if (c.accountKey === "LESSOR_INTEREST_COV_PROOF" && sched?.interestExpense && Math.abs(sched.interestExpense) > 0 && typeof c.actual === "number") {
        if (ebtFail && sched.usedImpliedEbitda && typeof ebtFail.expected === "number") {
          const impEb = ebtFail.expected + Math.abs(sched.interestExpense) + Math.abs(sched.fleetDepreciation ?? 0);
          if (Math.abs(c.actual - impEb / Math.abs(sched.interestExpense)) <= 0.05) return true;
        }
        if (codFail && typeof codFail.actual === "number" && codFail.actual > 0 && sched.avgDebtForCod && sched.avgDebtForCod > 0 && sched.adjEbitda !== undefined) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          const impInt = (codFail.actual * sched.avgDebtForCod) / annF;
          if (impInt > 0 && Math.abs(c.actual - sched.adjEbitda / impInt) <= 0.05) return true;
        }
      }
      return false;
    };
    const lsrIndepFails = lsrFails.filter((c) => !isCascadingLsrDerived(c)).length;
    const lsrDerivedFails = lsrFails.length - lsrIndepFails;
    const lsrScore = Math.max(0, Math.round(100 - lsrIndepFails * 25 - lsrDerivedFails * 8 - equipmentLessorAudit.warningCount * 8));
    const lsrTags: string[] = [];
    if (equipmentLessorAudit.metrics.latestFleetUtilPct !== undefined) lsrTags.push(`Util ${(equipmentLessorAudit.metrics.latestFleetUtilPct * 100).toFixed(1)}%`);
    if (equipmentLessorAudit.metrics.latestLeaseYieldPct !== undefined) lsrTags.push(`Yield ${(equipmentLessorAudit.metrics.latestLeaseYieldPct * 100).toFixed(1)}%`);
    if (equipmentLessorAudit.metrics.latestNetSpreadPct !== undefined) lsrTags.push(`Spread ${(equipmentLessorAudit.metrics.latestNetSpreadPct * 100).toFixed(1)}%`);
    if (equipmentLessorAudit.metrics.latestDebtToEquity !== undefined) lsrTags.push(`D/E ${equipmentLessorAudit.metrics.latestDebtToEquity.toFixed(2)}x`);
    pillars.push({
      id: "EQUIPMENT_LESSOR_FLEET",
      name: "Aviation, Railcar & Container Lessors",
      status: equipmentLessorAudit.overallStatus,
      score: lsrScore,
      weight: 1,
      passCount: equipmentLessorAudit.passCount,
      warningCount: equipmentLessorAudit.warningCount,
      failCount: equipmentLessorAudit.failCount,
      headline: `${equipmentLessorAudit.metrics.standardLabel} (${equipmentLessorAudit.metrics.periodCount} periods${lsrTags.length > 0 ? ` · ${lsrTags.join(" · ")}` : ""}): ${equipmentLessorAudit.passCount} Pass · ${equipmentLessorAudit.warningCount} Warn · ${equipmentLessorAudit.failCount} Fail`,
    });
    for (const c of equipmentLessorAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLsrDerived(c);
        pushFlag("EQUIPMENT_LESSOR_FLEET", "Aviation, Railcar & Container Lessors", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("EQUIPMENT_LESSOR_FLEET", "Aviation, Railcar & Container Lessors", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EQUIPMENT_LESSOR_FLEET",
      name: "Aviation, Railcar & Container Lessors",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Aviation, Railcar or Container Equipment Lessor (Fleet NBV Rollforward, Lease Yield, Net Spread, Gain on Sale or Unencumbered Coverage) schedule detected.",
    });
  }

  // ── Pillar 64: Institutional Packaging, Paperboard, Corrugated & Beverage Containers (Weight 1 — 29×2% + 42×1% = 100%!) ──
  const packagingAudit = runPackagingContainersAudit(input, { materiality: safeMateriality });
  for (const w of packagingAudit.warnings) addWarning(w);
  if (packagingAudit.overallStatus !== "INCOMPLETE") {
    const pkgFails = packagingAudit.checks.filter((c) => c.status === "FAIL");
    const pkgFailMap = new Map<string, (typeof pkgFails)[number]>();
    for (const c of pkgFails) pkgFailMap.set(`${c.sheet}::${c.period}::${c.accountKey}`, c);
    const pkgSchedMap = new Map<string, (typeof packagingAudit.schedule)[number]>();
    for (const s of packagingAudit.schedule) pkgSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingPkgDerived = (c: (typeof pkgFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = pkgSchedMap.get(`${c.sheet}::${c.period}`);
      const revFail = pkgFailMap.get(k("PKG_REV_MIX_PROOF"));
      const gpFail = pkgFailMap.get(k("PKG_GROSS_PROFIT_PROOF"));
      const ebFail = pkgFailMap.get(k("PKG_EBITDA_BRIDGE_PROOF"));
      const fcfFail = pkgFailMap.get(k("PKG_FCF_BRIDGE_PROOF"));
      const ndFail = pkgFailMap.get(k("PKG_NET_DEBT_PROOF"));

      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "PKG_SHIPMENTS_REV_PROOF" && typeof c.expected === "number") {
          const tol = Math.max(sched.moneyTol, 0.005 * Math.abs(revFail.expected));
          if (Math.abs(c.expected - revFail.expected) <= tol) return true;
        } else if (c.accountKey === "PKG_RAWMAT_COST_PCT_PROOF" && sched.rawMatCost !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.rawMatCost) / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "PKG_GROSS_PROFIT_PROOF" && sched.cogs !== undefined) {
          const impGp = revFail.expected - Math.abs(sched.cogs);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "PKG_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "PKG_EBITDA_BRIDGE_PROOF" && sched.cogs !== undefined && sched.sgaOutflow !== undefined && sched.daExpense !== undefined) {
          const impEb = revFail.expected - Math.abs(sched.cogs) - sched.sgaOutflow + Math.abs(sched.daExpense);
          if (Math.abs(c.actual - impEb) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEb))) return true;
        } else if (c.accountKey === "PKG_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / revFail.expected) <= 0.005) return true;
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "PKG_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (c.accountKey === "PKG_EBITDA_BRIDGE_PROOF" && sched.sgaOutflow !== undefined && sched.daExpense !== undefined) {
          const impEb = gpFail.expected - sched.sgaOutflow + Math.abs(sched.daExpense);
          if (Math.abs(c.actual - impEb) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impEb))) return true;
        }
      }
      if (ebFail && typeof ebFail.expected === "number" && ebFail.expected !== 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "PKG_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - ebFail.expected / sched.totalRevenue) <= 0.005) return true;
        } else if (c.accountKey === "PKG_EBITDA_PER_TON_PROOF" && sched.shipmentsTons && sched.shipmentsTons > 0) {
          if (Math.abs(c.actual - ebFail.expected / sched.shipmentsTons) <= Math.max(1.0, 0.005 * Math.abs(c.actual))) return true;
        } else if (ebFail.expected > 0 && c.accountKey === "PKG_FCF_CONVERSION_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / ebFail.expected) <= 0.01) return true;
        } else if (ebFail.expected > 0 && c.accountKey === "PKG_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          if (Math.abs(c.actual - sched.netDebt / (ebFail.expected * annF)) <= 0.06) return true;
        }
      }
      if (c.accountKey === "PKG_FCF_CONVERSION_PROOF" && fcfFail && typeof fcfFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.01) return true;
      }
      if (c.accountKey === "PKG_NET_LEVERAGE_PROOF" && ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        if (Math.abs(c.actual - ndFail.expected / (sched.adjEbitda * annF)) <= 0.06) return true;
      }
      return false;
    };
    const pkgIndepFails = pkgFails.filter((c) => !isCascadingPkgDerived(c)).length;
    const pkgDerivedFails = pkgFails.length - pkgIndepFails;
    const pkgScore = Math.max(0, Math.round(100 - pkgIndepFails * 25 - pkgDerivedFails * 8 - packagingAudit.warningCount * 8));
    const pkgTags: string[] = [];
    if (packagingAudit.metrics.latestMillOperRatePct !== undefined) pkgTags.push(`Mill ${(packagingAudit.metrics.latestMillOperRatePct * 100).toFixed(1)}%`);
    if (packagingAudit.metrics.latestIntegrationRatePct !== undefined) pkgTags.push(`Integ ${(packagingAudit.metrics.latestIntegrationRatePct * 100).toFixed(1)}%`);
    if (packagingAudit.metrics.latestAdjEbitdaMarginPct !== undefined) pkgTags.push(`EBITDA ${(packagingAudit.metrics.latestAdjEbitdaMarginPct * 100).toFixed(1)}%`);
    if (packagingAudit.metrics.latestNetLeverage !== undefined) pkgTags.push(`Lev ${packagingAudit.metrics.latestNetLeverage.toFixed(2)}x`);
    pillars.push({
      id: "PACKAGING_PAPER_CONTAINERS",
      name: "Packaging, Paperboard & Containers",
      status: packagingAudit.overallStatus,
      score: pkgScore,
      weight: 1,
      passCount: packagingAudit.passCount,
      warningCount: packagingAudit.warningCount,
      failCount: packagingAudit.failCount,
      headline: `${packagingAudit.metrics.standardLabel} (${packagingAudit.metrics.periodCount} periods${pkgTags.length > 0 ? ` · ${pkgTags.join(" · ")}` : ""}): ${packagingAudit.passCount} Pass · ${packagingAudit.warningCount} Warn · ${packagingAudit.failCount} Fail`,
    });
    for (const c of packagingAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingPkgDerived(c);
        pushFlag("PACKAGING_PAPER_CONTAINERS", "Packaging, Paperboard & Containers", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("PACKAGING_PAPER_CONTAINERS", "Packaging, Paperboard & Containers", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "PACKAGING_PAPER_CONTAINERS",
      name: "Packaging, Paperboard & Containers",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Packaging, Paperboard, Corrugated or Beverage Container (Shipments × $/Ton, Mill Operating Rate, Integration Rate, Fiber Spread or Net Leverage) schedule detected.",
    });
  }

  // ── Pillar 65: Institutional Homebuilders, Residential Developers & Building Products (Weight 1 — 28×2% + 44×1% = 100%!) ──
  const homebuilderAudit = runHomebuilderAudit(input, { materiality: safeMateriality });
  for (const w of homebuilderAudit.warnings) addWarning(w);
  if (homebuilderAudit.overallStatus !== "INCOMPLETE") {
    const hbFails = homebuilderAudit.checks.filter((c) => c.status === "FAIL");
    const hbFailMap = new Map<string, (typeof hbFails)[number]>();
    for (const c of hbFails) hbFailMap.set(`${c.sheet}::${c.period}::${c.accountKey}`, c);
    const hbSchedMap = new Map<string, (typeof homebuilderAudit.schedule)[number]>();
    for (const s of homebuilderAudit.schedule) hbSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingHbDerived = (c: (typeof hbFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = hbSchedMap.get(`${c.sheet}::${c.period}`);
      const netOrdFail = hbFailMap.get(k("HB_NET_ORDERS_PROOF"));
      const bklgUnitsFail = hbFailMap.get(k("HB_BACKLOG_UNITS_ROLLFORWARD"));
      const bklgValFail = hbFailMap.get(k("HB_BACKLOG_VALUE_ROLLFORWARD"));
      const revFail = hbFailMap.get(k("HB_REV_MIX_PROOF"));
      const gpFail = hbFailMap.get(k("HB_GROSS_PROFIT_PROOF"));
      const ptFail = hbFailMap.get(k("HB_PRETAX_BRIDGE_PROOF"));
      const lotFail = hbFailMap.get(k("HB_LAND_LOTS_MIX_PROOF"));
      const ndFail = hbFailMap.get(k("HB_NET_DEBT_PROOF"));

      // RT84-18: Cross-period CARRYFORWARD dedup when prior period's ROLLFORWARD already failed!
      if (c.accountKey === "HB_BACKLOG_UNITS_CARRYFORWARD" && typeof c.actual === "number") {
        const priorRf = hbFails.find(
          (f) => f.sheet === c.sheet && f.accountKey === "HB_BACKLOG_UNITS_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected,
        );
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= Math.max(1, 0.005 * Math.abs(priorRf.expected))) {
          return true;
        }
      }
      if (c.accountKey === "HB_BACKLOG_VALUE_CARRYFORWARD" && typeof c.actual === "number") {
        const priorRf = hbFails.find(
          (f) => f.sheet === c.sheet && f.accountKey === "HB_BACKLOG_VALUE_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected,
        );
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= Math.max(sched?.moneyTol ?? 100, 0.005 * Math.abs(priorRf.expected))) {
          return true;
        }
      }
      if (netOrdFail && typeof netOrdFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "HB_BACKLOG_UNITS_ROLLFORWARD" && sched.begBacklogUnits !== undefined && sched.closings !== undefined) {
          const impEnd = sched.begBacklogUnits + netOrdFail.expected - sched.closings;
          if (Math.abs(c.actual - impEnd) <= Math.max(1, 0.005 * Math.abs(impEnd))) return true;
        }
        if (c.accountKey === "HB_ABSORPTION_PACE_PROOF" && sched.activeCommunities && sched.monthsInPeriod > 0) {
          const impPace = netOrdFail.expected / (sched.activeCommunities * sched.monthsInPeriod);
          if (Math.abs(c.actual - impPace) <= Math.max(0.05, 0.01 * Math.abs(impPace))) return true;
        }
      }
      if (bklgUnitsFail && typeof bklgUnitsFail.expected === "number" && bklgUnitsFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "HB_BACKLOG_ASP_PROOF" && sched.endBacklogValue !== undefined) {
          const impAsp = sched.endBacklogValue / bklgUnitsFail.expected;
          if (Math.abs(c.actual - impAsp) <= Math.max(500, 0.005 * Math.abs(impAsp))) return true;
        }
      }
      if (bklgValFail && typeof bklgValFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "HB_BACKLOG_ASP_PROOF" && sched.endBacklogUnits && sched.endBacklogUnits > 0) {
          const impAsp = bklgValFail.expected / sched.endBacklogUnits;
          if (Math.abs(c.actual - impAsp) <= Math.max(500, 0.005 * Math.abs(impAsp))) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "HB_PRETAX_MARGIN_PROOF" && sched.pretaxIncome !== undefined) {
          if (Math.abs(c.actual - sched.pretaxIncome / revFail.expected) <= 0.005) return true;
        }
        if (sched.homeSalesRev === undefined) {
          if (c.accountKey === "HB_GROSS_PROFIT_PROOF" && sched.homeSalesCogs !== undefined) {
            const impGp = revFail.expected - Math.abs(sched.homeSalesCogs);
            if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
          }
          if (c.accountKey === "HB_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
            if (Math.abs(c.actual - sched.grossProfit / revFail.expected) <= 0.005) return true;
          }
          if (c.accountKey === "HB_SGA_PCT_PROOF" && sched.sgaOutflow !== undefined) {
            if (Math.abs(c.actual - sched.sgaOutflow / revFail.expected) <= 0.005) return true;
          }
          if (c.accountKey === "HB_PRETAX_BRIDGE_PROOF" && sched.homeSalesCogs !== undefined && sched.sgaOutflow !== undefined) {
            const impPt = revFail.expected - Math.abs(sched.homeSalesCogs) - sched.sgaOutflow + (sched.finServicesPretax ?? 0);
            if (Math.abs(c.actual - impPt) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impPt))) return true;
          }
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        const gpDen = sched.homeSalesRev ?? sched.totalRevenue;
        if (c.accountKey === "HB_GROSS_MARGIN_PROOF" && gpDen && gpDen > 0) {
          if (Math.abs(c.actual - gpFail.expected / gpDen) <= 0.005) return true;
        }
        if (c.accountKey === "HB_PRETAX_BRIDGE_PROOF" && sched.sgaOutflow !== undefined) {
          const impPt = gpFail.expected - sched.sgaOutflow + (sched.finServicesPretax ?? 0);
          if (Math.abs(c.actual - impPt) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impPt))) return true;
        }
      }
      if (ptFail && typeof ptFail.expected === "number" && sched && typeof c.actual === "number") {
        const revDen = sched.totalRevenue ?? sched.homeSalesRev;
        if (c.accountKey === "HB_PRETAX_MARGIN_PROOF" && revDen && revDen > 0) {
          if (Math.abs(c.actual - ptFail.expected / revDen) <= 0.005) return true;
        }
      }
      if (lotFail && typeof lotFail.expected === "number" && lotFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "HB_OPTIONED_SHARE_PROOF" && sched.optionedLots !== undefined) {
          if (Math.abs(c.actual - sched.optionedLots / lotFail.expected) <= 0.005) return true;
        }
        if (c.accountKey === "HB_LAND_SUPPLY_YEARS_PROOF" && sched.closings && sched.closings > 0) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          const impYrs = lotFail.expected / (sched.closings * annF);
          if (Math.abs(c.actual - impYrs) <= Math.max(0.1, 0.015 * Math.abs(impYrs))) return true;
        }
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.cashEquiv !== undefined && sched?.equity && sched.equity > 0 && typeof c.actual === "number") {
        if (c.accountKey === "HB_DEBT_TO_CAP_PROOF") {
          const impDebt = ndFail.expected + sched.cashEquiv;
          if (impDebt >= 0 && Math.abs(c.actual - impDebt / (impDebt + sched.equity)) <= 0.005) return true;
        }
      }
      return false;
    };
    const hbIndepFails = hbFails.filter((c) => !isCascadingHbDerived(c)).length;
    const hbDerivedFails = hbFails.length - hbIndepFails;
    const hbScore = Math.max(0, Math.round(100 - hbIndepFails * 25 - hbDerivedFails * 8 - homebuilderAudit.warningCount * 8));
    const hbTags: string[] = [];
    if (homebuilderAudit.metrics.latestClosings !== undefined) hbTags.push(`${Math.round(homebuilderAudit.metrics.latestClosings).toLocaleString("en-US")} Closings`);
    if (homebuilderAudit.metrics.latestGrossMarginPct !== undefined) hbTags.push(`GM ${(homebuilderAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (homebuilderAudit.metrics.latestCancelRatePct !== undefined) hbTags.push(`Cancel ${(homebuilderAudit.metrics.latestCancelRatePct * 100).toFixed(1)}%`);
    if (homebuilderAudit.metrics.latestOptionedSharePct !== undefined) hbTags.push(`Opt ${(homebuilderAudit.metrics.latestOptionedSharePct * 100).toFixed(1)}%`);
    pillars.push({
      id: "HOMEBUILDER_RESIDENTIAL",
      name: "Homebuilders & Residential Dev",
      status: homebuilderAudit.overallStatus,
      score: hbScore,
      weight: 1,
      passCount: homebuilderAudit.passCount,
      warningCount: homebuilderAudit.warningCount,
      failCount: homebuilderAudit.failCount,
      headline: `${homebuilderAudit.metrics.standardLabel} (${homebuilderAudit.metrics.periodCount} periods${hbTags.length > 0 ? ` · ${hbTags.join(" · ")}` : ""}): ${homebuilderAudit.passCount} Pass · ${homebuilderAudit.warningCount} Warn · ${homebuilderAudit.failCount} Fail`,
    });
    for (const c of homebuilderAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingHbDerived(c);
        pushFlag("HOMEBUILDER_RESIDENTIAL", "Homebuilders & Residential Dev", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("HOMEBUILDER_RESIDENTIAL", "Homebuilders & Residential Dev", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "HOMEBUILDER_RESIDENTIAL",
      name: "Homebuilders & Residential Dev",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Homebuilders or Residential Developer (Backlog Rollforward, Closings, ASP, Absorption Pace, Cancellation Rate, Land Lots or Debt-to-Cap) schedule detected.",
    });
  }

  // ── Pillar 66: Institutional Luxury Goods, Apparel, Footwear & Global Brand Houses (Weight 1 — 27×2% + 46×1% = 100%!) ──
  const luxuryApparelAudit = runLuxuryApparelAudit(input, { materiality: safeMateriality });
  for (const w of luxuryApparelAudit.warnings) addWarning(w);
  if (luxuryApparelAudit.overallStatus !== "INCOMPLETE") {
    const luxFails = luxuryApparelAudit.checks.filter((c) => c.status === "FAIL");
    const luxFailMap = new Map<string, (typeof luxFails)[number]>();
    for (const c of luxFails) luxFailMap.set(`${c.sheet}::${c.period}::${c.accountKey}`, c);
    const luxSchedMap = new Map<string, (typeof luxuryApparelAudit.schedule)[number]>();
    for (const s of luxuryApparelAudit.schedule) luxSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingLuxDerived = (c: (typeof luxFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = luxSchedMap.get(`${c.sheet}::${c.period}`);
      const chanFail = luxFailMap.get(k("LUX_CHANNEL_MIX_PROOF"));
      const geoFail = luxFailMap.get(k("LUX_GEO_MIX_PROOF"));
      const revFail = chanFail ?? geoFail;
      const dtcFail = luxFailMap.get(k("LUX_DTC_BRIDGE_PROOF"));
      const gpFail = luxFailMap.get(k("LUX_GROSS_PROFIT_PROOF"));
      const ebitFail = luxFailMap.get(k("LUX_EBIT_BRIDGE_PROOF"));
      const fcfFail = luxFailMap.get(k("LUX_FCF_BRIDGE_PROOF"));
      const storeRfFail = luxFailMap.get(k("LUX_STORE_ROLLFORWARD"));
      const invTurnFail = luxFailMap.get(k("LUX_INV_TURNOVER_PROOF"));

      if (c.accountKey === "LUX_STORE_CARRYFORWARD" && typeof c.actual === "number") {
        const priorRf = luxFails.find((f) => f.sheet === c.sheet && f.accountKey === "LUX_STORE_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 1) return true;
      }
      // RT85-05: Dedup LUX_GEO_MIX_PROOF when LUX_CHANNEL_MIX_PROOF already failed on the same bad Total Revenue!
      if (c.accountKey === "LUX_GEO_MIX_PROOF" && chanFail && typeof chanFail.expected === "number" && typeof c.expected === "number" && sched) {
        if (Math.abs(c.expected - chanFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(chanFail.expected))) return true;
      }
      // RT85-05: Dedup LUX_DIO_PROOF when LUX_INV_TURNOVER_PROOF already failed on the same Inventory/COGS!
      if (c.accountKey === "LUX_DIO_PROOF" && invTurnFail && typeof invTurnFail.actual === "number" && invTurnFail.actual > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - 365 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual)) || Math.abs(c.actual - 360 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual))) {
          return true;
        }
      }
      // RT85-05: Dedup LUX_SALES_PER_STORE_PROOF when LUX_STORE_ROLLFORWARD failed!
      if (c.accountKey === "LUX_SALES_PER_STORE_PROOF" && storeRfFail && typeof storeRfFail.expected === "number" && storeRfFail.expected > 0 && sched && typeof c.actual === "number") {
        const prodRev = sched.retailRev ?? sched.dtcRev ?? sched.totalRevenue;
        const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        if (prodRev !== undefined && Math.abs(c.actual - (prodRev * annF) / storeRfFail.expected) <= Math.max(5000, 0.015 * Math.abs(c.actual))) {
          return true;
        }
      }
      if (dtcFail && typeof dtcFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "LUX_DTC_SHARE_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - dtcFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "LUX_DTC_SHARE_PROOF" && sched.dtcRev !== undefined) {
          if (Math.abs(c.actual - sched.dtcRev / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_ECOM_SHARE_PROOF" && sched.ecomRev !== undefined) {
          if (Math.abs(c.actual - sched.ecomRev / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_MARKETING_PCT_PROOF" && sched.marketingExp !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.marketingExp) / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_SGA_PCT_PROOF" && sched.sgaOutflow !== undefined) {
          if (Math.abs(c.actual - sched.sgaOutflow / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_SALES_PER_SQFT_PROOF" && sched.retailRev === undefined && sched.dtcRev === undefined && sched.totalSqFt && sched.totalSqFt > 0) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          if (Math.abs(c.actual - (revFail.expected * annF) / sched.totalSqFt) <= Math.max(5, 0.015 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "LUX_SALES_PER_STORE_PROOF" && sched.retailRev === undefined && sched.dtcRev === undefined && sched.endStores && sched.endStores > 0) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          if (Math.abs(c.actual - (revFail.expected * annF) / sched.endStores) <= Math.max(5000, 0.015 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "LUX_GROSS_PROFIT_PROOF" && sched.cogs !== undefined) {
          const impGp = revFail.expected - Math.abs(sched.cogs);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "LUX_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / revFail.expected) <= 0.005) return true;
        } else if (c.accountKey === "LUX_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / revFail.expected) <= 0.005) return true;
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "LUX_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (c.accountKey === "LUX_EBIT_BRIDGE_PROOF" && sched.sgaOutflow !== undefined) {
          // RT85-05: Check BOTH GP - SG&A and GP - SG&A - Marketing!
          const impNoMkt = gpFail.expected - sched.sgaOutflow;
          const impWithMkt = sched.marketingExp !== undefined ? gpFail.expected - sched.sgaOutflow - Math.abs(sched.marketingExp) : undefined;
          if (
            Math.abs(c.actual - impNoMkt) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impNoMkt)) ||
            (impWithMkt !== undefined && Math.abs(c.actual - impWithMkt) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impWithMkt)))
          ) {
            return true;
          }
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (c.accountKey === "LUX_EBIT_MARGIN_PROOF" && Math.abs(c.actual - ebitFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (c.accountKey === "LUX_FCF_MARGIN_PROOF" && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      return false;
    };
    const luxIndepFails = luxFails.filter((c) => !isCascadingLuxDerived(c)).length;
    const luxDerivedFails = luxFails.length - luxIndepFails;
    const luxScore = Math.max(0, Math.round(100 - luxIndepFails * 25 - luxDerivedFails * 8 - luxuryApparelAudit.warningCount * 8));
    const luxTags: string[] = [];
    if (luxuryApparelAudit.metrics.latestEndStores !== undefined) luxTags.push(`${Math.round(luxuryApparelAudit.metrics.latestEndStores).toLocaleString("en-US")} Stores`);
    if (luxuryApparelAudit.metrics.latestDtcSharePct !== undefined) luxTags.push(`DTC ${(luxuryApparelAudit.metrics.latestDtcSharePct * 100).toFixed(1)}%`);
    if (luxuryApparelAudit.metrics.latestGrossMarginPct !== undefined) luxTags.push(`GM ${(luxuryApparelAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (luxuryApparelAudit.metrics.latestDioDays !== undefined) luxTags.push(`DIO ${luxuryApparelAudit.metrics.latestDioDays.toFixed(0)}d`);
    pillars.push({
      id: "LUXURY_APPAREL_BRANDS",
      name: "Luxury Goods, Apparel & Brands",
      status: luxuryApparelAudit.overallStatus,
      score: luxScore,
      weight: 1,
      passCount: luxuryApparelAudit.passCount,
      warningCount: luxuryApparelAudit.warningCount,
      failCount: luxuryApparelAudit.failCount,
      headline: `${luxuryApparelAudit.metrics.standardLabel} (${luxuryApparelAudit.metrics.periodCount} periods${luxTags.length > 0 ? ` · ${luxTags.join(" · ")}` : ""}): ${luxuryApparelAudit.passCount} Pass · ${luxuryApparelAudit.warningCount} Warn · ${luxuryApparelAudit.failCount} Fail`,
    });
    for (const c of luxuryApparelAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLuxDerived(c);
        pushFlag("LUXURY_APPAREL_BRANDS", "Luxury Goods, Apparel & Brands", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("LUXURY_APPAREL_BRANDS", "Luxury Goods, Apparel & Brands", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "LUXURY_APPAREL_BRANDS",
      name: "Luxury Goods, Apparel & Brands",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Luxury Goods, Apparel, Footwear or Global Brand House (Boutique Rollforward, Sales/Sq Ft, DTC/Wholesale Mix, Regional Mix or DIO) schedule detected.",
    });
  }

  // ── Pillar 67: Institutional Restaurants, QSR, Franchise Systems & Foodservice Chains Audit (Weight 1 — 26×2% + 48×1% = 100%) ──
  const restaurantQsrAudit = runRestaurantQsrAudit(input, { materiality: safeMateriality });
  if (restaurantQsrAudit.overallStatus !== "INCOMPLETE") {
    for (const w of restaurantQsrAudit.warnings) addWarning(w);
    const qsrFails = restaurantQsrAudit.checks.filter((c) => c.status === "FAIL");
    const qsrFailMap = new Map<string, (typeof qsrFails)[number]>();
    for (const f of qsrFails) qsrFailMap.set(`${f.sheet}::${f.period}::${f.accountKey}`, f);
    const qsrSchedMap = new Map<string, (typeof restaurantQsrAudit.schedule)[number]>();
    for (const s of restaurantQsrAudit.schedule) qsrSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingQsrDerived = (c: (typeof qsrFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = qsrSchedMap.get(`${c.sheet}::${c.period}`);
      const unitRfFail = qsrFailMap.get(k("QSR_UNIT_ROLLFORWARD"));
      const ownMixFail = qsrFailMap.get(k("QSR_OWNERSHIP_MIX_PROOF"));
      const sysFail = qsrFailMap.get(k("QSR_SYSTEMWIDE_SALES_PROOF"));
      const revFail = qsrFailMap.get(k("QSR_CONSOL_REV_MIX_PROOF"));
      const rpFail = qsrFailMap.get(k("QSR_RESTAURANT_PROFIT_PROOF"));
      const fcfFail = qsrFailMap.get(k("QSR_FCF_BRIDGE_PROOF"));
      const ndFail = qsrFailMap.get(k("QSR_NET_DEBT_PROOF"));

      if (c.accountKey === "QSR_UNIT_CARRYFORWARD" && typeof c.actual === "number") {
        const priorRf = qsrFails.find((f) => f.sheet === c.sheet && f.accountKey === "QSR_UNIT_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 1) return true;
      }
      if (c.accountKey === "QSR_OWNERSHIP_MIX_PROOF" && unitRfFail && typeof unitRfFail.expected === "number" && typeof c.expected === "number") {
        if (Math.abs(c.expected - unitRfFail.expected) <= 1) return true;
      }
      // RT86-08: Detect implied true Company-Operated Sales or Franchisee Sales when Systemwide/Consol Rev breaks on a single-row typo!
      const impliedTrueCoSales =
        sysFail && sched?.systemwideSales !== undefined && sched.franchiseeSales !== undefined
          ? sched.systemwideSales - sched.franchiseeSales
          : revFail && sched?.totalRevenue !== undefined && (sched.franchiseRoyaltyRev !== undefined || sched.adFundOtherRev !== undefined)
            ? sched.totalRevenue - (sched.franchiseRoyaltyRev ?? 0) - (sched.adFundOtherRev ?? 0)
            : undefined;
      const impliedTrueFrSales =
        sysFail && sched?.systemwideSales !== undefined && sched.companySales !== undefined
          ? sched.systemwideSales - sched.companySales
          : undefined;
      const isCoSalesTypo =
        impliedTrueCoSales !== undefined &&
        impliedTrueCoSales > 0 &&
        sched?.companySales !== undefined &&
        Math.abs(impliedTrueCoSales - sched.companySales) > (sched.moneyTol ?? 100);
      if (isCoSalesTypo && sched && typeof c.actual === "number") {
        if (c.accountKey === "QSR_CONSOL_REV_MIX_PROOF" && sysFail && sched.totalRevenue !== undefined) {
          const expConsol = impliedTrueCoSales! + (sched.franchiseRoyaltyRev ?? 0) + (sched.adFundOtherRev ?? 0);
          if (Math.abs(sched.totalRevenue - expConsol) <= Math.max(sched.moneyTol, 0.005 * Math.abs(expConsol))) return true;
        }
        if (c.accountKey === "QSR_FOOD_PAPER_PCT_PROOF" && sched.foodPaperCost !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.foodPaperCost) / impliedTrueCoSales!) <= 0.005) return true;
        }
        if (c.accountKey === "QSR_LABOR_PCT_PROOF" && sched.laborCost !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.laborCost) / impliedTrueCoSales!) <= 0.005) return true;
        }
        if (c.accountKey === "QSR_OCCUPANCY_PCT_PROOF" && sched.occupancyOtherCost !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.occupancyOtherCost) / impliedTrueCoSales!) <= 0.005) return true;
        }
        if (c.accountKey === "QSR_RESTAURANT_PROFIT_PROOF" && sched.foodPaperCost !== undefined && sched.laborCost !== undefined && sched.occupancyOtherCost !== undefined) {
          const expRp = impliedTrueCoSales! - Math.abs(sched.foodPaperCost) - Math.abs(sched.laborCost) - Math.abs(sched.occupancyOtherCost) - (sched.preOpeningCost !== undefined ? Math.abs(sched.preOpeningCost) : 0);
          const expRpNoPre = impliedTrueCoSales! - Math.abs(sched.foodPaperCost) - Math.abs(sched.laborCost) - Math.abs(sched.occupancyOtherCost);
          if (
            Math.abs(c.actual - expRp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(expRp)) ||
            Math.abs(c.actual - expRpNoPre) <= Math.max(sched.moneyTol, 0.005 * Math.abs(expRpNoPre))
          ) {
            return true;
          }
        }
        if (c.accountKey === "QSR_RESTAURANT_MARGIN_PROOF" && sched.restaurantProfit !== undefined) {
          if (Math.abs(c.actual - sched.restaurantProfit / impliedTrueCoSales!) <= 0.005) return true;
        }
      }
      if (impliedTrueFrSales !== undefined && impliedTrueFrSales > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "QSR_ROYALTY_RATE_PROOF" && sched.franchiseRoyaltyRev !== undefined) {
          if (Math.abs(c.actual - sched.franchiseRoyaltyRev / impliedTrueFrSales) <= 0.005) return true;
        }
      }
      const effUnitFail = unitRfFail ?? ownMixFail;
      const auvSales = sched?.systemwideSales ?? (!sched?.franchisedUnits ? sched?.companySales : undefined);
      if (effUnitFail && typeof effUnitFail.expected === "number" && effUnitFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "QSR_FRANCHISED_MIX_PROOF" && sched.franchisedUnits !== undefined) {
          if (Math.abs(c.actual - sched.franchisedUnits / effUnitFail.expected) <= 0.005) return true;
        }
        if (c.accountKey === "QSR_AUV_PROOF" && auvSales !== undefined) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          const avgU = sched.begUnits && sched.begUnits > 0 ? (sched.begUnits + effUnitFail.expected) / 2 : undefined;
          const expEnd = (auvSales * annF) / effUnitFail.expected;
          const expAvg = avgU ? (auvSales * annF) / avgU : undefined;
          if (
            Math.abs(c.actual - expEnd) <= Math.max(5000, 0.02 * Math.abs(c.actual)) ||
            (expAvg !== undefined && Math.abs(c.actual - expAvg) <= Math.max(5000, 0.02 * Math.abs(c.actual)))
          ) {
            return true;
          }
        }
      }
      if (sysFail && typeof sysFail.expected === "number" && sysFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "QSR_AUV_PROOF" && sched.endUnits && sched.endUnits > 0) {
          const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
          const avgU = sched.begUnits && sched.begUnits > 0 ? (sched.begUnits + sched.endUnits) / 2 : undefined;
          const expEnd = (sysFail.expected * annF) / sched.endUnits;
          const expAvg = avgU ? (sysFail.expected * annF) / avgU : undefined;
          if (
            Math.abs(c.actual - expEnd) <= Math.max(5000, 0.02 * Math.abs(c.actual)) ||
            (expAvg !== undefined && Math.abs(c.actual - expAvg) <= Math.max(5000, 0.02 * Math.abs(c.actual)))
          ) {
            return true;
          }
        }
        if (c.accountKey === "QSR_GA_PCT_SYS_PROOF" && sched.gaOutflow !== undefined) {
          if (Math.abs(c.actual - sched.gaOutflow / sysFail.expected) <= 0.005) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "QSR_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / revFail.expected) <= 0.005) return true;
        }
        if (c.accountKey === "QSR_GA_PCT_REV_PROOF" && sched.gaOutflow !== undefined) {
          if (Math.abs(c.actual - sched.gaOutflow / revFail.expected) <= 0.005) return true;
        }
      }
      const restBaseSales = sched?.companySales && sched.companySales > 0 ? sched.companySales : !sched?.franchisedUnits && sched?.totalRevenue && sched.totalRevenue > 0 ? sched.totalRevenue : undefined;
      if (rpFail && typeof rpFail.expected === "number" && restBaseSales && typeof c.actual === "number") {
        if (c.accountKey === "QSR_RESTAURANT_MARGIN_PROOF" && Math.abs(c.actual - rpFail.expected / restBaseSales) <= 0.005) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "QSR_FCF_CONVERSION_PROOF" && Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        const annF = sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
        if (c.accountKey === "QSR_NET_LEVERAGE_PROOF" && Math.abs(c.actual - ndFail.expected / (sched.adjEbitda * annF)) <= 0.08) return true;
      }
      return false;
    };
    const qsrIndepFails = qsrFails.filter((c) => !isCascadingQsrDerived(c)).length;
    const qsrDerivedFails = qsrFails.length - qsrIndepFails;
    const qsrScore = Math.max(0, Math.round(100 - qsrIndepFails * 25 - qsrDerivedFails * 8 - restaurantQsrAudit.warningCount * 8));
    const qsrTags: string[] = [];
    if (restaurantQsrAudit.metrics.latestEndUnits !== undefined) qsrTags.push(`${Math.round(restaurantQsrAudit.metrics.latestEndUnits).toLocaleString("en-US")} Units`);
    if (restaurantQsrAudit.metrics.latestFranchisedMixPct !== undefined) qsrTags.push(`Franch ${(restaurantQsrAudit.metrics.latestFranchisedMixPct * 100).toFixed(1)}%`);
    if (restaurantQsrAudit.metrics.latestRestaurantMarginPct !== undefined) qsrTags.push(`Rest Mgn ${(restaurantQsrAudit.metrics.latestRestaurantMarginPct * 100).toFixed(1)}%`);
    if (restaurantQsrAudit.metrics.latestNetLeverageX !== undefined) qsrTags.push(`Lev ${restaurantQsrAudit.metrics.latestNetLeverageX.toFixed(2)}x`);
    pillars.push({
      id: "RESTAURANT_QSR_FRANCHISE",
      name: "Restaurants, QSR & Franchises",
      status: restaurantQsrAudit.overallStatus,
      score: qsrScore,
      weight: 1,
      passCount: restaurantQsrAudit.passCount,
      warningCount: restaurantQsrAudit.warningCount,
      failCount: restaurantQsrAudit.failCount,
      headline: `${restaurantQsrAudit.metrics.standardLabel} (${restaurantQsrAudit.metrics.periodCount} periods${qsrTags.length > 0 ? ` · ${qsrTags.join(" · ")}` : ""}): ${restaurantQsrAudit.passCount} Pass · ${restaurantQsrAudit.warningCount} Warn · ${restaurantQsrAudit.failCount} Fail`,
    });
    for (const c of restaurantQsrAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingQsrDerived(c);
        pushFlag("RESTAURANT_QSR_FRANCHISE", "Restaurants, QSR & Franchises", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("RESTAURANT_QSR_FRANCHISE", "Restaurants, QSR & Franchises", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "RESTAURANT_QSR_FRANCHISE",
      name: "Restaurants, QSR & Franchises",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Restaurant, QSR, Franchise System or Foodservice Chain (Systemwide Sales, AUV, Comp Traffic/Ticket, Royalty Rate or Restaurant-Level Margin) schedule detected.",
    });
  }

  // ── Pillar 68: Institutional Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail Audit (Weight 1 — 25×2% + 50×1% = 100%) ──
  const groceryPharmacyAudit = runGroceryPharmacyAudit(input, { materiality: safeMateriality });
  if (groceryPharmacyAudit.overallStatus !== "INCOMPLETE") {
    for (const w of groceryPharmacyAudit.warnings) addWarning(w);
    const grocFails = groceryPharmacyAudit.checks.filter((c) => c.status === "FAIL");
    const grocFailMap = new Map<string, (typeof grocFails)[number]>();
    for (const f of grocFails) grocFailMap.set(`${f.sheet}::${f.period}::${f.accountKey}`, f);
    const grocSchedMap = new Map<string, (typeof groceryPharmacyAudit.schedule)[number]>();
    for (const s of groceryPharmacyAudit.schedule) grocSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingGrocDerived = (c: (typeof grocFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = grocSchedMap.get(`${c.sheet}::${c.period}`);
      const storeRfFail = grocFailMap.get(k("GROC_STORE_ROLLFORWARD"));
      const revFail = grocFailMap.get(k("GROC_REV_MIX_PROOF"));
      const gpFail = grocFailMap.get(k("GROC_GROSS_PROFIT_PROOF"));
      const ebitFail = grocFailMap.get(k("GROC_EBIT_BRIDGE_PROOF"));
      const invTurnFail = grocFailMap.get(k("GROC_INV_TURNOVER_PROOF"));
      const fcfFail = grocFailMap.get(k("GROC_FCF_BRIDGE_PROOF"));
      const ndFail = grocFailMap.get(k("GROC_NET_DEBT_PROOF"));
      const annCandidates = (s: (typeof grocSchedMap extends Map<string, infer V> ? V : never)): number[] => {
        if (s.monthsInPeriod > 0 && s.monthsInPeriod < 12) return [12 / s.monthsInPeriod];
        if (s.weeksInPeriod === 53) return [52 / 53, 1];
        return [1];
      };
      const ebitMatchesGp = (gpVal: number, ebitActual: number, s: NonNullable<typeof sched>): boolean => {
        if (s.sgaOutflow === undefined) return false;
        const oth = s.otherOpex !== undefined ? Math.abs(s.otherOpex) : 0;
        const da = s.daExpense !== undefined ? Math.abs(s.daExpense) : 0;
        const cands = [gpVal - s.sgaOutflow - oth];
        if (da > 0) cands.push(gpVal - s.sgaOutflow - oth - da);
        return cands.some((imp) => Math.abs(ebitActual - imp) <= Math.max(s.moneyTol, 0.005 * Math.abs(imp)));
      };

      if (c.accountKey === "GROC_STORE_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        // Prior FY End Stores typo -> Carryforward derived from prior FY Rollforward
        const priorRf = grocFails.find((f) => f.sheet === c.sheet && f.accountKey === "GROC_STORE_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.01) return true;
        // Current FY Beg Stores typo -> Carryforward derived from current FY Rollforward (fixing current Beg Stores to c.expected ties current Rollforward!)
        if (storeRfFail && typeof storeRfFail.expected === "number" && typeof storeRfFail.actual === "number") {
          const adjCurExp = storeRfFail.expected - c.actual + c.expected;
          if (Math.abs(storeRfFail.actual - adjCurExp) <= 0.01) return true;
        }
      }
      if (c.accountKey === "GROC_SALES_PER_STORE_PROOF" && storeRfFail && typeof storeRfFail.expected === "number" && storeRfFail.expected > 0 && sched && typeof c.actual === "number") {
        const revBase = sched.totalRevenue ?? sched.groceryMerchSales;
        if (revBase !== undefined && annCandidates(sched).some((af) => Math.abs(c.actual as number - (revBase * af) / (storeRfFail.expected as number)) <= Math.max(5000, 0.02 * Math.abs(c.actual as number)))) return true;
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        const trueGp = !sched.grossProfitWasDerived && sched.grossProfit !== undefined
          ? sched.grossProfit
          : sched.cogs !== undefined
            ? trueRev - Math.abs(sched.cogs)
            : undefined;
        if (c.accountKey === "GROC_GROSS_PROFIT_PROOF" && sched.cogs !== undefined) {
          const impGp = trueRev - Math.abs(sched.cogs);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "GROC_GROSS_MARGIN_PROOF" && trueGp !== undefined) {
          if (Math.abs(c.actual - trueGp / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && sched.grossProfitWasDerived && trueGp !== undefined) {
          if (ebitMatchesGp(trueGp, c.actual, sched)) return true;
        } else if (c.accountKey === "GROC_SGA_PCT_PROOF" && sched.sgaOutflow !== undefined) {
          if (Math.abs(c.actual - sched.sgaOutflow / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "GROC_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "GROC_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "GROC_SALES_PER_STORE_PROOF" && sched.endStores && sched.endStores > 0) {
          if (annCandidates(sched).some((af) => Math.abs(c.actual as number - (trueRev * af) / sched.endStores!) <= Math.max(5000, 0.02 * Math.abs(c.actual as number)))) return true;
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "GROC_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && ebitMatchesGp(gpFail.expected, c.actual, sched)) {
          return true;
        }
        // COGS typo (when GP row is explicitly reported): implied true COGS = Total Revenue - reported GP
        if (!revFail && typeof gpFail.actual === "number" && sched.totalRevenue && sched.totalRevenue > 0 && sched.inventory && sched.inventory > 0) {
          const impTrueCogs = sched.totalRevenue - gpFail.actual;
          if (impTrueCogs > 0) {
            if (c.accountKey === "GROC_INV_TURNOVER_PROOF") {
              if (annCandidates(sched).some((af) => Math.abs(c.actual as number - (impTrueCogs * af) / sched.inventory!) <= Math.max(0.1, 0.02 * Math.abs(c.actual as number)))) return true;
            }
            if (c.accountKey === "GROC_DIO_PROOF") {
              if (annCandidates(sched).some((af) => {
                const d365 = (sched.inventory! / (impTrueCogs * af)) * 365;
                const d360 = (sched.inventory! / (impTrueCogs * af)) * 360;
                return Math.abs(c.actual as number - d365) <= Math.max(2.0, 0.02 * Math.abs(c.actual as number)) || Math.abs(c.actual as number - d360) <= Math.max(2.0, 0.02 * Math.abs(c.actual as number));
              })) return true;
            }
          }
        }
      }
      // COGS typo when no explicit GP row exists: Inv Turnover implies true COGS -> Gross Margin & EBIT Bridge & DIO are derived!
      if (!gpFail && !revFail && invTurnFail && typeof invTurnFail.actual === "number" && invTurnFail.actual > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "GROC_DIO_PROOF") {
          if (Math.abs(c.actual - 365 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual)) || Math.abs(c.actual - 360 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual))) return true;
        }
        if (sched.grossProfitWasDerived && sched.inventory && sched.inventory > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          for (const af of annCandidates(sched)) {
            const impTrueCogs = (invTurnFail.actual * sched.inventory) / af;
            const impTrueGp = sched.totalRevenue - impTrueCogs;
            if (c.accountKey === "GROC_GROSS_MARGIN_PROOF" && Math.abs(c.actual - impTrueGp / sched.totalRevenue) <= 0.005) return true;
            if (c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && ebitMatchesGp(impTrueGp, c.actual, sched)) return true;
          }
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (c.accountKey === "GROC_EBIT_MARGIN_PROOF" && Math.abs(c.actual - ebitFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (c.accountKey === "GROC_DIO_PROOF" && invTurnFail && typeof invTurnFail.actual === "number" && invTurnFail.actual > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - 365 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual)) || Math.abs(c.actual - 360 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual))) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (c.accountKey === "GROC_FCF_MARGIN_PROOF" && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "GROC_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs(c.actual as number - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const grocIndepFails = grocFails.filter((c) => !isCascadingGrocDerived(c)).length;
    const grocScore = Math.max(0, Math.round(100 - grocIndepFails * 25 - groceryPharmacyAudit.warningCount * 8));
    const grocTags: string[] = [];
    if (groceryPharmacyAudit.metrics.latestEndStores !== undefined) grocTags.push(`${Math.round(groceryPharmacyAudit.metrics.latestEndStores).toLocaleString("en-US")} Stores`);
    if (groceryPharmacyAudit.metrics.latestGrossMarginPct !== undefined) grocTags.push(`GM ${(groceryPharmacyAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (groceryPharmacyAudit.metrics.latestEbitMarginPct !== undefined) grocTags.push(`EBIT ${(groceryPharmacyAudit.metrics.latestEbitMarginPct * 100).toFixed(2)}%`);
    if (groceryPharmacyAudit.metrics.latestInvTurnover !== undefined) grocTags.push(`Inv ${groceryPharmacyAudit.metrics.latestInvTurnover.toFixed(1)}x`);
    pillars.push({
      id: "GROCERY_PHARMACY_CLUBS",
      name: "Grocery, Clubs, Pharmacy & C-Store",
      status: groceryPharmacyAudit.overallStatus,
      score: grocScore,
      weight: 1,
      passCount: groceryPharmacyAudit.passCount,
      warningCount: groceryPharmacyAudit.warningCount,
      failCount: groceryPharmacyAudit.failCount,
      headline: `${groceryPharmacyAudit.metrics.standardLabel} (${groceryPharmacyAudit.metrics.periodCount} periods${grocTags.length > 0 ? ` · ${grocTags.join(" · ")}` : ""}): ${groceryPharmacyAudit.passCount} Pass · ${groceryPharmacyAudit.warningCount} Warn · ${groceryPharmacyAudit.failCount} Fail`,
    });
    for (const c of groceryPharmacyAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingGrocDerived(c);
        pushFlag("GROCERY_PHARMACY_CLUBS", "Grocery, Clubs, Pharmacy & C-Store", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("GROCERY_PHARMACY_CLUBS", "Grocery, Clubs, Pharmacy & C-Store", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "GROCERY_PHARMACY_CLUBS",
      name: "Grocery, Clubs, Pharmacy & C-Store",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Grocery, Warehouse Club, Pharmacy Chain or Convenience Store (Membership Fees/ARPU, Fuel Gallons/CPG, Pharmacy Scripts, Inventory Turns or Retail Mix) schedule detected.",
    });
  }

  // ── Pillar 69: Institutional Automotive Dealerships, Mobility Retailers & Aftermarket Auto Parts Chains Audit (Weight 1 — 24×2% + 52×1% = 100%) ──
  const autoDealershipAudit = runAutoDealershipAudit(input, { materiality: safeMateriality });
  if (autoDealershipAudit.overallStatus !== "INCOMPLETE") {
    for (const w of autoDealershipAudit.warnings) addWarning(w);
    const autoFails = autoDealershipAudit.checks.filter((c) => c.status === "FAIL");
    const autoFailMap = new Map<string, (typeof autoFails)[number]>();
    for (const f of autoFails) autoFailMap.set(`${f.sheet}::${f.period}::${f.accountKey}`, f);
    const autoSchedMap = new Map<string, (typeof autoDealershipAudit.schedule)[number]>();
    for (const s of autoDealershipAudit.schedule) autoSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingAutoDerived = (c: (typeof autoFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = autoSchedMap.get(`${c.sheet}::${c.period}`);
      const storeRfFail = autoFailMap.get(k("AUTO_STORE_ROLLFORWARD"));
      const unitsFail = autoFailMap.get(k("AUTO_RETAIL_UNITS_MIX_PROOF"));
      const newRevFail = autoFailMap.get(k("AUTO_NEW_VEHICLE_REV_PROOF"));
      const usedRevFail = autoFailMap.get(k("AUTO_USED_VEHICLE_REV_PROOF"));
      const revFail = autoFailMap.get(k("AUTO_REV_MIX_PROOF"));
      const gpMixFail = autoFailMap.get(k("AUTO_GP_MIX_PROOF"));
      const gpFail = autoFailMap.get(k("AUTO_GROSS_PROFIT_PROOF")) ?? gpMixFail;
      const ebitFail = autoFailMap.get(k("AUTO_EBIT_BRIDGE_PROOF"));
      const invTurnFail = autoFailMap.get(k("AUTO_INV_TURNOVER_PROOF"));
      const fcfFail = autoFailMap.get(k("AUTO_FCF_BRIDGE_PROOF"));
      const ndFail = autoFailMap.get(k("AUTO_NET_DEBT_PROOF"));
      const annCandidates = (s: NonNullable<typeof sched>): number[] => {
        if (s.monthsInPeriod > 0 && s.monthsInPeriod < 12) return [12 / s.monthsInPeriod];
        if (s.weeksInPeriod === 53) return [52 / 53, 1];
        return [1];
      };
      const ebitMatchesGp = (gpVal: number, ebitActual: number, s: NonNullable<typeof sched>): boolean => {
        if (s.sgaOutflow === undefined) return false;
        const oth = s.otherOpex !== undefined ? s.otherOpex : 0;
        const da = s.daExpense !== undefined ? Math.abs(s.daExpense) : 0;
        const fp = s.floorplanInt !== undefined ? Math.abs(s.floorplanInt) : 0;
        const cands = [gpVal - s.sgaOutflow - oth];
        if (da > 0) cands.push(gpVal - s.sgaOutflow - oth - da);
        if (fp > 0) {
          for (const base of [...cands]) cands.push(base - fp);
        }
        return cands.some((imp) => Math.abs(ebitActual - imp) <= Math.max(s.moneyTol, 0.005 * Math.abs(imp)));
      };

      if (c.accountKey === "AUTO_STORE_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const priorRf = autoFails.find((f) => f.sheet === c.sheet && f.accountKey === "AUTO_STORE_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.01) return true;
        if (storeRfFail && typeof storeRfFail.expected === "number" && typeof storeRfFail.actual === "number") {
          const adjCurExp = storeRfFail.expected - c.actual + c.expected;
          if (Math.abs(storeRfFail.actual - adjCurExp) <= 0.01) return true;
        }
      }
      if (unitsFail && typeof unitsFail.expected === "number" && typeof unitsFail.actual === "number" && unitsFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_FI_PRU_PROOF" && sched.fiGp !== undefined) {
          if (Math.abs(c.actual - sched.fiGp / unitsFail.expected) <= Math.max(20, 0.02 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "AUTO_TOTAL_GPU_PROOF") {
          const gpSum = (sched.newVehicleGp ?? 0) + (sched.usedVehicleGp ?? 0) + (sched.fiGp ?? 0);
          if (gpSum > 0 && Math.abs(c.actual - gpSum / unitsFail.expected) <= Math.max(25, 0.02 * Math.abs(c.actual))) return true;
          if (sched.grossProfit !== undefined && Math.abs(c.actual - sched.grossProfit / unitsFail.expected) <= Math.max(25, 0.02 * Math.abs(c.actual))) return true;
        }
        // RT88-03: Single-cell NEW_UNITS or USED_UNITS typo -> Units Mix implies trueNewUnits / trueUsedUnits!
        if (sched.usedUnits !== undefined) {
          const impNewUnits = unitsFail.actual - sched.usedUnits;
          if (impNewUnits > 0) {
            if (c.accountKey === "AUTO_NEW_VEHICLE_REV_PROOF" && sched.newAsp !== undefined) {
              if (Math.abs(c.actual - impNewUnits * sched.newAsp) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
            }
            if (c.accountKey === "AUTO_NEW_GPU_PROOF" && sched.newVehicleGp !== undefined) {
              if (Math.abs(c.actual - sched.newVehicleGp / impNewUnits) <= Math.max(20, 0.02 * Math.abs(c.actual))) return true;
            }
          }
        }
        if (sched.newUnits !== undefined) {
          const impUsedUnits = unitsFail.actual - sched.newUnits;
          if (impUsedUnits > 0) {
            if (c.accountKey === "AUTO_USED_VEHICLE_REV_PROOF" && sched.usedAsp !== undefined) {
              if (Math.abs(c.actual - impUsedUnits * sched.usedAsp) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
            }
            if (c.accountKey === "AUTO_USED_GPU_PROOF" && sched.usedVehicleGp !== undefined) {
              if (Math.abs(c.actual - sched.usedVehicleGp / impUsedUnits) <= Math.max(20, 0.02 * Math.abs(c.actual))) return true;
            }
          }
        }
      }
      // RT88-03: Single-cell NEW_VEHICLE_REV or USED_VEHICLE_REV typo -> dedup AUTO_NEW/USED_VEHICLE_REV_PROOF from AUTO_REV_MIX_PROOF!
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_NEW_VEHICLE_REV_PROOF" && newRevFail && typeof newRevFail.expected === "number" && typeof newRevFail.actual === "number") {
          const adjRevExp = revFail.expected - newRevFail.actual + newRevFail.expected;
          if (Math.abs(revFail.actual - adjRevExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(revFail.actual))) return true;
        }
        if (c.accountKey === "AUTO_USED_VEHICLE_REV_PROOF" && usedRevFail && typeof usedRevFail.expected === "number" && typeof usedRevFail.actual === "number") {
          const adjRevExp = revFail.expected - usedRevFail.actual + usedRevFail.expected;
          if (Math.abs(revFail.actual - adjRevExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(revFail.actual))) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        const trueGp = !sched.grossProfitWasDerived && sched.grossProfit !== undefined
          ? sched.grossProfit
          : sched.cogs !== undefined
            ? trueRev - Math.abs(sched.cogs)
            : undefined;
        if (c.accountKey === "AUTO_GROSS_PROFIT_PROOF" && sched.cogs !== undefined) {
          const impGp = trueRev - Math.abs(sched.cogs);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "AUTO_GROSS_MARGIN_PROOF" && trueGp !== undefined) {
          if (Math.abs(c.actual - trueGp / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && sched.grossProfitWasDerived && trueGp !== undefined) {
          if (ebitMatchesGp(trueGp, c.actual, sched)) return true;
        } else if (c.accountKey === "AUTO_SGA_TO_REV_PROOF" && sched.sgaOutflow !== undefined) {
          if (Math.abs(c.actual - sched.sgaOutflow / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "AUTO_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "AUTO_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      // RT88-03: Single-cell FIXED_OPS_GP typo -> AUTO_GP_MIX_PROOF implies trueFixedOpsGp -> dedup FIXED_OPS_GM & FIXED_ABSORPTION!
      if (gpMixFail && typeof gpMixFail.expected === "number" && typeof gpMixFail.actual === "number" && sched && typeof c.actual === "number") {
        if (sched.fixedOpsGp !== undefined) {
          const impFixedGp = sched.fixedOpsGp + (gpMixFail.actual - gpMixFail.expected);
          if (impFixedGp > 0) {
            if (c.accountKey === "AUTO_FIXED_OPS_GM_PROOF" && sched.fixedOpsRev && sched.fixedOpsRev > 0) {
              if (Math.abs(c.actual - impFixedGp / sched.fixedOpsRev) <= 0.005) return true;
            }
            if (c.accountKey === "AUTO_FIXED_ABSORPTION_PROOF" && sched.sgaOutflow && sched.sgaOutflow > 0) {
              const fpAdd = sched.floorplanInt && sched.floorplanInt > 0 ? sched.floorplanInt : 0;
              if (
                Math.abs(c.actual - impFixedGp / sched.sgaOutflow) <= 0.005 ||
                (fpAdd > 0 && Math.abs(c.actual - impFixedGp / (sched.sgaOutflow + fpAdd)) <= 0.005)
              ) return true;
            }
          }
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_GP_MIX_PROOF" && gpFail.accountKey === "AUTO_GROSS_PROFIT_PROOF") {
          if (Math.abs((c.expected as number) - gpFail.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(gpFail.expected))) return true;
        }
        if (c.accountKey === "AUTO_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (c.accountKey === "AUTO_SGA_TO_GP_PROOF" && sched.sgaOutflow !== undefined && gpFail.expected > 0) {
          if (Math.abs(c.actual - sched.sgaOutflow / gpFail.expected) <= 0.005) return true;
        }
        if (c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && ebitMatchesGp(gpFail.expected, c.actual, sched)) return true;
        if (!revFail && gpFail.accountKey === "AUTO_GROSS_PROFIT_PROOF" && typeof gpFail.actual === "number" && sched.totalRevenue && sched.totalRevenue > 0 && sched.inventory && sched.inventory > 0) {
          const impTrueCogs = sched.totalRevenue - gpFail.actual;
          if (impTrueCogs > 0) {
            if (c.accountKey === "AUTO_INV_TURNOVER_PROOF") {
              if (annCandidates(sched).some((af) => Math.abs(c.actual as number - (impTrueCogs * af) / sched.inventory!) <= Math.max(0.1, 0.02 * Math.abs(c.actual as number)))) return true;
            }
            if (c.accountKey === "AUTO_DIO_PROOF") {
              if (annCandidates(sched).some((af) => {
                const d365 = (sched.inventory! / (impTrueCogs * af)) * 365;
                const d360 = (sched.inventory! / (impTrueCogs * af)) * 360;
                return Math.abs(c.actual as number - d365) <= Math.max(2.0, 0.02 * Math.abs(c.actual as number)) || Math.abs(c.actual as number - d360) <= Math.max(2.0, 0.02 * Math.abs(c.actual as number));
              })) return true;
            }
          }
        }
      }
      if (!gpFail && !revFail && invTurnFail && typeof invTurnFail.actual === "number" && invTurnFail.actual > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_DIO_PROOF") {
          if (Math.abs(c.actual - 365 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual)) || Math.abs(c.actual - 360 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual))) return true;
        }
        if (sched.grossProfitWasDerived && sched.inventory && sched.inventory > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          for (const af of annCandidates(sched)) {
            const impTrueCogs = (invTurnFail.actual * sched.inventory) / af;
            const impTrueGp = sched.totalRevenue - impTrueCogs;
            if (c.accountKey === "AUTO_GROSS_MARGIN_PROOF" && Math.abs(c.actual - impTrueGp / sched.totalRevenue) <= 0.005) return true;
            if (c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && ebitMatchesGp(impTrueGp, c.actual, sched)) return true;
          }
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && typeof ebitFail.actual === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_EBIT_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - ebitFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "AUTO_FLOORPLAN_COVERAGE_PROOF" && sched.floorplanInt && Math.abs(sched.floorplanInt) > 0 && Math.abs(c.actual - ebitFail.expected / Math.abs(sched.floorplanInt)) <= Math.max(0.15, 0.02 * Math.abs(c.actual))) return true;
        // RT88-03: Single-cell SGA_EXPENSE typo -> EBIT Bridge implies trueSga = sgaOutflow + (ebitFail.expected - ebitFail.actual)!
        if (!gpFail && sched.sgaOutflow !== undefined) {
          const impTrueSga = sched.sgaOutflow + (ebitFail.expected - ebitFail.actual);
          if (impTrueSga > 0) {
            if (c.accountKey === "AUTO_SGA_TO_GP_PROOF" && sched.grossProfit && sched.grossProfit > 0 && Math.abs(c.actual - impTrueSga / sched.grossProfit) <= 0.005) return true;
            if (c.accountKey === "AUTO_SGA_TO_REV_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - impTrueSga / sched.totalRevenue) <= 0.005) return true;
            if (c.accountKey === "AUTO_FIXED_ABSORPTION_PROOF" && sched.fixedOpsGp !== undefined) {
              const fpAdd = sched.floorplanInt && sched.floorplanInt > 0 ? sched.floorplanInt : 0;
              if (
                Math.abs(c.actual - sched.fixedOpsGp / impTrueSga) <= 0.005 ||
                (fpAdd > 0 && Math.abs(c.actual - sched.fixedOpsGp / (impTrueSga + fpAdd)) <= 0.005)
              ) return true;
            }
          }
        }
      }
      if (c.accountKey === "AUTO_DIO_PROOF" && invTurnFail && typeof invTurnFail.actual === "number" && invTurnFail.actual > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - 365 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual)) || Math.abs(c.actual - 360 / invTurnFail.actual) <= Math.max(2.0, 0.02 * Math.abs(c.actual))) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_FCF_MARGIN_PROOF" && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "AUTO_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs(c.actual as number - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const autoIndepFails = autoFails.filter((c) => !isCascadingAutoDerived(c)).length;
    const autoScore = Math.max(0, Math.round(100 - autoIndepFails * 25 - autoDealershipAudit.warningCount * 8));
    const autoTags: string[] = [];
    if (autoDealershipAudit.metrics.latestEndStores !== undefined) autoTags.push(`${Math.round(autoDealershipAudit.metrics.latestEndStores).toLocaleString("en-US")} Stores`);
    if (autoDealershipAudit.metrics.latestTotalRetailUnits !== undefined) autoTags.push(`${Math.round(autoDealershipAudit.metrics.latestTotalRetailUnits).toLocaleString("en-US")} Units`);
    if (autoDealershipAudit.metrics.latestSgaToGpPct !== undefined) autoTags.push(`SG&A/GP ${(autoDealershipAudit.metrics.latestSgaToGpPct * 100).toFixed(1)}%`);
    if (autoDealershipAudit.metrics.latestFixedAbsorptionPct !== undefined) autoTags.push(`Abs ${(autoDealershipAudit.metrics.latestFixedAbsorptionPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "AUTO_DEALERSHIPS_AFTERMARKET",
      name: "Auto Dealerships & Aftermarket Parts",
      status: autoDealershipAudit.overallStatus,
      score: autoScore,
      weight: 1,
      passCount: autoDealershipAudit.passCount,
      warningCount: autoDealershipAudit.warningCount,
      failCount: autoDealershipAudit.failCount,
      headline: `${autoDealershipAudit.metrics.standardLabel} (${autoDealershipAudit.metrics.periodCount} periods${autoTags.length > 0 ? ` · ${autoTags.join(" · ")}` : ""}): ${autoDealershipAudit.passCount} Pass · ${autoDealershipAudit.warningCount} Warn · ${autoDealershipAudit.failCount} Fail`,
    });
    for (const c of autoDealershipAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingAutoDerived(c);
        pushFlag("AUTO_DEALERSHIPS_AFTERMARKET", "Auto Dealerships & Aftermarket Parts", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("AUTO_DEALERSHIPS_AFTERMARKET", "Auto Dealerships & Aftermarket Parts", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AUTO_DEALERSHIPS_AFTERMARKET",
      name: "Auto Dealerships & Aftermarket Parts",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Automotive Dealership, Used Vehicle Retailer or Aftermarket Auto Parts (New/Used Units × ASP, GPU, F&I PRU, Fixed Ops Absorption, SG&A % GP or DIY/DIFM Mix) schedule detected.",
    });
  }

  // ── Pillar 70: Institutional B2B Information Services, Credit Rating Agencies, Credit Bureaus & Index Providers (Weight 1 — 23×2% + 54×1% = 100%) ──
  const infoServicesRatingsAudit = runInfoServicesRatingsAudit(input, { materiality: safeMateriality });
  if (infoServicesRatingsAudit.overallStatus !== "INCOMPLETE") {
    for (const w of infoServicesRatingsAudit.warnings) addWarning(w);
    const infoFails = infoServicesRatingsAudit.checks.filter((c) => c.status === "FAIL");
    const infoFailMap = new Map<string, (typeof infoFails)[number]>();
    for (const f of infoFails) infoFailMap.set(`${f.sheet}::${f.period}::${f.accountKey}`, f);
    const infoSchedMap = new Map<string, (typeof infoServicesRatingsAudit.schedule)[number]>();
    for (const s of infoServicesRatingsAudit.schedule) infoSchedMap.set(`${s.sheet}::${s.period}`, s);

    const isCascadingInfoDerived = (c: (typeof infoFails)[number]): boolean => {
      const k = (ak: string) => `${c.sheet}::${c.period}::${ak}`;
      const sched = infoSchedMap.get(`${c.sheet}::${c.period}`);
      const asvRfFail = infoFailMap.get(k("INFO_ASV_ROLLFORWARD"));
      const cliRfFail = infoFailMap.get(k("INFO_CLIENT_ROLLFORWARD"));
      const revFail = infoFailMap.get(k("INFO_REV_MIX_PROOF"));
      const issFail = infoFailMap.get(k("INFO_ISSUANCE_YIELD_PROOF"));
      const idxFail = infoFailMap.get(k("INFO_INDEX_FEE_PROOF"));
      const gpFail = infoFailMap.get(k("INFO_GROSS_PROFIT_PROOF"));
      const ebitFail = infoFailMap.get(k("INFO_EBIT_BRIDGE_PROOF"));
      const ebitdaFail = infoFailMap.get(k("INFO_EBITDA_BRIDGE_PROOF"));
      const fcfFail = infoFailMap.get(k("INFO_FCF_BRIDGE_PROOF"));
      const ndFail = infoFailMap.get(k("INFO_NET_DEBT_PROOF"));
      const annCandidates = (s: NonNullable<typeof sched>): number[] => {
        if (s.monthsInPeriod > 0 && s.monthsInPeriod < 12) return [12 / s.monthsInPeriod];
        if (s.weeksInPeriod === 53) return [52 / 53, 1];
        return [1];
      };
      const ebitMatchesGp = (gpVal: number, ebitActual: number, s: NonNullable<typeof sched>): boolean => {
        if (s.sgaOutflow === undefined) return false;
        const tech = s.techRdExpense !== undefined ? Math.abs(s.techRdExpense) : 0;
        const oth = s.otherOpex !== undefined ? s.otherOpex : 0;
        const da = s.daExpense !== undefined ? Math.abs(s.daExpense) : 0;
        const cands = [gpVal - s.sgaOutflow - tech - oth];
        if (da > 0) cands.push(gpVal - s.sgaOutflow - tech - oth - da);
        return cands.some((imp) => Math.abs(ebitActual - imp) <= Math.max(s.moneyTol, 0.005 * Math.abs(imp)));
      };

      if (c.accountKey === "INFO_ASV_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number" && sched) {
        const priorRf = infoFails.find((f) => f.sheet === c.sheet && f.accountKey === "INFO_ASV_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= Math.max(sched.moneyTol, 0.005 * Math.abs(priorRf.expected))) return true;
        if (asvRfFail && typeof asvRfFail.expected === "number" && typeof asvRfFail.actual === "number") {
          const adjCurExp = asvRfFail.expected - c.actual + c.expected;
          if (Math.abs(asvRfFail.actual - adjCurExp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(asvRfFail.actual))) return true;
        }
      }
      if (c.accountKey === "INFO_CLIENT_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const priorRf = infoFails.find((f) => f.sheet === c.sheet && f.accountKey === "INFO_CLIENT_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.01) return true;
        if (cliRfFail && typeof cliRfFail.expected === "number" && typeof cliRfFail.actual === "number") {
          const adjCurExp = cliRfFail.expected - c.actual + c.expected;
          if (Math.abs(cliRfFail.actual - adjCurExp) <= 0.01) return true;
        }
      }
      if (c.accountKey === "INFO_ARPC_PROOF" && typeof c.actual === "number" && sched) {
        if (asvRfFail && typeof asvRfFail.expected === "number" && sched.endClients && sched.endClients > 0) {
          if (Math.abs(c.actual - asvRfFail.expected / sched.endClients) <= Math.max(100, 0.02 * Math.abs(c.actual))) return true;
        }
        if (cliRfFail && typeof cliRfFail.expected === "number" && cliRfFail.expected > 0 && sched.endAsv !== undefined) {
          if (Math.abs(c.actual - sched.endAsv / cliRfFail.expected) <= Math.max(100, 0.02 * Math.abs(c.actual))) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "INFO_ISSUANCE_YIELD_PROOF" && issFail && typeof issFail.expected === "number" && typeof issFail.actual === "number") {
          const adjRevExp = revFail.expected - issFail.actual + issFail.expected;
          if (Math.abs(revFail.actual - adjRevExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(revFail.actual))) return true;
        }
        if (c.accountKey === "INFO_INDEX_FEE_PROOF" && idxFail && typeof idxFail.expected === "number" && typeof idxFail.actual === "number") {
          const adjRevExp = revFail.expected - idxFail.actual + idxFail.expected;
          if (Math.abs(revFail.actual - adjRevExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(revFail.actual))) return true;
        }
        const trueRev = revFail.expected;
        const trueGp = !sched.grossProfitWasDerived && sched.grossProfit !== undefined
          ? sched.grossProfit
          : sched.costOfServices !== undefined
            ? trueRev - Math.abs(sched.costOfServices)
            : undefined;
        if (c.accountKey === "INFO_RECURRING_MIX_PROOF" && sched.recurringRev !== undefined) {
          // RT89-05: Support single-typo in Total Revenue (trueRev = revFail.expected) OR in Recurring Rev / Asset-Based Rev (trueRev = revFail.actual, inferring true stream from revFail.actual minus other clean streams)!
          const recOnly = sched.recurringRev / trueRev;
          const recWithAb = sched.assetBasedRev !== undefined ? (sched.recurringRev + sched.assetBasedRev) / trueRev : recOnly;
          if (Math.abs(c.actual - recOnly) <= 0.005 || Math.abs(c.actual - recWithAb) <= 0.005) return true;
          if (revFail.actual > 0) {
            const txnVal = sched.transactionalRev ?? 0;
            const abVal = idxFail && typeof idxFail.expected === "number" ? idxFail.expected : (sched.assetBasedRev ?? 0);
            const othVal = sched.otherRev ?? 0;
            const impRec = revFail.actual - txnVal - abVal - othVal;
            if (impRec >= 0) {
              const impRecOnly = impRec / revFail.actual;
              const impRecWithAb = (impRec + abVal) / revFail.actual;
              if (Math.abs(c.actual - impRecOnly) <= 0.005 || Math.abs(c.actual - impRecWithAb) <= 0.005) return true;
            }
            const impRecPlusAb = (sched.recurringRev + abVal) / revFail.actual;
            if (Math.abs(c.actual - impRecPlusAb) <= 0.005) return true;
          }
        } else if (c.accountKey === "INFO_GROSS_PROFIT_PROOF" && sched.costOfServices !== undefined) {
          const impGp = trueRev - Math.abs(sched.costOfServices);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "INFO_GROSS_MARGIN_PROOF" && trueGp !== undefined) {
          if (Math.abs(c.actual - trueGp / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "INFO_EBIT_BRIDGE_PROOF" && sched.grossProfitWasDerived && trueGp !== undefined) {
          if (ebitMatchesGp(trueGp, c.actual, sched)) return true;
        } else if (c.accountKey === "INFO_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "INFO_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "INFO_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "INFO_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        }
        if (c.accountKey === "INFO_EBIT_BRIDGE_PROOF" && ebitMatchesGp(gpFail.expected, c.actual, sched)) return true;
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched && typeof c.actual === "number") {
        // RT89-05: Test both ebitFail.expected AND the D&A-included/excluded EBIT candidate (when +20%/+50% EBIT typo made INFO_EBIT_BRIDGE_PROOF pick the no-D&A candidate)!
        const ebitCands = [ebitFail.expected];
        if (sched.daExpense !== undefined) {
          const daAbs = Math.abs(sched.daExpense);
          ebitCands.push(ebitFail.expected - daAbs, ebitFail.expected + daAbs);
        }
        if (c.accountKey === "INFO_EBIT_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (ebitCands.some((ec) => Math.abs((c.actual as number) - ec / sched.totalRevenue!) <= 0.005)) return true;
        }
        if (c.accountKey === "INFO_EBITDA_BRIDGE_PROOF" && sched.daExpense !== undefined) {
          const da = Math.abs(sched.daExpense);
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          if (
            ebitCands.some(
              (ec) =>
                Math.abs((c.actual as number) - (ec + da)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number)) ||
                (sbc > 0 && Math.abs((c.actual as number) - (ec + da + sbc)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number))),
            )
          ) return true;
        }
      }
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && ebitdaFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "INFO_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - ebitdaFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "INFO_FCF_CONVERSION_PROOF" && sched.fcf !== undefined && Math.abs(c.actual - sched.fcf / ebitdaFail.expected) <= 0.005) return true;
        if (c.accountKey === "INFO_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && annCandidates(sched).some((af) => Math.abs(c.actual as number - sched.netDebt! / ((ebitdaFail.expected as number) * af)) <= 0.08)) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "INFO_FCF_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "INFO_FCF_CONVERSION_PROOF") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjNetIncome) <= 0.005) return true;
        }
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "INFO_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs(c.actual as number - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const infoIndepFails = infoFails.filter((c) => !isCascadingInfoDerived(c)).length;
    const infoScore = Math.max(0, Math.round(100 - infoIndepFails * 25 - infoServicesRatingsAudit.warningCount * 8));
    const infoTags: string[] = [];
    if (infoServicesRatingsAudit.metrics.latestRecurringMixPct !== undefined) infoTags.push(`Rec ${(infoServicesRatingsAudit.metrics.latestRecurringMixPct * 100).toFixed(1)}%`);
    if (infoServicesRatingsAudit.metrics.latestRetentionRatePct !== undefined) infoTags.push(`Ret ${(infoServicesRatingsAudit.metrics.latestRetentionRatePct * 100).toFixed(1)}%`);
    if (infoServicesRatingsAudit.metrics.latestEbitMarginPct !== undefined) infoTags.push(`EBIT ${(infoServicesRatingsAudit.metrics.latestEbitMarginPct * 100).toFixed(1)}%`);
    if (infoServicesRatingsAudit.metrics.latestFcfConversionPct !== undefined) infoTags.push(`FCF Conv ${(infoServicesRatingsAudit.metrics.latestFcfConversionPct * 100).toFixed(0)}%`);
    pillars.push({
      id: "INFO_SERVICES_RATINGS",
      name: "Info Services, Ratings & Indices",
      status: infoServicesRatingsAudit.overallStatus,
      score: infoScore,
      weight: 1,
      passCount: infoServicesRatingsAudit.passCount,
      warningCount: infoServicesRatingsAudit.warningCount,
      failCount: infoServicesRatingsAudit.failCount,
      headline: `${infoServicesRatingsAudit.metrics.standardLabel} (${infoServicesRatingsAudit.metrics.periodCount} periods${infoTags.length > 0 ? ` · ${infoTags.join(" · ")}` : ""}): ${infoServicesRatingsAudit.passCount} Pass · ${infoServicesRatingsAudit.warningCount} Warn · ${infoServicesRatingsAudit.failCount} Fail`,
    });
    for (const c of infoServicesRatingsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingInfoDerived(c);
        pushFlag("INFO_SERVICES_RATINGS", "Info Services, Ratings & Indices", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("INFO_SERVICES_RATINGS", "Info Services, Ratings & Indices", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "INFO_SERVICES_RATINGS",
      name: "Info Services, Ratings & Indices",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No B2B Information Services, Credit Rating Agency, Credit Bureau or Financial Index Provider (ASV/ACV Run-Rate, Recurring Mix, Ratings Issuance Yield, Index-Linked AUM Fees or Retention) schedule detected.",
    });
  }

  // ── Pillar 71: Institutional Financial Exchanges, Derivatives Clearinghouses & Market Infrastructure Audit (Weight 1 — 22×2% + 56×1% = 100% EXACT!) ──
  const exchangesMarketInfraAudit = runExchangesMarketInfraAudit(input, { materiality: safeMateriality });
  if (exchangesMarketInfraAudit.overallStatus !== "INCOMPLETE") {
    for (const w of exchangesMarketInfraAudit.warnings) addWarning(w);
    const exchFails = exchangesMarketInfraAudit.checks.filter((c) => c.status === "FAIL");
    const exchSchedByKey = new Map(exchangesMarketInfraAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const isCascadingExchDerived = (c: (typeof exchFails)[number]): boolean => {
      const samePeriodFails = exchFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const sched = exchSchedByKey.get(`${c.sheet}||${c.period}`);
      const volFail = samePeriodFails.find((f) => f.accountKey === "EXCH_TOTAL_VOL_PROOF");
      const clrFail = samePeriodFails.find((f) => f.accountKey === "EXCH_CLEARING_TXN_REV_PROOF");
      const capFail = samePeriodFails.find((f) => f.accountKey === "EXCH_CAPTURE_YIELD_PROOF");
      const mixFail = samePeriodFails.find((f) => f.accountKey === "EXCH_REV_MIX_PROOF");
      const netRevFail = samePeriodFails.find((f) => f.accountKey === "EXCH_NET_REV_PROOF");
      const opexFail = samePeriodFails.find((f) => f.accountKey === "EXCH_OPEX_SUM_PROOF");
      const ebitFail = samePeriodFails.find((f) => f.accountKey === "EXCH_EBIT_BRIDGE_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "EXCH_EBITDA_BRIDGE_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "EXCH_OCF_FCF_BRIDGE_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "EXCH_NET_DEBT_PROOF");
      const listRfFail = samePeriodFails.find((f) => f.accountKey === "EXCH_LISTED_COS_ROLLFORWARD");
      const annCandidates = (sc: NonNullable<typeof sched>) =>
        sc.monthsInPeriod > 0 && sc.monthsInPeriod < 12 ? [12 / sc.monthsInPeriod] : [1, 52 / 53];

      if (c.accountKey === "EXCH_LISTED_COS_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const priorRf = exchFails.find((f) => f.sheet === c.sheet && f.accountKey === "EXCH_LISTED_COS_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.01) return true;
        if (listRfFail && typeof listRfFail.expected === "number" && typeof listRfFail.actual === "number") {
          const adjCurExp = listRfFail.expected - c.actual + c.expected;
          if (Math.abs(listRfFail.actual - adjCurExp) <= 0.01) return true;
        }
      }
      if (c.accountKey === "EXCH_CLEARING_TXN_REV_PROOF" && volFail && typeof volFail.expected === "number" && sched?.rpc !== undefined && typeof c.actual === "number") {
        const expClr = volFail.expected * sched.rpc;
        if (Math.abs(c.actual - expClr) <= Math.max(sched.moneyTol, 0.015 * Math.abs(expClr))) return true;
      }
      // RT90-03: Suppress EXCH_REV_MIX_PROOF when EXCH_CLEARING_TXN_REV_PROOF or EXCH_CAPTURE_YIELD_PROOF explains the exact delta!
      if (c.accountKey === "EXCH_REV_MIX_PROOF" && sched && typeof c.expected === "number" && typeof c.actual === "number") {
        if (clrFail && typeof clrFail.expected === "number" && typeof clrFail.actual === "number") {
          const adjMixExp = c.expected - clrFail.actual + clrFail.expected;
          if (Math.abs(c.actual - adjMixExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
        if (capFail && typeof capFail.expected === "number" && typeof capFail.actual === "number") {
          const adjMixExp = c.expected - capFail.actual + capFail.expected;
          if (Math.abs(c.actual - adjMixExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
      }
      if (mixFail && typeof mixFail.expected === "number" && typeof mixFail.actual === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "EXCH_NET_REV_PROOF" && sched.txnBasedExp !== undefined) {
          const expNet = mixFail.expected - Math.abs(sched.txnBasedExp);
          if (Math.abs(c.actual - expNet) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "EXCH_RECURRING_MIX_PROOF") {
          const nonTxn = (sched.marketDataRev ?? 0) + (sched.listingsRev ?? 0) + (sched.marketTechRev ?? 0);
          const baseCandidates = [mixFail.expected, mixFail.actual, sched.netRevenue].filter((v): v is number => v !== undefined && v > 0);
          if (baseCandidates.some((b) => Math.abs((c.actual as number) - nonTxn / b) <= 0.005)) return true;
          if (mixFail.actual > 0) {
            const clrVal = clrFail && typeof clrFail.expected === "number" ? clrFail.expected : (sched.clearingTxnRev ?? 0);
            const impNonTxn = mixFail.actual - clrVal - (sched.otherRev ?? 0);
            const netBase = sched.netRevenue ?? mixFail.actual;
            if (impNonTxn >= 0 && netBase > 0 && Math.abs((c.actual as number) - impNonTxn / netBase) <= 0.005) return true;
          }
        }
      }
      const trueRev =
        netRevFail && typeof netRevFail.expected === "number" && netRevFail.expected > 0
          ? netRevFail.expected
          : mixFail && typeof mixFail.expected === "number" && mixFail.expected > 0 && !sched?.netRevenue
            ? mixFail.expected
            : undefined;
      if (trueRev !== undefined && sched && typeof c.actual === "number") {
        if (c.accountKey === "EXCH_RECURRING_MIX_PROOF") {
          const nonTxn = (sched.marketDataRev ?? 0) + (sched.listingsRev ?? 0) + (sched.marketTechRev ?? 0);
          if (Math.abs(c.actual - nonTxn / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EXCH_EBIT_BRIDGE_PROOF") {
          const opex = sched.totalOpex ?? ((sched.compExpense ?? 0) + (sched.techCommExpense ?? 0) + (sched.daExpense ?? 0) + (sched.otherOpex ?? 0));
          if (Math.abs(c.actual - (trueRev - opex)) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "EXCH_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EXCH_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EXCH_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      if (opexFail && typeof opexFail.expected === "number" && typeof opexFail.actual === "number" && sched && typeof c.actual === "number") {
        const revB = sched.netRevenue ?? sched.grossRevenue;
        if (c.accountKey === "EXCH_EBIT_BRIDGE_PROOF" && revB !== undefined) {
          if (Math.abs(c.actual - (revB - opexFail.expected)) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
        // RT90-05: Suppress EXCH_EBITDA_BRIDGE_PROOF when a single typo in D&A explains both EXCH_OPEX_SUM_PROOF and EXCH_EBITDA_BRIDGE_PROOF!
        if (c.accountKey === "EXCH_EBITDA_BRIDGE_PROOF" && sched.ebit !== undefined && sched.daExpense !== undefined) {
          const daDelta = opexFail.expected - opexFail.actual;
          const trueDa = Math.abs(sched.daExpense) - daDelta;
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          if (
            trueDa >= 0 &&
            (Math.abs(c.actual - (sched.ebit + trueDa)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual)) ||
              (sbc > 0 && Math.abs(c.actual - (sched.ebit + trueDa + sbc)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual))))
          ) {
            return true;
          }
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched && typeof c.actual === "number") {
        const revB = sched.netRevenue ?? sched.grossRevenue;
        if (c.accountKey === "EXCH_EBIT_MARGIN_PROOF" && revB && revB > 0 && Math.abs(c.actual - ebitFail.expected / revB) <= 0.005) return true;
        if (c.accountKey === "EXCH_EBITDA_BRIDGE_PROOF" && sched.daExpense !== undefined) {
          const da = Math.abs(sched.daExpense);
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          if (
            Math.abs(c.actual - (ebitFail.expected + da)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual)) ||
            (sbc > 0 && Math.abs(c.actual - (ebitFail.expected + da + sbc)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual)))
          ) return true;
        }
      }
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && ebitdaFail.expected > 0 && sched && typeof c.actual === "number") {
        const revB = sched.netRevenue ?? sched.grossRevenue;
        if (c.accountKey === "EXCH_EBITDA_MARGIN_PROOF" && revB && revB > 0 && Math.abs(c.actual - ebitdaFail.expected / revB) <= 0.005) return true;
        if (c.accountKey === "EXCH_FCF_CONVERSION_PROOF" && sched.fcf !== undefined && Math.abs(c.actual - sched.fcf / ebitdaFail.expected) <= 0.005) return true;
        if (c.accountKey === "EXCH_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && annCandidates(sched).some((af) => Math.abs((c.actual as number) - sched.netDebt! / ((ebitdaFail.expected as number) * af)) <= 0.08)) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched && typeof c.actual === "number") {
        const revB = sched.netRevenue ?? sched.grossRevenue;
        if (c.accountKey === "EXCH_FCF_MARGIN_PROOF" && revB && revB > 0 && Math.abs(c.actual - fcfFail.expected / revB) <= 0.005) return true;
        if (c.accountKey === "EXCH_FCF_CONVERSION_PROOF") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjNetIncome) <= 0.005) return true;
        }
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "EXCH_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs((c.actual as number) - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const exchIndepFails = exchFails.filter((c) => !isCascadingExchDerived(c)).length;
    const exchScore = Math.max(0, Math.round(100 - exchIndepFails * 25 - exchangesMarketInfraAudit.warningCount * 8));
    const exchTags: string[] = [];
    if (exchangesMarketInfraAudit.metrics.latestNonTxnMixPct !== undefined) exchTags.push(`Non-Txn ${(exchangesMarketInfraAudit.metrics.latestNonTxnMixPct * 100).toFixed(1)}%`);
    if (exchangesMarketInfraAudit.metrics.latestEbitMarginPct !== undefined) exchTags.push(`EBIT ${(exchangesMarketInfraAudit.metrics.latestEbitMarginPct * 100).toFixed(1)}%`);
    if (exchangesMarketInfraAudit.metrics.latestFcfConversionPct !== undefined) exchTags.push(`FCF Conv ${(exchangesMarketInfraAudit.metrics.latestFcfConversionPct * 100).toFixed(0)}%`);
    pillars.push({
      id: "EXCHANGES_MARKET_INFRA",
      name: "Exchanges & Clearinghouses",
      status: exchangesMarketInfraAudit.overallStatus,
      score: exchScore,
      weight: 1,
      passCount: exchangesMarketInfraAudit.passCount,
      warningCount: exchangesMarketInfraAudit.warningCount,
      failCount: exchangesMarketInfraAudit.failCount,
      headline: `Financial Exchanges & Market Infrastructure (${exchangesMarketInfraAudit.metrics.periodCount} periods${exchTags.length > 0 ? ` · ${exchTags.join(" · ")}` : ""}): ${exchangesMarketInfraAudit.passCount} Pass · ${exchangesMarketInfraAudit.warningCount} Warn · ${exchangesMarketInfraAudit.failCount} Fail`,
    });
    for (const c of exchangesMarketInfraAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingExchDerived(c);
        pushFlag("EXCHANGES_MARKET_INFRA", "Exchanges & Clearinghouses", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("EXCHANGES_MARKET_INFRA", "Exchanges & Clearinghouses", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EXCHANGES_MARKET_INFRA",
      name: "Exchanges & Clearinghouses",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Financial Exchange, Derivatives Clearinghouse (CCP) or Market Infrastructure (ADV × Trading Days, RPC, Net Revenue Less Transaction-Based Expenses, Capture Yield or Clearing Safeguard Pool) schedule detected.",
    });
  }

  // ── Pillar 72: Institutional MedTech, Robotic Surgery, Medical Devices & Clinical Diagnostics Audit (Weight 1 — 21×2% + 58×1% = 100% EXACT!) ──
  const medtechDevicesAudit = runMedtechDevicesAudit(input, { materiality: safeMateriality });
  if (medtechDevicesAudit.overallStatus !== "INCOMPLETE") {
    for (const w of medtechDevicesAudit.warnings) addWarning(w);
    const medtFails = medtechDevicesAudit.checks.filter((c) => c.status === "FAIL");
    const medtSchedByKey = new Map(medtechDevicesAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const isCascadingMedtDerived = (c: (typeof medtFails)[number]): boolean => {
      const samePeriodFails = medtFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const sched = medtSchedByKey.get(`${c.sheet}||${c.period}`);
      const ibRfFail = samePeriodFails.find((f) => f.accountKey === "MEDT_INSTALLED_BASE_ROLLFORWARD");
      const utilFail = samePeriodFails.find((f) => f.accountKey === "MEDT_UTILIZATION_PROOF");
      const capRevFail = samePeriodFails.find((f) => f.accountKey === "MEDT_CAPITAL_REV_PROOF");
      const consRevFail = samePeriodFails.find((f) => f.accountKey === "MEDT_CONSUMABLES_REV_PROOF");
      const revFail = samePeriodFails.find((f) => f.accountKey === "MEDT_REV_MIX_PROOF");
      const gpFail = samePeriodFails.find((f) => f.accountKey === "MEDT_GROSS_PROFIT_PROOF");
      const rdPctFail = samePeriodFails.find((f) => f.accountKey === "MEDT_RD_INTENSITY_PROOF");
      const sgaPctFail = samePeriodFails.find((f) => f.accountKey === "MEDT_SGA_INTENSITY_PROOF");
      const ebitFail = samePeriodFails.find((f) => f.accountKey === "MEDT_EBIT_BRIDGE_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "MEDT_EBITDA_BRIDGE_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "MEDT_FCF_BRIDGE_PROOF");
      const turnsFail = samePeriodFails.find((f) => f.accountKey === "MEDT_INV_TURNS_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "MEDT_NET_DEBT_PROOF");
      const annCandidates = (sc: NonNullable<typeof sched>) =>
        sc.monthsInPeriod > 0 && sc.monthsInPeriod < 12 ? [12 / sc.monthsInPeriod] : [1, 52 / 53];

      if (c.accountKey === "MEDT_INSTALLED_BASE_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const priorRf = medtFails.find((f) => f.sheet === c.sheet && f.accountKey === "MEDT_INSTALLED_BASE_ROLLFORWARD" && typeof f.expected === "number" && f.actual === c.expected);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.01) return true;
        if (ibRfFail && typeof ibRfFail.expected === "number" && typeof ibRfFail.actual === "number") {
          const adjCurExp = ibRfFail.expected - c.actual + c.expected;
          if (Math.abs(ibRfFail.actual - adjCurExp) <= 0.01) return true;
        }
      }
      // RT91-07 (1): MEDT_UTILIZATION_PROOF cascades from MEDT_INSTALLED_BASE_ROLLFORWARD (typo on BEG_INSTALLED_BASE or END_INSTALLED_BASE)
      if (c.accountKey === "MEDT_UTILIZATION_PROOF" && ibRfFail && typeof ibRfFail.expected === "number" && typeof ibRfFail.actual === "number" && sched && sched.procsPerSystem && sched.procsPerSystem > 0 && typeof c.actual === "number") {
        const impEnd = ibRfFail.expected;
        const impBeg = sched.begInstalledBase !== undefined ? sched.begInstalledBase + (ibRfFail.actual - ibRfFail.expected) : undefined;
        const baseCands: number[] = [];
        if (impEnd > 0) {
          baseCands.push(impEnd);
          if (sched.begInstalledBase !== undefined && sched.begInstalledBase > 0) baseCands.push((sched.begInstalledBase + impEnd) / 2);
        }
        if (impBeg !== undefined && impBeg > 0 && sched.endInstalledBase !== undefined && sched.endInstalledBase > 0) {
          baseCands.push((impBeg + sched.endInstalledBase) / 2);
        }
        const utilTol = Math.max(100, 0.025 * Math.abs(c.actual));
        for (const af of annCandidates(sched)) {
          for (const b of baseCands) {
            if (Math.abs(c.actual - (b * sched.procsPerSystem) / af) <= utilTol) return true;
          }
        }
      }
      // RT91-07 (2): MEDT_CAPITAL_REV_PROOF cascades from MEDT_INSTALLED_BASE_ROLLFORWARD (typo on SYSTEMS_PLACED)
      if (c.accountKey === "MEDT_CAPITAL_REV_PROOF" && ibRfFail && typeof ibRfFail.expected === "number" && typeof ibRfFail.actual === "number" && sched && sched.systemsPlaced !== undefined && sched.systemAsp !== undefined && typeof c.actual === "number") {
        const impPlaced = sched.systemsPlaced + (ibRfFail.actual - ibRfFail.expected);
        const expCap = impPlaced * sched.systemAsp;
        if (Math.abs(c.actual - expCap) <= Math.max(sched.moneyTol, 0.02 * Math.abs(expCap))) return true;
      }
      // RT91-07 (3): MEDT_CONSUMABLES_REV_PROOF cascades from MEDT_UTILIZATION_PROOF testing BOTH End IB and Avg IB × Procs/System
      if (c.accountKey === "MEDT_CONSUMABLES_REV_PROOF" && utilFail && sched?.revPerProcedure !== undefined && typeof c.actual === "number") {
        const procCands: number[] = [];
        if (typeof utilFail.expected === "number") procCands.push(utilFail.expected);
        if (sched.procsPerSystem && sched.procsPerSystem > 0) {
          for (const af of annCandidates(sched)) {
            if (sched.endInstalledBase && sched.endInstalledBase > 0) procCands.push((sched.endInstalledBase * sched.procsPerSystem) / af);
            if (sched.begInstalledBase && sched.begInstalledBase > 0 && sched.endInstalledBase && sched.endInstalledBase > 0) {
              procCands.push((((sched.begInstalledBase + sched.endInstalledBase) / 2) * sched.procsPerSystem) / af);
            }
          }
        }
        for (const pc of procCands) {
          const expCons = pc * sched.revPerProcedure;
          if (Math.abs(c.actual - expCons) <= Math.max(sched.moneyTol, 0.02 * Math.abs(expCons))) return true;
        }
      }
      if (c.accountKey === "MEDT_REV_MIX_PROOF" && sched && typeof c.expected === "number" && typeof c.actual === "number") {
        if (capRevFail && typeof capRevFail.expected === "number" && typeof capRevFail.actual === "number") {
          const adjExp = c.expected - capRevFail.actual + capRevFail.expected;
          if (Math.abs(c.actual - adjExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
        if (consRevFail && typeof consRevFail.expected === "number" && typeof consRevFail.actual === "number") {
          const adjExp = c.expected - consRevFail.actual + consRevFail.expected;
          if (Math.abs(c.actual - adjExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
      }
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        if (c.accountKey === "MEDT_RECURRING_MIX_PROOF") {
          const recSum = (sched.consumablesRev ?? 0) + (sched.serviceRev ?? 0);
          if (Math.abs(c.actual - recSum / trueRev) <= 0.005) return true;
          if (revFail.actual > 0) {
            const consTrue = consRevFail && typeof consRevFail.expected === "number" ? consRevFail.expected : (sched.consumablesRev ?? 0);
            const impRec = consTrue + (sched.serviceRev ?? 0);
            if (Math.abs(c.actual - impRec / revFail.actual) <= 0.005) return true;
            // RT91-07 (4): Typo on SERVICE_REV (or CONSUMABLES_REV without consRevFail) solved via revFail.actual - capital - other
            const impRecFromTot = revFail.actual - (sched.capitalSystemsRev ?? 0) - (sched.otherRev ?? 0);
            if (Math.abs(c.actual - impRecFromTot / revFail.actual) <= 0.005) return true;
          }
        } else if (c.accountKey === "MEDT_GROSS_PROFIT_PROOF" && sched.costOfSales !== undefined) {
          const impGp = trueRev - Math.abs(sched.costOfSales);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "MEDT_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "MEDT_RD_INTENSITY_PROOF" && sched.rdExpense !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.rdExpense) / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "MEDT_SGA_INTENSITY_PROOF" && sched.sgaExpense !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.sgaExpense) / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "MEDT_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "MEDT_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "MEDT_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      // RT91-07 (6): MEDT_EBIT_BRIDGE_PROOF cascades from MEDT_RD_INTENSITY_PROOF or MEDT_SGA_INTENSITY_PROOF (typo on RD_EXPENSE or SGA_EXPENSE)
      if (c.accountKey === "MEDT_EBIT_BRIDGE_PROOF" && sched && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const gpBase =
          sched.grossProfit !== undefined
            ? sched.grossProfit
            : sched.costOfSales !== undefined
              ? sched.totalRevenue - Math.abs(sched.costOfSales)
              : undefined;
        if (gpBase !== undefined) {
          const othD = sched.otherOpex ?? 0;
          const daD = sched.daExpense !== undefined ? Math.abs(sched.daExpense) : 0;
          const testEbit = (rdVal: number, sgaVal: number): boolean => {
            const e1 = gpBase - rdVal - sgaVal - othD;
            const e2 = e1 - daD;
            return (
              Math.abs((c.actual as number) - e1) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)) ||
              Math.abs((c.actual as number) - e2) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number))
            );
          };
          if (rdPctFail && typeof rdPctFail.actual === "number") {
            const impRd = rdPctFail.actual * sched.totalRevenue;
            if (testEbit(impRd, Math.abs(sched.sgaExpense ?? 0))) return true;
          }
          if (sgaPctFail && typeof sgaPctFail.actual === "number") {
            const impSga = sgaPctFail.actual * sched.totalRevenue;
            if (testEbit(Math.abs(sched.rdExpense ?? 0), impSga)) return true;
          }
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "MEDT_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "MEDT_EBIT_BRIDGE_PROOF") {
          const rdD = sched.rdExpense ?? 0;
          const sgaD = sched.sgaExpense ?? 0;
          const othD = sched.otherOpex ?? 0;
          const daD = sched.daExpense ?? 0;
          const e1 = gpFail.expected - rdD - sgaD - othD;
          const e2 = e1 - daD;
          if (
            Math.abs(c.actual - e1) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual)) ||
            Math.abs(c.actual - e2) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))
          ) return true;
        }
        // RT91-07 (5a): MEDT_INV_TURNS_PROOF cascades from MEDT_GROSS_PROFIT_PROOF (typo on COST_OF_SALES)
        if (c.accountKey === "MEDT_INV_TURNS_PROOF" && sched.totalRevenue !== undefined && sched.inventory && sched.inventory > 0 && typeof gpFail.actual === "number") {
          const impCos = sched.totalRevenue - gpFail.actual;
          if (impCos > 0) {
            const sheetScheds = medtechDevicesAudit.schedule.filter((s) => s.sheet === c.sheet);
            const curIdx = sheetScheds.findIndex((s) => s.period === c.period);
            const prevInv = curIdx > 0 ? sheetScheds[curIdx - 1]?.inventory : undefined;
            const invBases = [sched.inventory, ...(prevInv && prevInv > 0 ? [(prevInv + sched.inventory) / 2] : [])];
            for (const af of annCandidates(sched)) {
              for (const ib of invBases) {
                const expT = (impCos * af) / ib;
                if (Math.abs(c.actual - expT) <= Math.max(0.06, 0.02 * Math.abs(expT))) return true;
              }
            }
          }
        }
      }
      // RT91-07 (5b): Cross-period MEDT_INV_TURNS_PROOF cascade (typo on prior-period INVENTORY affecting FY25 avgInvVal!)
      if (c.accountKey === "MEDT_INV_TURNS_PROOF" && sched && sched.costOfSales !== undefined && sched.inventory && sched.inventory > 0 && typeof c.actual === "number") {
        const sheetScheds = medtechDevicesAudit.schedule.filter((s) => s.sheet === c.sheet);
        const curIdx = sheetScheds.findIndex((s) => s.period === c.period);
        const prevSched = curIdx > 0 ? sheetScheds[curIdx - 1] : undefined;
        if (prevSched && prevSched.costOfSales !== undefined) {
          const priorTurnsFail = medtFails.find((f) => f.sheet === c.sheet && f.period === prevSched.period && f.accountKey === "MEDT_INV_TURNS_PROOF" && typeof f.actual === "number" && f.actual > 0);
          if (priorTurnsFail && typeof priorTurnsFail.actual === "number") {
            const effCurCos = Math.abs(sched.costOfSales);
            const effPrevCos = Math.abs(prevSched.costOfSales);
            for (const pAf of annCandidates(prevSched)) {
              const impPrevInv = (effPrevCos * pAf) / priorTurnsFail.actual;
              if (impPrevInv > 0) {
                const impAvgInv = (impPrevInv + sched.inventory) / 2;
                for (const af of annCandidates(sched)) {
                  const expT = (effCurCos * af) / impAvgInv;
                  if (Math.abs(c.actual - expT) <= Math.max(0.06, 0.02 * Math.abs(expT))) return true;
                }
              }
            }
          }
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched && typeof c.actual === "number") {
        const ebitCands = [ebitFail.expected];
        if (sched.daExpense !== undefined) {
          const daAbs = Math.abs(sched.daExpense);
          ebitCands.push(ebitFail.expected - daAbs, ebitFail.expected + daAbs);
        }
        if (c.accountKey === "MEDT_EBIT_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (ebitCands.some((ec) => Math.abs((c.actual as number) - ec / sched.totalRevenue!) <= 0.005)) return true;
        }
        if (c.accountKey === "MEDT_EBITDA_BRIDGE_PROOF" && sched.daExpense !== undefined) {
          const da = Math.abs(sched.daExpense);
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          if (
            ebitCands.some(
              (ec) =>
                Math.abs((c.actual as number) - (ec + da)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number)) ||
                (sbc > 0 && Math.abs((c.actual as number) - (ec + da + sbc)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number))),
            )
          ) return true;
        }
      }
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && ebitdaFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "MEDT_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - ebitdaFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "MEDT_FCF_CONVERSION_PROOF" && sched.fcf !== undefined && Math.abs(c.actual - sched.fcf / ebitdaFail.expected) <= 0.005) return true;
        if (c.accountKey === "MEDT_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && annCandidates(sched).some((af) => Math.abs((c.actual as number) - sched.netDebt! / ((ebitdaFail.expected as number) * af)) <= 0.08)) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "MEDT_FCF_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "MEDT_FCF_CONVERSION_PROOF") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjNetIncome) <= 0.005) return true;
        }
      }
      if (turnsFail && typeof turnsFail.expected === "number" && turnsFail.expected > 0 && typeof c.actual === "number") {
        if (c.accountKey === "MEDT_DIO_PROOF" && (Math.abs(c.actual - 365 / turnsFail.expected) <= 2.5 || Math.abs(c.actual - 360 / turnsFail.expected) <= 2.5)) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "MEDT_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs((c.actual as number) - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const medtIndepFails = medtFails.filter((c) => !isCascadingMedtDerived(c)).length;
    const medtScore = Math.max(0, Math.round(100 - medtIndepFails * 25 - medtechDevicesAudit.warningCount * 8));
    const medtTags: string[] = [];
    if (medtechDevicesAudit.metrics.latestRecurringMixPct !== undefined) medtTags.push(`Rec ${(medtechDevicesAudit.metrics.latestRecurringMixPct * 100).toFixed(1)}%`);
    if (medtechDevicesAudit.metrics.latestGrossMarginPct !== undefined) medtTags.push(`GM ${(medtechDevicesAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (medtechDevicesAudit.metrics.latestRdPctRev !== undefined) medtTags.push(`R&D ${(medtechDevicesAudit.metrics.latestRdPctRev * 100).toFixed(1)}%`);
    pillars.push({
      id: "MEDTECH_DEVICES_DIAG",
      name: "MedTech & Medical Devices",
      status: medtechDevicesAudit.overallStatus,
      score: medtScore,
      weight: 1,
      passCount: medtechDevicesAudit.passCount,
      warningCount: medtechDevicesAudit.warningCount,
      failCount: medtechDevicesAudit.failCount,
      headline: `MedTech, Robotic Surgery & Diagnostics (${medtechDevicesAudit.metrics.periodCount} periods${medtTags.length > 0 ? ` · ${medtTags.join(" · ")}` : ""}): ${medtechDevicesAudit.passCount} Pass · ${medtechDevicesAudit.warningCount} Warn · ${medtechDevicesAudit.failCount} Fail`,
    });
    for (const c of medtechDevicesAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingMedtDerived(c);
        pushFlag("MEDTECH_DEVICES_DIAG", "MedTech & Medical Devices", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("MEDTECH_DEVICES_DIAG", "MedTech & Medical Devices", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "MEDTECH_DEVICES_DIAG",
      name: "MedTech & Medical Devices",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No MedTech, Robotic Surgery, Medical Devices or Clinical Diagnostics (Installed Base Rollforward, Procedures × Rev/Procedure, Capital vs Consumables Mix, R&D Intensity or Consignment DIO) schedule detected.",
    });
  }

  // ── Pillar 73: Institutional Engineering, EPC Infrastructure, Specialty Construction & Materials Aggregates Audit (Weight 1 — 20×2% + 60×1% = 100% EXACT!) ──
  const epcConstructionAudit = runEpcConstructionAggregatesAudit(input, { materiality: safeMateriality });
  if (epcConstructionAudit.overallStatus !== "INCOMPLETE") {
    for (const w of epcConstructionAudit.warnings) addWarning(w);
    const epcFails = epcConstructionAudit.checks.filter((c) => c.status === "FAIL");
    const epcSchedByKey = new Map(epcConstructionAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const isCascadingEpcDerived = (c: (typeof epcFails)[number]): boolean => {
      const samePeriodFails = epcFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const sched = epcSchedByKey.get(`${c.sheet}||${c.period}`);
      const blRfFail = samePeriodFails.find((f) => f.accountKey === "EPC_BACKLOG_ROLLFORWARD");
      const btbFail = samePeriodFails.find((f) => f.accountKey === "EPC_BOOK_TO_BILL_PROOF");
      const matRevFail = samePeriodFails.find((f) => f.accountKey === "EPC_MATERIALS_REV_PROOF");
      const revFail = samePeriodFails.find((f) => f.accountKey === "EPC_REV_MIX_PROOF");
      const gpFail = samePeriodFails.find((f) => f.accountKey === "EPC_GROSS_PROFIT_PROOF");
      const sgaPctFail = samePeriodFails.find((f) => f.accountKey === "EPC_SGA_INTENSITY_PROOF");
      const ebitFail = samePeriodFails.find((f) => f.accountKey === "EPC_EBIT_BRIDGE_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "EPC_EBITDA_BRIDGE_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "EPC_FCF_BRIDGE_PROOF");
      const fcfMgnFail = samePeriodFails.find((f) => f.accountKey === "EPC_FCF_MARGIN_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "EPC_NET_DEBT_PROOF");
      const annCandidates = (sc: NonNullable<typeof sched>) =>
        sc.monthsInPeriod > 0 && sc.monthsInPeriod < 12 ? [12 / sc.monthsInPeriod] : [1, 52 / 53];

      if (c.accountKey === "EPC_BACKLOG_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const expNum = c.expected;
        const priorRf = epcFails.find((f) => f.sheet === c.sheet && f.accountKey === "EPC_BACKLOG_ROLLFORWARD" && typeof f.expected === "number" && typeof f.actual === "number" && Math.abs(f.actual - expNum) <= Math.max(100, 0.005 * Math.abs(expNum)));
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= Math.max(sched?.moneyTol ?? 100, 0.005 * Math.abs(c.actual))) return true;
        if (blRfFail && typeof blRfFail.expected === "number" && typeof blRfFail.actual === "number") {
          const adjCurExp = blRfFail.expected - c.actual + expNum;
          if (Math.abs(blRfFail.actual - adjCurExp) <= Math.max(sched?.moneyTol ?? 100, 0.005 * Math.abs(blRfFail.actual))) return true;
        }
      }
      if (c.accountKey === "EPC_BOOK_TO_BILL_PROOF" && blRfFail && typeof blRfFail.expected === "number" && typeof blRfFail.actual === "number" && sched && sched.newAwards !== undefined && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const impAwards = sched.newAwards + (blRfFail.actual - blRfFail.expected);
        if (Math.abs(c.actual - impAwards / sched.totalRevenue) <= Math.max(0.02, 0.015 * Math.abs(c.actual))) return true;
      }
      if (c.accountKey === "EPC_BACKLOG_COVERAGE_PROOF" && blRfFail && typeof blRfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const isMonths = c.unit === "MONTHS";
        for (const af of annCandidates(sched)) {
          const expCov = (blRfFail.expected / (sched.totalRevenue * af)) * (isMonths ? 12 : 1);
          if (Math.abs(c.actual - expCov) <= (isMonths ? 0.35 : 0.04)) return true;
        }
      }
      if (c.accountKey === "EPC_CASH_GP_PER_TON_PROOF" && sched?.aggregatesShipmentsTons && sched.aggregatesShipmentsTons > 0 && typeof c.actual === "number") {
        if (matRevFail && typeof matRevFail.actual === "number" && sched.aggregatesAspPerTon && sched.aggregatesAspPerTon > 0) {
          const impTons = matRevFail.actual / sched.aggregatesAspPerTon;
          const cashGpVal = sched.cashGrossProfit ?? (sched.grossProfit !== undefined && sched.daExpense !== undefined ? sched.grossProfit + Math.abs(sched.daExpense) : undefined);
          if (impTons > 0 && cashGpVal !== undefined && Math.abs(c.actual - cashGpVal / impTons) <= Math.max(0.15, 0.015 * Math.abs(c.actual))) return true;
        }
        // RT92-13: Dedupe EPC_CASH_GP_PER_TON_PROOF when DA_EXPENSE typo also breaks EBIT / Adj. EBITDA bridge!
        if (sched.cashGrossProfit === undefined && sched.grossProfit !== undefined) {
          const daCands: number[] = [];
          if (ebitdaFail && typeof ebitdaFail.actual === "number" && sched.ebit !== undefined) {
            const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
            daCands.push(ebitdaFail.actual - sched.ebit, ebitdaFail.actual - sched.ebit - sbc);
          }
          if (ebitFail && typeof ebitFail.actual === "number" && sched.sgaExpense !== undefined) {
            daCands.push(sched.grossProfit - Math.abs(sched.sgaExpense) - (sched.otherOpex ?? 0) - ebitFail.actual);
          }
          for (const impDa of daCands) {
            if (impDa > 0) {
              const impCashGpTon = (sched.grossProfit + impDa) / sched.aggregatesShipmentsTons;
              if (Math.abs(c.actual - impCashGpTon) <= Math.max(0.15, 0.015 * Math.abs(c.actual))) return true;
            }
          }
        }
      }
      if (c.accountKey === "EPC_REV_MIX_PROOF" && matRevFail && typeof matRevFail.expected === "number" && typeof matRevFail.actual === "number" && sched && typeof c.expected === "number" && typeof c.actual === "number") {
        const adjExp = c.expected - matRevFail.actual + matRevFail.expected;
        if (Math.abs(c.actual - adjExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
      }
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        if (c.accountKey === "EPC_BACKLOG_ROLLFORWARD" && typeof c.expected === "number") {
          const adjEnd = c.expected + revFail.actual - trueRev;
          if (Math.abs(c.actual - adjEnd) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "EPC_BOOK_TO_BILL_PROOF" && sched.newAwards !== undefined) {
          if (Math.abs(c.actual - sched.newAwards / trueRev) <= 0.02) return true;
        } else if (c.accountKey === "EPC_BACKLOG_COVERAGE_PROOF" && sched.endBacklog !== undefined) {
          const isMonths = c.unit === "MONTHS";
          if (annCandidates(sched).some((af) => Math.abs((c.actual as number) - (sched.endBacklog! / (trueRev * af)) * (isMonths ? 12 : 1)) <= (isMonths ? 0.35 : 0.04))) return true;
        } else if (c.accountKey === "EPC_FIXED_PRICE_MIX_PROOF") {
          if (sched.fixedPriceRev !== undefined && Math.abs(c.actual - sched.fixedPriceRev / trueRev) <= 0.005) return true;
          if (revFail.actual > 0) {
            const impFp = revFail.actual - (sched.costPlusRev ?? 0) - (sched.aggregatesMaterialsRev ?? 0) - (sched.asphaltReadyMixRev ?? 0) - (sched.otherRev ?? 0);
            if (Math.abs(c.actual - impFp / revFail.actual) <= 0.005) return true;
          }
        } else if (c.accountKey === "EPC_GROSS_PROFIT_PROOF" && sched.costOfSales !== undefined) {
          const impGp = trueRev - Math.abs(sched.costOfSales);
          if (Math.abs(c.actual - impGp) <= Math.max(sched.moneyTol, 0.005 * Math.abs(impGp))) return true;
        } else if (c.accountKey === "EPC_GROSS_MARGIN_PROOF" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actual - sched.grossProfit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EPC_SGA_INTENSITY_PROOF" && sched.sgaExpense !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.sgaExpense) / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EPC_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EPC_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitda / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "EPC_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      if (c.accountKey === "EPC_EBIT_BRIDGE_PROOF" && sgaPctFail && typeof sgaPctFail.actual === "number" && sched && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const gpBase = sched.grossProfit ?? (sched.costOfSales !== undefined ? sched.totalRevenue - Math.abs(sched.costOfSales) : undefined);
        if (gpBase !== undefined) {
          const impSga = sgaPctFail.actual * sched.totalRevenue;
          const othD = sched.otherOpex ?? 0;
          const daD = sched.daExpense !== undefined ? Math.abs(sched.daExpense) : 0;
          const e1 = gpBase - impSga - othD;
          const e2 = e1 - daD;
          if (
            Math.abs(c.actual - e1) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual)) ||
            Math.abs(c.actual - e2) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))
          ) return true;
        }
      }
      if (gpFail && typeof gpFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "EPC_GROSS_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - gpFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "EPC_EBIT_BRIDGE_PROOF") {
          const sgaD = sched.sgaExpense !== undefined ? Math.abs(sched.sgaExpense) : 0;
          const othD = sched.otherOpex ?? 0;
          const daD = sched.daExpense !== undefined ? Math.abs(sched.daExpense) : 0;
          const e1 = gpFail.expected - sgaD - othD;
          const e2 = e1 - daD;
          if (
            Math.abs(c.actual - e1) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual)) ||
            Math.abs(c.actual - e2) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))
          ) return true;
        }
        if (c.accountKey === "EPC_CASH_GP_PER_TON_PROOF" && sched.aggregatesShipmentsTons && sched.aggregatesShipmentsTons > 0 && sched.daExpense !== undefined) {
          const impCashGpTon = (gpFail.expected + Math.abs(sched.daExpense)) / sched.aggregatesShipmentsTons;
          if (Math.abs(c.actual - impCashGpTon) <= Math.max(0.15, 0.015 * Math.abs(c.actual))) return true;
        }
      }
      if (ebitFail && typeof ebitFail.expected === "number" && sched && typeof c.actual === "number") {
        const ebitCands = [ebitFail.expected];
        if (sched.daExpense !== undefined) {
          const daAbs = Math.abs(sched.daExpense);
          ebitCands.push(ebitFail.expected - daAbs, ebitFail.expected + daAbs);
        }
        if (c.accountKey === "EPC_EBIT_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (ebitCands.some((ec) => Math.abs((c.actual as number) - ec / sched.totalRevenue!) <= 0.005)) return true;
        }
        if (c.accountKey === "EPC_EBITDA_BRIDGE_PROOF" && sched.daExpense !== undefined) {
          const da = Math.abs(sched.daExpense);
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          if (
            ebitCands.some(
              (ec) =>
                Math.abs((c.actual as number) - (ec + da)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number)) ||
                (sbc > 0 && Math.abs((c.actual as number) - (ec + da + sbc)) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual as number))),
            )
          ) return true;
        }
      }
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && ebitdaFail.expected > 0 && sched && typeof c.actual === "number") {
        if (c.accountKey === "EPC_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - ebitdaFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "EPC_FCF_CONVERSION_PROOF" && sched.fcf !== undefined && Math.abs(c.actual - sched.fcf / ebitdaFail.expected) <= 0.005) return true;
        if (c.accountKey === "EPC_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && annCandidates(sched).some((af) => Math.abs((c.actual as number) - sched.netDebt! / ((ebitdaFail.expected as number) * af)) <= 0.08)) return true;
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "EPC_FCF_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "EPC_FCF_CONVERSION_PROOF") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjEbitda) <= 0.005) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjNetIncome) <= 0.005) return true;
        }
      }
      // RT92-13: Cross-dedupe EPC_FCF_CONVERSION_PROOF against EPC_FCF_MARGIN_PROOF when standalone FCF row is omitted (OCF/CapEx typo)
      if (c.accountKey === "EPC_FCF_CONVERSION_PROOF" && !fcfFail && fcfMgnFail && typeof fcfMgnFail.actual === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const impFcf = fcfMgnFail.actual * sched.totalRevenue;
        if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actual - impFcf / sched.adjEbitda) <= 0.005) return true;
        if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - impFcf / sched.adjNetIncome) <= 0.005) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitda && sched.adjEbitda > 0 && typeof c.actual === "number") {
        if (c.accountKey === "EPC_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs((c.actual as number) - (ndFail.expected as number) / (sched.adjEbitda! * af)) <= 0.08)) return true;
      }
      if (btbFail && c.accountKey === "EPC_BACKLOG_ROLLFORWARD" && typeof btbFail.actual === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && sched.newAwards !== undefined && typeof c.expected === "number" && typeof c.actual === "number") {
        const impAwards = btbFail.actual * sched.totalRevenue;
        const adjEnd = c.expected - sched.newAwards + impAwards;
        if (Math.abs(c.actual - adjEnd) <= Math.max(sched.moneyTol, 0.005 * Math.abs(c.actual))) return true;
      }
      return false;
    };
    const epcIndepFails = epcFails.filter((c) => !isCascadingEpcDerived(c)).length;
    const epcScore = Math.max(0, Math.round(100 - epcIndepFails * 25 - epcConstructionAudit.warningCount * 8));
    const epcTags: string[] = [];
    if (epcConstructionAudit.metrics.latestBookToBillX !== undefined) epcTags.push(`BtB ${epcConstructionAudit.metrics.latestBookToBillX.toFixed(2)}x`);
    if (epcConstructionAudit.metrics.latestGrossMarginPct !== undefined) epcTags.push(`GM ${(epcConstructionAudit.metrics.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (epcConstructionAudit.metrics.latestAdjEbitdaMarginPct !== undefined) epcTags.push(`EBITDA ${(epcConstructionAudit.metrics.latestAdjEbitdaMarginPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "EPC_CONSTRUCTION_AGGREGATES",
      name: "Engineering, EPC & Aggregates",
      status: epcConstructionAudit.overallStatus,
      score: epcScore,
      weight: 1,
      passCount: epcConstructionAudit.passCount,
      warningCount: epcConstructionAudit.warningCount,
      failCount: epcConstructionAudit.failCount,
      headline: `Engineering, EPC & Materials Aggregates (${epcConstructionAudit.metrics.periodCount} periods${epcTags.length > 0 ? ` · ${epcTags.join(" · ")}` : ""}): ${epcConstructionAudit.passCount} Pass · ${epcConstructionAudit.warningCount} Warn · ${epcConstructionAudit.failCount} Fail`,
    });
    for (const c of epcConstructionAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingEpcDerived(c);
        pushFlag("EPC_CONSTRUCTION_AGGREGATES", "Engineering, EPC & Aggregates", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("EPC_CONSTRUCTION_AGGREGATES", "Engineering, EPC & Aggregates", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "EPC_CONSTRUCTION_AGGREGATES",
      name: "Engineering, EPC & Aggregates",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Engineering, EPC Infrastructure, Specialty Construction or Materials Aggregates (Backlog Rollforward, Book-to-Bill, Aggregates Tons × $/Ton ASP, Cash GP/Ton, Fixed-Price Mix or ASC 606 CIE/BIE) schedule detected.",
    });
  }

  // ── Pillar 74: Institutional P&C Insurance Brokers, Reinsurance Brokers & MGAs Audit (Weight 1 — 19×2% + 62×1% = 100% EXACT!) ──
  const insuranceBrokerAudit = runInsuranceBrokersMgaAudit(input, { materiality: safeMateriality });
  if (insuranceBrokerAudit.overallStatus !== "INCOMPLETE") {
    for (const w of insuranceBrokerAudit.warnings) addWarning(w);
    const brkFails = insuranceBrokerAudit.checks.filter((c) => c.status === "FAIL");
    const brkSchedByKey = new Map(insuranceBrokerAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const isCascadingBrkDerived = (c: (typeof brkFails)[number]): boolean => {
      const samePeriodFails = brkFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const sched = brkSchedByKey.get(`${c.sheet}||${c.period}`);
      const premFail = samePeriodFails.find((f) => f.accountKey === "BRK_PREMIUM_COMMISSION_PROOF");
      const revFail = samePeriodFails.find((f) => f.accountKey === "BRK_REV_MIX_PROOF");
      const prodRfFail = samePeriodFails.find((f) => f.accountKey === "BRK_PRODUCER_ROLLFORWARD");
      const compRatioFail = samePeriodFails.find((f) => f.accountKey === "BRK_COMP_RATIO_PROOF");
      const opexRatioFail = samePeriodFails.find((f) => f.accountKey === "BRK_OPEX_RATIO_PROOF");
      const ebitFail = samePeriodFails.find((f) => f.accountKey === "BRK_EBIT_BRIDGE_PROOF");
      const ebitdacFail = samePeriodFails.find((f) => f.accountKey === "BRK_EBITDAC_BRIDGE_PROOF");
      const fidParFail = samePeriodFails.find((f) => f.accountKey === "BRK_FIDUCIARY_PARITY_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "BRK_FCF_BRIDGE_PROOF");
      const fcfMgnFail = samePeriodFails.find((f) => f.accountKey === "BRK_FCF_MARGIN_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "BRK_CORPORATE_NET_DEBT_PROOF");
      const annCandidates = (sc: NonNullable<typeof sched>) =>
        sc.monthsInPeriod > 0 && sc.monthsInPeriod < 12 ? [12 / sc.monthsInPeriod] : [1, 52 / 53];
      // RT93-03: Use exact isNegComp sign convention matching insuranceBrokersMgaAudit.ts & full bridge candidates (no candidate-switching false multi-penalties!)
      const isNegComp = Boolean(sched?.compBenefits !== undefined && sched.compBenefits < 0);
      const signedOtherOpex = (sc: NonNullable<typeof sched>) =>
        sc.otherOpex !== undefined ? (isNegComp ? -sc.otherOpex : sc.otherOpex) : 0;
      const signedEarnout = (sc: NonNullable<typeof sched>) =>
        sc.earnoutChange !== undefined ? (isNegComp ? -sc.earnoutChange : sc.earnoutChange) : 0;
      const allEbitCands = (sc: NonNullable<typeof sched>, rev: number): number[] => {
        if (sc.compBenefits === undefined) return [];
        const base = rev - Math.abs(sc.compBenefits) - signedOtherOpex(sc);
        const daD = sc.daExpense !== undefined ? Math.abs(sc.daExpense) : 0;
        const earnD = signedEarnout(sc);
        return [base - daD - earnD, base - daD, base];
      };
      const allEbitdacCands = (sc: NonNullable<typeof sched>, ebitV: number): number[] => {
        if (sc.daExpense === undefined) return [];
        const da = Math.abs(sc.daExpense);
        const earn = signedEarnout(sc);
        const sbc = sc.sbcExpense !== undefined ? Math.abs(sc.sbcExpense) : 0;
        const out = [ebitV + da];
        if (sc.earnoutChange !== undefined) out.push(ebitV + da + earn);
        if (sc.sbcExpense !== undefined) {
          out.push(ebitV + da + sbc);
          if (sc.earnoutChange !== undefined) out.push(ebitV + da + earn + sbc);
        }
        return out;
      };

      if (c.accountKey === "BRK_PRODUCER_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const expNum = c.expected;
        const priorRf = brkFails.find((f) => f.sheet === c.sheet && f.accountKey === "BRK_PRODUCER_ROLLFORWARD" && typeof f.expected === "number" && typeof f.actual === "number" && Math.abs(f.actual - expNum) <= 0.5);
        if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= 0.5) return true;
        if (prodRfFail && typeof prodRfFail.expected === "number" && typeof prodRfFail.actual === "number") {
          const adjCurExp = prodRfFail.expected - c.actual + expNum;
          if (Math.abs(prodRfFail.actual - adjCurExp) <= 0.5) return true;
        }
      }
      if (c.accountKey === "BRK_REV_PER_PRODUCER_PROOF" && prodRfFail && typeof prodRfFail.expected === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const baseCands: number[] = [prodRfFail.expected];
        if (sched.begProducers && sched.begProducers > 0) baseCands.push((sched.begProducers + prodRfFail.expected) / 2);
        if (sched.endProducers && sched.endProducers > 0 && sched.begProducers !== undefined && typeof prodRfFail.actual === "number") {
          const impBeg = sched.begProducers + (prodRfFail.actual - prodRfFail.expected);
          if (impBeg > 0) baseCands.push((impBeg + sched.endProducers) / 2);
        }
        const revBases = [sched.totalRevenue, ...(sched.coreCommissionsFees ? [sched.coreCommissionsFees] : [])];
        for (const rb of revBases) {
          for (const b of baseCands) {
            if (b <= 0) continue;
            for (const af of annCandidates(sched)) {
              if (Math.abs(c.actual - (rb * af) / b) <= Math.max(750, 0.02 * Math.abs(c.actual))) return true;
            }
          }
        }
      }
      if (c.accountKey === "BRK_REV_MIX_PROOF" && premFail && typeof premFail.expected === "number" && typeof premFail.actual === "number" && sched && typeof c.expected === "number" && typeof c.actual === "number") {
        const adjExp = c.expected - premFail.actual + premFail.expected;
        if (Math.abs(c.actual - adjExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
      }
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        if (c.accountKey === "BRK_CONTINGENT_SHARE_PROOF") {
          if (sched.contingentCommissions !== undefined && Math.abs(c.actual - sched.contingentCommissions / trueRev) <= 0.005) return true;
          if (revFail.actual > 0) {
            const impCont = revFail.actual - (sched.coreCommissionsFees ?? 0) - (sched.fiduciaryInvIncome ?? 0) - (sched.consultingAdvisoryRev ?? 0) - (sched.otherRev ?? 0);
            if (Math.abs(c.actual - impCont / revFail.actual) <= 0.005) return true;
          }
        } else if (c.accountKey === "BRK_FIDUCIARY_YIELD_PROOF" && sched.fiduciaryAssets && sched.fiduciaryAssets > 0) {
          const impFidInc = revFail.actual - (sched.coreCommissionsFees ?? 0) - (sched.contingentCommissions ?? 0) - (sched.consultingAdvisoryRev ?? 0) - (sched.otherRev ?? 0);
          const sheetScheds = insuranceBrokerAudit.schedule.filter((s) => s.sheet === c.sheet);
          const curIdx = sheetScheds.findIndex((s) => s.period === c.period);
          const prevFid = curIdx > 0 ? sheetScheds[curIdx - 1]?.fiduciaryAssets : undefined;
          const fidBases = [sched.fiduciaryAssets, ...(prevFid && prevFid > 0 ? [(prevFid + sched.fiduciaryAssets) / 2] : [])];
          if (fidBases.some((fb) => annCandidates(sched).some((af) => Math.abs((c.actual as number) - (impFidInc * af) / fb) <= 0.004))) return true;
        } else if (c.accountKey === "BRK_REV_PER_PRODUCER_PROOF" && sched.endProducers && sched.endProducers > 0) {
          const bases = [sched.endProducers, ...(sched.begProducers && sched.begProducers > 0 ? [(sched.begProducers + sched.endProducers) / 2] : [])];
          if (bases.some((b) => annCandidates(sched).some((af) => Math.abs((c.actual as number) - (trueRev * af) / b) <= Math.max(750, 0.02 * Math.abs(c.actual as number))))) return true;
        } else if (c.accountKey === "BRK_COMP_RATIO_PROOF" && sched.compBenefits !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.compBenefits) / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "BRK_OPEX_RATIO_PROOF" && sched.otherOpex !== undefined) {
          if (Math.abs(c.actual - signedOtherOpex(sched) / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "BRK_EBIT_BRIDGE_PROOF" && sched.compBenefits !== undefined) {
          if (allEbitCands(sched, trueRev).some((e) => Math.abs((c.actual as number) - e) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)))) return true;
        } else if (c.accountKey === "BRK_EBIT_MARGIN_PROOF" && sched.ebit !== undefined) {
          if (Math.abs(c.actual - sched.ebit / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "BRK_EBITDAC_MARGIN_PROOF" && sched.adjEbitdac !== undefined) {
          if (Math.abs(c.actual - sched.adjEbitdac / trueRev) <= 0.005) return true;
        } else if (c.accountKey === "BRK_FCF_MARGIN_PROOF" && sched.fcf !== undefined) {
          if (Math.abs(c.actual - sched.fcf / trueRev) <= 0.005) return true;
        }
      }
      if (c.accountKey === "BRK_EBIT_BRIDGE_PROOF" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const testEbit = (compV: number, othV: number): boolean => {
          const daDed = sched.daExpense !== undefined ? Math.abs(sched.daExpense) : 0;
          const earnDed = signedEarnout(sched);
          const cands = [sched.totalRevenue! - compV - othV - daDed - earnDed, sched.totalRevenue! - compV - othV - daDed, sched.totalRevenue! - compV - othV];
          return cands.some((e) => Math.abs((c.actual as number) - e) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)));
        };
        if (compRatioFail && typeof compRatioFail.actual === "number") {
          if (testEbit(compRatioFail.actual * sched.totalRevenue, signedOtherOpex(sched))) return true;
        }
        if (opexRatioFail && typeof opexRatioFail.actual === "number") {
          if (testEbit(Math.abs(sched.compBenefits ?? 0), opexRatioFail.actual * sched.totalRevenue)) return true;
        }
      }
      if (ebitFail && sched && typeof c.actual === "number") {
        // RT93-03: Check ALL canonical EBIT candidates from sched.totalRevenue (prevents candidate-switching when EBIT typo shifts best!)
        const ebitCands =
          sched.totalRevenue !== undefined && sched.compBenefits !== undefined
            ? allEbitCands(sched, sched.totalRevenue)
            : typeof ebitFail.expected === "number"
              ? [ebitFail.expected]
              : [];
        if (c.accountKey === "BRK_EBIT_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (ebitCands.some((e) => Math.abs((c.actual as number) - e / sched.totalRevenue!) <= 0.005)) return true;
        }
        if (c.accountKey === "BRK_EBITDAC_BRIDGE_PROOF" && sched.daExpense !== undefined) {
          // Only cascade when a SINGLE consistent convention maps EBIT -> EBITDAC (avoid masking double-fault D&A + Earnout!)
          const ebitPrimary = ebitCands[0];
          const da = Math.abs(sched.daExpense);
          const earn = signedEarnout(sched);
          const sbc = sched.sbcExpense !== undefined ? Math.abs(sched.sbcExpense) : 0;
          const consistentCands: number[] = [];
          if (ebitPrimary !== undefined) {
            consistentCands.push(ebitPrimary + da, ebitPrimary + da + earn);
            if (sbc > 0) consistentCands.push(ebitPrimary + da + sbc, ebitPrimary + da + earn + sbc);
          }
          if (consistentCands.some((ec) => Math.abs((c.actual as number) - ec) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)))) return true;
        }
      }
      if (ebitdacFail && sched && typeof c.actual === "number") {
        // RT93-03: Check ALL canonical EBITDAC bridge candidates from sched.ebit (prevents candidate-switching when EBITDAC typo shifts best!)
        const ecCands =
          sched.ebit !== undefined && sched.daExpense !== undefined
            ? allEbitdacCands(sched, sched.ebit).filter((v) => v > 0)
            : typeof ebitdacFail.expected === "number" && ebitdacFail.expected > 0
              ? [ebitdacFail.expected]
              : [];
        if (c.accountKey === "BRK_EBITDAC_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (ecCands.some((ec) => Math.abs((c.actual as number) - ec / sched.totalRevenue!) <= 0.005)) return true;
        }
        if (c.accountKey === "BRK_FCF_CONVERSION_PROOF" && sched.fcf !== undefined) {
          if (ecCands.some((ec) => Math.abs((c.actual as number) - sched.fcf! / ec) <= 0.005)) return true;
        }
        if (c.accountKey === "BRK_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined) {
          if (ecCands.some((ec) => annCandidates(sched).some((af) => Math.abs((c.actual as number) - sched.netDebt! / (ec * af)) <= 0.08))) return true;
        }
      }
      if (c.accountKey === "BRK_FIDUCIARY_YIELD_PROOF" && sched?.fiduciaryInvIncome !== undefined && typeof c.actual === "number") {
        if (fidParFail && typeof fidParFail.expected === "number" && fidParFail.expected > 0) {
          const sheetScheds = insuranceBrokerAudit.schedule.filter((s) => s.sheet === c.sheet);
          const curIdx = sheetScheds.findIndex((s) => s.period === c.period);
          const prevFid = curIdx > 0 ? sheetScheds[curIdx - 1]?.fiduciaryAssets : undefined;
          const bases = [fidParFail.expected, ...(prevFid && prevFid > 0 ? [(prevFid + fidParFail.expected) / 2] : [])];
          if (bases.some((fb) => annCandidates(sched).some((af) => Math.abs((c.actual as number) - (sched.fiduciaryInvIncome! * af) / fb) <= 0.004))) return true;
        }
        // RT93-03: Cross-period avgFidVal cascade when prior period had a BRK_FIDUCIARY_PARITY_PROOF failure!
        if (sched.fiduciaryAssets && sched.fiduciaryAssets > 0) {
          const sheetScheds = insuranceBrokerAudit.schedule.filter((s) => s.sheet === c.sheet);
          const curIdx = sheetScheds.findIndex((s) => s.period === c.period);
          const prevSched = curIdx > 0 ? sheetScheds[curIdx - 1] : undefined;
          if (prevSched) {
            const priorFidPar = brkFails.find((f) => f.sheet === c.sheet && f.period === prevSched.period && f.accountKey === "BRK_FIDUCIARY_PARITY_PROOF" && typeof f.expected === "number" && f.expected > 0);
            if (priorFidPar && typeof priorFidPar.expected === "number") {
              const impAvgFid = (priorFidPar.expected + sched.fiduciaryAssets) / 2;
              if (annCandidates(sched).some((af) => Math.abs((c.actual as number) - (sched.fiduciaryInvIncome! * af) / impAvgFid) <= 0.004)) return true;
            }
          }
        }
      }
      if (fcfFail && typeof fcfFail.expected === "number" && sched && typeof c.actual === "number") {
        if (c.accountKey === "BRK_FCF_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actual - fcfFail.expected / sched.totalRevenue) <= 0.005) return true;
        if (c.accountKey === "BRK_FCF_CONVERSION_PROOF") {
          if (sched.adjEbitdac && sched.adjEbitdac > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjEbitdac) <= 0.005) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - fcfFail.expected / sched.adjNetIncome) <= 0.005) return true;
        }
      }
      if (c.accountKey === "BRK_FCF_CONVERSION_PROOF" && !fcfFail && fcfMgnFail && typeof fcfMgnFail.actual === "number" && sched?.totalRevenue && sched.totalRevenue > 0 && typeof c.actual === "number") {
        const impFcf = fcfMgnFail.actual * sched.totalRevenue;
        if (sched.adjEbitdac && sched.adjEbitdac > 0 && Math.abs(c.actual - impFcf / sched.adjEbitdac) <= 0.005) return true;
        if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actual - impFcf / sched.adjNetIncome) <= 0.005) return true;
      }
      if (ndFail && typeof ndFail.expected === "number" && sched?.adjEbitdac && sched.adjEbitdac > 0 && typeof c.actual === "number") {
        if (c.accountKey === "BRK_NET_LEVERAGE_PROOF" && annCandidates(sched).some((af) => Math.abs((c.actual as number) - (ndFail.expected as number) / (sched.adjEbitdac! * af)) <= 0.08)) return true;
      }
      return false;
    };
    const brkIndepFails = brkFails.filter((c) => !isCascadingBrkDerived(c)).length;
    const brkScore = Math.max(0, Math.round(100 - brkIndepFails * 25 - insuranceBrokerAudit.warningCount * 8));
    const brkTags: string[] = [];
    if (insuranceBrokerAudit.metrics.latestOrganicGrowthPct !== undefined) brkTags.push(`Org ${(insuranceBrokerAudit.metrics.latestOrganicGrowthPct * 100).toFixed(1)}%`);
    if (insuranceBrokerAudit.metrics.latestAdjEbitdacMarginPct !== undefined) brkTags.push(`EBITDAC ${(insuranceBrokerAudit.metrics.latestAdjEbitdacMarginPct * 100).toFixed(1)}%`);
    if (insuranceBrokerAudit.metrics.latestCompRatioPct !== undefined) brkTags.push(`Comp ${(insuranceBrokerAudit.metrics.latestCompRatioPct * 100).toFixed(1)}%`);
    pillars.push({
      id: "INSURANCE_BROKERS_MGA",
      name: "Insurance Brokers & MGAs",
      status: insuranceBrokerAudit.overallStatus,
      score: brkScore,
      weight: 1,
      passCount: insuranceBrokerAudit.passCount,
      warningCount: insuranceBrokerAudit.warningCount,
      failCount: insuranceBrokerAudit.failCount,
      headline: `P&C Insurance Brokers, Reinsurance & MGAs (${insuranceBrokerAudit.metrics.periodCount} periods${brkTags.length > 0 ? ` · ${brkTags.join(" · ")}` : ""}): ${insuranceBrokerAudit.passCount} Pass · ${insuranceBrokerAudit.warningCount} Warn · ${insuranceBrokerAudit.failCount} Fail`,
    });
    for (const c of insuranceBrokerAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingBrkDerived(c);
        pushFlag("INSURANCE_BROKERS_MGA", "Insurance Brokers & MGAs", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("INSURANCE_BROKERS_MGA", "Insurance Brokers & MGAs", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "INSURANCE_BROKERS_MGA",
      name: "Insurance Brokers & MGAs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No P&C Insurance Broker, Reinsurance Broker or MGA (Placed Premium × Commission Rate, Organic Growth Bridge, Contingent Commissions, Adjusted EBITDAC, Fiduciary Trust Parity or Producer Productivity) schedule detected.",
    });
  }

  // ── Pillar 75: Regulated Transport Infrastructure, Toll Roads, Airports & Container Ports (Weight 1 — 18×2% + 64×1% = 100%!) ──
  const transportInfraAudit = runTransportInfraConcessionsAudit({ xlsxModel: input.xlsxModel, pdfModel: input.pdfModel, sourceName });
  if (transportInfraAudit.overallStatus !== "NOT_DETECTED") {
    for (const w of transportInfraAudit.warnings) addWarning(w);
    const infraFails = transportInfraAudit.checks.filter((c) => c.status === "FAIL");
    const infraSchedByKey = new Map(transportInfraAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const isCascadingInfraDerived = (c: (typeof infraFails)[number]): boolean => {
      const samePeriodFails = infraFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      if (samePeriodFails.length === 0) return false;
      const sched = infraSchedByKey.get(`${c.sheet}||${c.period}`);
      const aeroFail = samePeriodFails.find((f) => f.accountKey === "INFRA_AERO_REV_PROOF");
      const commFail = samePeriodFails.find((f) => f.accountKey === "INFRA_COMMERCIAL_REV_PROOF");
      const tollFail = samePeriodFails.find((f) => f.accountKey === "INFRA_TOLL_REV_PROOF");
      const portFail = samePeriodFails.find((f) => f.accountKey === "INFRA_PORT_REV_PROOF");
      const revFail = samePeriodFails.find((f) => f.accountKey === "INFRA_REV_MIX_PROOF");
      const opexFail = samePeriodFails.find((f) => f.accountKey === "INFRA_OPEX_RATIO_PROOF");
      const concFeeFail = samePeriodFails.find((f) => f.accountKey === "INFRA_CONCESSION_FEE_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "INFRA_EBITDA_BRIDGE_PROOF");
      const capexFail = samePeriodFails.find((f) => f.accountKey === "INFRA_CAPEX_MIX_PROOF");
      const cfadsFail = samePeriodFails.find((f) => f.accountKey === "INFRA_CFADS_BRIDGE_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "INFRA_FCF_BRIDGE_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "INFRA_NET_DEBT_PROOF");
      const annFactor = sched && sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;
      const ifricCostOut = sched?.ifric12ConstructionCost !== undefined ? Math.abs(sched.ifric12ConstructionCost) : 0;

      // RT94-11 (1): Single-typo PAX cascade between INFRA_AERO_REV_PROOF and INFRA_COMMERCIAL_REV_PROOF (dedup COMMERCIAL onto AERO when implied PAX matches!)
      if (
        c.accountKey === "INFRA_COMMERCIAL_REV_PROOF" &&
        aeroFail &&
        typeof aeroFail.actual === "number" &&
        typeof c.actual === "number" &&
        sched?.aeroRevPerPax &&
        sched.aeroRevPerPax > 0 &&
        sched?.commercialRevPerPax &&
        sched.commercialRevPerPax > 0
      ) {
        const impliedPaxFromAero = aeroFail.actual / sched.aeroRevPerPax;
        const impliedComm = impliedPaxFromAero * sched.commercialRevPerPax;
        if (Math.abs(c.actual - impliedComm) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
      }

      // Single-typo cascade from Aero / Commercial / Toll / Port rev proof into Rev Mix
      if (c.accountKey === "INFRA_REV_MIX_PROOF" && typeof c.expected === "number" && typeof c.actual === "number" && sched) {
        for (const subF of [aeroFail, commFail, tollFail, portFail]) {
          if (subF && typeof subF.expected === "number" && typeof subF.actual === "number") {
            const adjExp = c.expected - subF.actual + subF.expected;
            if (Math.abs(c.actual - adjExp) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
          }
        }
      }
      // Single-typo cascade from Total Revenue (INFRA_REV_MIX_PROOF) into downstream ratios & EBITDA bridge (RT94-11: includes IFRIC 12 cost!)
      if (revFail && typeof revFail.expected === "number" && typeof revFail.actual === "number" && revFail.expected > 0 && sched && typeof c.actual === "number") {
        const trueRev = revFail.expected;
        const trueRevExIfric = sched.ifric12ConstructionRev && trueRev > sched.ifric12ConstructionRev ? trueRev - sched.ifric12ConstructionRev : trueRev;
        if (c.accountKey === "INFRA_NON_AERO_SHARE_PROOF" && sched.commercialRevenue !== undefined) {
          if ([trueRev, trueRevExIfric].some((rb) => rb > 0 && Math.abs((c.actual as number) - sched.commercialRevenue! / rb) <= 0.006)) return true;
        } else if (c.accountKey === "INFRA_OPEX_RATIO_PROOF" && sched.opexExclDa !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.opexExclDa) / trueRev) <= 0.006) return true;
        } else if (c.accountKey === "INFRA_CONCESSION_FEE_PROOF" && sched.concessionFees !== undefined) {
          if (Math.abs(c.actual - Math.abs(sched.concessionFees) / trueRev) <= 0.006) return true;
        } else if (c.accountKey === "INFRA_EBITDA_BRIDGE_PROOF" && sched.opexExclDa !== undefined) {
          const opOut = Math.abs(sched.opexExclDa);
          const cfOut = sched.concessionFees !== undefined ? Math.abs(sched.concessionFees) : 0;
          const ebCands = [trueRev - opOut - cfOut, trueRev - opOut];
          if (ifricCostOut > 0) ebCands.push(trueRev - opOut - cfOut - ifricCostOut, trueRev - opOut - ifricCostOut);
          if (ebCands.some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)))) return true;
        } else if (c.accountKey === "INFRA_EBITDA_MARGIN_PROOF" && sched.ebitda !== undefined) {
          if ([trueRev, trueRevExIfric].some((rb) => rb > 0 && Math.abs((c.actual as number) - sched.ebitda! / rb) <= 0.004)) return true;
        }
      }
      // Single-typo cascade from OpEx or Concession Fee into EBITDA bridge
      if (c.accountKey === "INFRA_EBITDA_BRIDGE_PROOF" && sched && sched.totalRevenue && typeof c.actual === "number") {
        if (opexFail && typeof opexFail.actual === "number") {
          const impOpex = Math.abs(opexFail.actual) * sched.totalRevenue;
          const cfOut = sched.concessionFees !== undefined ? Math.abs(sched.concessionFees) : 0;
          if ([sched.totalRevenue - impOpex - cfOut, sched.totalRevenue - impOpex - cfOut - ifricCostOut].some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual as number)))) return true;
        }
        if (concFeeFail && typeof concFeeFail.actual === "number" && sched.opexExclDa !== undefined) {
          const impCf = Math.abs(concFeeFail.actual) * sched.totalRevenue;
          if ([sched.totalRevenue - Math.abs(sched.opexExclDa) - impCf, sched.totalRevenue - Math.abs(sched.opexExclDa) - impCf - ifricCostOut].some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual as number)))) return true;
        }
      }
      // Single-typo cascade from EBITDA (INFRA_EBITDA_BRIDGE_PROOF) into EBITDA Margin, EBIT, CFADS, DSCR & Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && sched && typeof c.actual === "number") {
        const trueEb = ebitdaFail.expected;
        if (c.accountKey === "INFRA_EBITDA_MARGIN_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
          const revExIfric = sched.ifric12ConstructionRev && sched.totalRevenue > sched.ifric12ConstructionRev ? sched.totalRevenue - sched.ifric12ConstructionRev : sched.totalRevenue;
          if ([sched.totalRevenue, revExIfric].some((rb) => rb > 0 && Math.abs((c.actual as number) - trueEb / rb) <= 0.004)) return true;
        } else if (c.accountKey === "INFRA_EBIT_BRIDGE_PROOF" && sched.daAmortization !== undefined) {
          if (Math.abs(c.actual - (trueEb - Math.abs(sched.daAmortization))) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "INFRA_CFADS_BRIDGE_PROOF") {
          const taxOut = sched.cashTaxes !== undefined ? Math.abs(sched.cashTaxes) : 0;
          const mCapOut = sched.maintenanceCapex !== undefined ? Math.abs(sched.maintenanceCapex) : 0;
          if ([trueEb - taxOut - mCapOut, trueEb - taxOut].some((n) => Math.abs((c.actual as number) - n) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)))) return true;
        } else if (c.accountKey === "INFRA_DSCR_PROOF" && sched.debtService && Math.abs(sched.debtService) > 0) {
          const ds = Math.abs(sched.debtService);
          const taxOut = sched.cashTaxes !== undefined ? Math.abs(sched.cashTaxes) : 0;
          const mCapOut = sched.maintenanceCapex !== undefined ? Math.abs(sched.maintenanceCapex) : 0;
          if ([trueEb - taxOut - mCapOut, trueEb - taxOut].some((n) => Math.abs((c.actual as number) - n / ds) <= Math.max(0.05, 0.02 * Math.abs(c.actual as number)))) return true;
        } else if (c.accountKey === "INFRA_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && trueEb > 0) {
          if (Math.abs(c.actual - sched.netDebt / (trueEb * annFactor)) <= Math.max(0.08, 0.02 * Math.abs(c.actual))) return true;
        }
      }
      // RT94-11 (2): Single-typo cascade from CapEx Mix -> FCF Bridge, CFADS Bridge & DSCR (supports implied MaintCapEx = TotalCapEx - ExpansionCapEx!)
      if (capexFail && typeof capexFail.expected === "number" && typeof capexFail.actual === "number" && sched && typeof c.actual === "number") {
        const impliedMaint = sched.expansionCapex !== undefined ? Math.max(0, capexFail.actual - Math.abs(sched.expansionCapex)) : undefined;
        if (c.accountKey === "INFRA_FCF_BRIDGE_PROOF" && sched.ocf !== undefined) {
          const fcfCands = [sched.ocf - capexFail.expected];
          if (impliedMaint !== undefined) fcfCands.push(sched.ocf - impliedMaint);
          if (fcfCands.some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual as number)))) return true;
        }
        if (c.accountKey === "INFRA_CFADS_BRIDGE_PROOF" && sched.ebitda !== undefined && impliedMaint !== undefined) {
          const taxOut = sched.cashTaxes !== undefined ? Math.abs(sched.cashTaxes) : 0;
          if (Math.abs(c.actual - (sched.ebitda - taxOut - impliedMaint)) <= Math.max(sched.moneyTol, 0.01 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "INFRA_DSCR_PROOF" && sched.ebitda !== undefined && impliedMaint !== undefined && sched.debtService && Math.abs(sched.debtService) > 0) {
          const taxOut = sched.cashTaxes !== undefined ? Math.abs(sched.cashTaxes) : 0;
          if (Math.abs(c.actual - (sched.ebitda - taxOut - impliedMaint) / Math.abs(sched.debtService)) <= Math.max(0.05, 0.02 * Math.abs(c.actual))) return true;
        }
      }
      // Single-typo cascade from CFADS Bridge -> DSCR; FCF Bridge -> Distribution Coverage; Net Debt -> Net Leverage
      if (c.accountKey === "INFRA_DSCR_PROOF" && cfadsFail && typeof cfadsFail.expected === "number" && sched?.debtService && Math.abs(sched.debtService) > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - cfadsFail.expected / Math.abs(sched.debtService)) <= Math.max(0.05, 0.02 * Math.abs(c.actual))) return true;
      }
      if (c.accountKey === "INFRA_DIST_COVERAGE_PROOF" && fcfFail && typeof fcfFail.expected === "number" && sched?.distributionsPaid && Math.abs(sched.distributionsPaid) > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - fcfFail.expected / Math.abs(sched.distributionsPaid)) <= Math.max(0.04, 0.02 * Math.abs(c.actual))) return true;
      }
      if (c.accountKey === "INFRA_NET_LEVERAGE_PROOF" && ndFail && typeof ndFail.expected === "number" && sched?.ebitda && sched.ebitda > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - ndFail.expected / (sched.ebitda * annFactor)) <= Math.max(0.08, 0.02 * Math.abs(c.actual))) return true;
      }
      return false;
    };
    const distinctInfraFails = infraFails.filter((c) => !isCascadingInfraDerived(c));
    const infraScore = Math.max(0, Math.round(100 - distinctInfraFails.length * 25 - transportInfraAudit.warningCount * 8));
    const infraTags: string[] = [];
    if (transportInfraAudit.metrics.latestSubSector) infraTags.push(transportInfraAudit.metrics.latestSubSector);
    if (transportInfraAudit.metrics.latestEbitdaMarginPct !== undefined) infraTags.push(`EBITDA ${(transportInfraAudit.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    if (transportInfraAudit.metrics.latestDscrX !== undefined) infraTags.push(`DSCR ${transportInfraAudit.metrics.latestDscrX.toFixed(2)}x`);
    if (transportInfraAudit.metrics.latestConcessionLifeYrs !== undefined) infraTags.push(`Life ${transportInfraAudit.metrics.latestConcessionLifeYrs.toFixed(1)}y`);
    pillars.push({
      id: "AIRPORTS_TOLLROADS_INFRA",
      name: "Airports, Toll Roads & Ports",
      status: transportInfraAudit.overallStatus,
      score: infraScore,
      weight: 1,
      passCount: transportInfraAudit.passCount,
      warningCount: transportInfraAudit.warningCount,
      failCount: transportInfraAudit.failCount,
      headline: `Transport Infra Concessions (${transportInfraAudit.metrics.periodsAnalyzed} periods${infraTags.length > 0 ? ` · ${infraTags.join(" · ")}` : ""}): ${transportInfraAudit.passCount} Pass · ${transportInfraAudit.warningCount} Warn · ${transportInfraAudit.failCount} Fail`,
    });
    for (const c of transportInfraAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingInfraDerived(c);
        pushFlag("AIRPORTS_TOLLROADS_INFRA", "Airports, Toll Roads & Ports", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("AIRPORTS_TOLLROADS_INFRA", "Airports, Toll Roads & Ports", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AIRPORTS_TOLLROADS_INFRA",
      name: "Airports, Toll Roads & Ports",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Regulated Transport Infrastructure (Airports PAX/Yield, Toll Roads Traffic/Tariff, Container Ports TEUs, IFRIC 12, Concession EBITDA, Project DSCR or Remaining Concession Life) schedule detected.",
    });
  }

  // ── Pillar 76: Institutional Metals, Mining, Gold/Copper & Precious-Metal Royalties/Streaming (Weight 1 — 17×2% + 66×1% = 100%!) ──
  const miningMetalsAudit = runMiningMetalsRoyaltiesAudit({ xlsxModel: input.xlsxModel, pdfModel: input.pdfModel, sourceName, materiality: safeMateriality });
  if (miningMetalsAudit.overallStatus !== "NOT_DETECTED") {
    for (const w of miningMetalsAudit.warnings) addWarning(w);
    const minFails = miningMetalsAudit.checks.filter((c) => c.status === "FAIL");
    const minSchedByKey = new Map(miningMetalsAudit.schedule.map((s) => [`${s.sheet}||${s.period}`, s]));
    const minSchedIdxByKey = new Map<string, number>();
    const minSchedBySheet = new Map<string, typeof miningMetalsAudit.schedule>();
    for (const s of miningMetalsAudit.schedule) {
      const arr = minSchedBySheet.get(s.sheet) ?? [];
      minSchedIdxByKey.set(`${s.sheet}||${s.period}`, arr.length);
      arr.push(s);
      minSchedBySheet.set(s.sheet, arr);
    }
    const isCascadingMinDerived = (c: (typeof minFails)[number]): boolean => {
      const samePeriodFails = minFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const sched = minSchedByKey.get(`${c.sheet}||${c.period}`);
      const annFactor = sched && sched.monthsInPeriod > 0 && sched.monthsInPeriod < 12 ? 12 / sched.monthsInPeriod : 1;

      // RT95-11 (6): Adjacent-period Reserves Carryforward cascading from immediately preceding period Rollforward OR same-period Beginning Reserves typo!
      if (c.accountKey === "MIN_RESERVES_CARRYFORWARD" && typeof c.actual === "number" && typeof c.expected === "number") {
        const sheetArr = minSchedBySheet.get(c.sheet) ?? [];
        const curIdx = minSchedIdxByKey.get(`${c.sheet}||${c.period}`) ?? -1;
        const prevPeriod = curIdx > 0 ? sheetArr[curIdx - 1]?.period : undefined;
        if (prevPeriod) {
          const priorRf = minFails.find((f) => f.sheet === c.sheet && f.period === prevPeriod && f.accountKey === "MIN_RESERVES_ROLLFORWARD" && typeof f.expected === "number" && typeof f.actual === "number" && Math.abs(f.actual - (c.expected as number)) <= Math.max(10_000, 0.01 * Math.abs(c.expected as number)));
          if (priorRf && typeof priorRf.expected === "number" && Math.abs(c.actual - priorRf.expected) <= Math.max(10_000, 0.01 * Math.abs(c.actual))) return true;
        }
        const curRf = samePeriodFails.find((f) => f.accountKey === "MIN_RESERVES_ROLLFORWARD" && typeof f.expected === "number" && typeof f.actual === "number");
        if (curRf && typeof curRf.expected === "number" && typeof curRf.actual === "number") {
          // If replacing cur.begReserves (c.actual) with prior.endReserves (c.expected) fixes current Rollforward:
          const adjCurExp = curRf.expected - c.actual + c.expected;
          if (Math.abs(curRf.actual - adjCurExp) <= Math.max(10_000, 0.01 * Math.abs(curRf.actual))) return true;
        }
      }
      if (samePeriodFails.length === 0 || !sched) return false;
      const stripFail = samePeriodFails.find((f) => f.accountKey === "MIN_STRIP_RATIO_PROOF");
      const auMetFail = samePeriodFails.find((f) => f.accountKey === "MIN_GOLD_METALLURGY_PROOF");
      const cuMetFail = samePeriodFails.find((f) => f.accountKey === "MIN_COPPER_METALLURGY_PROOF");
      const metalRevFail = samePeriodFails.find((f) => f.accountKey === "MIN_METAL_REV_PROOF");
      const netRevFail = samePeriodFails.find((f) => f.accountKey === "MIN_NET_REV_BRIDGE_PROOF");
      const aiscFail = samePeriodFails.find((f) => f.accountKey === "MIN_AISC_BRIDGE_PROOF");
      const aiscMgnFail = samePeriodFails.find((f) => f.accountKey === "MIN_AISC_MARGIN_PROOF");
      const sustPerOzFail = samePeriodFails.find((f) => f.accountKey === "MIN_SUST_CAPEX_PER_OZ_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "MIN_EBITDA_BRIDGE_PROOF");
      const capexFail = samePeriodFails.find((f) => f.accountKey === "MIN_CAPEX_MIX_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "MIN_NET_DEBT_PROOF");
      const resRfFail = samePeriodFails.find((f) => f.accountKey === "MIN_RESERVES_ROLLFORWARD");

      // RT95-11 (1): Ore Milled typo -> Strip Ratio <-> Gold Metallurgy <-> Copper Metallurgy
      if ((c.accountKey === "MIN_GOLD_METALLURGY_PROOF" || c.accountKey === "MIN_COPPER_METALLURGY_PROOF") && stripFail && typeof stripFail.actual === "number" && stripFail.actual > 0 && sched.wasteMinedTonnes && typeof c.actual === "number") {
        const impOre = sched.wasteMinedTonnes / stripFail.actual;
        if (c.accountKey === "MIN_GOLD_METALLURGY_PROOF" && sched.headGradeGpt && sched.recoveryRatePct) {
          const expAu = ((impOre * sched.headGradeGpt) / 31.1034768) * sched.recoveryRatePct;
          if (Math.abs(c.actual - expAu) <= Math.max(500, 0.03 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "MIN_COPPER_METALLURGY_PROOF" && sched.headGradePct && sched.recoveryRatePct) {
          const expCu = impOre * sched.headGradePct * 2204.62262185 * sched.recoveryRatePct;
          if (Math.abs(c.actual - expCu) <= Math.max(1e6, 0.045 * Math.abs(c.actual))) return true;
        }
      }
      // RT95-11 (2): Shared Recovery % or Ore Milled typo between Au Metallurgy and Cu Metallurgy
      if (c.accountKey === "MIN_COPPER_METALLURGY_PROOF" && auMetFail && typeof auMetFail.expected === "number" && typeof auMetFail.actual === "number" && auMetFail.expected > 0 && typeof c.expected === "number" && typeof c.actual === "number" && c.expected > 0) {
        const ratioAu = auMetFail.actual / auMetFail.expected;
        const ratioCu = c.actual / c.expected;
        if (Math.abs(ratioAu - ratioCu) <= 0.04 * Math.max(1, Math.abs(ratioAu))) return true;
      }

      // Payable Gold Oz typo -> cascades from Gold Metallurgy into Metal Revenue (incl. TC/RC when Gross absent!), Sustaining CapEx/oz & RLI
      if (auMetFail && typeof auMetFail.expected === "number" && auMetFail.expected > 0 && typeof c.actual === "number") {
        if (c.accountKey === "MIN_METAL_REV_PROOF" && sched.realizedGoldPricePerOz) {
          const expG = auMetFail.expected * sched.realizedGoldPricePerOz + (sched.payableCopperLbs && sched.realizedCopperPricePerLb ? sched.payableCopperLbs * sched.realizedCopperPricePerLb : 0);
          const tcDed = !sched.grossMetalRevenue && sched.tcRcDeductions ? Math.abs(sched.tcRcDeductions) : 0;
          if ([expG, expG - tcDed].some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.02 * Math.abs(c.actual as number)))) return true;
        }
        if (c.accountKey === "MIN_SUST_CAPEX_PER_OZ_PROOF" && sched.sustainingCapex !== undefined) {
          if (Math.abs(c.actual - sched.sustainingCapex / auMetFail.expected) <= Math.max(5, 0.02 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "MIN_RESERVE_LIFE_PROOF" && sched.endReservesOz) {
          if (Math.abs(c.actual - sched.endReservesOz / (auMetFail.expected * annFactor)) <= Math.max(0.4, 0.03 * Math.abs(c.actual))) return true;
        }
      }
      // RT95-11 (3): Payable Copper lbs typo -> Copper Metallurgy -> Metal Revenue
      if (c.accountKey === "MIN_METAL_REV_PROOF" && cuMetFail && typeof cuMetFail.expected === "number" && cuMetFail.expected > 0 && sched.realizedCopperPricePerLb && typeof c.actual === "number") {
        const expG = cuMetFail.expected * sched.realizedCopperPricePerLb + (sched.payableGoldOz && sched.realizedGoldPricePerOz ? sched.payableGoldOz * sched.realizedGoldPricePerOz : 0);
        const tcDed = !sched.grossMetalRevenue && sched.tcRcDeductions ? Math.abs(sched.tcRcDeductions) : 0;
        if ([expG, expG - tcDed].some((cand) => Math.abs((c.actual as number) - cand) <= Math.max(sched.moneyTol, 0.025 * Math.abs(c.actual as number)))) return true;
      }
      // RT95-11 (4): Realized Gold Price typo -> Metal Revenue <-> AISC Margin <-> Stream Delivery %
      if (metalRevFail && typeof metalRevFail.actual === "number" && typeof c.actual === "number") {
        const ozDenom = sched.payableGoldOz ?? sched.geosSold;
        if (ozDenom && ozDenom > 0) {
          const cuPart = sched.payableCopperLbs && sched.realizedCopperPricePerLb ? sched.payableCopperLbs * sched.realizedCopperPricePerLb : 0;
          const tcAdd = !sched.grossMetalRevenue && sched.tcRcDeductions ? Math.abs(sched.tcRcDeductions) : 0;
          const impAuPrices = [(metalRevFail.actual - cuPart) / ozDenom, (metalRevFail.actual + tcAdd - cuPart) / ozDenom];
          if (c.accountKey === "MIN_AISC_MARGIN_PROOF" && sched.aiscPerOz !== undefined) {
            if (impAuPrices.some((p) => p > 0 && Math.abs((c.actual as number) - (p - sched.aiscPerOz!)) <= Math.max(5, 0.02 * p))) return true;
          }
          if (c.accountKey === "MIN_STREAM_DELIVERY_PCT_PROOF" && sched.streamDeliveryCostPerOz !== undefined) {
            if (impAuPrices.some((p) => p > 0 && Math.abs((c.actual as number) - Math.abs(sched.streamDeliveryCostPerOz!) / p) <= 0.008)) return true;
          }
        }
      }
      if (c.accountKey === "MIN_STREAM_DELIVERY_PCT_PROOF" && aiscMgnFail && typeof aiscMgnFail.actual === "number" && sched.aiscPerOz !== undefined && sched.streamDeliveryCostPerOz !== undefined && typeof c.actual === "number") {
        const impAuP = aiscMgnFail.actual + sched.aiscPerOz;
        if (impAuP > 0 && Math.abs(c.actual - Math.abs(sched.streamDeliveryCostPerOz) / impAuP) <= 0.008) return true;
      }

      // Sustaining CapEx/oz typo -> AISC Bridge -> AISC Margin
      if (c.accountKey === "MIN_AISC_BRIDGE_PROOF" && sustPerOzFail && typeof sustPerOzFail.expected === "number" && sched.cashCostPerOz !== undefined && typeof c.actual === "number") {
        const expA = sched.cashCostPerOz + sustPerOzFail.expected + (sched.gaExplPerOz ?? 0);
        if (Math.abs(c.actual - expA) <= Math.max(5, 0.015 * Math.abs(c.actual))) return true;
      }
      if (c.accountKey === "MIN_AISC_MARGIN_PROOF" && aiscFail && typeof aiscFail.expected === "number" && sched.realizedGoldPricePerOz !== undefined && typeof c.actual === "number") {
        if (Math.abs(c.actual - (sched.realizedGoldPricePerOz - aiscFail.expected)) <= Math.max(5, 0.015 * Math.abs(sched.realizedGoldPricePerOz))) return true;
      }
      // Metal Rev / Net Rev typo -> Net Rev Bridge, EBITDA Bridge, EBITDA Margin
      const revSrc = netRevFail ?? metalRevFail;
      if (revSrc && typeof revSrc.expected === "number" && revSrc.expected > 0 && typeof c.actual === "number") {
        if (c.accountKey === "MIN_NET_REV_BRIDGE_PROOF" && metalRevFail && typeof metalRevFail.expected === "number" && sched.tcRcDeductions !== undefined) {
          if (Math.abs(c.actual - (metalRevFail.expected - Math.abs(sched.tcRcDeductions))) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "MIN_EBITDA_BRIDGE_PROOF" && sched.operatingCosts !== undefined) {
          if (Math.abs(c.actual - (revSrc.expected - Math.abs(sched.operatingCosts))) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "MIN_EBITDA_MARGIN_PROOF" && sched.ebitda !== undefined) {
          if (Math.abs(c.actual - sched.ebitda / revSrc.expected) <= 0.005) return true;
        }
      }
      // EBITDA typo -> EBITDA Margin, EBIT Bridge, Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expected === "number" && typeof c.actual === "number") {
        const trueEb = ebitdaFail.expected;
        const effRev = sched.netRevenue ?? sched.grossMetalRevenue;
        if (c.accountKey === "MIN_EBITDA_MARGIN_PROOF" && effRev && effRev > 0) {
          if (Math.abs(c.actual - trueEb / effRev) <= 0.005) return true;
        } else if (c.accountKey === "MIN_EBIT_BRIDGE_PROOF" && sched.ddaExpense !== undefined) {
          if (Math.abs(c.actual - (trueEb - Math.abs(sched.ddaExpense))) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
        } else if (c.accountKey === "MIN_NET_LEVERAGE_PROOF" && sched.netDebt !== undefined && trueEb > 0) {
          if (Math.abs(c.actual - sched.netDebt / (trueEb * annFactor)) <= Math.max(0.08, 0.02 * Math.abs(c.actual))) return true;
        }
      }
      // CapEx Mix -> FCF Bridge & Sustaining CapEx/oz; Net Debt -> Net Leverage; Reserves Rollforward -> RLI
      if (capexFail && typeof capexFail.expected === "number" && typeof capexFail.actual === "number" && typeof c.actual === "number") {
        if (c.accountKey === "MIN_FCF_BRIDGE_PROOF" && sched.ocf !== undefined) {
          if (Math.abs(c.actual - (sched.ocf - capexFail.expected)) <= Math.max(sched.moneyTol, 0.015 * Math.abs(c.actual))) return true;
        }
        if (c.accountKey === "MIN_SUST_CAPEX_PER_OZ_PROOF" && sched.growthCapex !== undefined && sched.payableGoldOz && sched.payableGoldOz > 0) {
          const impSust = capexFail.actual - sched.growthCapex;
          if (Math.abs(c.actual - impSust / sched.payableGoldOz) <= Math.max(5, 0.02 * Math.abs(c.actual))) return true;
        }
      }
      if (c.accountKey === "MIN_NET_LEVERAGE_PROOF" && ndFail && typeof ndFail.expected === "number" && sched.ebitda && sched.ebitda > 0 && typeof c.actual === "number") {
        if (Math.abs(c.actual - ndFail.expected / (sched.ebitda * annFactor)) <= Math.max(0.08, 0.02 * Math.abs(c.actual))) return true;
      }
      if (c.accountKey === "MIN_RESERVE_LIFE_PROOF" && resRfFail && typeof resRfFail.expected === "number" && typeof c.actual === "number") {
        const annProd = (sched.payableGoldOz ?? sched.geosSold ?? 0) * annFactor;
        if (annProd > 0 && Math.abs(c.actual - resRfFail.expected / annProd) <= Math.max(0.4, 0.03 * Math.abs(c.actual))) return true;
      }
      return false;
    };
    const distinctMinFails = minFails.filter((c) => !isCascadingMinDerived(c));
    const minScore = Math.max(0, Math.round(100 - distinctMinFails.length * 25 - miningMetalsAudit.warningCount * 8));
    const minTags: string[] = [];
    if (miningMetalsAudit.metrics.latestSubSector) minTags.push(miningMetalsAudit.metrics.latestSubSector);
    if (miningMetalsAudit.metrics.latestAiscPerOz !== undefined) {
      minTags.push(`AISC ${formatMiningCurrencySymbol(miningMetalsAudit.metrics.latestCurrency)}${miningMetalsAudit.metrics.latestAiscPerOz.toFixed(0)}/oz`);
    }
    if (miningMetalsAudit.metrics.latestEbitdaMarginPct !== undefined) minTags.push(`EBITDA ${(miningMetalsAudit.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    if (miningMetalsAudit.metrics.latestReserveLifeYears !== undefined) minTags.push(`RLI ${miningMetalsAudit.metrics.latestReserveLifeYears.toFixed(1)}y`);
    pillars.push({
      id: "MINING_METALS_ROYALTIES",
      name: "Metals, Mining & Royalties",
      status: miningMetalsAudit.overallStatus,
      score: minScore,
      weight: 1,
      passCount: miningMetalsAudit.passCount,
      warningCount: miningMetalsAudit.warningCount,
      failCount: miningMetalsAudit.failCount,
      headline: `Metals, Mining & Royalties (${miningMetalsAudit.metrics.periodsAnalyzed} periods${minTags.length > 0 ? ` · ${minTags.join(" · ")}` : ""}): ${miningMetalsAudit.passCount} Pass · ${miningMetalsAudit.warningCount} Warn · ${miningMetalsAudit.failCount} Fail`,
    });
    for (const c of miningMetalsAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingMinDerived(c);
        pushFlag("MINING_METALS_ROYALTIES", "Metals, Mining & Royalties", isDerived ? "HIGH" : "CRITICAL", "RED", c.label, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("MINING_METALS_ROYALTIES", "Metals, Mining & Royalties", "MEDIUM", "AMBER", c.label, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "MINING_METALS_ROYALTIES",
      name: "Metals, Mining & Royalties",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Metals, Mining, Gold/Copper Operations or Precious-Metal Royalty/Streaming (Metallurgy, WGC AISC/oz, TC/RC, GEOs, P&P Reserves Rollforward or RLI) schedule detected.",
    });
  }

  // ── Pillar 77: Institutional Industrial, Building Products, HVAC, Electronics & Foodservice Wholesale Distribution (Weight 1 — 15×2% + 70×1% = 100%) ──
  const distributionAudit = runSpecialtyDistributionAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (distributionAudit.overallStatus !== "NOT_DETECTED") {
    for (const w of distributionAudit.warnings) addWarning(w);
    const distFails = distributionAudit.checks.filter((c) => c.status === "FAIL");
    const distSchedByKey = new Map(distributionAudit.schedule.map((s) => [`${s.sheet}\0${s.period}`, s]));
    const isCascadingDistDerived = (c: (typeof distributionAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const sched = distSchedByKey.get(`${c.sheet}\0${c.period}`);
      if (!sched) return false;
      const samePeriodFails = distFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const adsFail = samePeriodFails.find((f) => f.accountKey === "DIST_DAILY_SALES_PROOF");
      const gpFail = samePeriodFails.find((f) => f.accountKey === "DIST_GROSS_PROFIT_PROOF");
      const ebitFail = samePeriodFails.find((f) => f.accountKey === "DIST_EBIT_BRIDGE_PROOF");
      const ebitdaFail = samePeriodFails.find((f) => f.accountKey === "DIST_EBITDA_BRIDGE_PROOF");
      const nwcFail = samePeriodFails.find((f) => f.accountKey === "DIST_NWC_BRIDGE_PROOF");
      const fcfFail = samePeriodFails.find((f) => f.accountKey === "DIST_FCF_BRIDGE_PROOF");
      const ndFail = samePeriodFails.find((f) => f.accountKey === "DIST_NET_DEBT_PROOF");
      const brRfFail = samePeriodFails.find((f) => f.accountKey === "DIST_BRANCH_ROLLFORWARD_PROOF");
      const dsoFail = samePeriodFails.find((f) => f.accountKey === "DIST_DSO_PROOF");
      const dioFail = samePeriodFails.find((f) => f.accountKey === "DIST_DIO_PROOF");
      const dpoFail = samePeriodFails.find((f) => f.accountKey === "DIST_DPO_PROOF");
      const invTurnFail = samePeriodFails.find((f) => f.accountKey === "DIST_INVENTORY_TURNOVER_PROOF");

      const effGp = sched.grossProfit ?? (sched.netSales !== undefined && sched.cogs !== undefined ? sched.netSales - sched.cogs : undefined);
      const effNwc = sched.netWorkingCapital ?? (sched.accountsReceivable !== undefined && sched.inventory !== undefined && sched.accountsPayable !== undefined ? sched.accountsReceivable + sched.inventory - sched.accountsPayable : undefined);
      const effFcf = sched.fcf ?? (sched.ocf !== undefined && sched.capex !== undefined ? sched.ocf - sched.capex : undefined);
      const effNd = sched.netDebt ?? (sched.totalDebt !== undefined && sched.cash !== undefined ? sched.totalDebt - sched.cash : undefined);

      // RT96-08 (1): Cross-period Branch Rollforward -> Next-period Branch Carryforward cascade!
      if (c.accountKey === "DIST_BRANCH_CARRYFORWARD_PROOF" && typeof c.actualValue === "number") {
        const priorRfFails = distFails.filter(
          (f) => f.sheet === c.sheet && f.accountKey === "DIST_BRANCH_ROLLFORWARD_PROOF" && f.period !== c.period,
        );
        if (priorRfFails.some((pf) => typeof pf.expectedValue === "number" && Math.abs(c.actualValue! - pf.expectedValue) <= 0.5)) {
          return true;
        }
      }

      // RT96-08 (2): Single Net Sales typo -> infer implied true Net Sales from ADS or Gross Profit + COGS!
      const impliedNetSalesCands: number[] = [];
      if (adsFail && sched.averageDailySales && sched.sellingDays) impliedNetSalesCands.push(sched.averageDailySales * sched.sellingDays);
      if (gpFail && sched.grossProfit !== undefined && sched.cogs !== undefined) impliedNetSalesCands.push(sched.grossProfit + sched.cogs);
      if (impliedNetSalesCands.length > 0 && typeof c.actualValue === "number") {
        for (const impSales of impliedNetSalesCands) {
          if (impSales <= 0) continue;
          if (c.accountKey === "DIST_GROSS_PROFIT_PROOF" && adsFail && sched.cogs !== undefined) {
            if (Math.abs(c.actualValue - (impSales - sched.cogs)) <= Math.max(1, Math.abs(c.actualValue) * 0.015)) return true;
          }
          if (c.accountKey === "DIST_PRIVATE_LABEL_MIX_PROOF" && sched.privateLabelSales !== undefined) {
            if (Math.abs(c.actualValue - (sched.privateLabelSales / impSales) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_ECOMMERCE_MIX_PROOF" && sched.ecommerceSales !== undefined) {
            if (Math.abs(c.actualValue - (sched.ecommerceSales / impSales) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_GROSS_MARGIN_PROOF" && effGp !== undefined) {
            if (Math.abs(c.actualValue - (effGp / impSales) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_OPEX_RATIO_PROOF" && sched.opex !== undefined) {
            if (Math.abs(c.actualValue - (sched.opex / impSales) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_EBITDA_MARGIN_PROOF" && sched.adjEbitda !== undefined) {
            if (Math.abs(c.actualValue - (sched.adjEbitda / impSales) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_SALES_PER_BRANCH_PROOF" && (sched.endBranches || sched.begBranches)) {
            const annS = impSales * sched.annualizationFactor;
            const endBr = sched.endBranches ?? sched.begBranches!;
            const avgBr = sched.begBranches !== undefined && sched.endBranches !== undefined ? (sched.begBranches + sched.endBranches) / 2 : endBr;
            if ([annS / endBr, annS / avgBr].some((cand) => Math.abs((c.actualValue as number) - cand) <= Math.max(1, Math.abs(cand) * 0.02))) return true;
          }
          if (c.accountKey === "DIST_NWC_PCT_SALES_PROOF" && effNwc !== undefined) {
            if (Math.abs(c.actualValue - (effNwc / (impSales * sched.annualizationFactor)) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "DIST_DSO_PROOF" && sched.accountsReceivable !== undefined) {
            const annS = impSales * sched.annualizationFactor;
            if ([365, 360].some((d) => Math.abs((c.actualValue as number) - (sched.accountsReceivable! / annS) * d) <= 1.5)) return true;
          }
        }
      }

      // RT96-08 (3): Single COGS typo -> Gross Profit Bridge -> DIO, DPO & Inventory Turnover!
      if (gpFail && sched.netSales !== undefined && sched.grossProfit !== undefined && typeof c.actualValue === "number") {
        const impCogs = sched.netSales - sched.grossProfit;
        if (impCogs > 0) {
          const annImpCogs = impCogs * sched.annualizationFactor;
          if (c.accountKey === "DIST_DIO_PROOF" && sched.inventory !== undefined) {
            if ([365, 360].some((d) => Math.abs((c.actualValue as number) - (sched.inventory! / annImpCogs) * d) <= 1.5)) return true;
          }
          if (c.accountKey === "DIST_DPO_PROOF" && sched.accountsPayable !== undefined) {
            if ([365, 360].some((d) => Math.abs((c.actualValue as number) - (sched.accountsPayable! / annImpCogs) * d) <= 1.5)) return true;
          }
          if (c.accountKey === "DIST_INVENTORY_TURNOVER_PROOF" && sched.inventory && sched.inventory > 0) {
            if (Math.abs(c.actualValue - annImpCogs / sched.inventory) <= Math.max(0.1, Math.abs(c.actualValue) * 0.03)) return true;
          }
        }
      }

      // RT96-08 (4): Single Inventory / AR / AP typo -> NWC Bridge -> DIO / Inventory Turnover / DSO / DPO!
      if (nwcFail && typeof c.actualValue === "number") {
        if (sched.netWorkingCapital !== undefined && sched.accountsReceivable !== undefined && sched.accountsPayable !== undefined) {
          const impInv = sched.netWorkingCapital - sched.accountsReceivable + sched.accountsPayable;
          if (impInv > 0 && sched.cogs && sched.cogs > 0) {
            const annCogs = sched.cogs * sched.annualizationFactor;
            if (c.accountKey === "DIST_DIO_PROOF" && [365, 360].some((d) => Math.abs((c.actualValue as number) - (impInv / annCogs) * d) <= 1.5)) return true;
            if (c.accountKey === "DIST_INVENTORY_TURNOVER_PROOF" && Math.abs(c.actualValue - annCogs / impInv) <= Math.max(0.1, Math.abs(c.actualValue) * 0.03)) return true;
          }
        }
        if (sched.netWorkingCapital !== undefined && sched.inventory !== undefined && sched.accountsPayable !== undefined) {
          const impAr = sched.netWorkingCapital - sched.inventory + sched.accountsPayable;
          if (impAr > 0 && sched.netSales && sched.netSales > 0 && c.accountKey === "DIST_DSO_PROOF") {
            const annS = sched.netSales * sched.annualizationFactor;
            if ([365, 360].some((d) => Math.abs((c.actualValue as number) - (impAr / annS) * d) <= 1.5)) return true;
          }
        }
        if (sched.netWorkingCapital !== undefined && sched.accountsReceivable !== undefined && sched.inventory !== undefined) {
          const impAp = sched.accountsReceivable + sched.inventory - sched.netWorkingCapital;
          if (impAp > 0 && sched.cogs && sched.cogs > 0 && c.accountKey === "DIST_DPO_PROOF") {
            const annCogs = sched.cogs * sched.annualizationFactor;
            if ([365, 360].some((d) => Math.abs((c.actualValue as number) - (impAp / annCogs) * d) <= 1.5)) return true;
          }
        }
      }
      // DIO <-> Inventory Turnover shared Inventory/COGS cascade when NWC isn't present
      if (c.accountKey === "DIST_INVENTORY_TURNOVER_PROOF" && dioFail && typeof dioFail.actualValue === "number" && dioFail.actualValue > 0 && typeof c.actualValue === "number") {
        if ([365, 360].some((d) => Math.abs((c.actualValue as number) - d / dioFail.actualValue!) <= Math.max(0.12, Math.abs(c.actualValue as number) * 0.03))) return true;
      }
      if (c.accountKey === "DIST_DIO_PROOF" && invTurnFail && typeof invTurnFail.actualValue === "number" && invTurnFail.actualValue > 0 && typeof c.actualValue === "number") {
        if (!nwcFail && !gpFail && [365, 360].some((d) => Math.abs((c.actualValue as number) - d / invTurnFail.actualValue!) <= 1.5)) {
          // Only demote DIO if InvTurn is already the primary (avoid symmetric mutual demotion by picking DIO as primary when both fail!)
          return false;
        }
      }

      // Gross Profit typo -> Gross Margin & EBIT Bridge
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.accountKey === "DIST_GROSS_MARGIN_PROOF" && sched.netSales && sched.netSales > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.netSales) * 100) <= 0.35) return true;
        }
        if (c.accountKey === "DIST_EBIT_BRIDGE_PROOF" && sched.opex !== undefined) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue - sched.opex)) <= Math.max(1, Math.abs(c.actualValue) * 0.015)) return true;
        }
      }
      // EBIT typo -> EBITDA Bridge & ROIC
      if (ebitFail && typeof ebitFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.accountKey === "DIST_EBITDA_BRIDGE_PROOF" && sched.da !== undefined) {
          if (Math.abs(c.actualValue - (ebitFail.expectedValue + sched.da + (sched.ebitdaAdjustments ?? 0))) <= Math.max(1, Math.abs(c.actualValue) * 0.015)) return true;
        }
        if (c.accountKey === "DIST_ROIC_PROOF" && sched.nopat === undefined && sched.investedCapital && sched.investedCapital > 0) {
          if (Math.abs(c.actualValue - ((ebitFail.expectedValue * sched.annualizationFactor) / sched.investedCapital) * 100) <= 0.35) return true;
        }
      }
      // EBITDA typo -> EBITDA Margin, FCF Conversion (with OCF-CapEx fallback) & Net Leverage (with TotalDebt-Cash fallback)
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.accountKey === "DIST_EBITDA_MARGIN_PROOF" && sched.netSales && sched.netSales > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.netSales) * 100) <= 0.35) return true;
        }
        if (c.accountKey === "DIST_FCF_CONVERSION_PROOF" && effFcf !== undefined) {
          if (Math.abs(c.actualValue - (effFcf / ebitdaFail.expectedValue) * 100) <= 0.5) return true;
        }
        if (c.accountKey === "DIST_NET_LEVERAGE_PROOF" && effNd !== undefined) {
          if (Math.abs(c.actualValue - effNd / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= Math.max(0.1, Math.abs(c.actualValue) * 0.03)) return true;
        }
      }
      // NWC typo -> NWC % of Sales; FCF typo -> FCF Conversion; Net Debt typo -> Net Leverage
      if (c.accountKey === "DIST_NWC_PCT_SALES_PROOF" && nwcFail && typeof nwcFail.expectedValue === "number" && sched.netSales && sched.netSales > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (nwcFail.expectedValue / (sched.netSales * sched.annualizationFactor)) * 100) <= 0.35) return true;
      }
      if (c.accountKey === "DIST_FCF_CONVERSION_PROOF" && fcfFail && typeof fcfFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= 0.5) return true;
      }
      if (c.accountKey === "DIST_NET_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= Math.max(0.1, Math.abs(c.actualValue) * 0.03)) return true;
      }
      // Branch Rollforward typo -> Sales per Branch
      if (c.accountKey === "DIST_SALES_PER_BRANCH_PROOF" && brRfFail && typeof brRfFail.expectedValue === "number" && brRfFail.expectedValue > 0 && sched.netSales && typeof c.actualValue === "number") {
        const annS = sched.netSales * sched.annualizationFactor;
        const avgBr = sched.begBranches !== undefined ? (sched.begBranches + brRfFail.expectedValue) / 2 : brRfFail.expectedValue;
        if ([annS / brRfFail.expectedValue, annS / avgBr].some((cand) => Math.abs((c.actualValue as number) - cand) <= Math.max(1, Math.abs(cand) * 0.02))) return true;
      }
      // DSO / DIO / DPO typo -> CCC
      if (c.accountKey === "DIST_CCC_PROOF" && (dsoFail || dioFail || dpoFail) && typeof c.actualValue === "number") {
        const dsoE = typeof dsoFail?.expectedValue === "number" ? dsoFail.expectedValue : sched.dsoDays;
        const dioE = typeof dioFail?.expectedValue === "number" ? dioFail.expectedValue : sched.dioDays;
        const dpoE = typeof dpoFail?.expectedValue === "number" ? dpoFail.expectedValue : sched.dpoDays;
        if (dsoE !== undefined && dioE !== undefined && dpoE !== undefined && Math.abs(c.actualValue - (dsoE + dioE - dpoE)) <= 1.5) return true;
      }
      return false;
    };
    const distinctDistFails = distFails.filter((c) => !isCascadingDistDerived(c));
    const distScore = Math.max(0, Math.round(100 - distinctDistFails.length * 25 - distributionAudit.warningCount * 8));
    const distTags: string[] = [];
    if (distributionAudit.metrics.latestGrossMarginPct !== undefined) distTags.push(`GM ${distributionAudit.metrics.latestGrossMarginPct.toFixed(1)}%`);
    if (distributionAudit.metrics.latestAdjEbitdaMarginPct !== undefined) distTags.push(`EBITDA ${distributionAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    if (distributionAudit.metrics.latestCccDays !== undefined) distTags.push(`CCC ${distributionAudit.metrics.latestCccDays.toFixed(0)}d`);
    if (distributionAudit.metrics.latestAverageDailySales !== undefined) {
      // RT96-13: Full B/M/K scaling for ADS headline tag!
      distTags.push(`ADS ${formatDistributionMoney(distributionAudit.metrics.latestAverageDailySales, distributionAudit.metrics.currency)}/d`);
    }
    pillars.push({
      id: "SPECIALTY_DISTRIBUTION_WHOLESALE",
      name: "Specialty & Wholesale Distribution",
      status: distributionAudit.overallStatus,
      score: distScore,
      weight: 1,
      passCount: distributionAudit.passCount,
      warningCount: distributionAudit.warningCount,
      failCount: distributionAudit.failCount,
      headline: `${distributionAudit.metrics.subsectorLabel} (${distributionAudit.metrics.periodCount} periods${distTags.length > 0 ? ` · ${distTags.join(" · ")}` : ""}): ${distributionAudit.passCount} Pass · ${distributionAudit.warningCount} Warn · ${distributionAudit.failCount} Fail`,
    });
    for (const c of distributionAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingDistDerived(c);
        pushFlag("SPECIALTY_DISTRIBUTION_WHOLESALE", "Specialty & Wholesale Distribution", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("SPECIALTY_DISTRIBUTION_WHOLESALE", "Specialty & Wholesale Distribution", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SPECIALTY_DISTRIBUTION_WHOLESALE",
      name: "Specialty & Wholesale Distribution",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Industrial, Building Products, HVAC, Electronics or Foodservice Wholesale Distribution (Average Daily Sales, Selling Days, Branch Rollforward, CCC/DSO/DIO/DPO or Private Label Mix) schedule detected.",
    });
  }

  // ── Pillar 78: Institutional Life Insurance, Annuities, Retirement & Bermudian Life Reinsurance (Weight 1 — 15×2% + 70×1% = 100%) ──
  const lifeAnnuityAudit = runLifeAnnuityReinsuranceAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (lifeAnnuityAudit.overallStatus !== "NOT_DETECTED") {
    for (const w of lifeAnnuityAudit.warnings) addWarning(w);
    const lifeFails = lifeAnnuityAudit.checks.filter((c) => c.status === "FAIL");
    const lifeSchedByKey = new Map(lifeAnnuityAudit.schedule.map((s) => [`${s.sheet}\0${s.period}`, s]));
    const isImmediatePriorPeriod = (prevS: (typeof lifeAnnuityAudit.schedule)[number], currS: (typeof lifeAnnuityAudit.schedule)[number]): boolean => {
      if (prevS.sheet !== currS.sheet || prevS.annualizationFactor !== currS.annualizationFactor) return false;
      const pY = Math.floor(prevS.seq / 100);
      const cY = Math.floor(currS.seq / 100);
      const pQ = Math.floor((prevS.seq % 100) / 10);
      const cQ = Math.floor((currS.seq % 100) / 10);
      if (prevS.annualizationFactor === 1) return cY === pY + 1;
      if (prevS.annualizationFactor === 4) return (cY === pY && cQ === pQ + 1) || (cY === pY + 1 && pQ === 4 && cQ === 1);
      return false;
    };
    const isCascadingLifeDerived = (c: (typeof lifeAnnuityAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const sched = lifeSchedByKey.get(`${c.sheet}\0${c.period}`);
      if (!sched) return false;
      const samePeriodFails = lifeFails.filter((f) => f.sheet === c.sheet && f.period === c.period && f.id !== c.id);
      const revFail = samePeriodFails.find((f) => f.accountKey === "LIFE_REV_MIX_PROOF");
      const yieldFail = samePeriodFails.find((f) => f.accountKey === "LIFE_INV_YIELD_PROOF");
      const benRatioFail = samePeriodFails.find((f) => f.accountKey === "LIFE_BENEFIT_RATIO_PROOF");
      const opFail = samePeriodFails.find((f) => f.accountKey === "LIFE_OP_INCOME_BRIDGE_PROOF");
      const aumRfFail = samePeriodFails.find((f) => f.accountKey === "LIFE_AUM_ROLLFORWARD_PROOF");
      const dacRfFail = samePeriodFails.find((f) => f.accountKey === "LIFE_DAC_ROLLFORWARD_PROOF");
      const roeFail = samePeriodFails.find((f) => f.accountKey === "LIFE_ROE_PROOF");
      const bvpsFail = samePeriodFails.find((f) => f.accountKey === "LIFE_BVPS_PROOF");

      // RT97-02 & RT97-13: Strict immediate-prior-period Rollforward -> Carryforward cascade for AUM, DAC & IFRS 17 CSM!
      if (
        (c.accountKey === "LIFE_AUM_CARRYFORWARD_PROOF" ||
          c.accountKey === "LIFE_DAC_CARRYFORWARD_PROOF" ||
          c.accountKey === "LIFE_CSM_CARRYFORWARD_PROOF") &&
        typeof c.actualValue === "number"
      ) {
        const rfKey =
          c.accountKey === "LIFE_AUM_CARRYFORWARD_PROOF"
            ? "LIFE_AUM_ROLLFORWARD_PROOF"
            : c.accountKey === "LIFE_DAC_CARRYFORWARD_PROOF"
              ? "LIFE_DAC_ROLLFORWARD_PROOF"
              : "LIFE_CSM_ROLLFORWARD_PROOF";
        const priorRf = lifeFails.filter((f) => {
          if (f.sheet !== c.sheet || f.accountKey !== rfKey || f.period === c.period) return false;
          const pSched = lifeSchedByKey.get(`${f.sheet}\0${f.period}`);
          return Boolean(pSched && isImmediatePriorPeriod(pSched, sched));
        });
        if (priorRf.some((pf) => typeof pf.expectedValue === "number" && Math.abs(c.actualValue! - pf.expectedValue) <= Math.max(1, Math.abs(pf.expectedValue) * 0.01))) return true;
      }

      // RT97-13 (1): Net Investment Income typo -> Revenue Mix -> Investment Yield
      if (c.accountKey === "LIFE_INV_YIELD_PROOF" && revFail && sched.totalRevenue !== undefined && typeof c.actualValue === "number") {
        const impNii = sched.totalRevenue - (sched.netPremiums ?? 0) - (sched.policyFees ?? 0) - (sched.otherRevenue ?? 0);
        const endA = sched.investedAssets ?? sched.endAum;
        const avgA =
          sched.begInvestedAssets !== undefined && sched.investedAssets !== undefined
            ? (sched.begInvestedAssets + sched.investedAssets) / 2
            : sched.begAum !== undefined && sched.endAum !== undefined
              ? (sched.begAum + sched.endAum) / 2
              : endA;
        if (impNii > 0 && [endA, avgA].some((a) => a && a > 0 && Math.abs((c.actualValue as number) - ((impNii * sched.annualizationFactor) / a) * 100) <= 0.35)) {
          return true;
        }
      }

      // RT97-13 (2): Policyholder Benefits typo -> Benefit Ratio -> Op Income Bridge
      if (c.accountKey === "LIFE_OP_INCOME_BRIDGE_PROOF" && benRatioFail && typeof benRatioFail.actualValue === "number" && sched.totalRevenue !== undefined && typeof c.actualValue === "number") {
        const impBenCands: number[] = [];
        if (sched.netPremiums && sched.netPremiums > 0) impBenCands.push((benRatioFail.actualValue / 100) * sched.netPremiums);
        if (sched.totalRevenue > 0) impBenCands.push((benRatioFail.actualValue / 100) * sched.totalRevenue);
        for (const impB of impBenCands) {
          const e1 = sched.totalRevenue - impB - (sched.operatingExpenses ?? 0) - (sched.dacAmortization ?? 0);
          const e2 = sched.totalRevenue - impB - (sched.operatingExpenses ?? 0);
          const e3 = sched.incomeTaxExpense !== undefined ? e1 - sched.incomeTaxExpense : e1;
          if ([e1, e2, e3].some((v) => Math.abs((c.actualValue as number) - v) <= Math.max(1, Math.abs(v) * 0.015))) return true;
        }
      }

      // RT97-13 (3): Adjusted Equity ex-AOCI typo -> ROE -> BVPS & Financial Leverage
      if (typeof c.actualValue === "number") {
        const impEqCands: number[] = [];
        if (roeFail && sched.adjOperatingIncome !== undefined && typeof roeFail.actualValue === "number" && roeFail.actualValue !== 0) {
          impEqCands.push((sched.adjOperatingIncome * sched.annualizationFactor) / (roeFail.actualValue / 100));
        }
        if (bvpsFail && sched.dilutedShares && sched.dilutedShares > 0 && typeof bvpsFail.actualValue === "number" && c.accountKey !== "LIFE_BVPS_PROOF") {
          impEqCands.push(bvpsFail.actualValue * sched.dilutedShares);
        }
        for (const impEq of impEqCands) {
          if (impEq <= 0) continue;
          if (c.accountKey === "LIFE_BVPS_PROOF" && roeFail && sched.dilutedShares && sched.dilutedShares > 0) {
            if (Math.abs(c.actualValue - impEq / sched.dilutedShares) <= Math.max(0.1, Math.abs(c.actualValue) * 0.01)) return true;
          }
          if (c.accountKey === "LIFE_FIN_LEVERAGE_PROOF" && sched.totalDebt !== undefined && sched.totalDebt + impEq > 0) {
            if (Math.abs(c.actualValue - (sched.totalDebt / (sched.totalDebt + impEq)) * 100) <= 0.35) return true;
          }
        }
      }

      // Total Revenue typo -> Benefit Ratio (when / Total Revenue), Expense Ratio & Op Income Bridge (RT97-13 (4)!)
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.accountKey === "LIFE_BENEFIT_RATIO_PROOF" && sched.policyholderBenefits !== undefined) {
          if (Math.abs(c.actualValue - (sched.policyholderBenefits / revFail.expectedValue) * 100) <= 0.35) return true;
        }
        if (c.accountKey === "LIFE_EXPENSE_RATIO_PROOF" && (sched.operatingExpenses !== undefined || sched.dacAmortization !== undefined)) {
          const totE = (sched.operatingExpenses ?? 0) + (sched.dacAmortization ?? 0);
          if ([totE / revFail.expectedValue, (sched.operatingExpenses ?? 0) / revFail.expectedValue].some((r) => Math.abs((c.actualValue as number) - r * 100) <= 0.35)) return true;
        }
        if (c.accountKey === "LIFE_OP_INCOME_BRIDGE_PROOF" && sched.policyholderBenefits !== undefined) {
          const expOp1 = revFail.expectedValue - sched.policyholderBenefits - (sched.operatingExpenses ?? 0) - (sched.dacAmortization ?? 0);
          const expOp2 = revFail.expectedValue - sched.policyholderBenefits - (sched.operatingExpenses ?? 0);
          const expOp3 = sched.incomeTaxExpense !== undefined ? expOp1 - sched.incomeTaxExpense : expOp1;
          if ([expOp1, expOp2, expOp3].some((v) => Math.abs((c.actualValue as number) - v) <= Math.max(1, Math.abs(v) * 0.015))) return true;
        }
      }
      // Net Investment Yield typo -> Net Investment Spread
      if (c.accountKey === "LIFE_NET_SPREAD_PROOF" && yieldFail && typeof yieldFail.expectedValue === "number" && sched.costOfFundsPct !== undefined && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (yieldFail.expectedValue - sched.costOfFundsPct)) <= 0.25) return true;
      }
      // Operating Income typo -> ROE & FCF Conversion
      if (opFail && typeof opFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.accountKey === "LIFE_ROE_PROOF" && sched.adjEquityExAoci && sched.adjEquityExAoci > 0) {
          if (Math.abs(c.actualValue - ((opFail.expectedValue * sched.annualizationFactor) / sched.adjEquityExAoci) * 100) <= 0.35) return true;
        }
        if (c.accountKey === "LIFE_FCF_CONVERSION_PROOF" && sched.holdcoFcf !== undefined && opFail.expectedValue > 0) {
          if (Math.abs(c.actualValue - (sched.holdcoFcf / opFail.expectedValue) * 100) <= 0.5) return true;
        }
      }
      // AUM Rollforward typo -> Net Yield & Surrender Rate
      if (aumRfFail && typeof aumRfFail.expectedValue === "number" && aumRfFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.accountKey === "LIFE_INV_YIELD_PROOF" && sched.netInvestmentIncome !== undefined) {
          const avgA = sched.begAum !== undefined ? (sched.begAum + aumRfFail.expectedValue) / 2 : aumRfFail.expectedValue;
          if ([aumRfFail.expectedValue, avgA].some((a) => Math.abs((c.actualValue as number) - ((sched.netInvestmentIncome! * sched.annualizationFactor) / a) * 100) <= 0.35)) return true;
        }
        if (c.accountKey === "LIFE_SURRENDER_RATE_PROOF" && sched.surrendersWithdrawals !== undefined) {
          const avgA = sched.begAum !== undefined ? (sched.begAum + aumRfFail.expectedValue) / 2 : aumRfFail.expectedValue;
          if (Math.abs(c.actualValue - ((sched.surrendersWithdrawals * sched.annualizationFactor) / avgA) * 100) <= 0.35) return true;
        }
      }
      // DAC Amortization typo -> Expense Ratio & Op Income Bridge
      if (dacRfFail && sched.begDac !== undefined && sched.endDac !== undefined && typeof c.actualValue === "number") {
        const impAmort = sched.begDac + (sched.dacDeferrals ?? 0) - sched.endDac;
        if (impAmort >= 0) {
          if (c.accountKey === "LIFE_EXPENSE_RATIO_PROOF" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (((sched.operatingExpenses ?? 0) + impAmort) / sched.totalRevenue) * 100) <= 0.35) return true;
          }
          if (c.accountKey === "LIFE_OP_INCOME_BRIDGE_PROOF" && sched.totalRevenue !== undefined && sched.policyholderBenefits !== undefined) {
            const expOp = sched.totalRevenue - sched.policyholderBenefits - (sched.operatingExpenses ?? 0) - impAmort - (sched.incomeTaxExpense ?? 0);
            if (Math.abs(c.actualValue - expOp) <= Math.max(1, Math.abs(expOp) * 0.015)) return true;
          }
        }
      }
      return false;
    };
    const distinctLifeFails = lifeFails.filter((c) => !isCascadingLifeDerived(c));
    const lifeScore = Math.max(0, Math.round(100 - distinctLifeFails.length * 25 - lifeAnnuityAudit.warningCount * 8));
    const lifeTags: string[] = [];
    if (lifeAnnuityAudit.metrics.latestEndAum !== undefined) lifeTags.push(`AUM ${formatLifeAnnuityMoney(lifeAnnuityAudit.metrics.latestEndAum, lifeAnnuityAudit.metrics.currency)}`);
    if (lifeAnnuityAudit.metrics.latestNetInvestmentSpreadPct !== undefined) lifeTags.push(`Spread ${Math.round(lifeAnnuityAudit.metrics.latestNetInvestmentSpreadPct * 100)}bps`);
    if (lifeAnnuityAudit.metrics.latestAdjOperatingRoePct !== undefined) lifeTags.push(`ROE ${lifeAnnuityAudit.metrics.latestAdjOperatingRoePct.toFixed(1)}%`);
    // RT97-18: Surface BOTH NAIC RBC and Solvency II tags for dual-regulated US/EU insurers!
    if (lifeAnnuityAudit.metrics.latestNaicRbcRatioPct !== undefined) lifeTags.push(`RBC ${lifeAnnuityAudit.metrics.latestNaicRbcRatioPct.toFixed(0)}%`);
    if (lifeAnnuityAudit.metrics.latestSolvencyIiRatioPct !== undefined) lifeTags.push(`Solv II ${lifeAnnuityAudit.metrics.latestSolvencyIiRatioPct.toFixed(0)}%`);
    pillars.push({
      id: "LIFE_ANNUITY_REINSURANCE",
      name: "Life, Annuities & Reinsurance",
      status: lifeAnnuityAudit.overallStatus,
      score: lifeScore,
      weight: 1,
      passCount: lifeAnnuityAudit.passCount,
      warningCount: lifeAnnuityAudit.warningCount,
      failCount: lifeAnnuityAudit.failCount,
      headline: `${lifeAnnuityAudit.metrics.subsectorLabel} (${lifeAnnuityAudit.metrics.periodCount} periods${lifeTags.length > 0 ? ` · ${lifeTags.join(" · ")}` : ""}): ${lifeAnnuityAudit.passCount} Pass · ${lifeAnnuityAudit.warningCount} Warn · ${lifeAnnuityAudit.failCount} Fail`,
    });
    for (const c of lifeAnnuityAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingLifeDerived(c);
        pushFlag("LIFE_ANNUITY_REINSURANCE", "Life, Annuities & Reinsurance", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("LIFE_ANNUITY_REINSURANCE", "Life, Annuities & Reinsurance", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "LIFE_ANNUITY_REINSURANCE",
      name: "Life, Annuities & Reinsurance",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Life Insurance, Annuity, Retirement or Life Reinsurance (Net Investment Spread, SRE, DAC/AUM/CSM Rollforward, NAIC RBC or Solvency II) schedule detected.",
    });
  }

  // ── Pillar 79: Institutional Timberland, Forestry, Lumber & Wood Products REITs Audit (Weight 1 — 14×2% + 72×1% = 100% EXACT!) ──
  const timberForestryAudit = runTimberForestryLumberAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (timberForestryAudit.overallStatus !== "INCOMPLETE") {
    for (const w of timberForestryAudit.warnings) addWarning(w);
    const timberFails = timberForestryAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingTimberDerived = (c: (typeof timberForestryAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = timberFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = timberForestryAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;

      const revFail = samePerFails.find((o) => o.kind === "TIMBER_REV_MIX_PROOF");
      const gpFail = samePerFails.find((o) => o.kind === "TIMBER_GROSS_PROFIT_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "TIMBER_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const acresFail = samePerFails.find((o) => o.kind === "TIMBER_ACRES_ROLLFORWARD_PROOF");
      const fadFail = samePerFails.find((o) => o.kind === "TIMBER_FAD_BRIDGE_PROOF");
      const ndFail = samePerFails.find((o) => o.kind === "TIMBER_NET_DEBT_PROOF");
      const sawFail = samePerFails.find((o) => o.kind === "TIMBER_SAWLOG_MIX_PROOF" && o.unit === "TONS");

      const tightRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 1e-4, 1e-3);

      // Multi-period Carryforward cascades from immediate prior period Rollforward break (RT98-12: tight tolerance!)
      if (c.kind === "TIMBER_ACRES_CARRYFORWARD_PROOF") {
        const sheetScheds = timberForestryAudit.schedule.filter((s) => s.sheetName === c.sheetName && s.annualizationFactor === sched.annualizationFactor);
        const idx = sheetScheds.findIndex((s) => s.period === c.period);
        if (idx > 0) {
          const prevPer = sheetScheds[idx - 1]!.period;
          const prevRf = timberFails.find((o) => o.sheetName === c.sheetName && o.period === prevPer && o.kind === "TIMBER_ACRES_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "TIMBER_STANDING_CARRYFORWARD_PROOF") {
        const sheetScheds = timberForestryAudit.schedule.filter((s) => s.sheetName === c.sheetName && s.annualizationFactor === sched.annualizationFactor);
        const idx = sheetScheds.findIndex((s) => s.period === c.period);
        if (idx > 0) {
          const prevPer = sheetScheds[idx - 1]!.period;
          const prevRf = timberFails.find((o) => o.sheetName === c.sheetName && o.period === prevPer && o.kind === "TIMBER_STANDING_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // RT98-12: Segment Revenue typos (TIMBERLANDS_REV -> TIMBER_HARVEST_REV_PROOF, WOOD_PRODUCTS_REV -> TIMBER_WOOD_SHIP_REV_PROOF) cascade with TIMBER_REV_MIX_PROOF!
      if (revFail && typeof revFail.expectedValue === "number" && typeof revFail.actualValue === "number" && typeof c.actualValue === "number" && typeof c.expectedValue === "number") {
        const revVar = revFail.actualValue - revFail.expectedValue; // Total - sum(segments)
        if (c.kind === "TIMBER_HARVEST_REV_PROOF" && sched.timberlandsRevenue !== undefined) {
          const impTimberRev = sched.timberlandsRevenue + revVar;
          if (Math.abs(c.expectedValue - impTimberRev) <= tightRel(impTimberRev)) return true;
        }
        if (c.kind === "TIMBER_WOOD_SHIP_REV_PROOF" && sched.woodProductsRevenue !== undefined) {
          const impWoodRev = sched.woodProductsRevenue + revVar;
          if (Math.abs(c.expectedValue - impWoodRev) <= tightRel(impWoodRev)) return true;
        }
      }

      // Total Revenue typo -> Gross Profit, Gross Margin %, Fiber Cost %, Adj EBITDA Margin %
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIMBER_GROSS_PROFIT_PROOF" && c.unit === "MONEY" && sched.costOfProductsSold !== undefined) {
          const e1 = revFail.expectedValue - Math.abs(sched.costOfProductsSold);
          const e2 = sched.timberDepletion !== undefined ? e1 - Math.abs(sched.timberDepletion) : e1;
          if ([e1, e2].some((v) => Math.abs((c.actualValue as number) - v) <= tightRel(v))) return true;
        }
        if (c.kind === "TIMBER_GROSS_PROFIT_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "TIMBER_FIBER_COST_PCT_PROOF" && sched.logFiberCost !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.logFiberCost) / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "TIMBER_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= 0.25) return true;
        }
      }
      // Gross Profit typo -> Gross Margin %
      if (c.kind === "TIMBER_GROSS_PROFIT_PROOF" && c.unit === "PCT" && gpFail && typeof gpFail.expectedValue === "number" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= 0.25) return true;
      }
      // Adj EBITDA typo -> Adj EBITDA Margin % & Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIMBER_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= 0.25) return true;
        }
        if (c.kind === "TIMBER_LEVERAGE_PROOF" && sched.netDebt !== undefined) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.08) return true;
        }
      }
      // Ending Acres typo -> Harvest Yield & NAV/Acre
      if (acresFail && typeof acresFail.expectedValue === "number" && acresFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIMBER_HARVEST_YIELD_PROOF" && sched.totalHarvestVolume !== undefined) {
          const avgA = sched.begAcres !== undefined ? (sched.begAcres + acresFail.expectedValue) / 2 : acresFail.expectedValue;
          if ([acresFail.expectedValue, avgA].some((a) => Math.abs((c.actualValue as number) - (sched.totalHarvestVolume! * sched.annualizationFactor) / a) <= 0.08)) return true;
        }
        if (c.kind === "TIMBER_NAV_PER_ACRE_PROOF" && sched.timberlandAssetValue !== undefined) {
          const impNav = sched.timberlandAssetValue / acresFail.expectedValue;
          if (Math.abs(c.actualValue - impNav) <= Math.max(2, Math.abs(impNav) * 1e-3)) return true;
        }
      }
      // Total Harvest OR Sawlog typo -> Sawlog Mix %, Harvest Revenue & Harvest Yield (RT98-12!)
      if (sawFail && typeof sawFail.expectedValue === "number" && sawFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIMBER_SAWLOG_MIX_PROOF" && c.unit === "PCT") {
          if (sched.sawlogVolume !== undefined && Math.abs(c.actualValue - (sched.sawlogVolume / sawFail.expectedValue) * 100) <= 0.25) return true;
          if (sched.totalHarvestVolume && sched.totalHarvestVolume > 0 && (sched.pulpwoodVolume !== undefined || sched.chipNSawVolume !== undefined)) {
            const impSaw = sched.totalHarvestVolume - (sched.pulpwoodVolume ?? 0) - (sched.chipNSawVolume ?? 0);
            if (impSaw >= 0 && Math.abs(c.actualValue - (impSaw / sched.totalHarvestVolume) * 100) <= 0.25) return true;
          }
        }
        if (c.kind === "TIMBER_HARVEST_REV_PROOF" && sched.stumpageRealization !== undefined) {
          const expR = sawFail.expectedValue * sched.stumpageRealization;
          if (Math.abs(c.actualValue - expR) <= tightRel(expR)) return true;
        }
        if (c.kind === "TIMBER_HARVEST_YIELD_PROOF" && sched.endAcres && sched.endAcres > 0) {
          const avgA = sched.begAcres !== undefined ? (sched.begAcres + sched.endAcres) / 2 : sched.endAcres;
          if ([sched.endAcres, avgA].some((a) => Math.abs((c.actualValue as number) - (sawFail.expectedValue! * sched.annualizationFactor) / a) <= 0.08)) return true;
        }
      }
      // FAD typo -> FAD Payout & FAD per Share
      if (fadFail && typeof fadFail.expectedValue === "number" && fadFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIMBER_FAD_PAYOUT_PROOF" && c.unit === "PCT" && sched.cashDividends !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.cashDividends) / fadFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "TIMBER_FAD_PAYOUT_PROOF" && c.unit === "PER_UNIT" && sched.dilutedShares && sched.dilutedShares > 0) {
          const impFps = fadFail.expectedValue / sched.dilutedShares;
          if (Math.abs(c.actualValue - impFps) <= Math.max(0.02, Math.abs(impFps) * 1e-3)) return true;
        }
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "TIMBER_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.08) return true;
      }
      return false;
    };
    const distinctTimberFails = timberFails.filter((c) => !isCascadingTimberDerived(c));
    const timberScore = Math.max(0, Math.round(100 - distinctTimberFails.length * 25 - timberForestryAudit.warningCount * 8));
    const timberTags: string[] = [];
    if (timberForestryAudit.metrics.latestTotalRevenue !== undefined) timberTags.push(`Rev ${formatTimberMoney(timberForestryAudit.metrics.latestTotalRevenue, timberForestryAudit.metrics.currency)}`);
    if (timberForestryAudit.metrics.latestEndAcres !== undefined) timberTags.push(formatTimberAcres(timberForestryAudit.metrics.latestEndAcres));
    if (timberForestryAudit.metrics.latestAdjEbitdaMarginPct !== undefined) timberTags.push(`EBITDA ${timberForestryAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    if (timberForestryAudit.metrics.latestFad !== undefined) timberTags.push(`FAD ${formatTimberMoney(timberForestryAudit.metrics.latestFad, timberForestryAudit.metrics.currency)}`);
    if (timberForestryAudit.metrics.latestNetDebtToEbitda !== undefined) timberTags.push(`${timberForestryAudit.metrics.latestNetDebtToEbitda.toFixed(2)}× Lev`);
    pillars.push({
      id: "TIMBER_FORESTRY_REITS",
      name: "Timberland, Forestry & Lumber",
      status: timberForestryAudit.overallStatus,
      score: timberScore,
      weight: 1,
      passCount: timberForestryAudit.passCount,
      warningCount: timberForestryAudit.warningCount,
      failCount: timberForestryAudit.failCount,
      headline: `${timberForestryAudit.metrics.subsectorLabel} (${timberForestryAudit.metrics.periodCount} periods${timberTags.length > 0 ? ` · ${timberTags.join(" · ")}` : ""}): ${timberForestryAudit.passCount} Pass · ${timberForestryAudit.warningCount} Warn · ${timberForestryAudit.failCount} Fail`,
    });
    for (const c of timberForestryAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingTimberDerived(c);
        pushFlag("TIMBER_FORESTRY_REITS", "Timberland, Forestry & Lumber", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("TIMBER_FORESTRY_REITS", "Timberland, Forestry & Lumber", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "TIMBER_FORESTRY_REITS",
      name: "Timberland, Forestry & Lumber",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Timberland REIT, Forestry, Sawlog/Pulpwood Harvest, Lumber/OSB Mill or Funds Available for Distribution (FAD) schedule detected.",
    });
  }

  // ── Pillar 80: Institutional Oilfield Services, Offshore Drilling & Energy Equipment Audit (Weight 1 — 13×2% + 74×1% = 100% EXACT!) ──
  const ofsDrillingAudit = runOilfieldServicesDrillingAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (ofsDrillingAudit.overallStatus !== "INCOMPLETE") {
    for (const w of ofsDrillingAudit.warnings) addWarning(w);
    const ofsFails = ofsDrillingAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingOfsDerived = (c: (typeof ofsDrillingAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = ofsFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = ofsDrillingAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 1e-4, 1e-3);

      const revFail = samePerFails.find((o) => o.kind === "OFS_REV_MIX_PROOF");
      const geoFail = samePerFails.find((o) => o.kind === "OFS_GEO_MIX_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "OFS_GROSS_PROFIT_PROOF" && o.unit === "MONEY");
      const opMarginFail = samePerFails.find((o) => o.kind === "OFS_OP_MARGIN_PROOF");
      const ebitdaFail = samePerFails.find((o) => o.kind === "OFS_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const blFail = samePerFails.find((o) => o.kind === "OFS_BACKLOG_ROLLFORWARD_PROOF");
      const fcfFail = samePerFails.find((o) => o.kind === "OFS_FCF_BRIDGE_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "OFS_NET_DEBT_PROOF");
      const rigRevFail = samePerFails.find((o) => o.kind === "OFS_RIG_REV_PROOF");

      // RT99-11: Consecutive Carryforward cascades match strict seriesKey + seqStep - 1 (never colliding with YTD!)
      if (c.kind === "OFS_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = ofsDrillingAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = ofsFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "OFS_BACKLOG_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "OFS_FLEET_CARRYFORWARD_PROOF") {
        const prevSched = ofsDrillingAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = ofsFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "OFS_FLEET_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // Segment Revenue typo -> Contract Drilling Revenue / Frac Revenue / Offshore Revenue Efficiency % (RT99-03)
      if (revFail && typeof revFail.expectedValue === "number" && typeof revFail.actualValue === "number") {
        const revVar = revFail.actualValue - revFail.expectedValue;
        const drillBase = sched.contractDrillingRevenue ?? sched.drillingWellRevenue;
        if (c.kind === "OFS_RIG_REV_PROOF" && drillBase !== undefined && typeof c.expectedValue === "number") {
          const imp = drillBase + revVar;
          if (Math.abs(c.expectedValue - imp) <= tightRel(imp)) return true;
        }
        if (c.kind === "OFS_FRAC_REV_PROOF" && sched.completionProdRevenue !== undefined && typeof c.expectedValue === "number") {
          const imp = sched.completionProdRevenue + revVar;
          if (Math.abs(c.expectedValue - imp) <= tightRel(imp)) return true;
        }
        if (
          c.kind === "OFS_RIG_UTIL_PROOF" &&
          c.title.includes("Revenue Efficiency") &&
          drillBase !== undefined &&
          sched.maxContractedRevenue &&
          sched.maxContractedRevenue > 0 &&
          typeof c.actualValue === "number"
        ) {
          const imp = drillBase + revVar;
          if (Math.abs(c.actualValue - (imp / sched.maxContractedRevenue) * 100) <= 0.25) return true;
        }
      }
      // Total Revenue typo -> Geo Mix, Gross Profit, Margins, CapEx Intensity, Fallback Backlog/B2B/Coverage/RigRev/FracRev/RevEff (RT99-03)
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "OFS_GEO_MIX_PROOF" && c.unit === "MONEY" && typeof c.expectedValue === "number") {
          if (Math.abs(revFail.expectedValue - c.expectedValue) <= tightRel(revFail.expectedValue)) return true;
        }
        if (c.kind === "OFS_GEO_MIX_PROOF" && c.unit === "PCT" && sched.internationalRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.internationalRevenue / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_GROSS_PROFIT_PROOF" && c.unit === "MONEY" && sched.costOfServices !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.costOfServices);
          if (Math.abs(c.actualValue - expGp) <= tightRel(expGp)) return true;
        }
        if (c.kind === "OFS_GROSS_PROFIT_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_OP_MARGIN_PROOF" && sched.operatingIncome !== undefined) {
          if (Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_FCF_BRIDGE_PROOF" && c.unit === "PCT" && c.title.includes("CapEx") && sched.capex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.capex) / revFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (
          c.kind === "OFS_BACKLOG_ROLLFORWARD_PROOF" &&
          sched.backlogRevRecognized === undefined &&
          sched.subseaEquipmentRevenue === undefined &&
          sched.begBacklog !== undefined &&
          sched.inboundOrders !== undefined
        ) {
          const expBl = sched.begBacklog + sched.inboundOrders - Math.abs(revFail.expectedValue) + (sched.backlogFxAdj ?? 0);
          if (Math.abs(c.actualValue - expBl) <= tightRel(expBl)) return true;
        }
        if (c.kind === "OFS_BOOK_TO_BILL_PROOF" && c.title.includes("Book-to-Bill") && sched.backlogRevRecognized === undefined && sched.inboundOrders !== undefined) {
          if (Math.abs(c.actualValue - sched.inboundOrders / revFail.expectedValue) <= 0.08) return true;
        }
        if (c.kind === "OFS_BOOK_TO_BILL_PROOF" && c.title.includes("Coverage") && sched.backlogRevRecognized === undefined && sched.endBacklog !== undefined) {
          if (Math.abs(c.actualValue - sched.endBacklog / (revFail.expectedValue * sched.annualizationFactor)) <= 0.08) return true;
        }
        if (c.kind === "OFS_RIG_REV_PROOF" && sched.contractDrillingRevenue === undefined && sched.drillingWellRevenue === undefined && typeof c.expectedValue === "number") {
          if (Math.abs(c.expectedValue - revFail.expectedValue) <= tightRel(revFail.expectedValue)) return true;
        }
        if (c.kind === "OFS_FRAC_REV_PROOF" && sched.completionProdRevenue === undefined && typeof c.expectedValue === "number") {
          if (Math.abs(c.expectedValue - revFail.expectedValue) <= tightRel(revFail.expectedValue)) return true;
        }
        if (
          c.kind === "OFS_RIG_UTIL_PROOF" &&
          c.title.includes("Revenue Efficiency") &&
          sched.contractDrillingRevenue === undefined &&
          sched.drillingWellRevenue === undefined &&
          sched.maxContractedRevenue &&
          sched.maxContractedRevenue > 0
        ) {
          if (Math.abs(c.actualValue - (revFail.expectedValue / sched.maxContractedRevenue) * 100) <= 0.25) return true;
        }
      }
      // RT99-03: ACTIVE_RIG_DAYS typo -> OFS_RIG_REV_PROOF (primary) dedups OFS_RIG_UTIL_PROOF Utilization %
      if (
        c.kind === "OFS_RIG_UTIL_PROOF" &&
        c.title.includes("Utilization") &&
        rigRevFail &&
        sched.avgDayrate &&
        sched.avgDayrate > 0 &&
        sched.availableRigDays &&
        sched.availableRigDays > 0 &&
        typeof rigRevFail.actualValue === "number" &&
        typeof c.actualValue === "number"
      ) {
        const impActiveDays = rigRevFail.actualValue / sched.avgDayrate;
        if (Math.abs(c.actualValue - (impActiveDays / sched.availableRigDays) * 100) <= 0.25) return true;
      }
      // Geo Mix International typo -> International Mix %
      if (c.kind === "OFS_GEO_MIX_PROOF" && c.unit === "PCT" && geoFail && sched.totalRevenue && sched.totalRevenue > 0 && sched.northAmericaRevenue !== undefined && typeof c.actualValue === "number") {
        const impIntl = sched.totalRevenue - sched.northAmericaRevenue;
        if (impIntl >= 0 && Math.abs(c.actualValue - (impIntl / sched.totalRevenue) * 100) <= 0.25) return true;
      }
      // Gross Profit typo -> Gross Margin %
      if (c.kind === "OFS_GROSS_PROFIT_PROOF" && c.unit === "PCT" && gpFail && typeof gpFail.expectedValue === "number" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= 0.25) return true;
      }
      // RT99-03: OP_INCOME typo -> Adjusted EBITDA Bridge (primary) dedups Operating (EBIT) Margin %
      if (
        c.kind === "OFS_OP_MARGIN_PROOF" &&
        ebitdaFail &&
        sched.adjEbitda !== undefined &&
        sched.totalRevenue &&
        sched.totalRevenue > 0 &&
        typeof c.actualValue === "number"
      ) {
        const impOpInc = sched.adjEbitda - Math.abs(sched.depreciationAmort ?? 0) - (sched.ebitdaAdjustments ?? 0);
        if (Math.abs(c.actualValue - (impOpInc / sched.totalRevenue) * 100) <= 0.25) return true;
      }
      // Adj EBITDA typo -> Adj EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebitdaFail && !opMarginFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "OFS_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_FCF_BRIDGE_PROOF" && c.unit === "PCT" && c.title.includes("FCF") && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= 0.25) return true;
        }
        if (c.kind === "OFS_LEVERAGE_PROOF" && sched.netDebt !== undefined) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.08) return true;
        }
      }
      // RT99-03: Backlog Rollforward typo (End Backlog / Inbound Orders / Backlog Rev Rec) -> Backlog Coverage & Book-to-Bill Ratio
      if (c.kind === "OFS_BOOK_TO_BILL_PROOF" && blFail && typeof c.actualValue === "number") {
        if (c.title.includes("Coverage") && typeof blFail.expectedValue === "number") {
          const covDen = sched.backlogRevRecognized ?? sched.subseaEquipmentRevenue ?? sched.totalRevenue;
          if (covDen && covDen > 0 && Math.abs(c.actualValue - blFail.expectedValue / (covDen * sched.annualizationFactor)) <= 0.08) return true;
          if (sched.totalRevenue && sched.totalRevenue > 0 && Math.abs(c.actualValue - blFail.expectedValue / (sched.totalRevenue * sched.annualizationFactor)) <= 0.08) return true;
        }
        if (c.title.includes("Book-to-Bill") && sched.begBacklog !== undefined && sched.endBacklog !== undefined) {
          const revDen = sched.backlogRevRecognized ?? sched.totalRevenue;
          if (revDen && revDen > 0) {
            const impInbound = sched.endBacklog - sched.begBacklog + Math.abs(revDen) - (sched.backlogFxAdj ?? 0);
            if (Math.abs(c.actualValue - impInbound / Math.abs(revDen)) <= 0.08) return true;
          }
          if (sched.inboundOrders !== undefined && sched.backlogRevRecognized !== undefined) {
            const impRevRec = sched.begBacklog + sched.inboundOrders + (sched.backlogFxAdj ?? 0) - sched.endBacklog;
            if (impRevRec > 0 && Math.abs(c.actualValue - sched.inboundOrders / impRevRec) <= 0.08) return true;
          }
        }
      }
      // RT99-03: FCF / CapEx typo -> FCF Conversion % & CapEx Intensity %
      if (c.kind === "OFS_FCF_BRIDGE_PROOF" && c.unit === "PCT" && fcfFail && typeof c.actualValue === "number") {
        if (c.title.includes("FCF") && typeof fcfFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0) {
          if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= 0.25) return true;
        }
        if (c.title.includes("CapEx") && sched.operatingCashFlow !== undefined && sched.freeCashFlow !== undefined && sched.totalRevenue && sched.totalRevenue > 0) {
          const impCapex = sched.operatingCashFlow - sched.freeCashFlow;
          if (impCapex >= 0 && Math.abs(c.actualValue - (impCapex / sched.totalRevenue) * 100) <= 0.25) return true;
        }
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "OFS_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.08) return true;
      }
      return false;
    };
    const distinctOfsFails = ofsFails.filter((c) => !isCascadingOfsDerived(c));
    const ofsScore = Math.max(0, Math.round(100 - distinctOfsFails.length * 25 - ofsDrillingAudit.warningCount * 8));
    const ofsTags: string[] = [];
    if (ofsDrillingAudit.metrics.latestTotalRevenue !== undefined) ofsTags.push(`Rev ${formatOfsMoney(ofsDrillingAudit.metrics.latestTotalRevenue, ofsDrillingAudit.metrics.currency)}`);
    if (ofsDrillingAudit.metrics.latestAvgDayrate !== undefined) {
      const dr = ofsDrillingAudit.metrics.latestAvgDayrate;
      const sym = formatOfsCurrencySymbol(ofsDrillingAudit.metrics.currency);
      ofsTags.push(dr >= 1000 ? `Dayrate ${sym}${Math.round(dr / 1000)}k/d` : `Dayrate ${sym}${Math.round(dr)}/d`);
    }
    if (ofsDrillingAudit.metrics.latestRigUtilizationPct !== undefined) ofsTags.push(`Util ${ofsDrillingAudit.metrics.latestRigUtilizationPct.toFixed(1)}%`);
    if (ofsDrillingAudit.metrics.latestEndBacklog !== undefined) ofsTags.push(`Backlog ${formatOfsMoney(ofsDrillingAudit.metrics.latestEndBacklog, ofsDrillingAudit.metrics.currency)}`);
    if (ofsDrillingAudit.metrics.latestBookToBill !== undefined) ofsTags.push(`B2B ${ofsDrillingAudit.metrics.latestBookToBill.toFixed(2)}×`);
    pillars.push({
      id: "OILFIELD_SERVICES_DRILLING",
      name: "Oilfield Services & Drilling",
      status: ofsDrillingAudit.overallStatus,
      score: ofsScore,
      weight: 1,
      passCount: ofsDrillingAudit.passCount,
      warningCount: ofsDrillingAudit.warningCount,
      failCount: ofsDrillingAudit.failCount,
      headline: `${ofsDrillingAudit.metrics.subsectorLabel} (${ofsDrillingAudit.metrics.periodCount} periods${ofsTags.length > 0 ? ` · ${ofsTags.join(" · ")}` : ""}): ${ofsDrillingAudit.passCount} Pass · ${ofsDrillingAudit.warningCount} Warn · ${ofsDrillingAudit.failCount} Fail`,
    });
    for (const c of ofsDrillingAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingOfsDerived(c);
        pushFlag("OILFIELD_SERVICES_DRILLING", "Oilfield Services & Drilling", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("OILFIELD_SERVICES_DRILLING", "Oilfield Services & Drilling", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "OILFIELD_SERVICES_DRILLING",
      name: "Oilfield Services & Drilling",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Oilfield Services, Offshore Contract Drilling, Dayrate/Utilization, Subsea Backlog/Book-to-Bill or Pressure Pumping schedule detected.",
    });
  }

  // ── Pillar 81: Institutional Self-Storage, Cold-Storage & Specialty Infrastructure REITs Audit (Weight 1 — 12×2% + 76×1% = 100% EXACT!) ──
  const storageReitAudit = runSelfStorageColdStorageReitAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (storageReitAudit.overallStatus !== "INCOMPLETE") {
    for (const w of storageReitAudit.warnings) addWarning(w);
    const storFails = storageReitAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingStorDerived = (c: (typeof storageReitAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = storFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = storageReitAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 1e-4, 1e-3);

      const revFail = samePerFails.find((o) => o.kind === "STOR_REV_MIX_PROOF");
      const ssNoiFail = samePerFails.find((o) => o.kind === "STOR_SS_NOI_PROOF" && o.unit === "MONEY");
      const totNoiFail = samePerFails.find((o) => o.kind === "STOR_TOTAL_NOI_PROOF" && o.unit === "MONEY");
      const coreFfoFail = samePerFails.find((o) => o.kind === "STOR_CORE_FFO_PROOF" && o.unit === "MONEY");
      const coreFfoPsFail = samePerFails.find((o) => o.kind === "STOR_CORE_FFO_PROOF" && o.unit === "PER_UNIT");
      const affoFail = samePerFails.find((o) => o.kind === "STOR_AFFO_PROOF" && o.unit === "MONEY");
      const gavFail = samePerFails.find((o) => o.kind === "STOR_IMPLIED_NAV_PROOF" && o.title.includes("GAV"));
      const navFail = samePerFails.find((o) => o.kind === "STOR_IMPLIED_NAV_PROOF" && o.title.includes("NAV) Bridge"));
      const ndFail = samePerFails.find((o) => o.kind === "STOR_NET_DEBT_PROOF");
      const levFail = samePerFails.find((o) => o.kind === "STOR_LEVERAGE_PROOF" && o.title.includes("EBITDAre"));
      const revPafUnitFail = samePerFails.find((o) => o.kind === "STOR_REVPAF_PROOF" && o.unit === "PER_UNIT");
      const revPafMoneyFail = samePerFails.find((o) => o.kind === "STOR_REVPAF_PROOF" && o.unit === "MONEY");
      const occFail = samePerFails.find((o) => o.kind === "STOR_OCC_PROOF" && o.title.includes("Physical Square-Foot"));
      const coldRevFail = samePerFails.find((o) => o.kind === "STOR_COLD_PALLET_PROOF" && o.unit === "MONEY");

      // Consecutive Carryforward cascades match strict seriesKey + seqStep - 1
      if (c.kind === "STOR_FACILITY_CARRYFORWARD_PROOF") {
        const prevSched = storageReitAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = storFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "STOR_FACILITY_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "STOR_NRSF_CARRYFORWARD_PROOF") {
        const prevSched = storageReitAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = storFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "STOR_NRSF_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // Total Revenue typo -> Total NOI, Total NOI Margin %
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "STOR_TOTAL_NOI_PROOF" && c.unit === "MONEY" && sched.propertyOpEx !== undefined) {
          const expNoi = revFail.expectedValue - Math.abs(sched.propertyOpEx);
          if (Math.abs(c.actualValue - expNoi) <= tightRel(expNoi)) return true;
        }
        if (c.kind === "STOR_TOTAL_NOI_PROOF" && c.unit === "PCT" && sched.totalNoi !== undefined) {
          if (Math.abs(c.actualValue - (sched.totalNoi / revFail.expectedValue) * 100) <= 0.25) return true;
        }
      }
      // RevPAF unit typo -> Rental Revenue = NRSF * RevPAF
      if (c.kind === "STOR_REVPAF_PROOF" && c.unit === "MONEY" && revPafUnitFail && typeof revPafUnitFail.expectedValue === "number" && sched.netRentableSqFt && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        const expRent = (sched.netRentableSqFt * revPafUnitFail.expectedValue) / sched.annualizationFactor;
        if (Math.abs(c.actualValue - expRent) <= tightRel(expRent)) return true;
      }
      // RT100-07: NRSF typo -> revPafMoneyFail (primary) dedups Physical Occupancy %
      if (
        c.kind === "STOR_OCC_PROOF" &&
        c.title.includes("Physical Square-Foot") &&
        revPafMoneyFail &&
        typeof revPafMoneyFail.actualValue === "number" &&
        sched.revPaf &&
        sched.revPaf > 0 &&
        sched.occupiedSqFt !== undefined &&
        sched.annualizationFactor > 0 &&
        typeof c.actualValue === "number"
      ) {
        const impNrsf = (revPafMoneyFail.actualValue * sched.annualizationFactor) / sched.revPaf;
        if (impNrsf > 0 && Math.abs(c.actualValue - (sched.occupiedSqFt / impNrsf) * 100) <= 0.25) return true;
      }
      // RT100-07: OCCUPIED_PALLETS typo -> coldRevFail (primary) dedups Pallet Occupancy %
      if (
        c.kind === "STOR_COLD_PALLET_PROOF" &&
        c.unit === "PCT" &&
        coldRevFail &&
        typeof coldRevFail.actualValue === "number" &&
        sched.revPerOccupiedPallet &&
        sched.revPerOccupiedPallet > 0 &&
        sched.totalPalletPositions &&
        sched.totalPalletPositions > 0 &&
        typeof c.actualValue === "number"
      ) {
        const impOcc1 = coldRevFail.actualValue / sched.revPerOccupiedPallet;
        const impOcc2 = sched.annualizationFactor > 0 ? (coldRevFail.actualValue * sched.annualizationFactor) / sched.revPerOccupiedPallet : impOcc1;
        if (
          Math.abs(c.actualValue - (impOcc1 / sched.totalPalletPositions) * 100) <= 0.25 ||
          Math.abs(c.actualValue - (impOcc2 / sched.totalPalletPositions) * 100) <= 0.25
        ) {
          return true;
        }
      }
      // Physical Occ typo -> Discount Spread
      if (c.kind === "STOR_OCC_PROOF" && c.title.includes("Spread") && occFail && typeof occFail.expectedValue === "number" && sched.economicOccupancyPct !== undefined && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (occFail.expectedValue - sched.economicOccupancyPct)) <= 0.25) return true;
      }
      // RT100-07: Same-Store Revenue / NOI / OpEx typo -> SS NOI Margin % & SS Expense Ratio %
      if (c.kind === "STOR_SS_NOI_PROOF" && c.unit === "PCT" && ssNoiFail && typeof ssNoiFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (sched.sameStoreRevenue && sched.sameStoreRevenue > 0) {
          if (c.title.includes("Margin") && Math.abs(c.actualValue - (ssNoiFail.expectedValue / sched.sameStoreRevenue) * 100) <= 0.25) return true;
          if (c.title.includes("Expense") && sched.sameStoreNoi !== undefined) {
            const impOpEx = sched.sameStoreRevenue - sched.sameStoreNoi;
            if (impOpEx >= 0 && Math.abs(c.actualValue - (impOpEx / sched.sameStoreRevenue) * 100) <= 0.25) return true;
          }
        }
        // SS_REV typo: implied SS_REV = SS_NOI + |SS_OPEX|
        if (sched.sameStoreNoi !== undefined && sched.sameStoreOpEx !== undefined) {
          const impSsRev = sched.sameStoreNoi + Math.abs(sched.sameStoreOpEx);
          if (impSsRev > 0) {
            if (c.title.includes("Margin") && Math.abs(c.actualValue - (sched.sameStoreNoi / impSsRev) * 100) <= 0.25) return true;
            if (c.title.includes("Expense") && Math.abs(c.actualValue - (Math.abs(sched.sameStoreOpEx) / impSsRev) * 100) <= 0.25) return true;
          }
        }
      }
      // Total NOI typo -> Total NOI Margin % & Implied GAV
      if (totNoiFail && typeof totNoiFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "STOR_TOTAL_NOI_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (totNoiFail.expectedValue / sched.totalRevenue) * 100) <= 0.25) return true;
        }
        if (c.kind === "STOR_IMPLIED_NAV_PROOF" && c.title.includes("GAV") && sched.marketCapRatePct && sched.marketCapRatePct > 0 && sched.annualizationFactor > 0) {
          const expGav = (totNoiFail.expectedValue * sched.annualizationFactor) / (sched.marketCapRatePct / 100);
          if (Math.abs(c.actualValue - expGav) <= tightRel(expGav)) return true;
        }
      }
      // RT100-07: DILUTED_SHARES typo -> Core FFO/Share (primary) dedups AFFO/Share & Implied NAV/Share!
      if (
        coreFfoPsFail &&
        !coreFfoFail &&
        sched.coreFfo !== undefined &&
        sched.coreFfoPerShare &&
        sched.coreFfoPerShare !== 0 &&
        typeof c.actualValue === "number"
      ) {
        const impShares = sched.coreFfo / sched.coreFfoPerShare;
        if (impShares > 0) {
          if (c.kind === "STOR_AFFO_PROOF" && c.unit === "PER_UNIT" && sched.affo !== undefined) {
            if (Math.abs(c.actualValue - sched.affo / impShares) <= 0.08) return true;
          }
          if (c.kind === "STOR_IMPLIED_NAV_PROOF" && c.unit === "PER_UNIT" && sched.impliedNav !== undefined) {
            if (Math.abs(c.actualValue - sched.impliedNav / impShares) <= 0.15) return true;
          }
        }
      }
      // Core FFO typo -> Core FFO/Share & AFFO Bridge
      if (coreFfoFail && typeof coreFfoFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "STOR_CORE_FFO_PROOF" && c.unit === "PER_UNIT" && sched.dilutedShares && sched.dilutedShares > 0) {
          if (Math.abs(c.actualValue - coreFfoFail.expectedValue / sched.dilutedShares) <= 0.08) return true;
        }
        if (c.kind === "STOR_AFFO_PROOF" && c.unit === "MONEY" && sched.recurringCapex !== undefined) {
          const expAffo = coreFfoFail.expectedValue - Math.abs(sched.recurringCapex) + (sched.affoAdjustments ?? 0);
          if (Math.abs(c.actualValue - expAffo) <= tightRel(expAffo)) return true;
        }
      }
      // AFFO typo -> AFFO/Share & AFFO Payout %
      if (affoFail && typeof affoFail.expectedValue === "number" && affoFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "STOR_AFFO_PROOF" && c.unit === "PER_UNIT" && sched.dilutedShares && sched.dilutedShares > 0) {
          if (Math.abs(c.actualValue - affoFail.expectedValue / sched.dilutedShares) <= 0.08) return true;
        }
        if (c.kind === "STOR_PAYOUT_PROOF" && sched.totalDividends !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalDividends) / affoFail.expectedValue) * 100) <= 0.25) return true;
        }
      }
      // RT100-02 & RT100-07: GAV typo / Total Debt typo / Cash typo -> NAV Bridge; NAV typo -> NAV/Share
      if (c.kind === "STOR_IMPLIED_NAV_PROOF" && c.title.includes("NAV) Bridge") && typeof c.actualValue === "number") {
        if (gavFail && typeof gavFail.expectedValue === "number" && sched.totalDebt !== undefined) {
          const cashOrOther =
            sched.otherAssets !== undefined
              ? sched.otherAssetsIncludesCash
                ? sched.otherAssets
                : sched.otherAssets + (sched.cashAndEquivalents ?? 0)
              : (sched.cashAndEquivalents ?? 0);
          const expNav = gavFail.expectedValue + cashOrOther - sched.totalDebt - (sched.preferredEquity ?? 0);
          if (Math.abs(c.actualValue - expNav) <= tightRel(expNav)) return true;
        }
        // Total Debt or Cash typo -> Net Debt proof (primary) dedups Implied NAV Bridge!
        if (ndFail && sched.impliedGav !== undefined && sched.netDebt !== undefined) {
          // Since Cash - Total Debt = -Net Debt, when otherAssets does NOT include cash, NAV = GAV + (otherAssets ?? 0) - Net Debt - Preferred!
          if (!sched.otherAssetsIncludesCash) {
            const expNavByNd = sched.impliedGav + (sched.otherAssets ?? 0) - sched.netDebt - (sched.preferredEquity ?? 0);
            if (Math.abs(c.actualValue - expNavByNd) <= tightRel(expNavByNd)) return true;
          }
        }
      }
      if (c.kind === "STOR_IMPLIED_NAV_PROOF" && c.unit === "PER_UNIT" && navFail && typeof navFail.expectedValue === "number" && sched.dilutedShares && sched.dilutedShares > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - navFail.expectedValue / sched.dilutedShares) <= 0.08) return true;
      }
      // Net Debt typo -> Net Debt / EBITDAre; RT100-07: ADJ_EBITDARE typo -> Net Debt / EBITDAre (primary) dedups Fixed Charge Coverage!
      if (c.kind === "STOR_LEVERAGE_PROOF" && c.title.includes("EBITDAre") && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitdare && sched.adjEbitdare > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitdare * sched.annualizationFactor)) <= 0.08) return true;
      }
      if (
        c.kind === "STOR_LEVERAGE_PROOF" &&
        c.title.includes("Fixed Charge Coverage") &&
        levFail &&
        !ndFail &&
        sched.netDebt !== undefined &&
        sched.netDebtToEbitdare &&
        sched.netDebtToEbitdare > 0 &&
        sched.fixedCharges &&
        sched.fixedCharges > 0 &&
        sched.annualizationFactor > 0 &&
        typeof c.actualValue === "number"
      ) {
        const impEb = sched.netDebt / (sched.netDebtToEbitdare * sched.annualizationFactor);
        if (Math.abs(c.actualValue - impEb / Math.abs(sched.fixedCharges)) <= 0.08) return true;
      }
      return false;
    };
    const distinctStorFails = storFails.filter((c) => !isCascadingStorDerived(c));
    const storScore = Math.max(0, Math.round(100 - distinctStorFails.length * 25 - storageReitAudit.warningCount * 8));
    const storTags: string[] = [];
    const sCcy = storageReitAudit.metrics.currency;
    const sSym = formatStorageCurrencySymbol(sCcy);
    if (storageReitAudit.metrics.latestTotalRevenue !== undefined) storTags.push(`Rev ${formatStorageMoney(storageReitAudit.metrics.latestTotalRevenue, sCcy)}`);
    if (storageReitAudit.metrics.latestPhysicalOccupancyPct !== undefined) storTags.push(`Occ ${storageReitAudit.metrics.latestPhysicalOccupancyPct.toFixed(1)}%`);
    if (storageReitAudit.metrics.latestRevPaf !== undefined) storTags.push(`RevPAF ${sSym}${storageReitAudit.metrics.latestRevPaf.toFixed(2)}/${storageReitAudit.metrics.areaUnit ?? "sf"}`);
    if (storageReitAudit.metrics.latestSameStoreNoiMarginPct !== undefined) storTags.push(`SS-NOI ${storageReitAudit.metrics.latestSameStoreNoiMarginPct.toFixed(1)}%`);
    if (storageReitAudit.metrics.latestAffoPerShare !== undefined) storTags.push(`AFFO ${sSym}${storageReitAudit.metrics.latestAffoPerShare.toFixed(2)}/sh`);
    pillars.push({
      id: "SELF_STORAGE_COLD_REITS",
      name: "Self-Storage & Cold-Storage REITs",
      status: storageReitAudit.overallStatus,
      score: storScore,
      weight: 1,
      passCount: storageReitAudit.passCount,
      warningCount: storageReitAudit.warningCount,
      failCount: storageReitAudit.failCount,
      headline: `${storageReitAudit.metrics.subsectorLabel} (${storageReitAudit.metrics.periodCount} periods${storTags.length > 0 ? ` · ${storTags.join(" · ")}` : ""}): ${storageReitAudit.passCount} Pass · ${storageReitAudit.warningCount} Warn · ${storageReitAudit.failCount} Fail`,
    });
    for (const c of storageReitAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingStorDerived(c);
        pushFlag("SELF_STORAGE_COLD_REITS", "Self-Storage & Cold-Storage REITs", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("SELF_STORAGE_COLD_REITS", "Self-Storage & Cold-Storage REITs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SELF_STORAGE_COLD_REITS",
      name: "Self-Storage & Cold-Storage REITs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Self-Storage (RevPAF/ECRI/NRSF), Cold-Storage (Pallet Positions/Throughput) or Specialty Infra REIT FFO/AFFO/NAV schedule detected.",
    });
  }

  // ── Pillar 82: Institutional Home Improvement, Building Materials Retail & Omnichannel Hardlines Audit (Weight 1 — 11×2% + 78×1% = 100% EXACT!) ──
  const homeImpAudit = runHomeImprovementHardlinesAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (homeImpAudit.overallStatus !== "INCOMPLETE") {
    for (const w of homeImpAudit.warnings) addWarning(w);
    const himpFails = homeImpAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingHimpDerived = (c: (typeof homeImpAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = himpFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = homeImpAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 1e-4, 1e-3);
      const tightCountRel = () => 0.5;
      const tightSqftRel = (v: number) => Math.max(Math.abs(v) * 0.002, 0.5);
      const pctCascTol = 0.15;

      const revFail = samePerFails.find((o) => o.kind === "HIMP_REV_MIX_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "HIMP_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebitFail = samePerFails.find((o) => o.kind === "HIMP_OPEX_EBIT_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "HIMP_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const invTurnsFail = samePerFails.find((o) => o.kind === "HIMP_INVENTORY_TURNS_PROOF" && o.unit === "RATIO");
      const dioFail = samePerFails.find((o) => o.kind === "HIMP_INVENTORY_TURNS_PROOF" && o.unit === "DAYS");
      const fcfFail = samePerFails.find((o) => o.kind === "HIMP_FCF_ROIC_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "HIMP_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 carryforward cascade (NEVER mix dollar materiality into COUNT/SQFT!)
      if (c.kind === "HIMP_STORE_CARRYFORWARD_PROOF") {
        const prevSched = homeImpAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = himpFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "HIMP_STORE_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightCountRel()) return true;
          }
        }
      }
      if (c.kind === "HIMP_SQFT_CARRYFORWARD_PROOF") {
        const prevSched = homeImpAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = himpFails.find((o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "HIMP_SQFT_ROLLFORWARD_PROOF");
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightSqftRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // Total Net Sales typo -> Pro Mix, Online Penetration, Txns*Ticket, Sales/SqFt, Sales/Store, GP, Margins
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "HIMP_REV_MIX_PROOF" && c.unit === "PCT" && sched.proSales !== undefined) {
          if (Math.abs(c.actualValue - (sched.proSales / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_ONLINE_MIX_PROOF" && sched.onlineSales !== undefined) {
          if (Math.abs(c.actualValue - (sched.onlineSales / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_COMP_DECOMP_PROOF" && c.unit === "MONEY" && typeof c.expectedValue === "number") {
          if (Math.abs(c.expectedValue - revFail.expectedValue) <= tightMoneyRel(revFail.expectedValue)) return true;
        }
        if (c.kind === "HIMP_SALES_SQFT_PROOF" && c.unit === "PER_UNIT" && sched.sellingSqFt && sched.sellingSqFt > 0 && sched.annualizationFactor > 0) {
          const avgArea =
            sched.begSellingSqFt !== undefined && sched.endSellingSqFt !== undefined
              ? (sched.begSellingSqFt + sched.endSellingSqFt) / 2
              : sched.sellingSqFt;
          const impSpsfEnd = (revFail.expectedValue * sched.annualizationFactor) / sched.sellingSqFt;
          const impSpsfAvg = avgArea > 0 ? (revFail.expectedValue * sched.annualizationFactor) / avgArea : impSpsfEnd;
          if (
            Math.abs(c.actualValue - impSpsfEnd) <= Math.max(0.5, Math.abs(impSpsfEnd) * 0.005) ||
            Math.abs(c.actualValue - impSpsfAvg) <= Math.max(0.5, Math.abs(impSpsfAvg) * 0.005)
          ) {
            return true;
          }
        }
        if (c.kind === "HIMP_SALES_SQFT_PROOF" && c.unit === "MONEY" && sched.endStores && sched.endStores > 0 && sched.annualizationFactor > 0) {
          const avgSt = sched.begStores !== undefined ? (sched.begStores + sched.endStores) / 2 : sched.endStores;
          const impStAvg = (revFail.expectedValue * sched.annualizationFactor) / avgSt;
          const impStEnd = (revFail.expectedValue * sched.annualizationFactor) / sched.endStores;
          if (
            Math.abs(c.actualValue - impStAvg) <= Math.max(Math.abs(impStAvg) * 0.005, 1.0) ||
            Math.abs(c.actualValue - impStEnd) <= Math.max(Math.abs(impStEnd) * 0.005, 1.0)
          ) {
            return true;
          }
        }
        if (c.kind === "HIMP_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "HIMP_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_OPEX_EBIT_PROOF" && c.unit === "PCT") {
          if (c.title.includes("SG&A") && sched.sgaExpense !== undefined && Math.abs(c.actualValue - (Math.abs(sched.sgaExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (c.title.includes("Operating") && sched.operatingIncome !== undefined && Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // Gross Profit typo -> Gross Margin % & EBIT Bridge
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "HIMP_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalNetSales && sched.totalNetSales > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalNetSales) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_OPEX_EBIT_PROOF" && c.unit === "MONEY" && sched.sgaExpense !== undefined) {
          const e1 = gpFail.expectedValue - Math.abs(sched.sgaExpense) - Math.abs(sched.depreciationAmort ?? 0);
          const e2 = gpFail.expectedValue - Math.abs(sched.sgaExpense);
          if (Math.abs(c.actualValue - e1) <= tightMoneyRel(e1) || Math.abs(c.actualValue - e2) <= tightMoneyRel(e2)) return true;
        }
      }
      // EBIT typo -> Operating Margin % & EBITDA Bridge
      if (ebitFail && typeof ebitFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "HIMP_OPEX_EBIT_PROOF" && c.unit === "PCT" && c.title.includes("Operating") && sched.totalNetSales && sched.totalNetSales > 0) {
          if (Math.abs(c.actualValue - (ebitFail.expectedValue / sched.totalNetSales) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY") {
          const expEb = ebitFail.expectedValue + Math.abs(sched.depreciationAmort ?? 0) + (sched.ebitdaAdjustments ?? 0);
          if (Math.abs(c.actualValue - expEb) <= tightMoneyRel(expEb)) return true;
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "HIMP_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalNetSales && sched.totalNetSales > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalNetSales) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_FCF_ROIC_PROOF" && c.unit === "PCT" && c.title.includes("FCF") && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HIMP_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.08) return true;
        }
      }
      // Inventory typo -> Inventory Turns & Net Working Capital (NWC) cascade
      if (
        c.kind === "HIMP_CCC_NWC_PROOF" &&
        c.unit === "MONEY" &&
        invTurnsFail &&
        typeof invTurnsFail.actualValue === "number" &&
        invTurnsFail.actualValue > 0 &&
        sched.cogs !== undefined &&
        sched.accountsReceivable !== undefined &&
        sched.accountsPayable !== undefined &&
        sched.annualizationFactor > 0 &&
        typeof c.actualValue === "number"
      ) {
        const impliedTrueInv = (Math.abs(sched.cogs) * sched.annualizationFactor) / invTurnsFail.actualValue;
        const impliedNwc = sched.accountsReceivable + impliedTrueInv - Math.abs(sched.accountsPayable);
        if (Math.abs(c.actualValue - impliedNwc) <= Math.max(tightMoneyRel(impliedNwc), Math.abs(impliedTrueInv) * 0.01)) return true;
      }
      // Inventory Turns typo -> DIO & CCC
      if (c.kind === "HIMP_INVENTORY_TURNS_PROOF" && c.unit === "DAYS" && invTurnsFail && typeof invTurnsFail.expectedValue === "number" && invTurnsFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - 365 / invTurnsFail.expectedValue) <= 0.6) return true;
      }
      if (c.kind === "HIMP_CCC_NWC_PROOF" && c.unit === "DAYS" && dioFail && typeof dioFail.expectedValue === "number" && sched.dsoDays !== undefined && sched.dpoDays !== undefined && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (sched.dsoDays + dioFail.expectedValue - Math.abs(sched.dpoDays))) <= 0.6) return true;
      }
      // FCF typo -> FCF Conversion %
      if (c.kind === "HIMP_FCF_ROIC_PROOF" && c.unit === "PCT" && c.title.includes("FCF") && fcfFail && typeof fcfFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "HIMP_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.08) return true;
      }
      return false;
    };
    const distinctHimpFails = himpFails.filter((c) => !isCascadingHimpDerived(c));
    const himpScore = Math.max(0, Math.round(100 - distinctHimpFails.length * 25 - homeImpAudit.warningCount * 8));
    const himpTags: string[] = [];
    const hCcy = homeImpAudit.metrics.currency;
    const hSym = formatHomeImpCurrencySymbol(hCcy);
    if (homeImpAudit.metrics.latestTotalNetSales !== undefined) himpTags.push(`Sales ${formatHomeImpMoney(homeImpAudit.metrics.latestTotalNetSales, hCcy)}`);
    if (homeImpAudit.metrics.latestCompSalesPct !== undefined) himpTags.push(`Comp ${homeImpAudit.metrics.latestCompSalesPct.toFixed(1)}%`);
    if (homeImpAudit.metrics.latestAvgTicket !== undefined) himpTags.push(`Ticket ${hSym}${homeImpAudit.metrics.latestAvgTicket.toFixed(2)}`);
    if (homeImpAudit.metrics.latestInventoryTurns !== undefined) himpTags.push(`Turns ${homeImpAudit.metrics.latestInventoryTurns.toFixed(2)}×`);
    if (homeImpAudit.metrics.latestRoicPct !== undefined) himpTags.push(`ROIC ${homeImpAudit.metrics.latestRoicPct.toFixed(1)}%`);
    pillars.push({
      id: "HOME_IMPROVEMENT_HARDLINES",
      name: "Home Improvement & Hardlines",
      status: homeImpAudit.overallStatus,
      score: himpScore,
      weight: 1,
      passCount: homeImpAudit.passCount,
      warningCount: homeImpAudit.warningCount,
      failCount: homeImpAudit.failCount,
      headline: `${homeImpAudit.metrics.subsectorLabel} (${homeImpAudit.metrics.periodCount} periods${himpTags.length > 0 ? ` · ${himpTags.join(" · ")}` : ""}): ${homeImpAudit.passCount} Pass · ${homeImpAudit.warningCount} Warn · ${homeImpAudit.failCount} Fail`,
    });
    for (const c of homeImpAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingHimpDerived(c);
        pushFlag("HOME_IMPROVEMENT_HARDLINES", "Home Improvement & Hardlines", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("HOME_IMPROVEMENT_HARDLINES", "Home Improvement & Hardlines", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "HOME_IMPROVEMENT_HARDLINES",
      name: "Home Improvement & Hardlines",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Home Improvement, Pro/DIY Channel Mix, Comp Txn×Ticket, Sales/SqFt, Inventory Turns or Hardlines ROIC schedule detected.",
    });
  }

  // ── Pillar 83: Institutional Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO Audit (Weight 1 — 91-pillar 9×2% + 82×1% = 100% EXACT in v11.3.0) ──
  const aeroMroAudit = runAerospaceMroEnginesAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (aeroMroAudit.overallStatus !== "INCOMPLETE") {
    for (const w of aeroMroAudit.warnings) addWarning(w);
    const aeroFails = aeroMroAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingAeroDerived = (c: (typeof aeroMroAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = aeroFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = aeroMroAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = 0.15;

      const revFail = samePerFails.find((o) => o.kind === "AERO_REV_MIX_PROOF" && o.unit === "MONEY");
      const btbFail = samePerFails.find((o) => o.kind === "AERO_ORDERS_BTB_PROOF" && o.unit === "RATIO");
      const blFail = samePerFails.find((o) => o.kind === "AERO_ORDERS_BTB_PROOF" && o.unit === "MONEY");
      const rdMoneyFail = samePerFails.find((o) => o.kind === "AERO_RD_INTENSITY_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "AERO_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebitFail = samePerFails.find((o) => o.kind === "AERO_OP_PROFIT_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "AERO_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "AERO_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "AERO_NET_DEBT_PROOF");
      const ltsaFail = samePerFails.find((o) => o.kind === "AERO_LTSA_CONTRACT_PROOF" && o.unit === "MONEY");

      // Strict seriesKey + seqStep - 1 carryforward cascades (unit-safe!)
      if (c.kind === "AERO_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = aeroMroAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = aeroFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "AERO_ORDERS_BTB_PROOF" && o.unit === "MONEY",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightMoneyRel(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "AERO_INSTALLED_BASE_CARRYFORWARD_PROOF") {
        const prevSched = aeroMroAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = aeroFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "AERO_INSTALLED_BASE_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= 0.5) return true;
          }
        }
      }

      // RT102-12: Orders single-typo cascade (BtB <-> Backlog Rollforward)
      if (c.kind === "AERO_ORDERS_BTB_PROOF" && c.unit === "MONEY" && btbFail && sched.totalRevenue && sched.totalRevenue > 0 && sched.bookToBill !== undefined && sched.begBacklog !== undefined && typeof c.actualValue === "number") {
        const impliedOrders = sched.bookToBill * sched.totalRevenue;
        const expBl = sched.begBacklog + impliedOrders - sched.totalRevenue + (sched.backlogFxAdj ?? 0);
        if (Math.abs(c.actualValue - expBl) <= tightMoneyRel(expBl)) return true;
      }

      // Total Revenue OR Aftermarket Revenue typo -> Aftermarket Mix, Aftermarket Margin, BtB, Backlog, LTSA %, GP, R&D %, Margins
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        // Branch A: Total Revenue was mistyped (trueRev = revFail.expectedValue)
        if (c.kind === "AERO_REV_MIX_PROOF" && c.unit === "PCT" && sched.aftermarketRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.aftermarketRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        // Branch B (RT102-12): Aftermarket Revenue was mistyped (trueAm = totalRevenue - oeRevenue - defensePropulsionRevenue)
        const inferredTrueAm =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.oeRevenue ?? 0) - (sched.defensePropulsionRevenue ?? 0)
            : undefined;
        if (inferredTrueAm !== undefined && inferredTrueAm > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          if (c.kind === "AERO_REV_MIX_PROOF" && c.unit === "PCT") {
            if (Math.abs(c.actualValue - (inferredTrueAm / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "AERO_AFTERMARKET_MARGIN_PROOF" && sched.aftermarketOpProfit !== undefined) {
            if (Math.abs(c.actualValue - (sched.aftermarketOpProfit / inferredTrueAm) * 100) <= pctCascTol) return true;
          }
        }
        if (c.kind === "AERO_ORDERS_BTB_PROOF" && c.unit === "RATIO" && sched.orders !== undefined) {
          if (Math.abs(c.actualValue - sched.orders / revFail.expectedValue) <= 0.05) return true;
        }
        if (c.kind === "AERO_ORDERS_BTB_PROOF" && c.unit === "MONEY" && sched.begBacklog !== undefined && sched.orders !== undefined) {
          const expBl = sched.begBacklog + sched.orders - revFail.expectedValue + (sched.backlogFxAdj ?? 0);
          if (Math.abs(c.actualValue - expBl) <= tightMoneyRel(expBl)) return true;
        }
        if (c.kind === "AERO_LTSA_CONTRACT_PROOF" && c.unit === "PCT" && sched.endLtsaAsset !== undefined) {
          const annRev = sched.annualizationFactor > 0 ? revFail.expectedValue * sched.annualizationFactor : revFail.expectedValue;
          if (
            Math.abs(c.actualValue - (sched.endLtsaAsset / revFail.expectedValue) * 100) <= pctCascTol ||
            Math.abs(c.actualValue - (sched.endLtsaAsset / annRev) * 100) <= pctCascTol
          ) {
            return true;
          }
        }
        if (c.kind === "AERO_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "AERO_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_RD_INTENSITY_PROOF" && c.unit === "PCT") {
          const rdB = sched.companyRd ?? sched.totalRd;
          if (rdB !== undefined && Math.abs(c.actualValue - (Math.abs(rdB) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_OP_PROFIT_PROOF" && c.unit === "PCT" && sched.operatingIncome !== undefined) {
          if (Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // RT102-12: Company-Funded R&D typo -> R&D Intensity % & Operating Income Bridge
      if (rdMoneyFail && sched.totalRd !== undefined && sched.customerRd !== undefined && typeof c.actualValue === "number") {
        const inferredCompanyRd = Math.abs(sched.totalRd) - Math.abs(sched.customerRd);
        if (inferredCompanyRd >= 0) {
          if (c.kind === "AERO_RD_INTENSITY_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (inferredCompanyRd / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "AERO_OP_PROFIT_PROOF" && c.unit === "MONEY" && sched.grossProfit !== undefined && sched.sgaExpense !== undefined) {
            const expEbit = sched.grossProfit - inferredCompanyRd - Math.abs(sched.sgaExpense);
            if (Math.abs(c.actualValue - expEbit) <= tightMoneyRel(expEbit)) return true;
          }
        }
      }
      // LTSA Asset rollforward typo -> LTSA % of Rev
      if (ltsaFail && typeof ltsaFail.expectedValue === "number" && c.kind === "AERO_LTSA_CONTRACT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        const annRev = sched.annualizationFactor > 0 ? sched.totalRevenue * sched.annualizationFactor : sched.totalRevenue;
        if (
          Math.abs(c.actualValue - (ltsaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol ||
          Math.abs(c.actualValue - (ltsaFail.expectedValue / annRev) * 100) <= pctCascTol
        ) {
          return true;
        }
      }
      // Gross Profit typo -> Gross Margin % & Operating Income Bridge
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "AERO_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_OP_PROFIT_PROOF" && c.unit === "MONEY" && sched.sgaExpense !== undefined) {
          const rdD = Math.abs(sched.companyRd ?? sched.totalRd ?? 0);
          const e1 = gpFail.expectedValue - rdD - Math.abs(sched.sgaExpense);
          if (Math.abs(c.actualValue - e1) <= tightMoneyRel(e1)) return true;
        }
      }
      // EBIT typo -> Operating Margin % & EBITDA Bridge
      if (ebitFail && typeof ebitFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "AERO_OP_PROFIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY") {
          const expEb = ebitFail.expectedValue + Math.abs(sched.depreciationAmort ?? 0) + (sched.ebitdaAdjustments ?? 0);
          if (Math.abs(c.actualValue - expEb) <= tightMoneyRel(expEb)) return true;
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage (strict 0.05x ratioTol!)
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "AERO_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "AERO_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.05) return true;
        }
      }
      // FCF typo -> FCF Conversion %
      if (c.kind === "AERO_FCF_CONV_PROOF" && c.unit === "PCT" && fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjNetIncome) * 100) <= pctCascTol) return true;
        if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
      }
      // Net Debt typo -> Net Leverage (strict 0.05x ratioTol!)
      if (c.kind === "AERO_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.05) return true;
      }
      // Backlog rollforward typo (when Orders wasn't broken) -> suppress only via carryforward above; keep independent breaks CRITICAL
      void blFail;
      return false;
    };
    const distinctAeroFails = aeroFails.filter((c) => !isCascadingAeroDerived(c));
    const aeroScore = Math.max(0, Math.round(100 - distinctAeroFails.length * 25 - aeroMroAudit.warningCount * 8));
    const aeroTags: string[] = [];
    const aCcy = aeroMroAudit.metrics.currency;
    if (aeroMroAudit.metrics.latestTotalRevenue !== undefined) aeroTags.push(`Rev ${formatAeroMroMoney(aeroMroAudit.metrics.latestTotalRevenue, aCcy)}`);
    if (aeroMroAudit.metrics.latestAftermarketMixPct !== undefined) aeroTags.push(`AM ${aeroMroAudit.metrics.latestAftermarketMixPct.toFixed(1)}%`);
    if (aeroMroAudit.metrics.latestBookToBill !== undefined) aeroTags.push(`B2B ${aeroMroAudit.metrics.latestBookToBill.toFixed(2)}×`);
    if (aeroMroAudit.metrics.latestEndBacklog !== undefined) aeroTags.push(`Backlog ${formatAeroMroMoney(aeroMroAudit.metrics.latestEndBacklog, aCcy)}`);
    if (aeroMroAudit.metrics.latestAdjEbitdaMarginPct !== undefined) aeroTags.push(`EBITDA ${aeroMroAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    pillars.push({
      id: "AEROSPACE_MRO_ENGINES",
      name: "Aerospace MRO & Jet Engines",
      status: aeroMroAudit.overallStatus,
      score: aeroScore,
      weight: 1,
      passCount: aeroMroAudit.passCount,
      warningCount: aeroMroAudit.warningCount,
      failCount: aeroMroAudit.failCount,
      headline: `${aeroMroAudit.metrics.subsectorLabel} (${aeroMroAudit.metrics.periodCount} periods${aeroTags.length > 0 ? ` · ${aeroTags.join(" · ")}` : ""}): ${aeroMroAudit.passCount} Pass · ${aeroMroAudit.warningCount} Warn · ${aeroMroAudit.failCount} Fail`,
    });
    for (const c of aeroMroAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingAeroDerived(c);
        pushFlag("AEROSPACE_MRO_ENGINES", "Aerospace MRO & Jet Engines", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("AEROSPACE_MRO_ENGINES", "Aerospace MRO & Jet Engines", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "AEROSPACE_MRO_ENGINES",
      name: "Aerospace MRO & Jet Engines",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Aerospace Tier-1 Aftermarket, Engine Flying Hours (EFH), Shop Visits, LTSA Contract Asset, Installed Fleet or MRO Backlog schedule detected.",
    });
  }

  // ── Pillar 84: Institutional Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials Audit (Weight 1 — 91-PILLAR 9×2% + 82×1% = 100% EXACT!) ──
  const indGasAudit = runIndustrialGasesSpecialtyMaterialsAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (indGasAudit.overallStatus !== "INCOMPLETE") {
    for (const w of indGasAudit.warnings) addWarning(w);
    const igasFails = indGasAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingIgasDerived = (c: (typeof indGasAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = igasFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = indGasAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = 0.15;

      const revFail = samePerFails.find((o) => o.kind === "IGAS_REV_MIX_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "IGAS_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebitFail = samePerFails.find((o) => o.kind === "IGAS_OP_PROFIT_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "IGAS_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "IGAS_CAPEX_SPLIT_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "IGAS_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "IGAS_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 carryforward cascades (unit-safe!)
      if (c.kind === "IGAS_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = indGasAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = igasFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "IGAS_BACKLOG_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightMoneyRel(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "IGAS_PLANT_CARRYFORWARD_PROOF") {
        const prevSched = indGasAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = igasFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "IGAS_PLANT_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= 0.5) return true;
          }
        }
      }

      // Total Revenue typo -> On-Site Mix, Energy Pass-Through, GP, R&D %, EBIT %, EBITDA %, CapEx Intensity %
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_REV_MIX_PROOF" && c.unit === "PCT" && sched.onsiteRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.onsiteRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        const inferredOnsite =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.merchantRevenue ?? 0) - (sched.packagedRevenue ?? 0)
            : undefined;
        if (c.kind === "IGAS_REV_MIX_PROOF" && c.unit === "PCT" && inferredOnsite !== undefined && inferredOnsite > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (inferredOnsite / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_ENERGY_PASSTHROUGH_PROOF" && c.unit === "MONEY" && sched.energyPassThroughRev !== undefined) {
          const expBase = revFail.expectedValue - sched.energyPassThroughRev;
          if (Math.abs(c.actualValue - expBase) <= tightMoneyRel(expBase)) return true;
        }
        if (c.kind === "IGAS_ENERGY_PASSTHROUGH_PROOF" && c.unit === "PCT" && sched.energyRawMatCost !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.energyRawMatCost) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "IGAS_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_OP_PROFIT_PROOF" && c.unit === "PCT") {
          if (c.title.includes("R&D") && sched.rdExpense !== undefined && Math.abs(c.actualValue - (Math.abs(sched.rdExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (c.title.includes("Operating") && sched.operatingIncome !== undefined && Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalCapex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalCapex) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // Gross Profit typo -> Gross Margin % & EBIT Bridge
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_OP_PROFIT_PROOF" && c.unit === "MONEY" && sched.sgaExpense !== undefined) {
          const expEb = gpFail.expectedValue - Math.abs(sched.rdExpense ?? 0) - Math.abs(sched.sgaExpense);
          if (Math.abs(c.actualValue - expEb) <= tightMoneyRel(expEb)) return true;
        }
      }
      // EBIT typo -> Operating Margin % & EBITDA Bridge; RT103-11: R&D single-typo -> R&D Intensity %
      if (ebitFail && typeof ebitFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_OP_PROFIT_PROOF" && c.unit === "PCT" && c.title.includes("Operating") && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (
          c.kind === "IGAS_OP_PROFIT_PROOF" &&
          c.unit === "PCT" &&
          c.title.includes("R&D") &&
          !gpFail &&
          sched.grossProfit !== undefined &&
          sched.sgaExpense !== undefined &&
          sched.operatingIncome !== undefined &&
          sched.totalRevenue &&
          sched.totalRevenue > 0
        ) {
          const impliedRd = sched.grossProfit - Math.abs(sched.sgaExpense) - sched.operatingIncome;
          if (impliedRd >= 0 && Math.abs(c.actualValue - (impliedRd / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY") {
          const expEb = ebitFail.expectedValue + Math.abs(sched.depreciationAmort ?? 0) + (sched.ebitdaAdjustments ?? 0);
          if (Math.abs(c.actualValue - expEb) <= tightMoneyRel(expEb)) return true;
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.05) return true;
        }
      }
      // Total CapEx typo -> CapEx Intensity %, FCF Cross-Foot, and RT103-12 2-hop FCF Conv % & Div Coverage
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (Math.abs(capexFail.expectedValue) / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (sched.operatingCashFlow !== undefined) {
          const impliedFcf = sched.operatingCashFlow - Math.abs(capexFail.expectedValue);
          if (c.kind === "IGAS_FCF_CONV_PROOF" && c.unit === "MONEY") {
            if (Math.abs(c.actualValue - impliedFcf) <= tightMoneyRel(impliedFcf)) return true;
          }
          if (c.kind === "IGAS_FCF_CONV_PROOF" && c.unit === "PCT") {
            if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (impliedFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
            if (sched.operatingCashFlow > 0 && Math.abs(c.actualValue - (impliedFcf / sched.operatingCashFlow) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "IGAS_DIVIDEND_COVERAGE_PROOF" && sched.cashDividends && Math.abs(sched.cashDividends) > 0) {
            if (Math.abs(c.actualValue - impliedFcf / Math.abs(sched.cashDividends)) <= 0.05) return true;
          }
        }
      }
      // FCF typo -> FCF Conversion % & Dividend Coverage
      if (fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "IGAS_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
          if (sched.operatingCashFlow && sched.operatingCashFlow > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.operatingCashFlow) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "IGAS_DIVIDEND_COVERAGE_PROOF" && sched.cashDividends && Math.abs(sched.cashDividends) > 0) {
          if (Math.abs(c.actualValue - fcfFail.expectedValue / Math.abs(sched.cashDividends)) <= 0.05) return true;
        }
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "IGAS_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.05) return true;
      }
      return false;
    };
    const distinctIgasFails = igasFails.filter((c) => !isCascadingIgasDerived(c));
    const igasScore = Math.max(0, Math.round(100 - distinctIgasFails.length * 25 - indGasAudit.warningCount * 8));
    const igasTags: string[] = [];
    const gCcy = indGasAudit.metrics.currency;
    if (indGasAudit.metrics.latestTotalRevenue !== undefined) igasTags.push(`Rev ${formatIndGasMoney(indGasAudit.metrics.latestTotalRevenue, gCcy)}`);
    if (indGasAudit.metrics.latestOnsiteMixPct !== undefined) igasTags.push(`On-Site ${indGasAudit.metrics.latestOnsiteMixPct.toFixed(1)}%`);
    if (indGasAudit.metrics.latestEndBacklog !== undefined) igasTags.push(`Backlog ${formatIndGasMoney(indGasAudit.metrics.latestEndBacklog, gCcy)}`);
    if (indGasAudit.metrics.latestAdjEbitdaMarginPct !== undefined) igasTags.push(`EBITDA ${indGasAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    if (indGasAudit.metrics.latestRocPct !== undefined) igasTags.push(`ROC ${indGasAudit.metrics.latestRocPct.toFixed(1)}%`);
    pillars.push({
      id: "SPECIALTY_CHEMICALS_GASES",
      name: "Industrial Gases & Specialty Materials",
      status: indGasAudit.overallStatus,
      score: igasScore,
      weight: 1,
      passCount: indGasAudit.passCount,
      warningCount: indGasAudit.warningCount,
      failCount: indGasAudit.failCount,
      headline: `${indGasAudit.metrics.subsectorLabel} (${indGasAudit.metrics.periodCount} periods${igasTags.length > 0 ? ` · ${igasTags.join(" · ")}` : ""}): ${indGasAudit.passCount} Pass · ${indGasAudit.warningCount} Warn · ${indGasAudit.failCount} Fail`,
    });
    for (const c of indGasAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingIgasDerived(c);
        pushFlag("SPECIALTY_CHEMICALS_GASES", "Industrial Gases & Specialty Materials", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("SPECIALTY_CHEMICALS_GASES", "Industrial Gases & Specialty Materials", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SPECIALTY_CHEMICALS_GASES",
      name: "Industrial Gases & Specialty Materials",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Industrial Gases, On-Site Tonnage, Sale-of-Gas Backlog, Energy Pass-Through, Specialty Coatings or Electronic Materials schedule detected.",
    });
  }

  // ── Pillar 85: Institutional Testing, Inspection, Certification & Environmental Labs (TIC) Audit (Weight 1 — 92-PILLAR 8×2% + 84×1% = 100% EXACT!) ──
  const ticAudit = runTicInspectionLabsAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (ticAudit.overallStatus !== "INCOMPLETE") {
    for (const w of ticAudit.warnings) addWarning(w);
    const ticFails = ticAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingTicDerived = (c: (typeof ticAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = ticFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = ticAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) => Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = 0.15;

      const revFail = samePerFails.find((o) => o.kind === "TIC_REV_MIX_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "TIC_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebitaFail = samePerFails.find((o) => o.kind === "TIC_EBITA_BRIDGE_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "TIC_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "TIC_CAPEX_INTENSITY_PROOF" && o.unit === "PCT");
      const fcfFail = samePerFails.find((o) => o.kind === "TIC_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "TIC_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 carryforward cascades
      if (c.kind === "TIC_LAB_NETWORK_CARRYFORWARD_PROOF") {
        const prevSched = ticAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = ticFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "TIC_LAB_NETWORK_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= 0.5) return true;
          }
        }
      }
      if (c.kind === "TIC_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = ticAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = ticFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "TIC_BACKLOG_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightMoneyRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // Total Revenue typo -> Testing Mix %, Staff Cost %, GP, GM %, EBITA %, EBITDA %, CapEx Intensity %
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIC_REV_MIX_PROOF" && c.unit === "PCT" && sched.testingRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.testingRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        const inferredTesting =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.inspectionRevenue ?? 0) - (sched.certificationRevenue ?? 0)
            : undefined;
        if (c.kind === "TIC_REV_MIX_PROOF" && c.unit === "PCT" && inferredTesting !== undefined && inferredTesting > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (inferredTesting / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_LAB_THROUGHPUT_PROOF" && inferredTesting !== undefined && inferredTesting > 0 && sched.samplesTested !== undefined && sched.revPerSample !== undefined) {
          if (Math.abs(inferredTesting - sched.samplesTested * sched.revPerSample) <= tightMoneyRel(inferredTesting)) return true;
        }
        const inferredInspection =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.testingRevenue ?? 0) - (sched.certificationRevenue ?? 0)
            : undefined;
        if (c.kind === "TIC_STAFF_UTILIZATION_PROOF" && inferredInspection !== undefined && inferredInspection > 0 && sched.billableHours !== undefined && sched.avgBillingRate !== undefined) {
          if (Math.abs(inferredInspection - sched.billableHours * sched.avgBillingRate) <= tightMoneyRel(inferredInspection)) return true;
        }
        if (c.kind === "TIC_BACKLOG_ROLLFORWARD_PROOF" && sched.backlogRevRecognized === undefined && sched.begBacklog !== undefined && sched.orderIntake !== undefined) {
          const expEndBl = sched.begBacklog + sched.orderIntake - revFail.expectedValue + (sched.backlogFxAdj ?? 0);
          if (Math.abs(c.actualValue - expEndBl) <= tightMoneyRel(expEndBl)) return true;
        }
        if (c.kind === "TIC_STAFF_COST_PROOF" && sched.staffCost !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.staffCost) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.costOfServices !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.costOfServices);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "TIC_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_EBITA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbita !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbita / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_CAPEX_INTENSITY_PROOF" && sched.capex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.capex) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // Gross Profit typo -> Gross Margin %
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "TIC_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
      }
      // Adj EBITA typo -> EBITA Margin %, EBITDA Bridge, plus RT104-08 2-hop EBITDA Margin %, FCF Conv %, Net Leverage
      if (ebitaFail && typeof ebitaFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "TIC_EBITA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        const impliedDepr =
          sched.depreciationRou !== undefined
            ? Math.abs(sched.depreciationRou)
            : sched.totalDa !== undefined
              ? Math.max(0, Math.abs(sched.totalDa) - Math.abs(sched.acqIntangAmort ?? 0))
              : undefined;
        if (impliedDepr !== undefined) {
          const impliedEbitda = ebitaFail.expectedValue + impliedDepr;
          if (c.kind === "TIC_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY") {
            if (Math.abs(c.actualValue - impliedEbitda) <= tightMoneyRel(impliedEbitda)) return true;
          }
          if (c.kind === "TIC_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (impliedEbitda / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "PCT" && impliedEbitda > 0 && sched.freeCashFlow !== undefined) {
            if (Math.abs(c.actualValue - (sched.freeCashFlow / impliedEbitda) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "TIC_LEVERAGE_PROOF" && impliedEbitda > 0 && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
            if (Math.abs(c.actualValue - sched.netDebt / (impliedEbitda * sched.annualizationFactor)) <= 0.05) return true;
          }
        }
        if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "PCT" && ebitaFail.expectedValue > 0 && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // RT104-08: Single CapEx typo (caught by CapEx Intensity %) -> 1-hop FCF Cross-Foot & 2-hop FCF Conv %
      if (capexFail && typeof capexFail.actualValue === "number" && sched.totalRevenue && sched.totalRevenue > 0 && sched.operatingCashFlow !== undefined && typeof c.actualValue === "number") {
        const impliedCapex = (capexFail.actualValue / 100) * sched.totalRevenue;
        const impliedFcf = sched.operatingCashFlow - Math.abs(impliedCapex) - Math.abs(sched.leasePrincipal ?? 0);
        if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "MONEY") {
          if (Math.abs(c.actualValue - impliedFcf) <= tightMoneyRel(impliedFcf)) return true;
        }
        if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.adjEbita && sched.adjEbita > 0 && Math.abs(c.actualValue - (impliedFcf / sched.adjEbita) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (impliedFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "TIC_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "TIC_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= 0.05) return true;
        }
      }
      // FCF typo -> FCF Conversion %
      if (fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "TIC_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.adjEbita && sched.adjEbita > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbita) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "TIC_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= 0.05) return true;
      }
      return false;
    };
    const distinctTicFails = ticFails.filter((c) => !isCascadingTicDerived(c));
    const ticScore = Math.max(0, Math.round(100 - distinctTicFails.length * 25 - ticAudit.warningCount * 8));
    const ticTags: string[] = [];
    const tCcy = ticAudit.metrics.currency;
    if (ticAudit.metrics.latestTotalRevenue !== undefined) ticTags.push(`Rev ${formatTicMoney(ticAudit.metrics.latestTotalRevenue, tCcy)}`);
    if (ticAudit.metrics.latestOrganicGrowthPct !== undefined) ticTags.push(`Org ${ticAudit.metrics.latestOrganicGrowthPct.toFixed(1)}%`);
    if (ticAudit.metrics.latestEndLabs !== undefined) ticTags.push(`Labs ${Math.round(ticAudit.metrics.latestEndLabs).toLocaleString("en-US")}`);
    if (ticAudit.metrics.latestAdjEbitaMarginPct !== undefined) ticTags.push(`EBITA ${ticAudit.metrics.latestAdjEbitaMarginPct.toFixed(1)}%`);
    if (ticAudit.metrics.latestRoicPct !== undefined) ticTags.push(`ROIC ${ticAudit.metrics.latestRoicPct.toFixed(1)}%`);
    pillars.push({
      id: "TIC_INSPECTION_LABS",
      name: "TIC & Environmental Labs",
      status: ticAudit.overallStatus,
      score: ticScore,
      weight: 1,
      passCount: ticAudit.passCount,
      warningCount: ticAudit.warningCount,
      failCount: ticAudit.failCount,
      headline: `${ticAudit.metrics.subsectorLabel} (${ticAudit.metrics.periodCount} periods${ticTags.length > 0 ? ` · ${ticTags.join(" · ")}` : ""}): ${ticAudit.passCount} Pass · ${ticAudit.warningCount} Warn · ${ticAudit.failCount} Fail`,
    });
    for (const c of ticAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingTicDerived(c);
        pushFlag("TIC_INSPECTION_LABS", "TIC & Environmental Labs", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("TIC_INSPECTION_LABS", "TIC & Environmental Labs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "TIC_INSPECTION_LABS",
      name: "TIC & Environmental Labs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Testing, Inspection, Certification (TIC), Accredited Laboratory Network, Sample Throughput or Adj. EBITA schedule detected.",
    });
  }

  // ── Pillar 86: Institutional Elevators, Commercial HVAC, Building Automation & Fire/Life Safety Audit (Weight 1 — 93-PILLAR 7×2% + 86×1% = 100% EXACT!) ──
  const bldgSysAudit = runBuildingSystemsAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (bldgSysAudit.overallStatus !== "INCOMPLETE") {
    for (const w of bldgSysAudit.warnings) addWarning(w);
    const bldgFails = bldgSysAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingBldgDerived = (c: (typeof bldgSysAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = bldgFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = bldgSysAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.15;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;
      const unitCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(0.5, Math.abs(v) * 0.0005));

      const revFail = samePerFails.find((o) => o.kind === "BLDG_REV_MIX_PROOF" && o.unit === "MONEY");
      const pfFail = samePerFails.find((o) => o.kind === "BLDG_PORTFOLIO_ROLLFORWARD_PROOF");
      const btbFail = samePerFails.find((o) => o.kind === "BLDG_ORDERS_BTB_PROOF");
      const gpFail = samePerFails.find((o) => o.kind === "BLDG_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebitFail = samePerFails.find((o) => o.kind === "BLDG_OP_PROFIT_PROOF" && o.unit === "MONEY");
      const ebitdaFail = samePerFails.find((o) => o.kind === "BLDG_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "BLDG_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "BLDG_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 carryforward cascades
      if (c.kind === "BLDG_PORTFOLIO_CARRYFORWARD_PROOF") {
        const prevSched = bldgSysAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = bldgFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "BLDG_PORTFOLIO_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= unitCascTol(prevRf.expectedValue)) return true;
          }
        }
      }
      if (c.kind === "BLDG_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = bldgSysAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = bldgFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "BLDG_BACKLOG_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightMoneyRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // RT105-11: Ending Maintenance Units typo -> Unit Economics Proof
      if (
        c.kind === "BLDG_MAINT_UNIT_ECON_PROOF" &&
        pfFail &&
        typeof pfFail.expectedValue === "number" &&
        sched.revPerMaintUnit !== undefined &&
        typeof c.actualValue === "number"
      ) {
        const expEndU = pfFail.expectedValue;
        const avgU = sched.begMaintUnits !== undefined ? (sched.begMaintUnits + expEndU) / 2 : undefined;
        const divs = sched.annualizationFactor > 1 ? [1, sched.annualizationFactor] : [1];
        for (const div of divs) {
          const expRevEnd = (expEndU * sched.revPerMaintUnit) / div;
          if (Math.abs(c.actualValue - expRevEnd) <= tightMoneyRel(expRevEnd)) return true;
          if (avgU !== undefined) {
            const expRevAvg = (avgU * sched.revPerMaintUnit) / div;
            if (Math.abs(c.actualValue - expRevAvg) <= tightMoneyRel(expRevAvg)) return true;
          }
        }
      }

      // Single Orders typo -> Book-to-Bill & Backlog Rollforward (respect actual BtB basis!)
      if (c.kind === "BLDG_BACKLOG_ROLLFORWARD_PROOF" && btbFail && sched.bookToBill !== undefined && sched.begBacklog !== undefined && typeof c.actualValue === "number") {
        const btbUsesTotal = /Total Rev/i.test(btbFail.title);
        const denoms = btbUsesTotal
          ? [sched.totalRevenue, sched.newEquipmentRevenue]
          : [sched.newEquipmentRevenue, sched.totalRevenue];
        const revRec =
          sched.backlogRevRecognized ??
          (btbUsesTotal && sched.totalRevenue !== undefined ? sched.totalRevenue : (sched.newEquipmentRevenue ?? sched.totalRevenue));
        if (revRec !== undefined) {
          for (const denom of denoms) {
            if (!denom || denom <= 0) continue;
            const impliedOrders = sched.bookToBill * denom;
            const expEndBl = sched.begBacklog + impliedOrders - Math.abs(revRec) + (sched.backlogFxAdj ?? 0);
            if (Math.abs(c.actualValue - expEndBl) <= tightMoneyRel(expEndBl)) return true;
          }
        }
      }

      // Total Revenue, Service Revenue, or New Equipment Revenue typo cascades
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "BLDG_REV_MIX_PROOF" && c.unit === "PCT" && sched.serviceRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.serviceRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.modernizationRevenue !== undefined && Math.abs(c.actualValue - ((sched.serviceRevenue + sched.modernizationRevenue) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        const inferredSvc =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.modernizationRevenue ?? 0) - (sched.newEquipmentRevenue ?? 0)
            : undefined;
        if (inferredSvc !== undefined && inferredSvc > 0) {
          if (c.kind === "BLDG_REV_MIX_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (inferredSvc / sched.totalRevenue) * 100) <= pctCascTol) return true;
            if (
              sched.modernizationRevenue !== undefined &&
              Math.abs(c.actualValue - ((inferredSvc + sched.modernizationRevenue) / sched.totalRevenue) * 100) <= pctCascTol
            ) {
              return true;
            }
          }
          if (c.kind === "BLDG_SERVICE_MARGIN_PROOF" && sched.serviceOpProfit !== undefined) {
            if (Math.abs(c.actualValue - (sched.serviceOpProfit / inferredSvc) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "BLDG_MAINT_UNIT_ECON_PROOF" && sched.revPerMaintUnit !== undefined && (sched.endMaintUnits !== undefined || sched.begMaintUnits !== undefined)) {
            const units = sched.begMaintUnits !== undefined && sched.endMaintUnits !== undefined ? (sched.begMaintUnits + sched.endMaintUnits) / 2 : (sched.endMaintUnits ?? sched.begMaintUnits)!;
            const divs = sched.annualizationFactor > 1 ? [1, sched.annualizationFactor] : [1];
            for (const div of divs) {
              const expRev = (units * sched.revPerMaintUnit) / div;
              if (Math.abs(inferredSvc - expRev) <= tightMoneyRel(inferredSvc)) return true;
            }
          }
        }
        const inferredNewEquip =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.serviceRevenue ?? 0) - (sched.modernizationRevenue ?? 0)
            : undefined;
        if (inferredNewEquip !== undefined && inferredNewEquip > 0) {
          if (c.kind === "BLDG_ORDERS_BTB_PROOF" && sched.newOrders !== undefined) {
            if (Math.abs(c.actualValue - sched.newOrders / inferredNewEquip) <= ratioCascTol) return true;
          }
          if (c.kind === "BLDG_BACKLOG_ROLLFORWARD_PROOF" && sched.backlogRevRecognized === undefined && sched.begBacklog !== undefined && sched.newOrders !== undefined) {
            const expEndBl = sched.begBacklog + sched.newOrders - Math.abs(inferredNewEquip) + (sched.backlogFxAdj ?? 0);
            if (Math.abs(c.actualValue - expEndBl) <= tightMoneyRel(expEndBl)) return true;
          }
        }
        if (c.kind === "BLDG_ORDERS_BTB_PROOF" && sched.newOrders !== undefined) {
          if (Math.abs(c.actualValue - sched.newOrders / revFail.expectedValue) <= ratioCascTol) return true;
        }
        if (c.kind === "BLDG_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "BLDG_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_RD_INTENSITY_PROOF" && sched.rdExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.rdExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_OP_PROFIT_PROOF" && c.unit === "PCT" && sched.operatingIncome !== undefined) {
          if (Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // Gross Profit typo -> Gross Margin % & EBIT Bridge
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "BLDG_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_OP_PROFIT_PROOF" && c.unit === "MONEY" && sched.sgaExpense !== undefined) {
          const expEb = gpFail.expectedValue - Math.abs(sched.rdExpense ?? 0) - Math.abs(sched.sgaExpense);
          if (Math.abs(c.actualValue - expEb) <= tightMoneyRel(expEb)) return true;
        }
      }
      // EBIT / R&D typo -> Operating Margin %, R&D Intensity %, EBITDA Bridge & 2-hop EBITDA Margin/FCF Conv/Leverage
      if (ebitFail && typeof ebitFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "BLDG_OP_PROFIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_RD_INTENSITY_PROOF" && !gpFail && sched.grossProfit !== undefined && sched.sgaExpense !== undefined && sched.operatingIncome !== undefined && sched.totalRevenue && sched.totalRevenue > 0) {
          const impliedRd = sched.grossProfit - Math.abs(sched.sgaExpense) - sched.operatingIncome;
          if (impliedRd >= 0 && Math.abs(c.actualValue - (impliedRd / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        const impliedEbitdaFromEbit = ebitFail.expectedValue + Math.abs(sched.depreciationAmort ?? 0) + (sched.ebitdaAdjustments ?? 0);
        if (c.kind === "BLDG_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY") {
          if (Math.abs(c.actualValue - impliedEbitdaFromEbit) <= tightMoneyRel(impliedEbitdaFromEbit)) return true;
        }
        if (impliedEbitdaFromEbit > 0) {
          if (c.kind === "BLDG_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (impliedEbitdaFromEbit / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "BLDG_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
            if (Math.abs(c.actualValue - (sched.freeCashFlow / impliedEbitdaFromEbit) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "BLDG_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
            if (Math.abs(c.actualValue - sched.netDebt / (impliedEbitdaFromEbit * sched.annualizationFactor)) <= ratioCascTol) return true;
          }
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebitdaFail && typeof ebitdaFail.expectedValue === "number" && ebitdaFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "BLDG_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebitdaFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebitdaFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "BLDG_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebitdaFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
      }
      // FCF typo -> FCF Conversion %
      if (fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "BLDG_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjNetIncome) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      // Net Debt typo -> Net Leverage
      if (c.kind === "BLDG_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
      }
      return false;
    };
    const distinctBldgFails = bldgFails.filter((c) => !isCascadingBldgDerived(c));
    const bldgScore = Math.max(0, Math.round(100 - distinctBldgFails.length * 25 - bldgSysAudit.warningCount * 8));
    const bldgTags: string[] = [];
    const bCcy = bldgSysAudit.metrics.currency;
    if (bldgSysAudit.metrics.latestTotalRevenue !== undefined) bldgTags.push(`Rev ${formatBldgSysMoney(bldgSysAudit.metrics.latestTotalRevenue, bCcy)}`);
    if (bldgSysAudit.metrics.latestServiceMixPct !== undefined) bldgTags.push(`Svc ${bldgSysAudit.metrics.latestServiceMixPct.toFixed(1)}%`);
    if (bldgSysAudit.metrics.latestEndMaintUnits !== undefined) bldgTags.push(`Units ${(bldgSysAudit.metrics.latestEndMaintUnits / 1e6 >= 1 ? `${(bldgSysAudit.metrics.latestEndMaintUnits / 1e6).toFixed(2)}M` : Math.round(bldgSysAudit.metrics.latestEndMaintUnits).toLocaleString("en-US"))}`);
    if (bldgSysAudit.metrics.latestOperatingMarginPct !== undefined) bldgTags.push(`EBIT ${bldgSysAudit.metrics.latestOperatingMarginPct.toFixed(1)}%`);
    if (bldgSysAudit.metrics.latestRoicPct !== undefined) bldgTags.push(`ROIC ${bldgSysAudit.metrics.latestRoicPct.toFixed(1)}%`);
    pillars.push({
      id: "BUILDING_SYSTEMS_HVAC",
      name: "Elevators, HVAC & Building Systems",
      status: bldgSysAudit.overallStatus,
      score: bldgScore,
      weight: 1,
      passCount: bldgSysAudit.passCount,
      warningCount: bldgSysAudit.warningCount,
      failCount: bldgSysAudit.failCount,
      headline: `${bldgSysAudit.metrics.subsectorLabel} (${bldgSysAudit.metrics.periodCount} periods${bldgTags.length > 0 ? ` · ${bldgTags.join(" · ")}` : ""}): ${bldgSysAudit.passCount} Pass · ${bldgSysAudit.warningCount} Warn · ${bldgSysAudit.failCount} Fail`,
    });
    for (const c of bldgSysAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingBldgDerived(c);
        pushFlag("BUILDING_SYSTEMS_HVAC", "Elevators, HVAC & Building Systems", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("BUILDING_SYSTEMS_HVAC", "Elevators, HVAC & Building Systems", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "BUILDING_SYSTEMS_HVAC",
      name: "Elevators, HVAC & Building Systems",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Elevators, Units Under Maintenance, Commercial HVAC, Building Automation or Fire/Life Safety schedule detected.",
    });
  }

  // ── Pillar 87: Institutional Water, Wastewater, Desalination & Environmental Utilities/Treatment Audit (Weight 1 — 94-PILLAR 6×2% + 88×1% = 100% EXACT!) ──
  const waterAudit = runWaterUtilitiesAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (waterAudit.overallStatus !== "INCOMPLETE") {
    for (const w of waterAudit.warnings) addWarning(w);
    const wFails = waterAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingWaterDerived = (c: (typeof waterAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = wFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = waterAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.15;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;

      const revFail = samePerFails.find((o) => o.kind === "WATER_REV_MIX_PROOF" && o.unit === "MONEY");
      const nrwVolFail = samePerFails.find((o) => o.kind === "WATER_NRW_LOSS_PROOF" && o.unit === "VOLUME");
      const gpFail = samePerFails.find((o) => o.kind === "WATER_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebFail = samePerFails.find((o) => o.kind === "WATER_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "WATER_CAPEX_INTENSITY_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "WATER_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "WATER_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 Rate Base carryforward cascade
      if (c.kind === "WATER_RATE_BASE_CARRYFORWARD_PROOF") {
        const prevSched = waterAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevRf = wFails.find(
            (o) => o.sheetName === c.sheetName && o.period === prevSched.period && o.kind === "WATER_RATE_BASE_ROLLFORWARD_PROOF",
          );
          if (prevRf && typeof prevRf.expectedValue === "number" && typeof c.actualValue === "number") {
            if (Math.abs(c.actualValue - prevRf.expectedValue) <= tightMoneyRel(prevRf.expectedValue)) return true;
          }
        }
      }

      // NRW Volume typo -> NRW % & Billed Volume typo -> Volume × Tariff (RT106-14)
      if (nrwVolFail && typeof nrwVolFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "WATER_NRW_LOSS_PROOF" && c.unit === "PCT" && sched.systemInputVolume && sched.systemInputVolume > 0) {
          if (Math.abs(c.actualValue - (nrwVolFail.expectedValue / sched.systemInputVolume) * 100) <= pctCascTol) return true;
        }
        if (
          c.kind === "WATER_VOLUME_TARIFF_PROOF" &&
          sched.systemInputVolume !== undefined &&
          sched.nrwVolume !== undefined &&
          sched.effectiveTariff !== undefined
        ) {
          const inferredBilled = sched.systemInputVolume - sched.nrwVolume;
          if (inferredBilled >= 0) {
            const expRev = inferredBilled * sched.effectiveTariff;
            if (Math.abs(c.actualValue - expRev) <= tightMoneyRel(expRev)) return true;
          }
        }
      }

      // Total Revenue or Water Supply Revenue typo cascades
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "WATER_REV_MIX_PROOF" && c.unit === "PCT" && sched.waterSupplyRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.waterSupplyRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.wastewaterRevenue !== undefined && Math.abs(c.actualValue - ((sched.waterSupplyRevenue + sched.wastewaterRevenue) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        const inferredWater =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.wastewaterRevenue ?? 0) - (sched.treatmentServicesRevenue ?? 0)
            : undefined;
        if (inferredWater !== undefined && inferredWater > 0) {
          if (c.kind === "WATER_VOLUME_TARIFF_PROOF" && sched.billedVolume !== undefined && sched.effectiveTariff !== undefined) {
            const expRev = sched.billedVolume * sched.effectiveTariff;
            if (Math.abs(inferredWater - expRev) <= tightMoneyRel(inferredWater)) return true;
          }
          if (c.kind === "WATER_REV_MIX_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (inferredWater / sched.totalRevenue) * 100) <= pctCascTol) return true;
            if (sched.wastewaterRevenue !== undefined && Math.abs(c.actualValue - ((inferredWater + sched.wastewaterRevenue) / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        if (c.kind === "WATER_OM_EFFICIENCY_PROOF" && sched.omExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.omExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "WATER_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_EBITDA_BRIDGE_PROOF" && c.unit === "PCT") {
          if (sched.operatingIncome !== undefined && Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda !== undefined && Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_CAPEX_INTENSITY_PROOF" && c.unit === "PCT" && sched.totalCapex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalCapex) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // Gross Profit typo -> Gross Margin %
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "WATER_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
      }
      // Adj EBITDA typo -> EBITDA Margin %, FCF Conversion %, Net Leverage
      if (ebFail && typeof ebFail.expectedValue === "number" && ebFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "WATER_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
      }
      // Total CapEx typo -> CapEx Intensity %, FCF, 2-hop FCF Conversion %, Rate Base Rollforward (RT106-14)
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "WATER_CAPEX_INTENSITY_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (capexFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
        }
        if (c.kind === "WATER_FCF_CONV_PROOF" && c.unit === "PCT" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (sched.netIncome && sched.netIncome > 0 && Math.abs(c.actualValue - (expFcf / sched.netIncome) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (expFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "WATER_RATE_BASE_ROLLFORWARD_PROOF" && sched.rateBaseCapex === undefined && sched.begRateBase !== undefined) {
          const effDepr = sched.rateBaseDepr ?? sched.depreciationAmort;
          const expEndRb =
            sched.begRateBase +
            Math.abs(capexFail.expectedValue) +
            (sched.rateBaseAcquisitions ?? 0) -
            Math.abs(effDepr ?? 0) +
            (sched.rateBaseOtherAdj ?? 0);
          if (Math.abs(c.actualValue - expEndRb) <= tightMoneyRel(expEndRb)) return true;
        }
      }
      // FCF typo -> FCF Conversion %
      if (fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "WATER_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.netIncome && sched.netIncome > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.netIncome) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      // Net Debt / Total Debt typo -> Net Leverage & FFO/Debt (RT106-14)
      if (ndFail && typeof ndFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "WATER_LEVERAGE_PROOF" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        if (c.kind === "WATER_FFO_DEBT_PROOF" && sched.netDebt !== undefined && sched.cashAndEquivalents !== undefined && sched.ffo !== undefined && sched.annualizationFactor > 0) {
          const impliedTotalDebt = sched.netDebt + sched.cashAndEquivalents;
          if (impliedTotalDebt > 0 && Math.abs(c.actualValue - ((sched.ffo * sched.annualizationFactor) / impliedTotalDebt) * 100) <= pctCascTol) return true;
        }
      }
      return false;
    };
    const distinctWaterFails = wFails.filter((c) => !isCascadingWaterDerived(c));
    const waterScore = Math.max(0, Math.round(100 - distinctWaterFails.length * 25 - waterAudit.warningCount * 8));
    const wTags: string[] = [];
    const wCcy = waterAudit.metrics.currency;
    if (waterAudit.metrics.latestTotalRevenue !== undefined) wTags.push(`Rev ${formatWaterMoney(waterAudit.metrics.latestTotalRevenue, wCcy)}`);
    if (waterAudit.metrics.latestEndRateBase !== undefined) wTags.push(`Rate Base ${formatWaterMoney(waterAudit.metrics.latestEndRateBase, wCcy)}`);
    if (waterAudit.metrics.latestNrwPct !== undefined) wTags.push(`NRW ${waterAudit.metrics.latestNrwPct.toFixed(1)}%`);
    if (waterAudit.metrics.latestEarnedRoePct !== undefined) wTags.push(`ROE ${waterAudit.metrics.latestEarnedRoePct.toFixed(1)}%`);
    if (waterAudit.metrics.latestFfoToDebtPct !== undefined) wTags.push(`FFO/Debt ${waterAudit.metrics.latestFfoToDebtPct.toFixed(1)}%`);
    pillars.push({
      id: "WATER_UTILITIES_TREATMENT",
      name: "Water, Wastewater & Treatment Utilities",
      status: waterAudit.overallStatus,
      score: waterScore,
      weight: 1,
      passCount: waterAudit.passCount,
      warningCount: waterAudit.warningCount,
      failCount: waterAudit.failCount,
      headline: `${waterAudit.metrics.subsectorLabel} (${waterAudit.metrics.periodCount} periods${wTags.length > 0 ? ` · ${wTags.join(" · ")}` : ""}): ${waterAudit.passCount} Pass · ${waterAudit.warningCount} Warn · ${waterAudit.failCount} Fail`,
    });
    for (const c of waterAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingWaterDerived(c);
        pushFlag("WATER_UTILITIES_TREATMENT", "Water, Wastewater & Treatment Utilities", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("WATER_UTILITIES_TREATMENT", "Water, Wastewater & Treatment Utilities", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "WATER_UTILITIES_TREATMENT",
      name: "Water, Wastewater & Treatment Utilities",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Regulated Water Utility, Rate Base (RCV/RAB), Non-Revenue Water (NRW), Desalination or Water Treatment schedule detected.",
    });
  }

  // ── Pillar 88: Institutional Space, Satellites, Launch Services & Geospatial Infrastructure Audit (Weight 1 — 95-PILLAR 5×2% + 90×1% = 100% EXACT!) ──
  const spaceAudit = runSpaceSatellitesAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (spaceAudit.overallStatus !== "INCOMPLETE") {
    for (const w of spaceAudit.warnings) addWarning(w);
    const spFails = spaceAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingSpaceDerived = (c: (typeof spaceAudit.checks)[number]): boolean => {
      if (c.status !== "FAIL") return false;
      const samePerFails = spFails.filter((o) => o !== c && o.sheetName === c.sheetName && o.period === c.period);
      const sched = spaceAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.15;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;
      const cntCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(0.5, Math.abs(v) * 0.0005));

      const revFail = samePerFails.find((o) => o.kind === "SPACE_REV_MIX_PROOF" && o.unit === "MONEY");
      const blSplitFail = samePerFails.find((o) => o.kind === "SPACE_BACKLOG_SPLIT_PROOF");
      const btbFail = samePerFails.find((o) => o.kind === "SPACE_ORDERS_BTB_PROOF");
      const gpFail = samePerFails.find((o) => o.kind === "SPACE_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebFail = samePerFails.find((o) => o.kind === "SPACE_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "SPACE_CAPEX_SPLIT_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "SPACE_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "SPACE_NET_DEBT_PROOF");

      // Strict seriesKey + seqStep - 1 carryforward cascades (+ RT107-12 same-period Beg typo + RT107-13 .some()!)
      if (c.kind === "SPACE_CONSTELLATION_CARRYFORWARD_PROOF") {
        const prevSched = spaceAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevMatches = spFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              o.kind === "SPACE_CONSTELLATION_ROLLFORWARD_PROOF" &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= cntCascTol(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        // RT107-12: Single typo in current Beginning Satellites breaks both same-period Rollforward and Carryforward
        const currRf = samePerFails.find((o) => o.kind === "SPACE_CONSTELLATION_ROLLFORWARD_PROOF");
        if (currRf && sched.endSatellites !== undefined && typeof c.expectedValue === "number") {
          const inferredBeg = sched.endSatellites - (sched.satellitesDeployed ?? 0) + Math.abs(sched.satellitesDeorbited ?? 0);
          if (Math.abs(c.expectedValue - inferredBeg) <= cntCascTol(inferredBeg)) return true;
        }
      }
      if (c.kind === "SPACE_BACKLOG_CARRYFORWARD_PROOF") {
        const prevSched = spaceAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          // RT107-13: Use .some() so BOTH SPLIT and ROLLFORWARD prior failures are checked!
          const prevMatches = spFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              (o.kind === "SPACE_BACKLOG_ROLLFORWARD_PROOF" || o.kind === "SPACE_BACKLOG_SPLIT_PROOF") &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= tightMoneyRel(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        // RT107-12: Single typo in current Beginning Backlog breaks both same-period Rollforward and Carryforward
        const currRf = samePerFails.find((o) => o.kind === "SPACE_BACKLOG_ROLLFORWARD_PROOF");
        const revRecCurr = sched.backlogRevRecognized ?? sched.totalRevenue ?? sched.launchSystemsRevenue;
        if (currRf && sched.endBacklog !== undefined && sched.newOrders !== undefined && revRecCurr !== undefined && typeof c.expectedValue === "number") {
          const inferredBegBl = sched.endBacklog - sched.newOrders + Math.abs(revRecCurr) - (sched.backlogFxAdj ?? 0);
          if (Math.abs(c.expectedValue - inferredBegBl) <= tightMoneyRel(inferredBegBl)) return true;
        }
      }
      if (c.kind === "SPACE_BACKLOG_ROLLFORWARD_PROOF" && blSplitFail && typeof blSplitFail.expectedValue === "number" && typeof c.expectedValue === "number") {
        if (Math.abs(blSplitFail.expectedValue - c.expectedValue) <= tightMoneyRel(c.expectedValue)) return true;
      }
      if (c.kind === "SPACE_BACKLOG_ROLLFORWARD_PROOF" && btbFail && sched.bookToBill !== undefined && sched.begBacklog !== undefined && typeof c.actualValue === "number") {
        const btbUsesSys = /Launch\/Systems Rev/i.test(btbFail.title);
        const denoms = btbUsesSys ? [sched.launchSystemsRevenue, sched.totalRevenue] : [sched.totalRevenue, sched.launchSystemsRevenue];
        const revRec = sched.backlogRevRecognized ?? (btbUsesSys && sched.launchSystemsRevenue !== undefined ? sched.launchSystemsRevenue : (sched.totalRevenue ?? sched.launchSystemsRevenue));
        if (revRec !== undefined) {
          for (const denom of denoms) {
            if (!denom || denom <= 0) continue;
            const expEndBl = sched.begBacklog + sched.bookToBill * denom - Math.abs(revRec) + (sched.backlogFxAdj ?? 0);
            // RT107-15: Account for 2-decimal rounding of reported Book-to-Bill (up to 0.005 * denom)!
            const btbRoundTol = safeMateriality === 0 ? tightMoneyRel(expEndBl) : Math.max(tightMoneyRel(expEndBl), 0.0051 * denom);
            if (Math.abs(c.actualValue - expEndBl) <= btbRoundTol) return true;
          }
        }
      }

      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "SPACE_REV_MIX_PROOF" && c.unit === "PCT" && sched.satServiceRevenue !== undefined) {
          if (Math.abs(c.actualValue - (sched.satServiceRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        const inferredSatSvc =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.launchSystemsRevenue ?? 0) - (sched.geospatialDataRevenue ?? 0)
            : undefined;
        if (inferredSatSvc !== undefined && inferredSatSvc > 0) {
          if (c.kind === "SPACE_REV_MIX_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
            if (Math.abs(c.actualValue - (inferredSatSvc / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
          if (c.kind === "SPACE_SUBS_ARPU_PROOF" && sched.activeSubscribers !== undefined && sched.arpu !== undefined && sched.annualizationFactor > 0) {
            const mult = sched.arpuIsMonthly === false ? 1 / sched.annualizationFactor : 12 / sched.annualizationFactor;
            const expSvc = sched.activeSubscribers * sched.arpu * mult;
            if (Math.abs(inferredSatSvc - expSvc) <= tightMoneyRel(inferredSatSvc)) return true;
          }
        }
        const inferredLaunch =
          sched.totalRevenue !== undefined
            ? sched.totalRevenue - (sched.satServiceRevenue ?? 0) - (sched.geospatialDataRevenue ?? 0)
            : undefined;
        if (inferredLaunch !== undefined && inferredLaunch > 0) {
          if (c.kind === "SPACE_LAUNCH_CADENCE_PROOF" && c.unit === "MONEY" && sched.totalLaunches !== undefined && sched.avgLaunchPrice !== undefined) {
            if (Math.abs(inferredLaunch - sched.totalLaunches * sched.avgLaunchPrice) <= tightMoneyRel(inferredLaunch)) return true;
          }
          if (c.kind === "SPACE_ORDERS_BTB_PROOF" && sched.newOrders !== undefined) {
            if (Math.abs(c.actualValue - sched.newOrders / inferredLaunch) <= ratioCascTol) return true;
          }
        }
        if (c.kind === "SPACE_ORDERS_BTB_PROOF" && sched.newOrders !== undefined) {
          if (Math.abs(c.actualValue - sched.newOrders / revFail.expectedValue) <= ratioCascTol) return true;
        }
        if (c.kind === "SPACE_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "SPACE_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "SPACE_RD_INTENSITY_PROOF" && sched.rdExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.rdExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "SPACE_EBITDA_BRIDGE_PROOF" && c.unit === "PCT") {
          if (sched.operatingIncome !== undefined && Math.abs(c.actualValue - (sched.operatingIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.adjEbitda !== undefined && Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "SPACE_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalCapex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalCapex) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        // RT107-14: When Backlog Revenue Recognized is omitted, Total Revenue typo cascades into Backlog Rollforward!
        if (c.kind === "SPACE_BACKLOG_ROLLFORWARD_PROOF" && sched.backlogRevRecognized === undefined && sched.begBacklog !== undefined && sched.newOrders !== undefined) {
          const expEndBlTot = sched.begBacklog + sched.newOrders - revFail.expectedValue + (sched.backlogFxAdj ?? 0);
          if (Math.abs(c.actualValue - expEndBlTot) <= tightMoneyRel(expEndBlTot)) return true;
          if (inferredLaunch !== undefined && inferredLaunch > 0) {
            const expEndBlLaunch = sched.begBacklog + sched.newOrders - inferredLaunch + (sched.backlogFxAdj ?? 0);
            if (Math.abs(c.actualValue - expEndBlLaunch) <= tightMoneyRel(expEndBlLaunch)) return true;
          }
        }
      }
      if (gpFail && typeof gpFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "SPACE_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
      }
      if (ebFail && typeof ebFail.expectedValue === "number" && ebFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "SPACE_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
          // RT107-11: Single typo in Operating Income breaks both OP_MARGIN_PCT and EBITDA Bridge!
          if (/Operating\s*\(EBIT\)\s*Margin/i.test(c.title) && sched.adjEbitda !== undefined) {
            const inferredOpInc = sched.adjEbitda - Math.abs(sched.depreciationAmort ?? 0) - (sched.ebitdaAdjustments ?? 0);
            if (Math.abs(c.actualValue - (inferredOpInc / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        // RT107-20: Guard against Net-Income-basis FCF conversion check when EBITDA bridge fails!
        if (c.kind === "SPACE_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined && !/net\s+income|\bni\b/i.test(c.title)) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "SPACE_LEVERAGE_PROOF" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
      }
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "SPACE_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (capexFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "SPACE_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
        }
        if (c.kind === "SPACE_FCF_CONV_PROOF" && c.unit === "PCT" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (expFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actualValue - (expFcf / sched.adjNetIncome) * 100) <= pctCascTol) return true;
        }
      }
      if (fcfFail && typeof fcfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "SPACE_FCF_CONV_PROOF" && c.unit === "PCT") {
          if (sched.adjEbitda && sched.adjEbitda > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
          if (sched.adjNetIncome && sched.adjNetIncome > 0 && Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjNetIncome) * 100) <= pctCascTol) return true;
        }
      }
      if (c.kind === "SPACE_LEVERAGE_PROOF" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
      }
      return false;
    };
    const distinctSpaceFails = spFails.filter((c) => !isCascadingSpaceDerived(c));
    const spaceScore = Math.max(0, Math.round(100 - distinctSpaceFails.length * 25 - spaceAudit.warningCount * 8));
    const sTags: string[] = [];
    const sCcy = spaceAudit.metrics.currency;
    if (spaceAudit.metrics.latestTotalRevenue !== undefined) sTags.push(`Rev ${formatSpaceMoney(spaceAudit.metrics.latestTotalRevenue, sCcy)}`);
    if (spaceAudit.metrics.latestEndSatellites !== undefined) sTags.push(`Sats ${Math.round(spaceAudit.metrics.latestEndSatellites).toLocaleString("en-US")}`);
    if (spaceAudit.metrics.latestEndBacklog !== undefined) sTags.push(`Backlog ${formatSpaceMoney(spaceAudit.metrics.latestEndBacklog, sCcy)}`);
    if (spaceAudit.metrics.latestAdjEbitdaMarginPct !== undefined) sTags.push(`EBITDA ${spaceAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    pillars.push({
      id: "SPACE_SATELLITES_GEOSPATIAL",
      name: "Space, Satellites & Geospatial Infra",
      status: spaceAudit.overallStatus,
      score: spaceScore,
      weight: 1,
      passCount: spaceAudit.passCount,
      warningCount: spaceAudit.warningCount,
      failCount: spaceAudit.failCount,
      headline: `${spaceAudit.metrics.subsectorLabel} (${spaceAudit.metrics.periodCount} periods${sTags.length > 0 ? ` · ${sTags.join(" · ")}` : ""}): ${spaceAudit.passCount} Pass · ${spaceAudit.warningCount} Warn · ${spaceAudit.failCount} Fail`,
    });
    for (const c of spaceAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingSpaceDerived(c);
        pushFlag("SPACE_SATELLITES_GEOSPATIAL", "Space, Satellites & Geospatial Infra", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("SPACE_SATELLITES_GEOSPATIAL", "Space, Satellites & Geospatial Infra", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "SPACE_SATELLITES_GEOSPATIAL",
      name: "Space, Satellites & Geospatial Infra",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Satellite Constellation, Orbital Launch, Funded/Unfunded Space Backlog or Geospatial Analytics schedule detected.",
    });
  }

  // ── Pillar 89: Institutional Cybersecurity, Zero-Trust Identity, Cloud Security & Enterprise Observability Infrastructure (Weight 1 — v11.8.0: 4×2% + 92×1% = 100% EXACT!) ──
  const cyberAudit = runCybersecurityObservabilityAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel },
    { materiality: safeMateriality },
  );
  if (cyberAudit.overallStatus !== "INCOMPLETE") {
    for (const w of cyberAudit.warnings) addWarning(w);
    const cyFails = cyberAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingCyberDerived = (c: (typeof cyberAudit.checks)[number]): boolean => {
      if (c.kind === "CYBER_DOMAIN_PROOF" || c.kind === "CYBER_EVAL_ERROR") return false;
      const samePerFails = cyFails.filter((o) => o.sheetName === c.sheetName && o.period === c.period && o.id !== c.id);
      const sched = cyberAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const schedScale = sched.moneyScale ?? 1;
      // RT108-21: Align cascade money tolerance with engine moneyTol (including schedScale * 0.6 when safeMateriality !== 0)!
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, schedScale * 0.6, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.25;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;

      const revFail = samePerFails.find((o) => o.kind === "CYBER_REV_MIX_PROOF" && o.unit === "MONEY");
      const netNewFail = samePerFails.find((o) => o.kind === "CYBER_ARR_ROLLFORWARD_PROOF" && /Net New ARR Component/i.test(o.title));
      const arrRfFail = samePerFails.find((o) => o.kind === "CYBER_ARR_ROLLFORWARD_PROOF" && /ARR\) Rollforward/i.test(o.title));
      const arrCarryFail = samePerFails.find((o) => o.kind === "CYBER_ARR_CARRYFORWARD_PROOF");
      const defChgFail = samePerFails.find((o) => o.kind === "CYBER_BILLINGS_DEFERRED_PROOF" && /Change in Deferred/i.test(o.title));
      const rpoSplitFail = samePerFails.find((o) => o.kind === "CYBER_RPO_SPLIT_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "CYBER_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const smPctFail = samePerFails.find((o) => o.kind === "CYBER_OPEX_RATIO_PROOF" && /S&M %/i.test(o.title));
      const ngOpFail = samePerFails.find((o) => o.kind === "CYBER_NONGAAP_BRIDGE_PROOF" && o.unit === "MONEY");
      const sbcPctFail = samePerFails.find((o) => o.kind === "CYBER_SBC_INTENSITY_PROOF");
      const fcfFail = samePerFails.find((o) => o.kind === "CYBER_FCF_MARGIN_PROOF" && o.unit === "MONEY");
      const fcfMarginFail = samePerFails.find((o) => o.kind === "CYBER_FCF_MARGIN_PROOF" && /Free Cash Flow \(FCF\) Margin/i.test(o.title));
      const ngOpMarginFail = samePerFails.find((o) => o.kind === "CYBER_NONGAAP_BRIDGE_PROOF" && o.unit === "PCT");
      const ndFail = samePerFails.find((o) => o.kind === "CYBER_NET_CASH_DEBT_PROOF" && o.unit === "MONEY");

      // Strict ARR carryforward cascades (prior Ending ARR OR same-period Beginning ARR typo!)
      if (c.kind === "CYBER_ARR_CARRYFORWARD_PROOF") {
        const prevSched = cyberAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevMatches = cyFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              o.kind === "CYBER_ARR_ROLLFORWARD_PROOF" &&
              /ARR\) Rollforward/i.test(o.title) &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= tightMoneyRel(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        if (arrRfFail && sched.endArr !== undefined && typeof c.expectedValue === "number") {
          const delta = sched.netNewArr ?? (sched.newLogoArr ?? 0) + (sched.expansionArr ?? 0) - Math.abs(sched.churnContractionArr ?? 0);
          const inferredBeg = sched.endArr - delta;
          if (Math.abs(c.expectedValue - inferredBeg) <= tightMoneyRel(inferredBeg)) return true;
        }
      }
      // RT108-04: Single typo in Beginning ARR cascades into ARR YoY Growth %, NRR % & GRR %!
      const inferredTrueBegArr =
        arrRfFail && sched.endArr !== undefined
          ? sched.endArr - (sched.netNewArr ?? (sched.newLogoArr ?? 0) + (sched.expansionArr ?? 0) - Math.abs(sched.churnContractionArr ?? 0))
          : arrCarryFail && typeof arrCarryFail.expectedValue === "number"
            ? arrCarryFail.expectedValue
            : undefined;
      if (inferredTrueBegArr !== undefined && inferredTrueBegArr > 0 && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_ARR_ROLLFORWARD_PROOF" && c.unit === "PCT" && sched.endArr !== undefined) {
          if (Math.abs(c.actualValue - ((sched.endArr - inferredTrueBegArr) / inferredTrueBegArr) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "CYBER_NRR_GRR_PROOF") {
          if (/NRR/i.test(c.title) && sched.expansionArr !== undefined && sched.churnContractionArr !== undefined) {
            const expNrr = ((inferredTrueBegArr + sched.expansionArr - Math.abs(sched.churnContractionArr)) / inferredTrueBegArr) * 100;
            if (Math.abs(c.actualValue - expNrr) <= pctCascTol) return true;
          }
          if (/GRR/i.test(c.title) && sched.churnContractionArr !== undefined) {
            const expGrr = ((inferredTrueBegArr - Math.abs(sched.churnContractionArr)) / inferredTrueBegArr) * 100;
            if (Math.abs(c.actualValue - expGrr) <= pctCascTol) return true;
          }
        }
      }
      // RT108-04: Single typo in Expansion ARR or Churn ARR breaks Net New ARR Bridge AND cascades into NRR % / GRR %!
      if (netNewFail && sched.netNewArr !== undefined && sched.begArr && sched.begArr > 0 && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_NRR_GRR_PROOF" && /NRR/i.test(c.title)) {
          // Single typo in Expansion ARR -> true Expansion = netNewArr - newLogoArr + |churn|
          if (sched.newLogoArr !== undefined && sched.churnContractionArr !== undefined) {
            const inferredExp = sched.netNewArr - sched.newLogoArr + Math.abs(sched.churnContractionArr);
            const expNrrFromExp = ((sched.begArr + inferredExp - Math.abs(sched.churnContractionArr)) / sched.begArr) * 100;
            if (Math.abs(c.actualValue - expNrrFromExp) <= pctCascTol) return true;
          }
          // Single typo in Churn ARR -> true |Churn| = newLogoArr + expansionArr - netNewArr
          if (sched.newLogoArr !== undefined && sched.expansionArr !== undefined) {
            const inferredChurn = sched.newLogoArr + sched.expansionArr - sched.netNewArr;
            if (inferredChurn >= 0) {
              const expNrrFromChurn = ((sched.begArr + sched.expansionArr - inferredChurn) / sched.begArr) * 100;
              if (Math.abs(c.actualValue - expNrrFromChurn) <= pctCascTol) return true;
            }
          }
        }
        if (c.kind === "CYBER_NRR_GRR_PROOF" && /GRR/i.test(c.title) && sched.newLogoArr !== undefined && sched.expansionArr !== undefined) {
          const inferredChurn = sched.newLogoArr + sched.expansionArr - sched.netNewArr;
          if (inferredChurn >= 0) {
            const expGrr = ((sched.begArr - inferredChurn) / sched.begArr) * 100;
            if (Math.abs(c.actualValue - expGrr) <= pctCascTol) return true;
          }
        }
      }
      if (c.kind === "CYBER_ARR_ROLLFORWARD_PROOF" && /ARR\) Rollforward/i.test(c.title) && netNewFail && typeof netNewFail.expectedValue === "number" && sched.begArr !== undefined && typeof c.actualValue === "number") {
        const expEnd = sched.begArr + netNewFail.expectedValue;
        if (Math.abs(c.actualValue - expEnd) <= tightMoneyRel(expEnd)) return true;
      }
      if (c.kind === "CYBER_OPEX_RATIO_PROOF" && c.unit === "RATIO" && typeof c.actualValue === "number") {
        if (netNewFail && typeof netNewFail.expectedValue === "number" && sched.smExpense && Math.abs(sched.smExpense) > 0) {
          if (Math.abs(c.actualValue - netNewFail.expectedValue / Math.abs(sched.smExpense)) <= ratioCascTol) return true;
        }
        // RT108-04: Formula-driven Net New ARR (from New Logo typo) breaks ARR Rollforward AND Magic Number!
        if (arrRfFail && sched.begArr !== undefined && sched.endArr !== undefined && sched.smExpense && Math.abs(sched.smExpense) > 0) {
          const inferredNetNew = sched.endArr - sched.begArr;
          if (Math.abs(c.actualValue - inferredNetNew / Math.abs(sched.smExpense)) <= ratioCascTol) return true;
        }
        // RT108-04: Single typo in S&M Expense breaks S&M % of Rev AND Magic Number!
        if (smPctFail && sched.smPctRev !== undefined && sched.smPctRev > 0 && sched.totalRevenue && sched.totalRevenue > 0) {
          const inferredSm = (sched.smPctRev / 100) * sched.totalRevenue;
          const effNetNew = sched.netNewArr ?? (sched.begArr !== undefined && sched.endArr !== undefined ? sched.endArr - sched.begArr : undefined);
          if (inferredSm > 0 && effNetNew !== undefined && Math.abs(c.actualValue - effNetNew / inferredSm) <= ratioCascTol) return true;
        }
      }
      if (arrRfFail && typeof arrRfFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_ARR_ROLLFORWARD_PROOF" && c.unit === "PCT" && sched.begArr && sched.begArr > 0) {
          if (Math.abs(c.actualValue - ((arrRfFail.expectedValue - sched.begArr) / sched.begArr) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "CYBER_LARGE_CUST_ARR_PROOF" && sched.enterpriseCustomers !== undefined && sched.avgArrPerCustomer !== undefined) {
          if (Math.abs(arrRfFail.expectedValue - sched.enterpriseCustomers * sched.avgArrPerCustomer) <= tightMoneyRel(arrRfFail.expectedValue)) return true;
        }
      }
      if (defChgFail && typeof defChgFail.expectedValue === "number" && c.kind === "CYBER_BILLINGS_DEFERRED_PROOF" && /Calculated Billings/i.test(c.title) && sched.totalRevenue !== undefined && typeof c.actualValue === "number") {
        const expBill = sched.totalRevenue + defChgFail.expectedValue;
        if (Math.abs(c.actualValue - expBill) <= tightMoneyRel(expBill)) return true;
      }
      if (rpoSplitFail && typeof rpoSplitFail.expectedValue === "number" && rpoSplitFail.expectedValue > 0 && c.kind === "CYBER_RPO_SPLIT_PROOF" && c.unit === "PCT" && typeof c.actualValue === "number") {
        if (sched.currentRpo !== undefined && Math.abs(c.actualValue - (sched.currentRpo / rpoSplitFail.expectedValue) * 100) <= pctCascTol) return true;
        // RT108-04: Single typo in Current RPO (cRPO) breaks both RPO Split and cRPO Share %!
        if (sched.totalRpo && sched.totalRpo > 0 && sched.nonCurrentRpo !== undefined) {
          const inferredCrpo = sched.totalRpo - sched.nonCurrentRpo;
          if (inferredCrpo >= 0 && Math.abs(c.actualValue - (inferredCrpo / sched.totalRpo) * 100) <= pctCascTol) return true;
        }
      }
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_REV_MIX_PROOF" && c.unit === "PCT") {
          if (sched.subscriptionRevenue !== undefined && Math.abs(c.actualValue - (sched.subscriptionRevenue / revFail.expectedValue) * 100) <= pctCascTol) return true;
          // RT108-04: Single typo in Subscription Revenue breaks both Revenue Mix Cross-Foot and Sub Mix %!
          if (sched.totalRevenue && sched.totalRevenue > 0) {
            const inferredSub = sched.totalRevenue - (sched.productApplianceRevenue ?? 0) - (sched.supportServicesRevenue ?? 0);
            if (inferredSub >= 0 && Math.abs(c.actualValue - (inferredSub / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        if (c.kind === "CYBER_BILLINGS_DEFERRED_PROOF" && /Calculated Billings/i.test(c.title) && sched.changeDeferredRev !== undefined) {
          const expBill = revFail.expectedValue + sched.changeDeferredRev;
          if (Math.abs(c.actualValue - expBill) <= tightMoneyRel(expBill)) return true;
        }
        if (c.kind === "CYBER_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.cogs !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.cogs);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "CYBER_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        // RT108-05: Gate R&D vs S&M explicitly by c.title so independent S&M error is NEVER masked by R&D ratio!
        if (c.kind === "CYBER_OPEX_RATIO_PROOF" && c.unit === "PCT") {
          if (/R&D/i.test(c.title) && sched.rdExpense !== undefined && Math.abs(c.actualValue - (Math.abs(sched.rdExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (/S&M/i.test(c.title) && sched.smExpense !== undefined && Math.abs(c.actualValue - (Math.abs(sched.smExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "CYBER_NONGAAP_BRIDGE_PROOF" && c.unit === "PCT" && sched.nonGaapOpIncome !== undefined) {
          if (Math.abs(c.actualValue - (sched.nonGaapOpIncome / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "CYBER_SBC_INTENSITY_PROOF" && sched.sbcExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.sbcExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "CYBER_FCF_MARGIN_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (/FCF ex-SBC/i.test(c.title) && sched.sbcExpense !== undefined) {
            if (Math.abs(c.actualValue - ((sched.freeCashFlow - Math.abs(sched.sbcExpense)) / revFail.expectedValue) * 100) <= pctCascTol) return true;
          } else if (Math.abs(c.actualValue - (sched.freeCashFlow / revFail.expectedValue) * 100) <= pctCascTol) {
            return true;
          }
        }
      }
      if (gpFail && typeof gpFail.expectedValue === "number" && c.kind === "CYBER_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
      }
      // RT108-04: Single typo in SBC Expense breaks Non-GAAP OpInc Bridge AND cascades into SBC % of Rev & FCF ex-SBC Margin %!
      if (ngOpFail && typeof ngOpFail.expectedValue === "number" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_NONGAAP_BRIDGE_PROOF" && c.unit === "PCT") {
          if (Math.abs(c.actualValue - (ngOpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (sched.nonGaapOpIncome !== undefined && sched.gaapOpIncome !== undefined) {
          const inferredSbc = sched.nonGaapOpIncome - sched.gaapOpIncome - (sched.nonGaapAdj ?? 0);
          if (inferredSbc >= 0) {
            if (c.kind === "CYBER_SBC_INTENSITY_PROOF" && Math.abs(c.actualValue - (inferredSbc / sched.totalRevenue) * 100) <= pctCascTol) return true;
            if (c.kind === "CYBER_FCF_MARGIN_PROOF" && /FCF ex-SBC/i.test(c.title) && sched.freeCashFlow !== undefined) {
              if (Math.abs(c.actualValue - ((sched.freeCashFlow - inferredSbc) / sched.totalRevenue) * 100) <= pctCascTol) return true;
            }
          }
        }
      }
      if (sbcPctFail && c.kind === "CYBER_FCF_MARGIN_PROOF" && /FCF ex-SBC/i.test(c.title) && sched.sbcPctRev !== undefined && sched.freeCashFlow !== undefined && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        const inferredSbc = (sched.sbcPctRev / 100) * sched.totalRevenue;
        if (Math.abs(c.actualValue - ((sched.freeCashFlow - inferredSbc) / sched.totalRevenue) * 100) <= pctCascTol) return true;
      }
      if (fcfFail && typeof fcfFail.expectedValue === "number" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "CYBER_FCF_MARGIN_PROOF" && c.unit === "PCT") {
          if (/FCF ex-SBC/i.test(c.title) && sched.sbcExpense !== undefined) {
            if (Math.abs(c.actualValue - ((fcfFail.expectedValue - Math.abs(sched.sbcExpense)) / sched.totalRevenue) * 100) <= pctCascTol) return true;
          } else if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) {
            return true;
          }
        }
        // RT108-04: Single typo in FCF with formula-driven FCF Margin % cascades directly into Rule of 40 (FCF Margin)!
        if (c.kind === "CYBER_RULE_OF_40_PROOF" && /FCF Margin/i.test(c.title)) {
          const g = sched.revenueGrowthPct ?? sched.arrGrowthPct;
          if (g !== undefined && Math.abs(c.actualValue - (g + (fcfFail.expectedValue / sched.totalRevenue) * 100)) <= pctCascTol) return true;
        }
      }
      // RT108-05: Gate Rule of 40 cascade strictly on matching profit-margin basis in c.title!
      if (c.kind === "CYBER_RULE_OF_40_PROOF" && typeof c.actualValue === "number") {
        const g = sched.revenueGrowthPct ?? sched.arrGrowthPct;
        if (g !== undefined) {
          if (/FCF Margin/i.test(c.title) && fcfMarginFail && typeof fcfMarginFail.expectedValue === "number" && Math.abs(c.actualValue - (g + fcfMarginFail.expectedValue)) <= pctCascTol) return true;
          if (/Non-GAAP Op Margin/i.test(c.title) && ngOpMarginFail && typeof ngOpMarginFail.expectedValue === "number" && Math.abs(c.actualValue - (g + ngOpMarginFail.expectedValue)) <= pctCascTol) return true;
        }
      }
      if (c.kind === "CYBER_NET_CASH_DEBT_PROOF" && c.unit === "RATIO" && ndFail && typeof ndFail.expectedValue === "number" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
      }
      return false;
    };
    const distinctCyberFails = cyFails.filter((c) => !isCascadingCyberDerived(c));
    const cyberScore = Math.max(0, Math.round(100 - distinctCyberFails.length * 25 - cyberAudit.warningCount * 8));
    const cTags: string[] = [];
    const cCcy = cyberAudit.metrics.currency;
    if (cyberAudit.metrics.latestTotalRevenue !== undefined) cTags.push(`Rev ${formatCyberMoney(cyberAudit.metrics.latestTotalRevenue, cCcy)}`);
    if (cyberAudit.metrics.latestEndArr !== undefined) cTags.push(`ARR ${formatCyberMoney(cyberAudit.metrics.latestEndArr, cCcy)}`);
    if (cyberAudit.metrics.latestNrrPct !== undefined) cTags.push(`NRR ${cyberAudit.metrics.latestNrrPct.toFixed(1)}%`);
    if (cyberAudit.metrics.latestRuleOf40Pct !== undefined) cTags.push(`R40 ${cyberAudit.metrics.latestRuleOf40Pct.toFixed(1)}%`);
    pillars.push({
      id: "CYBERSECURITY_OBSERVABILITY",
      name: "Cybersecurity, Identity & Observability",
      status: cyberAudit.overallStatus,
      score: cyberScore,
      weight: 1,
      passCount: cyberAudit.passCount,
      warningCount: cyberAudit.warningCount,
      failCount: cyberAudit.failCount,
      headline: `${cyberAudit.metrics.subsectorLabel} (${cyberAudit.metrics.periodCount} periods${cTags.length > 0 ? ` · ${cTags.join(" · ")}` : ""}): ${cyberAudit.passCount} Pass · ${cyberAudit.warningCount} Warn · ${cyberAudit.failCount} Fail`,
    });
    for (const c of cyberAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingCyberDerived(c);
        pushFlag("CYBERSECURITY_OBSERVABILITY", "Cybersecurity, Identity & Observability", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CYBERSECURITY_OBSERVABILITY", "Cybersecurity, Identity & Observability", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CYBERSECURITY_OBSERVABILITY",
      name: "Cybersecurity, Identity & Observability",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Cybersecurity, Zero-Trust Identity, Cloud Security (CNAPP/SIEM) or Enterprise Observability schedule detected.",
    });
  }

  // ── Pillar 90: Institutional Luxury Hotels, Cruise Lines, Casino Resorts & Timeshare (Weight 1 — v11.9.0: 3×2% + 94×1% = 100% EXACT!) ──
  const hospAudit = runHospitalityCruiseResortsAudit(
    {
      xlsxModel: input.xlsxModel,
      pdfDoc: input.pdfModel,
      sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName,
    },
    { materiality: safeMateriality },
  );
  if (hospAudit.overallStatus !== "INCOMPLETE") {
    for (const w of hospAudit.warnings) addWarning(w);
    const hFails = hospAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingHospDerived = (c: (typeof hospAudit.checks)[number]): boolean => {
      if (c.kind === "HOSP_DOMAIN_PROOF" || c.kind === "HOSP_EVAL_ERROR") return false;
      const samePerFails = hFails.filter((o) => o.sheetName === c.sheetName && o.period === c.period && o.id !== c.id);
      const sched = hospAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const schedScale = sched.moneyScale ?? 1;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, schedScale * 0.6, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.25;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;
      const rateCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(0.05, Math.abs(v) * 0.003));
      const cntCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(1.0, Math.abs(v) * 0.002));

      const revFail = samePerFails.find((o) => o.kind === "HOSP_REV_MIX_PROOF" && o.unit === "MONEY");
      const revparRateFail = samePerFails.find((o) => o.kind === "HOSP_REVPAR_PROOF" && o.unit === "RATE");
      const cruiseOccFail = samePerFails.find((o) => o.kind === "HOSP_CRUISE_YIELD_PROOF" && o.unit === "PCT");
      const ggrFail = samePerFails.find((o) => o.kind === "HOSP_CASINO_HOLD_PROOF" && /GGR\)/i.test(o.title));
      const tableWinFail = samePerFails.find((o) => o.kind === "HOSP_CASINO_HOLD_PROOF" && /= Table Win Proof/i.test(o.title));
      const slotWinFail = samePerFails.find((o) => o.kind === "HOSP_CASINO_HOLD_PROOF" && /= Slot Win Proof/i.test(o.title));
      const vpgFail = samePerFails.find((o) => o.kind === "HOSP_TIMESHARE_VPG_PROOF" && o.unit === "RATE");
      const roomsRfFail = samePerFails.find((o) => o.kind === "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF" && o.unit === "COUNT");
      const gpFail = samePerFails.find((o) => o.kind === "HOSP_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebFail = samePerFails.find((o) => o.kind === "HOSP_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "HOSP_CAPEX_SPLIT_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "HOSP_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "HOSP_NET_DEBT_PROOF" && o.unit === "MONEY");

      if (c.kind === "HOSP_SYSTEM_ROOMS_CARRYFORWARD_PROOF") {
        const prevSched = hospAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevMatches = hFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              o.kind === "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF" &&
              o.unit === "COUNT" &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= cntCascTol(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        if (roomsRfFail && sched.endSystemRooms !== undefined && typeof c.expectedValue === "number") {
          const inferredBeg = sched.endSystemRooms - (sched.roomsAdded ?? 0) + Math.abs(sched.roomsDeleted ?? 0);
          if (Math.abs(c.expectedValue - inferredBeg) <= cntCascTol(inferredBeg)) return true;
        }
      }
      if (c.kind === "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF" && c.unit === "PCT" && roomsRfFail && typeof roomsRfFail.expectedValue === "number" && sched.begSystemRooms && sched.begSystemRooms > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ((roomsRfFail.expectedValue - sched.begSystemRooms) / sched.begSystemRooms) * 100) <= pctCascTol) return true;
        if (sched.endSystemRooms !== undefined) {
          const inferredBeg = sched.endSystemRooms - (sched.roomsAdded ?? 0) + Math.abs(sched.roomsDeleted ?? 0);
          if (inferredBeg > 0 && Math.abs(c.actualValue - ((sched.endSystemRooms - inferredBeg) / inferredBeg) * 100) <= pctCascTol) return true;
        }
      }
      if (c.kind === "HOSP_REVPAR_PROOF" && c.unit === "MONEY" && revparRateFail && typeof revparRateFail.expectedValue === "number" && sched.availRoomNights !== undefined && typeof c.actualValue === "number") {
        const expRoomRev = revparRateFail.expectedValue * sched.availRoomNights;
        if (Math.abs(c.actualValue - expRoomRev) <= tightMoneyRel(expRoomRev)) return true;
      }
      if (c.kind === "HOSP_REVPAR_PROOF" && c.unit === "RATE" && cruiseOccFail && typeof cruiseOccFail.expectedValue === "number" && sched.adr !== undefined && typeof c.actualValue === "number") {
        const expRp = (cruiseOccFail.expectedValue / 100) * sched.adr;
        if (Math.abs(c.actualValue - expRp) <= rateCascTol(expRp)) return true;
      }
      // RT109-07: Single typo in ALBD or PCD breaks Cruise Occupancy % AND Cruise Yield per ALBD/PCD!
      if (c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "RATE" && cruiseOccFail && sched.totalRevenue !== undefined && sched.occupancyPct && sched.occupancyPct > 0 && typeof c.actualValue === "number") {
        const isPerPcd = /per\s+PCD/i.test(c.title);
        const trueDenom = isPerPcd
          ? sched.albd !== undefined
            ? sched.albd * (sched.occupancyPct / 100)
            : undefined
          : sched.pcd !== undefined
            ? sched.pcd / (sched.occupancyPct / 100)
            : undefined;
        if (trueDenom && trueDenom > 0) {
          const expY = sched.totalRevenue / trueDenom;
          if (Math.abs(c.actualValue - expY) <= rateCascTol(expY)) return true;
        }
      }
      if (c.kind === "HOSP_CASINO_HOLD_PROOF" && /GGR\)/i.test(c.title) && typeof c.actualValue === "number") {
        if (tableWinFail && typeof tableWinFail.expectedValue === "number" && sched.slotWin !== undefined && Math.abs(c.actualValue - (tableWinFail.expectedValue + sched.slotWin)) <= tightMoneyRel(c.actualValue)) return true;
        if (slotWinFail && typeof slotWinFail.expectedValue === "number" && sched.tableWin !== undefined && Math.abs(c.actualValue - (sched.tableWin + slotWinFail.expectedValue)) <= tightMoneyRel(c.actualValue)) return true;
      }
      if (c.kind === "HOSP_CASINO_HOLD_PROOF" && /Net Gaming Revenue/i.test(c.title) && ggrFail && typeof ggrFail.expectedValue === "number" && sched.promoAllowances !== undefined && typeof c.actualValue === "number") {
        const expNgr = ggrFail.expectedValue - Math.abs(sched.promoAllowances);
        if (Math.abs(c.actualValue - expNgr) <= tightMoneyRel(expNgr)) return true;
      }
      if (c.kind === "HOSP_TIMESHARE_VPG_PROOF" && c.unit === "MONEY" && vpgFail && typeof vpgFail.expectedValue === "number" && sched.tours !== undefined && typeof c.actualValue === "number") {
        const expVoi = vpgFail.expectedValue * sched.tours;
        if (Math.abs(c.actualValue - expVoi) <= tightMoneyRel(expVoi)) return true;
      }
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "HOSP_REV_MIX_PROOF" && c.unit === "PCT") {
          if (sched.coreRoomsTicketGamingRev !== undefined && Math.abs(c.actualValue - (sched.coreRoomsTicketGamingRev / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.totalRevenue && sched.totalRevenue > 0) {
            const inferredCore = sched.totalRevenue - (sched.fbOnboardMgmtRev ?? 0) - (sched.otherResortRev ?? 0);
            if (inferredCore >= 0 && Math.abs(c.actualValue - (inferredCore / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        // RT109-07: Single typo in Rooms Revenue breaks Revenue Mix AND RevPAR × Available Room Nights!
        if (c.kind === "HOSP_REVPAR_PROOF" && c.unit === "MONEY" && sched.totalRevenue !== undefined && sched.revpar !== undefined && sched.availRoomNights !== undefined) {
          const inferredCore = sched.totalRevenue - (sched.fbOnboardMgmtRev ?? 0) - (sched.otherResortRev ?? 0);
          const expRoomRev = sched.revpar * sched.availRoomNights;
          if (inferredCore >= 0 && Math.abs(inferredCore - expRoomRev) <= tightMoneyRel(expRoomRev)) return true;
        }
        if (c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "RATE") {
          const denom = /per\s+PCD/i.test(c.title) ? sched.pcd : sched.albd;
          if (denom && denom > 0) {
            const expY = revFail.expectedValue / denom;
            if (Math.abs(c.actualValue - expY) <= rateCascTol(expY)) return true;
          }
        }
        if (c.kind === "HOSP_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.propertyOpex !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.propertyOpex);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "HOSP_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfitNoi !== undefined) {
          if (Math.abs(c.actualValue - (sched.grossProfitNoi / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalCapex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalCapex) / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_DEPOSIT_LIQUIDITY_PROOF" && c.unit === "PCT" && sched.customerDeposits !== undefined) {
          if (Math.abs(c.actualValue - (sched.customerDeposits / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      if (gpFail && typeof gpFail.expectedValue === "number" && c.kind === "HOSP_GROSS_MARGIN_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
      }
      if (ebFail && typeof ebFail.expectedValue === "number" && ebFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "HOSP_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        if (c.kind === "HOSP_INTEREST_COVERAGE_PROOF" && sched.interestExpense && Math.abs(sched.interestExpense) > 0) {
          if (Math.abs(c.actualValue - ebFail.expectedValue / Math.abs(sched.interestExpense)) <= ratioCascTol) return true;
        }
      }
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "HOSP_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (capexFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "HOSP_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
        }
        if (c.kind === "HOSP_FCF_CONV_PROOF" && c.unit === "PCT" && sched.operatingCashFlow !== undefined && sched.adjEbitda && sched.adjEbitda > 0) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - (expFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      if (fcfFail && typeof fcfFail.expectedValue === "number" && c.kind === "HOSP_FCF_CONV_PROOF" && c.unit === "PCT" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
      }
      if (ndFail && typeof ndFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "HOSP_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        // Single typo in Unrestricted Cash breaks both Net Debt and Total Liquidity!
        if (c.kind === "HOSP_DEPOSIT_LIQUIDITY_PROOF" && c.unit === "MONEY" && sched.totalDebt !== undefined && sched.netDebt !== undefined && sched.undrawnRevolver !== undefined) {
          const inferredCash = sched.totalDebt - sched.netDebt;
          if (inferredCash >= 0 && Math.abs(c.actualValue - (inferredCash + sched.undrawnRevolver)) <= tightMoneyRel(c.actualValue)) return true;
        }
      }
      return false;
    };
    const distinctHospFails = hFails.filter((c) => !isCascadingHospDerived(c));
    const hospScore = Math.max(0, Math.round(100 - distinctHospFails.length * 25 - hospAudit.warningCount * 8));
    const hTags: string[] = [];
    const hCcy = hospAudit.metrics.currency;
    if (hospAudit.metrics.latestTotalRevenue !== undefined) hTags.push(`Rev ${formatHospMoney(hospAudit.metrics.latestTotalRevenue, hCcy)}`);
    if (hospAudit.metrics.latestRevpar !== undefined) hTags.push(`RevPAR ${formatHospMoney(hospAudit.metrics.latestRevpar, hCcy)}`);
    if (hospAudit.metrics.latestNetYieldPerAlbd !== undefined) hTags.push(`Yield ${formatHospMoney(hospAudit.metrics.latestNetYieldPerAlbd, hCcy)}`);
    if (hospAudit.metrics.latestAdjEbitdaMarginPct !== undefined) hTags.push(`EBITDA ${hospAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    pillars.push({
      id: "HOSPITALITY_CRUISE_RESORTS",
      name: "Hospitality, Cruise & Casino Resorts",
      status: hospAudit.overallStatus,
      score: hospScore,
      weight: 1,
      passCount: hospAudit.passCount,
      warningCount: hospAudit.warningCount,
      failCount: hospAudit.failCount,
      headline: `${hospAudit.metrics.subsectorLabel} (${hospAudit.metrics.periodCount} periods${hTags.length > 0 ? ` · ${hTags.join(" · ")}` : ""}): ${hospAudit.passCount} Pass · ${hospAudit.warningCount} Warn · ${hospAudit.failCount} Fail`,
    });
    for (const c of hospAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingHospDerived(c);
        pushFlag("HOSPITALITY_CRUISE_RESORTS", "Hospitality, Cruise & Casino Resorts", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("HOSPITALITY_CRUISE_RESORTS", "Hospitality, Cruise & Casino Resorts", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "HOSPITALITY_CRUISE_RESORTS",
      name: "Hospitality, Cruise & Casino Resorts",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Luxury Hotel, Cruise Line, Integrated Casino Resort or Timeshare/VOI schedule detected.",
    });
  }

  // ── Pillar 91: Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals (Weight 1 — v12.0.0: 2×2% + 96×1% = 100% EXACT!) ──
  const railAudit = runRailcarIntermodalTerminalsAudit(
    {
      xlsxModel: input.xlsxModel,
      pdfDoc: input.pdfModel,
      sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName,
    },
    { materiality: safeMateriality },
  );
  if (railAudit.overallStatus !== "INCOMPLETE") {
    for (const w of railAudit.warnings) addWarning(w);
    const rFails = railAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingRailDerived = (c: (typeof railAudit.checks)[number]): boolean => {
      if (c.kind === "RAIL_DOMAIN_PROOF" || c.kind === "RAIL_EVAL_ERROR") return false;
      const samePerFails = rFails.filter((o) => o.sheetName === c.sheetName && o.period === c.period && o.id !== c.id);
      const sched = railAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const schedScale = sched.moneyScale ?? 1;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, schedScale * 0.6, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.25;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;
      const cntCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(1.0, Math.abs(v) * 0.002));

      const revFail = samePerFails.find((o) => o.kind === "RAIL_REV_MIX_PROOF" && o.unit === "MONEY");
      const fleetRfFail = samePerFails.find((o) => o.kind === "RAIL_FLEET_ROLLFORWARD_PROOF" && o.unit === "COUNT");
      const fleetUtilFail = samePerFails.find((o) => o.kind === "RAIL_FLEET_UTIL_PROOF" && o.unit === "PCT");
      const termUtilFail = samePerFails.find((o) => o.kind === "RAIL_TERMINAL_TEU_PROOF" && o.unit === "PCT");
      const backlogFail = samePerFails.find((o) => o.kind === "RAIL_BACKLOG_BOOK_TO_BILL_PROOF" && o.unit === "MONEY");
      const gpFail = samePerFails.find((o) => o.kind === "RAIL_MAINT_MARGIN_PROOF" && o.unit === "MONEY");
      const ebFail = samePerFails.find((o) => o.kind === "RAIL_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "RAIL_CAPEX_DISPOSITIONS_PROOF" && /Gross CapEx$/i.test(o.title));
      const netCapexFail = samePerFails.find((o) => o.kind === "RAIL_CAPEX_DISPOSITIONS_PROOF" && /Net CapEx$/i.test(o.title));
      const fcfFail = samePerFails.find((o) => o.kind === "RAIL_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "RAIL_NET_DEBT_PROOF" && o.unit === "MONEY");
      const ltvFail = samePerFails.find((o) => o.kind === "RAIL_FLEET_LTV_PROOF" && o.unit === "PCT");
      const dteFail = samePerFails.find((o) => o.kind === "RAIL_FLEET_LTV_PROOF" && o.unit === "RATIO");

      if (c.kind === "RAIL_FLEET_CARRYFORWARD_PROOF") {
        const prevSched = railAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevMatches = rFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              o.kind === "RAIL_FLEET_ROLLFORWARD_PROOF" &&
              o.unit === "COUNT" &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= cntCascTol(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        if (fleetRfFail && sched.endFleetUnits !== undefined && typeof c.expectedValue === "number") {
          const inferredBeg = sched.endFleetUnits - (sched.fleetAdded ?? 0) + Math.abs(sched.fleetDisposed ?? 0);
          if (Math.abs(c.expectedValue - inferredBeg) <= cntCascTol(inferredBeg)) return true;
        }
      }
      if (c.kind === "RAIL_FLEET_ROLLFORWARD_PROOF" && c.unit === "PCT" && fleetRfFail && typeof fleetRfFail.expectedValue === "number" && sched.begFleetUnits && sched.begFleetUnits > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ((fleetRfFail.expectedValue - sched.begFleetUnits) / sched.begFleetUnits) * 100) <= pctCascTol) return true;
      }
      if (c.kind === "RAIL_FLEET_UTIL_PROOF" && c.unit === "PCT" && fleetRfFail && typeof fleetRfFail.expectedValue === "number" && fleetRfFail.expectedValue > 0 && sched.onHireUnits !== undefined && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (sched.onHireUnits / fleetRfFail.expectedValue) * 100) <= pctCascTol) return true;
      }
      if (c.kind === "RAIL_FLEET_UTIL_PROOF" && c.unit === "MONEY" && fleetUtilFail && sched.endFleetUnits !== undefined && sched.fleetUtilPct !== undefined && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        const trueOnHire = sched.endFleetUnits * (sched.fleetUtilPct / 100);
        const expRev =
          sched.avgMonthlyLeaseRate !== undefined
            ? trueOnHire * sched.avgMonthlyLeaseRate * (12 / sched.annualizationFactor)
            : sched.avgPerDiemRate !== undefined
              ? trueOnHire * sched.avgPerDiemRate * (365 / sched.annualizationFactor)
              : undefined;
        if (expRev !== undefined && Math.abs(c.actualValue - expRev) <= Math.max(tightMoneyRel(expRev), Math.abs(expRev) * 0.01)) return true;
      }
      if (c.kind === "RAIL_TERMINAL_TEU_PROOF" && c.unit === "MONEY" && termUtilFail && sched.terminalCapacityTeu !== undefined && sched.terminalUtilPct !== undefined && sched.revPerTeu !== undefined && typeof c.actualValue === "number") {
        const trueTeu = sched.terminalCapacityTeu * (sched.terminalUtilPct / 100);
        const expRev = trueTeu * sched.revPerTeu;
        if (Math.abs(c.actualValue - expRev) <= Math.max(tightMoneyRel(expRev), Math.abs(expRev) * 0.005)) return true;
      }
      if (revFail && typeof revFail.expectedValue === "number" && revFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "RAIL_REV_MIX_PROOF" && c.unit === "PCT") {
          if (sched.coreLeaseTerminalRev !== undefined && Math.abs(c.actualValue - (sched.coreLeaseTerminalRev / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.totalRevenue && sched.totalRevenue > 0) {
            const inferredCore = sched.totalRevenue - (sched.maintMfgAncillaryRev ?? 0) - (sched.otherRev ?? 0);
            if (inferredCore >= 0 && Math.abs(c.actualValue - (inferredCore / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        if ((c.kind === "RAIL_FLEET_UTIL_PROOF" || c.kind === "RAIL_TERMINAL_TEU_PROOF" || c.kind === "RAIL_INTERMODAL_LOADS_PROOF") && c.unit === "MONEY" && sched.totalRevenue !== undefined) {
          const inferredCore = sched.totalRevenue - (sched.maintMfgAncillaryRev ?? 0) - (sched.otherRev ?? 0);
          if (inferredCore >= 0 && typeof c.expectedValue === "number" && Math.abs(inferredCore - c.expectedValue) <= Math.max(tightMoneyRel(c.expectedValue), Math.abs(c.expectedValue) * 0.01)) return true;
        }
        if (c.kind === "RAIL_MAINT_MARGIN_PROOF" && c.unit === "MONEY" && sched.directFleetTerminalOpex !== undefined) {
          const expGp = revFail.expectedValue - Math.abs(sched.directFleetTerminalOpex);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "RAIL_MAINT_MARGIN_PROOF" && c.unit === "PCT" && sched.grossProfit !== undefined && /Gross Margin/i.test(c.title)) {
          if (Math.abs(c.actualValue - (sched.grossProfit / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        // RT110-05: Single typo in Core Lease Rev or Total Rev breaks Maintenance Cost Ratio %!
        if (c.kind === "RAIL_MAINT_MARGIN_PROOF" && c.unit === "PCT" && /Maintenance Cost Ratio/i.test(c.title) && sched.maintExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.maintExpense) / revFail.expectedValue) * 100) <= pctCascTol) return true;
          if (sched.totalRevenue !== undefined) {
            const inferredCore = sched.totalRevenue - (sched.maintMfgAncillaryRev ?? 0) - (sched.otherRev ?? 0);
            if (inferredCore > 0 && Math.abs(c.actualValue - (Math.abs(sched.maintExpense) / inferredCore) * 100) <= pctCascTol) return true;
          }
        }
        // RT110-05: Single typo in Manufacturing Revenue breaks Backlog Rollforward & Book-to-Bill when mfgDeliveriesRev falls back to maintMfgAncillaryRev!
        if (c.kind === "RAIL_BACKLOG_BOOK_TO_BILL_PROOF" && sched.mfgDeliveriesRev === undefined && sched.totalRevenue !== undefined) {
          const inferredMfg = sched.totalRevenue - (sched.coreLeaseTerminalRev ?? 0) - (sched.otherRev ?? 0);
          if (inferredMfg > 0) {
            if (c.unit === "MONEY" && sched.begBacklog !== undefined && sched.newOrders !== undefined) {
              const expEndBl = sched.begBacklog + sched.newOrders - inferredMfg;
              if (Math.abs(c.actualValue - expEndBl) <= tightMoneyRel(expEndBl)) return true;
            }
            if (c.unit === "RATIO" && sched.newOrders !== undefined) {
              if (Math.abs(c.actualValue - sched.newOrders / inferredMfg) <= ratioCascTol) return true;
            }
          }
        }
        if (c.kind === "RAIL_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / revFail.expectedValue) * 100) <= pctCascTol) return true;
        }
      }
      // RT110-05: Single typo in New Orders breaks Backlog Rollforward AND Book-to-Bill Ratio!
      if (backlogFail && c.kind === "RAIL_BACKLOG_BOOK_TO_BILL_PROOF" && c.unit === "RATIO" && sched.begBacklog !== undefined && sched.endBacklog !== undefined && typeof c.actualValue === "number") {
        const delivVal = sched.mfgDeliveriesRev ?? sched.maintMfgAncillaryRev;
        if (delivVal && Math.abs(delivVal) > 0) {
          const inferredOrders = sched.endBacklog - sched.begBacklog + Math.abs(delivVal);
          if (inferredOrders >= 0 && Math.abs(c.actualValue - inferredOrders / Math.abs(delivVal)) <= ratioCascTol) return true;
        }
      }
      if (gpFail && typeof gpFail.expectedValue === "number" && c.kind === "RAIL_MAINT_MARGIN_PROOF" && c.unit === "PCT" && /Gross Margin/i.test(c.title) && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
      }
      if (ebFail && typeof ebFail.expectedValue === "number" && ebFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "RAIL_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "RAIL_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "RAIL_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        if (c.kind === "RAIL_INTEREST_COVERAGE_PROOF" && sched.interestExpense && Math.abs(sched.interestExpense) > 0) {
          if (Math.abs(c.actualValue - ebFail.expectedValue / Math.abs(sched.interestExpense)) <= ratioCascTol) return true;
        }
      }
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "RAIL_CAPEX_DISPOSITIONS_PROOF" && /Net CapEx$/i.test(c.title) && sched.dispositionProceeds !== undefined) {
          const expNet = capexFail.expectedValue - Math.abs(sched.dispositionProceeds);
          if (Math.abs(c.actualValue - expNet) <= tightMoneyRel(expNet)) return true;
        }
        if (c.kind === "RAIL_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
        }
      }
      if (netCapexFail && typeof netCapexFail.expectedValue === "number" && c.kind === "RAIL_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined && typeof c.actualValue === "number") {
        const expFcf = sched.operatingCashFlow - netCapexFail.expectedValue;
        if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
      }
      if (fcfFail && typeof fcfFail.expectedValue === "number" && c.kind === "RAIL_FCF_CONV_PROOF" && c.unit === "PCT" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
      }
      if (ndFail && typeof ndFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "RAIL_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        // Single typo in Total Debt breaks Net Debt AND Fleet LTV / Debt-to-Equity!
        if (c.kind === "RAIL_FLEET_LTV_PROOF" && sched.netDebt !== undefined && sched.unrestrictedCash !== undefined) {
          const inferredDebt = sched.netDebt + sched.unrestrictedCash;
          if (c.unit === "PCT" && sched.fleetNbv && sched.fleetNbv > 0 && Math.abs(c.actualValue - (inferredDebt / sched.fleetNbv) * 100) <= pctCascTol) return true;
          if (c.unit === "RATIO" && sched.totalEquity && sched.totalEquity > 0 && Math.abs(c.actualValue - inferredDebt / sched.totalEquity) <= ratioCascTol) return true;
        }
      }
      // RT110-05: Single typo in Total Debt when Net Debt or Cash row is absent — dedupe Debt/Equity & Net Leverage via Fleet LTV (and Net Leverage via Debt/Equity)!
      if (!ndFail && ltvFail && sched.fleetNbv && sched.fleetNbv > 0 && sched.fleetLtvPct !== undefined && typeof c.actualValue === "number") {
        const inferredDebt = (sched.fleetLtvPct / 100) * sched.fleetNbv;
        if (c.kind === "RAIL_FLEET_LTV_PROOF" && c.unit === "RATIO" && sched.totalEquity && sched.totalEquity > 0) {
          if (Math.abs(c.actualValue - inferredDebt / sched.totalEquity) <= ratioCascTol) return true;
        }
        if (c.kind === "RAIL_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && sched.unrestrictedCash !== undefined) {
          const inferredNd = inferredDebt - sched.unrestrictedCash;
          if (Math.abs(c.actualValue - inferredNd / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
      }
      if (!ndFail && !ltvFail && dteFail && sched.totalEquity && sched.totalEquity > 0 && sched.debtToEquity !== undefined && typeof c.actualValue === "number") {
        const inferredDebt = sched.debtToEquity * sched.totalEquity;
        if (c.kind === "RAIL_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && sched.unrestrictedCash !== undefined) {
          const inferredNd = inferredDebt - sched.unrestrictedCash;
          if (Math.abs(c.actualValue - inferredNd / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
      }
      return false;
    };
    const distinctRailFails = rFails.filter((c) => !isCascadingRailDerived(c));
    const railScore = Math.max(0, Math.round(100 - distinctRailFails.length * 25 - railAudit.warningCount * 8));
    const rTags: string[] = [];
    const rCcy = railAudit.metrics.currency;
    if (railAudit.metrics.latestTotalRevenue !== undefined) rTags.push(`Rev ${formatRailMoney(railAudit.metrics.latestTotalRevenue, rCcy)}`);
    if (railAudit.metrics.latestFleetUtilPct !== undefined) rTags.push(`Util ${railAudit.metrics.latestFleetUtilPct.toFixed(1)}%`);
    if (railAudit.metrics.latestRenewalRateChangePct !== undefined) rTags.push(`LPI ${railAudit.metrics.latestRenewalRateChangePct >= 0 ? "+" : ""}${railAudit.metrics.latestRenewalRateChangePct.toFixed(1)}%`);
    if (railAudit.metrics.latestTeuThroughput !== undefined) rTags.push(`TEU ${(railAudit.metrics.latestTeuThroughput / 1e6).toFixed(2)}M`);
    if (railAudit.metrics.latestFleetLtvPct !== undefined) rTags.push(`LTV ${railAudit.metrics.latestFleetLtvPct.toFixed(1)}%`);
    pillars.push({
      id: "RAILCAR_INTERMODAL_TERMINALS",
      name: "Railcar, Intermodal & Port Terminals",
      status: railAudit.overallStatus,
      score: railScore,
      weight: 1,
      passCount: railAudit.passCount,
      warningCount: railAudit.warningCount,
      failCount: railAudit.failCount,
      headline: `${railAudit.metrics.subsectorLabel} (${railAudit.metrics.periodCount} periods${rTags.length > 0 ? ` · ${rTags.join(" · ")}` : ""}): ${railAudit.passCount} Pass · ${railAudit.warningCount} Warn · ${railAudit.failCount} Fail`,
    });
    for (const c of railAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingRailDerived(c);
        pushFlag("RAILCAR_INTERMODAL_TERMINALS", "Railcar, Intermodal & Port Terminals", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("RAILCAR_INTERMODAL_TERMINALS", "Railcar, Intermodal & Port Terminals", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "RAILCAR_INTERMODAL_TERMINALS",
      name: "Railcar, Intermodal & Port Terminals",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Railcar Leasing/OEM, Intermodal Container Leasing or Marine Port Terminal schedule detected.",
    });
  }

  // ── Pillar 92: Institutional Clinical Diagnostics, Reference Labs & Molecular Oncology (Weight 1 — v12.1.0: 1×2% + 98×1% = 100% EXACT!) ──
  const diagAudit = runClinicalDiagnosticsLabsAudit(
    {
      xlsxModel: input.xlsxModel,
      pdfDoc: input.pdfModel,
      sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName,
    },
    { materiality: safeMateriality },
  );
  if (diagAudit.overallStatus !== "INCOMPLETE") {
    for (const w of diagAudit.warnings) addWarning(w);
    const dFails = diagAudit.checks.filter((c) => c.status === "FAIL");
    const isCascadingDiagDerived = (c: (typeof diagAudit.checks)[number]): boolean => {
      if (c.kind === "DIAG_DOMAIN_PROOF" || c.kind === "DIAG_EVAL_ERROR") return false;
      const samePerFails = dFails.filter((o) => o.sheetName === c.sheetName && o.period === c.period && o.id !== c.id);
      const sched = diagAudit.schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      if (!sched) return false;
      const schedScale = sched.moneyScale ?? 1;
      const tightMoneyRel = (v: number) =>
        safeMateriality === 0 ? Math.max(1e-6, Math.abs(v) * 1e-9) : Math.max(safeMateriality ?? 0, schedScale * 0.6, Math.abs(v) * 0.002, 1.0);
      const pctCascTol = safeMateriality === 0 ? 1e-4 : 0.25;
      const ratioCascTol = safeMateriality === 0 ? 1e-4 : 0.05;
      const cntCascTol = (v: number) => (safeMateriality === 0 ? 1e-6 : Math.max(1.0, Math.abs(v) * 0.002));

      const revFail = samePerFails.find((o) => o.kind === "DIAG_REV_MIX_PROOF" && o.unit === "MONEY");
      const gtnFail = samePerFails.find((o) => o.kind === "DIAG_GTN_ASC606_PROOF" && o.unit === "MONEY");
      const tprFail = samePerFails.find((o) => o.kind === "DIAG_REQUISITION_PROOF" && o.unit === "RATIO");
      const pscRfFail = samePerFails.find((o) => o.kind === "DIAG_PSC_ROLLFORWARD_PROOF" && o.unit === "COUNT");
      const gpFail = samePerFails.find((o) => o.kind === "DIAG_GROSS_MARGIN_PROOF" && o.unit === "MONEY");
      const ebFail = samePerFails.find((o) => o.kind === "DIAG_EBITDA_BRIDGE_PROOF" && o.unit === "MONEY");
      const capexFail = samePerFails.find((o) => o.kind === "DIAG_CAPEX_SPLIT_PROOF" && o.unit === "MONEY");
      const fcfFail = samePerFails.find((o) => o.kind === "DIAG_FCF_CONV_PROOF" && o.unit === "MONEY");
      const ndFail = samePerFails.find((o) => o.kind === "DIAG_NET_DEBT_PROOF" && o.unit === "MONEY");

      if (c.kind === "DIAG_PSC_CARRYFORWARD_PROOF") {
        const prevSched = diagAudit.schedule.find(
          (s) => s.sheetName === c.sheetName && s.seriesKey === sched.seriesKey && s.seqStep === sched.seqStep - 1,
        );
        if (prevSched) {
          const prevMatches = dFails.some(
            (o) =>
              o.sheetName === c.sheetName &&
              o.period === prevSched.period &&
              o.kind === "DIAG_PSC_ROLLFORWARD_PROOF" &&
              o.unit === "COUNT" &&
              typeof o.expectedValue === "number" &&
              typeof c.actualValue === "number" &&
              Math.abs(c.actualValue - o.expectedValue) <= cntCascTol(o.expectedValue),
          );
          if (prevMatches) return true;
        }
        if (pscRfFail && sched.endPscCenters !== undefined && typeof c.expectedValue === "number") {
          const inferredBeg = sched.endPscCenters - (sched.pscAdded ?? 0) + Math.abs(sched.pscClosed ?? 0);
          if (Math.abs(c.expectedValue - inferredBeg) <= cntCascTol(inferredBeg)) return true;
        }
      }
      if (c.kind === "DIAG_PSC_ROLLFORWARD_PROOF" && c.unit === "PCT" && pscRfFail && typeof pscRfFail.expectedValue === "number" && sched.begPscCenters && sched.begPscCenters > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ((pscRfFail.expectedValue - sched.begPscCenters) / sched.begPscCenters) * 100) <= pctCascTol) return true;
      }
      // Single typo in Requisitions or Tests breaks Tests/Req AND Requisition/Test Revenue!
      if (c.kind === "DIAG_REQUISITION_PROOF" && c.unit === "MONEY" && tprFail && sched.testsPerRequisition && sched.testsPerRequisition > 0 && typeof c.actualValue === "number") {
        if (/Requisition Volume/i.test(c.title) && sched.testVolume !== undefined && sched.revPerRequisition !== undefined) {
          const trueReq = sched.testVolume / sched.testsPerRequisition;
          const expR = trueReq * sched.revPerRequisition;
          if (Math.abs(c.actualValue - expR) <= Math.max(tightMoneyRel(expR), Math.abs(expR) * 0.005)) return true;
        }
        if (/Test Volume/i.test(c.title) && sched.requisitionVolume !== undefined && sched.revPerTest !== undefined) {
          const trueTests = sched.requisitionVolume * sched.testsPerRequisition;
          const expR = trueTests * sched.revPerTest;
          if (Math.abs(c.actualValue - expR) <= Math.max(tightMoneyRel(expR), Math.abs(expR) * 0.005)) return true;
        }
      }
      const rootRev = revFail ?? gtnFail;
      if (rootRev && typeof rootRev.expectedValue === "number" && rootRev.expectedValue > 0 && typeof c.actualValue === "number") {
        const expTotRev = rootRev.expectedValue;
        if (c.kind === "DIAG_GTN_ASC606_PROOF" && c.unit === "MONEY" && revFail && sched.grossBilledCharges !== undefined && sched.contractualAllowances !== undefined) {
          const expNet = sched.grossBilledCharges - Math.abs(sched.contractualAllowances);
          if (Math.abs(expTotRev - expNet) <= tightMoneyRel(expNet)) return true;
        }
        if (c.kind === "DIAG_GTN_ASC606_PROOF" && c.unit === "PCT" && sched.grossBilledCharges && sched.grossBilledCharges > 0) {
          if (Math.abs(c.actualValue - (expTotRev / sched.grossBilledCharges) * 100) <= pctCascTol) return true;
          // RT111-10: Single typo in Gross Billed Charges breaks GTN Money AND Net Realization %!
          const netRef = sched.netPatientRev ?? sched.totalRevenue;
          if (gtnFail && netRef !== undefined && sched.contractualAllowances !== undefined) {
            const trueGross = netRef + Math.abs(sched.contractualAllowances);
            if (trueGross > 0 && Math.abs(c.actualValue - (netRef / trueGross) * 100) <= pctCascTol) return true;
          }
        }
        if (c.kind === "DIAG_REV_MIX_PROOF" && c.unit === "PCT") {
          if (sched.esotericMolecularRev !== undefined && Math.abs(c.actualValue - (sched.esotericMolecularRev / expTotRev) * 100) <= pctCascTol) return true;
          if (sched.totalRevenue && sched.totalRevenue > 0) {
            const inferredEso = sched.totalRevenue - (sched.routineCoreRev ?? 0) - (sched.otherLabRev ?? 0);
            if (inferredEso >= 0 && Math.abs(c.actualValue - (inferredEso / sched.totalRevenue) * 100) <= pctCascTol) return true;
          }
        }
        if (c.kind === "DIAG_REQUISITION_PROOF" && c.unit === "MONEY" && typeof c.expectedValue === "number") {
          if (Math.abs(expTotRev - c.expectedValue) <= Math.max(tightMoneyRel(c.expectedValue), Math.abs(c.expectedValue) * 0.005)) return true;
        }
        if (c.kind === "DIAG_GROSS_MARGIN_PROOF" && c.unit === "MONEY" && sched.costOfServices !== undefined) {
          const expGp = expTotRev - Math.abs(sched.costOfServices);
          if (Math.abs(c.actualValue - expGp) <= tightMoneyRel(expGp)) return true;
        }
        if (c.kind === "DIAG_GROSS_MARGIN_PROOF" && c.unit === "PCT") {
          if (/Gross Margin/i.test(c.title) && sched.grossProfit !== undefined && Math.abs(c.actualValue - (sched.grossProfit / expTotRev) * 100) <= pctCascTol) return true;
          if (/Lab Labor/i.test(c.title) && sched.labLaborExpense !== undefined && Math.abs(c.actualValue - (Math.abs(sched.labLaborExpense) / expTotRev) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_RD_INTENSITY_PROOF" && sched.rdExpense !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.rdExpense) / expTotRev) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.adjEbitda !== undefined) {
          if (Math.abs(c.actualValue - (sched.adjEbitda / expTotRev) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_DSO_AR_PROOF" && sched.accountsReceivable !== undefined && sched.annualizationFactor > 0) {
          const expD = (sched.accountsReceivable / (expTotRev * sched.annualizationFactor)) * 365;
          const dsoCascTol = safeMateriality === 0 ? 1e-4 : Math.max(1.0, Math.abs(expD) * 0.015);
          if (Math.abs(c.actualValue - expD) <= dsoCascTol) return true;
        }
        if (c.kind === "DIAG_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalCapex !== undefined) {
          if (Math.abs(c.actualValue - (Math.abs(sched.totalCapex) / expTotRev) * 100) <= pctCascTol) return true;
        }
      }
      if (gpFail && typeof gpFail.expectedValue === "number" && c.kind === "DIAG_GROSS_MARGIN_PROOF" && c.unit === "PCT" && /Gross Margin/i.test(c.title) && sched.totalRevenue && sched.totalRevenue > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (gpFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
      }
      if (ebFail && typeof ebFail.expectedValue === "number" && ebFail.expectedValue > 0 && typeof c.actualValue === "number") {
        if (c.kind === "DIAG_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (ebFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_FCF_CONV_PROOF" && c.unit === "PCT" && sched.freeCashFlow !== undefined) {
          if (Math.abs(c.actualValue - (sched.freeCashFlow / ebFail.expectedValue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.netDebt !== undefined && sched.annualizationFactor > 0) {
          if (Math.abs(c.actualValue - sched.netDebt / (ebFail.expectedValue * sched.annualizationFactor)) <= ratioCascTol) return true;
        }
        if (c.kind === "DIAG_INTEREST_COVERAGE_PROOF" && sched.interestExpense && Math.abs(sched.interestExpense) > 0) {
          if (Math.abs(c.actualValue - ebFail.expectedValue / Math.abs(sched.interestExpense)) <= ratioCascTol) return true;
        }
      }
      if (capexFail && typeof capexFail.expectedValue === "number" && typeof c.actualValue === "number") {
        if (c.kind === "DIAG_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && sched.totalRevenue && sched.totalRevenue > 0) {
          if (Math.abs(c.actualValue - (capexFail.expectedValue / sched.totalRevenue) * 100) <= pctCascTol) return true;
        }
        if (c.kind === "DIAG_FCF_CONV_PROOF" && c.unit === "MONEY" && sched.operatingCashFlow !== undefined) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - expFcf) <= tightMoneyRel(expFcf)) return true;
        }
        if (c.kind === "DIAG_FCF_CONV_PROOF" && c.unit === "PCT" && sched.operatingCashFlow !== undefined && sched.adjEbitda && sched.adjEbitda > 0) {
          const expFcf = sched.operatingCashFlow - capexFail.expectedValue;
          if (Math.abs(c.actualValue - (expFcf / sched.adjEbitda) * 100) <= pctCascTol) return true;
        }
      }
      if (fcfFail && typeof fcfFail.expectedValue === "number" && c.kind === "DIAG_FCF_CONV_PROOF" && c.unit === "PCT" && sched.adjEbitda && sched.adjEbitda > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - (fcfFail.expectedValue / sched.adjEbitda) * 100) <= pctCascTol) return true;
      }
      if (ndFail && typeof ndFail.expectedValue === "number" && c.kind === "DIAG_NET_DEBT_PROOF" && c.unit === "RATIO" && sched.adjEbitda && sched.adjEbitda > 0 && sched.annualizationFactor > 0 && typeof c.actualValue === "number") {
        if (Math.abs(c.actualValue - ndFail.expectedValue / (sched.adjEbitda * sched.annualizationFactor)) <= ratioCascTol) return true;
      }
      return false;
    };
    const distinctDiagFails = dFails.filter((c) => !isCascadingDiagDerived(c));
    const diagScore = Math.max(0, Math.round(100 - distinctDiagFails.length * 25 - diagAudit.warningCount * 8));
    const dTags: string[] = [];
    const dCcy = diagAudit.metrics.currency;
    if (diagAudit.metrics.latestTotalRevenue !== undefined) dTags.push(`Rev ${formatDiagMoney(diagAudit.metrics.latestTotalRevenue, dCcy)}`);
    if (diagAudit.metrics.latestRevPerRequisition !== undefined) dTags.push(`Rev/Req ${formatDiagMoney(diagAudit.metrics.latestRevPerRequisition, dCcy)}`);
    if (diagAudit.metrics.latestGrossMarginPct !== undefined) dTags.push(`GM ${diagAudit.metrics.latestGrossMarginPct.toFixed(1)}%`);
    if (diagAudit.metrics.latestDsoDays !== undefined) dTags.push(`DSO ${diagAudit.metrics.latestDsoDays.toFixed(0)}d`);
    pillars.push({
      id: "CLINICAL_DIAGNOSTICS_LABS",
      name: "Clinical Diagnostics & Reference Labs",
      status: diagAudit.overallStatus,
      score: diagScore,
      weight: 1,
      passCount: diagAudit.passCount,
      warningCount: diagAudit.warningCount,
      failCount: diagAudit.failCount,
      headline: `${diagAudit.metrics.subsectorLabel} (${diagAudit.metrics.periodCount} periods${dTags.length > 0 ? ` · ${dTags.join(" · ")}` : ""}): ${diagAudit.passCount} Pass · ${diagAudit.warningCount} Warn · ${diagAudit.failCount} Fail`,
    });
    for (const c of diagAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingDiagDerived(c);
        pushFlag("CLINICAL_DIAGNOSTICS_LABS", "Clinical Diagnostics & Reference Labs", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("CLINICAL_DIAGNOSTICS_LABS", "Clinical Diagnostics & Reference Labs", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CLINICAL_DIAGNOSTICS_LABS",
      name: "Clinical Diagnostics & Reference Labs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Clinical Diagnostics, Reference Lab, Molecular Oncology or Plasma Collection schedule detected.",
    });
  }

  // ── Pillar 93: Institutional Nuclear Generation, Uranium/SWU Fuel & Grid BESS Infrastructure (Weight 1 — 100×1% = 100% EXACT!!) ──
  const nucAudit = runNuclearPowerStorageAudit(
    { xlsxModel: input.xlsxModel, pdfDoc: input.pdfModel, sourceName },
    { materiality: safeMateriality },
  );
  if (nucAudit.overallStatus !== "INCOMPLETE") {
    for (const w of nucAudit.warnings) addWarning(w);
    const nucFails = nucAudit.checks.filter((c) => c.status === "FAIL");
    const nucFailKeySet = new Set(nucFails.map((c) => `${c.sheetName}|${c.period}|${c.kind}|${c.unit ?? ""}`));
    const nucSchedByKey = new Map(nucAudit.schedule.map((s) => [`${s.sheetName}|${s.period}`, s]));
    const isCascadingNucDerived = (c: NucAuditReport["checks"][number]): boolean => {
      // RT112-01: EVERY cascade rule verifies exact mathematical propagation from the upstream expected value — NEVER blindly suppress independent CRITICAL breaks!
      const pKey = `${c.sheetName}|${c.period}`;
      const row = nucSchedByKey.get(pKey);
      if (!row) return false;
      const findFail = (k: string, u?: string, titleRe?: RegExp) =>
        nucFails.find(
          (f) =>
            f.sheetName === c.sheetName &&
            f.period === c.period &&
            f.kind === k &&
            (u === undefined || f.unit === u) &&
            (titleRe === undefined || titleRe.test(f.title)),
        );
      const moneyTolNuc = (mag: number) =>
        safeMateriality === 0
          ? Math.max(1e-6, Math.abs(mag) * 1e-9)
          : Math.max(safeMateriality ?? 0, (row.moneyScale >= 1e9 ? row.moneyScale * 0.06 : row.moneyScale * 0.6), Math.abs(mag) * 0.002, 1.0);
      const pctTolNuc = safeMateriality === 0 ? 1e-4 : 0.25;
      const ratioTolNuc = safeMateriality === 0 ? 1e-4 : 0.04;

      // 1. Core Mix % explained by Rev Mix MONEY expected total revenue
      if (c.kind === "NUC_REV_MIX_PROOF" && c.unit === "PCT" && row.coreNuclearPowerMixPct !== undefined) {
        const revFail = findFail("NUC_REV_MIX_PROOF", "MONEY");
        const coreRev = (row.nuclearGenRev ?? 0) + (row.uraniumFuelRev ?? 0) + (row.swuEnrichmentRev ?? 0) + (row.bessStorageRev ?? 0);
        if (revFail?.expectedValue && revFail.expectedValue > 0 && coreRev > 0) {
          if (Math.abs((coreRev / revFail.expectedValue) * 100 - row.coreNuclearPowerMixPct) <= pctTolNuc) return true;
        }
      }
      // 2. Generation × $/MWh + PTC/ZEC explained by Capacity Factor -> MWh expected generation
      if (c.kind === "NUC_FLEET_GEN_PROOF" && c.unit === "MONEY" && row.realizedPowerPricePerMwh !== undefined) {
        const mwhFail = findFail("NUC_FLEET_GEN_PROOF", "COUNT");
        const target = row.nuclearGenRev ?? row.totalRevenue;
        if (mwhFail?.expectedValue !== undefined && target !== undefined) {
          const expRevFromCleanMwh = mwhFail.expectedValue * row.realizedPowerPricePerMwh + (row.ptcZecCredits ?? 0);
          if (Math.abs(target - expRevFromCleanMwh) <= moneyTolNuc(Math.abs(target))) return true;
        }
      }
      // 3. Book-to-Bill Ratio ONLY cascades from Backlog Rollforward (NOT from GWh×$/kWh!) when clean orders/rev reproduce reported B2B
      if (c.kind === "NUC_BESS_BACKLOG_PROOF" && c.unit === "RATIO" && row.bookToBillRatio !== undefined) {
        const rollFail = findFail("NUC_BESS_BACKLOG_PROOF", "MONEY", /Backlog Rollforward/i);
        const revBasisB2b = row.bessStorageRev ?? row.totalRevenue;
        if (rollFail && row.begBacklog !== undefined && row.endBacklog !== undefined && revBasisB2b && revBasisB2b > 0) {
          const impliedOrders = row.endBacklog - row.begBacklog + revBasisB2b;
          if (impliedOrders > 0 && Math.abs(impliedOrders / revBasisB2b - row.bookToBillRatio) <= ratioTolNuc) return true;
        }
      }
      // 4. Direct Gen Cost (MONEY) explained by Unit Cost ($/MWh) expected sum
      if (c.kind === "NUC_UNIT_COST_PROOF" && c.unit === "MONEY" && row.netGenerationMwh !== undefined && row.directGenCost !== undefined) {
        const rateFail = findFail("NUC_UNIT_COST_PROOF", "RATE");
        if (rateFail?.expectedValue !== undefined) {
          const expCost = row.netGenerationMwh * rateFail.expectedValue;
          if (Math.abs(row.directGenCost - expCost) <= moneyTolNuc(Math.abs(row.directGenCost))) return true;
        }
      }
      // 5. Gross Margin % explained by Gross Profit MONEY or Rev Mix MONEY
      if (c.kind === "NUC_GROSS_MARGIN_PROOF" && c.unit === "PCT" && row.grossMarginPct !== undefined) {
        const gpFail = findFail("NUC_GROSS_MARGIN_PROOF", "MONEY");
        const revFail = findFail("NUC_REV_MIX_PROOF", "MONEY");
        const revDenom = row.totalRevenue ?? row.nuclearGenRev;
        if (gpFail?.expectedValue !== undefined && revDenom && revDenom > 0) {
          if (Math.abs((gpFail.expectedValue / revDenom) * 100 - row.grossMarginPct) <= pctTolNuc) return true;
        }
        if (revFail?.expectedValue && revFail.expectedValue > 0 && row.grossProfit !== undefined) {
          if (Math.abs((row.grossProfit / revFail.expectedValue) * 100 - row.grossMarginPct) <= pctTolNuc) return true;
        }
      }
      // 6. Adj. EBITDA Margin % explained by EBITDA Bridge MONEY or Rev Mix MONEY
      if (c.kind === "NUC_EBITDA_BRIDGE_PROOF" && c.unit === "PCT" && row.adjEbitdaMarginPct !== undefined) {
        const ebFail = findFail("NUC_EBITDA_BRIDGE_PROOF", "MONEY");
        const revFail = findFail("NUC_REV_MIX_PROOF", "MONEY");
        const revDenom = row.totalRevenue ?? row.nuclearGenRev;
        if (ebFail?.expectedValue !== undefined && revDenom && revDenom > 0) {
          if (Math.abs((ebFail.expectedValue / revDenom) * 100 - row.adjEbitdaMarginPct) <= pctTolNuc) return true;
        }
        if (revFail?.expectedValue && revFail.expectedValue > 0 && row.adjEbitda !== undefined) {
          if (Math.abs((row.adjEbitda / revFail.expectedValue) * 100 - row.adjEbitdaMarginPct) <= pctTolNuc) return true;
        }
      }
      // 7. CapEx Intensity % explained by CapEx Split MONEY or Rev Mix MONEY
      if (c.kind === "NUC_CAPEX_SPLIT_PROOF" && c.unit === "PCT" && row.capexIntensityPct !== undefined) {
        const cxFail = findFail("NUC_CAPEX_SPLIT_PROOF", "MONEY");
        const revFail = findFail("NUC_REV_MIX_PROOF", "MONEY");
        const revDenom = row.totalRevenue ?? row.nuclearGenRev;
        if (cxFail?.expectedValue !== undefined && revDenom && revDenom > 0) {
          if (Math.abs((cxFail.expectedValue / revDenom) * 100 - row.capexIntensityPct) <= pctTolNuc) return true;
        }
        if (revFail?.expectedValue && revFail.expectedValue > 0 && row.totalCapex !== undefined) {
          if (Math.abs((Math.abs(row.totalCapex) / revFail.expectedValue) * 100 - row.capexIntensityPct) <= pctTolNuc) return true;
        }
      }
      // 8. FCF Conversion % explained by FCF Bridge MONEY or EBITDA Bridge MONEY
      if (c.kind === "NUC_FCF_CONV_PROOF" && c.unit === "PCT" && row.fcfConversionPct !== undefined) {
        const fcfFail = findFail("NUC_FCF_CONV_PROOF", "MONEY");
        const ebFail = findFail("NUC_EBITDA_BRIDGE_PROOF", "MONEY");
        if (fcfFail?.expectedValue !== undefined && row.adjEbitda && row.adjEbitda > 0) {
          if (Math.abs((fcfFail.expectedValue / row.adjEbitda) * 100 - row.fcfConversionPct) <= pctTolNuc) return true;
        }
        if (ebFail?.expectedValue && ebFail.expectedValue > 0 && row.freeCashFlow !== undefined) {
          if (Math.abs((row.freeCashFlow / ebFail.expectedValue) * 100 - row.fcfConversionPct) <= pctTolNuc) return true;
        }
      }
      // 9. FCF Bridge MONEY explained by CapEx Split MONEY
      if (c.kind === "NUC_FCF_CONV_PROOF" && c.unit === "MONEY" && row.operatingCashFlow !== undefined && row.freeCashFlow !== undefined) {
        const cxFail = findFail("NUC_CAPEX_SPLIT_PROOF", "MONEY");
        if (cxFail?.expectedValue !== undefined) {
          if (Math.abs(row.freeCashFlow - (row.operatingCashFlow - cxFail.expectedValue)) <= moneyTolNuc(Math.abs(row.freeCashFlow))) return true;
        }
      }
      // 10. Net Leverage RATIO explained by Net Debt MONEY or EBITDA Bridge MONEY (NO bogus NDT->ARO rule!)
      if (c.kind === "NUC_NET_DEBT_PROOF" && c.unit === "RATIO" && row.netDebtToEbitda !== undefined) {
        const ndFail = findFail("NUC_NET_DEBT_PROOF", "MONEY");
        const ebFail = findFail("NUC_EBITDA_BRIDGE_PROOF", "MONEY");
        if (ndFail?.expectedValue !== undefined && row.adjEbitda && row.adjEbitda > 0) {
          if (Math.abs(ndFail.expectedValue / (row.adjEbitda * row.annualizationFactor) - row.netDebtToEbitda) <= ratioTolNuc) return true;
        }
        if (ebFail?.expectedValue && ebFail.expectedValue > 0 && row.netDebt !== undefined) {
          if (Math.abs(row.netDebt / (ebFail.expectedValue * row.annualizationFactor) - row.netDebtToEbitda) <= ratioTolNuc) return true;
        }
      }
      // 11. Interest Coverage RATIO explained by EBITDA Bridge MONEY
      if (c.kind === "NUC_INTEREST_COVERAGE_PROOF" && c.unit === "RATIO" && row.interestExpense && Math.abs(row.interestExpense) > 0 && row.interestCoverage !== undefined) {
        const ebFail = findFail("NUC_EBITDA_BRIDGE_PROOF", "MONEY");
        if (ebFail?.expectedValue !== undefined) {
          if (Math.abs(ebFail.expectedValue / Math.abs(row.interestExpense) - row.interestCoverage) <= ratioTolNuc) return true;
        }
      }
      return false;
    };
    const distinctNucFails = nucFails.filter((c) => !isCascadingNucDerived(c)).length;
    const nucScore = Math.max(0, Math.round(100 - distinctNucFails * 25 - nucAudit.warningCount * 8));
    const nCcy = nucAudit.metrics.currency || "USD";
    const nTags: string[] = [];
    if (nucAudit.metrics.latestTotalRevenue !== undefined) nTags.push(`Rev ${formatNucMoney(nucAudit.metrics.latestTotalRevenue, nCcy)}`);
    if (nucAudit.metrics.latestCapacityFactorPct !== undefined) nTags.push(`CapFac ${nucAudit.metrics.latestCapacityFactorPct.toFixed(1)}%`);
    if (nucAudit.metrics.latestNdtCoveragePct !== undefined) nTags.push(`NDT/ARO ${nucAudit.metrics.latestNdtCoveragePct.toFixed(1)}%`);
    if (nucAudit.metrics.latestAdjEbitdaMarginPct !== undefined) nTags.push(`EBITDA ${nucAudit.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
    pillars.push({
      id: "NUCLEAR_POWER_STORAGE",
      name: "Nuclear, Uranium & Grid BESS",
      status: nucAudit.overallStatus,
      score: nucScore,
      weight: 1,
      passCount: nucAudit.passCount,
      warningCount: nucAudit.warningCount,
      failCount: nucAudit.failCount,
      headline: `${nucAudit.metrics.subsectorLabel} (${nucAudit.metrics.periodCount} periods${nTags.length > 0 ? ` · ${nTags.join(" · ")}` : ""}): ${nucAudit.passCount} Pass · ${nucAudit.warningCount} Warn · ${nucAudit.failCount} Fail`,
    });
    for (const c of nucAudit.checks) {
      if (c.status === "FAIL") {
        const isDerived = isCascadingNucDerived(c);
        pushFlag("NUCLEAR_POWER_STORAGE", "Nuclear, Uranium & Grid BESS", isDerived ? "HIGH" : "CRITICAL", "RED", c.title, c.detail, c.refs);
      } else if (c.status === "WARNING") {
        pushFlag("NUCLEAR_POWER_STORAGE", "Nuclear, Uranium & Grid BESS", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "NUCLEAR_POWER_STORAGE",
      name: "Nuclear, Uranium & Grid BESS",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Nuclear Generation, Uranium/SWU Fuel Cycle or Grid BESS Infrastructure schedule detected.",
    });
  }

  // ── Pillar 94: Multi-Currency ASC 830 FX & Constant-Currency Audit (Weight 1 — 100×1% = 100% EXACT!!) ──
  const fxMat =
    safeMateriality !== undefined
      ? safeMateriality
      : opts?.fxOptions?.materiality !== undefined &&
          Number.isFinite(opts.fxOptions.materiality) &&
          opts.fxOptions.materiality >= 0
        ? opts.fxOptions.materiality
        : undefined;
  const fx = runFxTranslationAudit(input, {
    priorPeriod: opts?.priorPeriod ?? opts?.fxOptions?.priorPeriod,
    currentPeriod: opts?.currentPeriod ?? opts?.fxOptions?.currentPeriod,
    localCurrency: opts?.fxOptions?.localCurrency,
    reportingCurrency: opts?.fxOptions?.reportingCurrency,
    fxRatesOverride: opts?.fxOptions?.fxRatesOverride,
    materiality: fxMat,
  });
  if (fx.overallStatus !== "INCOMPLETE") {
    for (const w of fx.warnings) addWarning(w);
    const fxScore = Math.max(0, Math.round(100 - fx.failCount * 25 - fx.warningCount * 8));
    pillars.push({
      id: "FX_TRANSLATION",
      name: "ASC 830 FX & Constant Currency",
      status: fx.overallStatus,
      score: fxScore,
      weight: 1,
      passCount: fx.passCount,
      warningCount: fx.warningCount,
      failCount: fx.failCount,
      headline: `${fx.localCurrency}/${fx.reportingCurrency} (${fx.priorPeriod} → ${fx.currentPeriod}): ${fx.attributions.length} Lines · ${fx.failCount} Fail`,
    });
    for (const c of fx.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "FX_TRANSLATION",
          "ASC 830 FX & Constant Currency",
          c.kind === "ASC830_RATE_BASIS" || c.kind === "FX_EVAL_ERROR" ? "CRITICAL" : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("FX_TRANSLATION", "ASC 830 FX & Constant Currency", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "FX_TRANSLATION",
      name: "ASC 830 FX & Constant Currency",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "Single-currency or <2 periods — FX audit N/A.",
    });
  }

  // ── Pillar 66: SaaS ARR Waterfall, NDR/GRR & Unit Economics Audit (Weight 1 — 29×2% + 42×1% = 100%) ──
  const saas = runSaasCohortAudit(input, { period: opts?.period, materiality: safeMateriality });
  const saasAlertMetrics = saas.metrics.filter((m) => m.status === "ALERT");
  const saasWatchMetrics = saas.metrics.filter((m) => m.status === "WATCH");
  if (saas.overallStatus !== "INCOMPLETE") {
    for (const w of saas.warnings) addWarning(w);
    // RT21-08: Surface ALERT/WATCH SaaS KPIs as flags & score penalties so 0-check shrinking ARR NEVER scores 100/100 IC_READY!
    const saasScore = Math.max(
      0,
      Math.round(100 - saas.failCount * 25 - saas.warningCount * 8 - saasAlertMetrics.length * 18 - saasWatchMetrics.length * 6),
    );
    const saasStatus: DiligencePillarStatus =
      saas.failCount > 0 || saasAlertMetrics.length > 0
        ? "FAIL"
        : saas.warningCount > 0 || saasWatchMetrics.length > 0
          ? "WARNING"
          : "PASS";
    pillars.push({
      id: "SAAS_COHORT",
      name: "SaaS ARR & Cohort Retention",
      status: saasStatus,
      score: saasScore,
      weight: 1,
      passCount: saas.passCount,
      warningCount: saas.warningCount + saasWatchMetrics.length,
      failCount: saas.failCount + saasAlertMetrics.length,
      headline: `${saas.periodEvaluated}: ${saas.metrics.length} SaaS KPIs · ${saas.passCount} Pass · ${saas.warningCount} Warn · ${saas.failCount} Fail`,
    });
    for (const c of saas.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "SAAS_COHORT",
          "SaaS ARR & Cohort Retention",
          c.kind === "ARR_WATERFALL_BRIDGE" ||
            c.kind === "NDR_NEW_LOGO_CONTAMINATION" ||
            c.kind === "GRR_CEILING" ||
            c.kind === "LOGO_RETENTION_CEILING" ||
            c.kind === "SAAS_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("SAAS_COHORT", "SaaS ARR & Cohort Retention", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
    for (const m of saasAlertMetrics) {
      pushFlag("SAAS_COHORT", "SaaS ARR & Cohort Retention", "HIGH", "RED", `${m.name}: ${m.formattedValue}`, m.benchmarkNote);
    }
    for (const m of saasWatchMetrics) {
      pushFlag("SAAS_COHORT", "SaaS ARR & Cohort Retention", "MEDIUM", "AMBER", `${m.name}: ${m.formattedValue}`, m.benchmarkNote);
    }
  } else {
    pillars.push({
      id: "SAAS_COHORT",
      name: "SaaS ARR & Cohort Retention",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No verifiable SaaS ARR Waterfall / NDR / GRR checks detected.",
    });
  }

  // ── Pillar 67: Cap Table, Option Pool, SAFE & ASC 260 Diluted EPS (Weight 1 — 29×2% + 42×1% = 100%) ──
  const capTable = runCapTableAudit(input, { materiality: safeMateriality });
  if (capTable.overallStatus !== "INCOMPLETE") {
    for (const w of capTable.warnings) addWarning(w);
    const capScore = Math.max(0, Math.round(100 - capTable.failCount * 25 - capTable.warningCount * 8));
    pillars.push({
      id: "CAP_TABLE",
      name: "Cap Table & ASC 260 Dilution",
      status: capTable.overallStatus,
      score: capScore,
      weight: 1,
      passCount: capTable.passCount,
      warningCount: capTable.warningCount,
      failCount: capTable.failCount,
      headline: `${capTable.holders.length} Classes · ${capTable.passCount} Pass · ${capTable.warningCount} Warn · ${capTable.failCount} Fail`,
    });
    for (const c of capTable.checks) {
      if (c.status === "FAIL") {
        pushFlag(
          "CAP_TABLE",
          "Cap Table & ASC 260 Dilution",
          c.kind === "FD_SHARE_WATERFALL" ||
            c.kind === "OWNERSHIP_SUM_100" ||
            c.kind === "TSM_ANTIDILUTIVE_GUARD" ||
            c.kind === "EPS_ANTIDILUTION_GUARD" ||
            c.kind === "CAPTABLE_EVAL_ERROR"
            ? "CRITICAL"
            : "HIGH",
          "RED",
          c.title,
          c.detail,
          c.refs,
        );
      } else if (c.status === "WARNING") {
        pushFlag("CAP_TABLE", "Cap Table & ASC 260 Dilution", "MEDIUM", "AMBER", c.title, c.detail, c.refs);
      }
    }
  } else {
    pillars.push({
      id: "CAP_TABLE",
      name: "Cap Table & ASC 260 Dilution",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "No Cap Table, SAFE, Option Pool or Basic/Diluted EPS schedule detected.",
    });
  }

  // ── Pillar 68: CFO Working Capital & KPI Benchmarks (Weight 1 — 29×2% + 42×1% = 100%) ──
  const kpis = computeWorkingCapitalAndKpis(input, { period: opts?.period });
  if (kpis.metrics.length > 0) {
    for (const w of kpis.warnings) addWarning(w);
    const kpiScore = Math.max(0, Math.round(100 - kpis.alertCount * 20 - kpis.watchCount * 6));
    const kpiStatus: DiligencePillarStatus = kpis.alertCount > 0 ? "FAIL" : kpis.watchCount > 0 ? "WARNING" : "PASS";
    pillars.push({
      id: "WORKING_CAPITAL_KPIS",
      name: "Working Capital & CFO KPIs",
      status: kpiStatus,
      score: kpiScore,
      weight: 1,
      passCount: kpis.healthyCount,
      warningCount: kpis.watchCount,
      failCount: kpis.alertCount,
      headline: `${kpis.periodEvaluated}: ${kpis.metrics.length} KPIs (${kpis.healthyCount} Healthy · ${kpis.watchCount} Watch · ${kpis.alertCount} Alert)`,
    });
    for (const m of kpis.metrics) {
      if (m.status === "ALERT") {
        pushFlag("WORKING_CAPITAL_KPIS", "Working Capital & CFO KPIs", "HIGH", "RED", `${m.name}: ${m.formattedValue}`, m.benchmarkNote);
      } else if (m.status === "WATCH") {
        // RT20-07: Surface WATCH KPIs as MEDIUM flags so KPI WARNING blocks IC_READY!
        pushFlag("WORKING_CAPITAL_KPIS", "Working Capital & CFO KPIs", "MEDIUM", "AMBER", `${m.name}: ${m.formattedValue}`, m.benchmarkNote);
      }
    }
  } else {
    pillars.push({
      id: "WORKING_CAPITAL_KPIS",
      name: "Working Capital & CFO KPIs",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "Insufficient Working Capital / FCF lines.",
    });
  }

  // ── Pillar 69: Bank Debt Covenant Compliance (Weight 1 — 29×2% + 42×1% = 100%) ──
  const covDefs = opts?.covenants ?? DEFAULT_CREDIT_COVENANTS;
  const covenants = input.pdfModel ? evaluateDebtCovenants(input.pdfModel, { covenants: covDefs }) : undefined;
  const evaluatedCovs = covenants ? covenants.checks.filter((r) => r.status !== "INSUFFICIENT_DATA") : [];
  if (covenants && evaluatedCovs.length > 0) {
    for (const w of covenants.warnings) addWarning(w);
    const covScore = Math.max(0, Math.round(100 - covenants.breachCount * 35 - covenants.ambiguousCount * 12));
    const covStatus: DiligencePillarStatus =
      covenants.breachCount > 0 ? "FAIL" : covenants.ambiguousCount > 0 ? "WARNING" : "PASS";
    pillars.push({
      id: "DEBT_COVENANTS",
      name: "Bank Debt Covenants",
      status: covStatus,
      score: covScore,
      weight: 1,
      passCount: covenants.passCount,
      warningCount: covenants.ambiguousCount,
      failCount: covenants.breachCount,
      headline: `${covenants.passCount} Compliant · ${covenants.ambiguousCount} Rounding-Ambiguous · ${covenants.breachCount} Breach`,
    });
    for (const r of evaluatedCovs) {
      if (r.status === "BREACH") {
        pushFlag("DEBT_COVENANTS", "Bank Debt Covenants", "CRITICAL", "RED", `Covenant Breach: ${r.name}`, r.detail);
      } else if (r.status === "AMBIGUOUS_ROUNDING") {
        pushFlag("DEBT_COVENANTS", "Bank Debt Covenants", "MEDIUM", "AMBER", `Rounding-Ambiguous Covenant: ${r.name}`, r.detail);
      }
    }
  } else {
    pillars.push({
      id: "DEBT_COVENANTS",
      name: "Bank Debt Covenants",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: input.pdfModel ? "No debt covenant ratios computable." : "Requires PDF / iXBRL filing for rounding-interval covenant certificate.",
    });
  }

  // ── Pillar 70: Forensic Benford's Law & Plug Screening (Weight 1 — 29×2% + 42×1% = 100%) ──
  const forensics = runForensicAudit(input);
  if (forensics.sampleSize >= 10) {
    for (const w of forensics.warnings) addWarning(w);
    const fRed = forensics.findings.filter((f) => f.severity === "RED");
    const fAmb = forensics.findings.filter((f) => f.severity === "AMBER");
    const forScore = Math.max(0, Math.round(100 - fRed.length * 25 - fAmb.length * 10));
    const forStatus: DiligencePillarStatus = fRed.length > 0 ? "FAIL" : fAmb.length > 0 ? "WARNING" : "PASS";
    pillars.push({
      id: "BENFORD_FORENSICS",
      name: "Benford & Plug Forensics",
      status: forStatus,
      score: forScore,
      weight: 1,
      passCount: fRed.length === 0 && fAmb.length === 0 ? 1 : 0,
      warningCount: fAmb.length,
      failCount: fRed.length,
      headline: `N=${forensics.sampleSize} · Benford ${forensics.benford.conformity} (MAD ${forensics.benford.mad.toFixed(4)}) · ${fRed.length} Red · ${fAmb.length} Amber`,
    });
    for (const f of fRed) {
      pushFlag("BENFORD_FORENSICS", "Benford & Plug Forensics", "HIGH", "RED", f.title, f.detail);
    }
    for (const f of fAmb) {
      pushFlag("BENFORD_FORENSICS", "Benford & Plug Forensics", "MEDIUM", "AMBER", f.title, f.detail);
    }
  } else {
    pillars.push({
      id: "BENFORD_FORENSICS",
      name: "Benford & Plug Forensics",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: `Sample size N=${forensics.sampleSize} (<10 minimum for forensic screening).`,
    });
  }

  // ── Pillar 71: Multi-Period Variance Bridge (Weight 1 — 29×2% + 42×1% = 100%) ──
  const variance = computePeriodVarianceBridge(input, {
    priorPeriod: opts?.priorPeriod,
    currentPeriod: opts?.currentPeriod,
  });
  if (variance.items.length > 0) {
    for (const w of variance.warnings) addWarning(w);
    // RT20-18: Clean variance bridge reconciliation is informational (100/100) — never penalize business headwinds as audit failure!
    pillars.push({
      id: "VARIANCE_BRIDGE",
      name: "Multi-Period Variance Bridge",
      status: "PASS",
      score: 100,
      weight: 1,
      passCount: variance.items.length,
      warningCount: 0,
      failCount: 0,
      headline: `${variance.priorPeriod} → ${variance.currentPeriod}: ${variance.items.length} Drivers (${variance.totalFavorableCount} Fav · ${variance.totalUnfavorableCount} Unfav)`,
    });
  } else {
    pillars.push({
      id: "VARIANCE_BRIDGE",
      name: "Multi-Period Variance Bridge",
      status: "NOT_APPLICABLE",
      score: null,
      weight: 1,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      headline: "Requires >=2 comparable fiscal periods.",
    });
  }

  // Compute weighted Composite Institutional Diligence Score across applicable pillars ONLY!
  const applicable = pillars.filter((p) => p.score !== null);
  let compositeScore = 0;
  if (applicable.length > 0) {
    const totalWeight = applicable.reduce((acc, p) => acc + p.weight, 0);
    const weightedSum = applicable.reduce((acc, p) => acc + p.score! * p.weight, 0);
    compositeScore = Math.round(weightedSum / totalWeight);
  } else {
    addWarning(`Insufficient financial data across all ${pillars.length} diligence pillars to compute a Deal-Room score.`);
  }

  // v12.3.0 / RT113-01: Run Cross-Pillar Consistency Engine BEFORE finalizing Deal-Room redFlags/warnings/verdict!
  const crossPillarConsistency = runCrossPillarConsistencyAudit(
    {
      sourceName,
      modelAudit,
      valuation,
      debtSchedule,
      mergerPpa,
      leaseAudit,
      revRecAudit,
      taxAudit,
      sbcAudit,
      fixedAssetsAudit,
      inventoryAudit,
      ceclAudit,
      pensionAudit,
      goodwillAudit,
      hedgeAudit,
      segmentAudit,
      provisionAudit,
      consolidationAudit,
      cashFlowAudit,
      equityAudit,
      fairValueAudit,
      debtAmortAudit,
      discOpsAudit,
      convertibleDebtAudit,
      capitalizedInterestAudit,
      softwareCapAudit,
      securitizationAudit,
      govGrantsAudit,
      securitiesAudit,
      saleLeasebackAudit,
      insuranceAudit,
      fundNavAudit,
      extractiveAudit,
      reitAudit,
      bankAudit,
      airlineAudit,
      telecomAudit,
      retailAudit,
      utilityAudit,
      pharmaAudit,
      semiAudit,
      autoAudit,
      defenseAudit,
      logisticsAudit,
      paymentsAudit,
      mediaAudit,
      healthcareAudit,
      agriCpgAudit,
      industrialAudit,
      wealthAudit,
      chemAudit,
      marketplaceAudit,
      entertainmentAudit,
      consultingAudit,
      wasteAudit,
      edtechAudit,
      cloudAudit,
      lendingAudit,
      dataCenterAudit,
      privateCreditAudit,
      cleanEnergyAudit,
      lifeSciencesAudit,
      equipmentLessorAudit,
      packagingAudit,
      homebuilderAudit,
      luxuryApparelAudit,
      restaurantQsrAudit,
      groceryPharmacyAudit,
      autoDealershipAudit,
      infoServicesRatingsAudit,
      exchangesMarketInfraAudit,
      medtechDevicesAudit,
      epcConstructionAudit,
      insuranceBrokerAudit,
      transportInfraAudit,
      miningMetalsAudit,
      distributionAudit,
      lifeAnnuityAudit,
      timberForestryAudit,
      ofsDrillingAudit,
      storageReitAudit,
      homeImpAudit,
      aeroMroAudit,
      indGasAudit,
      ticAudit,
      bldgSysAudit,
      waterAudit,
      spaceAudit,
      cyberAudit,
      hospAudit,
      railAudit,
      diagAudit,
      nucAudit,
    },
    { materiality: safeMateriality },
  );
  if (crossPillarConsistency.overallStatus !== "INCOMPLETE") {
    for (const w of crossPillarConsistency.warnings) addWarning(w);
    // Surface unmistakable Cross-Pillar Currency Conflicts & 1,000x Scale Drifts as Deal-Room Red Flags!
    for (const xc of crossPillarConsistency.checks) {
      if (xc.status === "FAIL" && (xc.kind === "XPILLAR_CURRENCY_SCALE_TIE" || xc.scaleDriftFactor !== undefined)) {
        pushFlag("EXCEL_AST", "Cross-Pillar Consistency", "CRITICAL", "RED", xc.title, xc.detail, xc.refs);
      }
    }
  }

  // Sort Red-Flag Register by Priority (CRITICAL -> HIGH -> MEDIUM -> INFO) THEN assign sequential IDs RF-1..N (RT20-18)!
  redFlags.sort((a, b) => priorityRank(a.priority) - priorityRank(b.priority));
  for (let i = 0; i < redFlags.length; i++) {
    redFlags[i]!.id = `RF-${i + 1}`;
  }

  const criticalCount = redFlags.filter((r) => r.priority === "CRITICAL").length;
  const highCount = redFlags.filter((r) => r.priority === "HIGH").length;
  const mediumCount = redFlags.filter((r) => r.priority === "MEDIUM").length;
  const hasFailPillar = applicable.some((p) => p.status === "FAIL");
  const hasWarnPillar = applicable.some((p) => p.status === "WARNING");

  // RT20-08: Cap composite score on HIGH red flags / FAIL pillars (max 84 -> Grade B, never A/A+!) and CRITICAL breaks (max 74 -> Grade C or lower!)
  if (highCount > 0 || hasFailPillar) compositeScore = Math.min(compositeScore, 84);
  if (criticalCount > 0) compositeScore = Math.min(compositeScore, Math.max(20, 74 - (criticalCount - 1) * 10));
  const grade = scoreToGrade(compositeScore, applicable.length > 0);

  // RT20-07: ANY FAIL/WARNING pillar or ANY critical/high/medium flag blocks IC_READY!
  const overallVerdict: DealRoomDiligenceReport["overallVerdict"] =
    applicable.length === 0
      ? "INSUFFICIENT_DATA"
      : criticalCount > 0
        ? "HOLD_CRITICAL_BREAKS"
        : highCount > 0 || mediumCount > 0 || hasFailPillar || hasWarnPillar
          ? "REVIEW_REQUIRED"
          : "IC_READY";

  const resultBag: DealRoomDiligenceReport = {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    compositeScore,
    grade,
    overallVerdict,
    applicablePillarCount: applicable.length,
    pillars,
    redFlags,
    criticalCount,
    highCount,
    mediumCount,
    modelAudit,
    valuation,
    debtSchedule,
    mergerPpa,
    leaseAudit,
    revRecAudit,
    taxAudit,
    sbcAudit,
    fixedAssetsAudit,
    inventoryAudit,
    ceclAudit,
    pensionAudit,
    goodwillAudit,
    hedgeAudit,
    segmentAudit,
    provisionAudit,
    consolidationAudit,
    cashFlowAudit,
    equityAudit,
    fairValueAudit,
    debtAmortAudit,
    discOpsAudit,
    convertibleDebtAudit,
    capitalizedInterestAudit,
    softwareCapAudit,
    securitizationAudit,
    govGrantsAudit,
    securitiesAudit,
    saleLeasebackAudit,
    insuranceAudit,
    fundNavAudit,
    extractiveAudit,
    reitAudit,
    bankAudit,
    airlineAudit,
    telecomAudit,
    retailAudit,
    utilityAudit,
    pharmaAudit,
    semiAudit,
    autoAudit,
    defenseAudit,
    logisticsAudit,
    paymentsAudit,
    mediaAudit,
    healthcareAudit,
    agriCpgAudit,
    industrialAudit,
    wealthAudit,
    chemAudit,
    marketplaceAudit,
    entertainmentAudit,
    consultingAudit,
    wasteAudit,
    edtechAudit,
    cloudAudit,
    lendingAudit,
    dataCenterAudit,
    privateCreditAudit,
    cleanEnergyAudit,
    lifeSciencesAudit,
    equipmentLessorAudit,
    packagingAudit,
    homebuilderAudit,
    luxuryApparelAudit,
    restaurantQsrAudit,
    groceryPharmacyAudit,
    autoDealershipAudit,
    infoServicesRatingsAudit,
    exchangesMarketInfraAudit,
    medtechDevicesAudit,
    epcConstructionAudit,
    insuranceBrokerAudit,
    transportInfraAudit,
    miningMetalsAudit,
    distributionAudit,
    lifeAnnuityAudit,
    timberForestryAudit,
    ofsDrillingAudit,
    storageReitAudit,
    homeImpAudit,
    aeroMroAudit,
    indGasAudit,
    ticAudit,
    bldgSysAudit,
    waterAudit,
    spaceAudit,
    cyberAudit,
    hospAudit,
    railAudit,
    diagAudit,
    nucAudit,
    fx,
    saas,
    capTable,
    kpis,
    covenants,
    forensics,
    variance,
    crossPillarConsistency,
    warnings,
  };
  return resultBag;
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildDealRoomMemoMarkdown(
  report: DealRoomDiligenceReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [
    `# Crossfoot Institutional Deal-Room & Investment Committee Diligence Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdCell(report.sourceName)}`,
    `- **Composite Diligence Score:** **${report.compositeScore}/100 (Grade ${report.grade})**`,
    `- **IC Verdict:** **${report.overallVerdict}** (${report.criticalCount} Critical · ${report.highCount} High · ${report.mediumCount} Medium)`,
    `- **Active Pillars:** ${report.applicablePillarCount} of ${report.pillars.length}`,
  ];
  if (engagement?.clientName) lines.push(`- **Target / Client:** ${mdCell(engagement.clientName)}`);
  if (engagement?.preparedBy) lines.push(`- **Lead Reviewer:** ${mdCell(engagement.preparedBy)}`);
  lines.push(``);

  lines.push(
    `## ${report.pillars.length}-Pillar Diligence Scorecard`,
    ``,
    `| Pillar | Status | Score | Weight | Pass | Warn | Fail | Summary |`,
    `| --- | :---: | ---: | ---: | ---: | ---: | ---: | --- |`,
  );
  for (const p of report.pillars) {
    lines.push(
      `| ${mdCell(p.name)} | **${p.status}** | ${p.score !== null ? `${p.score}/100` : "N/A"} | ${p.weight}% | ${p.passCount} | ${p.warningCount} | ${p.failCount} | ${mdCell(p.headline)} |`,
    );
  }
  lines.push(``);

  if (report.redFlags.length > 0) {
    lines.push(
      `## Executive Red-Flag Register`,
      ``,
      `| ID | Priority | Pillar | Issue | Cells | Detail |`,
      `| --- | :---: | --- | --- | --- | --- |`,
    );
    for (const rf of report.redFlags) {
      const cellsStr = rf.refs.length > 0 ? rf.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${rf.id} | **${rf.priority}** | ${mdCell(rf.pillarName)} | ${mdCell(rf.title)} | ${mdCell(cellsStr)} | ${mdCell(rf.detail)} |`,
      );
    }
    lines.push(``);
  } else if (report.applicablePillarCount > 0) {
    lines.push(`## Executive Red-Flag Register`, ``, `No material red flags detected across all active diligence pillars.`, ``);
  }

  if (report.crossPillarConsistency && report.crossPillarConsistency.overallStatus !== "INCOMPLETE") {
    const xp = report.crossPillarConsistency;
    lines.push(
      `## Cross-Pillar Consistency & Contradiction Check`,
      ``,
      `- **Status:** **${xp.overallStatus}** (${xp.passCount} Pass · ${xp.warningCount} Watch · ${xp.failCount} Fail across ${xp.activePillarsHarvested} active pillars · ${xp.scaleDriftCount} Scale Drift · ${xp.currencyConflictCount} Currency Conflict)`,
      ``,
    );
    // RT113-01: List every failing/warning cross-pillar contradiction directly in the Deal-Room IC Memo!
    const xpIssues = xp.checks.filter((c) => c.status !== "PASS");
    if (xpIssues.length > 0) {
      lines.push(
        `| ID | Period | Metric | Pillar A | Pillar B | Status | Detail |`,
        `| --- | --- | --- | --- | --- | :---: | --- |`,
      );
      for (const c of xpIssues) {
        lines.push(
          `| ${c.id} | ${mdCell(c.period)} | ${mdCell(c.metricName)} | ${mdCell(c.pillarA)} | ${mdCell(c.pillarB)} | **${c.status}** | ${mdCell(c.detail)} |`,
        );
      }
      lines.push(``);
    }
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
